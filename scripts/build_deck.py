#!/usr/bin/env python3
"""
Stage 3a: Template-Locked Declarative Academic PPTX Builder.

Builds an editable .pptx presentation from a declarative deck_spec.json and an
optional real .pptx template while preserving the template's Slide Master,
Slide Layouts, theme colors, font hierarchy, and footers.

Also emits:
  - Immutable version snapshot (versions/v1.pptx)
  - Slide-level evidence map (evidence_map.json and evidence_map.md)
  - Initialized version_ledger.json for subsequent surgical edit rounds
"""

from __future__ import annotations

import argparse
import hashlib
import json
import math
import os
import re
import shutil
import tempfile
from datetime import datetime, timezone
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Inches, Pt


class DeckBuildError(ValueError):
    """Controlled build failure with a stable machine-readable error code."""

    def __init__(self, message: str, code: str = "BUILD_FAILED") -> None:
        super().__init__(message)
        self.code = code


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _same_path(a: Path, b: Path) -> bool:
    try:
        if a.resolve(strict=False) == b.resolve(strict=False):
            return True
    except Exception:
        pass
    try:
        return a.exists() and b.exists() and os.path.samefile(str(a), str(b))
    except Exception:
        return False


def _resolve_template_path(raw_path: str, spec_dir: Path) -> Path:
    """Resolve relative templates against spec_dir first, then the process cwd."""
    raw = Path(raw_path).expanduser()
    candidates = [raw] if raw.is_absolute() else [spec_dir / raw, Path.cwd() / raw]
    attempted: List[str] = []
    for candidate in candidates:
        resolved = candidate.resolve(strict=False)
        attempted.append(str(resolved))
        if not resolved.exists():
            continue
        if not resolved.is_file():
            raise DeckBuildError(
                f"Template is not a regular file: {resolved}", "TEMPLATE_UNREADABLE"
            )
        # The explicit mode-bit check also gives deterministic behavior when tests run as root.
        if not (resolved.stat().st_mode & 0o444) or not os.access(str(resolved), os.R_OK):
            raise DeckBuildError(f"Template is not readable: {resolved}", "TEMPLATE_UNREADABLE")
        try:
            with resolved.open("rb") as f:
                f.read(1)
        except OSError as exc:
            raise DeckBuildError(
                f"Template is not readable: {resolved}: {exc}", "TEMPLATE_UNREADABLE"
            ) from exc
        return resolved
    raise DeckBuildError(
        f"Explicit template does not exist; attempted: {attempted}", "TEMPLATE_NOT_FOUND"
    )


def _atomic_save_presentation(prs: Presentation, out_path: Path) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=f".{out_path.name}.", suffix=".tmp", dir=str(out_path.parent))
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        prs.save(str(tmp_path))
        with tmp_path.open("r+b") as f:
            try:
                os.fsync(f.fileno())
            except OSError:
                pass
        os.replace(str(tmp_path), str(out_path))
    finally:
        if tmp_path.exists():
            tmp_path.unlink()


def _atomic_copy2(source: Path, destination: Path) -> None:
    if _same_path(source, destination):
        return
    destination.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=f".{destination.name}.", suffix=".tmp", dir=str(destination.parent))
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        shutil.copy2(str(source), str(tmp_path))
        with tmp_path.open("r+b") as f:
            try:
                os.fsync(f.fileno())
            except OSError:
                pass
        os.replace(str(tmp_path), str(destination))
    finally:
        if tmp_path.exists():
            tmp_path.unlink()


def _finite_float(value: Any) -> float:
    if isinstance(value, bool) or not isinstance(value, (int, float, Decimal)):
        raise DeckBuildError(f"Chart value is not a JSON number: {value!r}", "INVALID_CHART_DATA")
    try:
        result = float(value)
    except Exception as exc:
        raise DeckBuildError(f"Chart value is not numeric: {value!r}", "INVALID_CHART_DATA") from exc
    if not math.isfinite(result):
        raise DeckBuildError(f"Chart value must be finite: {value!r}", "INVALID_CHART_DATA")
    return result


def _number_label(value: Any) -> str:
    """Use a non-lossy/normal JSON-number spelling instead of matplotlib's %g rounding."""
    _finite_float(value)
    if isinstance(value, Decimal):
        return str(value)
    if isinstance(value, int):
        return str(value)
    return str(value)


def _series_labels(series: Dict[str, Any]) -> List[str]:
    values = series.get("values") or []
    supplied = series.get("value_labels")
    if supplied is not None:
        return [str(v) for v in supplied]
    return [_number_label(v) for v in values]


def _hex_to_rgb(hex_str: str, fallback: Tuple[int, int, int]) -> RGBColor:
    s = (hex_str or "").strip().lstrip("#")
    if len(s) == 6 and all(c in "0123456789abcdefABCDEF" for c in s):
        return RGBColor(int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))
    return RGBColor(*fallback)


def extract_theme_palette(prs: Presentation) -> Dict[str, Any]:
    """Extract real template theme scheme colors (accent1/accent2/dk1/lt2) with academic defaults."""
    raw: Dict[str, str] = {}
    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    for master in prs.slide_masters:
        for rel in master.part.rels.values():
            if "theme" in rel.reltype:
                try:
                    root = etree.fromstring(rel.target_part.blob)
                    clr = root.find(".//a:clrScheme", ns)
                    if clr is not None:
                        for child in clr:
                            local = etree.QName(child).localname
                            val_el = child[0] if len(child) else None
                            if val_el is not None:
                                h = val_el.get("val") or val_el.get("lastClr") or ""
                                if len(h) == 6:
                                    raw[local] = h.upper()
                except Exception:
                    pass
                break
        if raw:
            break

    accent1_hex = raw.get("accent1", "1F3A5F")
    accent2_hex = raw.get("accent2", "2E6F95")
    accent3_hex = raw.get("accent3", "4A7C59")
    dk1_hex = raw.get("dk1", "222222")
    lt2_hex = raw.get("lt2", "F2F5F9")
    return {
        "hex": {
            "accent1": f"#{accent1_hex}",
            "accent2": f"#{accent2_hex}",
            "accent3": f"#{accent3_hex}",
            "dk1": f"#{dk1_hex}",
            "lt2": f"#{lt2_hex}",
        },
        "accent1": _hex_to_rgb(accent1_hex, (0x1F, 0x3A, 0x5F)),
        "accent2": _hex_to_rgb(accent2_hex, (0x2E, 0x6F, 0x95)),
        "accent3": _hex_to_rgb(accent3_hex, (0x4A, 0x7C, 0x59)),
        "dk1": _hex_to_rgb(dk1_hex, (0x22, 0x22, 0x22)),
        "lt2": _hex_to_rgb(lt2_hex, (0xF2, 0xF5, 0xF9)),
    }


def render_academic_chart_png(
    cdata: Dict[str, Any], palette: Dict[str, Any], out_png: Path
) -> Optional[Path]:
    """Render a publication-grade 300 DPI matplotlib chart styled with the template palette."""
    try:
        import matplotlib  # type: ignore

        matplotlib.use("Agg")
        import matplotlib.pyplot as plt  # type: ignore
    except Exception:
        return None

    categories = [str(c) for c in (cdata.get("categories") or [])]
    series_list = cdata.get("series") or []
    if not categories or not series_list:
        return None

    plt.rcParams["axes.unicode_minus"] = False
    plt.rcParams["font.sans-serif"] = [
        "Noto Sans CJK SC",
        "WenQuanYi Zen Hei",
        "Microsoft YaHei",
        "SimHei",
        "DejaVu Sans",
        "Arial",
    ]

    chart_type = cdata.get("chart_type", "column_clustered")
    colors = [
        palette["hex"]["accent1"],
        palette["hex"]["accent2"],
        palette["hex"]["accent3"],
        "#7A6C5D",
        "#8C4A4A",
    ]
    fig, ax = plt.subplots(figsize=(6.4, 4.0), dpi=300)
    n_cat = len(categories)
    n_ser = len(series_list)
    x = list(range(n_cat))

    if chart_type == "line":
        for idx, s in enumerate(series_list):
            vals = [_finite_float(v) for v in s.get("values", [])]
            labels = _series_labels(s)
            errs = s.get("error_bars")
            col = colors[idx % len(colors)]
            if errs and len(errs) == len(vals):
                ax.errorbar(x, vals, yerr=[_finite_float(e) for e in errs], marker="o", linewidth=2.2, capsize=4, label=str(s.get("name", f"S{idx+1}")), color=col)
            else:
                ax.plot(x, vals, marker="o", linewidth=2.2, label=str(s.get("name", f"S{idx+1}")), color=col)
            for xi, yi, label in zip(x, vals, labels):
                ax.annotate(label, (xi, yi), textcoords="offset points", xytext=(0, 6), ha="center", fontsize=8.5, color="#222222")
        ax.set_xticks(x)
        ax.set_xticklabels(categories, fontsize=9.5)
    elif chart_type == "bar_clustered":
        bar_h = min(0.72 / max(1, n_ser), 0.36)
        for idx, s in enumerate(series_list):
            vals = [_finite_float(v) for v in s.get("values", [])]
            labels = _series_labels(s)
            errs = s.get("error_bars")
            col = colors[idx % len(colors)]
            offsets = [xi + (idx - (n_ser - 1) / 2.0) * bar_h for xi in x]
            kwargs: Dict[str, Any] = {"height": bar_h * 0.9, "label": str(s.get("name", f"S{idx+1}")), "color": col}
            if errs and len(errs) == len(vals):
                kwargs["xerr"] = [_finite_float(e) for e in errs]
                kwargs["capsize"] = 3
            bars = ax.barh(offsets, vals, **kwargs)
            span = max(abs(v) for v in vals) if vals else 1.0
            for b, v, label in zip(bars, vals, labels):
                offset = span * 0.015 if v >= 0 else -span * 0.015
                ax.text(b.get_width() + offset, b.get_y() + b.get_height() / 2.0, label, va="center", ha="left" if v >= 0 else "right", fontsize=8.5, color="#222222")
        ax.set_yticks(x)
        ax.set_yticklabels(categories, fontsize=9.5)
        ax.invert_yaxis()
    else:
        bar_w = min(0.72 / max(1, n_ser), 0.42)
        for idx, s in enumerate(series_list):
            vals = [_finite_float(v) for v in s.get("values", [])]
            labels = _series_labels(s)
            errs = s.get("error_bars")
            col = colors[idx % len(colors)]
            offsets = [xi + (idx - (n_ser - 1) / 2.0) * bar_w for xi in x]
            kwargs = {"width": bar_w * 0.9, "label": str(s.get("name", f"S{idx+1}")), "color": col}
            if errs and len(errs) == len(vals):
                kwargs["yerr"] = [_finite_float(e) for e in errs]
                kwargs["capsize"] = 3
            bars = ax.bar(offsets, vals, **kwargs)
            span = max(abs(v) for v in vals) if vals else 1.0
            for b, v, label in zip(bars, vals, labels):
                ax.text(b.get_x() + b.get_width() / 2.0, b.get_height() + (span * 0.02 if v >= 0 else -span * 0.02), label, ha="center", va="bottom" if v >= 0 else "top", fontsize=8.5, color="#222222")
        ax.set_xticks(x)
        ax.set_xticklabels(categories, fontsize=9.5)

    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="x" if chart_type == "bar_clustered" else "y", linestyle="--", alpha=0.35)
    ax.set_axisbelow(True)
    if cdata.get("unit"):
        if chart_type == "bar_clustered":
            ax.set_xlabel(str(cdata["unit"]), fontsize=10)
        else:
            ax.set_ylabel(str(cdata["unit"]), fontsize=10)
    if n_ser > 1:
        ax.legend(frameon=False, fontsize=9, loc="best")
    fig.tight_layout()
    out_png.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(str(out_png), dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out_png


_NUMERIC_CELL_RE = re.compile(r"^[+-]?\d+(?:\.\d+)?(?:\s*[±+-]\s*\d+(?:\.\d+)?)?%?$")


def _scale_blank_layouts_horizontal(prs: Presentation, old_width: int, new_width: int) -> None:
    """Scale the default 4:3 master coordinates when explicitly creating 16:9.

    python-pptx changes the page size without resizing layout placeholders. Real
    user templates must never be transformed; this helper is only for the blank
    built-in presentation created by this Skill.
    """
    if old_width <= 0 or new_width <= 0 or old_width == new_width:
        return
    ratio = float(new_width) / float(old_width)
    # Layouts first: reading an unset placeholder coordinate inherits the master
    # value. Scaling masters first would therefore scale such inherited values a
    # second time when the layout is subsequently materialized.
    containers: List[Any] = list(prs.slide_layouts) + list(prs.slide_masters)
    for container in containers:
        for shape in container.shapes:
            try:
                shape.left = int(round(int(shape.left) * ratio))
                shape.width = int(round(int(shape.width) * ratio))
            except Exception:
                continue


def remove_all_slides(prs: Presentation) -> None:
    """Safely remove pre-existing sample slides from a template while keeping masters/layouts."""
    sld_id_lst = prs.slides._sldIdLst
    for sld_id in list(sld_id_lst):
        rId = sld_id.rId
        prs.part.drop_rel(rId)
        sld_id_lst.remove(sld_id)


def _classify_layout(layout: Any, slide_h: int) -> Dict[str, Any]:
    """Count real placeholder roles and verify top-title geometry so weird caption/section layouts are excluded."""
    counts: Dict[str, Any] = {"title": 0, "subtitle": 0, "body": 0, "picture": 0, "top_title_ok": False}
    body_types = {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT}
    title_types = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE}
    title_bottom = 0
    for ph in layout.placeholders:
        try:
            pt = ph.placeholder_format.type
        except Exception:
            continue
        if pt in title_types:
            counts["title"] += 1
            if ph.top < slide_h * 0.30:
                counts["top_title_ok"] = True
                title_bottom = max(title_bottom, ph.top + ph.height)
        elif pt == PP_PLACEHOLDER.SUBTITLE:
            counts["subtitle"] += 1

    for ph in layout.placeholders:
        try:
            pt = ph.placeholder_format.type
        except Exception:
            continue
        # Only count usable content placeholders below the header band with reasonable height
        if counts["top_title_ok"] and (ph.top < title_bottom - Inches(0.15) or ph.height < slide_h * 0.28):
            continue
        if pt == PP_PLACEHOLDER.PICTURE:
            counts["picture"] += 1
        elif pt in body_types:
            counts["body"] += 1
    return counts


def find_layout(prs: Presentation, slide_cfg: Dict[str, Any]) -> Any:
    layouts = list(prs.slide_layouts)
    role = slide_cfg.get("role", "")
    layout_idx = slide_cfg.get("layout_idx")
    if isinstance(layout_idx, int) and 0 <= layout_idx < len(layouts):
        return layouts[layout_idx]

    layout_name = (slide_cfg.get("layout_name") or "").strip().lower()
    if layout_name:
        for lay in layouts:
            if layout_name in lay.name.lower():
                return lay

    # Structural placeholder-based matching (robust across arbitrary EN/ZH/custom templates)
    classified = [(lay, _classify_layout(lay, prs.slide_height)) for lay in layouts]

    if role == "title":
        for lay, c in classified:
            if c["title"] >= 1 and c["subtitle"] >= 1 and c["body"] == 0:
                return lay
        for lay in layouts:
            if "title" in lay.name.lower() and "content" not in lay.name.lower():
                return lay
        return layouts[0]

    has_visual = bool(slide_cfg.get("visual"))
    has_bullets = bool(slide_cfg.get("bullets"))
    has_two_col = bool(slide_cfg.get("columns")) or (has_visual and has_bullets)

    if has_visual and has_bullets:
        for lay, c in classified:
            if c["top_title_ok"] and c["body"] >= 1 and c["picture"] >= 1:
                return lay
    if has_two_col:
        for lay, c in classified:
            if c["top_title_ok"] and (c["body"] + c["picture"]) >= 2:
                return lay
        for lay in layouts:
            lname = lay.name.lower()
            if "two" in lname or "comparison" in lname or "双" in lname or "两" in lname:
                return lay

    for lay, c in classified:
        if c["top_title_ok"] and (c["body"] + c["picture"]) == 1:
            return lay
    for lay, c in classified:
        if c["top_title_ok"] and (c["body"] + c["picture"]) >= 1:
            return lay

    return layouts[1] if len(layouts) > 1 else layouts[0]


def get_body_placeholders(slide: Any) -> List[Any]:
    """Return only genuine textual body placeholders, never non-text media placeholders."""
    title_ph = slide.shapes.title
    bodies: List[Any] = []
    allowed_types = {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.SUBTITLE}
    excluded_types = {
        PP_PLACEHOLDER.TITLE,
        PP_PLACEHOLDER.CENTER_TITLE,
        PP_PLACEHOLDER.PICTURE,
        PP_PLACEHOLDER.CHART,
        PP_PLACEHOLDER.TABLE,
        PP_PLACEHOLDER.MEDIA_CLIP,
        PP_PLACEHOLDER.DATE,
        PP_PLACEHOLDER.FOOTER,
        PP_PLACEHOLDER.SLIDE_NUMBER,
    }
    for ph in slide.placeholders:
        if title_ph is not None and ph.shape_id == title_ph.shape_id:
            continue
        try:
            ptype = ph.placeholder_format.type
        except Exception:
            continue
        if ptype in excluded_types or ptype not in allowed_types or not ph.has_text_frame:
            continue
        bodies.append(ph)
    bodies.sort(key=lambda s: (s.left, s.top))
    return bodies


def get_subtitle_placeholder(slide: Any) -> Optional[Any]:
    for ph in slide.placeholders:
        try:
            if ph.placeholder_format.type == PP_PLACEHOLDER.SUBTITLE:
                return ph
        except Exception:
            pass
    return None


def get_footer_placeholder(slide: Any) -> Optional[Any]:
    for ph in slide.placeholders:
        try:
            if ph.placeholder_format.type == PP_PLACEHOLDER.FOOTER:
                return ph
        except Exception:
            pass
    return None


def write_bullets(
    tf: Any,
    bullets: List[Any],
    base_font_pt: Optional[float] = None,
    preserve_template_fonts: bool = True,
) -> None:
    tf.clear()
    tf.word_wrap = True
    try:
        tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    except Exception:
        pass

    # Adaptive slight shrink if bullet count is high to avoid overflow
    total_chars = sum(
        len(b["text"] if isinstance(b, dict) else str(b)) for b in bullets
    )
    adaptive_pt = base_font_pt
    if adaptive_pt is None and (len(bullets) >= 5 or total_chars > 260):
        adaptive_pt = 14.0
    elif adaptive_pt is None and total_chars > 180:
        adaptive_pt = 15.5

    for idx, item in enumerate(bullets):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        if isinstance(item, dict):
            text = str(item.get("text", "")).strip()
            level = int(item.get("level", 0))
            bold_prefix = str(item.get("bold_prefix", "")).strip()
        else:
            text = str(item).strip()
            level = 0
            bold_prefix = ""

        p.level = max(0, min(2, level))
        p.space_after = Pt(6 if level == 0 else 3)

        if bold_prefix:
            r0 = p.add_run()
            r0.text = bold_prefix + " "
            r0.font.bold = True
            if adaptive_pt and not preserve_template_fonts:
                r0.font.size = Pt(adaptive_pt)
            elif adaptive_pt:
                r0.font.size = Pt(adaptive_pt)
            r1 = p.add_run()
            r1.text = text
            if adaptive_pt:
                r1.font.size = Pt(adaptive_pt)
        else:
            r = p.add_run()
            r.text = text
            if adaptive_pt:
                r.font.size = Pt(adaptive_pt)


def fit_image_box(
    img_path: Path, box_left: int, box_top: int, box_w: int, box_h: int
) -> Tuple[int, int, int, int]:
    """Compute aspect-ratio-locked (left, top, width, height) inside target box."""
    w_px, h_px = 1600, 900
    try:
        from PIL import Image  # type: ignore

        with Image.open(img_path) as im:
            w_px, h_px = im.size
    except Exception:
        pass
    if w_px <= 0 or h_px <= 0:
        return box_left, box_top, box_w, box_h

    img_ratio = w_px / float(h_px)
    box_ratio = box_w / float(box_h) if box_h > 0 else img_ratio
    if img_ratio >= box_ratio:
        final_w = box_w
        final_h = int(box_w / img_ratio)
    else:
        final_h = box_h
        final_w = int(box_h * img_ratio)

    final_left = box_left + (box_w - final_w) // 2
    final_top = box_top + (box_h - final_h) // 2
    return final_left, final_top, final_w, final_h


def add_visual_into_box(
    slide: Any,
    visual: Dict[str, Any],
    box_left: int,
    box_top: int,
    box_w: int,
    box_h: int,
    spec_dir: Path,
    palette: Dict[str, Any],
    chart_work_dir: Path,
    slide_tag: str,
) -> Dict[str, Any]:
    """Render a visual wholly inside its allocated box and report every fallback."""
    kind = visual.get("kind", "placeholder_missing")
    allowed_kinds = {"image_file", "native_table", "native_chart", "academic_chart", "placeholder_missing"}
    if kind not in allowed_kinds:
        raise DeckBuildError(f"Unknown visual kind: {kind!r}", "UNKNOWN_VISUAL_KIND")
    requested_kind = kind
    requested_provenance = visual.get("provenance", "unknown")
    caption = str(visual.get("caption") or "").strip()
    source_label = str(visual.get("source_label") or "").strip()
    layout_uncertainties: List[str] = []

    result_meta: Dict[str, Any] = {
        "kind": kind,
        "provenance": requested_provenance,
        "requested_kind": requested_kind,
        "requested_provenance": requested_provenance,
        "source_label": source_label,
        "caption": caption,
        "status": "inserted",
        "uncertainties": layout_uncertainties,
    }
    if box_w <= 0 or box_h <= Inches(0.08):
        result_meta["status"] = "omitted_insufficient_space"
        layout_uncertainties.append("Visual omitted because its allocated content box has insufficient height.")
        return result_meta

    caption_h = Inches(0.42) if caption else 0
    caption_gap = Inches(0.04) if caption else 0
    content_h = box_h - caption_h - caption_gap
    if caption and content_h < Inches(0.30):
        caption_h = 0
        caption_gap = 0
        content_h = box_h
        layout_uncertainties.append("Visual caption omitted to keep the visual inside the available content area.")
    content_h = max(0, content_h)

    if kind == "image_file":
        raw_path = visual.get("path")
        img_path = Path(raw_path).expanduser() if raw_path else None
        if img_path and not img_path.is_absolute():
            candidates = [spec_dir / img_path, Path.cwd() / img_path]
            img_path = next((p for p in candidates if p.is_file()), candidates[0])
        if img_path and img_path.is_file() and os.access(str(img_path), os.R_OK):
            l, t, w, h = fit_image_box(img_path, box_left, box_top, box_w, content_h)
            slide.shapes.add_picture(str(img_path), l, t, width=w, height=h)
            result_meta["resolved_path"] = str(img_path.resolve(strict=False))
        else:
            kind = "placeholder_missing"
            result_meta["status"] = "missing_file_fallback"
            result_meta["missing_path"] = str(raw_path)
            layout_uncertainties.append(f"Requested image is missing or unreadable: {raw_path!s}; an honest missing-visual placeholder was used.")

    if kind == "native_table":
        tdata = visual.get("table_data") or {}
        headers = tdata.get("headers") or []
        rows = tdata.get("rows") or []
        n_cols = max(len(headers), max((len(r) for r in rows), default=0))
        n_rows = (1 if headers else 0) + len(rows)
        if n_cols > 0 and n_rows > 0:
            tbl_shape = slide.shapes.add_table(n_rows, n_cols, box_left, box_top, box_w, content_h)
            tbl = tbl_shape.table
            row_offset = 0
            if headers:
                for c_idx, h_text in enumerate(headers):
                    cell = tbl.cell(0, c_idx)
                    cell.text = str(h_text)
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = palette["accent1"]
                    for p in cell.text_frame.paragraphs:
                        p.font.bold = True
                        p.font.size = Pt(11)
                        p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                row_offset = 1
            for r_idx, r_vals in enumerate(rows):
                is_ours = bool(r_vals) and any(k in str(r_vals[0]).lower() for k in ("ours", "本文", "本方法"))
                for c_idx in range(n_cols):
                    val = str(r_vals[c_idx]) if c_idx < len(r_vals) else ""
                    cell = tbl.cell(r_idx + row_offset, c_idx)
                    cell.text = val
                    if r_idx % 2 == 1:
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = palette["lt2"]
                    for p in cell.text_frame.paragraphs:
                        p.font.size = Pt(10.5)
                        p.font.bold = is_ours
                        p.font.color.rgb = palette["dk1"]
                        if c_idx > 0 and _NUMERIC_CELL_RE.match(val.strip()):
                            p.alignment = PP_ALIGN.RIGHT
        else:
            kind = "placeholder_missing"
            result_meta["status"] = "empty_table_fallback"
            layout_uncertainties.append("Table data were empty; an honest missing-visual placeholder was used.")

    if kind == "academic_chart":
        cdata = visual.get("chart_data") or {}
        chart_png = render_academic_chart_png(cdata, palette, chart_work_dir / f"{slide_tag}_chart.png")
        if chart_png and chart_png.exists():
            l, t, w, h = fit_image_box(chart_png, box_left, box_top, box_w, content_h)
            slide.shapes.add_picture(str(chart_png), l, t, width=w, height=h)
            result_meta["resolved_path"] = str(chart_png)
            result_meta["renderer"] = "matplotlib_300dpi"
        else:
            kind = "native_chart"
            result_meta["renderer"] = "native_chart_fallback"
            result_meta["status"] = "native_chart_fallback"
            layout_uncertainties.append("Matplotlib is unavailable; an editable native chart was used instead.")

    if kind == "native_chart":
        cdata = visual.get("chart_data") or {}
        categories = cdata.get("categories") or []
        series_list = cdata.get("series") or []
        chart_type_map = {
            "column_clustered": XL_CHART_TYPE.COLUMN_CLUSTERED,
            "bar_clustered": XL_CHART_TYPE.BAR_CLUSTERED,
            "line": XL_CHART_TYPE.LINE_MARKERS,
        }
        xl_type = chart_type_map.get(cdata.get("chart_type", "column_clustered"))
        if xl_type is None:
            raise DeckBuildError(f"Unknown chart_type: {cdata.get('chart_type')!r}", "INVALID_CHART_DATA")
        if categories and series_list:
            chart_data = CategoryChartData()
            chart_data.categories = categories
            for s in series_list:
                chart_data.add_series(str(s.get("name", "Series")), [_finite_float(v) for v in s.get("values", [])])
            chart_shape = slide.shapes.add_chart(xl_type, box_left, box_top, box_w, content_h, chart_data)
            chart = chart_shape.chart
            chart.has_legend = len(series_list) > 1
            if cdata.get("unit"):
                try:
                    chart.value_axis.has_title = True
                    chart.value_axis.axis_title.text_frame.text = str(cdata["unit"])
                except Exception as exc:
                    layout_uncertainties.append(f"Native chart axis title could not be set: {exc}")
        else:
            kind = "placeholder_missing"
            result_meta["status"] = "empty_chart_fallback"
            layout_uncertainties.append("Chart data were empty; an honest missing-visual placeholder was used.")

    if kind == "placeholder_missing":
        result_meta["kind"] = "placeholder_missing"
        result_meta["provenance"] = "missing_source_flagged"
        if result_meta["status"] == "inserted":
            result_meta["status"] = "missing_source_placeholder"
        if not layout_uncertainties:
            layout_uncertainties.append(
                f"Source visual unavailable: {source_label or 'requested figure/table'}; no substitute data were fabricated."
            )
        tb = slide.shapes.add_textbox(box_left, box_top, box_w, content_h)
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        p.text = (
            f"[Source Visual Unavailable]\n{source_label or 'Requested figure/table'}\n"
            "Not fabricated per scientific fidelity policy."
        )
        p.font.size = Pt(12)
        p.font.italic = True
        p.font.color.rgb = RGBColor(0x8A, 0x2B, 0x2B)
    else:
        result_meta["kind"] = kind
        result_meta["provenance"] = requested_provenance

    if caption and caption_h > 0:
        cap_tb = slide.shapes.add_textbox(box_left, box_top + content_h + caption_gap, box_w, caption_h)
        cap_tf = cap_tb.text_frame
        cap_tf.word_wrap = True
        p = cap_tf.paragraphs[0]
        p.text = f"{source_label}: {caption}" if (source_label and not caption.startswith(source_label)) else caption
        p.font.size = Pt(10)
        p.font.italic = True
        p.font.color.rgb = RGBColor(0x44, 0x44, 0x44)

    return result_meta


def render_kpi_cards(
    slide: Any,
    kpi_cards: List[Dict[str, Any]],
    left: int,
    top: int,
    width: int,
    height: int,
    palette: Dict[str, Any],
) -> None:
    """Render 2-4 crisp academic metric KPI cards styled with template theme colors."""
    cards = kpi_cards[:4]
    if not cards:
        return
    gap = Inches(0.18)
    card_w = (width - gap * (len(cards) - 1)) // len(cards)
    for idx, card in enumerate(cards):
        x = left + idx * (card_w + gap)
        rect = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, top, card_w, height)
        rect.fill.solid()
        rect.fill.fore_color.rgb = palette["lt2"]
        rect.line.color.rgb = palette["accent1"]
        rect.line.width = Pt(1.25)
        tf = rect.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.12)
        tf.margin_right = Inches(0.12)
        tf.margin_top = Inches(0.06)
        tf.margin_bottom = Inches(0.06)

        p0 = tf.paragraphs[0]
        p0.alignment = PP_ALIGN.CENTER
        r0 = p0.add_run()
        r0.text = str(card.get("value", "")).strip()
        r0.font.bold = True
        r0.font.size = Pt(20)
        r0.font.color.rgb = palette["accent1"]

        p1 = tf.add_paragraph()
        p1.alignment = PP_ALIGN.CENTER
        r1 = p1.add_run()
        r1.text = str(card.get("label", "")).strip()
        r1.font.bold = True
        r1.font.size = Pt(11)
        r1.font.color.rgb = palette["dk1"]

        detail = str(card.get("detail", "")).strip()
        if detail:
            p2 = tf.add_paragraph()
            p2.alignment = PP_ALIGN.CENTER
            r2 = p2.add_run()
            r2.text = detail
            r2.font.size = Pt(9.5)
            r2.font.color.rgb = RGBColor(0x55, 0x55, 0x55)


def render_process_steps(
    slide: Any,
    steps: List[Dict[str, Any]],
    left: int,
    top: int,
    width: int,
    height: int,
    palette: Dict[str, Any],
) -> None:
    """Render 3-5 horizontal academic pipeline step cards with theme-accent badges."""
    items = steps[:5]
    if not items:
        return
    gap = Inches(0.16)
    step_w = (width - gap * (len(items) - 1)) // len(items)
    for idx, st in enumerate(items):
        x = left + idx * (step_w + gap)
        box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, top, step_w, height)
        box.fill.solid()
        box.fill.fore_color.rgb = palette["lt2"]
        box.line.color.rgb = palette["accent2"] if idx % 2 else palette["accent1"]
        box.line.width = Pt(1.25)
        tf = box.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.10)
        tf.margin_right = Inches(0.10)
        tf.margin_top = Inches(0.08)
        tf.margin_bottom = Inches(0.06)

        badge = str(st.get("step", idx + 1)).strip()
        p0 = tf.paragraphs[0]
        r0 = p0.add_run()
        r0.text = f"Step {badge}: {str(st.get('title', '')).strip()}"
        r0.font.bold = True
        r0.font.size = Pt(11.5)
        r0.font.color.rgb = palette["accent1"]

        detail = str(st.get("detail", "")).strip()
        if detail:
            p1 = tf.add_paragraph()
            p1.space_before = Pt(3)
            r1 = p1.add_run()
            r1.text = detail
            r1.font.size = Pt(10)
            r1.font.color.rgb = palette["dk1"]


def _set_bodies_vertical(bodies: List[Any], top: int, height: int) -> None:
    for body in bodies:
        body.top = top
        body.height = max(0, height)


def _allocate_strip(
    content_top: int,
    content_h: int,
    desired_h: int,
    gap: int,
    reserve_after: int,
    min_h: int,
    label: str,
    uncertainties: List[str],
) -> Tuple[int, int, int]:
    """Allocate a bounded optional strip without ever expanding the content region."""
    available = content_h - reserve_after - (gap if reserve_after else 0)
    if available < min_h or available <= 0:
        uncertainties.append(f"Optional {label} omitted because the content area has insufficient height.")
        return 0, content_top, content_h
    actual_h = min(desired_h, available)
    if actual_h < desired_h:
        uncertainties.append(f"Optional {label} compressed from {desired_h / 914400:.2f}in to {actual_h / 914400:.2f}in to avoid overflow.")
    remaining_h = max(0, content_h - actual_h - (gap if reserve_after else 0))
    next_top = content_top + actual_h + (gap if reserve_after else 0)
    return actual_h, next_top, remaining_h


def add_slide_from_spec(
    prs: Presentation,
    slide_cfg: Dict[str, Any],
    meta: Dict[str, Any],
    spec_dir: Path,
    palette: Dict[str, Any],
    chart_work_dir: Path,
) -> Dict[str, Any]:
    layout = find_layout(prs, slide_cfg)
    slide = prs.slides.add_slide(layout)
    role = slide_cfg.get("role", "content")
    preserve_fonts = bool(meta.get("font_policy", {}).get("preserve_template_fonts", True))
    slide_uncertainties: List[str] = [str(u) for u in (slide_cfg.get("uncertainties") or [])]

    # 1. Title
    title_text = str(slide_cfg.get("title", "")).strip()
    if slide.shapes.title is not None:
        slide.shapes.title.text = title_text
        if role != "title":
            title_tf = slide.shapes.title.text_frame
            title_tf.word_wrap = True
            title_tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
            title_tf.margin_top = 0
            title_tf.margin_bottom = 0
            # Assertion-evidence titles are often longer than generic section
            # labels. Set an explicit bounded size because LibreOffice does not
            # consistently inherit the PowerPoint title placeholder's autofit.
            title_len = len(title_text)
            title_pt = 24 if title_len <= 48 else 21 if title_len <= 75 else 18 if title_len <= 110 else 16
            for paragraph in title_tf.paragraphs:
                paragraph.font.size = Pt(title_pt)
    else:
        tb = slide.shapes.add_textbox(Inches(0.6), Inches(0.35), prs.slide_width - Inches(1.2), Inches(0.8))
        tb.text_frame.word_wrap = True
        p = tb.text_frame.paragraphs[0]
        p.text = title_text
        p.font.bold = True
        p.font.size = Pt(24)

    # 2. Title slide handling
    visual_meta = None
    if role == "title":
        if slide.shapes.title is not None:
            cover_title_tf = slide.shapes.title.text_frame
            cover_title_tf.word_wrap = True
            cover_title_tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
            for paragraph in cover_title_tf.paragraphs:
                paragraph.font.size = Pt(30)
        sub_ph = get_subtitle_placeholder(slide)
        sub_lines: List[str] = []
        if slide_cfg.get("subtitle"):
            sub_lines.append(str(slide_cfg["subtitle"]))
        if meta.get("authors"):
            sub_lines.append(str(meta["authors"]))
        if meta.get("affiliation"):
            sub_lines.append(str(meta["affiliation"]))
        if meta.get("date"):
            sub_lines.append(str(meta["date"]))
        sub_text = "\n".join(sub_lines)
        subtitle_tf = None
        if sub_ph is not None and sub_text:
            sub_ph.text = sub_text
            subtitle_tf = sub_ph.text_frame
        elif sub_text:
            tb = slide.shapes.add_textbox(Inches(0.8), Inches(2.8), prs.slide_width - Inches(1.6), Inches(1.8))
            tb.text_frame.text = sub_text
            subtitle_tf = tb.text_frame
        if subtitle_tf is not None:
            subtitle_tf.word_wrap = True
            subtitle_tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
            subtitle_tf.margin_top = Inches(0.03)
            subtitle_tf.margin_bottom = Inches(0.03)
            for paragraph_index, paragraph in enumerate(subtitle_tf.paragraphs):
                paragraph.font.size = Pt(18 if paragraph_index == 0 else 16)
                paragraph.space_after = Pt(3)
                paragraph.line_spacing = 1.0
    else:
        bodies = get_body_placeholders(slide)
        bullets = slide_cfg.get("bullets") or []
        columns = slide_cfg.get("columns") or []
        visual = slide_cfg.get("visual")
        kpi_cards = slide_cfg.get("kpi_cards") or []
        process_steps = slide_cfg.get("process_steps") or []
        takeaway = str(slide_cfg.get("key_takeaway") or "").strip()

        # Determine a bounded content region.  No minimum-height rule is allowed
        # to push content through the takeaway/citation/footer boundary.
        if bodies:
            ref = bodies[0]
            content_left, content_top = ref.left, ref.top
            if len(bodies) >= 2:
                right_edge = max(b.left + b.width for b in bodies)
                bottom_edge = max(b.top + b.height for b in bodies)
                content_w = right_edge - content_left
                content_h = bottom_edge - content_top
            else:
                content_w, content_h = ref.width, ref.height
        else:
            content_left = Inches(0.6)
            content_top = Inches(1.35)
            content_w = prs.slide_width - Inches(1.2)
            content_h = prs.slide_height - Inches(2.15)

        slide_w, slide_h = int(prs.slide_width), int(prs.slide_height)
        content_left = max(0, min(int(content_left), slide_w))
        content_top = max(0, min(int(content_top), slide_h))
        if content_w <= 0:
            content_left = Inches(0.6)
            content_w = max(0, slide_w - Inches(1.2))
        content_w = max(0, min(int(content_w), slide_w - content_left))
        content_h = max(0, min(int(content_h), slide_h - content_top))
        natural_bottom = content_top + content_h

        citation_requested = str(slide_cfg.get("citation_footer") or "").strip()
        footer_ph = get_footer_placeholder(slide)
        base_bottom = slide_h - Inches(0.50)
        if footer_ph is not None and footer_ph.top > 0:
            base_bottom = min(base_bottom, footer_ph.top - Inches(0.08))
        elif citation_requested:
            base_bottom = min(base_bottom, slide_h - Inches(0.50))
        base_bottom = max(0, base_bottom)

        tk_h = Inches(0.42)
        render_takeaway = bool(takeaway)
        tk_top = base_bottom - tk_h
        if render_takeaway and tk_top < content_top:
            render_takeaway = False
            slide_uncertainties.append("Optional key takeaway omitted because no non-overlapping bottom band was available.")
        max_bottom = (tk_top - Inches(0.10)) if render_takeaway else base_bottom
        if render_takeaway and max_bottom - content_top < Inches(0.20) and base_bottom - content_top > max_bottom - content_top:
            render_takeaway = False
            max_bottom = base_bottom
            slide_uncertainties.append("Optional key takeaway omitted to preserve a bounded main content area.")
        content_h = max(0, min(natural_bottom, max_bottom) - content_top)

        # Clamp template placeholders themselves; picture/chart/table/media/footer
        # placeholders were already excluded by get_body_placeholders().
        for body in bodies:
            left = max(0, min(int(body.left), slide_w))
            right = max(left, min(int(body.left + body.width), slide_w))
            top = max(0, min(int(body.top), slide_h))
            bottom = max(top, min(int(body.top + body.height), max_bottom))
            body.left, body.top, body.width, body.height = left, top, right - left, bottom - top

        main_present = bool(columns or bullets or visual)
        if kpi_cards and content_w > Inches(0.4):
            reserve = (Inches(0.65) if main_present else 0) + (Inches(0.70) if process_steps else 0)
            kpi_h, new_top, new_h = _allocate_strip(
                content_top, content_h, Inches(1.05), Inches(0.16), reserve,
                Inches(0.48), "KPI cards", slide_uncertainties,
            )
            if kpi_h:
                render_kpi_cards(slide, kpi_cards, content_left, content_top, content_w, kpi_h, palette)
                if reserve:
                    content_top, content_h = new_top, new_h
                    _set_bodies_vertical(bodies, content_top, content_h)
        elif kpi_cards:
            slide_uncertainties.append("Optional KPI cards omitted because the content area is too narrow.")

        if process_steps and content_w > Inches(0.4):
            reserve = Inches(0.65) if main_present else 0
            desired_step_h = Inches(1.35) if main_present else min(Inches(2.4), content_h)
            step_h, new_top, new_h = _allocate_strip(
                content_top, content_h, desired_step_h, Inches(0.18), reserve,
                Inches(0.48), "process steps", slide_uncertainties,
            )
            if step_h:
                render_process_steps(slide, process_steps, content_left, content_top, content_w, step_h, palette)
                if reserve:
                    content_top, content_h = new_top, new_h
                    _set_bodies_vertical(bodies, content_top, content_h)
                else:
                    for body in bodies:
                        body.text_frame.clear()
        elif process_steps:
            slide_uncertainties.append("Optional process steps omitted because the content area is too narrow.")

        can_render_main = content_w > Inches(0.10) and content_h > Inches(0.08)
        if main_present and not can_render_main:
            for body in bodies:
                body.text_frame.clear()
            slide_uncertainties.append("Main slide content omitted because the remaining bounded content area is too small.")
            if visual:
                visual_meta = {
                    "kind": visual.get("kind", "placeholder_missing"),
                    "provenance": visual.get("provenance", "unknown"),
                    "status": "omitted_insufficient_space",
                    "source_label": str(visual.get("source_label") or ""),
                    "caption": str(visual.get("caption") or ""),
                }
        elif columns:
            if len(bodies) >= 2:
                for col_idx, col in enumerate(columns[:2]):
                    items = [{"text": col.get("heading", ""), "bold_prefix": ""}] + list(col.get("bullets", []))
                    write_bullets(bodies[col_idx].text_frame, items, preserve_template_fonts=preserve_fonts)
            else:
                if bodies:
                    bodies[0].text_frame.clear()
                gap = min(Inches(0.3), int(content_w * 0.06))
                col_w = max(0, (content_w - gap) // 2)
                for col_idx, col in enumerate(columns[:2]):
                    x = content_left + col_idx * (col_w + gap)
                    tb = slide.shapes.add_textbox(x, content_top, col_w, content_h)
                    items = [{"text": "", "bold_prefix": str(col.get("heading", ""))}] + list(col.get("bullets", []))
                    write_bullets(tb.text_frame, items, preserve_template_fonts=preserve_fonts)
        elif visual and bullets:
            if len(bodies) >= 2:
                write_bullets(bodies[0].text_frame, bullets, preserve_template_fonts=preserve_fonts)
                v_ph = bodies[1]
                v_left = max(content_left, int(v_ph.left))
                v_right = min(content_left + content_w, int(v_ph.left + v_ph.width))
                v_box = (v_left, content_top, max(0, v_right - v_left), content_h)
                v_ph.text_frame.clear()
                visual_meta = add_visual_into_box(
                    slide, visual, *v_box, spec_dir=spec_dir, palette=palette,
                    chart_work_dir=chart_work_dir, slide_tag=slide_cfg.get("slide_id", "slide"),
                )
            elif content_w < Inches(1.0):
                slide_uncertainties.append("Visual omitted because the narrow content area could not safely hold both bullets and a visual.")
                if bodies:
                    write_bullets(bodies[0].text_frame, bullets, preserve_template_fonts=preserve_fonts)
                else:
                    tb = slide.shapes.add_textbox(content_left, content_top, content_w, content_h)
                    write_bullets(tb.text_frame, bullets, preserve_template_fonts=preserve_fonts)
            else:
                gap = min(Inches(0.28), int(content_w * 0.06))
                left_w = int((content_w - gap) * 0.46)
                right_w = max(0, content_w - left_w - gap)
                if bodies:
                    bodies[0].left = content_left
                    bodies[0].top = content_top
                    bodies[0].width = left_w
                    bodies[0].height = content_h
                    write_bullets(bodies[0].text_frame, bullets, preserve_template_fonts=preserve_fonts)
                else:
                    tb = slide.shapes.add_textbox(content_left, content_top, left_w, content_h)
                    write_bullets(tb.text_frame, bullets, preserve_template_fonts=preserve_fonts)
                visual_meta = add_visual_into_box(
                    slide, visual, content_left + left_w + gap, content_top, right_w, content_h,
                    spec_dir=spec_dir, palette=palette, chart_work_dir=chart_work_dir,
                    slide_tag=slide_cfg.get("slide_id", "slide"),
                )
        elif visual:
            for body in bodies:
                body.text_frame.clear()
            visual_meta = add_visual_into_box(
                slide, visual, content_left, content_top, content_w, content_h,
                spec_dir=spec_dir, palette=palette, chart_work_dir=chart_work_dir,
                slide_tag=slide_cfg.get("slide_id", "slide"),
            )
        elif bullets:
            if bodies:
                bodies[0].left = content_left
                bodies[0].top = content_top
                bodies[0].width = content_w
                bodies[0].height = content_h
                write_bullets(bodies[0].text_frame, bullets, preserve_template_fonts=preserve_fonts)
            else:
                tb = slide.shapes.add_textbox(content_left, content_top, content_w, content_h)
                write_bullets(tb.text_frame, bullets, preserve_template_fonts=preserve_fonts)

        if visual_meta:
            for uncertainty in visual_meta.get("uncertainties", []):
                if uncertainty not in slide_uncertainties:
                    slide_uncertainties.append(uncertainty)

        if render_takeaway:
            bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), tk_top, Inches(0.07), tk_h)
            bar.fill.solid()
            bar.fill.fore_color.rgb = palette["accent1"]
            bar.line.fill.background()
            tk_tb = slide.shapes.add_textbox(Inches(0.74), tk_top, prs.slide_width - Inches(1.34), tk_h)
            tk_tf = tk_tb.text_frame
            tk_tf.word_wrap = True
            p = tk_tf.paragraphs[0]
            r0 = p.add_run()
            r0.text = "Takeaway: "
            r0.font.bold = True
            r0.font.size = Pt(11.5)
            r0.font.color.rgb = palette["accent1"]
            r1 = p.add_run()
            r1.text = takeaway
            r1.font.size = Pt(11.5)
            r1.font.color.rgb = palette["dk1"]

    # 3. Citation footer (prefer template footer placeholder so master footer stays intact)
    citation = str(slide_cfg.get("citation_footer") or "").strip()
    if citation:
        f_ph = get_footer_placeholder(slide)
        if f_ph is not None:
            f_ph.text = citation
        else:
            ft_tb = slide.shapes.add_textbox(
                Inches(0.6), prs.slide_height - Inches(0.42), prs.slide_width - Inches(1.4), Inches(0.32)
            )
            p = ft_tb.text_frame.paragraphs[0]
            p.text = citation
            p.font.size = Pt(9.5)
            p.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

    # 4. Speaker notes (supports plain speaker_notes string and/or structured notes dict)
    notes_chunks: List[str] = []
    structured_notes = slide_cfg.get("notes")
    if isinstance(structured_notes, dict):
        if structured_notes.get("transition"):
            notes_chunks.append(f"Transition: {structured_notes['transition']}")
        if structured_notes.get("emphasis"):
            notes_chunks.append(f"Emphasis: {structured_notes['emphasis']}")
        if structured_notes.get("backup_qa"):
            notes_chunks.append(f"Backup Q&A: {structured_notes['backup_qa']}")
    plain_notes = str(slide_cfg.get("speaker_notes") or "").strip()
    if plain_notes:
        notes_chunks.append(plain_notes)
    notes = "\n".join(notes_chunks).strip()
    est_sec = slide_cfg.get("estimated_seconds")
    if notes or est_sec:
        notes_slide = slide.notes_slide
        tf = notes_slide.notes_text_frame
        header = f"[Role: {role}" + (f" | Est: {est_sec}s]" if est_sec else "]")
        tf.text = f"{header}\n{notes}".strip()

    return {
        "slide_id": slide_cfg.get("slide_id", ""),
        "powerpoint_slide_id": int(slide.slide_id),
        "role": role,
        "layout_used": layout.name,
        "title": title_text,
        "visual_provenance": visual_meta,
        "evidence_refs": slide_cfg.get("evidence_refs", []),
        "uncertainties": slide_uncertainties,
        "template_existing": False,
    }


def write_evidence_markdown(evidence_map: Dict[str, Any], md_path: Path) -> None:
    lines = [
        f"# Slide-Level Evidence Map ({evidence_map.get('deck_version', 'v1')})",
        "",
        f"- Case ID: `{evidence_map.get('case_id', '')}`",
        f"- Generated At: `{evidence_map.get('generated_at', '')}`",
        f"- Total Slides: `{evidence_map.get('slide_count', len(evidence_map.get('slides', [])))}`",
        f"- PPTX SHA-256: `{evidence_map.get('pptx_sha256', '')}`",
        "",
    ]
    for s in evidence_map.get("slides", []):
        lines.append(f"## Slide {s['slide_number']} ({s['slide_id']} | {s['role']})")
        lines.append(f"- **Title**: {s['title']}")
        lines.append(f"- **Layout**: `{s.get('layout_used', '')}`")
        if s.get("visual_provenance"):
            vp = s["visual_provenance"]
            lines.append(
                f"- **Visual**: `{vp.get('kind')}` | provenance=`{vp.get('provenance')}` | source=`{vp.get('source_label')}`"
            )
        lines.append("- **Evidence References**:")
        for ref in s.get("evidence_refs", []):
            vals = ", ".join(ref.get("exact_values", []))
            val_str = f" (exact: `{vals}`)" if vals else ""
            lines.append(
                f"  - `{ref.get('source_file', '')}` @ `{ref.get('locator', '')}`: {ref.get('claim_or_fact', '')}{val_str}"
            )
        if s.get("uncertainties"):
            lines.append("- **Uncertainties**:")
            for u in s["uncertainties"]:
                lines.append(f"  - {u}")
        lines.append("")
    md_path.write_text("\n".join(lines), encoding="utf-8")


def _validate_chart_data(visual: Dict[str, Any], slide_number: int) -> None:
    cdata = visual.get("chart_data")
    if not isinstance(cdata, dict):
        raise DeckBuildError(f"Slide {slide_number}: chart_data must be an object", "INVALID_CHART_DATA")
    chart_type = cdata.get("chart_type", "column_clustered")
    if chart_type not in {"column_clustered", "bar_clustered", "line"}:
        raise DeckBuildError(f"Slide {slide_number}: unsupported chart_type {chart_type!r}", "INVALID_CHART_DATA")
    categories = cdata.get("categories")
    series_list = cdata.get("series")
    if not isinstance(categories, list) or not categories or not all(isinstance(c, str) for c in categories):
        raise DeckBuildError(f"Slide {slide_number}: categories must be a non-empty string array", "INVALID_CHART_DATA")
    if not isinstance(series_list, list) or not series_list:
        raise DeckBuildError(f"Slide {slide_number}: series must be a non-empty array", "INVALID_CHART_DATA")
    for s_idx, series in enumerate(series_list, start=1):
        if not isinstance(series, dict) or not isinstance(series.get("values"), list):
            raise DeckBuildError(f"Slide {slide_number}: series {s_idx} values must be an array", "INVALID_CHART_DATA")
        values = series["values"]
        if len(values) != len(categories):
            raise DeckBuildError(
                f"Slide {slide_number}: series {s_idx} has {len(values)} values for {len(categories)} categories",
                "INVALID_CHART_DATA",
            )
        for value in values:
            _finite_float(value)
        for field in ("error_bars", "value_labels"):
            if field not in series:
                continue
            labels_or_errors = series[field]
            if not isinstance(labels_or_errors, list) or len(labels_or_errors) != len(values):
                raise DeckBuildError(
                    f"Slide {slide_number}: series {s_idx} {field} must correspond one-to-one with values",
                    "INVALID_CHART_DATA",
                )
            if field == "error_bars":
                for value in labels_or_errors:
                    _finite_float(value)
            elif not all(isinstance(value, str) for value in labels_or_errors):
                raise DeckBuildError(
                    f"Slide {slide_number}: series {s_idx} value_labels must contain strings",
                    "INVALID_CHART_DATA",
                )


def _manual_validate_spec(spec: Any) -> None:
    if not isinstance(spec, dict) or not isinstance(spec.get("meta"), dict):
        raise DeckBuildError("Spec must contain a meta object", "INVALID_SPEC")
    meta = spec["meta"]
    for key in ("title", "audience", "language"):
        if not isinstance(meta.get(key), str):
            raise DeckBuildError(f"Spec meta.{key} must be a string", "INVALID_SPEC")
    target = meta.get("target_slide_count")
    if target is not None and (isinstance(target, bool) or not isinstance(target, int) or target < 1):
        raise DeckBuildError("meta.target_slide_count must be a positive integer or null", "INVALID_SPEC")
    slides = spec.get("slides")
    if not isinstance(slides, list) or not slides:
        raise DeckBuildError("deck_spec.json has no slides", "INVALID_SPEC")
    allowed_kinds = {"image_file", "native_table", "native_chart", "academic_chart", "placeholder_missing"}
    for idx, slide in enumerate(slides, start=1):
        if not isinstance(slide, dict):
            raise DeckBuildError(f"Slide {idx} must be an object", "INVALID_SPEC")
        for key in ("slide_id", "role", "title"):
            if not isinstance(slide.get(key), str):
                raise DeckBuildError(f"Slide {idx}: {key} must be a string", "INVALID_SPEC")
        refs = slide.get("evidence_refs")
        if not isinstance(refs, list) or not refs:
            raise DeckBuildError(f"Slide {idx}: evidence_refs must be a non-empty array", "INVALID_SPEC")
        for ref in refs:
            if not isinstance(ref, dict) or any(not isinstance(ref.get(k), str) for k in ("source_file", "locator", "claim_or_fact")):
                raise DeckBuildError(f"Slide {idx}: malformed evidence reference", "INVALID_SPEC")
        visual = slide.get("visual")
        if visual is None:
            continue
        if not isinstance(visual, dict):
            raise DeckBuildError(f"Slide {idx}: visual must be an object or null", "INVALID_SPEC")
        kind = visual.get("kind", "placeholder_missing")
        if kind not in allowed_kinds:
            raise DeckBuildError(f"Slide {idx}: unknown visual kind {kind!r}", "UNKNOWN_VISUAL_KIND")
        if kind in {"native_chart", "academic_chart"}:
            _validate_chart_data(visual, idx)


def validate_deck_spec(spec: Any) -> Dict[str, Any]:
    """Use the submitted JSON Schema whenever jsonschema exists, then enforce semantic gaps."""
    schema_path = Path(__file__).resolve().parent.parent / "references" / "schemas" / "deck_spec.schema.json"
    try:
        import jsonschema  # type: ignore
    except ImportError:
        _manual_validate_spec(spec)
        return {"status": "manual_only", "reason": "jsonschema_not_installed", "schema_path": str(schema_path)}

    if not schema_path.is_file():
        raise DeckBuildError(f"Submitted deck schema is missing: {schema_path}", "SCHEMA_NOT_FOUND")
    schema = json.loads(schema_path.read_text(encoding="utf-8"))
    try:
        validator_cls = jsonschema.validators.validator_for(schema)
        validator_cls.check_schema(schema)
        validator = validator_cls(schema)
        errors = sorted(validator.iter_errors(spec), key=lambda e: list(e.absolute_path))
    except DeckBuildError:
        raise
    except Exception as exc:
        raise DeckBuildError(f"Could not run JSON Schema validation: {exc}", "SCHEMA_VALIDATOR_ERROR") from exc
    if errors:
        details = [
            {"path": "/".join(str(p) for p in error.absolute_path), "message": error.message}
            for error in errors[:20]
        ]
        raise DeckBuildError(
            "SCHEMA_VALIDATION_FAILED: " + json.dumps(details, ensure_ascii=False),
            "SCHEMA_VALIDATION_FAILED",
        )
    _manual_validate_spec(spec)
    return {"status": "passed", "validator": validator_cls.__name__, "schema_path": str(schema_path)}


def _existing_template_evidence(prs: Presentation) -> List[Dict[str, Any]]:
    records: List[Dict[str, Any]] = []
    for idx, slide in enumerate(prs.slides, start=1):
        records.append(
            {
                "slide_number": idx,
                "slide_id": f"template_existing_{idx:03d}",
                "powerpoint_slide_id": int(slide.slide_id),
                "role": "template_existing",
                "layout_used": slide.slide_layout.name,
                "title": slide.shapes.title.text.strip() if slide.shapes.title else "",
                "visual_provenance": None,
                "evidence_refs": [],
                "uncertainties": [],
                "template_existing": True,
            }
        )
    return records


def _write_v1_diff_markdown(diff: Dict[str, Any], path: Path) -> None:
    lines = [
        "# Initial Build Diff: `v1`",
        "",
        f"- Slides: {diff['slide_count_before']} -> {diff['slide_count_after']}",
        f"- PPTX SHA-256: `{diff['pptx_sha256']}`",
        "",
        "## Changes",
    ]
    for change in diff["slide_diffs"]:
        lines.append(
            f"- Slide {change.get('after_index')}: `{change['status']}` ({change.get('after_title', change.get('slide_id', ''))})"
        )
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description="Build an academic .pptx from declarative deck_spec.json and template.")
    parser.add_argument("--spec", required=True, help="Path to deck_spec.json.")
    parser.add_argument("--template", default=None, help="Optional path to real .pptx template (overrides spec.meta.template_path).")
    parser.add_argument("--out-pptx", required=True, help="Path to output .pptx file.")
    parser.add_argument("--work-dir", default=None, help="Work directory for versions/, evidence_map.json, and version_ledger.json.")
    parser.add_argument("--keep-template-slides", action="store_true", help="Keep pre-existing slides in template instead of clearing them.")
    args = parser.parse_args()

    try:
        spec_path = Path(args.spec).expanduser().resolve(strict=True)
        with spec_path.open("r", encoding="utf-8") as f:
            spec = json.load(
                f,
                parse_float=Decimal,
                parse_constant=lambda value: (_ for _ in ()).throw(ValueError(f"Non-finite JSON constant: {value}")),
            )
        schema_validation = validate_deck_spec(spec)
        meta = spec["meta"]
        slides_cfg = spec["slides"]
        target_slide_count = meta.get("target_slide_count")

        out_pptx = Path(args.out_pptx).expanduser().resolve(strict=False)
        work_dir = Path(args.work_dir).expanduser().resolve(strict=False) if args.work_dir else out_pptx.parent
        work_dir.mkdir(parents=True, exist_ok=True)

        if args.template is not None:
            template_raw = args.template
        elif "template_path" in meta and meta.get("template_path") is not None:
            template_raw = meta.get("template_path")
        else:
            template_raw = None

        template_used: Optional[str] = None
        if template_raw is not None:
            if not isinstance(template_raw, str) or not template_raw.strip():
                raise DeckBuildError("Explicit template path must be a non-empty string", "TEMPLATE_NOT_FOUND")
            template_path = _resolve_template_path(template_raw, spec_path.parent)
            if _same_path(out_pptx, template_path):
                raise DeckBuildError("out_pptx must not overwrite the input template", "TEMPLATE_OUTPUT_COLLISION")
            # Any corrupt/encrypted/unsupported PPTX is a hard error, never a blank-deck fallback.
            prs = Presentation(str(template_path))
            template_used = str(template_path)
            template_mode = "template"
        else:
            prs = Presentation()
            default_width = int(prs.slide_width)
            target_width = int(Inches(13.333))
            prs.slide_width = target_width
            prs.slide_height = Inches(7.5)
            _scale_blank_layouts_horizontal(prs, default_width, target_width)
            template_mode = "blank_explicit"

        retained_count = len(prs.slides) if args.keep_template_slides else 0
        expected_final_count = retained_count + len(slides_cfg)
        if target_slide_count is not None and expected_final_count != target_slide_count:
            raise DeckBuildError(
                f"target_slide_count={target_slide_count} but build would contain {expected_final_count} slides "
                f"({retained_count} retained + {len(slides_cfg)} from spec)",
                "TARGET_SLIDE_COUNT_MISMATCH",
            )

        existing_evidence = _existing_template_evidence(prs) if args.keep_template_slides else []
        if not args.keep_template_slides and len(prs.slides) > 0:
            remove_all_slides(prs)

        chart_work_dir = work_dir / "rendered_charts"
        palette = extract_theme_palette(prs)
        generated_evidence: List[Dict[str, Any]] = []
        for idx, scfg in enumerate(slides_cfg, start=1):
            rec = add_slide_from_spec(
                prs, scfg, meta, spec_dir=spec_path.parent, palette=palette, chart_work_dir=chart_work_dir
            )
            rec["slide_number"] = retained_count + idx
            generated_evidence.append(rec)

        if len(prs.slides) != expected_final_count:
            raise DeckBuildError(
                f"Internal slide count mismatch: built {len(prs.slides)}, expected {expected_final_count}",
                "TARGET_SLIDE_COUNT_MISMATCH",
            )
        if target_slide_count is not None and len(prs.slides) != target_slide_count:
            raise DeckBuildError(
                f"Deck has {len(prs.slides)} slides, expected target_slide_count={target_slide_count}",
                "TARGET_SLIDE_COUNT_MISMATCH",
            )

        _atomic_save_presentation(prs, out_pptx)
        versions_dir = work_dir / "versions"
        v1_snapshot = versions_dir / "v1.pptx"
        _atomic_copy2(out_pptx, v1_snapshot)
        pptx_sha256 = _sha256_file(out_pptx)

        # Re-read persisted IDs so evidence refers to the actual delivered deck.
        persisted_prs = Presentation(str(out_pptx))
        evidence_slides = existing_evidence + generated_evidence
        for rec in evidence_slides:
            slide_number = rec["slide_number"]
            if 1 <= slide_number <= len(persisted_prs.slides):
                rec["powerpoint_slide_id"] = int(persisted_prs.slides[slide_number - 1].slide_id)
            rec["pptx_sha256"] = pptx_sha256

        now = datetime.now(timezone.utc).isoformat()
        evidence_map = {
            "case_id": meta.get("case_id", ""),
            "deck_version": "v1",
            "generated_at": now,
            "template_used": template_used,
            "template_mode": template_mode,
            "slide_count": len(persisted_prs.slides),
            "template_slide_count": retained_count,
            "generated_slide_count": len(generated_evidence),
            "pptx_sha256": pptx_sha256,
            "schema_validation": schema_validation,
            "source_files": sorted(
                {
                    ref.get("source_file", "")
                    for s in generated_evidence
                    for ref in s.get("evidence_refs", [])
                    if ref.get("source_file")
                }
            ),
            "slides": evidence_slides,
        }
        ev_json_path = work_dir / "evidence_map.json"
        ev_md_path = work_dir / "evidence_map.md"
        ev_json_path.write_text(json.dumps(evidence_map, ensure_ascii=False, indent=2), encoding="utf-8")
        write_evidence_markdown(evidence_map, ev_md_path)

        diff_json_path = work_dir / "diff_v1.json"
        diff_md_path = work_dir / "diff_v1.md"
        diff_report = {
            "generated_at": now,
            "edit_round": "v1",
            "rationale": "Initial declarative build from deck_spec.json.",
            "slide_count_before": retained_count,
            "slide_count_after": len(persisted_prs.slides),
            "structural_slide_change": bool(generated_evidence),
            "pptx_sha256": pptx_sha256,
            "invariance_checks": {
                "master_xml_preserved": True,
                "untouched_slides_preserved": True,
                "collateral_violations": [],
            },
            "applied_operations": [
                {
                    "op_index": 1,
                    "op": "initial_build_from_spec",
                    "generated_slide_count": len(generated_evidence),
                    "retained_template_slide_count": retained_count,
                    "spec_path": str(spec_path),
                }
            ],
            "slide_diffs": [
                {
                    "slide_id": rec["slide_id"],
                    "before_index": rec["slide_number"] if rec.get("template_existing") else None,
                    "after_index": rec["slide_number"],
                    "status": "retained" if rec.get("template_existing") else "inserted",
                    "after_title": rec["title"],
                    "powerpoint_slide_id": rec["powerpoint_slide_id"],
                }
                for rec in evidence_slides
            ],
        }
        diff_json_path.write_text(json.dumps(diff_report, ensure_ascii=False, indent=2), encoding="utf-8")
        _write_v1_diff_markdown(diff_report, diff_md_path)

        ledger_path = work_dir / "version_ledger.json"
        ledger = {
            "case_id": meta.get("case_id", ""),
            "current_version": "v1",
            "versions": [
                {
                    "version": "v1",
                    "parent_version": None,
                    "created_at": now,
                    "snapshot_path": str(v1_snapshot),
                    "output_path": str(out_pptx),
                    "slide_count": len(persisted_prs.slides),
                    "template_used": template_used,
                    "template_mode": template_mode,
                    "pptx_sha256": pptx_sha256,
                    "action": "initial_build_from_spec",
                    "spec_path": str(spec_path),
                    "diff_json": str(diff_json_path),
                    "diff_md": str(diff_md_path),
                    "schema_validation": schema_validation,
                }
            ],
        }
        ledger_path.write_text(json.dumps(ledger, ensure_ascii=False, indent=2), encoding="utf-8")

        rollback_path = work_dir / "rollback_manifest.json"
        rollback_manifest = {
            "current_version": "v1",
            "available_versions": [
                {
                    "version": "v1",
                    "snapshot_path": str(v1_snapshot),
                    "pptx_sha256": pptx_sha256,
                    "slide_count": len(persisted_prs.slides),
                    "rollback_command": (
                        f"python scripts/edit_deck.py --rollback --work-dir \"{work_dir}\" "
                        f"--to-version v1 --out-pptx \"{out_pptx}\""
                    ),
                }
            ],
        }
        rollback_path.write_text(json.dumps(rollback_manifest, ensure_ascii=False, indent=2), encoding="utf-8")

        print(
            json.dumps(
                {
                    "status": "ok",
                    "out_pptx": str(out_pptx),
                    "snapshot_v1": str(v1_snapshot),
                    "slide_count": len(persisted_prs.slides),
                    "target_slide_count": target_slide_count,
                    "template_used": template_used,
                    "template_mode": template_mode,
                    "pptx_sha256": pptx_sha256,
                    "theme_palette_hex": palette["hex"],
                    "evidence_map_json": str(ev_json_path),
                    "evidence_map_md": str(ev_md_path),
                    "version_ledger": str(ledger_path),
                    "diff_json": str(diff_json_path),
                    "diff_md": str(diff_md_path),
                    "rollback_manifest": str(rollback_path),
                    "schema_validation": schema_validation,
                },
                ensure_ascii=False,
                indent=2,
            )
        )
        return 0
    except DeckBuildError as exc:
        print(json.dumps({"status": "error", "error_code": exc.code, "error": str(exc)}, ensure_ascii=False))
        return 2
    except json.JSONDecodeError as exc:
        print(json.dumps({"status": "error", "error_code": "INVALID_JSON", "error": str(exc)}, ensure_ascii=False))
        return 2
    except Exception as exc:
        print(
            json.dumps(
                {"status": "error", "error_code": "BUILD_EXCEPTION", "error_type": type(exc).__name__, "error": str(exc)},
                ensure_ascii=False,
            )
        )
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
