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
import json
import re
import shutil
import tempfile
from datetime import datetime, timezone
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
            vals = [float(v) for v in s.get("values", [])]
            errs = s.get("error_bars")
            col = colors[idx % len(colors)]
            if errs and len(errs) == len(vals):
                ax.errorbar(x, vals, yerr=[float(e) for e in errs], marker="o", linewidth=2.2, capsize=4, label=str(s.get("name", f"S{idx+1}")), color=col)
            else:
                ax.plot(x, vals, marker="o", linewidth=2.2, label=str(s.get("name", f"S{idx+1}")), color=col)
            for xi, yi in zip(x, vals):
                ax.annotate(f"{yi:g}", (xi, yi), textcoords="offset points", xytext=(0, 6), ha="center", fontsize=8.5, color="#222222")
        ax.set_xticks(x)
        ax.set_xticklabels(categories, fontsize=9.5)
    elif chart_type == "bar_clustered":
        bar_h = min(0.72 / max(1, n_ser), 0.36)
        for idx, s in enumerate(series_list):
            vals = [float(v) for v in s.get("values", [])]
            errs = s.get("error_bars")
            col = colors[idx % len(colors)]
            offsets = [xi + (idx - (n_ser - 1) / 2.0) * bar_h for xi in x]
            kwargs: Dict[str, Any] = {"height": bar_h * 0.9, "label": str(s.get("name", f"S{idx+1}")), "color": col}
            if errs and len(errs) == len(vals):
                kwargs["xerr"] = [float(e) for e in errs]
                kwargs["capsize"] = 3
            bars = ax.barh(offsets, vals, **kwargs)
            for b, v in zip(bars, vals):
                ax.text(b.get_width() + max(vals) * 0.015, b.get_y() + b.get_height() / 2.0, f"{v:g}", va="center", fontsize=8.5, color="#222222")
        ax.set_yticks(x)
        ax.set_yticklabels(categories, fontsize=9.5)
        ax.invert_yaxis()
    else:
        bar_w = min(0.72 / max(1, n_ser), 0.42)
        for idx, s in enumerate(series_list):
            vals = [float(v) for v in s.get("values", [])]
            errs = s.get("error_bars")
            col = colors[idx % len(colors)]
            offsets = [xi + (idx - (n_ser - 1) / 2.0) * bar_w for xi in x]
            kwargs = {"width": bar_w * 0.9, "label": str(s.get("name", f"S{idx+1}")), "color": col}
            if errs and len(errs) == len(vals):
                kwargs["yerr"] = [float(e) for e in errs]
                kwargs["capsize"] = 3
            bars = ax.bar(offsets, vals, **kwargs)
            ymax = max(vals) if vals else 1.0
            for b, v in zip(bars, vals):
                ax.text(b.get_x() + b.get_width() / 2.0, b.get_height() + ymax * 0.02, f"{v:g}", ha="center", va="bottom", fontsize=8.5, color="#222222")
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
    title_ph = slide.shapes.title
    bodies: List[Any] = []
    skip_types = {
        PP_PLACEHOLDER.TITLE,
        PP_PLACEHOLDER.CENTER_TITLE,
        PP_PLACEHOLDER.SUBTITLE,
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
            ptype = None
        if ptype in skip_types:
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
    """Render an image, native table, native chart, or honest missing-figure box inside bounds."""
    kind = visual.get("kind", "placeholder_missing")
    caption = str(visual.get("caption") or "").strip()
    source_label = str(visual.get("source_label") or "").strip()

    caption_h = Inches(0.42) if caption else 0
    content_h = max(Inches(1.0), box_h - caption_h - Inches(0.06))
    result_meta: Dict[str, Any] = {
        "kind": kind,
        "provenance": visual.get("provenance", "unknown"),
        "source_label": source_label,
        "caption": caption,
        "status": "inserted",
    }

    if kind == "image_file":
        raw_path = visual.get("path")
        img_path = Path(raw_path) if raw_path else None
        if img_path and not img_path.is_absolute() and not img_path.exists():
            alt = spec_dir / img_path
            if alt.exists():
                img_path = alt
        if img_path and img_path.exists():
            l, t, w, h = fit_image_box(img_path, box_left, box_top, box_w, content_h)
            slide.shapes.add_picture(str(img_path), l, t, width=w, height=h)
            result_meta["resolved_path"] = str(img_path)
        else:
            kind = "placeholder_missing"
            result_meta["status"] = "missing_file_fallback"
            result_meta["missing_path"] = str(raw_path)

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

    if kind == "native_chart":
        cdata = visual.get("chart_data") or {}
        categories = cdata.get("categories") or []
        series_list = cdata.get("series") or []
        chart_type_map = {
            "column_clustered": XL_CHART_TYPE.COLUMN_CLUSTERED,
            "bar_clustered": XL_CHART_TYPE.BAR_CLUSTERED,
            "line": XL_CHART_TYPE.LINE_MARKERS,
        }
        xl_type = chart_type_map.get(cdata.get("chart_type", "column_clustered"), XL_CHART_TYPE.COLUMN_CLUSTERED)
        if categories and series_list:
            chart_data = CategoryChartData()
            chart_data.categories = categories
            for s in series_list:
                chart_data.add_series(str(s.get("name", "Series")), [float(v) for v in s.get("values", [])])
            chart_shape = slide.shapes.add_chart(xl_type, box_left, box_top, box_w, content_h, chart_data)
            chart = chart_shape.chart
            chart.has_legend = len(series_list) > 1
            if cdata.get("unit"):
                try:
                    chart.value_axis.axis_title.text_frame.text = str(cdata["unit"])
                except Exception:
                    pass
        else:
            kind = "placeholder_missing"
            result_meta["status"] = "empty_chart_fallback"

    if kind == "placeholder_missing":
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

    if caption:
        cap_tb = slide.shapes.add_textbox(box_left, box_top + content_h + Inches(0.04), box_w, caption_h)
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

    # 1. Title
    title_text = str(slide_cfg.get("title", "")).strip()
    if slide.shapes.title is not None:
        slide.shapes.title.text = title_text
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
        if sub_ph is not None and sub_text:
            sub_ph.text = sub_text
        elif sub_text:
            tb = slide.shapes.add_textbox(Inches(0.8), Inches(2.8), prs.slide_width - Inches(1.6), Inches(1.8))
            tb.text_frame.word_wrap = True
            tb.text_frame.text = sub_text
    else:
        bodies = get_body_placeholders(slide)
        bullets = slide_cfg.get("bullets") or []
        columns = slide_cfg.get("columns") or []
        visual = slide_cfg.get("visual")
        kpi_cards = slide_cfg.get("kpi_cards") or []
        process_steps = slide_cfg.get("process_steps") or []
        takeaway = str(slide_cfg.get("key_takeaway") or "").strip()

        # Determine safe content bounding box from template placeholder or slide geometry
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

        # Reserve bottom band for key_takeaway so content NEVER overlaps it!
        tk_h = Inches(0.42)
        tk_top = prs.slide_height - Inches(0.92)
        if takeaway:
            max_bottom = tk_top - Inches(0.10)
            if content_top + content_h > max_bottom:
                content_h = max(Inches(1.5), max_bottom - content_top)
                for b in bodies:
                    bl, bt, bw, bh = b.left, b.top, b.width, b.height
                    if bt + bh > max_bottom:
                        b.left, b.top, b.width, b.height = bl, bt, bw, max(Inches(1.2), max_bottom - bt)

        # Render optional KPI cards strip at top of content area and shift remaining content downward
        if kpi_cards:
            kpi_h = Inches(1.05)
            render_kpi_cards(slide, kpi_cards, content_left, content_top, content_w, kpi_h, palette)
            shift = kpi_h + Inches(0.16)
            content_top = content_top + shift
            content_h = max(Inches(1.2), content_h - shift)
            for b in bodies:
                bl, _, bw, _ = b.left, b.top, b.width, b.height
                b.left, b.top, b.width, b.height = bl, content_top, bw, content_h

        # Render optional horizontal process_steps pipeline strip
        if process_steps:
            step_h = Inches(1.35) if (bullets or visual) else min(Inches(2.4), content_h)
            render_process_steps(slide, process_steps, content_left, content_top, content_w, step_h, palette)
            if bullets or visual:
                shift = step_h + Inches(0.18)
                content_top = content_top + shift
                content_h = max(Inches(1.0), content_h - shift)
                for b in bodies:
                    bl, _, bw, _ = b.left, b.top, b.width, b.height
                    b.left, b.top, b.width, b.height = bl, content_top, bw, content_h
            else:
                for b in bodies:
                    b.text_frame.clear()

        if columns:
            if len(bodies) >= 2:
                for col_idx, col in enumerate(columns[:2]):
                    items = [{"text": col.get("heading", ""), "bold_prefix": ""}] + list(col.get("bullets", []))
                    write_bullets(bodies[col_idx].text_frame, items, preserve_template_fonts=preserve_fonts)
            else:
                # Clear single body placeholder text and split cleanly inside its exact bounds
                if bodies:
                    bodies[0].text_frame.clear()
                gap = Inches(0.3)
                col_w = (content_w - gap) // 2
                for col_idx, col in enumerate(columns[:2]):
                    x = content_left + col_idx * (col_w + gap)
                    tb = slide.shapes.add_textbox(x, content_top, col_w, content_h)
                    items = [{"text": "", "bold_prefix": str(col.get("heading", ""))}] + list(col.get("bullets", []))
                    write_bullets(tb.text_frame, items, preserve_template_fonts=preserve_fonts)
        elif visual and bullets:
            if len(bodies) >= 2:
                write_bullets(bodies[0].text_frame, bullets, preserve_template_fonts=preserve_fonts)
                v_ph = bodies[1]
                v_box = (v_ph.left, v_ph.top, v_ph.width, v_ph.height)
                v_ph.text_frame.clear()
                visual_meta = add_visual_into_box(
                    slide, visual, *v_box, spec_dir=spec_dir, palette=palette, chart_work_dir=chart_work_dir, slide_tag=slide_cfg.get("slide_id", "slide")
                )
            else:
                gap = Inches(0.28)
                left_w = int(content_w * 0.46)
                right_w = content_w - left_w - gap
                if bodies:
                    bodies[0].width = left_w
                    write_bullets(bodies[0].text_frame, bullets, preserve_template_fonts=preserve_fonts)
                else:
                    tb = slide.shapes.add_textbox(content_left, content_top, left_w, content_h)
                    write_bullets(tb.text_frame, bullets, preserve_template_fonts=preserve_fonts)
                visual_meta = add_visual_into_box(
                    slide, visual, content_left + left_w + gap, content_top, right_w, content_h,
                    spec_dir=spec_dir, palette=palette, chart_work_dir=chart_work_dir, slide_tag=slide_cfg.get("slide_id", "slide"),
                )
        elif visual:
            if bodies:
                bodies[0].text_frame.clear()
            visual_meta = add_visual_into_box(
                slide, visual, content_left, content_top, content_w, content_h,
                spec_dir=spec_dir, palette=palette, chart_work_dir=chart_work_dir, slide_tag=slide_cfg.get("slide_id", "slide"),
            )
        elif bullets:
            if bodies:
                write_bullets(bodies[0].text_frame, bullets, preserve_template_fonts=preserve_fonts)
            else:
                tb = slide.shapes.add_textbox(content_left, content_top, content_w, content_h)
                write_bullets(tb.text_frame, bullets, preserve_template_fonts=preserve_fonts)

        # Optional key takeaway banner at bottom of content area (guaranteed non-overlapping)
        if takeaway:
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
        "role": role,
        "layout_used": layout.name,
        "title": title_text,
        "visual_provenance": visual_meta,
        "evidence_refs": slide_cfg.get("evidence_refs", []),
        "uncertainties": slide_cfg.get("uncertainties", []),
    }


def write_evidence_markdown(evidence_map: Dict[str, Any], md_path: Path) -> None:
    lines = [
        f"# Slide-Level Evidence Map ({evidence_map.get('deck_version', 'v1')})",
        "",
        f"- Case ID: `{evidence_map.get('case_id', '')}`",
        f"- Generated At: `{evidence_map.get('generated_at', '')}`",
        f"- Total Slides: `{len(evidence_map.get('slides', []))}`",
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


def main() -> int:
    parser = argparse.ArgumentParser(description="Build an academic .pptx from declarative deck_spec.json and template.")
    parser.add_argument("--spec", required=True, help="Path to deck_spec.json.")
    parser.add_argument("--template", default=None, help="Optional path to real .pptx template (overrides spec.meta.template_path).")
    parser.add_argument("--out-pptx", required=True, help="Path to output .pptx file.")
    parser.add_argument("--work-dir", default=None, help="Work directory for versions/, evidence_map.json, and version_ledger.json.")
    parser.add_argument("--keep-template-slides", action="store_true", help="Keep pre-existing slides in template instead of clearing them.")
    args = parser.parse_args()

    spec_path = Path(args.spec)
    spec = json.loads(spec_path.read_text(encoding="utf-8"))
    meta = spec.get("meta", {})
    slides_cfg = spec.get("slides", [])
    if not slides_cfg:
        print(json.dumps({"status": "error", "error": "deck_spec.json has no slides"}))
        return 2

    template_path_str = args.template or meta.get("template_path")
    template_used = None
    if template_path_str and Path(template_path_str).exists():
        prs = Presentation(str(template_path_str))
        template_used = str(template_path_str)
        if not args.keep_template_slides and len(prs.slides) > 0:
            remove_all_slides(prs)
    else:
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)

    out_pptx = Path(args.out_pptx)
    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    work_dir = Path(args.work_dir) if args.work_dir else out_pptx.parent
    chart_work_dir = work_dir / "rendered_charts"
    palette = extract_theme_palette(prs)

    evidence_slides: List[Dict[str, Any]] = []
    for idx, scfg in enumerate(slides_cfg, start=1):
        rec = add_slide_from_spec(
            prs, scfg, meta, spec_dir=spec_path.parent, palette=palette, chart_work_dir=chart_work_dir
        )
        rec["slide_number"] = idx
        evidence_slides.append(rec)

    prs.save(str(out_pptx))

    versions_dir = work_dir / "versions"
    versions_dir.mkdir(parents=True, exist_ok=True)
    v1_snapshot = versions_dir / "v1.pptx"
    shutil.copy2(out_pptx, v1_snapshot)

    now = datetime.now(timezone.utc).isoformat()
    evidence_map = {
        "case_id": meta.get("case_id", ""),
        "deck_version": "v1",
        "generated_at": now,
        "template_used": template_used,
        "source_files": sorted(
            {
                ref.get("source_file", "")
                for s in evidence_slides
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

    ledger_path = work_dir / "version_ledger.json"
    ledger = {
        "case_id": meta.get("case_id", ""),
        "current_version": "v1",
        "versions": [
            {
                "version": "v1",
                "created_at": now,
                "snapshot_path": str(v1_snapshot),
                "output_path": str(out_pptx),
                "slide_count": len(prs.slides),
                "template_used": template_used,
                "action": "initial_build_from_spec",
                "spec_path": str(spec_path),
            }
        ],
    }
    ledger_path.write_text(json.dumps(ledger, ensure_ascii=False, indent=2), encoding="utf-8")

    print(
        json.dumps(
            {
                "status": "ok",
                "out_pptx": str(out_pptx),
                "snapshot_v1": str(v1_snapshot),
                "slide_count": len(prs.slides),
                "template_used": template_used,
                "theme_palette_hex": palette["hex"],
                "evidence_map_json": str(ev_json_path),
                "evidence_map_md": str(ev_md_path),
                "version_ledger": str(ledger_path),
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
