#!/usr/bin/env python3
"""
Stage 4: Real Rendering (PDF + PNG + Contact Sheet) & Structural/Evidence QA Auditor.

Rendering is performed in a clean staging directory and atomically published only
when PDF and all per-slide PNGs pass count checks.  QA is deliberately lexical:
it can check numeric presence and provenance, but does not claim OCR or semantic
verification of scientific claims.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import math
import os
import re
import shutil
import subprocess
import tempfile
import time
from datetime import datetime, timezone
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Dict, Iterable, Iterator, List, Optional, Sequence, Tuple

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER


EMU_PER_INCH = 914400.0
SOURCE_TEXT_EXTENSIONS = {".txt", ".md", ".csv"}
NON_SOURCE_INVENTORY_NAMES = {
    "case.json", "task.md", "result.json", "intake_report.json", "qa_report.json",
    "version_ledger.json", "evidence_map.json", "rollback_manifest.json", "source_manifest.json",
}


def emu_to_in(val: Any) -> float:
    return float(val) / EMU_PER_INCH if val is not None else 0.0


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def find_soffice() -> Optional[str]:
    for cand in ("soffice", "libreoffice"):
        found = shutil.which(cand)
        if found:
            return found
    return None


class Deadline:
    """Optional monotonic total budget shared by render and pixel-audit subprocesses."""

    def __init__(self, seconds: Optional[float] = None) -> None:
        self.started = time.monotonic()
        self.at = self.started + seconds if seconds is not None and seconds > 0 else None

    def check(self) -> None:
        if self.at is not None and time.monotonic() >= self.at:
            raise TimeoutError("DEADLINE_EXCEEDED: verification total time budget exhausted.")

    def timeout(self, cap: Optional[float]) -> Optional[float]:
        self.check()
        if self.at is None:
            return cap
        remaining = max(0.001, self.at - time.monotonic())
        return min(cap, remaining) if cap is not None else remaining


def _png_page_num(png_path: Path) -> int:
    matches = re.findall(r"(\d+)", png_path.stem)
    return int(matches[-1]) if matches else 0


def _pdf_page_count(
    pdf_path: Path, deadline: Optional[Deadline] = None, timeout_seconds: float = 30
) -> Tuple[Optional[int], str, List[str]]:
    """Count real PDF pages, preferring pdfinfo, then PyMuPDF and pypdf."""
    errors: List[str] = []
    pdfinfo = shutil.which("pdfinfo")
    if pdfinfo:
        try:
            timeout = deadline.timeout(timeout_seconds) if deadline else timeout_seconds
            proc = subprocess.run(
                [pdfinfo, str(pdf_path)], capture_output=True, text=True, timeout=timeout, check=False
            )
            match = re.search(r"(?m)^Pages:\s*(\d+)\s*$", proc.stdout or "")
            if proc.returncode == 0 and match:
                return int(match.group(1)), "pdfinfo", errors
            errors.append(f"pdfinfo could not provide a page count: {(proc.stderr or proc.stdout).strip()[:240]}")
        except Exception as exc:
            errors.append(f"pdfinfo page-count fallback triggered: {exc}")

    try:
        import fitz  # type: ignore

        with fitz.open(str(pdf_path)) as doc:
            return int(doc.page_count), "PyMuPDF", errors
    except ImportError:
        pass
    except Exception as exc:
        errors.append(f"PyMuPDF page-count fallback triggered: {exc}")

    try:
        from pypdf import PdfReader  # type: ignore

        return len(PdfReader(str(pdf_path)).pages), "pypdf", errors
    except ImportError:
        pass
    except Exception as exc:
        errors.append(f"pypdf page-count fallback triggered: {exc}")
    return None, "unavailable", errors


def _png_info(paths: Sequence[Path]) -> List[Dict[str, Any]]:
    infos: List[Dict[str, Any]] = []
    for index, path in enumerate(paths, start=1):
        record: Dict[str, Any] = {
            "page": index,
            "slide": index,
            "path": str(path),
            "file_name": path.name,
            "bytes": path.stat().st_size,
            "sha256": sha256_file(path),
            "width_px": None,
            "height_px": None,
        }
        try:
            from PIL import Image  # type: ignore

            with Image.open(path) as im:
                record["width_px"], record["height_px"] = im.size
                im.verify()
        except Exception as exc:
            record["image_check_warning"] = str(exc)
        infos.append(record)
    return infos


def _standardize_png_names(paths: Sequence[Path], png_dir: Path) -> List[Path]:
    ordered = sorted(paths, key=_png_page_num)
    standardized: List[Path] = []
    # Two-phase rename avoids collisions even if a producer used similar names.
    temporary: List[Tuple[Path, Path]] = []
    for index, path in enumerate(ordered, start=1):
        intermediate = png_dir / f".page_{index:05d}_{time.time_ns()}.png"
        os.replace(path, intermediate)
        target = png_dir / f"slide_{index:03d}.png"
        temporary.append((intermediate, target))
        standardized.append(target)
    for intermediate, target in temporary:
        os.replace(intermediate, target)
    return standardized


def render_pptx_to_pdf_and_png(
    pptx_path: Path,
    render_dir: Path,
    dpi: int = 150,
    render_timeout: float = 120,
    raster_timeout: float = 90,
    expected_slide_count: Optional[int] = None,
    deadline: Optional[Deadline] = None,
    pptx_sha256: Optional[str] = None,
) -> Dict[str, Any]:
    """Render into a clean sibling staging directory, then publish atomically.

    An existing final render directory is quarantined before work starts and is
    discarded with the staging directory.  Thus a failed run cannot leave old
    PDF/PNG files looking like current output.
    """
    render_dir = render_dir.absolute()
    render_dir.parent.mkdir(parents=True, exist_ok=True)
    staging_root = Path(tempfile.mkdtemp(prefix=f".{render_dir.name}_staging_", dir=str(render_dir.parent)))
    stage = staging_root / "render"
    stage.mkdir()
    profile_dir = staging_root / "lo_profile"
    profile_dir.mkdir()
    result: Dict[str, Any] = {
        "render_status": "not_run",
        "published": False,
        "pptx_sha256": pptx_sha256,
        "pdf_path": None,
        "pdf_sha256": None,
        "pdf_page_count": None,
        "pdf_page_count_method": "not_run",
        "pdf_page_count_limited": False,
        "pptx_slide_count": expected_slide_count,
        "png_count": 0,
        "png_paths": [],
        "png_files": [],
        "contact_sheet_path": None,
        "render_timeout_seconds": render_timeout,
        "raster_timeout_seconds": raster_timeout,
        "errors": [],
        "warnings": [],
    }
    staged_pdf: Optional[Path] = None
    staged_pngs: List[Path] = []
    staged_contact: Optional[Path] = None

    try:
        if render_dir.exists() or render_dir.is_symlink():
            os.replace(render_dir, staging_root / "previous_render_quarantined")

        if expected_slide_count is None:
            expected_slide_count = len(Presentation(str(pptx_path)).slides)
            result["pptx_slide_count"] = expected_slide_count
        if not pptx_sha256:
            result["pptx_sha256"] = sha256_file(pptx_path)
        if deadline:
            deadline.check()

        soffice = find_soffice()
        if not soffice:
            result["render_status"] = "failed_no_soffice"
            result["errors"].append("LibreOffice (soffice/libreoffice) is not installed in PATH.")
            return result

        cmd = [
            soffice,
            f"-env:UserInstallation={profile_dir.as_uri()}",
            "--headless",
            "--norestore",
            "--convert-to",
            "pdf",
            "--outdir",
            str(stage),
            str(pptx_path),
        ]
        try:
            timeout = deadline.timeout(render_timeout) if deadline else render_timeout
            proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout, check=False)
        except subprocess.TimeoutExpired:
            result["render_status"] = "failed_render_timeout"
            result["errors"].append(f"LibreOffice render exceeded {render_timeout:g}s or the total deadline.")
            return result
        expected_pdf = stage / f"{pptx_path.stem}.pdf"
        if proc.returncode != 0 or not expected_pdf.is_file() or expected_pdf.stat().st_size == 0:
            result["render_status"] = "failed_soffice_convert"
            result["errors"].append(
                f"soffice exited {proc.returncode}: {(proc.stderr or proc.stdout).strip()[:500]}"
            )
            return result
        staged_pdf = expected_pdf
        result["pdf_sha256"] = sha256_file(staged_pdf)

        png_dir = stage / "slides_png"
        png_dir.mkdir()
        rasterized = False
        pdftoppm = shutil.which("pdftoppm")
        if pdftoppm:
            try:
                timeout = deadline.timeout(raster_timeout) if deadline else raster_timeout
                raster_proc = subprocess.run(
                    [pdftoppm, "-png", "-r", str(dpi), str(staged_pdf), str(png_dir / "page")],
                    capture_output=True,
                    text=True,
                    timeout=timeout,
                    check=False,
                )
                raw_pngs = sorted(png_dir.glob("page-*.png"), key=_png_page_num)
                if raster_proc.returncode == 0 and raw_pngs:
                    staged_pngs = _standardize_png_names(raw_pngs, png_dir)
                    rasterized = True
                else:
                    result["warnings"].append(
                        f"pdftoppm did not produce usable PNGs: {(raster_proc.stderr or '').strip()[:300]}"
                    )
            except subprocess.TimeoutExpired:
                result["warnings"].append(f"pdftoppm exceeded {raster_timeout:g}s; trying PyMuPDF fallback.")
            except Exception as exc:
                result["warnings"].append(f"pdftoppm exception; trying PyMuPDF fallback: {exc}")

        if not rasterized:
            try:
                import fitz  # type: ignore

                with fitz.open(str(staged_pdf)) as doc:
                    fallback_paths: List[Path] = []
                    for idx, page in enumerate(doc, start=1):
                        if deadline:
                            deadline.check()
                        out_png = png_dir / f"page-{idx:03d}.png"
                        pix = page.get_pixmap(dpi=dpi)
                        pix.save(str(out_png))
                        fallback_paths.append(out_png)
                if fallback_paths:
                    staged_pngs = _standardize_png_names(fallback_paths, png_dir)
                    rasterized = True
            except Exception as exc:
                result["warnings"].append(f"PyMuPDF rasterization fallback failed: {exc}")

        if not rasterized:
            result["render_status"] = "partial_pdf_only"
            result["errors"].append("PNG rasterization failed or produced zero pages; render was not published.")
            return result

        result["generated_png_count"] = len(staged_pngs)
        page_count, method, count_errors = _pdf_page_count(staged_pdf, deadline=deadline)
        result["warnings"].extend(count_errors)
        if page_count is None:
            # This is intentionally labelled limited: matching counts alone do not
            # prove PDF internal page structure without pdfinfo/a PDF library.
            page_count = len(staged_pngs)
            method = "pdftoppm_output_count_limited"
            result["pdf_page_count_limited"] = True
            result["warnings"].append(
                "PDF page count inferred only from rasterizer output; PPTX=PDF page equality is not independently verified."
            )
        result["pdf_page_count"] = page_count
        result["pdf_page_count_method"] = method

        png_infos = _png_info(staged_pngs)
        for info in png_infos:
            if info.get("image_check_warning"):
                result["errors"].append(
                    f"PNG page {info['page']} could not be decoded: {info['image_check_warning']}"
                )
        counts_match = expected_slide_count == page_count == len(staged_pngs)
        result["page_counts_match"] = bool(counts_match)
        if not counts_match:
            result["render_status"] = "failed_page_count_mismatch"
            result["errors"].append(
                f"PAGE_COUNT_MISMATCH: PPTX={expected_slide_count}, PDF={page_count}, PNG={len(staged_pngs)}; "
                "staging output was not published."
            )
            return result
        if result["errors"]:
            result["render_status"] = "failed_png_validation"
            return result

        # Optional contact sheet; inability to create one does not invalidate pages.
        try:
            from PIL import Image  # type: ignore

            with Image.open(staged_pngs[0]) as first:
                first_w, first_h = first.size
            thumb_w = 480
            thumb_h = max(1, int(thumb_w * first_h / max(1, first_w)))
            cols = min(3, len(staged_pngs))
            rows = math.ceil(len(staged_pngs) / cols)
            pad = 16
            sheet = Image.new(
                "RGB",
                (cols * thumb_w + (cols + 1) * pad, rows * thumb_h + (rows + 1) * pad),
                (240, 242, 245),
            )
            for i, png_path in enumerate(staged_pngs):
                with Image.open(png_path) as im:
                    resized = im.convert("RGB").resize((thumb_w, thumb_h))
                    r, c = divmod(i, cols)
                    sheet.paste(resized, (pad + c * (thumb_w + pad), pad + r * (thumb_h + pad)))
            staged_contact = stage / "contact_sheet.png"
            sheet.save(str(staged_contact))
        except Exception as exc:
            result["warnings"].append(f"contact_sheet skipped: {exc}")

        if deadline:
            deadline.check()
        os.replace(stage, render_dir)
        final_pdf = render_dir / staged_pdf.name
        final_pngs = [render_dir / "slides_png" / p.name for p in staged_pngs]
        result["pdf_path"] = str(final_pdf)
        result["png_paths"] = [str(p) for p in final_pngs]
        result["png_files"] = _png_info(final_pngs)
        result["png_count"] = len(final_pngs)
        result["contact_sheet_path"] = str(render_dir / staged_contact.name) if staged_contact else None
        result["render_status"] = "ok"
        result["published"] = True
        return result
    except TimeoutError as exc:
        result["render_status"] = "failed_deadline"
        result["errors"].append(str(exc))
        return result
    except Exception as exc:
        result["render_status"] = "failed_render_exception"
        result["errors"].append(f"{type(exc).__name__}: {exc}")
        return result
    finally:
        # No path in result points into staging on an unsuccessful render.
        if not result.get("published"):
            result["pdf_path"] = None
            result["png_paths"] = []
            result["png_files"] = []
            result["png_count"] = 0
            result["contact_sheet_path"] = None
        shutil.rmtree(staging_root, ignore_errors=True)


def get_system_fonts() -> Optional[set]:
    fc_list = shutil.which("fc-list")
    if not fc_list:
        return None
    try:
        proc = subprocess.run([fc_list, ":", "family"], capture_output=True, text=True, timeout=10, check=False)
        return {
            part.strip().lower()
            for line in proc.stdout.splitlines()
            for part in line.split(",")
            if part.strip()
        }
    except Exception:
        return None


def rect_intersection_area(a: Tuple[float, float, float, float], b: Tuple[float, float, float, float]) -> float:
    x1, y1 = max(a[0], b[0]), max(a[1], b[1])
    x2, y2 = min(a[2], b[2]), min(a[3], b[3])
    if x2 <= x1 or y2 <= y1:
        return 0.0
    return (x2 - x1) * (y2 - y1)


def estimate_text_overflow(
    shape: Any, width_in: Optional[float] = None, height_in: Optional[float] = None
) -> Optional[Dict[str, Any]]:
    if not shape.has_text_frame:
        return None
    text = shape.text_frame.text.strip()
    if not text:
        return None
    w_in = emu_to_in(shape.width) if width_in is None else width_in
    h_in = emu_to_in(shape.height) if height_in is None else height_in
    if w_in <= 0.2 or h_in <= 0.15:
        return None
    font_pts: List[float] = []
    for paragraph in shape.text_frame.paragraphs:
        if paragraph.font and paragraph.font.size:
            font_pts.append(paragraph.font.size.pt)
        for run in paragraph.runs:
            if run.font and run.font.size:
                font_pts.append(run.font.size.pt)
    is_title = False
    try:
        is_title = shape.is_placeholder and shape.placeholder_format.type in {
            PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE
        }
    except Exception:
        is_title = False
    # Inherited title formatting is commonly 28–32 pt even when python-pptx
    # reports no explicit run size. Using the body-text default here would miss
    # precisely the long-title overflow visible in real PDF rendering.
    avg_pt = sum(font_pts) / len(font_pts) if font_pts else (28.0 if is_title else 16.0)
    est_lines = 0
    usable_w_pt = max(36.0, (w_in - 0.15) * 72.0)
    for paragraph in shape.text_frame.paragraphs:
        ptxt = paragraph.text or ""
        if not ptxt.strip():
            est_lines += 1
            continue
        weighted_chars = sum(1.75 if ord(ch) > 127 else 0.58 for ch in ptxt)
        est_lines += max(1, math.ceil(weighted_chars * avg_pt / usable_w_pt))
    est_height_in = est_lines * avg_pt * 1.32 / 72.0
    if est_height_in > h_in * 1.18:
        return {
            "shape": shape.name,
            "est_height_in": round(est_height_in, 2),
            "box_height_in": round(h_in, 2),
            "est_lines": est_lines,
            "avg_font_pt": round(avg_pt, 1),
        }
    return None


CITATION_RE = re.compile(
    r"(?i)\b(Fig(?:ure)?\.?|Table|Tab\.?|Eq(?:uation)?\.?)\s*(\d+[A-Za-z]?)\b|(图|表|式)\s*(\d+[A-Za-z]?)"
)
CITATION_LABEL_NORM = {
    "fig": "fig", "figure": "fig", "fig.": "fig", "图": "fig",
    "table": "table", "tab": "table", "tab.": "table", "表": "table",
    "eq": "eq", "equation": "eq", "eq.": "eq", "式": "eq",
}


def _norm_citation_label(raw: str) -> Optional[str]:
    return CITATION_LABEL_NORM.get(raw.strip().lower().rstrip("."))


def extract_citation_keys(text: str) -> set:
    keys: set = set()
    for match in CITATION_RE.finditer(text or ""):
        label = _norm_citation_label(match.group(1) or match.group(3) or "")
        number = match.group(2) or match.group(4)
        if label and number:
            keys.add(f"{label}:{number.lower()}")
    return keys


def build_citation_catalog(source_text_dir: Path) -> set:
    catalog: set = set()
    if not source_text_dir or not source_text_dir.exists():
        return catalog
    for pattern in ("*.txt", "*.md", "*.csv"):
        for file_path in source_text_dir.rglob(pattern):
            try:
                catalog |= extract_citation_keys(file_path.read_text(encoding="utf-8", errors="replace"))
            except Exception:
                pass
    asset_exts = {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".svg"}
    for file_path in source_text_dir.rglob("*"):
        if not file_path.is_file() or file_path.suffix.lower() not in asset_exts:
            continue
        match = re.match(r"(?i)(fig|figure|table|tab|eq|equation|图|表|式)[\s._-]*(\d+[a-z]?)", file_path.stem)
        if match:
            label = _norm_citation_label(match.group(1))
            if label:
                catalog.add(f"{label}:{match.group(2).lower()}")
    return catalog


NUMBER_RE = re.compile(
    r"(?<![\w.])"
    r"(?P<number>[+\-−]?(?:(?:\d{1,3}(?:,\d{3})+(?:\.\d+)?)|(?:\d+(?:\.\d+)?)|(?:\.\d+))(?:[eE][+\-]?\d+)?%?)"
    r"(?![\w.])"
)


def numeric_tokens(text: str, source: str = "text") -> List[Dict[str, Any]]:
    """Lex numbers with Decimal normalization; percentages remain dimensioned."""
    tokens: List[Dict[str, Any]] = []
    for match in NUMBER_RE.finditer(text or ""):
        raw = match.group("number").replace("−", "-")
        is_percent = raw.endswith("%")
        numeric_part = raw[:-1] if is_percent else raw
        unsigned = numeric_part.lstrip("+-")
        try:
            value = Decimal(unsigned.replace(",", ""))
            if not value.is_finite():
                continue
            sign = -1 if numeric_part.startswith("-") else 1
            value = value * sign
            canonical_number = format(value.normalize(), "f")
            if value == 0:
                canonical_number = "0"
        except InvalidOperation:
            continue
        has_decimal = "." in unsigned
        has_exponent = "e" in unsigned.lower()
        is_plain_integer = not has_decimal and not has_exponent and not is_percent
        start, end = match.span("number")
        tokens.append(
            {
                "raw": raw,
                "canonical": canonical_number + ("%" if is_percent else ""),
                "decimal_value": value,
                "is_percent": is_percent,
                "is_plain_integer": is_plain_integer,
                "source": source,
                "context": (text or "")[max(0, start - 32): min(len(text or ""), end + 32)],
            }
        )
    return tokens


def _token_key(token: Dict[str, Any]) -> Tuple[Decimal, bool]:
    return token["decimal_value"], bool(token["is_percent"])


def _walk_leaf_shapes(
    shapes: Any,
    transform: Tuple[float, float, float, float] = (1.0, 1.0, 0.0, 0.0),
    prefix: str = "",
    depth: int = 0,
) -> Iterator[Dict[str, Any]]:
    """Yield leaf shapes with slide-coordinate bounds, including nested groups."""
    sx, sy, ox, oy = transform
    for sh in shapes:
        raw_l, raw_t = emu_to_in(sh.left), emu_to_in(sh.top)
        raw_w, raw_h = emu_to_in(sh.width), emu_to_in(sh.height)
        bbox = (ox + raw_l * sx, oy + raw_t * sy, raw_w * sx, raw_h * sy)
        path = f"{prefix}/{sh.name}#{getattr(sh, 'shape_id', '?')}"
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            try:
                xfrm = sh._element.grpSpPr.xfrm
                child_w = emu_to_in(xfrm.chExt.cx)
                child_h = emu_to_in(xfrm.chExt.cy)
                child_l = emu_to_in(xfrm.chOff.x)
                child_t = emu_to_in(xfrm.chOff.y)
                if child_w <= 0 or child_h <= 0:
                    raise ValueError("zero group child extent")
                group_abs_w, group_abs_h = bbox[2], bbox[3]
                child_sx, child_sy = group_abs_w / child_w, group_abs_h / child_h
                child_transform = (
                    child_sx,
                    child_sy,
                    bbox[0] - child_l * child_sx,
                    bbox[1] - child_t * child_sy,
                )
            except Exception:
                child_transform = (sx, sy, bbox[0], bbox[1])
            yield from _walk_leaf_shapes(sh.shapes, child_transform, path, depth + 1)
        else:
            yield {"shape": sh, "bbox": bbox, "path": path, "depth": depth}


def _shape_text_records(record: Dict[str, Any]) -> List[Tuple[str, str]]:
    sh = record["shape"]
    records: List[Tuple[str, str]] = []
    if sh.has_text_frame:
        text = sh.text_frame.text.strip()
        if text:
            records.append((text, "text_box"))
    if sh.has_table:
        for row_idx, row in enumerate(sh.table.rows, start=1):
            for col_idx, cell in enumerate(row.cells, start=1):
                text = cell.text.strip()
                if text:
                    records.append((text, f"table_r{row_idx}_c{col_idx}"))
    return records


def _chart_numeric_tokens(sh: Any) -> List[Dict[str, Any]]:
    tokens: List[Dict[str, Any]] = []
    if not sh.has_chart:
        return tokens
    try:
        for plot in sh.chart.plots:
            for series in plot.series:
                try:
                    values: Iterable[Any] = series.values
                except Exception:
                    continue
                for value in values:
                    if value is None:
                        continue
                    tokens.extend(numeric_tokens(str(value), "chart"))
    except Exception:
        return []
    return tokens


def _placeholder_idx(sh: Any) -> Optional[int]:
    try:
        return int(sh.placeholder_format.idx) if sh.is_placeholder else None
    except Exception:
        return None


def _load_source_texts(source_dir: Optional[Path]) -> Tuple[Dict[str, Path], Dict[Path, str], str, bool]:
    """Return resolvable source paths, extracted text, combined corpus and inventory mode."""
    path_by_name: Dict[str, Path] = {}
    texts: Dict[Path, str] = {}
    if not source_dir or not source_dir.exists():
        return path_by_name, texts, "", False
    files = [p for p in source_dir.rglob("*") if p.is_file()]
    # An inventory containing only an original PPTX/case metadata is not enough to
    # declare every cited source missing (the original deck may embed its sources).
    substantive = [
        p for p in files
        if p.suffix.lower() not in {".pptx", ".ppt", ".potx", ".pot"}
        and p.name not in NON_SOURCE_INVENTORY_NAMES
    ]
    for path in substantive:
        try:
            rel = str(path.relative_to(source_dir))
        except Exception:
            rel = path.name
        path_by_name.setdefault(rel.replace(os.sep, "/"), path)
        path_by_name.setdefault(path.name, path)
        path_by_name.setdefault(str(path), path)

    # extract_sources.py deliberately adds a short hash to derived filenames to
    # prevent collisions between Chinese or otherwise normalized-identical names.
    # Recover the original-source aliases from its manifest so evidence references
    # such as "paper.md" and "metrics.csv" resolve to the exact derived corpus.
    manifest_path = source_dir / "source_manifest.json"
    if manifest_path.is_file():
        try:
            manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
            input_root = Path(str(manifest.get("input_dir") or ""))
            records: List[Any] = []
            for section in ("pdfs", "tables", "text_docs"):
                value = manifest.get(section, [])
                if isinstance(value, list):
                    records.extend(value)
            for record in records:
                if not isinstance(record, dict):
                    continue
                source_name = str(record.get("source_file") or "").strip()
                derived_name = str(record.get("text_file") or record.get("output_csv") or "").strip()
                if not source_name or not derived_name:
                    continue
                derived = Path(derived_name)
                if not derived.is_absolute():
                    derived = source_dir / derived
                if not derived.is_file():
                    continue
                source_path = Path(source_name)
                aliases = {
                    source_name,
                    source_name.replace("\\", "/"),
                    source_path.name,
                }
                try:
                    aliases.add(str(source_path.relative_to(input_root)).replace(os.sep, "/"))
                except Exception:
                    pass
                for alias in aliases:
                    if alias:
                        path_by_name[alias] = derived
        except Exception:
            # A malformed manifest must not hide the directly readable corpus;
            # unresolved evidence refs are still reported by the normal checks.
            pass
    corpus_parts: List[str] = []
    for path in substantive:
        if path.suffix.lower() not in SOURCE_TEXT_EXTENSIONS:
            continue
        try:
            text = path.read_text(encoding="utf-8", errors="replace")
            texts[path] = text
            corpus_parts.append(text)
        except Exception:
            continue
    return path_by_name, texts, "\n".join(corpus_parts), bool(substantive)


def _resolve_source_ref(source_file: str, source_dir: Optional[Path], path_by_name: Dict[str, Path]) -> Optional[Path]:
    if source_file in path_by_name:
        return path_by_name[source_file]
    normalized = source_file.replace("\\", "/").lstrip("./")
    if normalized in path_by_name:
        return path_by_name[normalized]
    basename = Path(normalized).name
    if basename in path_by_name:
        return path_by_name[basename]
    if source_dir:
        candidate = Path(source_file) if Path(source_file).is_absolute() else source_dir / normalized
        if candidate.is_file():
            return candidate
    return None


def _issue(severity: str, code: str, slide: Optional[int], message: str) -> Dict[str, Any]:
    return {"severity": severity, "code": code, "slide": slide, "message": message}


def audit_deck(
    pptx_path: Path,
    target_slides: Optional[int] = None,
    duration_minutes: Optional[float] = None,
    evidence_map_path: Optional[Path] = None,
    source_text_dir: Optional[Path] = None,
) -> Dict[str, Any]:
    prs = Presentation(str(pptx_path))
    slide_w, slide_h = emu_to_in(prs.slide_width), emu_to_in(prs.slide_height)
    current_pptx_sha = sha256_file(pptx_path)
    issues: List[Dict[str, Any]] = []
    slide_summaries: List[Dict[str, Any]] = []
    used_fonts: set = set()
    slide_text_by_number: Dict[int, str] = {}
    slide_tokens_by_number: Dict[int, List[Dict[str, Any]]] = {}
    slide_scan_like: Dict[int, bool] = {}

    if target_slides is not None and len(prs.slides) != target_slides:
        issues.append(_issue("ERROR", "SLIDE_BUDGET_VIOLATION", None,
                             f"Deck has {len(prs.slides)} slides, expected {target_slides}."))

    for s_idx, slide in enumerate(prs.slides, start=1):
        records = list(_walk_leaf_shapes(slide.shapes))
        boxes: List[Dict[str, Any]] = []
        slide_text_parts: List[str] = []
        tokens: List[Dict[str, Any]] = []
        has_picture = False
        has_chart = False

        for record in records:
            sh = record["shape"]
            left, top, width, height = record["bbox"]
            right, bottom = left + width, top + height
            path = record["path"]
            text_records = _shape_text_records(record)
            has_visible_content = bool(text_records)
            for text, source_kind in text_records:
                slide_text_parts.append(text)
                tokens.extend(numeric_tokens(text, source_kind))
            if sh.has_table or sh.shape_type == MSO_SHAPE_TYPE.PICTURE or sh.has_chart:
                has_visible_content = True
            has_picture = has_picture or sh.shape_type == MSO_SHAPE_TYPE.PICTURE
            has_chart = has_chart or sh.has_chart
            tokens.extend(_chart_numeric_tokens(sh))

            if sh.has_text_frame:
                for paragraph in sh.text_frame.paragraphs:
                    if paragraph.font and paragraph.font.name:
                        used_fonts.add(paragraph.font.name)
                    for run in paragraph.runs:
                        if run.font and run.font.name:
                            used_fonts.add(run.font.name)
                overflow = estimate_text_overflow(sh, width_in=abs(width), height_in=abs(height))
                if overflow:
                    issues.append(_issue(
                        "WARNING", "POSSIBLE_TEXT_OVERFLOW", s_idx,
                        f"Shape '{path}' estimated height {overflow['est_height_in']}in > box "
                        f"{overflow['box_height_in']}in (~{overflow['est_lines']} lines @ {overflow['avg_font_pt']}pt)."
                    ))

            is_full_bg = abs(width) >= slide_w * 0.92 and abs(height) >= slide_h * 0.92
            if has_visible_content:
                if left < -0.08 or top < -0.08 or right > slide_w + 0.08 or bottom > slide_h + 0.08:
                    issues.append(_issue(
                        "ERROR", "SHAPE_OUT_OF_BOUNDS", s_idx,
                        f"Shape '{path}' bounds ({left:.2f},{top:.2f},{right:.2f},{bottom:.2f}) "
                        f"exceed slide ({slide_w:.2f}x{slide_h:.2f})."
                    ))
                if not is_full_bg and abs(width) > 0.1 and abs(height) > 0.1:
                    boxes.append({
                        "name": path,
                        "box": (left, top, right, bottom),
                        "shape_id": getattr(sh, "shape_id", id(sh)),
                        "placeholder_idx": _placeholder_idx(sh),
                    })

            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE and height != 0:
                try:
                    from PIL import Image  # type: ignore
                    import io

                    with Image.open(io.BytesIO(sh.image.blob)) as image:
                        natural_ratio = image.width / float(max(1, image.height))
                    display_ratio = abs(width / height)
                    distortion = abs(display_ratio - natural_ratio) / max(0.001, natural_ratio)
                    if distortion > 0.06:
                        issues.append(_issue(
                            "WARNING", "IMAGE_ASPECT_DISTORTION", s_idx,
                            f"Picture '{path}' distorted by {distortion*100:.1f}% "
                            f"(natural={natural_ratio:.2f}, rendered={display_ratio:.2f})."
                        ))
                except Exception:
                    pass

        reported_pairs: set = set()
        overlap_count = 0
        for i in range(len(boxes)):
            for j in range(i + 1, len(boxes)):
                a, b = boxes[i], boxes[j]
                if a["shape_id"] == b["shape_id"]:
                    continue
                if a["placeholder_idx"] is not None and a["placeholder_idx"] == b["placeholder_idx"]:
                    continue
                pair_key = tuple(sorted((str(a["shape_id"]), str(b["shape_id"]))))
                if pair_key in reported_pairs:
                    continue
                intersection = rect_intersection_area(a["box"], b["box"])
                if intersection <= 0.05:
                    continue
                area_a = max(0.0, a["box"][2] - a["box"][0]) * max(0.0, a["box"][3] - a["box"][1])
                area_b = max(0.0, b["box"][2] - b["box"][0]) * max(0.0, b["box"][3] - b["box"][1])
                min_area = max(0.01, min(area_a, area_b))
                if intersection / min_area <= 0.15:
                    continue
                reported_pairs.add(pair_key)
                overlap_count += 1
                if overlap_count <= 40:
                    issues.append(_issue(
                        "ERROR", "SHAPE_OVERLAP", s_idx,
                        f"Shapes '{a['name']}' and '{b['name']}' overlap by {intersection:.2f} sq.in "
                        f"({intersection/min_area*100:.0f}% of smaller shape)."
                    ))
        if overlap_count > 40:
            issues.append(_issue("WARNING", "OVERLAP_ISSUES_TRUNCATED", s_idx,
                                 f"Only 40 of {overlap_count} overlap pairs were listed."))

        notes_text = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes_text = slide.notes_slide.notes_text_frame.text.strip()
        notes_body = re.sub(r"^\[Role:[^\]]*\]\s*", "", notes_text).strip()
        if not notes_text:
            issues.append(_issue("WARNING", "MISSING_SPEAKER_NOTES", s_idx,
                                 f"Slide {s_idx} has empty speaker notes."))
        elif s_idx >= 2 and len(notes_body) < 12:
            issues.append(_issue("WARNING", "THIN_SPEAKER_NOTES", s_idx,
                                 f"Slide {s_idx} speaker notes body is too short ({len(notes_body)} chars); add transition/emphasis cues."))

        slide_title = slide.shapes.title.text.strip() if slide.shapes.title else ""
        generic_labels = {
            "introduction", "background", "motivation", "method", "methods", "methodology",
            "experiment", "experiments", "results", "main results", "discussion", "conclusion",
            "conclusions", "summary", "limitations", "ablation", "引言", "背景", "研究背景",
            "方法", "研究方法", "实验", "实验设置", "实验结果", "结果", "讨论", "结论", "总结", "局限性",
        }
        if s_idx >= 2 and slide_title.lower().rstrip(":：.。") in generic_labels:
            issues.append(_issue("WARNING", "GENERIC_TITLE_WARNING", s_idx,
                                 f"Slide {s_idx} title '{slide_title}' is a generic section label; replace with a concise, evidence-grounded claim."))
        slide_text_by_number[s_idx] = "\n".join(slide_text_parts)
        slide_tokens_by_number[s_idx] = tokens
        slide_scan_like[s_idx] = has_picture and not slide_text_by_number[s_idx].strip()
        slide_summaries.append({
            "slide_index": s_idx,
            "title": slide_title,
            "total_text_chars": sum(len(x) for x in slide_text_parts),
            "notes_chars": len(notes_text),
            "recursive_shape_count": len(records),
            "numeric_token_count": len(tokens),
            "contains_chart": has_chart,
            "contains_picture": has_picture,
        })

    pacing_summary: Dict[str, Any] = {"checked": False}
    if duration_minutes is not None and duration_minutes > 0:
        est_re = re.compile(r"Est:\s*(\d+)\s*s", re.IGNORECASE)
        est_list: List[int] = []
        for slide in prs.slides:
            note = slide.notes_slide.notes_text_frame.text if (slide.has_notes_slide and slide.notes_slide.notes_text_frame) else ""
            match = est_re.search(note)
            if match:
                est_list.append(int(match.group(1)))
        target_sec = int(round(duration_minutes * 60))
        total_sec = sum(est_list)
        pacing_summary = {
            "checked": True, "target_seconds": target_sec,
            "annotated_slides": len(est_list), "total_estimated_seconds": total_sec,
        }
        if est_list and abs(total_sec - target_sec) > max(30, int(target_sec * 0.15)):
            issues.append(_issue("WARNING", "PACING_DURATION_MISMATCH", None,
                                 f"Annotated talk time ({total_sec}s across {len(est_list)} slides) deviates >15% from target {target_sec}s ({duration_minutes} min)."))

    sys_fonts = get_system_fonts()
    missing_fonts: List[str] = []
    if sys_fonts is not None:
        missing_fonts = [fn for fn in sorted(used_fonts) if fn.lower() not in sys_fonts]
        if missing_fonts:
            issues.append(_issue("WARNING", "FONT_MISSING_IN_CONTAINER", None,
                                 f"Fonts referenced in deck not found via fc-list: {missing_fonts}. LibreOffice may substitute fallback fonts."))

    # Evidence and numeric grounding.  An omitted optional map remains a warning
    # for legacy citation-only/structural invocations; an explicitly supplied but
    # missing map is an ERROR.  Delivery assembly requires a map regardless.
    evidence_summary: Dict[str, Any] = {
        "checked": False,
        "pptx_sha256": current_pptx_sha,
        "numeric_check_scope": "lexical numeric presence in text boxes, tables and readable chart caches; no semantic or OCR validation",
    }
    path_by_name, source_texts, corpus, substantive_inventory = _load_source_texts(source_text_dir)
    if source_text_dir and not source_text_dir.exists():
        issues.append(_issue("WARNING", "SOURCE_DIR_UNAVAILABLE", None,
                             f"Provided source_dir does not exist: {source_text_dir}; source existence/citation/numeric source checks are unavailable."))
    corpus_keys = {_token_key(token) for token in numeric_tokens(corpus, "source_corpus")} if corpus else set()
    ev: Optional[Dict[str, Any]] = None
    if evidence_map_path is None:
        evidence_summary["provided"] = False
        issues.append(_issue("WARNING", "EVIDENCE_MAP_NOT_PROVIDED", None,
                             "No --evidence-map supplied; evidence QA unavailable. This legacy invocation is not a complete delivery verification."))
    elif not evidence_map_path.exists():
        evidence_summary["provided"] = True
        issues.append(_issue("ERROR", "EVIDENCE_MAP_MISSING", None,
                             f"Evidence map does not exist: {evidence_map_path}"))
    else:
        evidence_summary["provided"] = True
        try:
            loaded = json.loads(evidence_map_path.read_text(encoding="utf-8"))
            if not isinstance(loaded, dict) or not isinstance(loaded.get("slides"), list):
                raise ValueError("evidence map root must be an object with a slides array")
            ev = loaded
            evidence_summary["checked"] = True
            evidence_summary["evidence_map_path"] = str(evidence_map_path)
            evidence_summary["evidence_map_sha256"] = sha256_file(evidence_map_path)
        except Exception as exc:
            issues.append(_issue("ERROR", "EVIDENCE_MAP_INVALID", None,
                                 f"Could not parse evidence map: {type(exc).__name__}: {exc}"))

    if ev is not None:
        ev_slides = ev.get("slides", [])
        evidence_summary["mapped_slides"] = len(ev_slides)
        evidence_summary["deck_version"] = ev.get("deck_version")
        if len(ev_slides) != len(prs.slides):
            issues.append(_issue("ERROR", "EVIDENCE_SLIDE_COUNT_MISMATCH", None,
                                 f"evidence_map has {len(ev_slides)} slides vs deck {len(prs.slides)} slides."))
        ev_hash = ev.get("pptx_sha256") or ev.get("deck_pptx_sha256")
        deck_obj = ev.get("deck")
        if isinstance(deck_obj, dict):
            ev_hash = ev_hash or deck_obj.get("pptx_sha256")
        evidence_summary["declared_pptx_sha256"] = ev_hash
        if ev_hash and ev_hash != current_pptx_sha:
            issues.append(_issue("ERROR", "EVIDENCE_PPTX_HASH_MISMATCH", None,
                                 f"Evidence map PPTX SHA-256 {ev_hash} != current {current_pptx_sha}."))

        by_number: Dict[int, Dict[str, Any]] = {}
        for position, es in enumerate(ev_slides, start=1):
            if not isinstance(es, dict):
                issues.append(_issue("ERROR", "EVIDENCE_SLIDE_INVALID", None,
                                     f"Evidence slide entry {position} is not an object."))
                continue
            try:
                number = int(es.get("slide_number"))
            except Exception:
                issues.append(_issue("ERROR", "EVIDENCE_SLIDE_NUMBER_INVALID", None,
                                     f"Evidence slide entry {position} has no valid slide_number."))
                continue
            if number in by_number:
                issues.append(_issue("ERROR", "EVIDENCE_DUPLICATE_SLIDE", number,
                                     f"Evidence map contains duplicate slide_number {number}."))
            by_number[number] = es
            if number < 1 or number > len(prs.slides):
                issues.append(_issue("ERROR", "EVIDENCE_SLIDE_OUT_OF_RANGE", number,
                                     f"Evidence slide_number {number} is outside 1..{len(prs.slides)}."))
                continue
            actual_title = slide_summaries[number - 1]["title"]
            declared_title = str(es.get("title", "")).strip()
            if re.sub(r"\s+", " ", declared_title) != re.sub(r"\s+", " ", actual_title).strip():
                issues.append(_issue("ERROR", "EVIDENCE_TITLE_MISMATCH", number,
                                     f"Evidence title {declared_title!r} != actual slide title {actual_title!r}."))
            refs = es.get("evidence_refs")
            if not isinstance(refs, list) or not refs:
                issues.append(_issue("ERROR", "MISSING_EVIDENCE_REF", number,
                                     f"Slide {number} has zero evidence_refs."))
                continue
            for ref_idx, ref in enumerate(refs, start=1):
                if not isinstance(ref, dict):
                    issues.append(_issue("ERROR", "EVIDENCE_REF_INVALID", number,
                                         f"Evidence ref {ref_idx} on slide {number} is not an object."))
                    continue
                for required_key in ("source_file", "locator", "claim_or_fact"):
                    if not isinstance(ref.get(required_key), str) or not ref.get(required_key, "").strip():
                        issues.append(_issue("ERROR", "EVIDENCE_REF_FIELD_MISSING", number,
                                             f"Slide {number} ref {ref_idx} lacks non-empty {required_key}."))
                source_file = str(ref.get("source_file", "")).strip()
                resolved = _resolve_source_ref(source_file, source_text_dir, path_by_name) if source_file else None
                if source_text_dir and substantive_inventory and source_file and resolved is None:
                    issues.append(_issue("ERROR", "EVIDENCE_SOURCE_FILE_NOT_FOUND", number,
                                         f"Slide {number} ref {ref_idx} source_file {source_file!r} was not found under {source_text_dir}."))

                exact_values = ref.get("exact_values", [])
                if not isinstance(exact_values, list):
                    exact_values = [exact_values]
                source_text = source_texts.get(resolved) if resolved is not None else None
                source_keys = {_token_key(t) for t in numeric_tokens(source_text or "", "evidence_source")}
                slide_keys = {_token_key(t) for t in slide_tokens_by_number.get(number, [])}
                for exact_raw in exact_values:
                    exact_tokens = numeric_tokens(str(exact_raw), "exact_values")
                    if not exact_tokens:
                        continue
                    evidence_summary["exact_values_checked"] = evidence_summary.get("exact_values_checked", 0) + len(exact_tokens)
                    for exact_token in exact_tokens:
                        key = _token_key(exact_token)
                        if key not in slide_keys:
                            # Images may carry a value without a text layer.  Keep
                            # that case as an explicit OCR/manual-check warning.
                            has_visual_fallback = slide_summaries[number - 1]["contains_picture"] or slide_summaries[number - 1]["contains_chart"]
                            severity = "WARNING" if has_visual_fallback or slide_scan_like.get(number) else "ERROR"
                            issues.append(_issue(severity, "EVIDENCE_EXACT_VALUE_NOT_ON_SLIDE", number,
                                                 f"exact_values token {exact_token['raw']!r} from {source_file!r} was not found lexically on slide {number}; OCR/manual verification may be required."))
                        if source_text is not None and key not in source_keys:
                            issues.append(_issue("ERROR", "EVIDENCE_EXACT_VALUE_NOT_IN_SOURCE", number,
                                                 f"exact_values token {exact_token['raw']!r} was not found lexically in referenced source {source_file!r}."))
                        elif resolved is not None and source_text is None and resolved.suffix.lower() not in SOURCE_TEXT_EXTENSIONS:
                            issues.append(_issue("WARNING", "EVIDENCE_SOURCE_TEXT_UNAVAILABLE", number,
                                                 f"Source {source_file!r} has no extracted text layer checked here; exact value {exact_token['raw']!r} needs OCR/manual verification."))
        expected_numbers = set(range(1, len(prs.slides) + 1))
        if set(by_number) != expected_numbers:
            issues.append(_issue("ERROR", "EVIDENCE_PAGE_COVERAGE_MISMATCH", None,
                                 f"Evidence map page keys {sorted(by_number)} do not equal required {sorted(expected_numbers)}."))

        # Forward check only decimals, percentages and scientific notation.  Plain
        # integers are checked in the exact_values direction, avoiding false claims
        # about page numbers, list ordinals, years and small structural constants.
        ungrounded: List[Dict[str, Any]] = []
        for number, tokens in slide_tokens_by_number.items():
            es = by_number.get(number, {})
            refs = es.get("evidence_refs", []) if isinstance(es, dict) else []
            exact_keys = set()
            for ref in refs if isinstance(refs, list) else []:
                if not isinstance(ref, dict):
                    continue
                values = ref.get("exact_values", [])
                if not isinstance(values, list):
                    values = [values]
                for value in values:
                    exact_keys |= {_token_key(t) for t in numeric_tokens(str(value), "exact_values")}
            seen = set()
            for token in tokens:
                key = _token_key(token)
                raw = token["raw"]
                numeric_part = raw.rstrip("%").lstrip("+-")
                significant = ("." in numeric_part) or ("e" in numeric_part.lower()) or token["is_percent"]
                if not significant or key in seen:
                    continue
                seen.add(key)
                value = abs(token["decimal_value"])
                if 1900 <= value <= 2200 and re.search(r"(?i)(year|年份|年)", token["context"]):
                    continue
                if key not in exact_keys and (not corpus_keys or key not in corpus_keys):
                    ungrounded.append({"slide": number, "number": raw, "source": token["source"], "context": token["context"]})
        if ungrounded:
            issues.append(_issue("WARNING", "UNGROUNDED_DECIMAL_NUMBER", None,
                                 "Lexically ungrounded decimal/scientific/percentage values (rounding, derived values and OCR require manual review; this is not semantic validation): "
                                 f"{ungrounded[:20]}"))
        evidence_summary["ungrounded_decimals_flagged"] = len(ungrounded)
        evidence_summary["ungrounded_numeric_values"] = ungrounded
        if source_text_dir and substantive_inventory and not corpus:
            issues.append(_issue("WARNING", "SOURCE_TEXT_LAYER_UNAVAILABLE", None,
                                 "Provided source inventory has no readable .txt/.md/.csv text; scanned/image sources require OCR or manual numeric verification."))
    elif source_text_dir and substantive_inventory and not corpus:
        issues.append(_issue("WARNING", "SOURCE_TEXT_LAYER_UNAVAILABLE", None,
                             "No readable source text layer; citation/numeric checks are limited and do not constitute OCR verification."))

    citation_summary: Dict[str, Any] = {"checked": False}
    if source_text_dir and source_text_dir.exists():
        citation_catalog = build_citation_catalog(source_text_dir)
        citation_summary.update({"checked": True, "catalog_size": len(citation_catalog)})
        unverified: List[Dict[str, Any]] = []
        for number, text in slide_text_by_number.items():
            for key in sorted(extract_citation_keys(text)):
                if key not in citation_catalog:
                    unverified.append({"slide": number, "citation": key})
        if unverified:
            issues.append(_issue("WARNING", "CITATION_NOT_IN_SOURCE", None,
                                 "Cited figure/table/equation numbers not found in extracted source text or asset filenames (verify manually; image-only figures and scanned PDFs may lack a text layer): "
                                 f"{unverified[:12]}"))
        citation_summary["unverified_citations"] = unverified

    error_count = sum(1 for issue in issues if issue["severity"] == "ERROR")
    warn_count = sum(1 for issue in issues if issue["severity"] == "WARNING")
    return {
        "generated_at": datetime.now(timezone.utc).isoformat(),
        "pptx_path": str(pptx_path),
        "pptx_sha256": current_pptx_sha,
        "slide_count": len(prs.slides),
        "slide_dimensions_in": [round(slide_w, 3), round(slide_h, 3)],
        "overall_structural_status": "PASS" if error_count == 0 else "NEEDS_FIX",
        "error_count": error_count,
        "warning_count": warn_count,
        "used_fonts": sorted(used_fonts),
        "missing_fonts": missing_fonts,
        "pacing_summary": pacing_summary,
        "evidence_summary": evidence_summary,
        "citation_summary": citation_summary,
        "issues": issues,
        "slides": slide_summaries,
    }


def _rasterize_pdf_pages(
    pdf_path: Path,
    dpi: int,
    raster_timeout: float = 90,
    deadline: Optional[Deadline] = None,
) -> Optional[List[Any]]:
    """Return one RGB PIL image per PDF page, using PyMuPDF or pdftoppm+Pillow."""
    try:
        import fitz  # type: ignore
        from PIL import Image  # type: ignore

        with fitz.open(str(pdf_path)) as doc:
            images: List[Any] = []
            for page in doc:
                if deadline:
                    deadline.check()
                pix = page.get_pixmap(dpi=dpi, colorspace=fitz.csRGB, alpha=False)
                images.append(Image.frombytes("RGB", (pix.width, pix.height), pix.samples))
            return images
    except Exception:
        pass
    pdftoppm = shutil.which("pdftoppm")
    if not pdftoppm:
        return None
    try:
        from PIL import Image  # type: ignore

        with tempfile.TemporaryDirectory(prefix="pxdiff_") as tmp:
            prefix = Path(tmp) / "page"
            timeout = deadline.timeout(raster_timeout) if deadline else raster_timeout
            proc = subprocess.run(
                [pdftoppm, "-png", "-r", str(dpi), str(pdf_path), str(prefix)],
                capture_output=True, text=True, timeout=timeout, check=False,
            )
            pngs = sorted(Path(tmp).glob("page-*.png"), key=_png_page_num)
            if proc.returncode != 0 or not pngs:
                return None
            return [Image.open(path).convert("RGB") for path in pngs]
    except Exception:
        return None


def run_pixel_scope_audit(
    before_pdf: Path,
    after_pdf: Path,
    allowed_slides: List[int],
    windows: Optional[Dict[int, Tuple[float, float, float, float]]] = None,
    dpi: int = 108,
    blur_radius: float = 3.0,
    pixel_threshold: int = 30,
    min_change_pixels: int = 64,
    raster_timeout: float = 90,
    deadline: Optional[Deadline] = None,
) -> Dict[str, Any]:
    """Compare before/after rendered PDFs to prove visual edit isolation."""
    windows = windows or {}
    allowed_set = set(allowed_slides)
    report: Dict[str, Any] = {
        "status": "unavailable", "before_pdf": str(before_pdf), "after_pdf": str(after_pdf),
        "allowed_slides": sorted(allowed_set), "dpi": dpi, "blur_radius": blur_radius,
        "pixel_threshold": pixel_threshold, "min_change_pixels": min_change_pixels,
        "pages": [], "errors": [],
    }
    try:
        if not before_pdf.exists() or not after_pdf.exists():
            report["errors"].append("before_pdf or after_pdf does not exist.")
            return report
        before_imgs = _rasterize_pdf_pages(before_pdf, dpi, raster_timeout, deadline)
        after_imgs = _rasterize_pdf_pages(after_pdf, dpi, raster_timeout, deadline)
        if before_imgs is None or after_imgs is None:
            report["errors"].append(
                "Pixel scope audit unavailable: neither PyMuPDF (fitz) nor pdftoppm+Pillow could rasterize the PDFs."
            )
            return report
        if len(before_imgs) != len(after_imgs) or len(before_imgs) == 0:
            report["status"] = "fail"
            report["errors"].append(
                f"Page count mismatch for pixel scope audit: before={len(before_imgs)}, after={len(after_imgs)}."
            )
            return report
        from PIL import ImageChops, ImageFilter  # type: ignore

        for pnum, (im_b, im_a) in enumerate(zip(before_imgs, after_imgs), start=1):
            if deadline:
                deadline.check()
            size_b, size_a = im_b.size, im_a.size
            permitted = pnum in allowed_set
            bbox, changed_px = None, 0
            if size_b != size_a:
                report["errors"].append(f"Slide {pnum} rendered dimensions changed: {size_b} -> {size_a}.")
            else:
                gray_b = im_b.convert("L").filter(ImageFilter.GaussianBlur(blur_radius))
                gray_a = im_a.convert("L").filter(ImageFilter.GaussianBlur(blur_radius))
                diff = ImageChops.difference(gray_b, gray_a)
                mask = diff.point(lambda p: 255 if p > pixel_threshold else 0)
                changed_px = mask.histogram()[255]
                bbox = mask.getbbox() if changed_px >= min_change_pixels else None
                if bbox is not None and not permitted:
                    report["errors"].append(
                        f"PIXEL_SCOPE_VIOLATION: Slide {pnum} changed visually (bbox={bbox}, changed_px={changed_px}) outside allowed slides {sorted(allowed_set)}."
                    )
                if bbox is not None and pnum in windows:
                    x0, y0, x1, y1 = windows[pnum]
                    width, height = size_b
                    if not (x0 * width <= bbox[0] and y0 * height <= bbox[1] and x1 * width >= bbox[2] and y1 * height >= bbox[3]):
                        report["errors"].append(
                            f"PIXEL_WINDOW_VIOLATION: Slide {pnum} visual change bbox {bbox} exceeded allowed window {(x0, y0, x1, y1)} on {width}x{height}."
                        )
            report["pages"].append({
                "slide": pnum, "visual_change_allowed": permitted, "size_px": list(size_b),
                "changed_px": changed_px, "changed_bbox_px": list(bbox) if bbox else None,
            })
        report["before_pdf_sha256"] = sha256_file(before_pdf)
        report["after_pdf_sha256"] = sha256_file(after_pdf)
        report["status"] = "pass" if not report["errors"] else "fail"
        return report
    except Exception as exc:
        report["status"] = "unavailable" if isinstance(exc, (TimeoutError, subprocess.TimeoutExpired)) else "fail"
        report["errors"].append(f"Pixel scope audit {report['status']}: {type(exc).__name__}: {exc}")
        return report


def write_qa_markdown(report: Dict[str, Any], md_path: Path) -> None:
    render = report.get("rendering", {})
    lines = [
        "# Academic PPT QA & Render Verification Report", "",
        f"- **Deck**: `{report.get('pptx_path')}`",
        f"- **PPTX SHA-256**: `{report.get('pptx_sha256')}`",
        f"- **Slides**: `{report.get('slide_count', 0)}` (`{report.get('slide_dimensions_in', [0, 0])[0]}in x {report.get('slide_dimensions_in', [0, 0])[1]}in`)",
        f"- **Structural Status**: `{report.get('overall_structural_status')}` (Errors: {report.get('error_count')}, Warnings: {report.get('warning_count')})",
        f"- **Render Status**: `{render.get('render_status', 'skipped')}`; published=`{render.get('published', False)}`",
        f"- **Page counts**: PPTX=`{render.get('pptx_slide_count')}`, PDF=`{render.get('pdf_page_count')}` via `{render.get('pdf_page_count_method')}`, PNG=`{render.get('png_count', len(render.get('png_paths', [])))}`",
        f"- **PDF SHA-256**: `{render.get('pdf_sha256')}`",
        f"- **PDF Preview**: `{render.get('pdf_path')}`",
        f"- **PNG Previews**: `{len(render.get('png_paths', []))}` files",
        f"- **Contact Sheet**: `{render.get('contact_sheet_path')}`", "",
        "Numeric checks are lexical grounding checks only; they do not claim semantic verification or OCR of scanned sources.", "",
        "## Issues & Warnings",
    ]
    if not report.get("issues"):
        lines.append("- None. All automated structural checks passed.")
    else:
        for issue in report["issues"]:
            lines.append(f"- **[{issue['severity']}]** `{issue['code']}` (slide={issue.get('slide')}): {issue['message']}")
    if render.get("errors") or render.get("warnings"):
        lines.extend(["", "## Rendering Notes / Errors"])
        lines.extend(f"- ERROR: {error}" for error in render.get("errors", []))
        lines.extend(f"- WARNING: {warning}" for warning in render.get("warnings", []))
    if render.get("png_files"):
        lines.extend(["", "## Per-page PNG artifacts"])
        for info in render["png_files"]:
            lines.append(f"- Page {info['page']}: `{info['path']}`; {info.get('width_px')}x{info.get('height_px')} px; {info['bytes']} bytes; SHA-256 `{info['sha256']}`")
    pixel = report.get("pixel_scope_audit")
    if pixel:
        lines.extend(["", f"## Rendered Pixel-Diff Scope Audit (`{pixel.get('status')}`)",
                      f"- Allowed Visual Slides: `{pixel.get('allowed_slides')}`"])
        lines.extend(f"- **ERROR**: {error}" for error in pixel.get("errors", []))
    md_path.write_text("\n".join(lines), encoding="utf-8")


def _finalize_counts(qa: Dict[str, Any]) -> None:
    qa["error_count"] = sum(1 for issue in qa.get("issues", []) if issue.get("severity") == "ERROR")
    qa["warning_count"] = sum(1 for issue in qa.get("issues", []) if issue.get("severity") == "WARNING")
    qa["overall_structural_status"] = "PASS" if qa["error_count"] == 0 else "NEEDS_FIX"
    qa["deliverable_status"] = "ok" if qa["error_count"] == 0 else "error"


def _minimal_failure_report(pptx_path: Path, message: str) -> Dict[str, Any]:
    return {
        "generated_at": datetime.now(timezone.utc).isoformat(),
        "pptx_path": str(pptx_path), "pptx_sha256": None,
        "slide_count": 0, "slide_dimensions_in": [0, 0],
        "overall_structural_status": "NEEDS_FIX", "error_count": 1, "warning_count": 0,
        "issues": [_issue("ERROR", "VERIFY_TOOL_ERROR", None, message)],
        "slides": [], "rendering": {"render_status": "failed_tool", "published": False, "pdf_path": None, "png_paths": [], "png_files": [], "errors": [message]},
        "deliverable_status": "error",
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Render PPTX to PDF/PNG and run automated structural & evidence QA.")
    parser.add_argument("--pptx", required=True, help="Path to .pptx deck to verify.")
    parser.add_argument("--out-dir", required=True, help="Directory for rendered PDF/PNGs and qa_report.json/.md.")
    parser.add_argument("--target-slides", type=int, default=None, help="Expected exact slide count (optional).")
    parser.add_argument("--duration-minutes", type=float, default=None, help="Target talk duration in minutes for pacing check (optional).")
    parser.add_argument("--evidence-map", default=None, help="Path to evidence_map.json (optional; explicit missing file is an ERROR).")
    parser.add_argument("--source-dir", default=None, help="Directory with extracted text/csv for numeric grounding check.")
    parser.add_argument("--before-pdf", default=None, help="Optional baseline rendered PDF for pixel-diff scope audit.")
    parser.add_argument("--after-pdf", default=None, help="Optional revised rendered PDF (defaults to newly rendered PDF).")
    parser.add_argument("--allow-visual-slides", default="", help="Comma-separated 1-based slide indices allowed to change visually (e.g. '2,3').")
    parser.add_argument("--visual-window", action="append", default=[], help="Optional normalized visual change window 'slide:x0,y0,x1,y1' (repeatable).")
    parser.add_argument("--pixel-blur", type=float, default=3.0, help="Gaussian blur radius for pixel-diff tolerance (default 3.0).")
    parser.add_argument("--pixel-threshold", type=int, default=30, help="Grayscale difference threshold 0-255 for pixel-diff (default 30).")
    parser.add_argument("--pixel-min-change", type=int, default=64, help="Minimum changed pixels to count a slide as visually changed (default 64).")
    parser.add_argument("--skip-render", action="store_true", help="Skip LibreOffice PDF/PNG rendering (structural QA only).")
    parser.add_argument("--dpi", type=int, default=150, help="PNG render DPI.")
    parser.add_argument("--render-timeout", type=float, default=120, help="LibreOffice conversion timeout in seconds (default 120).")
    parser.add_argument("--raster-timeout", type=float, default=90, help="PDF rasterization timeout in seconds (default 90).")
    parser.add_argument("--deadline-seconds", type=float, default=None, help="Optional monotonic total verification budget in seconds.")
    args = parser.parse_args()

    pptx_path, out_dir = Path(args.pptx), Path(args.out_dir)
    deadline = Deadline(args.deadline_seconds)
    tool_status = "ok"
    try:
        out_dir.mkdir(parents=True, exist_ok=True)
        if not pptx_path.is_file():
            raise FileNotFoundError(f"PPTX does not exist: {pptx_path}")
        if args.deadline_seconds is not None and args.deadline_seconds <= 0:
            raise ValueError("--deadline-seconds must be positive")
        qa = audit_deck(
            pptx_path=pptx_path,
            target_slides=args.target_slides,
            duration_minutes=args.duration_minutes,
            evidence_map_path=Path(args.evidence_map) if args.evidence_map else None,
            source_text_dir=Path(args.source_dir) if args.source_dir else None,
        )
        deadline.check()
    except Exception as exc:
        qa = _minimal_failure_report(pptx_path, f"{type(exc).__name__}: {exc}")
        tool_status = "error"

    if tool_status == "ok":
        if args.skip_render:
            qa["rendering"] = {
                "render_status": "skipped", "published": False,
                "pptx_sha256": qa.get("pptx_sha256"), "pdf_path": None, "pdf_sha256": None,
                "pdf_page_count": None, "pptx_slide_count": qa.get("slide_count"),
                "png_count": 0, "png_paths": [], "png_files": [], "errors": [], "warnings": [],
            }
        else:
            qa["rendering"] = render_pptx_to_pdf_and_png(
                pptx_path,
                out_dir / "render",
                dpi=args.dpi,
                render_timeout=args.render_timeout,
                raster_timeout=args.raster_timeout,
                expected_slide_count=qa["slide_count"],
                deadline=deadline,
                pptx_sha256=qa.get("pptx_sha256"),
            )
            rendering = qa["rendering"]
            if rendering.get("render_status") != "ok":
                qa["issues"].append(_issue("ERROR", "RENDER_FAILED", None,
                                           f"Render status {rendering.get('render_status')}: {'; '.join(rendering.get('errors', []))[:1000]}"))
            if rendering.get("page_counts_match") is False or rendering.get("render_status") == "failed_page_count_mismatch":
                qa["issues"].append(_issue("ERROR", "RENDER_PAGE_COUNT_MISMATCH", None,
                                           f"PPTX={rendering.get('pptx_slide_count')}, PDF={rendering.get('pdf_page_count')}, generated PNG={rendering.get('generated_png_count', 0)}."))

        if args.before_pdf:
            after_pdf_str = args.after_pdf or qa["rendering"].get("pdf_path")
            try:
                allowed = [int(x.strip()) for x in args.allow_visual_slides.split(",") if x.strip()]
                windows: Dict[int, Tuple[float, float, float, float]] = {}
                for spec in args.visual_window:
                    slide_part, coords_part = spec.split(":", 1)
                    coords = tuple(float(value.strip()) for value in coords_part.split(","))
                    if len(coords) != 4:
                        raise ValueError(f"Invalid --visual-window {spec!r}")
                    windows[int(slide_part.strip())] = coords  # type: ignore
                if not after_pdf_str:
                    raise FileNotFoundError("No after PDF is available because rendering failed or was skipped.")
                pixel = run_pixel_scope_audit(
                    Path(args.before_pdf), Path(after_pdf_str), allowed, windows=windows,
                    blur_radius=args.pixel_blur, pixel_threshold=args.pixel_threshold,
                    min_change_pixels=args.pixel_min_change, raster_timeout=args.raster_timeout,
                    deadline=deadline,
                )
            except Exception as exc:
                pixel = {
                    "status": "unavailable", "allowed_slides": [], "pages": [],
                    "errors": [f"Pixel scope audit could not execute: {type(exc).__name__}: {exc}"],
                }
            qa["pixel_scope_audit"] = pixel
            if pixel.get("status") != "pass":
                code = "PIXEL_SCOPE_AUDIT_FAIL" if pixel.get("status") == "fail" else "PIXEL_SCOPE_UNAVAILABLE"
                for error in pixel.get("errors", []) or [f"Pixel scope status is {pixel.get('status')}"]:
                    qa["issues"].append(_issue("ERROR", code, None, error))

    _finalize_counts(qa)
    qa_json, qa_md = out_dir / "qa_report.json", out_dir / "qa_report.md"
    try:
        qa_json.write_text(json.dumps(qa, ensure_ascii=False, indent=2), encoding="utf-8")
        write_qa_markdown(qa, qa_md)
    except Exception as exc:
        tool_status = "error"
        print(json.dumps({
            "status": "error", "deliverable_status": "error",
            "error": f"Could not write QA report: {type(exc).__name__}: {exc}",
            "qa_json": str(qa_json), "qa_md": str(qa_md),
        }, ensure_ascii=False, indent=2))
        return 2

    rendering = qa.get("rendering", {})
    print(json.dumps({
        "status": tool_status,
        "deliverable_status": qa["deliverable_status"],
        "overall_structural_status": qa["overall_structural_status"],
        "error_count": qa["error_count"], "warning_count": qa["warning_count"],
        "pptx_sha256": qa.get("pptx_sha256"),
        "pdf_sha256": rendering.get("pdf_sha256"),
        "pdf_page_count": rendering.get("pdf_page_count"),
        "pdf_page_count_method": rendering.get("pdf_page_count_method"),
        "render_status": rendering.get("render_status"),
        "render_published": rendering.get("published", False),
        "pixel_scope_status": qa.get("pixel_scope_audit", {}).get("status"),
        "pdf_path": rendering.get("pdf_path"), "png_count": len(rendering.get("png_paths", [])),
        "qa_json": str(qa_json), "qa_md": str(qa_md),
    }, ensure_ascii=False, indent=2))
    if tool_status == "error":
        return 2
    return 2 if qa["error_count"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
