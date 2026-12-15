#!/usr/bin/env python3
"""
Stage 4: Real Rendering (PDF + PNG + Contact Sheet) & Structural/Evidence QA Auditor.

1. Converts .pptx -> .pdf via LibreOffice (with isolated user profile).
2. Rasterizes .pdf -> slide_001.png ... via pdftoppm (or PyMuPDF fallback).
3. Builds a contact_sheet.png grid (via Pillow) for fast visual inspection.
4. Runs deterministic QA checks:
   - Slide count vs target budget
   - Out-of-bounds shapes & pairwise content-shape overlap
   - Text density & estimated vertical overflow
   - Image aspect-ratio distortion (> 6%)
   - Missing fonts vs container fc-list
   - Speaker notes completeness
   - Evidence map coverage & numeric grounding check
5. Emits qa_report.json and qa_report.md with honest render_status.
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
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE


EMU_PER_INCH = 914400.0


def emu_to_in(val: Any) -> float:
    return float(val) / EMU_PER_INCH if val is not None else 0.0


def find_soffice() -> Optional[str]:
    for cand in ("soffice", "libreoffice"):
        found = shutil.which(cand)
        if found:
            return found
    return None


def render_pptx_to_pdf_and_png(
    pptx_path: Path, render_dir: Path, dpi: int = 150
) -> Dict[str, Any]:
    # Clean stale rendered PDF/PNGs so old previews never masquerade as current output
    if render_dir.exists():
        shutil.rmtree(render_dir, ignore_errors=True)
    render_dir.mkdir(parents=True, exist_ok=True)
    result: Dict[str, Any] = {
        "render_status": "not_run",
        "pdf_path": None,
        "png_paths": [],
        "contact_sheet_path": None,
        "errors": [],
    }

    soffice = find_soffice()
    if not soffice:
        result["render_status"] = "failed_no_soffice"
        result["errors"].append("LibreOffice (soffice/libreoffice) is not installed in PATH.")
        return result

    profile_dir = Path(tempfile.mkdtemp(prefix="lo_profile_"))
    try:
        profile_uri = profile_dir.as_uri()
        cmd = [
            soffice,
            f"-env:UserInstallation={profile_uri}",
            "--headless",
            "--norestore",
            "--convert-to",
            "pdf",
            "--outdir",
            str(render_dir),
            str(pptx_path),
        ]
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=180, check=False)
        expected_pdf = render_dir / f"{pptx_path.stem}.pdf"
        if proc.returncode != 0 or not expected_pdf.exists():
            result["render_status"] = "failed_soffice_convert"
            result["errors"].append(
                f"soffice exited {proc.returncode}: {(proc.stderr or proc.stdout).strip()[:500]}"
            )
            return result
        result["pdf_path"] = str(expected_pdf)
    except Exception as exc:
        result["render_status"] = "failed_soffice_exception"
        result["errors"].append(str(exc))
        return result
    finally:
        shutil.rmtree(profile_dir, ignore_errors=True)

    # Rasterize PDF -> PNGs
    png_dir = render_dir / "slides_png"
    png_dir.mkdir(exist_ok=True)
    pdf_path = Path(result["pdf_path"])

    pdftoppm = shutil.which("pdftoppm")
    rasterized = False
    if pdftoppm:
        try:
            prefix = png_dir / "slide"
            proc = subprocess.run(
                [pdftoppm, "-png", "-r", str(dpi), str(pdf_path), str(prefix)],
                capture_output=True,
                text=True,
                timeout=120,
                check=False,
            )
            pngs = sorted(png_dir.glob("slide-*.png"))
            if proc.returncode == 0 and pngs:
                result["png_paths"] = [str(p) for p in pngs]
                rasterized = True
            else:
                result["errors"].append(f"pdftoppm warning: {(proc.stderr or '').strip()[:300]}")
        except Exception as exc:
            result["errors"].append(f"pdftoppm exception: {exc}")

    if not rasterized:
        try:
            import fitz  # type: ignore

            doc = fitz.open(str(pdf_path))
            pngs: List[str] = []
            for idx, page in enumerate(doc, start=1):
                out_png = png_dir / f"slide-{idx:03d}.png"
                pix = page.get_pixmap(dpi=dpi)
                pix.save(str(out_png))
                pngs.append(str(out_png))
            doc.close()
            if pngs:
                result["png_paths"] = pngs
                rasterized = True
        except Exception as exc:
            result["errors"].append(f"PyMuPDF rasterization fallback failed: {exc}")

    if rasterized:
        result["render_status"] = "ok"
        # Optional contact sheet
        try:
            from PIL import Image  # type: ignore

            imgs = [Image.open(p) for p in result["png_paths"]]
            if imgs:
                thumb_w = 480
                thumb_h = int(thumb_w * imgs[0].height / max(1, imgs[0].width))
                cols = min(3, len(imgs))
                rows = math.ceil(len(imgs) / cols)
                pad = 16
                sheet = Image.new(
                    "RGB",
                    (cols * thumb_w + (cols + 1) * pad, rows * thumb_h + (rows + 1) * pad),
                    (240, 242, 245),
                )
                for i, im in enumerate(imgs):
                    r, c = divmod(i, cols)
                    resized = im.resize((thumb_w, thumb_h))
                    sheet.paste(resized, (pad + c * (thumb_w + pad), pad + r * (thumb_h + pad)))
                    im.close()
                cs_path = render_dir / "contact_sheet.png"
                sheet.save(str(cs_path))
                result["contact_sheet_path"] = str(cs_path)
        except Exception as exc:
            result["errors"].append(f"contact_sheet skipped: {exc}")
    else:
        result["render_status"] = "partial_pdf_only"

    return result


def _iter_shapes_all(shapes: Any) -> List[Any]:
    out: List[Any] = []
    for sh in shapes:
        if getattr(sh, "shape_type", None) == MSO_SHAPE_TYPE.GROUP and hasattr(sh, "shapes"):
            out.extend(_iter_shapes_all(sh.shapes))
        else:
            out.append(sh)
    return out


def _extract_slide_all_text(slide: Any) -> str:
    parts: List[str] = []
    for sh in _iter_shapes_all(slide.shapes):
        if sh.has_text_frame:
            t = sh.text_frame.text.strip()
            if t:
                parts.append(t)
        elif sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    ct = cell.text.strip()
                    if ct:
                        parts.append(ct)
    return " ".join(parts)


def analyze_rendered_pngs(png_paths: List[str]) -> List[Dict[str, Any]]:
    """Compute per-slide whitespace ratio and edge-clip risk from real rendered PNGs for text-only agents."""
    metrics: List[Dict[str, Any]] = []
    try:
        from PIL import Image  # type: ignore
    except Exception:
        return metrics

    for idx, p_str in enumerate(png_paths, start=1):
        try:
            with Image.open(p_str) as im:
                rgb = im.convert("RGB")
                # Downscale for fast, deterministic pixel audit
                small = rgb.resize((320, max(1, int(320 * rgb.height / max(1, rgb.width)))))
                w, h = small.size
                px = list(small.getdata())
                # Estimate background color from 4 corners
                corners = [px[0], px[w - 1], px[(h - 1) * w], px[h * w - 1]]
                bg = tuple(sorted(c[ch] for c in corners)[1] for ch in range(3))

                def is_bg(c: Tuple[int, int, int]) -> bool:
                    return abs(c[0] - bg[0]) + abs(c[1] - bg[1]) + abs(c[2] - bg[2]) <= 36

                bg_count = sum(1 for c in px if is_bg(c))
                whitespace_pct = round(100.0 * bg_count / max(1, len(px)), 1)

                # Check outer 2px border for ink touching edge (clip risk)
                edge_pixels = []
                for x in range(w):
                    edge_pixels.append(px[x])
                    edge_pixels.append(px[(h - 1) * w + x])
                for y in range(h):
                    edge_pixels.append(px[y * w])
                    edge_pixels.append(px[y * w + (w - 1)])
                edge_ink_pct = round(100.0 * sum(1 for c in edge_pixels if not is_bg(c)) / max(1, len(edge_pixels)), 1)
                clip_risk = edge_ink_pct >= 8.0 and whitespace_pct > 25.0

                density_label = "balanced"
                if whitespace_pct > 92.0:
                    density_label = "sparse"
                elif whitespace_pct < 32.0:
                    density_label = "crowded"

                metrics.append(
                    {
                        "slide_index": idx,
                        "whitespace_pct": whitespace_pct,
                        "edge_ink_pct": edge_ink_pct,
                        "edge_clip_risk": clip_risk,
                        "density_label": density_label,
                    }
                )
        except Exception:
            continue
    return metrics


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
    x1 = max(a[0], b[0])
    y1 = max(a[1], b[1])
    x2 = min(a[2], b[2])
    y2 = min(a[3], b[3])
    if x2 <= x1 or y2 <= y1:
        return 0.0
    return (x2 - x1) * (y2 - y1)


def estimate_text_overflow(shape: Any) -> Optional[Dict[str, Any]]:
    if not shape.has_text_frame:
        return None
    text = shape.text_frame.text.strip()
    if not text:
        return None
    w_in = emu_to_in(shape.width)
    h_in = emu_to_in(shape.height)
    if w_in <= 0.2 or h_in <= 0.15:
        return None

    # Estimate font size (default 16pt for body, 26pt for title)
    font_pts: List[float] = []
    for p in shape.text_frame.paragraphs:
        if p.font and p.font.size:
            font_pts.append(p.font.size.pt)
        for r in p.runs:
            if r.font and r.font.size:
                font_pts.append(r.font.size.pt)
    avg_pt = sum(font_pts) / len(font_pts) if font_pts else 16.0

    # Conservative chars-per-line estimate (CJK counts as ~1.8x Latin width)
    est_lines = 0
    usable_w_pt = max(36.0, (w_in - 0.15) * 72.0)
    for p in shape.text_frame.paragraphs:
        ptxt = p.text or ""
        if not ptxt.strip():
            est_lines += 1
            continue
        weighted_chars = sum(1.75 if ord(ch) > 127 else 0.58 for ch in ptxt)
        line_w = weighted_chars * avg_pt
        est_lines += max(1, math.ceil(line_w / usable_w_pt))

    est_height_in = (est_lines * avg_pt * 1.32) / 72.0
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
    "fig": "fig",
    "figure": "fig",
    "fig.": "fig",
    "图": "fig",
    "table": "table",
    "tab": "table",
    "tab.": "table",
    "表": "table",
    "eq": "eq",
    "equation": "eq",
    "eq.": "eq",
    "式": "eq",
}


def _norm_citation_label(raw: str) -> Optional[str]:
    return CITATION_LABEL_NORM.get(raw.strip().lower().rstrip("."))


def extract_citation_keys(text: str) -> set:
    """Return normalized {'fig:3', 'table:2', 'eq:1', ...} keys found in text."""
    keys: set = set()
    for m in CITATION_RE.finditer(text or ""):
        label_raw = m.group(1) or m.group(3)
        num = m.group(2) or m.group(4)
        label = _norm_citation_label(label_raw or "")
        if label and num:
            keys.add(f"{label}:{num.lower()}")
    return keys


def _collect_source_dirs_and_files(source_text_dir: Path) -> Tuple[List[Path], List[Path]]:
    """Collect text files and asset files from source_text_dir plus any input_dir referenced in source_manifest.json."""
    search_dirs: List[Path] = []
    if source_text_dir and source_text_dir.exists():
        search_dirs.append(source_text_dir)
        manifest = source_text_dir / "source_manifest.json"
        if manifest.exists():
            try:
                mdoc = json.loads(manifest.read_text(encoding="utf-8-sig"))
                in_dir = mdoc.get("input_dir")
                if in_dir and Path(in_dir).exists() and Path(in_dir) not in search_dirs:
                    search_dirs.append(Path(in_dir))
            except Exception:
                pass
    text_files: List[Path] = []
    asset_files: List[Path] = []
    seen: set = set()
    text_exts = {".txt", ".md", ".csv", ".tsv"}
    asset_exts = {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".svg"}
    for d in search_dirs:
        for f in d.rglob("*"):
            if not f.is_file() or str(f) in seen:
                continue
            seen.add(str(f))
            ext = f.suffix.lower()
            if ext in text_exts:
                text_files.append(f)
            elif ext in asset_exts:
                asset_files.append(f)
    return text_files, asset_files


def build_citation_catalog(source_text_dir: Path) -> set:
    """Build the set of figure/table/equation numbers that actually exist in the source corpus."""
    catalog: set = set()
    if not source_text_dir or not source_text_dir.exists():
        return catalog

    text_files, asset_files = _collect_source_dirs_and_files(source_text_dir)
    for f in text_files:
        try:
            catalog |= extract_citation_keys(f.read_text(encoding="utf-8", errors="replace"))
        except Exception:
            pass

    for f in asset_files:
        m = re.match(r"(?i)(fig|figure|table|tab|eq|equation|图|表|式)[\s._-]*(\d+[a-z]?)", f.stem)
        if m:
            label = _norm_citation_label(m.group(1))
            if label:
                catalog.add(f"{label}:{m.group(2).lower()}")
    return catalog


def _png_page_num(png_path: Path) -> int:
    m = re.search(r"(\d+)", png_path.name)
    return int(m.group(1)) if m else 0


def _rasterize_pdf_pages(pdf_path: Path, dpi: int) -> Optional[List[Any]]:
    """Return one RGB PIL image per PDF page, using PyMuPDF or a pdftoppm+Pillow fallback."""
    # Preferred: PyMuPDF
    try:
        import fitz  # type: ignore
        from PIL import Image  # type: ignore

        doc = fitz.open(str(pdf_path))
        imgs: List[Any] = []
        for page in doc:
            pix = page.get_pixmap(dpi=dpi, colorspace=fitz.csRGB, alpha=False)
            imgs.append(Image.frombytes("RGB", (pix.width, pix.height), pix.samples))
        doc.close()
        return imgs
    except Exception:
        pass

    # Fallback: pdftoppm + Pillow
    pdftoppm = shutil.which("pdftoppm")
    if not pdftoppm:
        return None
    try:
        from PIL import Image  # type: ignore

        with tempfile.TemporaryDirectory(prefix="pxdiff_") as tmp:
            prefix = Path(tmp) / "page"
            proc = subprocess.run(
                [pdftoppm, "-png", "-r", str(dpi), str(pdf_path), str(prefix)],
                capture_output=True,
                text=True,
                timeout=180,
                check=False,
            )
            pngs = sorted(Path(tmp).glob("page-*.png"), key=_png_page_num)
            if proc.returncode != 0 or not pngs:
                return None
            return [Image.open(p).convert("RGB") for p in pngs]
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
) -> Dict[str, Any]:
    """Compare before/after rendered PDFs pixel-by-pixel to prove visual edit isolation.

    A small Gaussian blur + magnitude threshold absorbs the sub-pixel anti-aliasing
    noise LibreOffice can introduce when re-rendering an otherwise identical slide
    (which otherwise produces false `PIXEL_SCOPE_VIOLATION` flags), while still
    catching real text/image/layout changes.
    """
    windows = windows or {}
    allowed_set = set(allowed_slides)
    report: Dict[str, Any] = {
        "status": "unavailable",
        "before_pdf": str(before_pdf),
        "after_pdf": str(after_pdf),
        "allowed_slides": sorted(allowed_set),
        "dpi": dpi,
        "blur_radius": blur_radius,
        "pixel_threshold": pixel_threshold,
        "min_change_pixels": min_change_pixels,
        "pages": [],
        "errors": [],
    }
    if not before_pdf.exists() or not after_pdf.exists():
        report["errors"].append("before_pdf or after_pdf does not exist.")
        return report

    before_imgs = _rasterize_pdf_pages(before_pdf, dpi)
    after_imgs = _rasterize_pdf_pages(after_pdf, dpi)
    if before_imgs is None or after_imgs is None:
        report["status"] = "unavailable"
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

    for idx, (im_b, im_a) in enumerate(zip(before_imgs, after_imgs), start=1):
        pnum = idx
        size_b = im_b.size
        size_a = im_a.size
        permitted = pnum in allowed_set
        bbox = None
        changed_px = 0
        if size_b != size_a:
            report["errors"].append(f"Slide {pnum} rendered dimensions changed: {size_b} -> {size_a}.")
        else:
            gb = im_b.convert("L").filter(ImageFilter.GaussianBlur(blur_radius))
            ga = im_a.convert("L").filter(ImageFilter.GaussianBlur(blur_radius))
            diff = ImageChops.difference(gb, ga)
            mask = diff.point(lambda p: 255 if p > pixel_threshold else 0)
            changed_px = mask.histogram()[255]
            bbox = mask.getbbox() if changed_px >= min_change_pixels else None
            if bbox is not None and not permitted:
                report["errors"].append(
                    f"PIXEL_SCOPE_VIOLATION: Slide {pnum} changed visually (bbox={bbox}, changed_px={changed_px}) outside allowed slides {sorted(allowed_set)}."
                )
            if bbox is not None and pnum in windows:
                x0, y0, x1, y1 = windows[pnum]
                w, h = size_b
                if not (x0 * w <= bbox[0] and y0 * h <= bbox[1] and x1 * w >= bbox[2] and y1 * h >= bbox[3]):
                    report["errors"].append(
                        f"PIXEL_WINDOW_VIOLATION: Slide {pnum} visual change bbox {bbox} exceeded allowed window {(x0, y0, x1, y1)} on {w}x{h}."
                    )
        report["pages"].append(
            {
                "slide": pnum,
                "visual_change_allowed": permitted,
                "size_px": list(size_b),
                "changed_px": changed_px,
                "changed_bbox_px": list(bbox) if bbox else None,
            }
        )

    report["before_pdf_sha256"] = hashlib.sha256(before_pdf.read_bytes()).hexdigest()
    report["after_pdf_sha256"] = hashlib.sha256(after_pdf.read_bytes()).hexdigest()
    report["status"] = "pass" if not report["errors"] else "fail"
    return report


def audit_deck(
    pptx_path: Path,
    target_slides: Optional[int] = None,
    duration_minutes: Optional[float] = None,
    evidence_map_path: Optional[Path] = None,
    source_text_dir: Optional[Path] = None,
) -> Dict[str, Any]:
    prs = Presentation(str(pptx_path))
    slide_w = emu_to_in(prs.slide_width)
    slide_h = emu_to_in(prs.slide_height)

    issues: List[Dict[str, Any]] = []
    slide_summaries: List[Dict[str, Any]] = []
    used_fonts = set()

    if target_slides is not None and len(prs.slides) != target_slides:
        issues.append(
            {
                "severity": "ERROR",
                "code": "SLIDE_BUDGET_VIOLATION",
                "slide": None,
                "message": f"Deck has {len(prs.slides)} slides, expected {target_slides}.",
            }
        )

    for s_idx, slide in enumerate(prs.slides, start=1):
        boxes: List[Tuple[str, Tuple[float, float, float, float]]] = []
        slide_text_parts: List[str] = []

        for sh in slide.shapes:
            l = emu_to_in(sh.left)
            t = emu_to_in(sh.top)
            w = emu_to_in(sh.width)
            h = emu_to_in(sh.height)
            r = l + w
            b = t + h

            # Ignore full-slide background shapes for overlap
            is_full_bg = (w >= slide_w * 0.92 and h >= slide_h * 0.92)
            has_visible_content = False

            if sh.has_text_frame:
                txt = sh.text_frame.text.strip()
                if txt:
                    has_visible_content = True
                    slide_text_parts.append(txt)
                    for p in sh.text_frame.paragraphs:
                        if p.font and p.font.name:
                            used_fonts.add(p.font.name)
                        for run in p.runs:
                            if run.font and run.font.name:
                                used_fonts.add(run.font.name)
                    ov = estimate_text_overflow(sh)
                    if ov:
                        issues.append(
                            {
                                "severity": "WARNING",
                                "code": "POSSIBLE_TEXT_OVERFLOW",
                                "slide": s_idx,
                                "message": f"Shape '{ov['shape']}' estimated height {ov['est_height_in']}in > box {ov['box_height_in']}in (~{ov['est_lines']} lines @ {ov['avg_font_pt']}pt).",
                            }
                        )
            elif sh.has_table or sh.shape_type == MSO_SHAPE_TYPE.PICTURE or sh.has_chart:
                has_visible_content = True

            if has_visible_content:
                if l < -0.08 or t < -0.08 or r > slide_w + 0.08 or b > slide_h + 0.08:
                    issues.append(
                        {
                            "severity": "ERROR",
                            "code": "SHAPE_OUT_OF_BOUNDS",
                            "slide": s_idx,
                            "message": f"Shape '{sh.name}' bounds ({l:.2f},{t:.2f},{r:.2f},{b:.2f}) exceed slide ({slide_w:.2f}x{slide_h:.2f}).",
                        }
                    )
                if not is_full_bg and w > 0.1 and h > 0.1:
                    boxes.append((sh.name, (l, t, r, b)))

            # Image aspect ratio distortion check
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE and h > 0:
                try:
                    from PIL import Image  # type: ignore
                    import io

                    with Image.open(io.BytesIO(sh.image.blob)) as im:
                        nat_ratio = im.width / float(max(1, im.height))
                    disp_ratio = w / float(h)
                    distortion = abs(disp_ratio - nat_ratio) / max(0.001, nat_ratio)
                    if distortion > 0.06:
                        issues.append(
                            {
                                "severity": "WARNING",
                                "code": "IMAGE_ASPECT_DISTORTION",
                                "slide": s_idx,
                                "message": f"Picture '{sh.name}' distorted by {distortion*100:.1f}% (natural={nat_ratio:.2f}, rendered={disp_ratio:.2f}).",
                            }
                        )
                except Exception:
                    pass

        # Pairwise overlap check
        for i in range(len(boxes)):
            for j in range(i + 1, len(boxes)):
                name_a, box_a = boxes[i]
                name_b, box_b = boxes[j]
                inter = rect_intersection_area(box_a, box_b)
                if inter > 0.05:
                    area_a = (box_a[2] - box_a[0]) * (box_a[3] - box_a[1])
                    area_b = (box_b[2] - box_b[0]) * (box_b[3] - box_b[1])
                    min_area = max(0.01, min(area_a, area_b))
                    if inter / min_area > 0.15:
                        issues.append(
                            {
                                "severity": "ERROR",
                                "code": "SHAPE_OVERLAP",
                                "slide": s_idx,
                                "message": f"Shapes '{name_a}' and '{name_b}' overlap by {inter:.2f} sq.in ({inter/min_area*100:.0f}% of smaller shape).",
                            }
                        )

        notes_text = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes_text = slide.notes_slide.notes_text_frame.text.strip()
        if not notes_text:
            issues.append(
                {
                    "severity": "WARNING",
                    "code": "MISSING_SPEAKER_NOTES",
                    "slide": s_idx,
                    "message": f"Slide {s_idx} has empty speaker notes.",
                }
            )

        def _is_visual(sh: Any) -> bool:
            if sh.shape_type in (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.CHART, MSO_SHAPE_TYPE.TABLE):
                return True
            if sh.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and not sh.is_placeholder:
                return True
            try:
                if getattr(sh, "image", None) is not None:
                    return True
            except Exception:
                pass
            return False

        visual_count = sum(1 for sh in _iter_shapes_all(slide.shapes) if _is_visual(sh))
        slide_summaries.append(
            {
                "slide_index": s_idx,
                "title": slide.shapes.title.text.strip() if slide.shapes.title else "",
                "total_text_chars": sum(len(x) for x in slide_text_parts),
                "notes_chars": len(notes_text),
                "visual_elements": visual_count,
            }
        )

    # Pacing / duration check (parse "Est: Ns" cues from speaker notes)
    pacing_summary: Dict[str, Any] = {"checked": False}
    if duration_minutes is not None and duration_minutes > 0:
        est_re = re.compile(r"Est:\s*(\d+)\s*s", re.IGNORECASE)
        est_list: List[int] = []
        for slide in prs.slides:
            nt = slide.notes_slide.notes_text_frame.text if (slide.has_notes_slide and slide.notes_slide.notes_text_frame) else ""
            m = est_re.search(nt)
            if m:
                est_list.append(int(m.group(1)))
        target_sec = int(round(duration_minutes * 60))
        total_sec = sum(est_list)
        pacing_summary = {
            "checked": True,
            "target_seconds": target_sec,
            "annotated_slides": len(est_list),
            "total_estimated_seconds": total_sec,
        }
        if est_list and abs(total_sec - target_sec) > max(30, int(target_sec * 0.15)):
            issues.append(
                {
                    "severity": "WARNING",
                    "code": "PACING_DURATION_MISMATCH",
                    "slide": None,
                    "message": f"Annotated talk time ({total_sec}s across {len(est_list)} slides) deviates >15% from target {target_sec}s ({duration_minutes} min).",
                }
            )

    # Font availability check
    sys_fonts = get_system_fonts()
    missing_fonts: List[str] = []
    if sys_fonts is not None:
        for fn in sorted(used_fonts):
            if fn.lower() not in sys_fonts:
                missing_fonts.append(fn)
        if missing_fonts:
            issues.append(
                {
                    "severity": "WARNING",
                    "code": "FONT_MISSING_IN_CONTAINER",
                    "slide": None,
                    "message": f"Fonts referenced in deck not found via fc-list: {missing_fonts}. LibreOffice may substitute fallback fonts.",
                }
            )

    # Evidence map & numeric grounding check
    evidence_summary: Dict[str, Any] = {"checked": False}
    if evidence_map_path and evidence_map_path.exists():
        ev = json.loads(evidence_map_path.read_text(encoding="utf-8"))
        ev_slides = ev.get("slides", [])
        evidence_summary["checked"] = True
        evidence_summary["mapped_slides"] = len(ev_slides)
        if len(ev_slides) != len(prs.slides):
            issues.append(
                {
                    "severity": "WARNING",
                    "code": "EVIDENCE_SLIDE_COUNT_MISMATCH",
                    "slide": None,
                    "message": f"evidence_map has {len(ev_slides)} slides vs deck {len(prs.slides)} slides.",
                }
            )
        for es in ev_slides:
            if not es.get("evidence_refs"):
                issues.append(
                    {
                        "severity": "ERROR",
                        "code": "MISSING_EVIDENCE_REF",
                        "slide": es.get("slide_number"),
                        "message": f"Slide {es.get('slide_number')} has zero evidence_refs.",
                    }
                )

        # Optional check: verify decimal/percentage numbers on slides appear in source corpus or evidence exact_values
        corpus = ""
        if source_text_dir and source_text_dir.exists():
            text_files, _ = _collect_source_dirs_and_files(source_text_dir)
            for txt_f in text_files:
                try:
                    corpus += "\n" + txt_f.read_text(encoding="utf-8", errors="replace")
                except Exception:
                    pass

        num_re = re.compile(r"\b\d+\.\d+%?\b")
        ungrounded_nums: List[Dict[str, Any]] = []
        if corpus:
            for s_idx, slide in enumerate(prs.slides, start=1):
                stext = _extract_slide_all_text(slide)
                for num in sorted(set(num_re.findall(stext))):
                    bare = num.rstrip("%")
                    if bare not in corpus:
                        ungrounded_nums.append({"slide": s_idx, "number": num})
            if ungrounded_nums:
                issues.append(
                    {
                        "severity": "WARNING",
                        "code": "UNGROUNDED_DECIMAL_NUMBER",
                        "slide": None,
                        "message": f"Decimal numbers on slides not found verbatim in extracted text corpus (verify manually for rounding/OCR): {ungrounded_nums[:12]}",
                    }
                )
        evidence_summary["ungrounded_decimals_flagged"] = len(ungrounded_nums)

    # Citation existence check: every Fig./Table/Eq. number cited on a slide must
    # exist in the extracted source text or in a provided asset filename. This is a
    # WARNING (not ERROR) because image-only figures/captions without a text layer,
    # scanned PDFs, and provided image assets are not auto-verifiable.
    citation_summary: Dict[str, Any] = {"checked": False}
    if source_text_dir and source_text_dir.exists():
        citation_catalog = build_citation_catalog(source_text_dir)
        citation_summary["checked"] = True
        citation_summary["catalog_size"] = len(citation_catalog)
        unverified_citations: List[Dict[str, Any]] = []
        for s_idx, slide in enumerate(prs.slides, start=1):
            stext = _extract_slide_all_text(slide)
            for key in sorted(extract_citation_keys(stext)):
                if key not in citation_catalog:
                    unverified_citations.append({"slide": s_idx, "citation": key})
        if unverified_citations:
            issues.append(
                {
                    "severity": "WARNING",
                    "code": "CITATION_NOT_IN_SOURCE",
                    "slide": None,
                    "message": f"Cited figure/table/equation numbers not found in extracted source text or asset filenames (verify manually; image-only figures and scanned PDFs may lack a text layer): {unverified_citations[:12]}",
                }
            )
        citation_summary["unverified_citations"] = unverified_citations

    error_count = sum(1 for i in issues if i["severity"] == "ERROR")
    warn_count = sum(1 for i in issues if i["severity"] == "WARNING")
    overall = "PASS" if error_count == 0 else "NEEDS_FIX"

    return {
        "generated_at": datetime.now(timezone.utc).isoformat(),
        "pptx_path": str(pptx_path),
        "slide_count": len(prs.slides),
        "slide_dimensions_in": [round(slide_w, 3), round(slide_h, 3)],
        "overall_structural_status": overall,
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


def write_qa_markdown(report: Dict[str, Any], md_path: Path) -> None:
    render = report.get("rendering", {})
    lines = [
        "# Academic PPT QA & Render Verification Report",
        "",
        f"- **Deck**: `{report['pptx_path']}`",
        f"- **Slides**: `{report['slide_count']}` (`{report['slide_dimensions_in'][0]}in x {report['slide_dimensions_in'][1]}in`)",
        f"- **Structural Status**: `{report['overall_structural_status']}` (Errors: {report['error_count']}, Warnings: {report['warning_count']})",
        f"- **Render Status**: `{render.get('render_status', 'skipped')}`",
        f"- **PDF Preview**: `{render.get('pdf_path')}`",
        f"- **PNG Previews**: `{len(render.get('png_paths', []))}` files",
        f"- **Contact Sheet**: `{render.get('contact_sheet_path')}`",
        "",
        "## Issues & Warnings",
    ]
    if not report["issues"]:
        lines.append("- None. All automated structural checks passed.")
    else:
        for iss in report["issues"]:
            lines.append(
                f"- **[{iss['severity']}]** `{iss['code']}` (slide={iss['slide']}): {iss['message']}"
            )
    if render.get("errors"):
        lines.append("")
        lines.append("## Rendering Notes / Errors")
        for e in render["errors"]:
            lines.append(f"- {e}")
    if report.get("slides"):
        lines.append("")
        lines.append("## Per-Slide Visual & Density Scorecard")
        lines.append("| Slide | Title | Text Chars | Visuals | Notes Chars | Whitespace % | Density | Edge Clip Risk |")
        lines.append("|---:|---|---:|---:|---:|---:|---|---|")
        for s in report["slides"]:
            t_safe = str(s.get("title", "")).replace("|", "/")[:48]
            ws = f"{s['whitespace_pct']}%" if "whitespace_pct" in s else "N/A"
            dl = s.get("density_label", "N/A")
            cr = "YES" if s.get("edge_clip_risk") else ("no" if "edge_clip_risk" in s else "N/A")
            lines.append(
                f"| {s.get('slide_index')} | {t_safe} | {s.get('total_text_chars', 0)} | {s.get('visual_elements', 0)} | {s.get('notes_chars', 0)} | {ws} | {dl} | {cr} |"
            )
    px_audit = report.get("pixel_scope_audit")
    if px_audit:
        lines.append("")
        lines.append(f"## Rendered Pixel-Diff Scope Audit (`{px_audit.get('status')}`)")
        lines.append(f"- Allowed Visual Slides: `{px_audit.get('allowed_slides')}`")
        for err in px_audit.get("errors", []):
            lines.append(f"- **ERROR**: {err}")
    md_path.write_text("\n".join(lines), encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description="Render PPTX to PDF/PNG and run automated structural & evidence QA.")
    parser.add_argument("--pptx", required=True, help="Path to .pptx deck to verify.")
    parser.add_argument("--out-dir", required=True, help="Directory for rendered PDF/PNGs and qa_report.json/.md.")
    parser.add_argument("--target-slides", type=int, default=None, help="Expected exact slide count (optional).")
    parser.add_argument("--duration-minutes", type=float, default=None, help="Target talk duration in minutes for pacing check (optional).")
    parser.add_argument("--evidence-map", default=None, help="Path to evidence_map.json (optional).")
    parser.add_argument("--source-dir", default=None, help="Directory with extracted text/csv for numeric grounding check.")
    parser.add_argument("--before-pdf", default=None, help="Optional baseline rendered PDF for pixel-diff scope audit.")
    parser.add_argument("--after-pdf", default=None, help="Optional revised rendered PDF (defaults to newly rendered PDF).")
    parser.add_argument("--allow-visual-slides", default="", help="Comma-separated 1-based slide indices allowed to change visually (e.g. '2,3').")
    parser.add_argument(
        "--visual-window",
        action="append",
        default=[],
        help="Optional normalized visual change window 'slide:x0,y0,x1,y1' (repeatable).",
    )
    parser.add_argument("--pixel-blur", type=float, default=3.0, help="Gaussian blur radius for pixel-diff tolerance (default 3.0).")
    parser.add_argument("--pixel-threshold", type=int, default=30, help="Grayscale difference threshold 0-255 for pixel-diff (default 30).")
    parser.add_argument("--pixel-min-change", type=int, default=64, help="Minimum changed pixels to count a slide as visually changed (default 64).")
    parser.add_argument("--skip-render", action="store_true", help="Skip LibreOffice PDF/PNG rendering (structural QA only).")
    parser.add_argument("--dpi", type=int, default=150, help="PNG render DPI.")
    args = parser.parse_args()

    pptx_path = Path(args.pptx)
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    qa = audit_deck(
        pptx_path=pptx_path,
        target_slides=args.target_slides,
        duration_minutes=args.duration_minutes,
        evidence_map_path=Path(args.evidence_map) if args.evidence_map else None,
        source_text_dir=Path(args.source_dir) if args.source_dir else None,
    )

    if args.skip_render:
        qa["rendering"] = {"render_status": "skipped", "pdf_path": None, "png_paths": [], "errors": []}
    else:
        qa["rendering"] = render_pptx_to_pdf_and_png(pptx_path, out_dir / "render", dpi=args.dpi)
        png_metrics = analyze_rendered_pngs(qa["rendering"].get("png_paths", []))
        if png_metrics:
            by_idx = {m["slide_index"]: m for m in png_metrics}
            for s in qa.get("slides", []):
                m = by_idx.get(s.get("slide_index"))
                if m:
                    s.update(
                        {
                            "whitespace_pct": m["whitespace_pct"],
                            "edge_ink_pct": m["edge_ink_pct"],
                            "edge_clip_risk": m["edge_clip_risk"],
                            "density_label": m["density_label"],
                        }
                    )
                    if m["edge_clip_risk"]:
                        qa["issues"].append(
                            {
                                "severity": "WARNING",
                                "code": "RENDERED_EDGE_CLIP_RISK",
                                "slide": s.get("slide_index"),
                                "message": f"Slide {s.get('slide_index')} rendered PNG has {m['edge_ink_pct']}% non-background pixels along outer border (check for LibreOffice font/text clipping).",
                            }
                        )
                        qa["warning_count"] += 1

    if args.before_pdf:
        after_pdf_str = args.after_pdf or qa["rendering"].get("pdf_path")
        allowed = [int(x.strip()) for x in args.allow_visual_slides.split(",") if x.strip()]
        windows: Dict[int, Tuple[float, float, float, float]] = {}
        for wspec in args.visual_window:
            s_part, coords_part = wspec.split(":", 1)
            coords = tuple(float(v.strip()) for v in coords_part.split(","))
            if len(coords) == 4:
                windows[int(s_part.strip())] = coords  # type: ignore
        if after_pdf_str:
            px_audit = run_pixel_scope_audit(
                Path(args.before_pdf),
                Path(after_pdf_str),
                allowed,
                windows=windows,
                blur_radius=args.pixel_blur,
                pixel_threshold=args.pixel_threshold,
                min_change_pixels=args.pixel_min_change,
            )
            qa["pixel_scope_audit"] = px_audit
            if px_audit["status"] == "fail":
                for err in px_audit["errors"]:
                    qa["issues"].append({"severity": "ERROR", "code": "PIXEL_SCOPE_AUDIT_FAIL", "slide": None, "message": err})
                qa["error_count"] += len(px_audit["errors"])
                qa["overall_structural_status"] = "NEEDS_FIX"

    qa_json = out_dir / "qa_report.json"
    qa_md = out_dir / "qa_report.md"
    qa_json.write_text(json.dumps(qa, ensure_ascii=False, indent=2), encoding="utf-8")
    write_qa_markdown(qa, qa_md)

    print(
        json.dumps(
            {
                "status": "ok",
                "overall_structural_status": qa["overall_structural_status"],
                "error_count": qa["error_count"],
                "warning_count": qa["warning_count"],
                "render_status": qa["rendering"]["render_status"],
                "pixel_scope_status": qa.get("pixel_scope_audit", {}).get("status"),
                "pdf_path": qa["rendering"].get("pdf_path"),
                "png_count": len(qa["rendering"].get("png_paths", [])),
                "qa_json": str(qa_json),
                "qa_md": str(qa_md),
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
