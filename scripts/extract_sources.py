#!/usr/bin/env python3
"""
Stage 2a: Real Source & Figure Extractor.

Reads actual PDFs, CSV/TSV/XLSX tables, Markdown/text notes, and image assets
from the input directory. Produces:
  - Extracted per-page text with exact page anchors
  - Complete, normalized CSV exports plus searchable XLSX text
  - Normalized Markdown/text in extracted/corpus
  - Extracted embedded PDF images (and bounded optional page renders)
  - source_manifest.json with explicit status, truncation, and provenance
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import json
import math
import re
from datetime import date, datetime, time, timezone
from itertools import zip_longest
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


def _output_key(path: Path) -> str:
    """Safe readable stem plus a stable short hash to prevent all name collisions."""
    stem = re.sub(r"[^A-Za-z0-9_.-]+", "_", path.stem).strip("._-") or "source"
    digest = hashlib.sha256(str(path.resolve(strict=False)).encode("utf-8")).hexdigest()[:10]
    return f"{stem}_{digest}"


def _sheet_key(name: str, index: int) -> str:
    stem = re.sub(r"[^A-Za-z0-9_.-]+", "_", name).strip("._-") or "sheet"
    digest = hashlib.sha256(name.encode("utf-8")).hexdigest()[:6]
    return f"sheet_{index:03d}_{stem}_{digest}"


def _cell_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    return str(value)


def _read_normalized_text(path: Path) -> str:
    # utf-8-sig removes only an initial BOM; universal newlines standardize CRLF/CR.
    with path.open("r", encoding="utf-8-sig", errors="replace", newline=None) as f:
        return f.read()


def _write_text(path: Path, text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="\n") as f:
        f.write(text)


def _is_under(path: Path, directory: Path) -> bool:
    try:
        path.resolve(strict=False).relative_to(directory.resolve(strict=False))
        return True
    except ValueError:
        return False


def _pdf_info(pdf_path: Path, backend: Optional[str], errors: List[str], attempts: List[Dict[str, Any]]) -> Dict[str, Any]:
    return {
        "source_file": str(pdf_path),
        "kind": "pdf",
        "status": "in_progress",
        "backend": backend,
        "backend_attempts": attempts,
        "page_count": 0,
        "pages": [],
        "extracted_images": [],
        "figure_caption_mentions": [],
        "table_caption_mentions": [],
        "text_file": None,
        "errors": errors,
        "rendering": {
            "requested": False,
            "backend": None,
            "dpi": None,
            "max_render_pages": None,
            "rendered_count": 0,
            "status": "not_requested",
            "truncated": False,
            "reason": None,
        },
        "render_truncated": False,
    }


def _finalize_pdf(info: Dict[str, Any], render_pages: bool, dpi: int, max_render_pages: int, reason: Optional[str] = None) -> Dict[str, Any]:
    rendering = info["rendering"]
    rendering["requested"] = render_pages
    rendering["dpi"] = dpi
    rendering["max_render_pages"] = max_render_pages
    if render_pages:
        rendering["truncated"] = rendering["rendered_count"] < info["page_count"]
        rendering["reason"] = reason
        if reason is None and info["page_count"] > max_render_pages:
            rendering["reason"] = f"Only the first {max_render_pages} pages were eligible for rendering."
        if info["backend"] == "none":
            rendering["status"] = "unavailable"
        elif max_render_pages == 0:
            rendering["status"] = "skipped_by_limit"
        elif rendering["rendered_count"] == 0 and info["page_count"] > 0 and info["backend"] != "pymupdf":
            rendering["status"] = "unavailable"
        elif rendering["truncated"]:
            rendering["status"] = "partial"
        else:
            rendering["status"] = "ok"
    else:
        rendering["truncated"] = False
        rendering["status"] = "not_requested"
    render_unavailable = rendering["status"] == "unavailable"
    info["render_truncated"] = rendering["truncated"]
    info["status"] = "partial" if info["errors"] or info["backend"] == "none" or render_unavailable else "ok"
    return info


def extract_pdf(
    pdf_path: Path,
    out_dir: Path,
    render_pages: bool = False,
    dpi: int = 180,
    max_render_pages: int = 30,
) -> Dict[str, Any]:
    pdf_out = out_dir / f"pdf_{_output_key(pdf_path)}"
    img_dir = pdf_out / "images"
    img_dir.mkdir(parents=True, exist_ok=True)
    errors: List[str] = []
    attempts: List[Dict[str, Any]] = []
    fig_re = re.compile(r"(?:Fig(?:ure)?\.?|图)\s*\d+[A-Za-z]?(?:\s*[:.：-]\s*[^\n]{0,140})?", re.IGNORECASE)
    tab_re = re.compile(r"(?:Table|Tab\.?|表)\s*\d+[A-Za-z]?(?:\s*[:.：-]\s*[^\n]{0,140})?", re.IGNORECASE)

    def add_captions(info: Dict[str, Any], text: str, page_num: int) -> None:
        for match in fig_re.findall(text):
            info["figure_caption_mentions"].append({"page": page_num, "mention": match.strip()})
        for match in tab_re.findall(text):
            info["table_caption_mentions"].append({"page": page_num, "mention": match.strip()})

    # Each backend receives fresh page/caption/image arrays.  Thus a backend that
    # fails halfway can never duplicate pages when a fallback succeeds.
    attempt: Dict[str, Any] = {"backend": "pymupdf"}
    attempts.append(attempt)
    try:
        import fitz  # type: ignore
    except ImportError as exc:
        attempt.update({"status": "unavailable", "reason": str(exc)})
    else:
        info = _pdf_info(pdf_path, "pymupdf", errors, attempts)
        info["rendering"]["backend"] = "pymupdf"
        doc = None
        try:
            doc = fitz.open(str(pdf_path))
            info["page_count"] = len(doc)
            full_text_chunks: List[str] = []
            for idx, page in enumerate(doc, start=1):
                text = page.get_text("text") or ""
                full_text_chunks.append(f"=== PAGE {idx} ===\n{text.strip()}\n")
                add_captions(info, text, idx)
                page_entry: Dict[str, Any] = {
                    "page": idx,
                    "char_count": len(text),
                    "width_pt": round(float(page.rect.width), 2),
                    "height_pt": round(float(page.rect.height), 2),
                    "rendered_page_png": None,
                }
                if render_pages and idx <= max_render_pages:
                    page_png = pdf_out / f"page_{idx:03d}.png"
                    try:
                        pix = page.get_pixmap(dpi=dpi)
                        pix.save(str(page_png))
                        page_entry["rendered_page_png"] = str(page_png)
                        info["rendering"]["rendered_count"] += 1
                    except Exception as exc:
                        errors.append(f"Page {idx} rendering failed: {exc}")
                info["pages"].append(page_entry)

                for img_idx, img_info in enumerate(page.get_images(full=True), start=1):
                    xref = img_info[0]
                    try:
                        base = doc.extract_image(xref)
                        ext = base.get("ext", "png")
                        width = int(base.get("width", 0))
                        height = int(base.get("height", 0))
                        img_file = img_dir / f"p{idx:03d}_img{img_idx:02d}_xref{xref}.{ext}"
                        img_file.write_bytes(base["image"])
                        classification = "LOW_RES_OR_DECORATIVE" if (width < 120 or height < 80) else "REUSABLE_RASTER_CROP"
                        info["extracted_images"].append(
                            {
                                "page": idx,
                                "xref": xref,
                                "path": str(img_file),
                                "width_px": width,
                                "height_px": height,
                                "classification": classification,
                                "provenance_rule": (
                                    "Cite/crop original figure verbatim; do not digitize by eye or invent numbers."
                                    if classification == "REUSABLE_RASTER_CROP"
                                    else "Small icon/artifact; inspect before use."
                                ),
                            }
                        )
                    except Exception as exc:
                        errors.append(f"Page {idx} image xref {xref}: {exc}")
            text_path = pdf_out / "extracted_text.txt"
            _write_text(text_path, "\n".join(full_text_chunks))
            info["text_file"] = str(text_path)
            attempt["status"] = "ok"
            return _finalize_pdf(info, render_pages, dpi, max_render_pages)
        except Exception as exc:
            errors.append(f"pymupdf failed: {exc}")
            attempt.update({"status": "failed", "reason": str(exc)})
        finally:
            if doc is not None:
                doc.close()

    attempt = {"backend": "pdfplumber"}
    attempts.append(attempt)
    try:
        import pdfplumber  # type: ignore
    except ImportError as exc:
        attempt.update({"status": "unavailable", "reason": str(exc)})
    else:
        info = _pdf_info(pdf_path, "pdfplumber", errors, attempts)
        try:
            full_text_chunks = []
            with pdfplumber.open(str(pdf_path)) as pdf:
                info["page_count"] = len(pdf.pages)
                for idx, page in enumerate(pdf.pages, start=1):
                    text = page.extract_text() or ""
                    full_text_chunks.append(f"=== PAGE {idx} ===\n{text.strip()}\n")
                    add_captions(info, text, idx)
                    info["pages"].append({"page": idx, "char_count": len(text), "rendered_page_png": None})
            text_path = pdf_out / "extracted_text.txt"
            _write_text(text_path, "\n".join(full_text_chunks))
            info["text_file"] = str(text_path)
            attempt["status"] = "ok"
            reason = "pdfplumber fallback does not render pages or extract embedded images." if render_pages else None
            return _finalize_pdf(info, render_pages, dpi, max_render_pages, reason)
        except Exception as exc:
            errors.append(f"pdfplumber failed: {exc}")
            attempt.update({"status": "failed", "reason": str(exc)})

    attempt = {"backend": "pypdf"}
    attempts.append(attempt)
    try:
        from pypdf import PdfReader  # type: ignore
    except ImportError as exc:
        attempt.update({"status": "unavailable", "reason": str(exc)})
    else:
        info = _pdf_info(pdf_path, "pypdf", errors, attempts)
        try:
            reader = PdfReader(str(pdf_path))
            info["page_count"] = len(reader.pages)
            full_text_chunks = []
            for idx, page in enumerate(reader.pages, start=1):
                text = page.extract_text() or ""
                full_text_chunks.append(f"=== PAGE {idx} ===\n{text.strip()}\n")
                add_captions(info, text, idx)
                info["pages"].append({"page": idx, "char_count": len(text), "rendered_page_png": None})
            text_path = pdf_out / "extracted_text.txt"
            _write_text(text_path, "\n".join(full_text_chunks))
            info["text_file"] = str(text_path)
            attempt["status"] = "ok"
            reason = "pypdf fallback does not render pages or extract embedded images." if render_pages else None
            return _finalize_pdf(info, render_pages, dpi, max_render_pages, reason)
        except Exception as exc:
            errors.append(f"pypdf failed: {exc}")
            attempt.update({"status": "failed", "reason": str(exc)})

    info = _pdf_info(pdf_path, "none", errors, attempts)
    errors.append("No PDF extraction backend succeeded; no text or numeric content was synthesized.")
    return _finalize_pdf(info, render_pages, dpi, max_render_pages, "No rendering backend available." if render_pages else None)


def extract_csv_tsv(path: Path, out_dir: Path) -> Dict[str, Any]:
    delimiter = "\t" if path.suffix.lower() == ".tsv" else ","
    output_csv = out_dir / "tables" / f"{_output_key(path)}.csv"
    output_csv.parent.mkdir(parents=True, exist_ok=True)
    headers: List[str] = []
    preview_rows: List[List[str]] = []
    total_rows = 0
    data_rows = 0
    with path.open("r", encoding="utf-8-sig", errors="replace", newline="") as src, output_csv.open("w", encoding="utf-8", newline="") as dst:
        reader = csv.reader(src, delimiter=delimiter)
        writer = csv.writer(dst, delimiter=",", lineterminator="\n")
        for row in reader:
            if total_rows == 0:
                headers = list(row)
            else:
                data_rows += 1
            if total_rows < 15:
                preview_rows.append(list(row))
            writer.writerow(row)
            total_rows += 1
    return {
        "source_file": str(path),
        "kind": "data_table",
        "status": "ok",
        "backend": "python_csv",
        "classification": "DATA_REPLOTTABLE",
        "headers": headers,
        "row_count": data_rows,
        "data_row_count": data_rows,
        "total_row_count": total_rows,
        "rows_exported": total_rows,
        "row_count_preview": max(0, len(preview_rows) - 1),
        "preview_rows": preview_rows,
        "preview_truncated": total_rows > len(preview_rows),
        "truncated": False,
        "output_csv": str(output_csv),
        "text_file": str(output_csv),
    }


def extract_text_doc(path: Path, out_dir: Path) -> Dict[str, Any]:
    text = _read_normalized_text(path)
    suffix = ".md" if path.suffix.lower() == ".md" else ".txt"
    output_text = out_dir / "corpus" / f"{_output_key(path)}{suffix}"
    _write_text(output_text, text)
    return {
        "source_file": str(path),
        "kind": "markdown" if suffix == ".md" else "text",
        "status": "ok",
        "char_count": len(text),
        "line_count": len(text.splitlines()),
        "preview": text[:1500],
        "text_file": str(output_text),
        "truncated": False,
        "normalization": "UTF-8 without initial BOM; CRLF/CR normalized to LF; all other text preserved",
    }


def extract_xlsx(path: Path, out_dir: Path) -> Dict[str, Any]:
    base: Dict[str, Any] = {
        "source_file": str(path),
        "kind": "xlsx_workbook",
        "classification": "DATA_REPLOTTABLE",
        "status": "in_progress",
        "backend": "openpyxl",
        "sheets": {},
        "uncertainties": [],
        "truncated": False,
    }
    try:
        import openpyxl  # type: ignore
    except ImportError as exc:
        base.update(
            {
                "status": "unavailable",
                "backend": "none",
                "error": f"openpyxl is required for XLSX extraction: {exc}",
                "uncertainties": ["XLSX was not decoded; no values were fabricated."],
            }
        )
        return base

    workbook_out = out_dir / "workbooks" / _output_key(path)
    tables_out = workbook_out / "tables"
    tables_out.mkdir(parents=True, exist_ok=True)
    text_path = out_dir / "corpus" / f"{_output_key(path)}_searchable.txt"
    text_path.parent.mkdir(parents=True, exist_ok=True)
    wb_formula = None
    wb_values = None
    formula_missing_total = 0
    formula_missing_samples: List[Dict[str, str]] = []
    try:
        wb_formula = openpyxl.load_workbook(str(path), data_only=False, read_only=True)
        cached_values_available = True
        try:
            wb_values = openpyxl.load_workbook(str(path), data_only=True, read_only=True)
        except Exception as exc:
            cached_values_available = False
            base["uncertainties"].append(
                f"Cached-value workbook view could not be opened ({exc}); formula strings were exported instead."
            )

        with text_path.open("w", encoding="utf-8", newline="\n") as searchable:
            searchable.write(f"SOURCE\t{path}\n")
            for sheet_index, name in enumerate(wb_formula.sheetnames, start=1):
                ws_formula = wb_formula[name]
                ws_values = wb_values[name] if wb_values is not None else None
                output_csv = tables_out / f"{_sheet_key(name, sheet_index)}.csv"
                headers: List[str] = []
                preview_rows: List[List[str]] = []
                total_rows = 0
                data_rows = 0
                formula_count = 0
                formula_missing_count = 0
                searchable.write(f"=== SHEET {name} ===\n")
                formula_rows = ws_formula.iter_rows()
                value_rows = ws_values.iter_rows(values_only=True) if ws_values is not None else None
                paired = zip_longest(formula_rows, value_rows, fillvalue=None) if value_rows is not None else ((row, None) for row in formula_rows)
                with output_csv.open("w", encoding="utf-8", newline="") as csv_file:
                    writer = csv.writer(csv_file, delimiter=",", lineterminator="\n")
                    for row_index, (formula_row, value_row) in enumerate(paired, start=1):
                        formula_row = formula_row or ()
                        value_row = value_row or ()
                        width = max(len(formula_row), len(value_row))
                        exported: List[str] = []
                        row_formulas: List[Tuple[str, str, Any]] = []
                        for col_index in range(width):
                            formula_cell = formula_row[col_index] if col_index < len(formula_row) else None
                            raw_formula = formula_cell.value if formula_cell is not None else None
                            cached = value_row[col_index] if col_index < len(value_row) else None
                            is_formula = bool(formula_cell is not None and getattr(formula_cell, "data_type", None) == "f")
                            exported_value = cached if cached_values_available else raw_formula
                            exported.append(_cell_text(exported_value))
                            if is_formula:
                                formula_count += 1
                                coordinate = str(getattr(formula_cell, "coordinate", f"R{row_index}C{col_index + 1}"))
                                formula_text = _cell_text(raw_formula)
                                row_formulas.append((coordinate, formula_text, cached))
                                if cached is None:
                                    formula_missing_count += 1
                                    formula_missing_total += 1
                                    if len(formula_missing_samples) < 100:
                                        formula_missing_samples.append({"sheet": name, "cell": coordinate, "formula": formula_text})
                        writer.writerow(exported)
                        searchable.write(f"ROW {row_index}\t" + "\t".join(exported) + "\n")
                        for coordinate, formula_text, cached in row_formulas:
                            cached_text = _cell_text(cached) if cached is not None else "NO_CACHED_VALUE"
                            searchable.write(f"FORMULA {coordinate}\t{formula_text}\tCACHED={cached_text}\n")
                        if total_rows == 0:
                            headers = list(exported)
                        else:
                            data_rows += 1
                        if total_rows < 15:
                            preview_rows.append(list(exported))
                        total_rows += 1

                sheet_uncertainties: List[str] = []
                if formula_missing_count:
                    if cached_values_available:
                        sheet_uncertainties.append(
                            f"{formula_missing_count} formula cells have no cached value; their cached-value CSV cells are blank "
                            "and formulas are preserved in searchable text. Recalculate before numeric use."
                        )
                    else:
                        sheet_uncertainties.append(
                            f"{formula_missing_count} formula cells have no cached value; formula strings were exported "
                            "instead of numeric results. Recalculate before numeric use."
                        )
                sheet_info = {
                    "headers": headers,
                    "row_count": data_rows,
                    "data_row_count": data_rows,
                    "total_row_count": total_rows,
                    "rows_exported": total_rows,
                    "row_count_preview": max(0, len(preview_rows) - 1),
                    "preview_rows": preview_rows,
                    "preview_truncated": total_rows > len(preview_rows),
                    "truncated": False,
                    "output_csv": str(output_csv),
                    "formula_count": formula_count,
                    "formula_cells_without_cached_count": formula_missing_count,
                    "uncertainties": sheet_uncertainties,
                }
                base["sheets"][name] = sheet_info
                base["uncertainties"].extend(f"Sheet {name}: {u}" for u in sheet_uncertainties)

        base["text_file"] = str(text_path)
        base["formula_cells_without_cached_count"] = formula_missing_total
        base["formula_cells_without_cached_sample"] = formula_missing_samples
        base["cached_values_available"] = cached_values_available
        base["status"] = "ok"
        return base
    except Exception as exc:
        base.update(
            {
                "status": "error",
                "error": str(exc),
                "truncated": True,
                "text_file": str(text_path) if text_path.exists() else None,
            }
        )
        base["uncertainties"].append("XLSX export stopped on an error; partial files must not be treated as complete data.")
        return base
    finally:
        if wb_values is not None:
            wb_values.close()
        if wb_formula is not None:
            wb_formula.close()


def crop_pdf_region(
    pdf_path: Path, page_num: int, bbox_frac: List[float], out_png: Path, dpi: int = 240
) -> Dict[str, Any]:
    """Crop one normalized region; max-render-pages deliberately does not apply."""
    import fitz  # type: ignore

    doc = fitz.open(str(pdf_path))
    try:
        if page_num < 1 or page_num > len(doc):
            raise ValueError(f"Invalid page_num {page_num}; PDF has {len(doc)} pages.")
        page = doc[page_num - 1]
        rect = page.rect
        x0, y0, x1, y1 = bbox_frac
        clip = fitz.Rect(
            rect.x0 + x0 * rect.width,
            rect.y0 + y0 * rect.height,
            rect.x0 + x1 * rect.width,
            rect.y0 + y1 * rect.height,
        )
        pix = page.get_pixmap(dpi=dpi, clip=clip)
        out_png.parent.mkdir(parents=True, exist_ok=True)
        pix.save(str(out_png))
        return {
            "status": "ok",
            "source_pdf": str(pdf_path),
            "page": page_num,
            "bbox_frac": bbox_frac,
            "output_png": str(out_png),
            "width_px": pix.width,
            "height_px": pix.height,
            "provenance": "original_figure_crop",
        }
    finally:
        doc.close()


def _failed_record(path: Path, kind: str, exc: Exception) -> Dict[str, Any]:
    return {
        "source_file": str(path),
        "kind": kind,
        "status": "error",
        "backend": "none",
        "error": str(exc),
        "truncated": True,
        "errors": [str(exc)],
        "uncertainties": ["Extraction failed; no substitute content was fabricated."],
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Extract real text, tables, and figures from research inputs.")
    parser.add_argument("--input-dir", default="/input", help="Input directory to scan.")
    parser.add_argument("--out-dir", default="/app/work/extracted", help="Output directory for extracted assets.")
    parser.add_argument("--render-pages", action="store_true", help="Also render PDF pages to PNG for visual inspection/cropping.")
    parser.add_argument("--dpi", type=int, default=180, help="DPI for PDF page rendering/cropping.")
    parser.add_argument("--max-render-pages", type=int, default=30, help="Maximum pages rendered per PDF (default: 30); does not limit text extraction or single crops.")
    parser.add_argument("--crop-pdf", default=None, help="Optional single-shot PDF crop mode: path to PDF.")
    parser.add_argument("--crop-page", type=int, default=1, help="1-based page number for --crop-pdf.")
    parser.add_argument("--crop-box", default=None, help="Normalized bbox 'x0,y0,x1,y1' in [0,1] for --crop-pdf.")
    parser.add_argument("--crop-out", default=None, help="Output PNG path for --crop-pdf.")
    args = parser.parse_args()

    try:
        if args.dpi <= 0 or args.max_render_pages < 0:
            raise ValueError("--dpi must be positive and --max-render-pages must be non-negative")
        if args.crop_pdf:
            if not args.crop_box or not args.crop_out:
                print(json.dumps({"status": "error", "error": "--crop-box and --crop-out are required with --crop-pdf"}))
                return 2
            bbox = [float(x.strip()) for x in args.crop_box.split(",")]
            if len(bbox) != 4 or not all(math.isfinite(v) for v in bbox):
                raise ValueError("--crop-box must contain four finite numbers")
            x0, y0, x1, y1 = bbox
            if not (0 <= x0 < x1 <= 1 and 0 <= y0 < y1 <= 1):
                raise ValueError("--crop-box must satisfy 0 <= x0 < x1 <= 1 and 0 <= y0 < y1 <= 1")
            res = crop_pdf_region(Path(args.crop_pdf), args.crop_page, bbox, Path(args.crop_out), dpi=args.dpi)
            print(json.dumps(res, ensure_ascii=False, indent=2))
            return 0

        input_dir = Path(args.input_dir)
        out_dir = Path(args.out_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        manifest: Dict[str, Any] = {
            "generated_at": datetime.now(timezone.utc).isoformat(),
            "status": "in_progress",
            "input_dir": str(input_dir),
            "render_settings": {
                "requested": bool(args.render_pages),
                "dpi": args.dpi,
                "max_render_pages_per_pdf": args.max_render_pages,
            },
            "pdfs": [],
            "tables": [],
            "images": [],
            "text_docs": [],
            "errors": [],
            "uncertainties": [],
            "truncated": False,
        }

        if not input_dir.is_dir():
            manifest["errors"].append(f"Input directory does not exist or is not a directory: {input_dir}")
            files: List[Path] = []
        else:
            nested_out_dir = (
                out_dir.resolve(strict=False) != input_dir.resolve(strict=False)
                and _is_under(out_dir, input_dir)
            )
            files = sorted(
                (
                    p for p in input_dir.rglob("*")
                    if p.is_file() and not (nested_out_dir and _is_under(p, out_dir))
                ),
                key=lambda p: str(p),
            )

        for path in files:
            ext = path.suffix.lower()
            try:
                if ext == ".pdf":
                    manifest["pdfs"].append(
                        extract_pdf(
                            path, out_dir, render_pages=args.render_pages, dpi=args.dpi,
                            max_render_pages=args.max_render_pages,
                        )
                    )
                elif ext in (".csv", ".tsv"):
                    manifest["tables"].append(extract_csv_tsv(path, out_dir))
                elif ext == ".xlsx":
                    manifest["tables"].append(extract_xlsx(path, out_dir))
                elif ext in (".png", ".jpg", ".jpeg", ".tif", ".tiff"):
                    width, height = 0, 0
                    dimension_error = None
                    try:
                        from PIL import Image  # type: ignore

                        with Image.open(path) as im:
                            width, height = im.size
                    except Exception as exc:
                        dimension_error = str(exc)
                    image_info = {
                        "source_file": str(path),
                        "status": "ok" if not dimension_error else "partial",
                        "width_px": width,
                        "height_px": height,
                        "dimensions_verified": not dimension_error,
                        "classification": "REUSABLE_RASTER_CROP",
                    }
                    if dimension_error:
                        image_info["uncertainty"] = f"Image dimensions could not be verified: {dimension_error}"
                    manifest["images"].append(image_info)
                elif ext in (".md", ".txt") and path.name.lower() != "task.md":
                    manifest["text_docs"].append(extract_text_doc(path, out_dir))
            except Exception as exc:
                kind = "pdf" if ext == ".pdf" else "data_table" if ext in (".csv", ".tsv", ".xlsx") else "text"
                record = _failed_record(path, kind, exc)
                if ext == ".pdf":
                    manifest["pdfs"].append(record)
                elif ext in (".csv", ".tsv", ".xlsx"):
                    manifest["tables"].append(record)
                else:
                    manifest["text_docs"].append(record)

        failed_records: List[Dict[str, Any]] = []
        for record in manifest["pdfs"] + manifest["tables"] + manifest["images"] + manifest["text_docs"]:
            if record.get("backend") == "none" or record.get("status") in {"error", "unavailable", "partial", "failed"}:
                failed_records.append(record)
        manifest["uncertainties"].extend(
            u for table in manifest["tables"] for u in table.get("uncertainties", [])
        )
        manifest["truncated"] = any(
            p.get("render_truncated", False) for p in manifest["pdfs"]
        ) or any(t.get("truncated", False) for t in manifest["tables"])
        manifest["status"] = "partial" if failed_records or manifest["errors"] else "ok"
        manifest["failed_source_count"] = len(failed_records)
        manifest_path = out_dir / "source_manifest.json"
        manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
        print(
            json.dumps(
                {
                    "status": manifest["status"],
                    "manifest_path": str(manifest_path),
                    "pdf_count": len(manifest["pdfs"]),
                    "table_count": len(manifest["tables"]),
                    "image_count": len(manifest["images"]),
                    "text_doc_count": len(manifest["text_docs"]),
                    "failed_source_count": len(failed_records),
                    "truncated": manifest["truncated"],
                },
                ensure_ascii=False,
                indent=2,
            )
        )
        return 1 if manifest["status"] == "partial" else 0
    except Exception as exc:
        print(
            json.dumps(
                {"status": "error", "error_type": type(exc).__name__, "error": str(exc)},
                ensure_ascii=False,
            )
        )
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
