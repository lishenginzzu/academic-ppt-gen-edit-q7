#!/usr/bin/env python3
"""
Stage 2a: Real Source & Figure Extractor.

Reads actual PDFs, CSV/TSV/XLSX tables, Markdown/text notes, and image assets
from the input directory. Produces:
  - Extracted per-page text with exact page anchors
  - Extracted tables (CSV/XLSX/PDF) with verbatim cell values
  - Extracted embedded PDF images (and optional page renders for clean figure cropping)
  - source_manifest.json classifying every visual asset as:
      * REUSABLE_RASTER_CROP (cite/crop original, never fabricate numbers)
      * DATA_REPLOTTABLE (exact numeric table available)
      * LOW_RES_OR_DECORATIVE (skip or inspect carefully)
"""

from __future__ import annotations

import argparse
import csv
import json
import re
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional


def extract_pdf(pdf_path: Path, out_dir: Path, render_pages: bool = False, dpi: int = 180) -> Dict[str, Any]:
    stem = re.sub(r"[^A-Za-z0-9_.-]+", "_", pdf_path.stem)
    pdf_out = out_dir / f"pdf_{stem}"
    pdf_out.mkdir(parents=True, exist_ok=True)
    img_dir = pdf_out / "images"
    img_dir.mkdir(exist_ok=True)

    info: Dict[str, Any] = {
        "source_file": str(pdf_path),
        "kind": "pdf",
        "backend": None,
        "page_count": 0,
        "pages": [],
        "extracted_images": [],
        "figure_caption_mentions": [],
        "table_caption_mentions": [],
        "errors": [],
    }

    fig_re = re.compile(r"(?:Fig(?:ure)?\.?|图)\s*\d+[A-Za-z]?(?:\s*[:.：-]\s*[^\n]{0,140})?", re.IGNORECASE)
    tab_re = re.compile(r"(?:Table|Tab\.?|表)\s*\d+[A-Za-z]?(?:\s*[:.：-]\s*[^\n]{0,140})?", re.IGNORECASE)

    # Primary backend: PyMuPDF (fitz)
    try:
        import fitz  # type: ignore

        info["backend"] = "pymupdf"
        doc = fitz.open(str(pdf_path))
        info["page_count"] = len(doc)

        full_text_chunks: List[str] = []
        for idx, page in enumerate(doc, start=1):
            text = page.get_text("text") or ""
            full_text_chunks.append(f"=== PAGE {idx} ===\n{text.strip()}\n")

            for m in fig_re.findall(text):
                info["figure_caption_mentions"].append({"page": idx, "mention": m.strip()})
            for m in tab_re.findall(text):
                info["table_caption_mentions"].append({"page": idx, "mention": m.strip()})

            page_entry: Dict[str, Any] = {
                "page": idx,
                "char_count": len(text),
                "width_pt": round(float(page.rect.width), 2),
                "height_pt": round(float(page.rect.height), 2),
                "rendered_page_png": None,
            }

            if render_pages:
                page_png = pdf_out / f"page_{idx:03d}.png"
                pix = page.get_pixmap(dpi=dpi)
                pix.save(str(page_png))
                page_entry["rendered_page_png"] = str(page_png)

            info["pages"].append(page_entry)

            # Extract embedded images
            for img_idx, img_info in enumerate(page.get_images(full=True), start=1):
                xref = img_info[0]
                try:
                    base = doc.extract_image(xref)
                    ext = base.get("ext", "png")
                    w = int(base.get("width", 0))
                    h = int(base.get("height", 0))
                    img_file = img_dir / f"p{idx:03d}_img{img_idx:02d}_xref{xref}.{ext}"
                    img_file.write_bytes(base["image"])
                    classification = (
                        "LOW_RES_OR_DECORATIVE" if (w < 120 or h < 80) else "REUSABLE_RASTER_CROP"
                    )
                    info["extracted_images"].append(
                        {
                            "page": idx,
                            "xref": xref,
                            "path": str(img_file),
                            "width_px": w,
                            "height_px": h,
                            "classification": classification,
                            "provenance_rule": (
                                "Cite/crop original figure verbatim; do not digitize by eye or invent numbers."
                                if classification == "REUSABLE_RASTER_CROP"
                                else "Small icon/artifact; inspect before use."
                            ),
                        }
                    )
                except Exception as exc:
                    info["errors"].append(f"Page {idx} image xref {xref}: {exc}")

        text_path = pdf_out / "extracted_text.txt"
        text_path.write_text("\n".join(full_text_chunks), encoding="utf-8")
        info["text_file"] = str(text_path)
        doc.close()
        return info
    except ImportError:
        pass
    except Exception as exc:
        info["errors"].append(f"pymupdf failed: {exc}")

    # Fallback 1: pdfplumber
    try:
        import pdfplumber  # type: ignore

        info["backend"] = "pdfplumber"
        full_text_chunks = []
        with pdfplumber.open(str(pdf_path)) as pdf:
            info["page_count"] = len(pdf.pages)
            for idx, page in enumerate(pdf.pages, start=1):
                text = page.extract_text() or ""
                full_text_chunks.append(f"=== PAGE {idx} ===\n{text.strip()}\n")
                for m in fig_re.findall(text):
                    info["figure_caption_mentions"].append({"page": idx, "mention": m.strip()})
                for m in tab_re.findall(text):
                    info["table_caption_mentions"].append({"page": idx, "mention": m.strip()})
                info["pages"].append({"page": idx, "char_count": len(text)})
        text_path = pdf_out / "extracted_text.txt"
        text_path.write_text("\n".join(full_text_chunks), encoding="utf-8")
        info["text_file"] = str(text_path)
        return info
    except ImportError:
        pass
    except Exception as exc:
        info["errors"].append(f"pdfplumber failed: {exc}")

    # Fallback 2: pypdf
    try:
        from pypdf import PdfReader  # type: ignore

        info["backend"] = "pypdf"
        reader = PdfReader(str(pdf_path))
        info["page_count"] = len(reader.pages)
        full_text_chunks = []
        for idx, page in enumerate(reader.pages, start=1):
            text = page.extract_text() or ""
            full_text_chunks.append(f"=== PAGE {idx} ===\n{text.strip()}\n")
            info["pages"].append({"page": idx, "char_count": len(text)})
        text_path = pdf_out / "extracted_text.txt"
        text_path.write_text("\n".join(full_text_chunks), encoding="utf-8")
        info["text_file"] = str(text_path)
        return info
    except Exception as exc:
        info["errors"].append(f"pypdf failed: {exc}")

    info["backend"] = "none"
    return info


def extract_csv_tsv(path: Path) -> Dict[str, Any]:
    delimiter = "\t" if path.suffix.lower() == ".tsv" else ","
    rows: List[List[str]] = []
    with path.open("r", encoding="utf-8-sig", errors="replace", newline="") as f:
        reader = csv.reader(f, delimiter=delimiter)
        for idx, row in enumerate(reader):
            rows.append(row)
            if idx >= 200:
                break
    return {
        "source_file": str(path),
        "kind": "data_table",
        "classification": "DATA_REPLOTTABLE",
        "headers": rows[0] if rows else [],
        "row_count_preview": max(0, len(rows) - 1),
        "preview_rows": rows[:15],
    }


def extract_xlsx(path: Path) -> Dict[str, Any]:
    try:
        import openpyxl  # type: ignore

        wb = openpyxl.load_workbook(str(path), data_only=True, read_only=True)
        sheets: Dict[str, Any] = {}
        for name in wb.sheetnames:
            ws = wb[name]
            rows: List[List[str]] = []
            for idx, row in enumerate(ws.iter_rows(values_only=True)):
                rows.append(["" if v is None else str(v) for v in row])
                if idx >= 50:
                    break
            sheets[name] = {
                "headers": rows[0] if rows else [],
                "row_count_preview": max(0, len(rows) - 1),
                "preview_rows": rows[:15],
            }
        wb.close()
        return {
            "source_file": str(path),
            "kind": "xlsx_workbook",
            "classification": "DATA_REPLOTTABLE",
            "sheets": sheets,
        }
    except Exception as exc:
        return {"source_file": str(path), "kind": "xlsx_workbook", "error": str(exc)}


def crop_pdf_region(
    pdf_path: Path, page_num: int, bbox_frac: List[float], out_png: Path, dpi: int = 240
) -> Dict[str, Any]:
    """Crop a specific region [x0, y0, x1, y1] (normalized 0..1 fractions of page) from a PDF page."""
    import fitz  # type: ignore

    doc = fitz.open(str(pdf_path))
    if page_num < 1 or page_num > len(doc):
        doc.close()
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
    doc.close()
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


def main() -> int:
    parser = argparse.ArgumentParser(description="Extract real text, tables, and figures from research inputs.")
    parser.add_argument("--input-dir", default="/input", help="Input directory to scan.")
    parser.add_argument("--out-dir", default="/app/work/extracted", help="Output directory for extracted assets.")
    parser.add_argument("--render-pages", action="store_true", help="Also render PDF pages to PNG for visual inspection/cropping.")
    parser.add_argument("--dpi", type=int, default=180, help="DPI for PDF page rendering/cropping.")
    parser.add_argument("--crop-pdf", default=None, help="Optional single-shot PDF crop mode: path to PDF.")
    parser.add_argument("--crop-page", type=int, default=1, help="1-based page number for --crop-pdf.")
    parser.add_argument(
        "--crop-box",
        default=None,
        help="Normalized bbox 'x0,y0,x1,y1' in [0,1] for --crop-pdf.",
    )
    parser.add_argument("--crop-out", default=None, help="Output PNG path for --crop-pdf.")
    args = parser.parse_args()

    if args.crop_pdf:
        if not args.crop_box or not args.crop_out:
            print(json.dumps({"status": "error", "error": "--crop-box and --crop-out are required with --crop-pdf"}))
            return 2
        bbox = [float(x.strip()) for x in args.crop_box.split(",")]
        res = crop_pdf_region(Path(args.crop_pdf), args.crop_page, bbox, Path(args.crop_out), dpi=args.dpi)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    input_dir = Path(args.input_dir)
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    manifest: Dict[str, Any] = {
        "generated_at": datetime.now(timezone.utc).isoformat(),
        "input_dir": str(input_dir),
        "pdfs": [],
        "tables": [],
        "images": [],
        "text_docs": [],
    }

    if input_dir.exists():
        for p in sorted(input_dir.rglob("*")):
            if not p.is_file():
                continue
            ext = p.suffix.lower()
            if ext == ".pdf":
                manifest["pdfs"].append(extract_pdf(p, out_dir, render_pages=args.render_pages, dpi=args.dpi))
            elif ext in (".csv", ".tsv"):
                manifest["tables"].append(extract_csv_tsv(p))
            elif ext == ".xlsx":
                manifest["tables"].append(extract_xlsx(p))
            elif ext in (".png", ".jpg", ".jpeg", ".tif", ".tiff"):
                w, h = 0, 0
                try:
                    from PIL import Image  # type: ignore

                    with Image.open(p) as im:
                        w, h = im.size
                except Exception:
                    pass
                manifest["images"].append(
                    {
                        "source_file": str(p),
                        "width_px": w,
                        "height_px": h,
                        "classification": "REUSABLE_RASTER_CROP",
                    }
                )
            elif ext in (".md", ".txt") and p.name.lower() not in ("task.md",):
                text = p.read_text(encoding="utf-8", errors="replace")
                manifest["text_docs"].append(
                    {
                        "source_file": str(p),
                        "char_count": len(text),
                        "preview": text[:1500],
                    }
                )

    manifest_path = out_dir / "source_manifest.json"
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    print(
        json.dumps(
            {
                "status": "ok",
                "manifest_path": str(manifest_path),
                "pdf_count": len(manifest["pdfs"]),
                "table_count": len(manifest["tables"]),
                "image_count": len(manifest["images"]),
                "text_doc_count": len(manifest["text_docs"]),
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
