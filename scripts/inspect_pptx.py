#!/usr/bin/env python3
"""
Stage 2b: Template & Existing-Deck Profiler.

Inspects a .pptx/.potx file deeply using python-pptx + lxml:
  - Slide dimensions (inches, aspect ratio)
  - Slide master fonts, theme colors, and canonicalized XML hash (for edit invariance)
  - Every slide_layout index, name, and exact placeholder idx/type/geometry
  - Every existing slide's shapes (shape_id, name, placeholder_idx, type, bounds,
    text preview, font fingerprint, image/table presence, speaker notes, XML hash)

Outputs template_profile.json (or deck_inventory.json) so build_deck.py and
edit_deck.py can target exact layouts, placeholders, and shapes without guesswork.
"""

from __future__ import annotations

import argparse
import hashlib
import json
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Tuple

from lxml import etree
from pptx import Presentation


EMU_PER_INCH = 914400.0


def emu_to_in(val: Any) -> float:
    if val is None:
        return 0.0
    return round(float(val) / EMU_PER_INCH, 3)


def canonical_xml_hash(element: Any) -> str:
    """Compute a deterministic SHA-256 hash of an lxml element tree."""
    raw = etree.tostring(element, method="c14n2")
    return hashlib.sha256(raw).hexdigest()


def extract_theme_info(prs: Presentation) -> Dict[str, Any]:
    theme_info: Dict[str, Any] = {
        "major_fonts": {},
        "minor_fonts": {},
        "scheme_colors": {},
        "master_hashes": [],
    }
    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    for m_idx, master in enumerate(prs.slide_masters):
        theme_info["master_hashes"].append(
            {
                "master_index": m_idx,
                "name": getattr(master, "name", f"master_{m_idx}"),
                "xml_sha256": canonical_xml_hash(master.element),
            }
        )
        for rel in master.part.rels.values():
            if "theme" in rel.reltype:
                try:
                    root = etree.fromstring(rel.target_part.blob)
                    major = root.find(".//a:fontScheme/a:majorFont", ns)
                    minor = root.find(".//a:fontScheme/a:minorFont", ns)
                    if major is not None:
                        for tag in ("latin", "ea", "cs"):
                            el = major.find(f"a:{tag}", ns)
                            if el is not None and el.get("typeface"):
                                theme_info["major_fonts"][tag] = el.get("typeface")
                    if minor is not None:
                        for tag in ("latin", "ea", "cs"):
                            el = minor.find(f"a:{tag}", ns)
                            if el is not None and el.get("typeface"):
                                theme_info["minor_fonts"][tag] = el.get("typeface")
                    clr_scheme = root.find(".//a:clrScheme", ns)
                    if clr_scheme is not None:
                        for child in clr_scheme:
                            local = etree.QName(child).localname
                            val_el = child[0] if len(child) else None
                            if val_el is not None:
                                theme_info["scheme_colors"][local] = (
                                    val_el.get("val") or val_el.get("lastClr") or ""
                                )
                except Exception:
                    pass
    return theme_info


def inspect_layouts(prs: Presentation) -> List[Dict[str, Any]]:
    layouts: List[Dict[str, Any]] = []
    for idx, layout in enumerate(prs.slide_layouts):
        phs: List[Dict[str, Any]] = []
        for ph in layout.placeholders:
            ph_type = str(ph.placeholder_format.type)
            phs.append(
                {
                    "idx": ph.placeholder_format.idx,
                    "type": ph_type,
                    "name": ph.name,
                    "left_in": emu_to_in(ph.left),
                    "top_in": emu_to_in(ph.top),
                    "width_in": emu_to_in(ph.width),
                    "height_in": emu_to_in(ph.height),
                }
            )
        layouts.append(
            {
                "layout_idx": idx,
                "name": layout.name,
                "placeholder_count": len(phs),
                "placeholders": phs,
            }
        )
    return layouts


def inspect_shape_fonts(shape: Any) -> Dict[str, Any]:
    fonts = set()
    sizes_pt = set()
    if getattr(shape, "has_text_frame", False):
        for p in shape.text_frame.paragraphs:
            if p.font and p.font.name:
                fonts.add(p.font.name)
            if p.font and p.font.size:
                sizes_pt.add(round(p.font.size.pt, 1))
            for r in p.runs:
                if r.font and r.font.name:
                    fonts.add(r.font.name)
                if r.font and r.font.size:
                    sizes_pt.add(round(r.font.size.pt, 1))
    return {"fonts": sorted(fonts), "sizes_pt": sorted(sizes_pt)}


def iter_shapes_recursive(shapes: Any, group_path: str = "") -> List[Tuple[Any, str]]:
    """Yield (shape, group_path) including leaf shapes nested inside GroupShapes."""
    out: List[Tuple[Any, str]] = []
    for sh in shapes:
        if hasattr(sh, "shapes") and str(getattr(sh, "shape_type", "")).endswith("GROUP (6)"):
            sub_path = f"{group_path}/{sh.name}" if group_path else sh.name
            out.extend(iter_shapes_recursive(sh.shapes, sub_path))
        else:
            out.append((sh, group_path))
    return out


def inspect_slides(prs: Presentation) -> List[Dict[str, Any]]:
    slides_info: List[Dict[str, Any]] = []
    for s_idx, slide in enumerate(prs.slides, start=1):
        shapes_info: List[Dict[str, Any]] = []
        for sh, grp_path in iter_shapes_recursive(slide.shapes):
            ph_idx = None
            if sh.is_placeholder:
                try:
                    ph_idx = sh.placeholder_format.idx
                except Exception:
                    ph_idx = None
            text = ""
            if sh.has_text_frame:
                text = sh.text_frame.text.strip()
            entry: Dict[str, Any] = {
                "shape_id": sh.shape_id,
                "name": sh.name,
                "group_path": grp_path or None,
                "shape_type": str(sh.shape_type),
                "is_placeholder": bool(sh.is_placeholder),
                "placeholder_idx": ph_idx,
                "left_in": emu_to_in(sh.left),
                "top_in": emu_to_in(sh.top),
                "width_in": emu_to_in(sh.width),
                "height_in": emu_to_in(sh.height),
                "has_text": bool(sh.has_text_frame),
                "has_table": bool(sh.has_table),
                "text_preview": text[:200],
                "char_count": len(text),
            }
            if sh.has_text_frame:
                entry["font_usage"] = inspect_shape_fonts(sh)
            if sh.has_table:
                tbl = sh.table
                entry["table_dims"] = {"rows": len(tbl.rows), "cols": len(tbl.columns)}
            shapes_info.append(entry)

        notes_text = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes_text = slide.notes_slide.notes_text_frame.text.strip()

        slides_info.append(
            {
                "slide_index": s_idx,
                "slide_id": slide.slide_id,
                "layout_name": slide.slide_layout.name,
                "xml_sha256": canonical_xml_hash(slide.element),
                "title_text": slide.shapes.title.text.strip() if slide.shapes.title else "",
                "shape_count": len(shapes_info),
                "shapes": shapes_info,
                "notes_preview": notes_text[:300],
                "notes_char_count": len(notes_text),
            }
        )
    return slides_info


def profile_pptx(pptx_path: Path) -> Dict[str, Any]:
    prs = Presentation(str(pptx_path))
    w_in = emu_to_in(prs.slide_width)
    h_in = emu_to_in(prs.slide_height)
    ratio = round(w_in / h_in, 3) if h_in > 0 else 0.0
    all_fonts = set()
    slides = inspect_slides(prs)
    for s in slides:
        for sh in s["shapes"]:
            for fn in sh.get("font_usage", {}).get("fonts", []):
                all_fonts.add(fn)
    theme = extract_theme_info(prs)
    for fn in list(theme["major_fonts"].values()) + list(theme["minor_fonts"].values()):
        if fn:
            all_fonts.add(fn)

    return {
        "generated_at": datetime.now(timezone.utc).isoformat(),
        "pptx_path": str(pptx_path),
        "slide_width_in": w_in,
        "slide_height_in": h_in,
        "aspect_ratio": ratio,
        "aspect_label": "16:9" if abs(ratio - 1.778) < 0.05 else ("4:3" if abs(ratio - 1.333) < 0.05 else f"{w_in}x{h_in}"),
        "layout_count": len(prs.slide_layouts),
        "slide_count": len(prs.slides),
        "referenced_fonts": sorted(all_fonts),
        "theme": theme,
        "layouts": inspect_layouts(prs),
        "slides": slides,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Inspect PPTX template layouts, master theme, and existing slides.")
    parser.add_argument("--pptx", required=True, help="Path to template or existing .pptx file.")
    parser.add_argument("--out", required=True, help="Output JSON profile path.")
    args = parser.parse_args()

    pptx_path = Path(args.pptx)
    if not pptx_path.exists():
        print(json.dumps({"status": "error", "error": f"File not found: {pptx_path}"}))
        return 2

    profile = profile_pptx(pptx_path)
    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(profile, ensure_ascii=False, indent=2), encoding="utf-8")

    print(
        json.dumps(
            {
                "status": "ok",
                "out": str(out_path),
                "aspect_label": profile["aspect_label"],
                "layout_count": profile["layout_count"],
                "slide_count": profile["slide_count"],
                "referenced_fonts": profile["referenced_fonts"],
                "layout_names": [f"{l['layout_idx']}:{l['name']}" for l in profile["layouts"]],
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
