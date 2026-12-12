#!/usr/bin/env python3
"""
Stage 3b: transactional surgical local editor, OPC invariance guard,
slide-by-slide diff/evidence generator, and rollback manager.

Only the candidate PPTX is modified while an edit is being validated.  Delivery,
version, ledger, evidence, diff, and rollback-manifest files are staged and then
atomically committed after all guards pass.  The public CLI and the helper names
used by earlier rounds remain compatible.
"""

from __future__ import annotations

import argparse
import copy
import difflib
import hashlib
import json
import math
import os
import re
import shutil
import tempfile
from collections import Counter
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Set, Tuple

from lxml import etree
from pptx import Presentation
from pptx.parts.image import Image as PptxImage
from pptx.util import Inches, Pt


EMU_PER_INCH = 914400.0
SLIDE_LAYOUT_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
NOTES_SLIDE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"
SLIDE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
SLIDE_MASTER_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
NOTES_MASTER_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster"


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def canonical_xml_hash(element: Any) -> str:
    return hashlib.sha256(etree.tostring(element, method="c14n2")).hexdigest()


def _canonical_blob_hash(blob: bytes, is_xml: bool) -> str:
    if is_xml:
        try:
            parser = etree.XMLParser(resolve_entities=False, no_network=True)
            root = etree.fromstring(blob, parser=parser)
            return hashlib.sha256(etree.tostring(root, method="c14n2")).hexdigest()
        except Exception:
            # A non-XML payload with an XML-looking suffix is still inventoried
            # honestly as bytes rather than being silently discarded.
            pass
    return hashlib.sha256(blob).hexdigest()


def _json_hash(value: Any) -> str:
    payload = json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode("utf-8")
    return hashlib.sha256(payload).hexdigest()


def iter_shapes_recursive(shapes: Any) -> List[Any]:
    """Recursively collect leaf shapes including those nested in GroupShapes."""
    out: List[Any] = []
    for shape in shapes:
        if hasattr(shape, "shapes") and str(getattr(shape, "shape_type", "")).endswith("GROUP (6)"):
            out.extend(iter_shapes_recursive(shape.shapes))
        else:
            out.append(shape)
    return out


def _relationship_records(
    part: Any, slide_id_by_partname: Optional[Dict[str, int]] = None
) -> List[Dict[str, Any]]:
    slide_id_by_partname = slide_id_by_partname or {}
    records: List[Dict[str, Any]] = []
    for rel_id in sorted(part.rels):
        rel = part.rels[rel_id]
        external = bool(rel.is_external)
        target_partname = None
        target_key = None
        if not external:
            try:
                target_partname = str(rel.target_part.partname)
                slide_id = slide_id_by_partname.get(target_partname)
                # Slide partnames are positional and can be renumbered after a
                # deletion/reorder. PowerPoint slide IDs are the stable identity
                # for notes backlinks and internal slide relationships.
                target_key = f"powerpoint-slide-id:{slide_id}" if slide_id is not None else target_partname
            except Exception:
                target_partname = None
                target_key = None
        else:
            target_key = str(rel.target_ref)
        records.append(
            {
                "id": str(rel_id),
                "type": str(rel.reltype),
                "target_ref": str(rel.target_ref),
                "target_mode": "External" if external else "Internal",
                "target_partname": target_partname,
                "target_key": target_key,
            }
        )
    return records


def _relationships_hash(records: List[Dict[str, Any]]) -> str:
    canonical = [
        {
            "id": record.get("id"),
            "type": record.get("type"),
            "target_mode": record.get("target_mode"),
            "target_key": record.get("target_key"),
        }
        for record in records
    ]
    return _json_hash(canonical)


def _opc_inventory(
    prs: Presentation, slide_id_by_partname: Optional[Dict[str, int]] = None
) -> Dict[str, Any]:
    """Return canonical part and relationship hashes without reading notes lazily.

    In particular, this function never asks for ``slide.notes_slide``.  Merely
    taking a snapshot therefore cannot create a notes slide or notes master.
    """
    parts: Dict[str, str] = {}
    relationships: Dict[str, List[Dict[str, Any]]] = {}
    for part in prs.part.package.iter_parts():
        name = str(part.partname)
        content_type = str(getattr(part, "content_type", ""))
        is_xml = name.endswith(".xml") or content_type.endswith("+xml") or content_type in ("application/xml", "text/xml")
        parts[name] = _canonical_blob_hash(part.blob, is_xml)
        relationships[name] = _relationship_records(part, slide_id_by_partname)
    return {"parts": parts, "relationships": relationships}


def _is_part(path: str, folder: str) -> bool:
    return path.startswith(folder) and path.endswith(".xml") and "/_rels/" not in path


def _closure_parts(
    opc: Dict[str, Any],
    roots: Iterable[str],
    skip_rel_types: Set[str],
) -> Set[str]:
    pending = [root for root in roots if root in opc["parts"]]
    seen: Set[str] = set()
    while pending:
        name = pending.pop()
        if name in seen:
            continue
        seen.add(name)
        for rel in opc["relationships"].get(name, []):
            target = rel.get("target_partname")
            if (
                rel.get("target_mode") == "Internal"
                and rel.get("type") not in skip_rel_types
                and target in opc["parts"]
                and target not in seen
            ):
                pending.append(target)
    return seen


def _part_descriptors(opc: Dict[str, Any], names: Iterable[str]) -> Dict[str, Dict[str, str]]:
    return {
        name: {
            "content_sha256": opc["parts"][name],
            "relationships_sha256": _relationships_hash(opc["relationships"].get(name, [])),
        }
        for name in sorted(set(names))
        if name in opc["parts"]
    }


def _slide_title(slide: Any) -> str:
    title_shape = slide.shapes.title
    if title_shape is None or not title_shape.has_text_frame:
        return ""
    return title_shape.text_frame.text.strip()


def snapshot_deck_state(prs: Presentation, package_path: Optional[Path] = None) -> Dict[str, Any]:
    """Snapshot slide text plus canonical OPC parts used by invariance checks.

    ``package_path`` is accepted for backward-compatible callers that reload a
    persisted deck before calling this function; the OPC inventory itself is
    read from ``prs.part.package`` so no second parser or dependency is needed.
    """
    del package_path  # the loaded package is the authoritative persisted state
    # python-pptx normalizes slide partnames on the first ``prs.slides``
    # access. Force that normalization before hashing OPC parts; otherwise a
    # deletion leaving slideN gaps makes the slide lookup miss the OPC map and
    # falsely reports changed XML/relationships on every remaining slide.
    ordered_slides = list(prs.slides)
    slide_id_by_partname = {str(slide.part.partname): slide.slide_id for slide in ordered_slides}
    opc = _opc_inventory(prs, slide_id_by_partname)
    part_names = set(opc["parts"])

    masters = sorted(name for name in part_names if _is_part(name, "/ppt/slideMasters/"))
    layouts = sorted(name for name in part_names if _is_part(name, "/ppt/slideLayouts/"))
    themes = sorted(name for name in part_names if _is_part(name, "/ppt/theme/"))
    notes_masters = sorted(name for name in part_names if _is_part(name, "/ppt/notesMasters/"))

    non_slide_dependencies = {SLIDE_REL, NOTES_SLIDE_REL}
    master_closure = _closure_parts(opc, masters, non_slide_dependencies)
    notes_master_closure = _closure_parts(
        opc, notes_masters, {SLIDE_REL, NOTES_SLIDE_REL, SLIDE_LAYOUT_REL, SLIDE_MASTER_REL}
    )

    slides: List[Dict[str, Any]] = []
    for index, slide in enumerate(ordered_slides, start=1):
        shapes_text: Dict[str, str] = {}
        for shape in iter_shapes_recursive(slide.shapes):
            if shape.has_text_frame:
                shapes_text[f"{shape.shape_id}:{shape.name}"] = shape.text_frame.text
            elif shape.has_table:
                rows = [[cell.text for cell in row.cells] for row in shape.table.rows]
                shapes_text[f"{shape.shape_id}:{shape.name}:table"] = json.dumps(rows, ensure_ascii=False)

        notes = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            # has_notes_slide is checked first, so existing notes are read but a
            # missing notes part is never created by the snapshot itself.
            notes = slide.notes_slide.notes_text_frame.text

        slide_part = str(slide.part.partname)
        slide_rels = opc["relationships"].get(slide_part, [])
        associated_roots = {
            rel["target_partname"]
            for rel in slide_rels
            if rel.get("target_mode") == "Internal"
            and rel.get("type") not in {SLIDE_LAYOUT_REL, NOTES_SLIDE_REL, SLIDE_REL}
            and rel.get("target_partname") in part_names
        }
        associated_parts = _closure_parts(
            opc,
            associated_roots,
            {SLIDE_LAYOUT_REL, NOTES_SLIDE_REL, SLIDE_REL, SLIDE_MASTER_REL, NOTES_MASTER_REL},
        )
        notes_roots = {
            rel["target_partname"]
            for rel in slide_rels
            if rel.get("target_mode") == "Internal"
            and rel.get("type") == NOTES_SLIDE_REL
            and rel.get("target_partname") in part_names
        }
        notes_parts = _closure_parts(
            opc,
            notes_roots,
            {SLIDE_REL, SLIDE_LAYOUT_REL, SLIDE_MASTER_REL, NOTES_MASTER_REL},
        )
        slides.append(
            {
                "slide_index": index,
                "slide_id": slide.slide_id,
                "partname": slide_part,
                "xml_sha256": opc["parts"].get(slide_part, canonical_xml_hash(slide.element)),
                "relationship_sha256": _relationships_hash(slide_rels),
                "associated_part_hashes": _part_descriptors(opc, associated_parts),
                "notes_part_hashes": _part_descriptors(opc, notes_parts),
                "title": _slide_title(slide),
                "layout_name": slide.slide_layout.name,
                "shapes_text": shapes_text,
                "notes": notes,
            }
        )

    # Keep master_hashes as an ordered list for compatibility with older callers.
    master_hashes = [opc["parts"][str(master.part.partname)] for master in prs.slide_masters]
    return {
        "master_hashes": master_hashes,
        "master_part_hashes": _part_descriptors(opc, masters),
        "master_closure_hashes": _part_descriptors(opc, master_closure),
        "layout_part_hashes": _part_descriptors(opc, layouts),
        "theme_part_hashes": _part_descriptors(opc, themes),
        "notes_master_part_hashes": _part_descriptors(opc, notes_masters),
        "notes_master_closure_hashes": _part_descriptors(opc, notes_master_closure),
        "slides": slides,
    }


def _shape_text(shape: Any) -> str:
    if shape.has_text_frame:
        return shape.text_frame.text
    if shape.has_table:
        return "\n".join(cell.text for row in shape.table.rows for cell in row.cells)
    return ""


def find_target_shape(slide: Any, op: Dict[str, Any]) -> Any:
    """Resolve selectors exactly, rejecting misses and ambiguous names/text.

    Multiple selectors are conjunctive.  An exact ID/placeholder miss never
    falls through to a name substring, a text match, or the first placeholder.
    """
    all_shapes = iter_shapes_recursive(slide.shapes)
    candidates = list(all_shapes)
    selectors_used = False

    if op.get("shape_id") is not None:
        selectors_used = True
        shape_id = int(op["shape_id"])
        candidates = [shape for shape in candidates if shape.shape_id == shape_id]
        if not candidates:
            raise ValueError(f"TARGET_SHAPE_NOT_FOUND: exact shape_id={shape_id} was not found")

    if op.get("placeholder_idx") is not None:
        selectors_used = True
        placeholder_idx = int(op["placeholder_idx"])
        matches = []
        for shape in candidates:
            if not shape.is_placeholder:
                continue
            try:
                if shape.placeholder_format.idx == placeholder_idx:
                    matches.append(shape)
            except Exception:
                continue
        candidates = matches
        if not candidates:
            raise ValueError(
                f"TARGET_SHAPE_NOT_FOUND: exact placeholder_idx={placeholder_idx} was not found"
            )

    if op.get("shape_name"):
        selectors_used = True
        shape_name = str(op["shape_name"])
        candidates = [shape for shape in candidates if shape.name == shape_name]
        if not candidates:
            raise ValueError(f"TARGET_SHAPE_NOT_FOUND: exact shape_name={shape_name!r} was not found")
        if len(candidates) > 1:
            raise ValueError(
                f"TARGET_SHAPE_AMBIGUOUS: shape_name={shape_name!r} matched {len(candidates)} shapes; "
                "use shape_id or placeholder_idx"
            )

    if op.get("match_text"):
        selectors_used = True
        needle = str(op["match_text"])
        candidates = [shape for shape in candidates if needle in _shape_text(shape)]
        if not candidates:
            raise ValueError(f"TARGET_SHAPE_NOT_FOUND: match_text={needle!r} was not found")
        if len(candidates) > 1:
            names = [f"{shape.shape_id}:{shape.name}" for shape in candidates]
            raise ValueError(
                f"TARGET_SHAPE_AMBIGUOUS: match_text={needle!r} matched {len(candidates)} shapes "
                f"({names}); use shape_id or placeholder_idx"
            )

    if not selectors_used:
        return None
    if len(candidates) != 1:
        raise ValueError(
            f"TARGET_SHAPE_AMBIGUOUS: combined selectors matched {len(candidates)} shapes; "
            "use an exact unique shape_id"
        )
    return candidates[0]


def _unique_bullet_shape(slide: Any) -> Any:
    """Legacy no-selector fallback is allowed only for one unambiguous body."""
    title = slide.shapes.title
    candidates = [
        shape
        for shape in slide.placeholders
        if shape.has_text_frame and (title is None or shape.shape_id != title.shape_id)
    ]
    if len(candidates) == 1:
        return candidates[0]
    # A template may provide a second, empty content placeholder for a visual.
    # The single populated body is semantically unambiguous; two populated
    # bodies (or several empty ones on a new slide) still require a selector.
    populated = [shape for shape in candidates if shape.text_frame.text.strip()]
    if len(populated) == 1:
        return populated[0]
    if not candidates:
        raise ValueError(
            "TARGET_SHAPE_NOT_FOUND: replace_bullets without a selector requires exactly one "
            "non-title text placeholder; specify shape_id or placeholder_idx"
        )
    names = [f"{shape.shape_id}:{shape.name}" for shape in candidates]
    raise ValueError(
        f"TARGET_SHAPE_AMBIGUOUS: replace_bullets found {len(candidates)} non-title text "
        f"placeholders ({names}); specify shape_id or placeholder_idx"
    )


def capture_run_style(text_frame: Any) -> Dict[str, Any]:
    style: Dict[str, Any] = {}
    for paragraph in text_frame.paragraphs:
        if paragraph.runs:
            run = paragraph.runs[0]
            style["name"] = run.font.name
            style["size"] = run.font.size
            style["bold"] = run.font.bold
            style["italic"] = run.font.italic
            try:
                if run.font.color and run.font.color.type is not None:
                    style["rgb"] = run.font.color.rgb
            except Exception:
                pass
            break
    return style


def apply_run_style(run: Any, style: Dict[str, Any]) -> None:
    if not style:
        return
    if style.get("name"):
        run.font.name = style["name"]
    if style.get("size"):
        run.font.size = style["size"]
    if style.get("bold") is not None:
        run.font.bold = style["bold"]
    if style.get("italic") is not None:
        run.font.italic = style["italic"]
    if style.get("rgb") is not None:
        try:
            run.font.color.rgb = style["rgb"]
        except Exception:
            pass


def replace_substring_in_place(
    text_frame: Any, old_sub: str, new_sub: str, preserve_style: bool = True
) -> None:
    """Replace old_sub while retaining runs/paragraphs whenever possible."""
    for paragraph in text_frame.paragraphs:
        for run in paragraph.runs:
            if old_sub in run.text:
                run.text = run.text.replace(old_sub, new_sub, 1)
                return
    for paragraph in text_frame.paragraphs:
        if old_sub in paragraph.text:
            new_p_text = paragraph.text.replace(old_sub, new_sub, 1)
            if paragraph.runs:
                paragraph.runs[0].text = new_p_text
                for extra in paragraph.runs[1:]:
                    extra.text = ""
            else:
                paragraph.text = new_p_text
            return
    full_after = text_frame.text.replace(old_sub, new_sub, 1)
    set_text_preserving_style(text_frame, full_after, preserve_style=preserve_style)


def set_text_preserving_style(text_frame: Any, new_text: str, preserve_style: bool = True) -> None:
    style = capture_run_style(text_frame) if preserve_style else {}
    lines = new_text.split("\n")
    text_frame.clear()
    text_frame.word_wrap = True
    for index, line in enumerate(lines):
        paragraph = text_frame.paragraphs[0] if index == 0 else text_frame.add_paragraph()
        run = paragraph.add_run()
        run.text = line
        if preserve_style:
            apply_run_style(run, style)


def set_bullets_preserving_style(
    text_frame: Any, bullets: List[Any], preserve_style: bool = True
) -> None:
    style = capture_run_style(text_frame) if preserve_style else {}
    text_frame.clear()
    text_frame.word_wrap = True
    for index, item in enumerate(bullets):
        paragraph = text_frame.paragraphs[0] if index == 0 else text_frame.add_paragraph()
        if isinstance(item, dict):
            text = str(item.get("text", ""))
            paragraph.level = int(item.get("level", 0))
        else:
            text = str(item)
            paragraph.level = 0
        run = paragraph.add_run()
        run.text = text
        if preserve_style:
            apply_run_style(run, style)


def fit_image_in_box(
    img_path: Path, left: int, top: int, width: int, height: int
) -> Tuple[int, int, int, int]:
    if width <= 0 or height <= 0:
        raise ValueError("IMAGE_BOX_INVALID: image width and height must be positive")
    try:
        image = PptxImage.from_file(str(img_path))
        w_px, h_px = image.size
    except Exception:
        w_px, h_px = 1600, 900
    if w_px <= 0 or h_px <= 0:
        return left, top, width, height
    image_ratio = w_px / float(h_px)
    box_ratio = width / float(height)
    if image_ratio >= box_ratio:
        fitted_width = width
        fitted_height = int(width / image_ratio)
    else:
        fitted_height = height
        fitted_width = int(height * image_ratio)
    return (
        left + (width - fitted_width) // 2,
        top + (height - fitted_height) // 2,
        fitted_width,
        fitted_height,
    )


# Citations are captured as complete tokens and their numeric components are
# also protected by NUMBER_PATTERN.  Counter-based comparison preserves token
# multiplicity, so adding a second "5" is not silently accepted merely because
# another "5" was already present.
CITATION_PATTERN = (
    r"(?:\b(?:Fig(?:ure)?s?|Tables?|Tab|Eq(?:uation)?s?)\.?|图|表|式)"
    r"\s*(?:[A-Za-z]\s*)?\d+(?:\.\d+)*[A-Za-z]?"
)
NUMBER_PATTERN = (
    r"[+-]?(?:(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?|\.\d+)"
    r"(?:[eE][+-]?\d+)?%?"
)
PROTECTED_TOKEN_RE = re.compile(
    rf"(?:{CITATION_PATTERN})|(?<![\w.,]){NUMBER_PATTERN}(?![\d,])",
    re.IGNORECASE,
)


def extract_protected_tokens(text: str) -> List[str]:
    """Extract integers, separators, decimals, %, scientific notation/citations."""
    return sorted(
        {re.sub(r"\s+", " ", match.group(0).strip()) for match in PROTECTED_TOKEN_RE.finditer(text or "")}
    )


def _protected_token_counter(text: str) -> Counter:
    return Counter(
        re.sub(r"\s+", " ", match.group(0).strip()) for match in PROTECTED_TOKEN_RE.finditer(text or "")
    )


def _concrete_evidence_ref(value: Any) -> bool:
    if not isinstance(value, str):
        return False
    ref = value.strip()
    normalized = re.sub(r"\s+", " ", ref).strip().lower()
    placeholders = {
        "",
        "n/a",
        "na",
        "none",
        "null",
        "unknown",
        "unverified",
        "uncertain",
        "tbd",
        "todo",
        "source",
        "evidence",
        "not provided",
        "not available",
        "未知",
        "待补",
        "待定",
        "无",
        "未核验",
    }
    if normalized in placeholders or len(ref) < 3:
        return False
    return bool(re.search(r"[A-Za-z0-9\u0080-\uffff]", ref))


def _validate_fact_change_authorization(op_index: int, op: Dict[str, Any]) -> None:
    if op.get("allow_fact_change", False) and not _concrete_evidence_ref(op.get("evidence_ref")):
        raise ValueError(
            f"EVIDENCE_REF_REQUIRED (Op #{op_index} {op.get('op', '')}): "
            "allow_fact_change=true requires a concrete, non-placeholder evidence_ref"
        )


def enforce_protected_tokens(
    op_index: int,
    op_type: str,
    before_text: str,
    after_text: str,
    op: Dict[str, Any],
    default_guard: bool,
) -> Dict[str, Any]:
    _validate_fact_change_authorization(op_index, op)
    guard_enabled = bool(op.get("enforce_protected_tokens", default_guard))
    before_counter = _protected_token_counter(before_text)
    after_counter = _protected_token_counter(after_text)
    removed_counter = before_counter - after_counter
    added_counter = after_counter - before_counter
    removed = sorted(removed_counter.elements())
    added = sorted(added_counter.elements())
    changed = bool(removed or added)

    allow_fact_change = bool(op.get("allow_fact_change", False))
    evidence_ref = (op.get("evidence_ref") or "").strip()
    authorized = bool(changed and allow_fact_change and _concrete_evidence_ref(evidence_ref))
    if guard_enabled and changed and not authorized:
        raise ValueError(
            f"PROTECTED_TOKEN_BLOCKED (Op #{op_index} {op_type}): "
            f"scientific tokens changed (removed={removed}, added={added}). "
            "Preserve integers, formatted numbers, percentages, scientific notation and "
            "Fig/Table/Eq citations verbatim, or set allow_fact_change=true with a concrete evidence_ref."
        )
    return {
        "guard_enabled": guard_enabled,
        "tokens_changed": changed,
        "removed_tokens": removed,
        "added_tokens": added,
        "authorized_fact_change": authorized,
        "evidence_ref": evidence_ref or None,
    }


def _finite_number(value: Any, label: str) -> float:
    try:
        number = float(value)
    except (TypeError, ValueError):
        raise ValueError(f"{label} must be a number, got {value!r}")
    if not math.isfinite(number):
        raise ValueError(f"{label} must be finite, got {value!r}")
    return number


def _validate_insert_image_box(
    op_index: int, box: Sequence[Any], prs: Presentation, has_caption: bool
) -> Tuple[int, int, int, int]:
    if len(box) != 4:
        raise ValueError(f"Op #{op_index} IMAGE_BOX_INVALID: box_inches must contain four numbers")
    left, top, width, height = [
        _finite_number(value, f"Op #{op_index} box_inches[{index}]") for index, value in enumerate(box)
    ]
    slide_width = prs.slide_width / EMU_PER_INCH
    slide_height = prs.slide_height / EMU_PER_INCH
    caption_extra = 0.39 if has_caption else 0.0
    if (
        width <= 0
        or height <= 0
        or left < 0
        or top < 0
        or left + width > slide_width + 1e-6
        or top + height + caption_extra > slide_height + 1e-6
    ):
        raise ValueError(
            f"Op #{op_index} IMAGE_BOX_INVALID: box ({left},{top},{width},{height}) "
            f"caption={has_caption} is outside slide ({slide_width}x{slide_height}) "
            "or has non-positive size"
        )
    return tuple(Inches(value) for value in (left, top, width, height))  # type: ignore[return-value]


def _normalize_slide_partnames_after_delete(prs: Presentation) -> None:
    """Close slide-part gaps and invalidate cached relative OPC targets.

    python-pptx's rename_slide_parts changes Part.partname but leaves any
    previously-read lazy ``target_ref``/``target_partname`` values cached. The
    snapshot intentionally reads relationships, so those caches must be
    refreshed package-wide (including notesSlide backlinks) before saving.
    """
    slide_id_list = prs.slides._sldIdLst
    slide_parts = {prs.part.related_part(element.rId) for element in slide_id_list}
    prs.part.rename_slide_parts([element.rId for element in slide_id_list])
    for rel in prs.part.package.iter_rels():
        if rel.is_external or rel.target_part not in slide_parts:
            continue
        rel.__dict__.pop("target_ref", None)
        rel.__dict__.pop("target_partname", None)


def apply_operations(
    prs: Presentation,
    ops: List[Dict[str, Any]],
    ops_dir: Path,
    default_protected_guard: bool = True,
) -> Tuple[List[Dict[str, Any]], Set[int], bool]:
    applied_log: List[Dict[str, Any]] = []
    touched_slide_ids: Set[int] = set()
    structural_slide_change = False

    for index, op in enumerate(ops, start=1):
        op_type = op.get("op", "")
        reason = op.get("reason", "")
        evidence_ref = op.get("evidence_ref")
        preserve = bool(op.get("preserve_run_style", True))
        _validate_fact_change_authorization(index, op)

        if op_type == "reorder_slides":
            new_order = op.get("new_order") or []
            slide_id_list = prs.slides._sldIdLst
            current = list(slide_id_list)
            if sorted(new_order) != list(range(1, len(current) + 1)):
                raise ValueError(
                    f"Op #{index} reorder_slides invalid permutation: {new_order} for {len(current)} slides"
                )
            reordered = [current[item - 1] for item in new_order]
            for element in current:
                slide_id_list.remove(element)
            for element in reordered:
                slide_id_list.append(element)
            structural_slide_change = True
            applied_log.append(
                {
                    "op_index": index,
                    "op": op_type,
                    "new_order": new_order,
                    "reason": reason,
                    "evidence_ref": evidence_ref,
                }
            )
            continue

        if op_type == "delete_slide":
            slide_index = int(op["slide_index"])
            if slide_index < 1 or slide_index > len(prs.slides):
                raise ValueError(f"Op #{index} delete_slide invalid slide_index {slide_index}")
            slide_id_list = prs.slides._sldIdLst
            element = slide_id_list[slide_index - 1]
            deleted_slide = prs.slides[slide_index - 1]
            deleted_id = deleted_slide.slide_id
            deleted_title = _slide_title(deleted_slide)
            touched_slide_ids.add(deleted_id)
            prs.part.drop_rel(element.rId)
            slide_id_list.remove(element)
            # Close partname gaps immediately. Otherwise a later insert in the
            # same round uses len(slides)+1 and can collide with slideN that
            # followed the deleted slide in python-pptx.
            _normalize_slide_partnames_after_delete(prs)
            structural_slide_change = True
            applied_log.append(
                {
                    "op_index": index,
                    "op": op_type,
                    "slide_index": slide_index,
                    "slide_id": deleted_id,
                    "deleted_title": deleted_title,
                    "reason": reason,
                    "evidence_ref": evidence_ref,
                }
            )
            continue

        if op_type == "insert_slide_from_layout":
            layout_index = int(op.get("layout_idx", 1 if len(prs.slide_layouts) > 1 else 0))
            if layout_index < 0 or layout_index >= len(prs.slide_layouts):
                raise ValueError(f"Op #{index} insert_slide_from_layout invalid layout_idx {layout_index}")
            slide_spec = op.get("slide_spec") or {}
            title_text = str(slide_spec.get("title") or "")
            bullets = slide_spec.get("bullets") or []
            bullet_text = "\n".join(
                str(item.get("text", "") if isinstance(item, dict) else item) for item in bullets
            )
            notes_text = str(slide_spec.get("speaker_notes") or "")
            token_audits = {
                "title": enforce_protected_tokens(
                    index, f"{op_type}:title", "", title_text, op, default_protected_guard
                ),
                "bullets": enforce_protected_tokens(
                    index, f"{op_type}:bullets", "", bullet_text, op, default_protected_guard
                ),
                "speaker_notes": enforce_protected_tokens(
                    index, f"{op_type}:speaker_notes", "", notes_text, op, default_protected_guard
                ),
            }

            new_slide = prs.slides.add_slide(prs.slide_layouts[layout_index])
            if slide_spec.get("title"):
                if new_slide.shapes.title is None:
                    raise ValueError(f"Op #{index} selected layout has no title placeholder")
                new_slide.shapes.title.text = title_text
            if bullets:
                bullet_shape = _unique_bullet_shape(new_slide)
                set_bullets_preserving_style(bullet_shape.text_frame, bullets, preserve_style=False)
            if slide_spec.get("speaker_notes"):
                new_slide.notes_slide.notes_text_frame.text = notes_text
            insert_at = op.get("insert_at")
            if isinstance(insert_at, int) and 1 <= insert_at < len(prs.slides):
                slide_id_list = prs.slides._sldIdLst
                last_element = slide_id_list[-1]
                slide_id_list.remove(last_element)
                slide_id_list.insert(insert_at - 1, last_element)
            touched_slide_ids.add(new_slide.slide_id)
            structural_slide_change = True
            applied_log.append(
                {
                    "op_index": index,
                    "op": op_type,
                    "slide_id": new_slide.slide_id,
                    "slide_index": insert_at or len(prs.slides),
                    "layout_idx": layout_index,
                    "insert_at": insert_at or len(prs.slides),
                    "reason": reason,
                    "evidence_ref": evidence_ref,
                    "protected_token_audit": token_audits,
                }
            )
            continue

        slide_index = int(op["slide_index"])
        if slide_index < 1 or slide_index > len(prs.slides):
            raise ValueError(
                f"Op #{index} {op_type} invalid slide_index {slide_index} (deck has {len(prs.slides)} slides)"
            )
        slide = prs.slides[slide_index - 1]
        slide_id = slide.slide_id
        touched_slide_ids.add(slide_id)
        token_audit: Optional[Dict[str, Any]] = None

        if op_type == "update_title":
            if slide.shapes.title is None:
                raise ValueError(f"Op #{index} slide {slide_index} has no title placeholder")
            old_text = slide.shapes.title.text_frame.text
            new_text = str(op.get("new_text", ""))
            token_audit = enforce_protected_tokens(
                index, op_type, old_text, new_text, op, default_protected_guard
            )
            set_text_preserving_style(slide.shapes.title.text_frame, new_text, preserve_style=preserve)
        elif op_type == "replace_shape_text":
            shape = find_target_shape(slide, op)
            if shape is None or not shape.has_text_frame:
                raise ValueError(f"Op #{index} target text shape not found on slide {slide_index}")
            old_text = shape.text_frame.text
            new_text = str(op.get("new_text", ""))
            token_audit = enforce_protected_tokens(
                index, op_type, old_text, new_text, op, default_protected_guard
            )
            set_text_preserving_style(shape.text_frame, new_text, preserve_style=preserve)
        elif op_type == "replace_substring":
            shape = find_target_shape(slide, op)
            if shape is None or not shape.has_text_frame:
                raise ValueError(f"Op #{index} target text shape not found on slide {slide_index}")
            old_sub = str(op.get("old_text") or "")
            new_sub = str(op.get("new_text") or "")
            if not old_sub:
                raise ValueError(f"Op #{index} replace_substring requires non-empty old_text")
            full_before = shape.text_frame.text
            if old_sub not in full_before:
                raise ValueError(
                    f"Op #{index} replace_substring exact match failed on slide {slide_index} "
                    f"shape {shape.name!r}: old_text {old_sub!r} not found"
                )
            full_after = full_before.replace(old_sub, new_sub, 1)
            token_audit = enforce_protected_tokens(
                index, op_type, full_before, full_after, op, default_protected_guard
            )
            replace_substring_in_place(shape.text_frame, old_sub, new_sub, preserve_style=preserve)
        elif op_type == "replace_bullets":
            shape = find_target_shape(slide, op)
            if shape is None:
                shape = _unique_bullet_shape(slide)
            if not shape.has_text_frame:
                raise ValueError(f"Op #{index} target bullet shape is not a text frame on slide {slide_index}")
            old_text = shape.text_frame.text
            bullets = op.get("bullets") or []
            new_text = "\n".join(
                str(item["text"] if isinstance(item, dict) else item) for item in bullets
            )
            token_audit = enforce_protected_tokens(
                index, op_type, old_text, new_text, op, default_protected_guard
            )
            set_bullets_preserving_style(shape.text_frame, bullets, preserve_style=preserve)
        elif op_type == "move_resize_shape":
            shape = find_target_shape(slide, op)
            if shape is None:
                raise ValueError(f"Op #{index} target shape not found on slide {slide_index}")
            current_left = shape.left / EMU_PER_INCH
            current_top = shape.top / EMU_PER_INCH
            current_width = shape.width / EMU_PER_INCH
            current_height = shape.height / EMU_PER_INCH
            new_left = (
                _finite_number(op["left_in"], "left_in")
                if op.get("left_in") is not None
                else current_left + _finite_number(op.get("dx_in", 0.0), "dx_in")
            )
            new_top = (
                _finite_number(op["top_in"], "top_in")
                if op.get("top_in") is not None
                else current_top + _finite_number(op.get("dy_in", 0.0), "dy_in")
            )
            new_width = (
                _finite_number(op["width_in"], "width_in")
                if op.get("width_in") is not None
                else current_width + _finite_number(op.get("dw_in", 0.0), "dw_in")
            )
            new_height = (
                _finite_number(op["height_in"], "height_in")
                if op.get("height_in") is not None
                else current_height + _finite_number(op.get("dh_in", 0.0), "dh_in")
            )
            slide_width = prs.slide_width / EMU_PER_INCH
            slide_height = prs.slide_height / EMU_PER_INCH
            if (
                new_width <= 0.1
                or new_height <= 0.1
                or new_left < 0.0
                or new_top < 0.0
                or new_left + new_width > slide_width + 0.02
                or new_top + new_height > slide_height + 0.02
            ):
                raise ValueError(
                    f"Op #{index} move_resize_shape target bounds "
                    f"({new_left:.2f},{new_top:.2f},{new_width:.2f},{new_height:.2f}) "
                    f"exceed slide ({slide_width:.2f}x{slide_height:.2f})"
                )
            shape.left = Inches(new_left)
            shape.top = Inches(new_top)
            shape.width = Inches(new_width)
            shape.height = Inches(new_height)
        elif op_type == "update_notes":
            old_text = ""
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                old_text = slide.notes_slide.notes_text_frame.text
            new_text = str(op.get("new_text", ""))
            token_audit = enforce_protected_tokens(
                index, op_type, old_text, new_text, op, default_protected_guard
            )
            slide.notes_slide.notes_text_frame.text = new_text
        elif op_type == "update_table_cell":
            shape = find_target_shape(slide, op)
            if shape is None:
                tables = [candidate for candidate in iter_shapes_recursive(slide.shapes) if candidate.has_table]
                if len(tables) == 1:
                    shape = tables[0]
                elif len(tables) > 1:
                    raise ValueError(
                        f"Op #{index} TARGET_SHAPE_AMBIGUOUS: multiple tables; specify shape_id"
                    )
            if shape is None or not shape.has_table:
                raise ValueError(f"Op #{index} table not found on slide {slide_index}")
            row_index, col_index = int(op["row"]), int(op["col"])
            if (
                row_index < 0
                or col_index < 0
                or row_index >= len(shape.table.rows)
                or col_index >= len(shape.table.columns)
            ):
                raise ValueError(f"Op #{index} table cell ({row_index},{col_index}) is out of range")
            cell = shape.table.cell(row_index, col_index)
            old_text = cell.text_frame.text
            new_text = str(op.get("new_text", ""))
            token_audit = enforce_protected_tokens(
                index, op_type, old_text, new_text, op, default_protected_guard
            )
            set_text_preserving_style(cell.text_frame, new_text, preserve_style=preserve)
        elif op_type in ("replace_image", "insert_image"):
            raw_image = Path(str(op["image_path"]))
            if not raw_image.is_absolute() and not raw_image.exists():
                alternate = ops_dir / raw_image
                if alternate.exists():
                    raw_image = alternate
            if not raw_image.exists() or not raw_image.is_file():
                raise ValueError(f"Op #{index} image file not found: {raw_image}")
            caption = str(op.get("caption") or "")
            caption_audit = None
            if caption:
                caption_audit = enforce_protected_tokens(
                    index, f"{op_type}:caption", "", caption, op, default_protected_guard
                )
            if op_type == "replace_image":
                shape = find_target_shape(slide, op)
                if shape is None:
                    raise ValueError(f"Op #{index} target image shape not found on slide {slide_index}")
                box = (shape.left, shape.top, shape.width, shape.height)
                shape_element = shape._element
                shape_element.getparent().remove(shape_element)
            else:
                raw_box = op.get("box_inches") or [6.5, 1.5, 6.0, 4.5]
                box = _validate_insert_image_box(index, raw_box, prs, bool(caption))
            left, top, width, height = fit_image_in_box(raw_image, *box)
            slide.shapes.add_picture(str(raw_image), left, top, width=width, height=height)
            if caption:
                caption_box = slide.shapes.add_textbox(
                    box[0], box[1] + box[3] + Inches(0.03), box[2], Inches(0.36)
                )
                paragraph = caption_box.text_frame.paragraphs[0]
                paragraph.text = caption
                paragraph.font.size = Pt(10)
                paragraph.font.italic = True
                token_audit = caption_audit
        else:
            raise ValueError(f"Op #{index} unsupported op: {op_type}")

        applied_log.append(
            {
                "op_index": index,
                "op": op_type,
                "slide_index": slide_index,
                "slide_id": slide_id,
                "reason": reason,
                "evidence_ref": evidence_ref,
                "protected_token_audit": token_audit,
            }
        )

    return applied_log, touched_slide_ids, structural_slide_change


def _changed_part_names(
    before: Dict[str, Dict[str, str]],
    after: Dict[str, Dict[str, str]],
    allowed_additions: Set[str],
) -> List[Dict[str, Any]]:
    changes: List[Dict[str, Any]] = []
    for name in sorted(set(before) | set(after)):
        if name not in before and name in allowed_additions:
            continue
        if before.get(name) == after.get(name) and name in after:
            continue
        changes.append(
            {
                "part": name,
                "before": before.get(name),
                "after": after.get(name),
            }
        )
    return changes


def compute_diff_report(
    before: Dict[str, Any],
    after: Dict[str, Any],
    touched_slide_ids: Set[int],
    structural_change: bool,
    edit_round: str,
    rationale: str,
    applied_ops: List[Dict[str, Any]],
) -> Dict[str, Any]:
    collateral_violations: List[Dict[str, Any]] = []
    global_checks: Dict[str, Any] = {}

    auto_notes_created = not before.get("notes_master_part_hashes", {}) and bool(
        after.get("notes_master_part_hashes", {})
    )
    # python-pptx creates a notesMaster plus its private theme on the first
    # notes write.  Only that newly-created closure is exempt; every original
    # master/layout/theme/notesMaster part must still be byte-canonically equal.
    allowed_notes_additions = (
        set(after.get("notes_master_closure_hashes", {})) if auto_notes_created else set()
    )

    global_maps = [
        ("slide_masters", "master_part_hashes", set()),
        ("master_related_parts", "master_closure_hashes", set()),
        ("slide_layouts", "layout_part_hashes", set()),
        ("themes", "theme_part_hashes", allowed_notes_additions),
        ("notes_masters", "notes_master_part_hashes", allowed_notes_additions),
        ("notes_master_related_parts", "notes_master_closure_hashes", allowed_notes_additions),
    ]
    for label, key, allowed in global_maps:
        changes = _changed_part_names(before.get(key, {}), after.get(key, {}), allowed)
        global_checks[f"{label}_preserved"] = not changes
        global_checks[f"{label}_changes"] = changes
        for change in changes:
            collateral_violations.append(
                {
                    "issue": f"Protected OPC part changed unexpectedly: {label}",
                    "category": label,
                    **change,
                }
            )

    before_by_id = {slide["slide_id"]: slide for slide in before["slides"]}
    after_by_id = {slide["slide_id"]: slide for slide in after["slides"]}
    slide_diffs: List[Dict[str, Any]] = []

    for slide_id, before_slide in before_by_id.items():
        after_slide = after_by_id.get(slide_id)
        if after_slide is None:
            if slide_id not in touched_slide_ids:
                collateral_violations.append(
                    {
                        "slide_id": slide_id,
                        "slide_index": before_slide["slide_index"],
                        "after_index": None,
                        "issue": "Untouched slide deleted unexpectedly",
                    }
                )
            slide_diffs.append(
                {
                    "slide_id": slide_id,
                    "before_index": before_slide["slide_index"],
                    "after_index": None,
                    "status": "deleted",
                    "before_title": before_slide["title"],
                }
            )
            continue

        xml_changed = before_slide["xml_sha256"] != after_slide["xml_sha256"]
        notes_changed = before_slide["notes"] != after_slide["notes"]
        relationships_changed = before_slide.get("relationship_sha256") != after_slide.get(
            "relationship_sha256"
        )
        associated_changes = _changed_part_names(
            before_slide.get("associated_part_hashes", {}),
            after_slide.get("associated_part_hashes", {}),
            set(),
        )
        notes_part_changes = _changed_part_names(
            before_slide.get("notes_part_hashes", {}), after_slide.get("notes_part_hashes", {}), set()
        )
        content_changed = bool(
            xml_changed
            or notes_changed
            or relationships_changed
            or associated_changes
            or notes_part_changes
        )
        if content_changed and slide_id not in touched_slide_ids:
            collateral_violations.append(
                {
                    "slide_id": slide_id,
                    "slide_index": after_slide["slide_index"],
                    "issue": "Untouched slide or one of its related OPC parts modified unexpectedly",
                    "xml_changed": xml_changed,
                    "notes_changed": notes_changed,
                    "relationships_changed": relationships_changed,
                    "associated_part_changes": associated_changes,
                    "notes_part_changes": notes_part_changes,
                }
            )

        if content_changed or before_slide["slide_index"] != after_slide["slide_index"]:
            text_changes: List[Dict[str, Any]] = []
            all_keys = sorted(
                set(before_slide["shapes_text"].keys()) | set(after_slide["shapes_text"].keys())
            )
            for key in all_keys:
                old_text = before_slide["shapes_text"].get(key, "")
                new_text = after_slide["shapes_text"].get(key, "")
                if old_text != new_text:
                    text_changes.append(
                        {
                            "shape": key,
                            "unified_diff": list(
                                difflib.unified_diff(
                                    old_text.splitlines(),
                                    new_text.splitlines(),
                                    fromfile="before",
                                    tofile="after",
                                    lineterm="",
                                )
                            ),
                        }
                    )
            notes_diff = (
                list(
                    difflib.unified_diff(
                        before_slide["notes"].splitlines(),
                        after_slide["notes"].splitlines(),
                        fromfile="before_notes",
                        tofile="after_notes",
                        lineterm="",
                    )
                )
                if notes_changed
                else []
            )
            slide_diffs.append(
                {
                    "slide_id": slide_id,
                    "before_index": before_slide["slide_index"],
                    "after_index": after_slide["slide_index"],
                    "status": "modified" if content_changed else "reordered_only",
                    "xml_changed": xml_changed,
                    "notes_changed": notes_changed,
                    "relationships_changed": relationships_changed,
                    "associated_part_changes": associated_changes,
                    "notes_part_changes": notes_part_changes,
                    "text_changes": text_changes,
                    "notes_diff": notes_diff,
                }
            )

    for slide_id, after_slide in after_by_id.items():
        if slide_id not in before_by_id:
            if slide_id not in touched_slide_ids:
                collateral_violations.append(
                    {
                        "slide_id": slide_id,
                        "slide_index": after_slide["slide_index"],
                        "before_index": None,
                        "issue": "Slide inserted unexpectedly outside the touched set",
                    }
                )
            slide_diffs.append(
                {
                    "slide_id": slide_id,
                    "before_index": None,
                    "after_index": after_slide["slide_index"],
                    "status": "inserted",
                    "after_title": after_slide["title"],
                }
            )

    master_preserved = all(not global_checks[f"{label}_changes"] for label, _, _ in global_maps)
    return {
        "generated_at": utc_now(),
        "edit_round": edit_round,
        "rationale": rationale,
        "slide_count_before": len(before["slides"]),
        "slide_count_after": len(after["slides"]),
        "structural_slide_change": structural_change,
        "invariance_checks": {
            # Compatibility aggregate: now includes layouts, themes, notesMaster
            # and master-related OPC parts, not merely slideMaster XML.
            "master_xml_preserved": master_preserved,
            "slide_masters_preserved": global_checks["slide_masters_preserved"],
            "slide_layouts_preserved": global_checks["slide_layouts_preserved"],
            "themes_preserved": global_checks["themes_preserved"],
            "notes_master_preserved": global_checks["notes_masters_preserved"]
            and global_checks["notes_master_related_parts_preserved"],
            "notes_master_auto_created": auto_notes_created,
            "untouched_slides_preserved": not any(
                violation.get("slide_id") is not None for violation in collateral_violations
            ),
            "collateral_violations": collateral_violations,
            "opc_part_checks": global_checks,
        },
        "applied_operations": applied_ops,
        "slide_diffs": slide_diffs,
    }


def write_diff_markdown(diff_report: Dict[str, Any], md_path: Path) -> None:
    invariance = diff_report["invariance_checks"]
    lines = [
        f"# Slide-by-Slide Edit Diff: `{diff_report['edit_round']}`",
        "",
        f"- **Rationale**: {diff_report['rationale']}",
        f"- **Slides**: {diff_report['slide_count_before']} -> {diff_report['slide_count_after']}",
        f"- **Master/Layout/Theme OPC Parts Preserved**: `{invariance['master_xml_preserved']}`",
        f"- **Slide Layouts Preserved**: `{invariance.get('slide_layouts_preserved')}`",
        f"- **Themes Preserved**: `{invariance.get('themes_preserved')}`",
        f"- **Notes Master Preserved**: `{invariance.get('notes_master_preserved')}`",
        f"- **Notes Master Auto-created**: `{invariance.get('notes_master_auto_created')}`",
        f"- **Untouched Slides and Related Parts Preserved**: `{invariance['untouched_slides_preserved']}`",
        "",
        "## Applied Operations",
    ]
    for op in diff_report["applied_operations"]:
        lines.append(
            f"- Op #{op['op_index']} `{op['op']}` (slide={op.get('slide_index', 'multi')}, "
            f"PowerPoint id={op.get('slide_id', 'multi')}): {op.get('reason', '')}"
            + (f" [ref: `{op['evidence_ref']}`]" if op.get("evidence_ref") else "")
        )
    lines.append("")
    lines.append("## Slide-Level Changes")
    for slide_diff in diff_report["slide_diffs"]:
        lines.append(
            f"### Slide {slide_diff.get('before_index')} -> {slide_diff.get('after_index')} "
            f"(`{slide_diff['status']}`; PowerPoint id={slide_diff['slide_id']})"
        )
        for text_change in slide_diff.get("text_changes", []):
            lines.append(f"- Shape `{text_change['shape']}`:")
            lines.append("```diff")
            lines.extend(text_change["unified_diff"])
            lines.append("```")
        if slide_diff.get("notes_diff"):
            lines.append("- Speaker Notes:")
            lines.append("```diff")
            lines.extend(slide_diff["notes_diff"])
            lines.append("```")
        for part_change in slide_diff.get("associated_part_changes", []):
            lines.append(f"- Related OPC part changed: `{part_change['part']}`")
    md_path.write_text("\n".join(lines), encoding="utf-8")


def _safe_label(value: str) -> str:
    label = re.sub(r"[^A-Za-z0-9_.-]+", "_", value).strip("._")
    return label or "edit_round"


def _atomic_copy(source: Path, destination: Path) -> None:
    """Copy to the destination filesystem, fsync, then atomically replace."""
    destination.parent.mkdir(parents=True, exist_ok=True)
    file_descriptor, temporary_name = tempfile.mkstemp(
        prefix=f".{destination.name}.", suffix=".tmp", dir=str(destination.parent)
    )
    os.close(file_descriptor)
    temporary = Path(temporary_name)
    try:
        shutil.copy2(source, temporary)
        with temporary.open("r+b") as handle:
            try:
                os.fsync(handle.fileno())
            except OSError:
                pass
        os.replace(temporary, destination)
    finally:
        if temporary.exists():
            temporary.unlink()


def _commit_files(pairs: Sequence[Tuple[Path, Path]], backup_dir: Path) -> None:
    """Atomically replace each staged file and restore prior files on failure."""
    destinations = [str(destination) for _, destination in pairs]
    if len(destinations) != len(set(destinations)):
        raise ValueError("TRANSACTION_ERROR: duplicate transaction destination")
    backup_dir.mkdir(parents=True, exist_ok=True)
    committed: List[Tuple[Path, Optional[Path]]] = []
    try:
        for index, (source, destination) in enumerate(pairs):
            backup = None
            if destination.exists():
                backup = backup_dir / f"backup_{index}"
                shutil.copy2(destination, backup)
            _atomic_copy(source, destination)
            committed.append((destination, backup))
    except Exception as exc:
        restore_errors: List[str] = []
        for destination, backup in reversed(committed):
            try:
                if backup is not None:
                    _atomic_copy(backup, destination)
                elif destination.exists():
                    destination.unlink()
            except Exception as restore_exc:
                restore_errors.append(f"{destination}: {restore_exc}")
        message = f"TRANSACTION_COMMIT_FAILED: {exc}"
        if restore_errors:
            message += f"; restore errors: {restore_errors}"
        raise RuntimeError(message)


def _stage_bytes(directory: Path, name: str, payload: bytes) -> Path:
    path = directory / name
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(payload)
    return path


def _stage_text(directory: Path, name: str, text: str) -> Path:
    return _stage_bytes(directory, name, text.encode("utf-8"))


def _stage_json(directory: Path, name: str, value: Any) -> Path:
    return _stage_text(directory, name, json.dumps(value, ensure_ascii=False, indent=2))


def _next_version(ledger: Dict[str, Any]) -> str:
    numbers = []
    for record in ledger.get("versions", []):
        match = re.fullmatch(r"v(\d+)", str(record.get("version", "")))
        if match:
            numbers.append(int(match.group(1)))
    return f"v{max(numbers, default=0) + 1}"


def _version_record(ledger: Dict[str, Any], version: str) -> Optional[Dict[str, Any]]:
    for record in ledger.get("versions", []):
        if record.get("version") == version:
            return record
    return None


def _baseline_evidence(
    source_pptx: Path, state: Dict[str, Any], deck_version: str, case_id: str = ""
) -> Dict[str, Any]:
    slides = []
    source = str(source_pptx)
    for slide in state["slides"]:
        slide_number = slide["slide_index"]
        slide_id = slide["slide_id"]
        slides.append(
            {
                "slide_number": slide_number,
                "slide_id": str(slide_id),
                "powerpoint_slide_id": slide_id,
                "source_slide_id": "",
                "role": "uncertain_source_gap",
                "title": slide["title"],
                "layout_used": slide.get("layout_name", ""),
                "visual_provenance": None,
                "confidence": "uncertain_source_gap",
                "verification_status": "not_independently_verified",
                "evidence_refs": [
                    {
                        "source_file": source,
                        "locator": f"slide {slide_number}; PowerPoint slide id {slide_id}",
                        "claim_or_fact": (
                            "Automatically inventoried from the starting PPTX because no evidence map "
                            "was present; this is a source-gap inventory, not independent verification."
                        ),
                        "exact_values": [],
                        "confidence": "uncertain_source_gap",
                        "verification_status": "not_independently_verified",
                    }
                ],
                "uncertainties": [
                    "UNCERTAIN_SOURCE_GAP: baseline was generated from the starting PPTX; "
                    "claims and original sources were not independently verified."
                ],
                "changes": [],
                "change_evidence": [],
            }
        )
    return {
        "case_id": case_id,
        "deck_version": deck_version,
        "generated_at": utc_now(),
        "pptx_sha256": sha256_file(source_pptx),
        "pptx_path": source,
        "source_files": [source],
        "baseline_source_file": source,
        "confidence": "uncertain_source_gap",
        "verification_status": "not_independently_verified",
        "baseline_note": (
            "Mode B started without evidence_map.json. This non-empty inventory identifies the "
            "starting PPTX itself and is explicitly not independently verified."
        ),
        "slides": slides,
        "change_evidence": [],
        "deleted_slide_changes": [],
        "deleted_slide_evidence_archive": [],
    }


def _records_by_before_slide_id(
    evidence: Dict[str, Any], before: Dict[str, Any]
) -> Dict[int, Dict[str, Any]]:
    records = [record for record in evidence.get("slides", []) if isinstance(record, dict)]
    before_by_index = {slide["slide_index"]: slide for slide in before["slides"]}
    before_ids = {slide["slide_id"] for slide in before["slides"]}
    assigned: Dict[int, Dict[str, Any]] = {}
    unused = list(records)

    # New-format maps carry a stable PowerPoint id and survive reordering.
    for record in list(records):
        raw_id = record.get("powerpoint_slide_id", record.get("pptx_slide_id"))
        if raw_id is None and str(record.get("slide_id", "")).isdigit():
            raw_id = int(record["slide_id"])
        try:
            numeric_id = int(raw_id)
        except (TypeError, ValueError):
            continue
        if numeric_id in before_ids and numeric_id not in assigned:
            assigned[numeric_id] = record
            unused.remove(record)

    # Legacy build_deck maps have custom slide_id values but reliable page order.
    for record in list(unused):
        try:
            page = int(record.get("slide_number"))
        except (TypeError, ValueError):
            continue
        slide = before_by_index.get(page)
        if slide is not None and slide["slide_id"] not in assigned:
            assigned[slide["slide_id"]] = record
            unused.remove(record)
    return assigned


def synchronize_evidence_map(
    base_evidence: Dict[str, Any],
    before: Dict[str, Any],
    after: Dict[str, Any],
    applied_ops: List[Dict[str, Any]],
    deck_version: str,
    pptx_path: Path,
    pptx_sha256: str,
    edit_round: str,
) -> Dict[str, Any]:
    evidence = copy.deepcopy(base_evidence)
    previous_records = _records_by_before_slide_id(evidence, before)
    after_by_id = {slide["slide_id"]: slide for slide in after["slides"]}
    new_records: List[Dict[str, Any]] = []

    for slide in after["slides"]:
        slide_id = slide["slide_id"]
        if slide_id in previous_records:
            record = copy.deepcopy(previous_records[slide_id])
            old_custom_id = record.get("source_slide_id") or record.get("slide_id")
            if old_custom_id and str(old_custom_id) != str(slide_id):
                record["source_slide_id"] = str(old_custom_id)
        else:
            record = {
                "role": "unverified_inserted_slide",
                "source_slide_id": "",
                "evidence_refs": [],
                "visual_provenance": None,
                "confidence": "unverified",
                "verification_status": "not_independently_verified",
                "uncertainties": [
                    f"UNVERIFIED_NEW_SLIDE: inserted during {edit_round}; no independent source "
                    "verification is claimed. Any operation evidence_ref is provenance supplied by "
                    "the edit request, not a verified source."
                ],
                "changes": [],
                "change_evidence": [],
            }
        record["slide_number"] = slide["slide_index"]
        record["slide_id"] = str(slide_id)
        record["powerpoint_slide_id"] = slide_id
        record["title"] = slide["title"]
        record["layout_used"] = slide.get("layout_name", record.get("layout_used", ""))
        record.setdefault("evidence_refs", [])
        record.setdefault("uncertainties", [])
        record.setdefault("changes", [])
        record.setdefault("change_evidence", [])
        new_records.append(record)

    evidence["slides"] = new_records
    record_by_id = {int(record["powerpoint_slide_id"]): record for record in new_records}
    evidence.setdefault("change_evidence", [])
    evidence.setdefault("deleted_slide_changes", [])
    evidence.setdefault("deleted_slide_evidence_archive", [])
    before_by_id = {slide["slide_id"]: slide for slide in before["slides"]}
    # Removing a slide from the active inventory must not erase its provenance.
    # Archive the original refs outside the current page array so page counts
    # remain exact and a later audit can still trace the deleted material.
    for slide_id, previous in previous_records.items():
        if slide_id in after_by_id:
            continue
        before_slide = before_by_id[slide_id]
        evidence["deleted_slide_evidence_archive"].append(
            {
                "edit_round": edit_round,
                "deck_version": deck_version,
                "pptx_sha256": pptx_sha256,
                "powerpoint_slide_id": slide_id,
                "source_slide_id": previous.get("source_slide_id") or previous.get("slide_id"),
                "slide_number_before_delete": before_slide["slide_index"],
                "title": before_slide["title"],
                "evidence_refs": copy.deepcopy(previous.get("evidence_refs", [])),
                "change_evidence": copy.deepcopy(previous.get("change_evidence", [])),
                "uncertainties": copy.deepcopy(previous.get("uncertainties", [])),
                "status": "deleted_from_current_deck_refs_archived",
            }
        )
    now = utc_now()

    for op in applied_ops:
        change = {
            "edit_round": edit_round,
            "deck_version": deck_version,
            "pptx_sha256": pptx_sha256,
            "changed_at": now,
            "op_index": op.get("op_index"),
            "op": op.get("op"),
            "reason": op.get("reason", ""),
            "evidence_ref": op.get("evidence_ref"),
            "source_verification": "edit_request_provenance_not_independently_verified",
        }
        if op.get("op") == "delete_slide":
            evidence["deleted_slide_changes"].append(
                {
                    **change,
                    "deleted_slide_id": op.get("slide_id"),
                    "deleted_slide_number": op.get("slide_index"),
                    "deleted_title": op.get("deleted_title", ""),
                }
            )
            target_ids: List[int] = []
        elif op.get("op") == "reorder_slides":
            target_ids = list(after_by_id)
        else:
            raw_id = op.get("slide_id")
            try:
                numeric_id = int(raw_id)
            except (TypeError, ValueError):
                numeric_id = 0
            target_ids = [numeric_id] if numeric_id in after_by_id else []

        for slide_id in target_ids:
            record = record_by_id[slide_id]
            page_change = {
                **change,
                "slide_number": after_by_id[slide_id]["slide_index"],
                "powerpoint_slide_id": slide_id,
            }
            record["changes"].append(page_change)
            if op.get("evidence_ref"):
                record["change_evidence"].append(
                    {
                        "evidence_ref": op["evidence_ref"],
                        "edit_round": edit_round,
                        "deck_version": deck_version,
                        "op_index": op.get("op_index"),
                        "op": op.get("op"),
                        "reason": op.get("reason", ""),
                        "slide_number": after_by_id[slide_id]["slide_index"],
                        "powerpoint_slide_id": slide_id,
                        "verification_status": "not_independently_verified",
                    }
                )
        if op.get("evidence_ref"):
            evidence["change_evidence"].append(
                {
                    **change,
                    "target_slide_ids": target_ids,
                    "target_slide_numbers": [after_by_id[slide_id]["slide_index"] for slide_id in target_ids],
                }
            )

    evidence["deck_version"] = deck_version
    evidence["pptx_sha256"] = pptx_sha256
    evidence["pptx_path"] = str(pptx_path)
    evidence["generated_at"] = now
    evidence["inventory_sync"] = {
        "status": "synchronized_to_actual_pptx",
        "deck_version": deck_version,
        "pptx_sha256": pptx_sha256,
        "slide_count": len(new_records),
        "titles_and_powerpoint_ids_read_from_pptx": True,
        "operation_evidence_is_independently_verified": False,
    }
    return evidence


def write_evidence_markdown(evidence: Dict[str, Any], md_path: Path) -> None:
    lines = [
        f"# Slide-Level Evidence Map ({evidence.get('deck_version', '')})",
        "",
        f"- Case ID: `{evidence.get('case_id', '')}`",
        f"- Generated At: `{evidence.get('generated_at', '')}`",
        f"- PPTX SHA-256: `{evidence.get('pptx_sha256', '')}`",
        f"- Total Slides: `{len(evidence.get('slides', []))}`",
        f"- Verification: `{evidence.get('verification_status', 'see per-slide records')}`",
        "",
    ]
    if evidence.get("baseline_note"):
        lines.extend([f"> {evidence['baseline_note']}", ""])
    for slide in evidence.get("slides", []):
        lines.append(
            f"## Slide {slide['slide_number']} (PowerPoint id={slide.get('powerpoint_slide_id', slide['slide_id'])})"
        )
        lines.append(f"- **Actual title**: {slide.get('title', '')}")
        lines.append(f"- **Role / confidence**: `{slide.get('role', '')}` / `{slide.get('confidence', '')}`")
        lines.append(f"- **Layout**: `{slide.get('layout_used', '')}`")
        if slide.get("source_slide_id"):
            lines.append(f"- **Original deck slide_id**: `{slide['source_slide_id']}`")
        lines.append("- **Preserved Evidence References**:")
        for ref in slide.get("evidence_refs", []):
            if isinstance(ref, dict):
                lines.append(
                    f"  - `{ref.get('source_file', '')}` @ `{ref.get('locator', '')}`: "
                    f"{ref.get('claim_or_fact', '')} [confidence=`{ref.get('confidence', '')}`; "
                    f"verification=`{ref.get('verification_status', '')}`]"
                )
            else:
                lines.append(f"  - {ref}")
        if not slide.get("evidence_refs"):
            lines.append("  - None; this slide remains explicitly unverified.")
        if slide.get("change_evidence"):
            lines.append("- **Edit Operation Evidence Trace** (not independently verified):")
            for trace in slide["change_evidence"]:
                lines.append(
                    f"  - `{trace.get('evidence_ref')}` — {trace.get('edit_round')} op "
                    f"#{trace.get('op_index')} `{trace.get('op')}`: {trace.get('reason', '')}"
                )
        if slide.get("uncertainties"):
            lines.append("- **Uncertainties**:")
            lines.extend(f"  - {item}" for item in slide["uncertainties"])
        lines.append("")
    if evidence.get("deleted_slide_evidence_archive"):
        lines.append("## Archived Evidence from Deleted Slides")
        for archived in evidence["deleted_slide_evidence_archive"]:
            lines.append(
                f"- PowerPoint id `{archived.get('powerpoint_slide_id')}`; title="
                f"{archived.get('title', '')!r}; preserved_refs="
                f"{len(archived.get('evidence_refs', []))}; deleted_in=`{archived.get('edit_round')}`"
            )
        lines.append("")
    md_path.write_text("\n".join(lines), encoding="utf-8")


def _rollback_manifest(ledger: Dict[str, Any], work_dir: Path, out_pptx: Path) -> Dict[str, Any]:
    manifest: Dict[str, Any] = {
        "current_version": ledger.get("current_version"),
        "generated_at": utc_now(),
        "available_versions": [
            {
                "version": record["version"],
                "snapshot_path": record["snapshot_path"],
                "pptx_sha256": record.get("pptx_sha256"),
                "evidence_map_snapshot": record.get("evidence_map_snapshot"),
                "rollback_command": (
                    f"python scripts/edit_deck.py --rollback --work-dir \"{work_dir}\" "
                    f"--to-version {record['version']} --out-pptx \"{out_pptx}\""
                ),
            }
            for record in ledger.get("versions", [])
        ],
    }
    if ledger.get("last_rollback"):
        manifest["last_rollback"] = ledger["last_rollback"]
    return manifest


class LocalEditCollateral(Exception):
    def __init__(self, diff_report: Dict[str, Any]):
        super().__init__("LOCAL_EDIT_COLLATERAL")
        self.diff_report = diff_report


def _load_ledger_or_baseline(
    ledger_path: Path, versions_dir: Path, in_pptx: Path, out_pptx: Path, staging: Path
) -> Tuple[Dict[str, Any], List[Tuple[Path, Path]]]:
    planned: List[Tuple[Path, Path]] = []
    if ledger_path.exists():
        ledger = json.loads(ledger_path.read_text(encoding="utf-8"))
        if not isinstance(ledger, dict) or not isinstance(ledger.get("versions"), list) or not ledger["versions"]:
            raise ValueError("LEDGER_INVALID: version_ledger.json must contain a non-empty versions array")
        return ledger, planned

    snapshot_path = versions_dir / "v0_input.pptx"
    staged_snapshot = staging / "files" / "v0_input.pptx"
    staged_snapshot.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(in_pptx, staged_snapshot)
    planned.append((staged_snapshot, snapshot_path))
    ledger = {
        "case_id": "",
        "current_version": "v0_input",
        "versions": [
            {
                "version": "v0_input",
                "created_at": utc_now(),
                "snapshot_path": str(snapshot_path),
                "output_path": str(in_pptx),
                "pptx_sha256": sha256_file(in_pptx),
                "action": "baseline_input_deck",
            }
        ],
    }
    return ledger, planned


def _run_edit(args: argparse.Namespace) -> int:
    in_pptx = Path(args.in_pptx)
    ops_path = Path(args.ops)
    out_pptx = Path(args.out_pptx)
    work_dir = Path(args.work_dir)
    versions_dir = work_dir / "versions"
    ledger_path = work_dir / "version_ledger.json"
    evidence_json_path = work_dir / "evidence_map.json"
    evidence_md_path = work_dir / "evidence_map.md"

    if not in_pptx.exists() or not in_pptx.is_file():
        raise ValueError(f"INPUT_NOT_FOUND: {in_pptx}")
    if not ops_path.exists() or not ops_path.is_file():
        raise ValueError(f"OPS_NOT_FOUND: {ops_path}")
    work_dir.mkdir(parents=True, exist_ok=True)

    ops_doc = json.loads(ops_path.read_text(encoding="utf-8"))
    schema_path = Path(__file__).resolve().parent.parent / "references" / "schemas" / "edit_ops.schema.json"
    if schema_path.is_file():
        try:
            import jsonschema  # type: ignore

            jsonschema.validate(ops_doc, json.loads(schema_path.read_text(encoding="utf-8")))
        except ImportError:
            # The operation loop still performs targeted runtime validation. The
            # required root fields are checked here when jsonschema is unavailable.
            for required_key in ("edit_round", "rationale", "operations"):
                if required_key not in ops_doc:
                    raise ValueError(f"EDIT_OPS_SCHEMA_INVALID: missing {required_key}")
        except jsonschema.ValidationError as exc:
            location = ".".join(str(part) for part in exc.absolute_path) or "$"
            raise ValueError(f"EDIT_OPS_SCHEMA_INVALID at {location}: {exc.message}")
    edit_round = str(ops_doc.get("edit_round", "edit_round"))
    rationale = str(ops_doc.get("rationale", ""))
    ops = ops_doc.get("operations", [])
    if not isinstance(ops, list) or not ops:
        raise ValueError("edit_ops.json has no operations")

    with tempfile.TemporaryDirectory(prefix=".edit_deck_", dir=str(work_dir)) as temporary_directory:
        staging = Path(temporary_directory)
        files_dir = staging / "files"
        files_dir.mkdir(parents=True, exist_ok=True)
        ledger, planned = _load_ledger_or_baseline(
            ledger_path, versions_dir, in_pptx, out_pptx, staging
        )
        parent_version = ledger["current_version"]
        next_version = _next_version(ledger)
        input_hash = sha256_file(in_pptx)

        before_prs = Presentation(str(in_pptx))
        before_state = snapshot_deck_state(before_prs)
        default_guard = bool(ops_doc.get("enforce_protected_tokens", True))
        applied_ops, touched_ids, structural_change = apply_operations(
            before_prs, ops, ops_dir=ops_path.parent, default_protected_guard=default_guard
        )

        candidate = files_dir / "candidate.pptx"
        before_prs.save(str(candidate))
        after_prs = Presentation(str(candidate))
        after_state = snapshot_deck_state(after_prs)
        diff_report = compute_diff_report(
            before_state,
            after_state,
            touched_ids,
            structural_change,
            edit_round,
            rationale,
            applied_ops,
        )
        invariance = diff_report["invariance_checks"]
        if not invariance["master_xml_preserved"] or not invariance["untouched_slides_preserved"]:
            raise LocalEditCollateral(diff_report)

        candidate_hash = sha256_file(candidate)
        if evidence_json_path.exists():
            base_evidence = json.loads(evidence_json_path.read_text(encoding="utf-8"))
            if not isinstance(base_evidence, dict) or not isinstance(base_evidence.get("slides"), list):
                raise ValueError("EVIDENCE_MAP_INVALID: expected an object with a slides array")
            declared_input_hash = base_evidence.get("pptx_sha256") or base_evidence.get("deck_pptx_sha256")
            if declared_input_hash and declared_input_hash != input_hash:
                raise ValueError(
                    "EVIDENCE_PPTX_HASH_MISMATCH: the existing evidence map describes "
                    f"{declared_input_hash}, but the edit input is {input_hash}; rollback or refresh "
                    "the evidence lineage before applying another edit"
                )
        else:
            base_evidence = _baseline_evidence(
                in_pptx, before_state, parent_version, str(ledger.get("case_id", ""))
            )
        evidence = synchronize_evidence_map(
            base_evidence,
            before_state,
            after_state,
            applied_ops,
            next_version,
            out_pptx,
            candidate_hash,
            edit_round,
        )

        snapshot_path = versions_dir / f"{next_version}.pptx"
        diff_json_path = work_dir / f"diff_{_safe_label(edit_round)}.json"
        diff_md_path = work_dir / f"diff_{_safe_label(edit_round)}.md"
        parent_evidence_snapshot = versions_dir / f"{_safe_label(parent_version)}_evidence_map.json"
        next_evidence_snapshot = versions_dir / f"{_safe_label(next_version)}_evidence_map.json"

        staged_snapshot = files_dir / f"{next_version}.pptx"
        shutil.copy2(candidate, staged_snapshot)
        staged_diff_json = _stage_json(files_dir, "diff.json", diff_report)
        staged_diff_md = files_dir / "diff.md"
        write_diff_markdown(diff_report, staged_diff_md)
        staged_evidence_json = _stage_json(files_dir, "evidence_map.json", evidence)
        staged_evidence_md = files_dir / "evidence_map.md"
        write_evidence_markdown(evidence, staged_evidence_md)
        staged_parent_evidence = _stage_json(files_dir, "parent_evidence.json", base_evidence)
        staged_next_evidence = _stage_json(files_dir, "next_evidence.json", evidence)

        previous_record = _version_record(ledger, parent_version)
        if previous_record is not None and not previous_record.get("evidence_map_snapshot"):
            previous_record["evidence_map_snapshot"] = str(parent_evidence_snapshot)
            if not parent_evidence_snapshot.exists():
                planned.append((staged_parent_evidence, parent_evidence_snapshot))
        ledger["current_version"] = next_version
        ledger.setdefault("events", []).append(
            {
                "action": "edit",
                "created_at": utc_now(),
                "parent_version": parent_version,
                "version": next_version,
                "edit_round": edit_round,
                "input_pptx_sha256": input_hash,
                "output_pptx_sha256": candidate_hash,
            }
        )
        ledger["versions"].append(
            {
                "version": next_version,
                "parent_version": parent_version,
                "created_at": utc_now(),
                "snapshot_path": str(snapshot_path),
                "output_path": str(out_pptx),
                "pptx_sha256": candidate_hash,
                "slide_count": len(after_state["slides"]),
                "edit_round": edit_round,
                "rationale": rationale,
                "diff_json": str(diff_json_path),
                "diff_md": str(diff_md_path),
                "evidence_map_json": str(evidence_json_path),
                "evidence_map_md": str(evidence_md_path),
                "evidence_map_snapshot": str(next_evidence_snapshot),
                "master_xml_preserved": invariance["master_xml_preserved"],
                "untouched_slides_preserved": invariance["untouched_slides_preserved"],
            }
        )
        rollback_path = work_dir / "rollback_manifest.json"
        manifest = _rollback_manifest(ledger, work_dir, out_pptx)
        staged_ledger = _stage_json(files_dir, "version_ledger.json", ledger)
        staged_manifest = _stage_json(files_dir, "rollback_manifest.json", manifest)

        planned.extend(
            [
                (staged_snapshot, snapshot_path),
                (staged_diff_json, diff_json_path),
                (staged_diff_md, diff_md_path),
                (staged_evidence_json, evidence_json_path),
                (staged_evidence_md, evidence_md_path),
                (staged_next_evidence, next_evidence_snapshot),
                (staged_ledger, ledger_path),
                (staged_manifest, rollback_path),
                (candidate, out_pptx),
            ]
        )
        _commit_files(planned, staging / "backups")

    print(
        json.dumps(
            {
                "status": "ok",
                "new_version": next_version,
                "out_pptx": str(out_pptx),
                "pptx_sha256": candidate_hash,
                "snapshot_path": str(snapshot_path),
                "diff_json": str(diff_json_path),
                "diff_md": str(diff_md_path),
                "evidence_map_json": str(evidence_json_path),
                "evidence_map_md": str(evidence_md_path),
                "rollback_manifest": str(rollback_path),
                "invariance_checks": invariance,
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


def _load_rollback_evidence(
    ledger: Dict[str, Any],
    to_version: str,
    target: Path,
    target_state: Dict[str, Any],
    current_evidence_path: Path,
    target_hash: str,
) -> Tuple[Dict[str, Any], str]:
    record = _version_record(ledger, to_version) or {}
    candidates = []
    if record.get("evidence_map_snapshot"):
        candidates.append(Path(record["evidence_map_snapshot"]))
    candidates.append(target.parent / f"{_safe_label(to_version)}_evidence_map.json")
    for candidate in candidates:
        if candidate.exists() and candidate.is_file():
            evidence = json.loads(candidate.read_text(encoding="utf-8"))
            if isinstance(evidence, dict) and isinstance(evidence.get("slides"), list):
                declared_hash = evidence.get("pptx_sha256") or evidence.get("deck_pptx_sha256")
                if declared_hash and declared_hash != target_hash:
                    raise ValueError(
                        f"EVIDENCE_SNAPSHOT_HASH_MISMATCH: {candidate} declares {declared_hash}, "
                        f"but {to_version} is {target_hash}"
                    )
                return evidence, str(candidate)
    if current_evidence_path.exists():
        current = json.loads(current_evidence_path.read_text(encoding="utf-8"))
        if isinstance(current, dict) and current.get("pptx_sha256") == target_hash:
            return current, str(current_evidence_path)
    return (
        _baseline_evidence(
            target, target_state, to_version, str(ledger.get("case_id", ""))
        ),
        "unavailable_prior_map_honest_baseline_created",
    )


def handle_rollback(versions_dir: Path, to_version: str, out_pptx: Path) -> int:
    """CLI-compatible rollback wrapper; work_dir is versions_dir.parent."""
    return _handle_rollback(versions_dir.parent, versions_dir, to_version, out_pptx)


def _handle_rollback(work_dir: Path, versions_dir: Path, to_version: str, out_pptx: Path) -> int:
    if not re.fullmatch(r"[A-Za-z0-9_.-]+", to_version):
        raise ValueError("ROLLBACK_VERSION_INVALID: unsafe version label")
    target = versions_dir / f"{to_version}.pptx"
    if not target.exists() or not target.is_file():
        raise ValueError(f"Version snapshot not found: {target}")
    ledger_path = work_dir / "version_ledger.json"
    if not ledger_path.exists():
        raise ValueError(f"LEDGER_NOT_FOUND: {ledger_path}")
    ledger = json.loads(ledger_path.read_text(encoding="utf-8"))
    if _version_record(ledger, to_version) is None:
        raise ValueError(f"ROLLBACK_VERSION_NOT_IN_LEDGER: {to_version}")

    work_dir.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix=".rollback_", dir=str(work_dir)) as temporary_directory:
        staging = Path(temporary_directory)
        files_dir = staging / "files"
        files_dir.mkdir(parents=True, exist_ok=True)
        target_hash = sha256_file(target)
        previous_version = ledger.get("current_version")
        previous_record = _version_record(ledger, previous_version)
        previous_snapshot = (
            Path(previous_record["snapshot_path"])
            if previous_record and previous_record.get("snapshot_path")
            else None
        )
        before_path = out_pptx if out_pptx.exists() else previous_snapshot
        if before_path is not None and before_path.exists():
            before_prs = Presentation(str(before_path))
            before_state = snapshot_deck_state(before_prs)
            before_hash = sha256_file(before_path)
        else:
            # An empty Presentation provides a valid, explicit diff baseline.
            before_prs = Presentation()
            before_state = snapshot_deck_state(before_prs)
            before_hash = None
        after_prs = Presentation(str(target))
        after_state = snapshot_deck_state(after_prs)

        rollback_count = len(ledger.get("rollback_events", [])) + 1
        label = f"{rollback_count:03d}_{_safe_label(str(previous_version))}_to_{_safe_label(to_version)}"
        diff_json_path = work_dir / f"rollback_diff_{label}.json"
        diff_md_path = work_dir / f"rollback_diff_{label}.md"
        event = {
            "action": "rollback",
            "event_index": rollback_count,
            "created_at": utc_now(),
            "parent_version": previous_version,
            "from_version": previous_version,
            "to_version": to_version,
            "restored_version": to_version,
            "source_snapshot": str(target),
            "out_pptx": str(out_pptx),
            "from_pptx_sha256": before_hash,
            "restored_pptx_sha256": target_hash,
            "diff_json": str(diff_json_path),
            "diff_md": str(diff_md_path),
            "qa_invalidation": (
                "PPTX hash changed or was restored independently of old QA; previous QA is stale "
                "and must not be treated as validation of this restored hash."
            ),
        }
        diff_report = compute_diff_report(
            before_state,
            after_state,
            {slide["slide_id"] for slide in before_state["slides"] + after_state["slides"]},
            True,
            f"rollback_{previous_version}_to_{to_version}",
            f"Atomic rollback from {previous_version} to {to_version}; prior QA is stale.",
            [
                {
                    "op_index": 1,
                    "op": "rollback",
                    "slide_index": "multi",
                    "slide_id": "multi",
                    "reason": event["rationale"] if "rationale" in event else event["qa_invalidation"],
                    "evidence_ref": None,
                }
            ],
        )
        diff_report["rollback"] = event

        evidence_json_path = work_dir / "evidence_map.json"
        evidence_md_path = work_dir / "evidence_map.md"
        base_evidence, evidence_origin = _load_rollback_evidence(
            ledger, to_version, target, after_state, evidence_json_path, target_hash
        )
        evidence = synchronize_evidence_map(
            base_evidence,
            after_state,
            after_state,
            [],
            to_version,
            out_pptx,
            target_hash,
            f"rollback_{previous_version}_to_{to_version}",
        )
        evidence["verification_status"] = base_evidence.get(
            "verification_status", evidence.get("verification_status", "not_independently_verified")
        )
        evidence["last_rollback"] = event
        evidence.setdefault("rollback_events", []).append(event)
        for slide in evidence["slides"]:
            slide.setdefault("changes", []).append(
                {
                    "edit_round": f"rollback_{previous_version}_to_{to_version}",
                    "deck_version": to_version,
                    "pptx_sha256": target_hash,
                    "changed_at": event["created_at"],
                    "op": "rollback",
                    "reason": f"Restored {to_version} from {previous_version}",
                    "evidence_ref": None,
                    "slide_number": slide["slide_number"],
                    "powerpoint_slide_id": slide["powerpoint_slide_id"],
                }
            )
        event["evidence_map_origin"] = evidence_origin
        event["evidence_map_json"] = str(evidence_json_path)
        event["evidence_map_md"] = str(evidence_md_path)

        ledger["current_version"] = to_version
        ledger.setdefault("events", []).append(event)
        ledger.setdefault("rollback_events", []).append(event)
        ledger["last_rollback"] = event
        rollback_path = work_dir / "rollback_manifest.json"
        manifest = _rollback_manifest(ledger, work_dir, out_pptx)

        staged_out = files_dir / "restored.pptx"
        shutil.copy2(target, staged_out)
        staged_diff_json = _stage_json(files_dir, "rollback_diff.json", diff_report)
        staged_diff_md = files_dir / "rollback_diff.md"
        write_diff_markdown(diff_report, staged_diff_md)
        staged_evidence_json = _stage_json(files_dir, "evidence_map.json", evidence)
        staged_evidence_md = files_dir / "evidence_map.md"
        write_evidence_markdown(evidence, staged_evidence_md)
        staged_ledger = _stage_json(files_dir, "version_ledger.json", ledger)
        staged_manifest = _stage_json(files_dir, "rollback_manifest.json", manifest)
        pairs = [
            (staged_diff_json, diff_json_path),
            (staged_diff_md, diff_md_path),
            (staged_evidence_json, evidence_json_path),
            (staged_evidence_md, evidence_md_path),
            (staged_ledger, ledger_path),
            (staged_manifest, rollback_path),
            (staged_out, out_pptx),
        ]
        _commit_files(pairs, staging / "backups")

    print(
        json.dumps(
            {
                "status": "ok",
                "action": "rollback",
                "restored_version": to_version,
                "parent_version": previous_version,
                "source_snapshot": str(target),
                "out_pptx": str(out_pptx),
                "pptx_sha256": target_hash,
                "version_ledger": str(ledger_path),
                "rollback_manifest": str(rollback_path),
                "rollback_diff_json": str(diff_json_path),
                "rollback_diff_md": str(diff_md_path),
                "evidence_map_json": str(evidence_json_path),
                "evidence_map_md": str(evidence_md_path),
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


class JsonArgumentParser(argparse.ArgumentParser):
    def error(self, message: str) -> None:
        print(json.dumps({"status": "error", "error_code": "CLI_USAGE_ERROR", "error": message}, ensure_ascii=False))
        raise SystemExit(2)


def _build_parser() -> argparse.ArgumentParser:
    parser = JsonArgumentParser(description="Transactional surgical PPTX editor with OPC invariance and rollback.")
    parser.add_argument("--in-pptx", default=None, help="Input .pptx file to edit.")
    parser.add_argument("--ops", default=None, help="Path to edit_ops.json.")
    parser.add_argument("--out-pptx", required=True, help="Output .pptx file path.")
    parser.add_argument("--work-dir", default="/app/work", help="Work directory for versions and audit files.")
    parser.add_argument("--rollback", action="store_true", help="Rollback to a saved snapshot version.")
    parser.add_argument("--to-version", default="v1", help="Target version label for --rollback (e.g., v1).")
    return parser


def main() -> int:
    args = _build_parser().parse_args()
    try:
        work_dir = Path(args.work_dir)
        if args.rollback:
            return _handle_rollback(work_dir, work_dir / "versions", args.to_version, Path(args.out_pptx))
        if not args.in_pptx or not args.ops:
            print(
                json.dumps(
                    {"status": "error", "error": "--in-pptx and --ops are required unless --rollback is set"}
                )
            )
            return 2
        return _run_edit(args)
    except LocalEditCollateral as exc:
        print(
            json.dumps(
                {
                    "status": "blocked",
                    "error_code": "LOCAL_EDIT_COLLATERAL",
                    "error": (
                        "LOCAL_EDIT_COLLATERAL: master/layout/theme/notesMaster or untouched-slide "
                        "OPC invariance failed; delivery and version ledger were not changed"
                    ),
                    "invariance_checks": exc.diff_report["invariance_checks"],
                    "slide_diffs": exc.diff_report["slide_diffs"],
                },
                ensure_ascii=False,
                indent=2,
            )
        )
        return 4
    except ValueError as exc:
        print(
            json.dumps(
                {"status": "blocked", "error_code": "EDIT_VALIDATION_BLOCKED", "error": str(exc)},
                ensure_ascii=False,
                indent=2,
            )
        )
        return 3
    except Exception as exc:
        print(
            json.dumps(
                {
                    "status": "error",
                    "error_code": "CONTROLLED_EDIT_FAILURE",
                    "error": f"{type(exc).__name__}: {exc}",
                },
                ensure_ascii=False,
                indent=2,
            )
        )
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
