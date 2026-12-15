#!/usr/bin/env python3
"""
Stage 3b: Surgical Local Editor, Invariance Guard, Diff Generator & Rollback Manager.

Applies targeted edit_ops.json operations to an existing .pptx deck while:
  1. Preserving Slide Master, theme, layouts, footers, and run-level formatting.
  2. Snapshotting the pre-edit and post-edit decks into <versions-dir>/v{N}.pptx.
  3. Verifying ZERO COLLATERAL DAMAGE via canonicalized OpenXML SHA-256 hashes
     of all slideMasters and all non-target slides.
  4. Producing machine-readable (diff_*.json) and human-readable (diff_*.md)
     slide-by-slide diffs plus a deterministic rollback_manifest.json.
  5. Supporting one-command rollback via --rollback --to-version v{N}.
"""

from __future__ import annotations

import argparse
import difflib
import hashlib
import json
import re
import shutil
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

from lxml import etree
from pptx import Presentation
from pptx.util import Inches, Pt


def canonical_xml_hash(element: Any) -> str:
    return hashlib.sha256(etree.tostring(element, method="c14n2")).hexdigest()


def iter_shapes_recursive(shapes: Any) -> List[Any]:
    out: List[Any] = []
    for sh in shapes:
        if hasattr(sh, "shapes") and str(getattr(sh, "shape_type", "")).endswith("GROUP (6)"):
            out.extend(iter_shapes_recursive(sh.shapes))
        else:
            out.append(sh)
    return out


def snapshot_deck_state(prs: Presentation) -> Dict[str, Any]:
    masters = [canonical_xml_hash(m.element) for m in prs.slide_masters]
    slides: List[Dict[str, Any]] = []
    for idx, slide in enumerate(prs.slides, start=1):
        shapes_text: Dict[str, str] = {}
        for sh in iter_shapes_recursive(slide.shapes):
            if sh.has_text_frame:
                shapes_text[f"{sh.shape_id}:{sh.name}"] = sh.text_frame.text
            elif sh.has_table:
                rows = [[cell.text for cell in row.cells] for row in sh.table.rows]
                shapes_text[f"{sh.shape_id}:{sh.name}:table"] = json.dumps(rows, ensure_ascii=False)
        notes = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes = slide.notes_slide.notes_text_frame.text
        slides.append(
            {
                "slide_index": idx,
                "slide_id": slide.slide_id,
                "xml_sha256": canonical_xml_hash(slide.element),
                "title": slide.shapes.title.text.strip() if slide.shapes.title else "",
                "shapes_text": shapes_text,
                "notes": notes,
            }
        )
    return {"master_hashes": masters, "slides": slides}


def find_target_shape(slide: Any, op: Dict[str, Any]) -> Any:
    shape_id = op.get("shape_id")
    shape_name = op.get("shape_name")
    ph_idx = op.get("placeholder_idx")
    match_text = op.get("match_text")
    all_shapes = iter_shapes_recursive(slide.shapes)

    if shape_id is not None:
        for sh in all_shapes:
            if sh.shape_id == int(shape_id):
                return sh
    if ph_idx is not None:
        for sh in all_shapes:
            if sh.is_placeholder:
                try:
                    if sh.placeholder_format.idx == int(ph_idx):
                        return sh
                except Exception:
                    pass
    if shape_name:
        for sh in all_shapes:
            if sh.name == shape_name:
                return sh
        lower_target = shape_name.lower()
        for sh in all_shapes:
            if lower_target in sh.name.lower():
                return sh
    if match_text:
        needle = str(match_text)
        for sh in all_shapes:
            if sh.has_text_frame and needle in sh.text_frame.text:
                return sh
    return None


def capture_run_style(text_frame: Any) -> Dict[str, Any]:
    style: Dict[str, Any] = {}
    for p in text_frame.paragraphs:
        if p.runs:
            r = p.runs[0]
            style["name"] = r.font.name
            style["size"] = r.font.size
            style["bold"] = r.font.bold
            style["italic"] = r.font.italic
            try:
                if r.font.color and r.font.color.type is not None:
                    style["rgb"] = r.font.color.rgb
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


def replace_substring_in_place(text_frame: Any, old_sub: str, new_sub: str, preserve_style: bool = True) -> None:
    for p in text_frame.paragraphs:
        for r in p.runs:
            if old_sub in r.text:
                r.text = r.text.replace(old_sub, new_sub, 1)
                return
    for p in text_frame.paragraphs:
        if old_sub in p.text:
            new_p_text = p.text.replace(old_sub, new_sub, 1)
            if p.runs:
                p.runs[0].text = new_p_text
                for extra in p.runs[1:]:
                    extra.text = ""
            else:
                p.text = new_p_text
            return
    full_after = text_frame.text.replace(old_sub, new_sub, 1)
    set_text_preserving_style(text_frame, full_after, preserve_style=preserve_style)


def set_text_preserving_style(text_frame: Any, new_text: str, preserve_style: bool = True) -> None:
    style = capture_run_style(text_frame) if preserve_style else {}
    lines = new_text.split("\n")
    text_frame.clear()
    text_frame.word_wrap = True
    for i, line in enumerate(lines):
        p = text_frame.paragraphs[0] if i == 0 else text_frame.add_paragraph()
        r = p.add_run()
        r.text = line
        if preserve_style:
            apply_run_style(r, style)


def set_bullets_preserving_style(text_frame: Any, bullets: List[Any], preserve_style: bool = True) -> None:
    style = capture_run_style(text_frame) if preserve_style else {}
    text_frame.clear()
    text_frame.word_wrap = True
    for i, item in enumerate(bullets):
        p = text_frame.paragraphs[0] if i == 0 else text_frame.add_paragraph()
        if isinstance(item, dict):
            text = str(item.get("text", ""))
            p.level = int(item.get("level", 0))
        else:
            text = str(item)
            p.level = 0
        r = p.add_run()
        r.text = text
        if preserve_style:
            apply_run_style(r, style)


def fit_image_in_box(img_path: Path, left: int, top: int, width: int, height: int) -> Tuple[int, int, int, int]:
    w_px, h_px = 1600, 900
    try:
        from PIL import Image  # type: ignore

        with Image.open(img_path) as im:
            w_px, h_px = im.size
    except Exception:
        pass
    if w_px <= 0 or h_px <= 0 or height <= 0:
        return left, top, width, height
    img_r = w_px / float(h_px)
    box_r = width / float(height)
    if img_r >= box_r:
        fw = width
        fh = int(width / img_r)
    else:
        fh = height
        fw = int(height * img_r)
    return left + (width - fw) // 2, top + (height - fh) // 2, fw, fh


PROTECTED_TOKEN_RE = re.compile(
    r"(?:"
    r"(?:Fig(?:ure)?\.?|Table|Tab\.?|Eq(?:uation)?\.?|图|表|式)\s*\d+[A-Za-z]?"
    r"|\b\d+(?:\.\d+)?%"
    r"|\b\d+\.\d+\b"
    r")",
    re.IGNORECASE,
)


def extract_protected_tokens(text: str) -> List[str]:
    """Extract scientific decimals, percentages, and Fig/Table/Eq citations."""
    return sorted({re.sub(r"\s+", " ", m.group(0).strip()) for m in PROTECTED_TOKEN_RE.finditer(text or "")})


def enforce_protected_tokens(
    op_index: int,
    op_type: str,
    before_text: str,
    after_text: str,
    op: Dict[str, Any],
    default_guard: bool,
) -> Dict[str, Any]:
    guard_enabled = bool(op.get("enforce_protected_tokens", default_guard))
    before_toks = set(extract_protected_tokens(before_text))
    after_toks = set(extract_protected_tokens(after_text))
    removed = sorted(before_toks - after_toks)
    added = sorted(after_toks - before_toks)
    changed = bool(removed or added)

    allow_fact_change = bool(op.get("allow_fact_change", False))
    evidence_ref = (op.get("evidence_ref") or "").strip()

    # Zero-friction rule: allow if allow_fact_change OR explicit evidence_ref is supplied;
    # block only ungrounded silent mutation of decimals/percentages/Fig/Table citations!
    if guard_enabled and changed and not (allow_fact_change or evidence_ref):
        raise ValueError(
            f"PROTECTED_TOKEN_BLOCKED (Op #{op_index} {op_type}): "
            f"Unreferenced edit altered protected scientific tokens (removed={removed}, added={added}). "
            f"Preserve exact decimals/citations or provide evidence_ref."
        )

    return {
        "guard_enabled": guard_enabled,
        "tokens_changed": changed,
        "removed_tokens": removed,
        "added_tokens": added,
        "authorized_fact_change": bool(changed and (allow_fact_change or evidence_ref)),
    }


def apply_operations(
    prs: Presentation,
    ops: List[Dict[str, Any]],
    ops_dir: Path,
    default_protected_guard: bool = True,
) -> Tuple[List[Dict[str, Any]], Set[int], bool]:
    applied_log: List[Dict[str, Any]] = []
    touched_slide_ids: Set[int] = set()
    structural_slide_change = False

    for idx, op in enumerate(ops, start=1):
        op_type = op.get("op", "")
        reason = op.get("reason", "")
        ev_ref = op.get("evidence_ref")
        preserve = bool(op.get("preserve_run_style", True))

        if op_type == "reorder_slides":
            new_order = op.get("new_order") or []
            sld_id_lst = prs.slides._sldIdLst
            current = list(sld_id_lst)
            if sorted(new_order) != list(range(1, len(current) + 1)):
                raise ValueError(f"Op #{idx} reorder_slides invalid permutation: {new_order} for {len(current)} slides")
            reordered = [current[i - 1] for i in new_order]
            for el in current:
                sld_id_lst.remove(el)
            for el in reordered:
                sld_id_lst.append(el)
            structural_slide_change = True
            applied_log.append({"op_index": idx, "op": op_type, "new_order": new_order, "reason": reason, "evidence_ref": ev_ref})
            continue

        if op_type == "delete_slide":
            s_idx = int(op["slide_index"])
            if s_idx < 1 or s_idx > len(prs.slides):
                raise ValueError(f"Op #{idx} delete_slide invalid slide_index {s_idx}")
            sld_id_lst = prs.slides._sldIdLst
            el = sld_id_lst[s_idx - 1]
            prs.part.drop_rel(el.rId)
            sld_id_lst.remove(el)
            structural_slide_change = True
            applied_log.append({"op_index": idx, "op": op_type, "slide_index": s_idx, "reason": reason, "evidence_ref": ev_ref})
            continue

        if op_type == "insert_slide_from_layout":
            lay_idx = int(op.get("layout_idx", 1 if len(prs.slide_layouts) > 1 else 0))
            lay = prs.slide_layouts[lay_idx]
            new_slide = prs.slides.add_slide(lay)
            slide_spec = op.get("slide_spec") or {}
            if slide_spec.get("title") and new_slide.shapes.title is not None:
                new_slide.shapes.title.text = str(slide_spec["title"])
            if slide_spec.get("bullets"):
                for ph in new_slide.placeholders:
                    if new_slide.shapes.title is not None and ph.shape_id == new_slide.shapes.title.shape_id:
                        continue
                    if ph.has_text_frame:
                        set_bullets_preserving_style(ph.text_frame, slide_spec["bullets"], preserve_style=False)
                        break
            if slide_spec.get("speaker_notes"):
                new_slide.notes_slide.notes_text_frame.text = str(slide_spec["speaker_notes"])
            insert_at = op.get("insert_at")
            if isinstance(insert_at, int) and 1 <= insert_at < len(prs.slides):
                sld_id_lst = prs.slides._sldIdLst
                last_el = sld_id_lst[-1]
                sld_id_lst.remove(last_el)
                sld_id_lst.insert(insert_at - 1, last_el)
            touched_slide_ids.add(new_slide.slide_id)
            structural_slide_change = True
            applied_log.append(
                {
                    "op_index": idx,
                    "op": op_type,
                    "layout_idx": lay_idx,
                    "insert_at": insert_at or len(prs.slides),
                    "reason": reason,
                    "evidence_ref": ev_ref,
                }
            )
            continue

        # Single-slide operations
        s_idx = int(op["slide_index"])
        if s_idx < 1 or s_idx > len(prs.slides):
            raise ValueError(f"Op #{idx} {op_type} invalid slide_index {s_idx} (deck has {len(prs.slides)} slides)")
        slide = prs.slides[s_idx - 1]
        touched_slide_ids.add(slide.slide_id)

        token_audit: Optional[Dict[str, Any]] = None

        if op_type == "update_title":
            if slide.shapes.title is None:
                raise ValueError(f"Op #{idx} slide {s_idx} has no title placeholder")
            old_t = slide.shapes.title.text_frame.text
            new_t = str(op.get("new_text", ""))
            token_audit = enforce_protected_tokens(idx, op_type, old_t, new_t, op, default_protected_guard)
            set_text_preserving_style(slide.shapes.title.text_frame, new_t, preserve_style=preserve)
        elif op_type == "replace_shape_text":
            sh = find_target_shape(slide, op)
            if sh is None or not sh.has_text_frame:
                raise ValueError(f"Op #{idx} target text shape not found on slide {s_idx}")
            old_t = sh.text_frame.text
            new_t = str(op.get("new_text", ""))
            token_audit = enforce_protected_tokens(idx, op_type, old_t, new_t, op, default_protected_guard)
            set_text_preserving_style(sh.text_frame, new_t, preserve_style=preserve)
        elif op_type == "replace_substring":
            old_sub = str(op.get("old_text") or op.get("old_substring") or op.get("old") or "")
            new_sub_val = op.get("new_text")
            if new_sub_val is None:
                new_sub_val = op.get("new_substring")
            if new_sub_val is None:
                new_sub_val = op.get("new")
            new_sub = str(new_sub_val or "")
            if not old_sub:
                raise ValueError(f"Op #{idx} replace_substring requires non-empty old_text")
            sh = find_target_shape(slide, op)
            if sh is None and old_sub:
                sh = find_target_shape(slide, {"match_text": old_sub})
            if sh is None or not sh.has_text_frame:
                raise ValueError(f"Op #{idx} target text shape not found on slide {s_idx}")
            full_before = sh.text_frame.text
            if old_sub not in full_before:
                raise ValueError(
                    f"Op #{idx} replace_substring exact match failed on slide {s_idx} shape '{sh.name}': "
                    f"old_text {old_sub!r} not found."
                )
            full_after = full_before.replace(old_sub, new_sub, 1)
            token_audit = enforce_protected_tokens(idx, op_type, full_before, full_after, op, default_protected_guard)
            replace_substring_in_place(sh.text_frame, old_sub, new_sub, preserve_style=preserve)
        elif op_type == "replace_bullets":
            sh = find_target_shape(slide, op)
            if sh is None:
                # Fallback to first non-title text placeholder
                for cand in slide.placeholders:
                    if slide.shapes.title is not None and cand.shape_id == slide.shapes.title.shape_id:
                        continue
                    if cand.has_text_frame:
                        sh = cand
                        break
            if sh is None or not sh.has_text_frame:
                raise ValueError(f"Op #{idx} target bullet shape not found on slide {s_idx}")
            old_t = sh.text_frame.text
            bullets = op.get("bullets") or []
            new_t = "\n".join(str(b["text"] if isinstance(b, dict) else b) for b in bullets)
            token_audit = enforce_protected_tokens(idx, op_type, old_t, new_t, op, default_protected_guard)
            set_bullets_preserving_style(sh.text_frame, bullets, preserve_style=preserve)
        elif op_type == "move_resize_shape":
            sh = find_target_shape(slide, op)
            if sh is None:
                raise ValueError(f"Op #{idx} target shape not found on slide {s_idx}")
            cur_l = sh.left / 914400.0
            cur_t = sh.top / 914400.0
            cur_w = sh.width / 914400.0
            cur_h = sh.height / 914400.0
            new_l = float(op["left_in"]) if op.get("left_in") is not None else cur_l + float(op.get("dx_in", 0.0))
            new_t = float(op["top_in"]) if op.get("top_in") is not None else cur_t + float(op.get("dy_in", 0.0))
            new_w = float(op["width_in"]) if op.get("width_in") is not None else cur_w + float(op.get("dw_in", 0.0))
            new_h = float(op["height_in"]) if op.get("height_in") is not None else cur_h + float(op.get("dh_in", 0.0))
            sw = prs.slide_width / 914400.0
            sh_h = prs.slide_height / 914400.0
            if new_w <= 0.1 or new_h <= 0.1 or new_l < 0.0 or new_t < 0.0 or (new_l + new_w) > sw + 0.02 or (new_t + new_h) > sh_h + 0.02:
                raise ValueError(
                    f"Op #{idx} move_resize_shape target bounds ({new_l:.2f},{new_t:.2f},{new_w:.2f},{new_h:.2f}) "
                    f"exceed slide ({sw:.2f}x{sh_h:.2f})."
                )
            sh.left = Inches(new_l)
            sh.top = Inches(new_t)
            sh.width = Inches(new_w)
            sh.height = Inches(new_h)
        elif op_type == "update_notes":
            slide.notes_slide.notes_text_frame.text = str(op.get("new_text", ""))
        elif op_type == "update_table_cell":
            sh = find_target_shape(slide, op)
            if sh is None:
                for cand in slide.shapes:
                    if cand.has_table:
                        sh = cand
                        break
            if sh is None or not sh.has_table:
                raise ValueError(f"Op #{idx} table not found on slide {s_idx}")
            r_idx, c_idx = int(op["row"]), int(op["col"])
            cell = sh.table.cell(r_idx, c_idx)
            old_t = cell.text_frame.text
            new_t = str(op.get("new_text", ""))
            token_audit = enforce_protected_tokens(idx, op_type, old_t, new_t, op, default_protected_guard)
            set_text_preserving_style(cell.text_frame, new_t, preserve_style=preserve)
        elif op_type in ("replace_image", "insert_image"):
            raw_img = Path(str(op["image_path"]))
            if not raw_img.is_absolute() and not raw_img.exists():
                alt = ops_dir / raw_img
                if alt.exists():
                    raw_img = alt
            if not raw_img.exists():
                raise ValueError(f"Op #{idx} image file not found: {raw_img}")
            if op_type == "replace_image":
                sh = find_target_shape(slide, op)
                if sh is None:
                    raise ValueError(f"Op #{idx} target image shape not found on slide {s_idx}")
                box = (sh.left, sh.top, sh.width, sh.height)
                sp = sh._element
                sp.getparent().remove(sp)
            else:
                b = op.get("box_inches") or [6.5, 1.5, 6.0, 4.5]
                box = (Inches(b[0]), Inches(b[1]), Inches(b[2]), Inches(b[3]))
            l, t, w, h = fit_image_in_box(raw_img, *box)
            slide.shapes.add_picture(str(raw_img), l, t, width=w, height=h)
            if op.get("caption"):
                cap_h = Inches(0.36)
                cap_top = min(t + h + Inches(0.03), prs.slide_height - cap_h - Inches(0.06))
                cap_tb = slide.shapes.add_textbox(box[0], cap_top, box[2], cap_h)
                cap_tb.text_frame.word_wrap = True
                p = cap_tb.text_frame.paragraphs[0]
                p.text = str(op["caption"])
                p.font.size = Pt(10)
                p.font.italic = True
        else:
            raise ValueError(f"Op #{idx} unsupported op: {op_type}")

        applied_log.append(
            {
                "op_index": idx,
                "op": op_type,
                "slide_index": s_idx,
                "reason": reason,
                "evidence_ref": ev_ref,
                "protected_token_audit": token_audit,
            }
        )

    return applied_log, touched_slide_ids, structural_slide_change


def compute_diff_report(
    before: Dict[str, Any],
    after: Dict[str, Any],
    touched_slide_ids: Set[int],
    structural_change: bool,
    edit_round: str,
    rationale: str,
    applied_ops: List[Dict[str, Any]],
) -> Dict[str, Any]:
    master_preserved = before["master_hashes"] == after["master_hashes"]
    before_by_id = {s["slide_id"]: s for s in before["slides"]}
    after_by_id = {s["slide_id"]: s for s in after["slides"]}

    collateral_violations: List[Dict[str, Any]] = []
    slide_diffs: List[Dict[str, Any]] = []

    for sid, b_slide in before_by_id.items():
        a_slide = after_by_id.get(sid)
        if a_slide is None:
            slide_diffs.append(
                {
                    "slide_id": sid,
                    "before_index": b_slide["slide_index"],
                    "after_index": None,
                    "status": "deleted",
                    "before_title": b_slide["title"],
                }
            )
            continue

        xml_changed = b_slide["xml_sha256"] != a_slide["xml_sha256"]
        notes_changed = b_slide["notes"] != a_slide["notes"]
        if (xml_changed or notes_changed) and (sid not in touched_slide_ids):
            collateral_violations.append(
                {
                    "slide_id": sid,
                    "slide_index": a_slide["slide_index"],
                    "issue": "Untouched slide modified unexpectedly",
                }
            )

        if xml_changed or notes_changed or (b_slide["slide_index"] != a_slide["slide_index"]):
            text_changes: List[Dict[str, Any]] = []
            all_keys = sorted(set(b_slide["shapes_text"].keys()) | set(a_slide["shapes_text"].keys()))
            for k in all_keys:
                old_t = b_slide["shapes_text"].get(k, "")
                new_t = a_slide["shapes_text"].get(k, "")
                if old_t != new_t:
                    udiff = list(
                        difflib.unified_diff(
                            old_t.splitlines(),
                            new_t.splitlines(),
                            fromfile="before",
                            tofile="after",
                            lineterm="",
                        )
                    )
                    text_changes.append({"shape": k, "unified_diff": udiff})
            notes_diff = (
                list(
                    difflib.unified_diff(
                        b_slide["notes"].splitlines(),
                        a_slide["notes"].splitlines(),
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
                    "slide_id": sid,
                    "before_index": b_slide["slide_index"],
                    "after_index": a_slide["slide_index"],
                    "status": "modified" if (xml_changed or notes_changed) else "reordered_only",
                    "xml_changed": xml_changed,
                    "notes_changed": notes_changed,
                    "text_changes": text_changes,
                    "notes_diff": notes_diff,
                }
            )

    for sid, a_slide in after_by_id.items():
        if sid not in before_by_id:
            slide_diffs.append(
                {
                    "slide_id": sid,
                    "before_index": None,
                    "after_index": a_slide["slide_index"],
                    "status": "inserted",
                    "after_title": a_slide["title"],
                }
            )

    return {
        "generated_at": datetime.now(timezone.utc).isoformat(),
        "edit_round": edit_round,
        "rationale": rationale,
        "slide_count_before": len(before["slides"]),
        "slide_count_after": len(after["slides"]),
        "structural_slide_change": structural_change,
        "invariance_checks": {
            "master_xml_preserved": master_preserved,
            "untouched_slides_preserved": len(collateral_violations) == 0,
            "collateral_violations": collateral_violations,
        },
        "applied_operations": applied_ops,
        "slide_diffs": slide_diffs,
    }


def write_diff_markdown(diff_report: Dict[str, Any], md_path: Path) -> None:
    inv = diff_report["invariance_checks"]
    lines = [
        f"# Slide-by-Slide Edit Diff: `{diff_report['edit_round']}`",
        "",
        f"- **Rationale**: {diff_report['rationale']}",
        f"- **Slides**: {diff_report['slide_count_before']} -> {diff_report['slide_count_after']}",
        f"- **Master XML Preserved**: `{inv['master_xml_preserved']}`",
        f"- **Untouched Slides Preserved**: `{inv['untouched_slides_preserved']}`",
        "",
        "## Applied Operations",
    ]
    for op in diff_report["applied_operations"]:
        lines.append(
            f"- Op #{op['op_index']} `{op['op']}` (slide={op.get('slide_index', 'multi')}): {op['reason']}"
            + (f" [ref: `{op['evidence_ref']}`]" if op.get("evidence_ref") else "")
        )
    lines.append("")
    lines.append("## Slide-Level Changes")
    for sd in diff_report["slide_diffs"]:
        lines.append(
            f"### Slide {sd.get('before_index')} -> {sd.get('after_index')} (`{sd['status']}`)"
        )
        for tc in sd.get("text_changes", []):
            lines.append(f"- Shape `{tc['shape']}`:")
            lines.append("```diff")
            lines.extend(tc["unified_diff"])
            lines.append("```")
        if sd.get("notes_diff"):
            lines.append("- Speaker Notes:")
            lines.append("```diff")
            lines.extend(sd["notes_diff"])
            lines.append("```")
    md_path.write_text("\n".join(lines), encoding="utf-8")


def handle_rollback(versions_dir: Path, to_version: str, out_pptx: Path) -> int:
    target = versions_dir / f"{to_version}.pptx"
    if not target.exists():
        print(json.dumps({"status": "error", "error": f"Version snapshot not found: {target}"}))
        return 2
    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(target, out_pptx)
    print(
        json.dumps(
            {
                "status": "ok",
                "action": "rollback",
                "restored_version": to_version,
                "source_snapshot": str(target),
                "out_pptx": str(out_pptx),
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="Surgical local PPTX editor with invariance guard, diff, and rollback.")
    parser.add_argument("--in-pptx", default=None, help="Input .pptx file to edit.")
    parser.add_argument("--ops", default=None, help="Path to edit_ops.json.")
    parser.add_argument("--out-pptx", required=True, help="Output .pptx file path.")
    parser.add_argument("--work-dir", default="/app/work", help="Work directory containing versions/ and version_ledger.json.")
    parser.add_argument("--rollback", action="store_true", help="Rollback to a saved snapshot version.")
    parser.add_argument("--to-version", default="v1", help="Target version label for --rollback (e.g., v1).")
    args = parser.parse_args()

    work_dir = Path(args.work_dir)
    versions_dir = work_dir / "versions"
    versions_dir.mkdir(parents=True, exist_ok=True)

    if args.rollback:
        return handle_rollback(versions_dir, args.to_version, Path(args.out_pptx))

    if not args.in_pptx or not args.ops:
        print(json.dumps({"status": "error", "error": "--in-pptx and --ops are required unless --rollback is set"}))
        return 2

    in_pptx = Path(args.in_pptx)
    ops_path = Path(args.ops)
    out_pptx = Path(args.out_pptx)

    ops_doc = json.loads(ops_path.read_text(encoding="utf-8-sig"))
    edit_round = str(ops_doc.get("edit_round", "edit_round"))
    rationale = str(ops_doc.get("rationale", ""))
    ops = ops_doc.get("operations", [])
    if not ops:
        print(json.dumps({"status": "error", "error": "edit_ops.json has no operations"}))
        return 2

    ledger_path = work_dir / "version_ledger.json"
    if ledger_path.exists():
        ledger = json.loads(ledger_path.read_text(encoding="utf-8"))
    else:
        v0_snap = versions_dir / "v0_input.pptx"
        shutil.copy2(in_pptx, v0_snap)
        ledger = {
            "case_id": "",
            "current_version": "v0_input",
            "versions": [
                {
                    "version": "v0_input",
                    "created_at": datetime.now(timezone.utc).isoformat(),
                    "snapshot_path": str(v0_snap),
                    "output_path": str(in_pptx),
                    "action": "baseline_input_deck",
                }
            ],
        }

    next_ver_num = len(ledger["versions"])
    next_version = f"v{next_ver_num + 1}" if ledger["versions"][0]["version"] == "v1" else f"v{next_ver_num}"

    default_guard = bool(ops_doc.get("enforce_protected_tokens", True))
    prs = Presentation(str(in_pptx))
    before_state = snapshot_deck_state(prs)
    try:
        applied_ops, touched_ids, structural_change = apply_operations(
            prs, ops, ops_dir=ops_path.parent, default_protected_guard=default_guard
        )
    except ValueError as exc:
        print(json.dumps({"status": "blocked", "error": str(exc)}, ensure_ascii=False, indent=2))
        return 3

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))

    # Reload from disk to verify persisted OpenXML state
    prs_after = Presentation(str(out_pptx))
    after_state = snapshot_deck_state(prs_after)
    diff_report = compute_diff_report(
        before_state,
        after_state,
        touched_ids,
        structural_change,
        edit_round,
        rationale,
        applied_ops,
    )

    snap_path = versions_dir / f"{next_version}.pptx"
    shutil.copy2(out_pptx, snap_path)

    diff_json_path = work_dir / f"diff_{edit_round}.json"
    diff_md_path = work_dir / f"diff_{edit_round}.md"
    diff_json_path.write_text(json.dumps(diff_report, ensure_ascii=False, indent=2), encoding="utf-8")
    write_diff_markdown(diff_report, diff_md_path)

    prev_ver = ledger["current_version"]
    ledger["current_version"] = next_version
    ledger["versions"].append(
        {
            "version": next_version,
            "parent_version": prev_ver,
            "created_at": datetime.now(timezone.utc).isoformat(),
            "snapshot_path": str(snap_path),
            "output_path": str(out_pptx),
            "edit_round": edit_round,
            "rationale": rationale,
            "diff_json": str(diff_json_path),
            "diff_md": str(diff_md_path),
            "master_xml_preserved": diff_report["invariance_checks"]["master_xml_preserved"],
            "untouched_slides_preserved": diff_report["invariance_checks"]["untouched_slides_preserved"],
        }
    )
    ledger_path.write_text(json.dumps(ledger, ensure_ascii=False, indent=2), encoding="utf-8")

    # Sync or auto-bootstrap evidence_map.json & evidence_map.md so Mode B also has full audit provenance
    ev_path = work_dir / "evidence_map.json"
    ev_md_path = work_dir / "evidence_map.md"
    try:
        ops_by_slide: Dict[int, List[Dict[str, Any]]] = {}
        for aop in applied_ops:
            si = aop.get("slide_index")
            if isinstance(si, int):
                ops_by_slide.setdefault(si, []).append(aop)

        if ev_path.exists():
            ev_doc = json.loads(ev_path.read_text(encoding="utf-8-sig"))
            ev_doc["deck_version"] = next_version
            ev_slides = ev_doc.get("slides", [])
            for idx_s, s_after in enumerate(after_state["slides"]):
                if idx_s < len(ev_slides):
                    ev_slides[idx_s]["slide_number"] = s_after["slide_index"]
                    if s_after["title"]:
                        ev_slides[idx_s]["title"] = s_after["title"]
                else:
                    ev_slides.append(
                        {
                            "slide_number": s_after["slide_index"],
                            "role": "edited_slide",
                            "title": s_after["title"],
                            "evidence_refs": [],
                            "uncertainties": [],
                        }
                    )
                for aop in ops_by_slide.get(s_after["slide_index"], []):
                    if aop.get("evidence_ref"):
                        ref_obj = {
                            "source_file": str(in_pptx.name),
                            "locator": str(aop["evidence_ref"]),
                            "claim_or_fact": str(aop.get("reason") or aop.get("op")),
                            "exact_values": [],
                        }
                        if ref_obj not in ev_slides[idx_s].setdefault("evidence_refs", []):
                            ev_slides[idx_s]["evidence_refs"].append(ref_obj)
            ev_doc["slides"] = ev_slides[: len(after_state["slides"])]
        else:
            ev_slides_new: List[Dict[str, Any]] = []
            for s_after in after_state["slides"]:
                refs: List[Dict[str, Any]] = [
                    {
                        "source_file": str(in_pptx.name),
                        "locator": f"starting_deck slide {s_after['slide_index']}",
                        "claim_or_fact": s_after["title"] or f"Slide {s_after['slide_index']} inherited from starting deck",
                        "exact_values": [],
                    }
                ]
                for aop in ops_by_slide.get(s_after["slide_index"], []):
                    if aop.get("evidence_ref"):
                        refs.append(
                            {
                                "source_file": str(in_pptx.name),
                                "locator": str(aop["evidence_ref"]),
                                "claim_or_fact": str(aop.get("reason") or aop.get("op")),
                                "exact_values": [],
                            }
                        )
                ev_slides_new.append(
                    {
                        "slide_number": s_after["slide_index"],
                        "role": "starting_deck_slide",
                        "title": s_after["title"],
                        "evidence_refs": refs,
                        "uncertainties": [],
                    }
                )
            ev_doc = {
                "case_id": ledger.get("case_id", ""),
                "deck_version": next_version,
                "generated_at": datetime.now(timezone.utc).isoformat(),
                "source_files": [str(in_pptx.name)],
                "slides": ev_slides_new,
            }
        ev_path.write_text(json.dumps(ev_doc, ensure_ascii=False, indent=2), encoding="utf-8")
        md_lines = [
            f"# Slide-Level Evidence Map ({ev_doc.get('deck_version', next_version)})",
            "",
            "| Slide | Title | Evidence Sources & Locators |",
            "|---:|---|---|",
        ]
        for es in ev_doc.get("slides", []):
            refs_txt = "; ".join(
                f"{r.get('source_file', '')} [{r.get('locator', '')}]" for r in es.get("evidence_refs", [])
            )
            title_safe = str(es.get("title", "")).replace("|", "/")
            md_lines.append(f"| {es.get('slide_number')} | {title_safe} | {refs_txt or 'N/A'} |")
        ev_md_path.write_text("\n".join(md_lines) + "\n", encoding="utf-8")
    except Exception:
        pass

    rollback_manifest = {
        "current_version": next_version,
        "available_versions": [
            {
                "version": v["version"],
                "snapshot_path": v["snapshot_path"],
                "rollback_command": f"python scripts/edit_deck.py --rollback --work-dir \"{work_dir}\" --to-version {v['version']} --out-pptx \"{out_pptx}\"",
            }
            for v in ledger["versions"]
        ],
    }
    rollback_path = work_dir / "rollback_manifest.json"
    rollback_path.write_text(json.dumps(rollback_manifest, ensure_ascii=False, indent=2), encoding="utf-8")

    print(
        json.dumps(
            {
                "status": "ok",
                "new_version": next_version,
                "out_pptx": str(out_pptx),
                "snapshot_path": str(snap_path),
                "diff_json": str(diff_json_path),
                "diff_md": str(diff_md_path),
                "rollback_manifest": str(rollback_path),
                "invariance_checks": diff_report["invariance_checks"],
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
