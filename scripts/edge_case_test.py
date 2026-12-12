#!/usr/bin/env python3
"""Adversarial edge-case tests for Mode B, strict contracts and source collisions.

All research content is synthetic and labelled EXAMPLE ONLY. Tests write only to
an isolated temporary directory and require LibreOffice plus pdftoppm for the
real Mode B rendering gate.
"""

from __future__ import annotations

import hashlib
import json
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any

from jsonschema import validate as jsonschema_validate
from pptx import Presentation


def run_step(cmd: list[str], allow_error: bool = False) -> dict[str, Any]:
    proc = subprocess.run(cmd, capture_output=True, text=True, check=False)
    try:
        payload = json.loads(proc.stdout)
    except Exception:
        payload = {"status": "unparseable", "stdout": proc.stdout, "stderr": proc.stderr}
    if proc.returncode and not allow_error:
        raise RuntimeError(f"Command failed ({proc.returncode}): {' '.join(cmd)}\n{json.dumps(payload, ensure_ascii=False)}")
    payload["_returncode"] = proc.returncode
    return payload


def sha256_file(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def create_starting_deck(input_dir: Path) -> Path:
    input_dir.mkdir(parents=True, exist_ok=True)
    path = input_dir / "starting_deck.pptx"
    prs = Presentation()  # Deliberately retain the real default 4:3 starting-deck geometry.
    cover = prs.slides.add_slide(prs.slide_layouts[0])
    cover.shapes.title.text = "Synthetic Starting Deck [EXAMPLE ONLY]"
    cover.placeholders[1].text = "Mode B baseline inventory"
    cover.notes_slide.notes_text_frame.text = "Introduce this explicitly synthetic starting deck."
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "Original Local Claim"
    slide.placeholders[1].text = "Alpha setup with 3 seeds and Fig. 1."
    slide.notes_slide.notes_text_frame.text = "Explain the Alpha setup and preserve all values."
    unchanged = prs.slides.add_slide(prs.slide_layouts[1])
    unchanged.shapes.title.text = "Unchanged Conclusion"
    unchanged.placeholders[1].text = "Keep this slide unchanged."
    unchanged.notes_slide.notes_text_frame.text = "This page is an untouched-slide invariance control."
    prs.save(str(path))
    (input_dir / "source.md").write_text(
        "# EXAMPLE ONLY\nAlpha setup with 3 seeds and Fig. 1.\n", encoding="utf-8"
    )
    (input_dir / "task.md").write_text("Edit the starting deck locally; preserve every other slide.", encoding="utf-8")
    return path


def strict_contract() -> dict[str, Any]:
    return {
        "type": "object",
        "additionalProperties": False,
        "required": [
            "case_id", "status", "pptx_path", "pdf_path", "png_paths",
            "evidence_mapping", "changes", "uncertainties", "qa_error_count", "slide_count",
        ],
        "properties": {
            "case_id": {"type": "string"},
            "status": {"type": "string", "enum": ["completed", "partial", "failed"]},
            "pptx_path": {"type": "string"},
            "pdf_path": {"type": "string"},
            "png_paths": {"type": "array", "items": {"type": "string"}, "minItems": 3},
            "evidence_mapping": {"type": "array", "minItems": 3},
            "changes": {"type": "array", "minItems": 1},
            "uncertainties": {"type": "array"},
            "qa_error_count": {"type": "integer", "maximum": 0},
            "slide_count": {"type": "integer", "minimum": 3, "maximum": 3},
        },
    }


def test_mode_b_and_strict_contract(root: Path, scripts: Path, py: str) -> dict[str, Any]:
    input_dir = root / "mode_b_input"
    work = root / "mode_b_work"
    output = root / "mode_b_output"
    starting = create_starting_deck(input_dir)
    case = {"case_id": "edge-mode-b-strict-contract", "output_contract": strict_contract()}
    (input_dir / "case.json").write_text(json.dumps(case, indent=2), encoding="utf-8")
    run_step([
        py, str(scripts / "inspect_workspace.py"), "--input-dir", str(input_dir),
        "--work-dir", str(work), "--output-dir", str(output),
        "--bootstrap-result", str(output / "result.json"),
    ])
    # This is the step missing from V4's documented Mode B recipe.
    output.mkdir(parents=True, exist_ok=True)
    presentation = output / "presentation.pptx"
    presentation.write_bytes(starting.read_bytes())
    baseline_hash = sha256_file(starting)

    ops = {
        "edit_round": "mode_b_local_edit",
        "rationale": "Change wording only; preserve scientific tokens and untouched pages.",
        "operations": [{
            "op": "replace_substring", "slide_index": 2, "match_text": "Alpha setup",
            "old_text": "Alpha setup", "new_text": "Alpha configuration",
            "reason": "Terminology clarification without a fact change.",
            "evidence_ref": "starting_deck.pptx slide 2; source.md EXAMPLE ONLY",
        }],
    }
    ops_path = work / "edit_ops.json"
    ops_path.write_text(json.dumps(ops, indent=2), encoding="utf-8")
    edited = run_step([
        py, str(scripts / "edit_deck.py"), "--in-pptx", str(presentation),
        "--ops", str(ops_path), "--out-pptx", str(presentation), "--work-dir", str(work),
    ])
    assert edited["invariance_checks"]["untouched_slides_preserved"] is True
    evidence_path = work / "evidence_map.json"
    evidence = json.loads(evidence_path.read_text(encoding="utf-8"))
    assert len(evidence["slides"]) == 3
    assert all(slide["evidence_refs"] for slide in evidence["slides"])
    assert evidence["verification_status"] == "not_independently_verified"
    assert evidence["pptx_sha256"] == sha256_file(presentation)

    before_blocked_hash = sha256_file(presentation)
    for probe_name, operation, expected_message in [
        ("missing_shape", {"op": "replace_shape_text", "slide_index": 2, "shape_id": 999999,
                           "new_text": "Must not be written", "reason": "Negative selector test"}, "TARGET"),
        ("integer_change", {"op": "replace_substring", "slide_index": 2, "match_text": "Alpha configuration",
                            "old_text": "3 seeds", "new_text": "5 seeds", "reason": "Unauthorized fact change"}, "PROTECTED_TOKEN_BLOCKED"),
    ]:
        probe = work / f"{probe_name}.json"
        probe.write_text(json.dumps({"edit_round": probe_name, "rationale": "negative test", "operations": [operation]}), encoding="utf-8")
        blocked = run_step([
            py, str(scripts / "edit_deck.py"), "--in-pptx", str(presentation), "--ops", str(probe),
            "--out-pptx", str(presentation), "--work-dir", str(work),
        ], allow_error=True)
        assert blocked["_returncode"] != 0, blocked
        assert expected_message in json.dumps(blocked), blocked
        assert sha256_file(presentation) == before_blocked_hash

    qa = run_step([
        py, str(scripts / "verify_deck.py"), "--pptx", str(presentation),
        "--out-dir", str(output / "qa"), "--target-slides", "3",
        "--evidence-map", str(evidence_path), "--source-dir", str(input_dir),
        "--deadline-seconds", "180",
    ])
    assert qa["render_status"] == "ok" and qa["pdf_page_count"] == qa["png_count"] == 3
    assert qa["error_count"] == 0, qa

    # Two independent archives: one remains the final audit, the other is mutated
    # by a rollback test to prove that rebased paths really work.
    for name in ("audit", "rollback_audit"):
        archived = run_step([
            py, str(scripts / "archive_audit.py"), "--work-dir", str(work),
            "--output-dir", str(output), "--audit-dir", str(output / name), "--pptx", str(presentation),
        ])
        assert archived["status"] == "ok"
    rollback_ledger = json.loads((output / "rollback_audit" / "version_ledger.json").read_text(encoding="utf-8"))
    baseline_version = rollback_ledger["versions"][0]["version"]
    restored = root / "restored_from_archived_audit.pptx"
    run_step([
        py, str(scripts / "edit_deck.py"), "--rollback", "--work-dir", str(output / "rollback_audit"),
        "--to-version", baseline_version, "--out-pptx", str(restored),
    ])
    assert sha256_file(restored) == baseline_hash
    restored_evidence = json.loads((output / "rollback_audit" / "evidence_map.json").read_text(encoding="utf-8"))
    assert restored_evidence["pptx_sha256"] == baseline_hash

    result_path = output / "result.json"
    assembled = run_step([
        py, str(scripts / "assemble_result.py"), "--case-json", str(input_dir / "case.json"),
        "--pptx", str(presentation), "--evidence-map", str(output / "audit" / "evidence_map.json"),
        "--qa-report", str(output / "qa" / "qa_report.json"),
        "--version-ledger", str(output / "audit" / "version_ledger.json"),
        "--intake-report", str(output / "audit" / "intake_report.json"), "--out", str(result_path),
    ])
    assert assembled["deliverable_status"] == "completed", assembled
    result = json.loads(result_path.read_text(encoding="utf-8"))
    jsonschema_validate(result, strict_contract())
    assert set(result) == set(strict_contract()["properties"])
    return {
        "mode_b_baseline_evidence_created": True,
        "mode_b_real_render_pages": qa["png_count"],
        "missing_shape_target_rejected": True,
        "unauthorized_integer_change_rejected": True,
        "archived_audit_rollback_byte_exact": True,
        "strict_additional_properties_false_valid": True,
        "strict_contract_status": assembled["deliverable_status"],
    }


def test_collision_safe_extraction(root: Path, scripts: Path, py: str) -> dict[str, Any]:
    source = root / "collision_input"
    source.mkdir(parents=True, exist_ok=True)
    (source / "论文.md").write_text("# EXAMPLE ONLY 论文\n精确值 1.2345。\n", encoding="utf-8")
    (source / "材料.md").write_text("# EXAMPLE ONLY 材料\n另一份材料，精确值 9.8765。\n", encoding="utf-8")
    rows = "Model,Value\n" + "".join(f"M{i},{i + 0.125}\n" for i in range(205))
    (source / "数据.csv").write_text(rows, encoding="utf-8")
    nested = source / "nested"
    nested.mkdir()
    (nested / "数据.csv").write_text(rows, encoding="utf-8")
    extracted = root / "collision_extracted"
    result = run_step([
        py, str(scripts / "extract_sources.py"), "--input-dir", str(source), "--out-dir", str(extracted),
    ])
    assert result["status"] == "ok", result
    manifest = json.loads((extracted / "source_manifest.json").read_text(encoding="utf-8"))
    text_outputs = [Path(record["text_file"]) for record in manifest["text_docs"]]
    table_outputs = [Path(record["output_csv"]) for record in manifest["tables"]]
    assert len(set(text_outputs)) == 2 and all(path.is_file() for path in text_outputs)
    assert len(set(table_outputs)) == 2 and all(path.is_file() for path in table_outputs)
    assert all(record["row_count"] == 205 and not record["truncated"] for record in manifest["tables"])
    assert any("1.2345" in path.read_text(encoding="utf-8") for path in text_outputs)
    assert any("9.8765" in path.read_text(encoding="utf-8") for path in text_outputs)
    return {
        "chinese_normalized_name_collision_prevented": True,
        "full_csv_rows_preserved_per_file": 205,
        "source_manifest_aliases_available": True,
    }


def main() -> int:
    scripts = Path(__file__).resolve().parent
    py = sys.executable
    with tempfile.TemporaryDirectory(prefix="academic_ppt_edge_tests_") as tmp:
        root = Path(tmp)
        summary = {
            "edge_test_status": "ALL_PASSED",
            "notice": "EXAMPLE ONLY synthetic adversarial tests; not official competition cases or scores.",
        }
        summary.update(test_mode_b_and_strict_contract(root, scripts, py))
        summary.update(test_collision_safe_extraction(root, scripts, py))
        print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
