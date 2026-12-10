#!/usr/bin/env python3
"""
Stage 5: Contract-Safe result.json Assembler & Deliverable Validator.

Reads /input/case.json (if present) to preserve case_id and EVERY required field
in output_contract, merges real verified artifact paths (.pptx, .pdf, .png,
evidence_map, version_ledger, diff reports, qa_report), and writes a validated
/app/output/result.json with honest status, sources, uncertainties, and changes.
"""

from __future__ import annotations

import argparse
import json
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional


def load_json_if_exists(path: Optional[Path]) -> Any:
    if path is None or not path.exists():
        return None
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return None


def file_exists_nonempty(path_str: Optional[str]) -> bool:
    if not path_str:
        return False
    p = Path(path_str)
    return p.exists() and p.is_file() and p.stat().st_size > 0


def build_contract_skeleton(output_contract: Any) -> Dict[str, Any]:
    """Preserve every field specified by case.json's output_contract without inventing schema replacements."""
    if not isinstance(output_contract, dict):
        return {}
    if "properties" in output_contract and isinstance(output_contract["properties"], dict):
        return {k: None for k in output_contract["properties"].keys()}
    if "required_fields" in output_contract and isinstance(output_contract["required_fields"], list):
        return {str(k): None for k in output_contract["required_fields"]}
    if "fields" in output_contract and isinstance(output_contract["fields"], dict):
        return {k: None for k in output_contract["fields"].keys()}
    schema_keywords = {
        "type", "properties", "required", "additionalProperties", "title", "description",
        "definitions", "$defs", "items", "enum", "oneOf", "anyOf", "allOf", "format",
        "default", "minimum", "maximum", "pattern",
    }
    return {
        k: None
        for k in output_contract.keys()
        if not str(k).startswith("$") and k not in schema_keywords
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Assemble contract-safe /app/output/result.json.")
    parser.add_argument("--case-json", default="/input/case.json", help="Path to original /input/case.json.")
    parser.add_argument("--case-id", default=None, help="Explicit case_id fallback if case.json is absent.")
    parser.add_argument("--pptx", required=True, help="Path to final delivered .pptx file.")
    parser.add_argument("--evidence-map", default=None, help="Path to evidence_map.json.")
    parser.add_argument("--qa-report", default=None, help="Path to qa_report.json.")
    parser.add_argument("--version-ledger", default=None, help="Path to version_ledger.json.")
    parser.add_argument("--intake-report", default=None, help="Path to intake_report.json for source SHA-256/size provenance.")
    parser.add_argument("--extra-fields", default=None, help="Optional JSON file with additional/override contract fields.")
    parser.add_argument("--out", default="/app/output/result.json", help="Output result.json path.")
    args = parser.parse_args()

    case_data = load_json_if_exists(Path(args.case_json)) or {}
    case_id = args.case_id or case_data.get("case_id") or case_data.get("id") or "unknown_case"
    output_contract = case_data.get("output_contract")

    ev_data = load_json_if_exists(Path(args.evidence_map)) if args.evidence_map else None
    qa_data = load_json_if_exists(Path(args.qa_report)) if args.qa_report else None
    ledger_data = load_json_if_exists(Path(args.version_ledger)) if args.version_ledger else None
    intake_data = load_json_if_exists(Path(args.intake_report)) if args.intake_report else None
    extra_data = load_json_if_exists(Path(args.extra_fields)) if args.extra_fields else {}

    pptx_ok = file_exists_nonempty(args.pptx)
    rendering = (qa_data or {}).get("rendering", {})
    pdf_path = rendering.get("pdf_path")
    png_paths = [p for p in rendering.get("png_paths", []) if file_exists_nonempty(p)]
    render_ok = rendering.get("render_status") == "ok" and file_exists_nonempty(pdf_path) and len(png_paths) > 0

    uncertainties: List[str] = []
    if ev_data:
        for s in ev_data.get("slides", []):
            for u in s.get("uncertainties", []):
                uncertainties.append(f"Slide {s.get('slide_number')}: {u}")
    if qa_data:
        for iss in qa_data.get("issues", []):
            if iss.get("severity") in ("ERROR", "WARNING"):
                uncertainties.append(f"QA [{iss['severity']}] {iss['code']}: {iss['message']}")
    if not render_ok:
        uncertainties.append(
            f"Rendering status is '{rendering.get('render_status', 'not_run')}'; PDF/PNG preview may be incomplete."
        )

    if not pptx_ok:
        status = "failed"
    elif render_ok and (qa_data or {}).get("error_count", 0) == 0:
        status = "completed"
    else:
        status = "partial"

    # Start with contract skeleton so no original output_contract key is ever lost
    result: Dict[str, Any] = build_contract_skeleton(output_contract)
    result.update(
        {
            "case_id": case_id,
            "status": status,
            "generated_at": datetime.now(timezone.utc).isoformat(),
            "deliverables": {
                "pptx_path": args.pptx if pptx_ok else None,
                "pdf_preview_path": pdf_path if file_exists_nonempty(pdf_path) else None,
                "png_preview_paths": png_paths,
                "contact_sheet_path": rendering.get("contact_sheet_path")
                if file_exists_nonempty(rendering.get("contact_sheet_path"))
                else None,
                "evidence_map_path": args.evidence_map if file_exists_nonempty(args.evidence_map) else None,
                "version_ledger_path": args.version_ledger if file_exists_nonempty(args.version_ledger) else None,
                "qa_report_path": args.qa_report if file_exists_nonempty(args.qa_report) else None,
            },
            "summary": {
                "slide_count": (qa_data or {}).get("slide_count"),
                "current_version": (ledger_data or {}).get("current_version", "v1"),
                "render_status": rendering.get("render_status", "not_run"),
                "qa_structural_status": (qa_data or {}).get("overall_structural_status", "not_run"),
                "qa_error_count": (qa_data or {}).get("error_count"),
                "qa_warning_count": (qa_data or {}).get("warning_count"),
            },
            "sources": (ev_data or {}).get("source_files", []),
            "source_provenance": (intake_data or {}).get("input_files", []),
            "evidence_mapping": (ev_data or {}).get("slides", []),
            "changes": (ledger_data or {}).get("versions", []),
            "uncertainties": uncertainties,
        }
    )

    if isinstance(extra_data, dict):
        result.update(extra_data)

    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")

    print(
        json.dumps(
            {
                "status": "ok",
                "result_json": str(out_path),
                "case_id": case_id,
                "deliverable_status": status,
                "pptx_exists": pptx_ok,
                "render_ok": render_ok,
                "uncertainty_count": len(uncertainties),
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
