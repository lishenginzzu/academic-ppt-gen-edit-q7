#!/usr/bin/env python3
"""
Stage 1: Workspace, Case Contract, Tool & Font Inspector.

Discovers /input/case.json, task.md, environment/resources.yaml, input files
(PDF, PPTX templates/starting decks, CSV/XLSX/JSON tables, images), available
Python libraries, CLI renderers (soffice/libreoffice, pdftoppm), and installed
system fonts. Writes a structured intake_report.json to the work directory.
"""

from __future__ import annotations

import argparse
import hashlib
import importlib
import json
import os
import platform
import shutil
import subprocess
import sys
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List


SUPPORTED_EXTENSIONS = {
    ".pdf": "pdf",
    ".pptx": "pptx",
    ".potx": "pptx_template",
    ".csv": "table_csv",
    ".tsv": "table_tsv",
    ".xlsx": "table_xlsx",
    ".xls": "table_xls",
    ".json": "json",
    ".yaml": "yaml",
    ".yml": "yaml",
    ".md": "markdown",
    ".txt": "text",
    ".png": "image",
    ".jpg": "image",
    ".jpeg": "image",
    ".svg": "vector_image",
    ".tif": "image",
    ".tiff": "image",
}

PYTHON_MODULES = [
    "pptx",
    "lxml",
    "fitz",
    "pypdf",
    "pdfplumber",
    "PIL",
    "openpyxl",
    "matplotlib",
    "pandas",
    "yaml",
]

CLI_TOOLS = [
    "soffice",
    "libreoffice",
    "pdftoppm",
    "pdftotext",
    "pdfimages",
    "fc-list",
    "gs",
]


def check_python_modules() -> Dict[str, Any]:
    result: Dict[str, Any] = {}
    for mod in PYTHON_MODULES:
        try:
            loaded = importlib.import_module(mod)
            ver = getattr(loaded, "__version__", getattr(loaded, "VERSION", "installed"))
            result[mod] = {"available": True, "version": str(ver)}
        except Exception:
            result[mod] = {"available": False, "version": None}
    return result


def check_cli_tools() -> Dict[str, Any]:
    result: Dict[str, Any] = {}
    for tool in CLI_TOOLS:
        path = shutil.which(tool)
        result[tool] = {"available": path is not None, "path": path}
    return result


def list_installed_fonts(limit: int = 200) -> Dict[str, Any]:
    fc_list = shutil.which("fc-list")
    if not fc_list:
        return {"available": False, "families": [], "note": "fc-list not installed"}
    try:
        proc = subprocess.run(
            [fc_list, ":", "family"],
            capture_output=True,
            text=True,
            timeout=10,
            check=False,
        )
        families = sorted(
            {
                part.strip()
                for line in proc.stdout.splitlines()
                for part in line.split(",")
                if part.strip()
            }
        )
        cjk_candidates = [
            f
            for f in families
            if any(
                kw in f.lower()
                for kw in ["noto sans cjk", "noto serif cjk", "source han", "wqy", "simhei", "simsun", "yahei", "pingfang", "droid sans fallback"]
            )
        ]
        return {
            "available": True,
            "total_families": len(families),
            "cjk_candidates": cjk_candidates[:30],
            "sample_families": families[:limit],
        }
    except Exception as exc:
        return {"available": False, "families": [], "note": f"fc-list error: {exc}"}


def scan_input_dir(input_dir: Path) -> List[Dict[str, Any]]:
    files: List[Dict[str, Any]] = []
    if not input_dir.exists():
        return files
    for p in sorted(input_dir.rglob("*")):
        if p.is_file():
            ext = p.suffix.lower()
            kind = SUPPORTED_EXTENSIONS.get(ext, "other")
            rel = str(p.relative_to(input_dir)).replace("\\", "/")
            role_hint = "unknown"
            lower_rel = rel.lower()
            if kind in ("pptx", "pptx_template"):
                if "template" in lower_rel or "master" in lower_rel or kind == "pptx_template":
                    role_hint = "template_deck"
                elif any(k in lower_rel for k in ["start", "draft", "existing", "base", "input", "deck", "slides"]):
                    role_hint = "starting_or_target_deck"
                else:
                    role_hint = "pptx_asset"
            elif kind == "pdf":
                role_hint = "source_paper_pdf"
            elif kind.startswith("table_"):
                role_hint = "source_data_table"
            elif kind in ("image", "vector_image"):
                role_hint = "source_figure_asset"
            elif rel == "case.json":
                role_hint = "case_manifest"
            elif rel.endswith("task.md"):
                role_hint = "task_instructions"

            sha256_hex = None
            try:
                h = hashlib.sha256()
                with p.open("rb") as fh:
                    for chunk in iter(lambda: fh.read(65536), b""):
                        h.update(chunk)
                sha256_hex = h.hexdigest()
            except Exception:
                sha256_hex = None

            files.append(
                {
                    "path": str(p),
                    "relative_path": rel,
                    "extension": ext,
                    "kind": kind,
                    "role_hint": role_hint,
                    "size_bytes": p.stat().st_size,
                    "sha256": sha256_hex,
                }
            )
    return files


def safe_read_json(path: Path) -> Any:
    if not path.exists():
        return None
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception as exc:
        return {"_read_error": str(exc)}


def safe_read_text(path: Path, max_chars: int = 20000) -> Any:
    if not path.exists():
        return None
    try:
        content = path.read_text(encoding="utf-8", errors="replace")
        if len(content) > max_chars:
            return content[:max_chars] + f"\n...[truncated {len(content) - max_chars} chars]"
        return content
    except Exception as exc:
        return f"[read_error: {exc}]"


def infer_task_mode(files: List[Dict[str, Any]], case_data: Any, task_text: str) -> str:
    pptx_files = [f for f in files if f["kind"] in ("pptx", "pptx_template")]
    lower_task = (task_text or "").lower()
    has_edit_cue = any(
        kw in lower_task
        for kw in ["edit", "revise", "modify", "update", "starting deck", "修改", "编辑", "迭代", "局部", "原有", "起始"]
    )
    if len(pptx_files) >= 2:
        return "edit_with_template_and_starting_deck"
    if len(pptx_files) == 1 and has_edit_cue:
        return "edit_or_adapt_existing_deck"
    if len(pptx_files) == 1:
        return "generate_from_template"
    return "generate_from_scratch"


def build_contract_skeleton(output_contract: Any) -> Dict[str, Any]:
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


def bootstrap_result_json(
    out_path: Path, case_id: Any, output_contract: Any, input_files: List[Dict[str, Any]]
) -> str:
    skeleton = build_contract_skeleton(output_contract)
    skeleton.update(
        {
            "case_id": case_id or "unknown_case",
            "status": "in_progress",
            "generated_at": datetime.now(timezone.utc).isoformat(),
            "sources": [
                {
                    "relative_path": f["relative_path"],
                    "size_bytes": f["size_bytes"],
                    "sha256": f.get("sha256"),
                    "role_hint": f["role_hint"],
                }
                for f in input_files
            ],
            "uncertainties": ["Initial Stage 1 bootstrap checkpoint; final deliverables pending."],
        }
    )
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(skeleton, ensure_ascii=False, indent=2), encoding="utf-8")
    return str(out_path)


def main() -> int:
    parser = argparse.ArgumentParser(description="Inspect Harbor/local workspace for Academic PPT skill.")
    parser.add_argument("--input-dir", default="/input", help="Input directory containing case.json and source files.")
    parser.add_argument("--work-dir", default="/app/work", help="Working directory for intermediate artifacts.")
    parser.add_argument("--output-dir", default="/app/output", help="Final output directory.")
    parser.add_argument(
        "--resources-yaml",
        default="environment/resources.yaml",
        help="Optional path to environment/resources.yaml.",
    )
    parser.add_argument("--out", default=None, help="Output JSON report path (default: <work-dir>/intake_report.json).")
    parser.add_argument(
        "--bootstrap-result",
        default=None,
        help="Optional path (e.g. /app/output/result.json) to immediately write a contract-safe initial checkpoint.",
    )
    args = parser.parse_args()

    input_dir = Path(args.input_dir)
    work_dir = Path(args.work_dir)
    output_dir = Path(args.output_dir)
    work_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    case_path = input_dir / "case.json"
    task_md_candidates = [input_dir / "task.md", Path("/app/task.md"), Path("task.md")]
    task_md_path = next((p for p in task_md_candidates if p.exists()), None)

    case_data = safe_read_json(case_path)
    task_text = safe_read_text(task_md_path) if task_md_path else ""

    resources_candidates = [
        Path(args.resources_yaml),
        Path("/app/environment/resources.yaml"),
        Path("/environment/resources.yaml"),
    ]
    resources_path = next((p for p in resources_candidates if p.exists()), None)
    resources_text = safe_read_text(resources_path, max_chars=8000) if resources_path else None

    files = scan_input_dir(input_dir)
    output_contract = None
    case_id = None
    if isinstance(case_data, dict):
        case_id = case_data.get("case_id") or case_data.get("id")
        output_contract = case_data.get("output_contract")

    report = {
        "generated_at": datetime.now(timezone.utc).isoformat(),
        "platform": {
            "system": platform.system(),
            "release": platform.release(),
            "python_version": sys.version.split()[0],
            "cwd": os.getcwd(),
        },
        "paths": {
            "input_dir": str(input_dir),
            "work_dir": str(work_dir),
            "output_dir": str(output_dir),
            "case_json": str(case_path) if case_path.exists() else None,
            "task_md": str(task_md_path) if task_md_path else None,
            "resources_yaml": str(resources_path) if resources_path else None,
        },
        "case_id": case_id,
        "inferred_mode": infer_task_mode(files, case_data, task_text or ""),
        "output_contract": output_contract,
        "case_json_keys": sorted(case_data.keys()) if isinstance(case_data, dict) else [],
        "input_files": files,
        "python_modules": check_python_modules(),
        "cli_tools": check_cli_tools(),
        "fonts": list_installed_fonts(),
        "resources_yaml_preview": resources_text,
    }

    out_path = Path(args.out) if args.out else (work_dir / "intake_report.json")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    bootstrapped_path = None
    if args.bootstrap_result:
        bootstrapped_path = bootstrap_result_json(
            Path(args.bootstrap_result), case_id, output_contract, files
        )

    print(json.dumps({
        "status": "ok",
        "report_path": str(out_path),
        "bootstrapped_result_json": bootstrapped_path,
        "case_id": case_id,
        "inferred_mode": report["inferred_mode"],
        "input_file_count": len(files),
        "pptx_files": [f["relative_path"] for f in files if f["kind"] in ("pptx", "pptx_template")],
        "pdf_files": [f["relative_path"] for f in files if f["kind"] == "pdf"],
        "table_files": [f["relative_path"] for f in files if f["kind"].startswith("table_")],
        "has_soffice": report["cli_tools"]["soffice"]["available"] or report["cli_tools"]["libreoffice"]["available"],
        "has_pptx_lib": report["python_modules"]["pptx"]["available"],
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
