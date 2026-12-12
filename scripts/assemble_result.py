#!/usr/bin/env python3
"""
Stage 5: Contract-Safe result.json Assembler & Deliverable Validator.

The assembler independently verifies current PPTX/PDF/PNG/evidence artifacts,
keeps tool execution status separate from delivery status, and treats the case
output_contract as a schema/template rather than merging arbitrary overrides.
"""

from __future__ import annotations

import argparse
import copy
import hashlib
import json
import os
import re
import shutil
import subprocess
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple


UNKNOWN = object()
SCHEMA_KEYS = {
    "$schema", "$id", "$defs", "definitions", "$ref", "type", "properties", "required",
    "additionalProperties", "title", "description", "items", "enum", "const", "oneOf",
    "anyOf", "allOf", "not", "if", "then", "else", "format", "default", "examples",
    "minimum", "maximum", "exclusiveMinimum", "exclusiveMaximum", "multipleOf", "minLength",
    "maxLength", "pattern", "minItems", "maxItems", "uniqueItems", "minProperties",
    "maxProperties", "dependentRequired", "propertyNames", "patternProperties", "unevaluatedProperties",
}
CONTRACT_CONTAINER_KEYS = {"schema", "fields", "required_fields"}
STANDARD_FIELDS = [
    "case_id", "status", "generated_at", "deliverables", "summary", "sources",
    "source_provenance", "evidence_mapping", "changes", "uncertainties", "contract_validation",
]
PROTECTED_EXTRA_FIELDS = {
    "caseid", "id", "status", "deliverablestatus", "deliverystatus", "generatedat",
    "deliverables", "summary", "sources", "sourceprovenance", "evidencemapping", "changes",
    "uncertainties", "contractvalidation", "pptx", "pptxpath", "presentation", "presentationpath",
    "deck", "deckpath", "pdf", "pdfpath", "pdfpreviewpath", "png", "pngpaths", "pngpreviewpaths",
    "evidence", "evidencemap", "evidencemappath", "qareport", "qareportpath", "versionledger",
    "versionledgerpath", "rollbackmanifest", "rollbackmanifestpath", "slidecount", "pptxsha256",
    "pdfsha256", "currentversion", "renderstatus", "qastructuralstatus", "qaerrorcount", "qawarningcount",
}


class ControlledFailure(Exception):
    pass


def canonical_name(name: Any) -> str:
    return re.sub(r"[^a-z0-9]", "", str(name).lower())


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def load_json_if_exists(path: Optional[Path]) -> Any:
    """Backward-compatible helper; strict CLI loading is done by load_json_strict."""
    if path is None or not path.exists():
        return None
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return None


def load_json_strict(path: Optional[Path], label: str, expected_type: Any = None) -> Any:
    if path is None:
        return None
    if not path.exists():
        return None
    if not path.is_file():
        raise ControlledFailure(f"{label} is not a regular file: {path}")
    try:
        value = json.loads(path.read_text(encoding="utf-8"))
    except Exception as exc:
        raise ControlledFailure(f"{label} exists but is invalid JSON: {path}: {type(exc).__name__}: {exc}") from exc
    if expected_type is not None and not isinstance(value, expected_type):
        raise ControlledFailure(f"{label} must contain {getattr(expected_type, '__name__', expected_type)}: {path}")
    return value


def file_exists_nonempty(path_str: Optional[Any]) -> bool:
    if not path_str:
        return False
    try:
        path = Path(path_str)
        return path.exists() and path.is_file() and path.stat().st_size > 0
    except Exception:
        return False


def build_contract_skeleton(output_contract: Any) -> Dict[str, Any]:
    """Preserve the public helper while covering schema/properties/fields/templates."""
    schema, _, _ = prepare_contract(output_contract)
    result: Dict[str, Any] = {}
    for name, prop_schema in (schema.get("properties") or {}).items():
        if isinstance(prop_schema, dict) and "default" in prop_schema:
            result[name] = copy.deepcopy(prop_schema["default"])
        else:
            result[name] = None
    return result


def _looks_like_schema(value: Dict[str, Any]) -> bool:
    return any(key in value for key in SCHEMA_KEYS)


def prepare_contract(output_contract: Any) -> Tuple[Dict[str, Any], List[str], bool]:
    """Return (JSON Schema, declared field order, allow_standard_undeclared).

    Supported forms: direct JSON Schema, {schema: {...}}, properties,
    required_fields, fields descriptors, and a plain field/default template.
    """
    if not isinstance(output_contract, dict):
        return {"type": "object"}, [], True
    contract = copy.deepcopy(output_contract)
    if isinstance(contract.get("schema"), dict):
        schema = copy.deepcopy(contract["schema"])
        if not _looks_like_schema(schema) and schema:
            schema = {"type": "object", "properties": schema}
    elif any(key in contract for key in SCHEMA_KEYS):
        schema = {key: copy.deepcopy(value) for key, value in contract.items() if key in SCHEMA_KEYS}
    else:
        schema = {"type": "object"}
    schema.setdefault("type", "object")
    properties = copy.deepcopy(schema.get("properties", {})) if isinstance(schema.get("properties"), dict) else {}
    order = list(properties)

    fields = contract.get("fields")
    if isinstance(fields, dict):
        for name, descriptor in fields.items():
            if name not in properties:
                order.append(name)
            if isinstance(descriptor, dict) and _looks_like_schema(descriptor):
                properties[name] = copy.deepcopy(descriptor)
            elif descriptor is None:
                properties[name] = {}
            else:
                properties[name] = {"default": copy.deepcopy(descriptor)}
    elif isinstance(fields, list):
        for entry in fields:
            if isinstance(entry, str):
                name, descriptor = entry, {}
            elif isinstance(entry, dict) and entry.get("name"):
                name = str(entry["name"])
                descriptor = {key: copy.deepcopy(value) for key, value in entry.items() if key != "name"}
            else:
                continue
            properties[name] = descriptor
            if name not in order:
                order.append(name)

    plain_keys = [
        key for key in contract
        if key not in CONTRACT_CONTAINER_KEYS and key not in SCHEMA_KEYS and not str(key).startswith("$")
    ]
    for name in plain_keys:
        if name not in properties:
            properties[name] = {} if contract[name] is None else {"default": copy.deepcopy(contract[name])}
            order.append(name)

    required: List[str] = []
    if isinstance(schema.get("required"), list):
        required.extend(str(name) for name in schema["required"])
    if isinstance(contract.get("required_fields"), list):
        required.extend(str(name) for name in contract["required_fields"])
    for name, descriptor in list(properties.items()):
        if isinstance(descriptor, dict) and descriptor.get("required") is True:
            required.append(name)
            descriptor.pop("required", None)
    for name in required:
        if name not in properties:
            properties[name] = {}
            order.append(name)
    schema["properties"] = properties
    schema["required"] = list(dict.fromkeys(required))
    allow_standard = schema.get("additionalProperties", True) is not False
    return schema, order, allow_standard


def pptx_slide_count(path: Path) -> Tuple[Optional[int], Optional[str]]:
    try:
        with zipfile.ZipFile(path) as archive:
            names = archive.namelist()
            slide_names = [name for name in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", name)]
            if not slide_names:
                return None, "PPTX package contains no slide XML parts."
            # Parsing the central directory also catches many truncated packages.
            if archive.testzip() is not None:
                return None, "PPTX package has a corrupt ZIP member."
            return len(slide_names), None
    except Exception as exc:
        return None, f"PPTX package cannot be read: {type(exc).__name__}: {exc}"


def pdf_page_count(path: Path) -> Tuple[Optional[int], str, Optional[str]]:
    pdfinfo = shutil.which("pdfinfo")
    if pdfinfo:
        try:
            proc = subprocess.run([pdfinfo, str(path)], capture_output=True, text=True, timeout=20, check=False)
            match = re.search(r"(?m)^Pages:\s*(\d+)\s*$", proc.stdout or "")
            if proc.returncode == 0 and match:
                return int(match.group(1)), "pdfinfo", None
        except Exception as exc:
            pdfinfo_error = str(exc)
        else:
            pdfinfo_error = (proc.stderr or proc.stdout or "pdfinfo returned no Pages field").strip()[:300]
    else:
        pdfinfo_error = "pdfinfo unavailable"
    try:
        import fitz  # type: ignore

        with fitz.open(str(path)) as doc:
            return int(doc.page_count), "PyMuPDF", None
    except ImportError:
        pass
    except Exception as exc:
        pdfinfo_error += f"; PyMuPDF: {exc}"
    try:
        from pypdf import PdfReader  # type: ignore

        return len(PdfReader(str(path)).pages), "pypdf", None
    except ImportError:
        pass
    except Exception as exc:
        pdfinfo_error += f"; pypdf: {exc}"
    return None, "unavailable", pdfinfo_error


def _append_once(items: List[str], message: str) -> None:
    if message and message not in items:
        items.append(message)


def _recorded_evidence_hash(evidence: Dict[str, Any]) -> Optional[str]:
    value = evidence.get("pptx_sha256") or evidence.get("deck_pptx_sha256")
    deck = evidence.get("deck")
    if isinstance(deck, dict):
        value = value or deck.get("pptx_sha256")
    return str(value) if value else None


def _write_v1_recovery_artifacts(
    ledger_path: Path,
    ledger: Dict[str, Any],
    current_record: Dict[str, Any],
    pptx_path: Path,
    pptx_hash: str,
    slide_count: int,
    blockers: List[str],
) -> Tuple[List[str], Optional[str]]:
    """Create truthful no-op diff and rollback manifests only for a verified simple v1."""
    diff_paths: List[str] = []
    rollback_path: Optional[str] = None
    current_version = str(ledger.get("current_version", ""))
    versions = ledger.get("versions", [])
    simple_v1 = current_version == "v1" and len(versions) == 1 and versions[0].get("version") == "v1"
    for record in versions:
        for key in ("diff_json", "diff_md"):
            candidate = record.get(key)
            if file_exists_nonempty(candidate):
                diff_paths.append(str(candidate))
    if simple_v1:
        diff_path = Path(current_record.get("diff_json") or ledger_path.parent / "diff_v1.json")
        if not diff_path.exists():
            diff_doc = {
                "edit_round": "v1_initialization",
                "rationale": "Initial generated v1; there is no previous generated version to diff.",
                "slide_count_before": slide_count,
                "slide_count_after": slide_count,
                "slide_diffs": [],
                "applied_operations": [],
                "invariance_checks": {"initial_generated_version": True},
                "pptx_sha256": pptx_hash,
                "initialized_by": "assemble_result.py",
            }
            diff_path.write_text(json.dumps(diff_doc, ensure_ascii=False, indent=2), encoding="utf-8")
        if file_exists_nonempty(diff_path):
            diff_paths.append(str(diff_path))
        rollback = ledger_path.parent / "rollback_manifest.json"
        if not rollback.exists():
            rollback_doc = {
                "current_version": "v1",
                "available_versions": [{
                    "version": "v1",
                    "snapshot_path": current_record.get("snapshot_path"),
                    "pptx_sha256": pptx_hash,
                    "rollback_command": (
                        f"python scripts/edit_deck.py --rollback --work-dir \"{ledger_path.parent}\" "
                        f"--to-version v1 --out-pptx \"{pptx_path}\""
                    ),
                }],
                "initialization": "Verified generated v1 baseline; rollback restores the same baseline snapshot.",
            }
            rollback.write_text(json.dumps(rollback_doc, ensure_ascii=False, indent=2), encoding="utf-8")
        if file_exists_nonempty(rollback):
            rollback_path = str(rollback)
    else:
        for record in versions:
            if record.get("version") != "v1" and record.get("diff_json") and not file_exists_nonempty(record.get("diff_json")):
                _append_once(blockers, f"Version ledger references a missing diff: {record.get('diff_json')}")
        candidate = ledger_path.parent / "rollback_manifest.json"
        if file_exists_nonempty(candidate):
            rollback_path = str(candidate)
    if not diff_paths:
        _append_once(blockers, "No real version diff is available; only a verified simple generated v1 can be auto-initialized.")
    if not rollback_path:
        _append_once(blockers, "No real rollback_manifest.json is available.")
    return list(dict.fromkeys(diff_paths)), rollback_path


def validate_artifacts(
    args: argparse.Namespace,
    case_present: bool,
    case_id: str,
    evidence: Optional[Dict[str, Any]],
    qa: Optional[Dict[str, Any]],
    ledger: Optional[Dict[str, Any]],
    intake: Optional[Dict[str, Any]],
) -> Dict[str, Any]:
    blockers: List[str] = []
    uncertainties: List[str] = []
    generated_at = datetime.now(timezone.utc).isoformat()
    pptx_path = Path(args.pptx).absolute()
    pptx_exists = file_exists_nonempty(pptx_path)
    current_pptx_hash: Optional[str] = None
    actual_slide_count: Optional[int] = None
    pptx_valid = False
    if not case_present:
        _append_once(blockers, f"Formal case JSON is missing: {args.case_json}; delivery cannot be completed silently.")
    if not pptx_exists:
        _append_once(blockers, f"Current PPTX is missing or empty: {pptx_path}")
    else:
        try:
            current_pptx_hash = sha256_file(pptx_path)
            actual_slide_count, count_error = pptx_slide_count(pptx_path)
            if count_error or not actual_slide_count:
                _append_once(blockers, count_error or "PPTX slide count is zero.")
            else:
                pptx_valid = True
        except Exception as exc:
            _append_once(blockers, f"Could not hash/read current PPTX: {type(exc).__name__}: {exc}")

    rendering: Dict[str, Any] = qa.get("rendering", {}) if isinstance(qa, dict) else {}
    if not isinstance(rendering, dict):
        rendering = {}
    qa_hash = None
    if isinstance(qa, dict):
        qa_hash = qa.get("pptx_sha256") or rendering.get("pptx_sha256")
    if qa is None:
        _append_once(blockers, "A valid current --qa-report is required for completed delivery.")
    else:
        if not qa_hash:
            _append_once(blockers, "QA report has no pptx_sha256; legacy QA cannot authenticate the current PPTX.")
        elif current_pptx_hash and qa_hash != current_pptx_hash:
            _append_once(blockers, f"QA PPTX hash mismatch: QA={qa_hash}, current={current_pptx_hash}. Re-run verification.")
        qa_slide_count = qa.get("slide_count")
        if actual_slide_count is not None and qa_slide_count != actual_slide_count:
            _append_once(blockers, f"QA slide_count {qa_slide_count} != current PPTX slide count {actual_slide_count}.")
        try:
            qa_errors = int(qa.get("error_count", 0))
        except Exception:
            qa_errors = 1
            _append_once(blockers, "QA error_count is not an integer.")
        if qa_errors:
            _append_once(blockers, f"QA reports {qa_errors} ERROR issue(s); delivery is partial.")
        if qa.get("overall_structural_status") not in (None, "PASS") and qa_errors == 0:
            _append_once(blockers, f"QA structural status is {qa.get('overall_structural_status')!r}.")
        pixel_status = (qa.get("pixel_scope_audit") or {}).get("status")
        if pixel_status and pixel_status != "pass":
            _append_once(blockers, f"Pixel scope audit status is {pixel_status!r}, not pass.")
        for issue in qa.get("issues", []) if isinstance(qa.get("issues"), list) else []:
            if isinstance(issue, dict) and issue.get("severity") in ("WARNING", "ERROR"):
                _append_once(uncertainties, f"QA [{issue.get('severity')}] {issue.get('code')}: {issue.get('message')}")
    for warning in rendering.get("warnings", []) if isinstance(rendering.get("warnings"), list) else []:
        _append_once(uncertainties, f"Render warning: {warning}")
    for error in rendering.get("errors", []) if isinstance(rendering.get("errors"), list) else []:
        _append_once(uncertainties, f"Render error: {error}")

    pdf_path = Path(rendering.get("pdf_path")).absolute() if rendering.get("pdf_path") else None
    pdf_hash: Optional[str] = None
    actual_pdf_pages: Optional[int] = None
    pdf_count_method = "not_run"
    if rendering.get("render_status") != "ok":
        _append_once(blockers, f"Rendering status is {rendering.get('render_status', 'not_run')!r}, not ok.")
    if pdf_path is None or not file_exists_nonempty(pdf_path):
        _append_once(blockers, f"Rendered PDF is missing or empty: {pdf_path}")
    else:
        try:
            pdf_hash = sha256_file(pdf_path)
            recorded_pdf_hash = rendering.get("pdf_sha256")
            if not recorded_pdf_hash:
                _append_once(blockers, "QA rendering has no pdf_sha256; current PDF cannot be tied to the verified render.")
            elif recorded_pdf_hash != pdf_hash:
                _append_once(blockers, "Rendered PDF SHA-256 differs from QA; stale or replaced PDF.")
            actual_pdf_pages, pdf_count_method, count_error = pdf_page_count(pdf_path)
            if count_error or actual_pdf_pages is None:
                _append_once(blockers, f"Could not independently count PDF pages: {count_error}")
            elif actual_slide_count is not None and actual_pdf_pages != actual_slide_count:
                _append_once(blockers, f"PDF page count {actual_pdf_pages} != slide_count {actual_slide_count}.")
            recorded_pdf_pages = rendering.get("pdf_page_count")
            if recorded_pdf_pages is not None and actual_pdf_pages is not None and recorded_pdf_pages != actual_pdf_pages:
                _append_once(blockers, f"QA PDF page count {recorded_pdf_pages} != actual {actual_pdf_pages}.")
        except Exception as exc:
            _append_once(blockers, f"PDF validation failed: {type(exc).__name__}: {exc}")

    raw_png_paths = rendering.get("png_paths", [])
    if not isinstance(raw_png_paths, list):
        raw_png_paths = []
        _append_once(blockers, "QA rendering.png_paths is not an array.")
    png_paths = [Path(path).absolute() for path in raw_png_paths]
    missing_pngs = [str(path) for path in png_paths if not file_exists_nonempty(path)]
    if missing_pngs:
        _append_once(blockers, f"Rendered PNG pages are missing/empty: {missing_pngs}")
    if actual_slide_count is not None and len(png_paths) != actual_slide_count:
        _append_once(blockers, f"PNG count {len(png_paths)} != slide_count {actual_slide_count}.")
    if not png_paths:
        _append_once(blockers, "No per-slide PNG previews were recorded.")
    if len({str(path) for path in png_paths}) != len(png_paths):
        _append_once(blockers, "QA contains duplicate PNG paths.")
    png_files = rendering.get("png_files", [])
    if isinstance(png_files, list) and png_files:
        if len(png_files) != len(png_paths):
            _append_once(blockers, f"QA png_files count {len(png_files)} != png_paths count {len(png_paths)}.")
        page_numbers: List[int] = []
        for index, info in enumerate(png_files, start=1):
            if not isinstance(info, dict):
                _append_once(blockers, f"PNG info entry {index} is not an object.")
                continue
            try:
                page_numbers.append(int(info.get("page", info.get("slide"))))
            except Exception:
                _append_once(blockers, f"PNG info entry {index} has no page number.")
            info_path = Path(info.get("path", "")).absolute()
            if index <= len(png_paths) and info_path != png_paths[index - 1]:
                _append_once(blockers, f"PNG info path for page {index} does not match png_paths.")
            if info.get("sha256") and file_exists_nonempty(info_path):
                try:
                    if info["sha256"] != sha256_file(info_path):
                        _append_once(blockers, f"PNG page {index} SHA-256 differs from QA (stale render).")
                except Exception as exc:
                    _append_once(blockers, f"Could not hash PNG page {index}: {exc}")
        if page_numbers and actual_slide_count is not None and sorted(page_numbers) != list(range(1, actual_slide_count + 1)):
            _append_once(blockers, f"PNG page numbers {sorted(page_numbers)} do not cover 1..{actual_slide_count}.")
    elif actual_slide_count:
        _append_once(uncertainties, "Legacy QA lacks per-page png_files metadata; PNG existence/count were checked without complete per-page hashes.")

    evidence_slides: List[Dict[str, Any]] = []
    evidence_hash = _recorded_evidence_hash(evidence) if isinstance(evidence, dict) else None
    if not isinstance(evidence, dict) or not isinstance(evidence.get("slides"), list):
        _append_once(blockers, "A valid per-slide --evidence-map is required for completed delivery.")
    else:
        evidence_slides = [entry for entry in evidence["slides"] if isinstance(entry, dict)]
        if len(evidence_slides) != len(evidence["slides"]):
            _append_once(blockers, "Evidence map contains non-object slide entries.")
        if actual_slide_count is not None and len(evidence_slides) != actual_slide_count:
            _append_once(blockers, f"Evidence map page count {len(evidence_slides)} != slide_count {actual_slide_count}.")
        numbers: List[int] = []
        for index, slide in enumerate(evidence_slides, start=1):
            try:
                number = int(slide.get("slide_number"))
                numbers.append(number)
            except Exception:
                _append_once(blockers, f"Evidence slide entry {index} has invalid slide_number.")
                continue
            refs = slide.get("evidence_refs")
            if not isinstance(refs, list) or not refs:
                _append_once(blockers, f"Evidence slide {number} has no evidence_refs.")
            for ref_index, ref in enumerate(refs if isinstance(refs, list) else [], start=1):
                if not isinstance(ref, dict) or any(not ref.get(key) for key in ("source_file", "locator", "claim_or_fact")):
                    _append_once(blockers, f"Evidence slide {number} ref {ref_index} lacks source_file/locator/claim_or_fact.")
            for uncertainty in slide.get("uncertainties", []) if isinstance(slide.get("uncertainties"), list) else []:
                _append_once(uncertainties, f"Slide {number}: {uncertainty}")
        if actual_slide_count is not None and sorted(numbers) != list(range(1, actual_slide_count + 1)):
            _append_once(blockers, f"Evidence page keys {sorted(numbers)} do not cover 1..{actual_slide_count}.")
        if evidence_hash and current_pptx_hash and evidence_hash != current_pptx_hash:
            _append_once(blockers, f"Evidence map PPTX hash {evidence_hash} != current {current_pptx_hash}.")
        # Titles are always checked.  They are the backward-compatible currency
        # check when an older evidence map has no PPTX hash.
        qa_titles = {
            int(entry.get("slide_index")): str(entry.get("title", "")).strip()
            for entry in (qa or {}).get("slides", [])
            if isinstance(entry, dict) and str(entry.get("slide_index", "")).isdigit()
        }
        if actual_slide_count and len(qa_titles) != actual_slide_count:
            _append_once(blockers, "QA report lacks current per-slide titles needed to validate evidence currency.")
        for slide in evidence_slides:
            try:
                number = int(slide.get("slide_number"))
            except Exception:
                continue
            declared = re.sub(r"\s+", " ", str(slide.get("title", "")).strip())
            actual = re.sub(r"\s+", " ", qa_titles.get(number, "")).strip()
            if number in qa_titles and declared != actual:
                _append_once(blockers, f"Evidence title mismatch on slide {number}: {declared!r} != {actual!r}.")
        if not evidence_hash:
            _append_once(uncertainties, "Legacy evidence map has no PPTX hash; currency accepted only through exact slide count/page/title and current QA hash checks.")
        if not (qa or {}).get("evidence_summary", {}).get("checked"):
            _append_once(blockers, "Current QA did not check the evidence map.")

    diff_paths: List[str] = []
    rollback_path: Optional[str] = None
    current_version = "unknown"
    if not isinstance(ledger, dict) or not isinstance(ledger.get("versions"), list) or not ledger.get("versions"):
        _append_once(blockers, "A valid --version-ledger with versions is required for completed delivery.")
    else:
        current_version = str(ledger.get("current_version", ""))
        matching = [record for record in ledger["versions"] if isinstance(record, dict) and record.get("version") == current_version]
        if not matching:
            _append_once(blockers, f"Version ledger current_version {current_version!r} has no version record.")
            current_record: Dict[str, Any] = {}
        else:
            current_record = matching[-1]
        snapshot = current_record.get("snapshot_path")
        if not file_exists_nonempty(snapshot):
            _append_once(blockers, f"Current version snapshot is missing/empty: {snapshot}")
        elif current_pptx_hash:
            try:
                if sha256_file(Path(snapshot)) != current_pptx_hash:
                    _append_once(blockers, "Current PPTX differs from the current version-ledger snapshot.")
            except Exception as exc:
                _append_once(blockers, f"Could not hash version snapshot: {exc}")
        if pptx_valid and actual_slide_count and current_record:
            try:
                diff_paths, rollback_path = _write_v1_recovery_artifacts(
                    Path(args.version_ledger).absolute(), ledger, current_record, pptx_path,
                    current_pptx_hash or "", actual_slide_count, blockers,
                )
            except Exception as exc:
                raise ControlledFailure(f"Could not initialize/read version diff/rollback artifacts: {type(exc).__name__}: {exc}") from exc
        evidence_version = evidence.get("deck_version") if isinstance(evidence, dict) else None
        if evidence_version and current_version and evidence_version != current_version:
            message = f"Evidence deck_version {evidence_version!r} != ledger current_version {current_version!r}."
            if evidence_hash:
                _append_once(blockers, message + " Hash alone does not repair the version-label mismatch.")
            else:
                _append_once(uncertainties, message + " Legacy no-hash evidence accepted by page/title checks; refresh recommended.")

    if isinstance(evidence, dict):
        for slide in evidence.get("slides", []):
            if not isinstance(slide, dict):
                continue
            for uncertainty in slide.get("uncertainties", []) if isinstance(slide.get("uncertainties"), list) else []:
                _append_once(uncertainties, f"Slide {slide.get('slide_number')}: {uncertainty}")
    for blocker in blockers:
        _append_once(uncertainties, blocker)

    source_files = sorted({
        str(ref.get("source_file"))
        for slide in evidence_slides
        for ref in slide.get("evidence_refs", [])
        if isinstance(ref, dict) and ref.get("source_file")
    })
    if isinstance(evidence, dict) and isinstance(evidence.get("source_files"), list):
        source_files = sorted(set(source_files) | {str(path) for path in evidence["source_files"] if path})
    source_provenance = intake.get("input_files", []) if isinstance(intake, dict) else []
    if not isinstance(source_provenance, list):
        source_provenance = []

    deliverables = {
        "pptx_path": str(pptx_path) if pptx_exists else None,
        "pdf_preview_path": str(pdf_path) if file_exists_nonempty(pdf_path) else None,
        "png_preview_paths": [str(path) for path in png_paths if file_exists_nonempty(path)],
        "contact_sheet_path": rendering.get("contact_sheet_path") if file_exists_nonempty(rendering.get("contact_sheet_path")) else None,
        "evidence_map_path": str(Path(args.evidence_map).absolute()) if file_exists_nonempty(args.evidence_map) else None,
        "version_ledger_path": str(Path(args.version_ledger).absolute()) if file_exists_nonempty(args.version_ledger) else None,
        "diff_report_paths": diff_paths,
        "rollback_manifest_path": rollback_path,
        "qa_report_path": str(Path(args.qa_report).absolute()) if file_exists_nonempty(args.qa_report) else None,
    }
    summary = {
        "slide_count": actual_slide_count,
        "current_version": current_version,
        "render_status": rendering.get("render_status", "not_run"),
        "qa_structural_status": (qa or {}).get("overall_structural_status", "not_run"),
        "qa_error_count": (qa or {}).get("error_count"),
        "qa_warning_count": (qa or {}).get("warning_count"),
        "pptx_sha256": current_pptx_hash,
        "pdf_sha256": pdf_hash,
        "pdf_page_count": actual_pdf_pages,
        "pdf_page_count_method": pdf_count_method,
        "png_count": len([path for path in png_paths if file_exists_nonempty(path)]),
    }
    existing_png_count = len([path for path in png_paths if file_exists_nonempty(path)])
    render_ok = bool(
        rendering.get("render_status") == "ok"
        and file_exists_nonempty(pdf_path)
        and actual_slide_count is not None
        and actual_pdf_pages == actual_slide_count
        and existing_png_count == actual_slide_count
        and not missing_pngs
    )
    return {
        "case_id": case_id,
        "generated_at": generated_at,
        "pptx_path": str(pptx_path) if pptx_exists else None,
        "pptx_sha256": current_pptx_hash,
        "slide_count": actual_slide_count,
        "pdf_path": str(pdf_path) if file_exists_nonempty(pdf_path) else None,
        "pdf_sha256": pdf_hash,
        "pdf_page_count": actual_pdf_pages,
        "png_paths": [str(path) for path in png_paths if file_exists_nonempty(path)],
        "png_files": png_files,
        "evidence_path": str(Path(args.evidence_map).absolute()) if file_exists_nonempty(args.evidence_map) else None,
        "evidence_data": evidence,
        "evidence_mapping": evidence_slides,
        "qa_path": str(Path(args.qa_report).absolute()) if file_exists_nonempty(args.qa_report) else None,
        "qa_data": qa,
        "ledger_path": str(Path(args.version_ledger).absolute()) if file_exists_nonempty(args.version_ledger) else None,
        "ledger_data": ledger,
        "diff_paths": diff_paths,
        "rollback_path": rollback_path,
        "deliverables": deliverables,
        "summary": summary,
        "sources": source_files,
        "source_provenance": source_provenance,
        "changes": ledger.get("versions", []) if isinstance(ledger, dict) else [],
        "base_uncertainties": uncertainties,
        "uncertainties": uncertainties,
        "blockers": blockers,
        "pptx_valid": pptx_valid,
        "render_ok": render_ok,
        "current_version": current_version,
        "render_status": rendering.get("render_status", "not_run"),
        "contract_validation": {"checked": False, "valid": None, "errors": []},
    }


def schema_type(schema: Dict[str, Any]) -> Optional[str]:
    declared = schema.get("type")
    if isinstance(declared, str):
        return declared
    if isinstance(declared, list):
        non_null = [value for value in declared if value != "null"]
        return non_null[0] if non_null else "null"
    if isinstance(schema.get("properties"), dict):
        return "object"
    if "items" in schema:
        return "array"
    return None


def _type_empty(schema: Dict[str, Any]) -> Any:
    enum = schema.get("enum")
    if isinstance(enum, list) and len(enum) == 1:
        return copy.deepcopy(enum[0])
    kind = schema_type(schema)
    if kind == "string":
        return ""
    if kind == "array":
        return []
    if kind == "object":
        return {}
    return None


def _status_for_enum(status: str, enum: Sequence[Any]) -> Any:
    if status in enum:
        return status
    synonyms = {
        "completed": ("completed", "complete", "done", "success", "ok"),
        "partial": ("partial", "incomplete", "in_progress", "pending"),
        "failed": ("failed", "failure", "error"),
    }
    lowered = {str(value).lower(): value for value in enum}
    for candidate in synonyms.get(status, (status,)):
        if candidate in lowered:
            return lowered[candidate]
    return status


def sanitize_plain(value: Any, schema: Dict[str, Any]) -> Any:
    """Coerce/sanitize a supplied value without invoking semantic field lookup."""
    if not isinstance(schema, dict):
        return value
    kind = schema_type(schema)
    if kind == "object" and isinstance(value, dict):
        properties = schema.get("properties") if isinstance(schema.get("properties"), dict) else {}
        result: Dict[str, Any] = {}
        for key, item in value.items():
            if key in properties:
                result[key] = sanitize_plain(item, properties[key])
            elif schema.get("additionalProperties", True) is not False:
                result[key] = item
        for key, child_schema in properties.items():
            if key not in result and isinstance(child_schema, dict) and "default" in child_schema:
                result[key] = copy.deepcopy(child_schema["default"])
        return result
    if kind == "array" and isinstance(value, (list, tuple)):
        item_schema = schema.get("items") if isinstance(schema.get("items"), dict) else {}
        return [sanitize_plain(item, item_schema) for item in value]
    if kind == "string" and value is not None and not isinstance(value, str):
        return str(value)
    return value


def semantic_value(name: str, schema: Dict[str, Any], ctx: Dict[str, Any]) -> Any:
    key = canonical_name(name)
    kind = schema_type(schema)
    if key in {"caseid", "id"}:
        return ctx.get("case_id")
    if key in {"status", "deliverablestatus", "deliverystatus"}:
        return ctx.get("status")
    if key in {"generatedat", "timestamp", "createdat"}:
        return ctx.get("generated_at")
    if key == "deliverables":
        return ctx.get("deliverables")
    if key == "summary":
        return ctx.get("summary")
    if key in {"sources", "sourcefiles"}:
        return ctx.get("sources")
    if key in {"sourceprovenance", "inputfiles", "inputprovenance"}:
        return ctx.get("source_provenance")
    if key in {"evidencemapping", "evidenceslides", "slidemapping"}:
        return ctx.get("evidence_mapping")
    if key in {"changes", "versions", "versionhistory"}:
        return ctx.get("changes")
    if key in {"uncertainties", "uncertainty", "limitations"}:
        return ctx.get("uncertainties")
    if key == "contractvalidation":
        return ctx.get("contract_validation")
    if key in {"pptx", "pptxpath", "presentation", "presentationpath", "deck", "deckpath", "finalpptx", "finalpptxpath"}:
        if kind == "object":
            return {"path": ctx.get("pptx_path"), "sha256": ctx.get("pptx_sha256"), "slide_count": ctx.get("slide_count")}
        return ctx.get("pptx_path")
    if key in {"pdf", "pdfpath", "pdfpreviewpath", "previewpdf", "previewpdfpath"}:
        if kind == "object":
            return {"path": ctx.get("pdf_path"), "sha256": ctx.get("pdf_sha256"), "page_count": ctx.get("pdf_page_count")}
        return ctx.get("pdf_path")
    if key in {"png", "pngs", "pngpaths", "pngpreviewpaths", "slidespng", "slidepngpaths", "previewpngs"}:
        if kind == "object":
            return {"paths": ctx.get("png_paths"), "files": ctx.get("png_files"), "count": len(ctx.get("png_paths") or [])}
        if kind == "string":
            paths = ctx.get("png_paths") or []
            return paths[0] if paths else None
        return ctx.get("png_paths")
    if key in {"evidence", "evidencemap", "evidencemappath"}:
        if kind == "object":
            return ctx.get("evidence_data")
        if kind == "array":
            return ctx.get("evidence_mapping")
        return ctx.get("evidence_path")
    if key in {"qa", "qareport", "qareportpath", "qajson", "qajsonpath"}:
        if kind == "object" and key not in {"qareportpath", "qajsonpath"}:
            return ctx.get("qa_data")
        return ctx.get("qa_path")
    if key in {"versionledger", "versionledgerpath", "ledger", "ledgerpath"}:
        if kind == "object" and key not in {"versionledgerpath", "ledgerpath"}:
            return ctx.get("ledger_data")
        return ctx.get("ledger_path")
    if key in {"diff", "diffs", "diffreport", "diffreports", "diffreportpaths"}:
        paths = ctx.get("diff_paths") or []
        if kind == "string":
            return paths[0] if paths else None
        return paths
    if key in {"rollback", "rollbackmanifest", "rollbackmanifestpath", "rollbackpath"}:
        return ctx.get("rollback_path")
    if key in {"slidecount", "pages", "pagecount"}:
        return ctx.get("slide_count")
    if key == "pdfpagecount":
        return ctx.get("pdf_page_count")
    if key == "pngcount":
        return len(ctx.get("png_paths") or [])
    if key == "pptxsha256":
        return ctx.get("pptx_sha256")
    if key == "pdfsha256":
        return ctx.get("pdf_sha256")
    if key == "currentversion":
        return ctx.get("current_version")
    if key == "renderstatus":
        return ctx.get("render_status")
    if key == "qastructuralstatus":
        return (ctx.get("summary") or {}).get("qa_structural_status")
    if key == "qaerrorcount":
        return (ctx.get("summary") or {}).get("qa_error_count")
    if key == "qawarningcount":
        return (ctx.get("summary") or {}).get("qa_warning_count")
    return UNKNOWN


def resolve_field(
    name: str,
    schema: Dict[str, Any],
    ctx: Dict[str, Any],
    path: str,
    required: bool,
    missing: List[Dict[str, Any]],
    override: Any = UNKNOWN,
) -> Any:
    if not isinstance(schema, dict):
        schema = {}
    semantic = semantic_value(name, schema, ctx)
    if override is not UNKNOWN and semantic is UNKNOWN:
        semantic = override
    kind = schema_type(schema)
    if kind == "object" or isinstance(schema.get("properties"), dict):
        base = semantic if isinstance(semantic, dict) else {}
        properties = schema.get("properties") if isinstance(schema.get("properties"), dict) else {}
        required_names = {str(value) for value in schema.get("required", [])} if isinstance(schema.get("required"), list) else set()
        result: Dict[str, Any] = {}
        for child_name, child_schema in properties.items():
            child_override = base[child_name] if child_name in base else UNKNOWN
            result[child_name] = resolve_field(
                child_name, child_schema if isinstance(child_schema, dict) else {}, ctx,
                f"{path}.{child_name}" if path else child_name,
                child_name in required_names, missing, child_override,
            )
        if schema.get("additionalProperties", True) is not False:
            for child_name, value in base.items():
                if child_name not in result:
                    result[child_name] = value
        if semantic is UNKNOWN and "default" in schema:
            return sanitize_plain(copy.deepcopy(schema["default"]), schema)
        if semantic is UNKNOWN and not properties and not base:
            missing.append({"path": path, "required": required, "reason": "unrecognized object requires --extra-fields or a default"})
        return result
    if semantic is UNKNOWN and "default" in schema:
        semantic = copy.deepcopy(schema["default"])
    if semantic is UNKNOWN:
        enum = schema.get("enum")
        if isinstance(enum, list) and len(enum) == 1:
            semantic = copy.deepcopy(enum[0])
        else:
            missing.append({
                "path": path,
                "required": required,
                "reason": "unrecognized field requires --extra-fields, a default, or a single-value enum",
            })
            return _type_empty(schema)
    if semantic is None:
        return None
    if isinstance(schema.get("enum"), list):
        if name and canonical_name(name) in {"status", "deliverablestatus", "deliverystatus"}:
            return _status_for_enum(str(semantic), schema["enum"])
        return semantic if semantic in schema["enum"] else semantic
    if kind == "array":
        if isinstance(semantic, (list, tuple)):
            return sanitize_plain(list(semantic), schema)
        if isinstance(semantic, str):
            return sanitize_plain([semantic], schema)
        return semantic
    if kind == "string" and not isinstance(semantic, str):
        return str(semantic)
    if kind == "integer" and isinstance(semantic, int) and not isinstance(semantic, bool):
        return semantic
    return sanitize_plain(semantic, schema)


def build_result(
    schema: Dict[str, Any],
    declared_order: List[str],
    allow_standard: bool,
    ctx: Dict[str, Any],
    extra: Dict[str, Any],
) -> Tuple[Dict[str, Any], List[Dict[str, Any]], List[str]]:
    properties = schema.get("properties") if isinstance(schema.get("properties"), dict) else {}
    order = list(declared_order)
    if allow_standard:
        order.extend(name for name in STANDARD_FIELDS if name not in order)
    for name in extra:
        if name not in order and allow_standard:
            order.append(name)
    required = {str(value) for value in schema.get("required", [])} if isinstance(schema.get("required"), list) else set()
    result: Dict[str, Any] = {}
    missing: List[Dict[str, Any]] = []
    extra_notes: List[str] = []
    for name in extra:
        if name in order:
            continue
        if canonical_name(name) in PROTECTED_EXTRA_FIELDS:
            _append_once(extra_notes, f"--extra-fields may not add/override protected field {name!r}; value ignored.")
        elif not allow_standard:
            _append_once(extra_notes, f"--extra-fields key {name!r} is undeclared and additionalProperties is false; value ignored.")
    for name in order:
        override = UNKNOWN
        if name in extra:
            protected = canonical_name(name) in PROTECTED_EXTRA_FIELDS or semantic_value(name, properties.get(name, {}), ctx) is not UNKNOWN
            if protected:
                _append_once(extra_notes, f"--extra-fields may not override verified/core field {name!r}; value ignored.")
            else:
                override = extra[name]
        field_schema = properties.get(name, {})
        result[name] = resolve_field(name, field_schema, ctx, name, name in required, missing, override)
    return result, missing, extra_notes


def validate_with_jsonschema(result: Dict[str, Any], schema: Dict[str, Any]) -> Dict[str, Any]:
    try:
        import jsonschema  # type: ignore
    except ImportError:
        return {
            "checked": False, "jsonschema_available": False, "valid": None,
            "errors": [], "message": "jsonschema is unavailable; semantic gates and required-field checks were still applied.",
        }
    try:
        validator_class = jsonschema.validators.validator_for(schema)
        validator_class.check_schema(schema)
        validator = validator_class(schema)
        errors = sorted(validator.iter_errors(result), key=lambda error: list(error.absolute_path))
        return {
            "checked": True, "jsonschema_available": True, "valid": not errors,
            "errors": [
                {"path": "$" + "".join(f"[{part!r}]" if isinstance(part, int) else f".{part}" for part in error.absolute_path), "message": error.message}
                for error in errors[:60]
            ],
            "error_count": len(errors),
            "validator": validator_class.__name__,
        }
    except Exception as exc:
        raise ControlledFailure(f"output_contract JSON Schema is invalid or validation failed to execute: {type(exc).__name__}: {exc}") from exc


def _dedupe_dicts(items: Iterable[Dict[str, Any]]) -> List[Dict[str, Any]]:
    seen = set()
    result = []
    for item in items:
        key = json.dumps(item, ensure_ascii=False, sort_keys=True, default=str)
        if key not in seen:
            seen.add(key)
            result.append(item)
    return result


def assemble(args: argparse.Namespace) -> int:
    case_data: Dict[str, Any] = {}
    output_contract: Any = None
    case_id = args.case_id or "unknown_case"
    out_path = Path(args.out)
    tool_status = "ok"
    try:
        case_path = Path(args.case_json)
        case_present = case_path.exists()
        loaded_case = load_json_strict(case_path, "case JSON", dict)
        if loaded_case is not None:
            case_data = loaded_case
        case_id = args.case_id or case_data.get("case_id") or case_data.get("id") or "unknown_case"
        output_contract = case_data.get("output_contract")
        evidence = load_json_strict(Path(args.evidence_map), "evidence map", dict) if args.evidence_map else None
        qa = load_json_strict(Path(args.qa_report), "QA report", dict) if args.qa_report else None
        ledger = load_json_strict(Path(args.version_ledger), "version ledger", dict) if args.version_ledger else None
        intake = load_json_strict(Path(args.intake_report), "intake report", dict) if args.intake_report else None
        extra = load_json_strict(Path(args.extra_fields), "extra-fields", dict) if args.extra_fields else {}
        if extra is None:
            extra = {}
        ctx = validate_artifacts(args, case_present, str(case_id), evidence, qa, ledger, intake)
        schema, declared_order, allow_standard = prepare_contract(output_contract)
        blockers: List[str] = ctx["blockers"]
        base_uncertainties: List[str] = list(ctx["base_uncertainties"])
        all_missing: List[Dict[str, Any]] = []
        extra_notes: List[str] = []
        validation: Dict[str, Any] = {"checked": False, "valid": None, "errors": []}
        result: Dict[str, Any] = {}
        previous_signature: Optional[str] = None
        for _ in range(6):
            ctx["status"] = "failed" if not ctx["pptx_valid"] else ("partial" if blockers or all_missing or extra_notes else "completed")
            ctx["uncertainties"] = list(base_uncertainties)
            for blocker in blockers:
                _append_once(ctx["uncertainties"], blocker)
            for missing in all_missing:
                _append_once(ctx["uncertainties"], f"Contract field {missing['path']} is unfilled ({missing['reason']}); supply --extra-fields/default. Delivery is partial.")
            for note in extra_notes:
                _append_once(ctx["uncertainties"], note)
            for error in validation.get("errors", []):
                _append_once(ctx["uncertainties"], f"Contract validation {error['path']}: {error['message']}")
            ctx["contract_validation"] = {
                "checked": validation.get("checked", False), "valid": validation.get("valid"),
                "errors": validation.get("errors", []),
            }
            result, missing, notes = build_result(schema, declared_order, allow_standard, ctx, extra)
            changed = False
            for item in missing:
                if item not in all_missing:
                    all_missing.append(item)
                    changed = True
            for note in notes:
                if note not in extra_notes:
                    extra_notes.append(note)
                    changed = True
            validation = validate_with_jsonschema(result, schema)
            if validation.get("valid") is False:
                for error in validation.get("errors", []):
                    before = len(blockers)
                    _append_once(blockers, f"Contract validation failed at {error['path']}: {error['message']}")
                    changed = changed or len(blockers) != before
            desired = "failed" if not ctx["pptx_valid"] else ("partial" if blockers or all_missing or extra_notes or validation.get("valid") is False else "completed")
            signature = json.dumps({"status": desired, "blockers": blockers, "missing": all_missing, "notes": extra_notes, "validation": validation}, sort_keys=True, default=str)
            if desired == ctx["status"] and not changed and signature == previous_signature:
                break
            previous_signature = signature
            ctx["status"] = desired
        # One final rebuild with the settled status and full validation metadata.
        final_status = "failed" if not ctx["pptx_valid"] else ("partial" if blockers or all_missing or extra_notes or validation.get("valid") is False else "completed")
        ctx["status"] = final_status
        ctx["uncertainties"] = list(base_uncertainties)
        for blocker in blockers:
            _append_once(ctx["uncertainties"], blocker)
        for missing in all_missing:
            _append_once(ctx["uncertainties"], f"Contract field {missing['path']} is unfilled ({missing['reason']}); supply --extra-fields/default. Delivery is partial.")
        for note in extra_notes:
            _append_once(ctx["uncertainties"], note)
        for error in validation.get("errors", []):
            _append_once(ctx["uncertainties"], f"Contract validation {error['path']}: {error['message']}")
        validation_info = dict(validation)
        validation_info["missing_or_unfilled_fields"] = _dedupe_dicts(all_missing)
        validation_info["extra_fields_warnings"] = extra_notes
        validation_info["additional_properties_false"] = not allow_standard
        ctx["contract_validation"] = validation_info
        result, final_missing, final_notes = build_result(schema, declared_order, allow_standard, ctx, extra)
        if final_missing != all_missing or final_notes != extra_notes:
            # This is defensive; normal fixed-point convergence reaches this with
            # identical lists.  Never let a late discovery claim completed.
            all_missing = _dedupe_dicts([*all_missing, *final_missing])
            extra_notes = list(dict.fromkeys([*extra_notes, *final_notes]))
            final_status = "failed" if not ctx["pptx_valid"] else "partial"
            ctx["status"] = final_status
            result, _, _ = build_result(schema, declared_order, allow_standard, ctx, extra)
        final_validation = validate_with_jsonschema(result, schema)
        if final_validation.get("valid") is False and final_status == "completed":
            final_status = "partial"
            ctx["status"] = final_status
            _append_once(ctx["uncertainties"], "Final JSON Schema validation failed; delivery downgraded to partial.")
            result, _, _ = build_result(schema, declared_order, allow_standard, ctx, extra)
            final_validation = validate_with_jsonschema(result, schema)
        final_validation["missing_or_unfilled_fields"] = _dedupe_dicts(all_missing)
        final_validation["extra_fields_warnings"] = extra_notes
        final_validation["additional_properties_false"] = not allow_standard
        # Rebuild with final validation metadata, then validate the actual bytes'
        # object once more.  A self-reported validation field must never allow an
        # invalid strict/nested schema to remain completed.
        ctx["contract_validation"] = final_validation
        result, _, _ = build_result(schema, declared_order, allow_standard, ctx, extra)
        post_validation = validate_with_jsonschema(result, schema)
        if final_status == "completed" and post_validation.get("valid") is False:
            final_status = "partial"
            ctx["status"] = final_status
            _append_once(ctx["uncertainties"], "Final post-build JSON Schema validation failed; delivery downgraded to partial.")
            final_validation = dict(post_validation)
            final_validation["missing_or_unfilled_fields"] = _dedupe_dicts(all_missing)
            final_validation["extra_fields_warnings"] = extra_notes
            final_validation["additional_properties_false"] = not allow_standard
            ctx["contract_validation"] = final_validation
            result, _, _ = build_result(schema, declared_order, allow_standard, ctx, extra)
            post_validation = validate_with_jsonschema(result, schema)
        if final_status == "completed" and post_validation.get("valid") is False:
            raise ControlledFailure("Internal gate error: completed status with invalid output contract")
        final_validation = dict(post_validation)
        final_validation["missing_or_unfilled_fields"] = _dedupe_dicts(all_missing)
        final_validation["extra_fields_warnings"] = extra_notes
        final_validation["additional_properties_false"] = not allow_standard

        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
        print(json.dumps({
            "status": "ok",
            "result_json": str(out_path),
            "case_id": str(case_id),
            "deliverable_status": final_status,
            "pptx_exists": file_exists_nonempty(args.pptx),
            "render_ok": bool(ctx.get("render_ok")),
            "uncertainty_count": len(ctx.get("uncertainties") or []),
            "uncertainties": ctx.get("uncertainties") or [],
            "contract_validation": final_validation,
        }, ensure_ascii=False, indent=2))
        return 0
    except Exception as exc:
        tool_status = "error"
        message = f"{type(exc).__name__}: {exc}"
        try:
            schema, declared_order, allow_standard = prepare_contract(output_contract)
            failure_ctx = {
                "case_id": str(case_id), "status": "failed", "generated_at": datetime.now(timezone.utc).isoformat(),
                "deliverables": {}, "summary": {}, "sources": [], "source_provenance": [],
                "evidence_mapping": [], "changes": [], "uncertainties": [message],
                "contract_validation": {"checked": False, "valid": False, "errors": [{"path": "$", "message": message}]},
                "slide_count": None, "png_paths": [], "current_version": "unknown", "render_status": "error",
            }
            result, _, _ = build_result(schema, declared_order, allow_standard, failure_ctx, {})
            out_path.parent.mkdir(parents=True, exist_ok=True)
            out_path.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
            written = True
        except Exception as write_exc:
            written = False
            message += f"; additionally could not write result: {type(write_exc).__name__}: {write_exc}"
        print(json.dumps({
            "status": tool_status, "deliverable_status": "failed", "error": message,
            "result_json": str(out_path) if written else None, "case_id": str(case_id),
        }, ensure_ascii=False, indent=2))
        return 2


def main() -> int:
    parser = argparse.ArgumentParser(description="Assemble contract-safe /app/output/result.json.")
    parser.add_argument("--case-json", default="/input/case.json", help="Path to original /input/case.json.")
    parser.add_argument("--case-id", default=None, help="Explicit case_id fallback if case.json is absent (delivery stays partial).")
    parser.add_argument("--pptx", required=True, help="Path to final delivered .pptx file.")
    parser.add_argument("--evidence-map", default=None, help="Path to evidence_map.json.")
    parser.add_argument("--qa-report", default=None, help="Path to qa_report.json.")
    parser.add_argument("--version-ledger", default=None, help="Path to version_ledger.json.")
    parser.add_argument("--intake-report", default=None, help="Path to intake_report.json for source SHA-256/size provenance.")
    parser.add_argument("--extra-fields", default=None, help="Optional JSON file for non-core contract fields; verified core fields cannot be overridden.")
    parser.add_argument("--out", default="/app/output/result.json", help="Output result.json path.")
    args = parser.parse_args()
    return assemble(args)


if __name__ == "__main__":
    raise SystemExit(main())
