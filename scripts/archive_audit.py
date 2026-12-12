#!/usr/bin/env python3
"""Archive a self-contained, path-rebased academic PPT audit bundle.

The competition keeps /app/output but does not guarantee that /app/work remains
available. This utility copies the editable version snapshots and all textual
provenance into /app/output/audit, then rewrites ledger and rollback paths so the
archived bundle can actually be used for rollback and independent review.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import shutil
import tempfile
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def copy_file(source: Path, destination: Path) -> None:
    if not source.is_file():
        raise FileNotFoundError(str(source))
    destination.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(str(source), str(destination))


def rebase_strings(value: Any, replacements: List[tuple[str, str]]) -> Any:
    if isinstance(value, dict):
        return {key: rebase_strings(item, replacements) for key, item in value.items()}
    if isinstance(value, list):
        return [rebase_strings(item, replacements) for item in value]
    if isinstance(value, str):
        updated = value
        for old, new in replacements:
            if old and (updated == old or updated.startswith(old.rstrip("/") + "/")):
                updated = new.rstrip("/") + updated[len(old.rstrip("/")):]
        return updated
    return value


def safe_audit_path(output_dir: Path, audit_dir: Path) -> None:
    output_resolved = output_dir.resolve(strict=False)
    audit_resolved = audit_dir.resolve(strict=False)
    if audit_resolved == output_resolved or output_resolved not in audit_resolved.parents:
        raise ValueError("audit_dir must be a child of output_dir and must not be output_dir itself")
    if audit_resolved.name in {"", ".", ".."}:
        raise ValueError("Invalid audit directory name")


def archive(work_dir: Path, output_dir: Path, audit_dir: Path, pptx: Path) -> Dict[str, Any]:
    if not work_dir.is_dir():
        raise FileNotFoundError(f"Work directory not found: {work_dir}")
    if not pptx.is_file() or pptx.stat().st_size == 0:
        raise FileNotFoundError(f"Final PPTX not found or empty: {pptx}")
    safe_audit_path(output_dir, audit_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    stage = Path(tempfile.mkdtemp(prefix=".audit_stage_", dir=str(output_dir)))
    backup = output_dir / f".audit_backup_{uuid.uuid4().hex}"
    try:
        required = [
            "evidence_map.json", "evidence_map.md", "version_ledger.json",
            "rollback_manifest.json", "intake_report.json",
        ]
        for name in required:
            copy_file(work_dir / name, stage / name)

        for pattern in ("diff_*.json", "diff_*.md", "*deck_spec*.json", "*edit_ops*.json", "*extra*fields*.json"):
            for source in sorted(work_dir.glob(pattern)):
                if source.is_file():
                    copy_file(source, stage / source.name)

        versions_source = work_dir / "versions"
        if not versions_source.is_dir() or not any(versions_source.glob("*.pptx")):
            raise FileNotFoundError(f"No editable version snapshots found under {versions_source}")
        shutil.copytree(str(versions_source), str(stage / "versions"))

        extracted_source = work_dir / "extracted"
        if extracted_source.is_dir():
            shutil.copytree(str(extracted_source), str(stage / "extracted"))
        charts_source = work_dir / "rendered_charts"
        if charts_source.is_dir():
            shutil.copytree(str(charts_source), str(stage / "rendered_charts"))

        replacements = [
            (str(work_dir), str(audit_dir)),
            (str(extracted_source), str(audit_dir / "extracted")),
        ]
        ledger_path = stage / "version_ledger.json"
        ledger = json.loads(ledger_path.read_text(encoding="utf-8"))
        ledger = rebase_strings(ledger, replacements)
        for record in ledger.get("versions", []):
            if not isinstance(record, dict):
                continue
            snapshot = record.get("snapshot_path")
            if snapshot:
                snapshot_name = Path(str(snapshot)).name
                rebased_snapshot = audit_dir / "versions" / snapshot_name
                if not (stage / "versions" / snapshot_name).is_file():
                    raise FileNotFoundError(f"Ledger snapshot was not archived: {snapshot_name}")
                record["snapshot_path"] = str(rebased_snapshot)
            record["output_path"] = str(pptx)
            for key in ("diff_json", "diff_md"):
                value = record.get(key)
                if value:
                    candidate = stage / Path(str(value)).name
                    record[key] = str(audit_dir / candidate.name) if candidate.is_file() else None
        ledger["audit_directory"] = str(audit_dir)
        ledger["archived_at"] = datetime.now(timezone.utc).isoformat()
        ledger_path.write_text(json.dumps(ledger, ensure_ascii=False, indent=2), encoding="utf-8")

        rollback = {
            "current_version": ledger.get("current_version"),
            "work_dir": str(audit_dir),
            "available_versions": [],
            "rollback_events": ledger.get("rollback_events", []),
        }
        for record in ledger.get("versions", []):
            version = str(record.get("version"))
            rollback["available_versions"].append(
                {
                    "version": version,
                    "snapshot_path": record.get("snapshot_path"),
                    "pptx_sha256": record.get("pptx_sha256"),
                    "rollback_command": (
                        f'python "$SKILL_DIR/scripts/edit_deck.py" --rollback '
                        f'--work-dir "{audit_dir}" --to-version "{version}" --out-pptx "{pptx}"'
                    ),
                }
            )
        (stage / "rollback_manifest.json").write_text(
            json.dumps(rollback, ensure_ascii=False, indent=2), encoding="utf-8"
        )

        # Rebase manifest and spec/ops paths where those files contain absolute
        # work-directory paths. Evidence and QA files remain byte-identical so
        # their recorded hashes stay valid.
        for path in stage.rglob("*.json"):
            if path.name in {"evidence_map.json", "version_ledger.json", "rollback_manifest.json"}:
                continue
            try:
                data = json.loads(path.read_text(encoding="utf-8"))
            except Exception:
                continue
            rebased = rebase_strings(data, replacements)
            if rebased != data:
                path.write_text(json.dumps(rebased, ensure_ascii=False, indent=2), encoding="utf-8")

        entries: List[Dict[str, Any]] = []
        for path in sorted(stage.rglob("*")):
            if path.is_file():
                entries.append(
                    {
                        "relative_path": str(path.relative_to(stage)).replace(os.sep, "/"),
                        "size_bytes": path.stat().st_size,
                        "sha256": sha256_file(path),
                    }
                )
        archive_manifest = {
            "status": "ok",
            "generated_at": datetime.now(timezone.utc).isoformat(),
            "pptx_path": str(pptx),
            "pptx_sha256": sha256_file(pptx),
            "file_count": len(entries),
            "files": entries,
            "notes": [
                "Runtime audit archive; binary version snapshots are allowed under /app/output.",
                "Evidence and QA identity remains bound by PPTX SHA-256; re-run QA after any later edit or rollback.",
            ],
        }
        (stage / "archive_manifest.json").write_text(
            json.dumps(archive_manifest, ensure_ascii=False, indent=2), encoding="utf-8"
        )

        if audit_dir.exists():
            os.replace(str(audit_dir), str(backup))
        try:
            os.replace(str(stage), str(audit_dir))
        except Exception:
            if backup.exists() and not audit_dir.exists():
                os.replace(str(backup), str(audit_dir))
            raise
        if backup.exists():
            shutil.rmtree(str(backup))
        return {
            "status": "ok",
            "audit_dir": str(audit_dir),
            "archive_manifest": str(audit_dir / "archive_manifest.json"),
            "file_count": len(entries) + 1,
            "current_version": ledger.get("current_version"),
            "pptx_sha256": archive_manifest["pptx_sha256"],
        }
    finally:
        if stage.exists():
            shutil.rmtree(str(stage))
        if backup.exists() and audit_dir.exists():
            shutil.rmtree(str(backup))


def main() -> int:
    parser = argparse.ArgumentParser(description="Archive and path-rebase a self-contained PPT audit bundle.")
    parser.add_argument("--work-dir", default="/app/work")
    parser.add_argument("--output-dir", default="/app/output")
    parser.add_argument("--audit-dir", default=None, help="Default: <output-dir>/audit")
    parser.add_argument("--pptx", default="/app/output/presentation.pptx")
    args = parser.parse_args()
    output_dir = Path(args.output_dir)
    audit_dir = Path(args.audit_dir) if args.audit_dir else output_dir / "audit"
    try:
        result = archive(work_dir=Path(args.work_dir), output_dir=output_dir, audit_dir=audit_dir, pptx=Path(args.pptx))
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return 0
    except Exception as exc:
        print(json.dumps({"status": "error", "error_type": type(exc).__name__, "error": str(exc)}, ensure_ascii=False, indent=2))
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
