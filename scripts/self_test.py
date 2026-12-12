#!/usr/bin/env python3
"""
End-to-End Local Self-Test Suite for Academic PPT Generation & Editing Skill.

Creates synthetic inputs (template .pptx, CSV table, PNG figure, Markdown excerpt,
case.json with output_contract) inside an isolated temporary directory, runs all
7 pipeline scripts end-to-end, asserts invariance/rollback/QA/contract invariants,
and leaves zero binary artifacts inside the Skill submission directory.
"""

from __future__ import annotations

import hashlib
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches
from jsonschema import validate as jsonschema_validate


def run_step(cmd: list[str], allow_error: bool = False) -> dict:
    proc = subprocess.run(cmd, capture_output=True, text=True, check=False)
    if proc.returncode != 0 and allow_error:
        return json.loads(proc.stdout)
    if proc.returncode != 0:
        diagnostic = ""
        if "--out-dir" in cmd:
            candidate = Path(cmd[cmd.index("--out-dir") + 1]) / "qa_report.json"
            if candidate.exists():
                report = json.loads(candidate.read_text(encoding="utf-8"))
                diagnostic = "\nQA ISSUES:\n" + json.dumps(report.get("issues", []), ensure_ascii=False, indent=2)
        raise RuntimeError(
            f"Command failed ({proc.returncode}): {' '.join(cmd)}\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}{diagnostic}"
        )
    return json.loads(proc.stdout)


def sha256_file(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def create_synthetic_inputs(input_dir: Path) -> None:
    input_dir.mkdir(parents=True, exist_ok=True)

    # 1. Synthetic 16:9 template with 1 dummy slide
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    s0 = prs.slides.add_slide(prs.slide_layouts[0])
    if s0.shapes.title:
        s0.shapes.title.text = "Template Cover Sample"
    prs.save(str(input_dir / "template.pptx"))

    # 2. Synthetic CSV table
    (input_dir / "metrics.csv").write_text(
        "Model,MAE_meV,Memory_GB,Latency_ms\n"
        "Full-Attention,1.84,21.6,142.5\n"
        "k-NN,2.11,9.4,71.2\n"
        "RGSA,1.79,8.2,64.8\n",
        encoding="utf-8",
    )

    # 3. Synthetic paper excerpt
    (input_dir / "paper.md").write_text(
        "# Adaptive Sparse Attention for Long-Context Molecular Graphs\n"
        "Full attention scales O(N^2) for N > 4096 atoms.\n"
        "RGSA uses r_c = 6.5 A and K = 16 virtual anchors.\n"
        "On QM-Large (N = 5200), across 5 random seeds, RGSA achieves 1.79 meV/atom MAE (vs 1.84, p = 0.0042), "
        "8.2 GB memory (62.0% reduction from 21.6 GB), and 64.8 ms latency (54.5% reduction from 142.5 ms).\n"
        "Figure 1 (Fig. 1) shows the RGSA architecture; Table 1 reports the QM-Large benchmark. "
        "Fig. 2 (force-field trajectory curves) is referenced in the full manuscript.\n"
        "Limitation: cutoffs beyond 12.0 A are unevaluated.\n",
        encoding="utf-8",
    )

    # 4. Synthetic PNG figure (requires Pillow)
    try:
        from PIL import Image, ImageDraw  # type: ignore

        im = Image.new("RGB", (800, 450), (245, 248, 252))
        draw = ImageDraw.Draw(im)
        draw.rectangle([40, 40, 760, 410], outline=(31, 58, 95), width=4)
        draw.rectangle([120, 120, 260, 360], fill=(70, 130, 180))
        draw.rectangle([340, 210, 480, 360], fill=(46, 139, 87))
        draw.rectangle([560, 250, 700, 360], fill=(31, 58, 95))
        im.save(str(input_dir / "fig1_architecture.png"))
    except Exception:
        pass

    # 5. Synthetic case.json with output_contract
    case_json = {
        "case_id": "self-test-synthetic-001",
        "audience": "peer_conference",
        "duration_minutes": 5,
        "target_slide_count": 5,
        "output_contract": {
            "required_fields": [
                "case_id",
                "status",
                "deliverables",
                "summary",
                "sources",
                "evidence_mapping",
                "changes",
                "uncertainties",
                "custom_contract_probe",
            ]
        },
    }
    (input_dir / "case.json").write_text(json.dumps(case_json, indent=2), encoding="utf-8")
    (input_dir / "task.md").write_text(
        "Generate a 5-slide academic deck from paper.md and metrics.csv using template.pptx, then apply 1 local edit round.",
        encoding="utf-8",
    )


def main() -> int:
    skill_dir = Path(__file__).resolve().parent.parent
    scripts_dir = skill_dir / "scripts"
    py = sys.executable

    with tempfile.TemporaryDirectory(prefix="academic_ppt_selftest_") as tmp:
        root = Path(tmp)
        input_dir = root / "input"
        work_dir = root / "work"
        output_dir = root / "output"
        create_synthetic_inputs(input_dir)

        # Stage 1: inspect_workspace (with SHA-256 inventory + early result.json bootstrap)
        r1 = run_step(
            [
                py,
                str(scripts_dir / "inspect_workspace.py"),
                "--input-dir",
                str(input_dir),
                "--work-dir",
                str(work_dir),
                "--output-dir",
                str(output_dir),
                "--bootstrap-result",
                str(output_dir / "result.json"),
            ]
        )
        assert r1["case_id"] == "self-test-synthetic-001"
        assert r1["has_pptx_lib"] is True
        boot_doc = json.loads((output_dir / "result.json").read_text(encoding="utf-8"))
        assert boot_doc["status"] == "in_progress"
        assert "custom_contract_probe" in boot_doc
        intake_doc = json.loads((work_dir / "intake_report.json").read_text(encoding="utf-8"))
        assert all(f.get("sha256") and len(f["sha256"]) == 64 for f in intake_doc["input_files"])

        # Stage 2a: extract_sources
        r2a = run_step(
            [
                py,
                str(scripts_dir / "extract_sources.py"),
                "--input-dir",
                str(input_dir),
                "--out-dir",
                str(work_dir / "extracted"),
            ]
        )
        assert r2a["table_count"] == 1

        # Stage 2b: inspect_pptx
        r2b = run_step(
            [
                py,
                str(scripts_dir / "inspect_pptx.py"),
                "--pptx",
                str(input_dir / "template.pptx"),
                "--out",
                str(work_dir / "template_profile.json"),
            ]
        )
        assert r2b["layout_count"] >= 2

        # Stage 3a: build_deck (5 slides: title, method+image, results+table, chart, limitations)
        fig_exists = (input_dir / "fig1_architecture.png").exists()
        deck_spec = {
            "meta": {
                "case_id": "self-test-synthetic-001",
                "title": "Adaptive Sparse Attention for Long-Context Molecular Graphs",
                "authors": "A. Lin, B. Zhao",
                "affiliation": "Synthetic Lab",
                "date": "2026",
                "audience": "peer_conference",
                "duration_minutes": 5,
                "target_slide_count": 5,
                "paper_type": "empirical",
                "language": "en-US",
            },
            "slides": [
                {
                    "slide_id": "S01_title",
                    "role": "title",
                    "title": "Adaptive Sparse Attention for Long-Context Molecular Graphs",
                    "subtitle": "54.5% Lower Latency & 62.0% Lower Memory on QM-Large",
                    "speaker_notes": "Opening title slide.",
                    "estimated_seconds": 20,
                    "evidence_refs": [
                        {"source_file": "paper.md", "locator": "Header", "claim_or_fact": "Title", "exact_values": ["54.5%", "62.0%"]}
                    ],
                },
                {
                    "slide_id": "S02_method",
                    "role": "method_overview",
                    "title": "RGSA Combines 6.5 A Local Cutoffs with 16 Virtual Anchors",
                    "process_steps": [
                        {"step": "1", "title": "3D Cutoff", "detail": "r_c = 6.5 A local graph"},
                        {"step": "2", "title": "Virtual Anchors", "detail": "K = 16 global tokens"},
                        {"step": "3", "title": "Sparse Fusion", "detail": "Linear O(N) scaling"},
                    ],
                    "bullets": [
                        "Full attention scales O(N^2) and OOMs above 4096 atoms.",
                        "Local branch uses 3D cutoff radius r_c = 6.5 A.",
                        "Global branch adds K = 16 learnable virtual anchors.",
                    ],
                    "visual": (
                        {
                            "kind": "image_file",
                            "path": str(input_dir / "fig1_architecture.png"),
                            "provenance": "original_figure_crop",
                            "source_label": "Fig. 1",
                            "caption": "RGSA architecture schematic (synthetic test figure).",
                        }
                        if fig_exists
                        else None
                    ),
                    "key_takeaway": "Separating local 6.5 A neighborhoods from 16 global anchors eliminates O(N^2) OOM.",
                    "citation_footer": "Source: paper.md",
                    "notes": {
                        "transition": "Move from scaling bottleneck to RGSA architecture.",
                        "emphasis": "Highlight r_c = 6.5 A and K = 16 exact parameters.",
                        "backup_qa": "Anchor count K=16 ablations are discussed if asked.",
                    },
                    "estimated_seconds": 70,
                    "evidence_refs": [
                        {"source_file": "paper.md", "locator": "Lines 2-3", "claim_or_fact": "r_c = 6.5 A, K = 16", "exact_values": ["4096", "6.5", "16"]}
                    ],
                },
                {
                    "slide_id": "S03_results",
                    "role": "main_results",
                    "title": "RGSA Cuts Latency to 64.8 ms While Lowering MAE to 1.79 meV/atom",
                    "kpi_cards": [
                        {"value": "1.79 meV", "label": "Energy MAE", "detail": "vs 1.84 baseline (p=0.0042)"},
                        {"value": "62.0%", "label": "Peak GPU Memory Reduction", "detail": "21.6 GB -> 8.2 GB"},
                        {"value": "54.5%", "label": "Inference Latency Reduction", "detail": "142.5 ms -> 64.8 ms"},
                    ],
                    "bullets": [
                        "QM-Large (N = 5200): MAE drops 1.84 -> 1.79 meV/atom (p = 0.0042).",
                        "Memory drops 21.6 GB -> 8.2 GB (62.0% reduction).",
                    ],
                    "visual": {
                        "kind": "native_table",
                        "provenance": "native_table_from_source",
                        "source_label": "Table 1",
                        "caption": "QM-Large benchmark from metrics.csv.",
                        "table_data": {
                            "headers": ["Model", "MAE (meV)", "Memory (GB)", "Latency (ms)"],
                            "rows": [
                                ["Full-Attention", "1.84", "21.6", "142.5"],
                                ["k-NN", "2.11", "9.4", "71.2"],
                                ["RGSA (Ours)", "1.79", "8.2", "64.8"],
                            ],
                        },
                    },
                    "key_takeaway": "RGSA improves accuracy while cutting both memory and latency by more than half.",
                    "citation_footer": "Source: metrics.csv",
                    "speaker_notes": "Walk through Table 1 exact numbers.",
                    "estimated_seconds": 85,
                    "evidence_refs": [
                        {"source_file": "metrics.csv", "locator": "All rows", "claim_or_fact": "Benchmark metrics", "exact_values": ["1.84", "1.79", "21.6", "8.2", "142.5", "64.8"]}
                    ],
                },
                {
                    "slide_id": "S04_chart",
                    "role": "ablation_analysis",
                    "title": "Native Editable Chart Replotted Verbatim from metrics.csv",
                    "visual": {
                        "kind": "native_chart",
                        "provenance": "replotted_from_exact_table",
                        "source_label": "Table 1 (metrics.csv)",
                        "caption": "Inference latency (ms) across baselines.",
                        "chart_data": {
                            "chart_type": "column_clustered",
                            "categories": ["Full-Attention", "k-NN", "RGSA"],
                            "series": [{"name": "Latency (ms)", "values": [142.5, 71.2, 64.8]}],
                            "unit": "ms",
                        },
                    },
                    "citation_footer": "Source: metrics.csv",
                    "speaker_notes": "Visualizes latency reduction from 142.5 ms to 64.8 ms.",
                    "estimated_seconds": 65,
                    "evidence_refs": [
                        {"source_file": "metrics.csv", "locator": "Latency_ms col", "claim_or_fact": "Exact latency values", "exact_values": ["142.5", "71.2", "64.8"]}
                    ],
                },
                {
                    "slide_id": "S05_limitations",
                    "role": "limitations",
                    "title": "Scope Boundaries & Honest Missing-Figure Handling",
                    "bullets": [
                        "Cutoffs beyond 12.0 A on disordered solvent interfaces remain untested.",
                        "Trajectory curve figure is not in input and is not fabricated.",
                    ],
                    "visual": {
                        "kind": "placeholder_missing",
                        "provenance": "missing_source_flagged",
                        "source_label": "Fig. 2 (missing)",
                        "caption": "Honest missing-figure disclosure.",
                    },
                    "citation_footer": "Source: paper.md",
                    "speaker_notes": "Close transparently on limitations.",
                    "estimated_seconds": 60,
                    "evidence_refs": [
                        {"source_file": "paper.md", "locator": "Line 5", "claim_or_fact": "12.0 A limitation", "exact_values": ["12.0"]}
                    ],
                    "uncertainties": ["Fig. 2 not provided in synthetic test input."],
                },
            ],
        }
        spec_path = work_dir / "deck_spec.json"
        spec_path.write_text(json.dumps(deck_spec, indent=2), encoding="utf-8")

        final_pptx = output_dir / "presentation.pptx"
        r3a = run_step(
            [
                py,
                str(scripts_dir / "build_deck.py"),
                "--spec",
                str(spec_path),
                "--template",
                str(input_dir / "template.pptx"),
                "--out-pptx",
                str(final_pptx),
                "--work-dir",
                str(work_dir),
            ]
        )
        assert r3a["slide_count"] == 5
        assert r3a["template_mode"] == "template"
        v1_hash = sha256_file(Path(r3a["snapshot_v1"]))

        # Explicit template paths must never fall back silently to a blank master.
        missing_template_out = work_dir / "missing_template_should_not_exist.pptx"
        missing_template_proc = subprocess.run(
            [
                py, str(scripts_dir / "build_deck.py"), "--spec", str(spec_path),
                "--template", str(input_dir / "does_not_exist.pptx"),
                "--out-pptx", str(missing_template_out),
                "--work-dir", str(work_dir / "missing_template_work"),
            ],
            capture_output=True, text=True, check=False,
        )
        assert missing_template_proc.returncode != 0
        assert "TEMPLATE_NOT_FOUND" in missing_template_proc.stdout
        assert not missing_template_out.exists()

        # Render the actual v1 deck. The final QA will compare this PDF with the
        # actually edited v2 deck, rather than with unrelated synthetic PDFs.
        baseline_qa = run_step(
            [
                py, str(scripts_dir / "verify_deck.py"), "--pptx", str(final_pptx),
                "--out-dir", str(work_dir / "baseline_qa"), "--target-slides", "5",
                "--duration-minutes", "5", "--evidence-map", str(work_dir / "evidence_map.json"),
                "--source-dir", str(work_dir / "extracted"), "--deadline-seconds", "180",
            ]
        )
        assert baseline_qa["render_status"] == "ok", baseline_qa
        assert baseline_qa["pdf_page_count"] == baseline_qa["png_count"] == 5

        # Stage 3b-0: Negative test - Protected-Token Guard MUST block unauthorized numeric rounding (1.84 -> 1.8)
        bad_ops = {
            "edit_round": "blocked_rounding_attempt",
            "rationale": "Attempt to silently round 1.84 to 1.8 without allow_fact_change",
            "operations": [
                {
                    "op": "replace_substring",
                    "slide_index": 3,
                    "placeholder_idx": 1,
                    "old_text": "1.84",
                    "new_text": "1.8",
                    "reason": "Cosmetic shortening (should be blocked!)",
                }
            ],
        }
        bad_ops_path = work_dir / "bad_edit_ops.json"
        bad_ops_path.write_text(json.dumps(bad_ops, indent=2), encoding="utf-8")
        bad_proc = subprocess.run(
            [
                py,
                str(scripts_dir / "edit_deck.py"),
                "--in-pptx",
                str(final_pptx),
                "--ops",
                str(bad_ops_path),
                "--out-pptx",
                str(work_dir / "should_not_exist.pptx"),
                "--work-dir",
                str(work_dir),
            ],
            capture_output=True,
            text=True,
            check=False,
        )
        assert bad_proc.returncode == 3, f"Expected Protected-Token Guard exit 3, got {bad_proc.returncode}: {bad_proc.stdout}"
        assert "PROTECTED_TOKEN_BLOCKED" in bad_proc.stdout

        # Stage 3b: surgical local edit (touch ONLY Slide 2 and Slide 3; Slides 1, 4, 5 must be untouched!)
        edit_ops = {
            "edit_round": "v1_to_v2_surgical",
            "rationale": "Compress Slide 2 bullets, apply replace_substring & move_resize_shape on Slide 3 while keeping Slides 1, 4, 5 untouched.",
            "operations": [
                {
                    "op": "replace_bullets",
                    "slide_index": 2,
                    "bullets": [
                        "O(N^2) attention OOMs for N > 4096 atoms.",
                        "Local 3D cutoff: r_c = 6.5 A.",
                        "Global virtual anchors: K = 16.",
                    ],
                    "preserve_run_style": True,
                    "reason": "Tighten Slide 2 wording for 5-minute pace while preserving exact numbers.",
                    "evidence_ref": "paper.md Lines 2-3",
                },
                {
                    "op": "replace_substring",
                    "slide_index": 3,
                    "placeholder_idx": 1,
                    "old_text": "Memory drops 21.6 GB -> 8.2 GB (62.0% reduction).",
                    "new_text": "Peak memory drops 21.6 GB -> 8.2 GB (62.0% lower).",
                    "preserve_run_style": True,
                    "reason": "Exact substring phrasing refinement with all numbers preserved.",
                    "evidence_ref": "paper.md Line 4",
                },
                {
                    "op": "move_resize_shape",
                    "slide_index": 3,
                    "placeholder_idx": 1,
                    "dy_in": 0.05,
                    "reason": "Micro-adjust Slide 3 body box vertical alignment within bounds.",
                },
                {
                    "op": "update_notes",
                    "slide_index": 3,
                    "new_text": "[Role: main_results | Est: 85s]\nUpdated note: emphasize p = 0.0042 across 5 seeds.",
                    "allow_fact_change": True,
                    "reason": "Intentionally replace the note's evidence scope with the exact p-value and seed count stated in paper.md Line 4.",
                    "evidence_ref": "paper.md Line 4: RGSA achieves 1.79 meV/atom MAE (vs 1.84, p = 0.0042) across the synthetic 5-seed benchmark.",
                },
            ],
        }
        ops_path = work_dir / "edit_ops.json"
        ops_path.write_text(json.dumps(edit_ops, indent=2), encoding="utf-8")

        r3b = run_step(
            [
                py,
                str(scripts_dir / "edit_deck.py"),
                "--in-pptx",
                str(final_pptx),
                "--ops",
                str(ops_path),
                "--out-pptx",
                str(final_pptx),
                "--work-dir",
                str(work_dir),
            ]
        )
        assert r3b["invariance_checks"]["master_xml_preserved"] is True
        assert r3b["invariance_checks"]["untouched_slides_preserved"] is True

        # Roll back the actual delivery to v1, verify all version-bound metadata,
        # then restore v2 and require byte-identical recovery of the edited deck.
        v2_hash = sha256_file(final_pptx)
        run_step(
            [
                py, str(scripts_dir / "edit_deck.py"), "--rollback",
                "--work-dir", str(work_dir), "--to-version", "v1",
                "--out-pptx", str(final_pptx),
            ]
        )
        assert sha256_file(final_pptx) == v1_hash, "Rollback v1 mismatch!"
        rolled_ledger = json.loads((work_dir / "version_ledger.json").read_text(encoding="utf-8"))
        rolled_evidence = json.loads((work_dir / "evidence_map.json").read_text(encoding="utf-8"))
        assert rolled_ledger["current_version"] == "v1"
        assert rolled_evidence["pptx_sha256"] == v1_hash
        run_step(
            [
                py, str(scripts_dir / "edit_deck.py"), "--rollback",
                "--work-dir", str(work_dir), "--to-version", "v2",
                "--out-pptx", str(final_pptx),
            ]
        )
        assert sha256_file(final_pptx) == v2_hash, "Restore v2 mismatch!"
        restored_evidence = json.loads((work_dir / "evidence_map.json").read_text(encoding="utf-8"))
        assert restored_evidence["pptx_sha256"] == v2_hash
        evidence_schema = json.loads((skill_dir / "references" / "schemas" / "evidence_map.schema.json").read_text(encoding="utf-8"))
        jsonschema_validate(restored_evidence, evidence_schema)

        # Stage 4: render the actual edited deck and compare it with the actual
        # v1 baseline. Only slides 2 and 3 are allowed to differ visually.
        extra_verify_args: list[str] = [
            "--duration-minutes", "5",
            "--before-pdf", str(work_dir / "baseline_qa" / "render" / "presentation.pdf"),
            "--allow-visual-slides", "2,3",
            "--deadline-seconds", "240",
        ]

        r4 = run_step(
            [
                py,
                str(scripts_dir / "verify_deck.py"),
                "--pptx",
                str(final_pptx),
                "--out-dir",
                str(output_dir / "qa"),
                "--target-slides",
                "5",
                "--evidence-map",
                str(work_dir / "evidence_map.json"),
                "--source-dir",
                str(work_dir / "extracted"),
                *extra_verify_args,
            ]
        )
        assert r4["error_count"] == 0, f"Unexpected structural errors: {r4}"
        assert r4["pixel_scope_status"] == "pass", f"Expected actual-deck pixel scope pass, got {r4}"
        assert r4["pptx_sha256"] == v2_hash
        assert r4["pdf_page_count"] == r4["png_count"] == 5

        # Positive test: grounded Fig./Table citations must NOT be flagged as missing
        qa_doc = json.loads((output_dir / "qa" / "qa_report.json").read_text(encoding="utf-8"))
        assert not any(
            i["code"] == "CITATION_NOT_IN_SOURCE" for i in qa_doc["issues"]
        ), f"Grounded citations were wrongly flagged: {qa_doc['issues']}"

        # Negative test: a fabricated Fig. 99 citation MUST be flagged
        fake_spec = {
            "meta": {"case_id": "citation-negative", "title": "Fake", "audience": "peer_conference", "language": "en-US"},
            "slides": [
                {
                    "slide_id": "S01",
                    "role": "main_results",
                    "title": "Result Cites Fig. 99",
                    "bullets": ["As shown in Fig. 99, the metric improves."],
                    "evidence_refs": [{"source_file": "paper.md", "locator": "n/a", "claim_or_fact": "synthetic negative test", "exact_values": []}],
                }
            ],
        }
        fake_spec_path = work_dir / "fake_citation_spec.json"
        fake_spec_path.write_text(json.dumps(fake_spec), encoding="utf-8")
        fake_pptx = work_dir / "fake_citation.pptx"
        run_step(
            [
                py,
                str(scripts_dir / "build_deck.py"),
                "--spec",
                str(fake_spec_path),
                "--out-pptx",
                str(fake_pptx),
                "--work-dir",
                str(work_dir / "fake_citation_work"),
            ]
        )
        run_step(
            [
                py,
                str(scripts_dir / "verify_deck.py"),
                "--pptx",
                str(fake_pptx),
                "--out-dir",
                str(work_dir / "fake_citation_qa"),
                "--source-dir",
                str(input_dir),
            ]
        )
        neg_qa = json.loads((work_dir / "fake_citation_qa" / "qa_report.json").read_text(encoding="utf-8"))
        assert any(
            i["code"] == "CITATION_NOT_IN_SOURCE" for i in neg_qa["issues"]
        ), "Fabricated Fig. 99 was not flagged by citation existence audit!"

        # Stage 5: assemble_result (with --intake-report for source SHA-256 provenance)
        extra_fields_path = work_dir / "extra_contract_fields.json"
        extra_fields_path.write_text(
            json.dumps({"custom_contract_probe": "synthetic_contract_probe_populated"}, indent=2),
            encoding="utf-8",
        )
        archive_result = run_step(
            [
                py, str(scripts_dir / "archive_audit.py"), "--work-dir", str(work_dir),
                "--output-dir", str(output_dir), "--pptx", str(final_pptx),
            ]
        )
        assert archive_result["status"] == "ok"
        archived_ledger = json.loads((output_dir / "audit" / "version_ledger.json").read_text(encoding="utf-8"))
        assert all(
            Path(record["snapshot_path"]).is_file()
            and str(output_dir / "audit") in record["snapshot_path"]
            for record in archived_ledger["versions"]
        )
        r5 = run_step(
            [
                py,
                str(scripts_dir / "assemble_result.py"),
                "--case-json",
                str(input_dir / "case.json"),
                "--pptx",
                str(final_pptx),
                "--evidence-map",
                str(output_dir / "audit" / "evidence_map.json"),
                "--qa-report",
                str(output_dir / "qa" / "qa_report.json"),
                "--version-ledger",
                str(output_dir / "audit" / "version_ledger.json"),
                "--intake-report",
                str(output_dir / "audit" / "intake_report.json"),
                "--extra-fields",
                str(extra_fields_path),
                "--out",
                str(output_dir / "result.json"),
            ]
        )
        res_doc = json.loads((output_dir / "result.json").read_text(encoding="utf-8"))
        assert res_doc["case_id"] == "self-test-synthetic-001"
        assert res_doc["custom_contract_probe"] == "synthetic_contract_probe_populated"
        assert r5["deliverable_status"] == "completed", r5
        assert len(res_doc.get("source_provenance") or []) >= 4, "source_provenance missing!"

        # A QA report for v2 must never authenticate a subsequently changed PPTX.
        stale_pptx = work_dir / "stale_qa_probe.pptx"
        stale_prs = Presentation(str(final_pptx))
        stale_prs.slides[0].shapes.title.text = "Changed after QA; old previews must not authenticate this file"
        stale_prs.save(str(stale_pptx))
        stale_result_path = work_dir / "stale_qa_result.json"
        stale_result = run_step(
            [
                py, str(scripts_dir / "assemble_result.py"), "--case-json", str(input_dir / "case.json"),
                "--pptx", str(stale_pptx), "--evidence-map", str(work_dir / "evidence_map.json"),
                "--qa-report", str(output_dir / "qa" / "qa_report.json"),
                "--version-ledger", str(work_dir / "version_ledger.json"),
                "--intake-report", str(work_dir / "intake_report.json"),
                "--extra-fields", str(extra_fields_path), "--out", str(stale_result_path),
            ]
        )
        assert stale_result["deliverable_status"] != "completed", stale_result
        stale_doc = json.loads(stale_result_path.read_text(encoding="utf-8"))
        assert any("hash" in item.lower() or "mismatch" in item.lower() for item in stale_doc.get("uncertainties", []))

        # Optional local synthetic baseline-vs-skill comparison (--benchmark-comparison)
        comparison = None
        if "--benchmark-comparison" in sys.argv:
            # Build a naive ad-hoc baseline deck (blank presentation, no template lock, generic titles,
            # no speaker notes, no evidence map, silent rounding 1.84 -> 1.8) and audit it with verify_deck.py
            naive_pptx = work_dir / "naive_baseline.pptx"
            nprs = Presentation()
            s1 = nprs.slides.add_slide(nprs.slide_layouts[0])
            s1.shapes.title.text = "Adaptive Sparse Attention"
            s2 = nprs.slides.add_slide(nprs.slide_layouts[1])
            s2.shapes.title.text = "Results"
            s2.placeholders[1].text = "MAE improves from 1.8 to 1.79 (see Fig. 99)."
            nprs.save(str(naive_pptx))
            naive_qa = run_step(
                [
                    py,
                    str(scripts_dir / "verify_deck.py"),
                    "--pptx",
                    str(naive_pptx),
                    "--out-dir",
                    str(work_dir / "naive_qa"),
                    "--target-slides",
                    "5",
                    "--source-dir",
                    str(input_dir),
                    "--skip-render",
                ],
                allow_error=True,
            )
            assert naive_qa["error_count"] > 0
            comparison = {
                "notice": "LOCAL SYNTHETIC COMPARISON ONLY (NOT OFFICIAL PLATFORM CASE RESULTS)",
                "naive_baseline": {
                    "qa_error_count": naive_qa["error_count"],
                    "qa_warning_count": naive_qa["warning_count"],
                    "template_master_locked": False,
                    "protected_token_guard": False,
                    "evidence_map_emitted": False,
                    "version_diff_and_rollback": False,
                },
                "academic_ppt_skill": {
                    "qa_error_count": r4["error_count"],
                    "qa_warning_count": r4["warning_count"],
                    "template_master_locked": True,
                    "protected_token_guard": True,
                    "evidence_map_emitted": True,
                    "version_diff_and_rollback": True,
                },
            }

        summary = {
            "self_test_status": "ALL_PASSED",
            "slide_count": 5,
            "template_missing_rejected": True,
            "actual_deck_baseline_rendered": baseline_qa["render_status"] == "ok",
            "layout_bounds_and_overlap_errors": sum(
                1 for issue in qa_doc["issues"]
                if issue.get("severity") == "ERROR" and issue.get("code") in {"SHAPE_OVERLAP", "SHAPE_OUT_OF_BOUNDS"}
            ),
            "input_sha256_and_bootstrap": True,
            "protected_token_guard_blocked_rounding": True,
            "master_xml_preserved": r3b["invariance_checks"]["master_xml_preserved"],
            "untouched_slides_preserved": r3b["invariance_checks"]["untouched_slides_preserved"],
            "rollback_byte_exact": True,
            "qa_structural_status": r4["overall_structural_status"],
            "qa_error_count": r4["error_count"],
            "qa_warning_count": r4["warning_count"],
            "pixel_scope_status": r4.get("pixel_scope_status"),
            "render_status": r4["render_status"],
            "pdf_page_count": r4["pdf_page_count"],
            "png_count": r4["png_count"],
            "evidence_hash_matches_current_pptx": restored_evidence["pptx_sha256"] == r4["pptx_sha256"],
            "stale_qa_rejected": stale_result["deliverable_status"] != "completed",
            "self_contained_audit_archive": archive_result["status"] == "ok",
            "citation_existence_audit": True,
            "deliverable_status": r5["deliverable_status"],
            "contract_fields_preserved": True,
        }
        if comparison is not None:
            summary["local_synthetic_comparison"] = comparison
        print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
