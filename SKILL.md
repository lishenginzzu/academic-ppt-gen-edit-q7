---
name: academic-ppt-gen-edit
description: Generate, locally edit, insert verified figures/tables into, and iteratively refine editable academic PowerPoint (.pptx) presentations from research papers, data tables, templates, or starting decks, while preserving slide masters, slide-level evidence provenance, real PDF/PNG rendering, and traceable version diffs with rollback. Use whenever the user or task asks to create an academic presentation (group meeting, proposal, mid-term, thesis defense, conference talk, grant review) or perform targeted edits, audience/language rewrites, figure insertions, or multi-round iterations on an existing academic .pptx deck.
---

# Academic PPT Generation & Surgical Editing Skill

This Skill provides a deterministic, evidence-grounded 6-stage pipeline and bundled Python CLI toolset (`scripts/`) for generating and surgically editing academic `.pptx` decks under strict template, scientific-fact, rendering, and version-traceability constraints.

## Scope & Boundaries
- **In Scope**: Academic slide planning and generation from real research materials (PDF, Markdown, CSV/XLSX tables, figures); template-locked `.pptx` assembly; surgical local editing (compress/expand, audience/language rewrite, figure/table update, slide reorder/insert/delete) with master & untouched-slide invariance verification; real PDF/PNG rendering and layout QA; slide-level evidence mapping; version diffing and rollback; contract-safe `result.json` output.
- **Out of Scope**: Literature surveys beyond provided materials, inventing custom statistical/visualization algorithms from unprovided raw data, standalone manuscript polishing, or PowerPoint application development.
- **Hard Truthfulness Rules**:
  1. Read actual files in `/input` (actual PDFs, CSV/XLSX tables, templates, starting decks). Never guess content from domain labels or filenames.
  2. Copy exact numbers, units, symbols, and figure/table IDs verbatim. Never round casually (`94.37%` must not become `94%`) and never fabricate missing data or synthetic curves.
  3. Never claim PDF/PNG rendering succeeded unless LibreOffice + PNG rasterization actually produced non-empty files on disk.
  4. Preserve every original field of `/input/case.json`'s `output_contract` and `case_id` in `/app/output/result.json`.

## Execution Budget & Early-Checkpoint Strategy (Harbor Runtime)
Default runtime limits: **64 model requests, 900 seconds, 16384 tokens/response**.
- **Turns 1–3**: Run Stage 1 (`inspect_workspace.py`) + Stage 2 (`extract_sources.py` & `inspect_pptx.py`).
- **Turns 4–12**: Read extracted source text/tables + template profile, author declarative `deck_spec.json` (or `edit_ops.json`), and build/edit `v1` deck.
- **Turns 13–18**: Run Stage 4 (`verify_deck.py`) to render PDF/PNG + contact sheet and inspect QA issues; fix any layout/overflow/evidence issues via `edit_deck.py` (`v2`).
- **Turn ~20 (Early Checkpoint)**: Run Stage 5 (`assemble_result.py`) to write a valid, contract-compliant `/app/output/result.json` and copy final `.pptx`, `.pdf`, `.png`s, `evidence_map.json`, `version_ledger.json`, and `qa_report.json` to `/app/output`.
- **Remaining Budget**: Perform requested multi-round edits, visual polish, and re-verify before final handoff.

---

## Deterministic 6-Stage Workflow

Assume `SKILL_DIR` is `/skills/weekly-skill` inside the Harbor container (or the Skill root directory locally).

### Stage 1: Workspace, Contract & Environment Intake (with Early Bootstrap)
Inspect `/input/case.json`, `task.md`, `environment/resources.yaml`, all input files (with SHA-256 hashes), installed Python libraries, LibreOffice/Poppler binaries, and available system fonts, while immediately bootstrapping a contract-safe `/app/output/result.json` checkpoint:

```bash
python "$SKILL_DIR/scripts/inspect_workspace.py" \
  --input-dir /input \
  --work-dir /app/work \
  --output-dir /app/output \
  --bootstrap-result /app/output/result.json
```

Read `/app/work/intake_report.json`, `/input/case.json`, and `task.md`. Extract:
- `case_id` and exact `output_contract` fields
- Fixed constraints: `audience`, `duration_minutes`, `slide_count`, `language`, `template` path, `starting_deck` path (if any), and explicit edit instructions.

### Stage 2: Real Source Extraction & PPTX Profiling
1. **Extract real text, tables, and embedded images from all sources**:
```bash
python "$SKILL_DIR/scripts/extract_sources.py" \
  --input-dir /input \
  --out-dir /app/work/extracted \
  --render-pages
```
Inspect `/app/work/extracted/source_manifest.json` and the extracted text/tables.
- If a paper figure is a vector or composite figure not cleanly separated as an embedded image, crop it cleanly from the PDF page at high DPI (never redraw by eye!):
```bash
python "$SKILL_DIR/scripts/extract_sources.py" \
  --crop-pdf /input/paper.pdf \
  --crop-page 4 \
  --crop-box 0.08,0.12,0.92,0.48 \
  --crop-out /app/work/extracted/fig2_crop.png \
  --dpi 240
```

2. **Profile the real `.pptx` template and/or starting deck**:
```bash
python "$SKILL_DIR/scripts/inspect_pptx.py" \
  --pptx /input/template.pptx \
  --out /app/work/template_profile.json
```
If the case supplies a starting deck to edit, profile it too (`--out /app/work/starting_deck_inventory.json`). Record exact `layout_idx`, `placeholder_idx`, `shape_id`, `shape_name`, slide dimensions, and referenced fonts.

### Stage 3A: Generate New Academic Deck (Template-Locked)
Consult `references/slide_archetypes.json` and `references/academic_design_rules.md` to design `/app/work/deck_spec.json` conforming to `references/schemas/deck_spec.schema.json`:
- Match the case's exact `slide_count`, `audience`, `duration_minutes`, and `language`.
- Assign each slide a `role`, claim-driven `title`, valid `layout_idx` from `template_profile.json`, concise bullets (≤ 5 bullets; ≤ 16 EN words or ≤ 42 ZH chars/bullet), verified `visual` (`original_figure_crop` | `replotted_from_exact_table` | `native_table_from_source` | `missing_source_flagged`), `speaker_notes` with pacing, and `evidence_refs` with verbatim `exact_values`.

Build `v1` and generate `evidence_map.json` + `evidence_map.md` + `versions/v1.pptx`:
```bash
python "$SKILL_DIR/scripts/build_deck.py" \
  --spec /app/work/deck_spec.json \
  --template /input/template.pptx \
  --out-pptx /app/output/presentation.pptx \
  --work-dir /app/work
```

### Stage 3B: Surgical Local Edit, Multi-Round Iteration & Rollback
Use `edit_deck.py` whenever editing a starting deck OR refining `v1` → `v2` → `vN`. Author `/app/work/edit_ops_r1.json` conforming to `references/schemas/edit_ops.schema.json`, targeting exact `slide_index` and `shape_id`/`shape_name`/`placeholder_idx` from `inspect_pptx.py`:

**Before the first edit round on an existing deck, render the pre-edit baseline PDF** so Stage 4 can prove zero collateral damage via pixel diff (needs `--before-pdf`):
```bash
python "$SKILL_DIR/scripts/verify_deck.py" \
  --pptx /app/output/presentation.pptx \
  --out-dir /app/work/baseline_qa \
  --target-slides <N>
# Keep /app/work/baseline_qa/render/presentation.pdf as the baseline for Stage 4.
```
Then apply the surgical edits:

```bash
python "$SKILL_DIR/scripts/edit_deck.py" \
  --in-pptx /app/output/presentation.pptx \
  --ops /app/work/edit_ops_r1.json \
  --out-pptx /app/output/presentation.pptx \
  --work-dir /app/work
```

**Verify the Invariance & Protected-Token Guards**:
- **Protected-Token Guard**: `edit_deck.py` automatically blocks cosmetic/local text edits (`update_title`, `replace_shape_text`, `replace_substring`, `replace_bullets`, `update_table_cell`) that silently alter numbers, percentages, decimals, or `Fig./Table/Eq.` citations unless `allow_fact_change: true` AND an explicit `evidence_ref` are provided.
- **Fine-Grained Ops**: Prefer `replace_substring` (exact `old_text` match) for targeted phrase fixes and `move_resize_shape` for safe bounded geometry fixes rather than rewriting whole textboxes.
- `invariance_checks.master_xml_preserved` MUST be `true`.
- `invariance_checks.untouched_slides_preserved` MUST be `true`.
- Review generated `/app/work/diff_<edit_round>.md` and `rollback_manifest.json`.
- If any edit causes collateral damage or regressions, roll back immediately:
```bash
python "$SKILL_DIR/scripts/edit_deck.py" \
  --rollback \
  --work-dir /app/work \
  --to-version v1 \
  --out-pptx /app/output/presentation.pptx
```

### Stage 4: Real Rendering & Automated Structural/Evidence QA
Always render the `.pptx` to real PDF + per-slide PNGs + `contact_sheet.png` and run structural, font, geometry, and numeric-grounding audits:

```bash
python "$SKILL_DIR/scripts/verify_deck.py" \
  --pptx /app/output/presentation.pptx \
  --out-dir /app/output/qa \
  --target-slides <N> \
  --duration-minutes <M> \
  --evidence-map /app/work/evidence_map.json \
  --source-dir /app/work/extracted
```

When auditing a **local edit** (unchanged slide count/order), also pass `--before-pdf /app/work/baseline_qa/render/presentation.pdf --allow-visual-slides 2,3` (and optional `--visual-window 2:0.05,0.10,0.95,0.80`) to prove via **rendered PDF pixel-diff** that non-target slides have zero visual pixel changes and edited slides stay within expected bounds. The baseline PDF is produced by rendering the pre-edit deck in Stage 3B. The pixel diff tolerates LibreOffice sub-pixel anti-aliasing noise by default (tunable via `--pixel-blur/--pixel-threshold/--pixel-min-change`).

Check `/app/output/qa/qa_report.md` and visually inspect `contact_sheet.png` (and any flagged slide PNGs):
- Fix all `ERROR` findings (`SLIDE_BUDGET_VIOLATION`, `SHAPE_OVERLAP`, `SHAPE_OUT_OF_BOUNDS`, `MISSING_EVIDENCE_REF`) via `edit_deck.py` and re-run `verify_deck.py`.
- Review `WARNING` findings (`POSSIBLE_TEXT_OVERFLOW`, `IMAGE_ASPECT_DISTORTION`, `FONT_MISSING_IN_CONTAINER`, `UNGROUNDED_DECIMAL_NUMBER`, `CITATION_NOT_IN_SOURCE`). A `CITATION_NOT_IN_SOURCE` warning means a cited `Fig./Table/Eq.` number is absent from the extracted text and asset filenames — confirm it truly exists on the cited page (image-only figures/scanned PDFs may lack a text layer) before shipping.

### Stage 5: Final Deliverables & Contract-Safe `result.json`
Copy auditable artifacts (`evidence_map.json`, `evidence_map.md`, `version_ledger.json`, `rollback_manifest.json`, and `diff_*.md`) into `/app/output/audit/` and assemble `/app/output/result.json`:

```bash
mkdir -p /app/output/audit
cp /app/work/evidence_map.* /app/work/version_ledger.json /app/work/rollback_manifest.json /app/work/diff_* /app/output/audit/ 2>/dev/null || true

python "$SKILL_DIR/scripts/assemble_result.py" \
  --case-json /input/case.json \
  --pptx /app/output/presentation.pptx \
  --evidence-map /app/output/audit/evidence_map.json \
  --qa-report /app/output/qa/qa_report.json \
  --version-ledger /app/output/audit/version_ledger.json \
  --intake-report /app/work/intake_report.json \
  --out /app/output/result.json
```

Inspect `/app/output/result.json` to confirm valid JSON, exact `case_id`, all original `output_contract` keys populated, honest `status` and `uncertainties`, source SHA-256/size provenance (`source_provenance`), and real existing deliverable paths. If the case's `output_contract` declares fields beyond the standard set, supply them with `--extra-fields /app/work/contract_extra.json` (a JSON object merged into the final result) so no declared field is left as `null`.

---

## Exception & Failure-Mode Handling
Consult `references/exception_playbook.md` for complete recovery recipes covering:
1. **Missing figures (`MISSING_FIGURE`)**: Insert honest unavailable notice; never fabricate curves/diagrams.
2. **Raster-only figures (`RASTER_NO_EXTRACT`)**: Crop original high-DPI figure and cite; never guess numbers by eye.
3. **Insufficient template slots (`SLOT_OVERFLOW`)**: Split slides or use template-bounded sub-grid; move detail to Speaker Notes.
4. **Missing container fonts (`FONT_MISSING`)**: Preserve template font names in `.pptx`, add vertical breathing room, log substitution warning.
5. **Slide count mismatch (`SLIDE_BUDGET_VIOLATION`)**: Merge/expand by narrative priority before final export.
6. **Render failures (`RENDER_FAILURE`)**: Isolated LibreOffice profile + PyMuPDF rasterization fallback; if still unavailable, report `partial` honestly.

## Bundled Resources
- `scripts/`: 7 production CLI tools + `self_test.py` end-to-end verification suite.
- `references/`: `slide_archetypes.json`, `academic_design_rules.md`, `exception_playbook.md`, and JSON schemas (`deck_spec`, `edit_ops`, `evidence_map`).
- `docs/`: `usage_and_troubleshooting.md` and `design_and_comparison.md`.
- `examples/minimal_example/`: Text-only illustrative example (`[EXAMPLE ONLY - NOT AN OFFICIAL CASE]`).
