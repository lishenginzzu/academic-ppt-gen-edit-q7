---
name: academic-ppt-gen-edit
description: Generate, locally edit, insert verified figures/tables into, and iteratively refine editable academic PowerPoint (.pptx) presentations from research papers, data tables, templates, or starting decks, while preserving slide masters, slide-level evidence provenance, real PDF/PNG rendering, and traceable version diffs with rollback. Use whenever the user or task asks to create an academic presentation (group meeting, proposal, mid-term, thesis defense, conference talk, grant review) or perform targeted edits, audience/language rewrites, figure insertions, or multi-round iterations on an existing academic .pptx deck.
---

# Academic PPT Generation & Surgical Editing Skill

Lean, zero-friction academic `.pptx` pipeline for Harbor (`SKILL_DIR=/skills/weekly-skill`, budget: **64 requests / 900s**).
**Core Principle**: Spend ~70% of your budget on deep paper comprehension, assertion-evidence narrative, figure fidelity, and inspecting rendered PNGs — let the bundled scripts handle OpenXML, layout safety, diffing, rendering, and `result.json` cleanly.

## 1. Mode Selection (Decide on Turn 1)
| Case Input | Mode | Path |
|---|---|---|
| Research material + real `.pptx` template (no starting deck) | **Mode A (Generate)** | Step 1 → Step 2 → Step 3A → Step 4 → (optional 1 polish edit) → Step 5 |
| Existing starting `.pptx` deck + edit/adapt instructions | **Mode B (Surgical Edit)** | Step 1 → Step 2 → Copy `$STARTING_DECK` to `/app/output/presentation.pptx` → Step 3B → Step 4 → Step 5 |

## 2. Hard Scientific & Quality Rules
1. **Read real files**: Parse actual PDFs, CSV/XLSX tables, templates, and starting decks in `/input`. Never guess from filenames or domain labels.
2. **Exact scientific fidelity**: Copy numbers, units, symbols, and `Fig./Table/Eq.` IDs verbatim (`94.37%` stays `94.37%`). For raster-only figures without raw data tables, **crop the original PDF at high DPI**; never fabricate curves.
3. **High-craft academic slides**:
   - Write **claim-driven titles** (never empty labels like `"Method"` or `"Results"`).
   - Keep bullets tight (≤ 5 bullets; ≤ 16 EN words or ≤ 42 ZH chars/bullet).
   - Use visual variety where helpful: `process_steps` on method slides, `kpi_cards` + `native_table` / `academic_chart` on results slides, and `key_takeaway` for bottom synthesis (auto-spaced with zero overlap, inheriting real template theme colors).
   - Include substantive speaker notes (`notes: {"transition", "emphasis", "backup_qa"}` or `speaker_notes`) with `estimated_seconds`.
4. **Early checkpoint**: Produce a valid rendered `v1` + `/app/output/result.json` by Turn ~20, then refine with remaining budget.
5. **Honest status & contract**: Preserve `case_id` and every field of `/input/case.json`'s `output_contract`.

---

## 3. Execution Steps

### Step 1: Intake & Early Contract Bootstrap
```bash
python "$SKILL_DIR/scripts/inspect_workspace.py" \
  --input-dir /input --work-dir /app/work --output-dir /app/output \
  --bootstrap-result /app/output/result.json
```
Read `/app/work/intake_report.json`, `/input/case.json`, and `task.md`. Lock `case_id`, `output_contract`, `slide_count`, `audience`, `duration_minutes`, `language`, template path, and starting deck path (if any).

### Step 2: Extract Sources & Profile PPTX
```bash
python "$SKILL_DIR/scripts/extract_sources.py" \
  --input-dir /input --out-dir /app/work/extracted --render-pages
python "$SKILL_DIR/scripts/inspect_pptx.py" \
  --pptx /input/template.pptx --out /app/work/template_profile.json
```
- Mode B: also run `inspect_pptx.py` on `$STARTING_DECK` (`--out /app/work/starting_deck_inventory.json`).
- Crop any paper figure cleanly from PDF at 240 DPI:
```bash
python "$SKILL_DIR/scripts/extract_sources.py" \
  --crop-pdf /input/paper.pdf --crop-page 4 --crop-box 0.08,0.12,0.92,0.48 \
  --crop-out /app/work/extracted/fig2_crop.png --dpi 240
```

### Step 3A: Mode A — Build Template-Locked Deck (`v1`)
Author `/app/work/deck_spec.json` (full schema: `references/schemas/deck_spec.schema.json`; blueprints: `references/reusable_blueprints.json`). Every slide requires `evidence_refs` (`source_file`, `locator`, `claim_or_fact`, `exact_values`). Use these ready-to-paste visual blocks to elevate slides beyond plain bullets:
```json
{
  "kpi_cards": [{"label": "Accuracy", "value": "94.37%", "delta": "+2.12% vs Base"}],
  "process_steps": [{"title": "1. Encode", "detail": "Extract multi-scale features"}],
  "key_takeaway": "One-sentence synthesis anchored to exact metrics.",
  "visual": {"kind": "academic_chart", "caption": "Fig. 2: Main comparison.", "chart_data": {
    "chart_type": "column_clustered", "unit": "Score (%)", "categories": ["Base", "Ours"],
    "series": [{"name": "Test", "values": [92.25, 94.37], "error_bars": [0.31, 0.18]}]
  }},
  "notes": {"transition": "Next we evaluate...", "emphasis": "Highlight 94.37%.", "backup_qa": "Ablation in Table 2."}
}
```
(For cropped paper figures use `"visual": {"kind": "image_file", "path": "...", "caption": "...", "source_label": "Fig. 1"}`; for exact data tables use `"kind": "native_table"`.)
```bash
python "$SKILL_DIR/scripts/build_deck.py" \
  --spec /app/work/deck_spec.json --template /input/template.pptx \
  --out-pptx /app/output/presentation.pptx --work-dir /app/work
```

### Step 3B: Mode B (or Polish Round) — Surgical Local Edit & Rollback
For Mode B, **first copy the real starting deck** so you never edit `/input` in place, and render the pre-edit baseline PDF:
```bash
cp "$STARTING_DECK" /app/output/presentation.pptx
python "$SKILL_DIR/scripts/verify_deck.py" \
  --pptx /app/output/presentation.pptx --out-dir /app/work/baseline_qa --target-slides <N>
```
Apply targeted edits via `/app/work/edit_ops.json` (schema: `references/schemas/edit_ops.schema.json`).
- **All 12 supported ops**: `update_title`, `replace_substring` (in-place run/style preservation), `replace_shape_text`, `replace_bullets`, `update_table_cell`, `replace_image`, `insert_image`, `move_resize_shape`, `update_notes`, `insert_slide_from_layout`, `delete_slide`, `reorder_slides`.
- Target shapes by `shape_id`, `placeholder_idx`, `shape_name`, or `match_text` (recursively supports `GroupShape`s). Always include `evidence_ref` when intentionally changing a number or citation.
- Mode B automatically bootstraps `/app/work/evidence_map.json` and `.md` if absent.
```bash
python "$SKILL_DIR/scripts/edit_deck.py" \
  --in-pptx /app/output/presentation.pptx --ops /app/work/edit_ops.json \
  --out-pptx /app/output/presentation.pptx --work-dir /app/work
```
Confirm `master_xml_preserved: true` and `untouched_slides_preserved: true`. Roll back anytime with:
```bash
python "$SKILL_DIR/scripts/edit_deck.py" \
  --rollback --work-dir /app/work --to-version v1 --out-pptx /app/output/presentation.pptx
```

### Step 4: Render PDF/PNG & Visual/Structural QA
```bash
python "$SKILL_DIR/scripts/verify_deck.py" \
  --pptx /app/output/presentation.pptx --out-dir /app/output/qa \
  --target-slides <N> --duration-minutes <M> \
  --evidence-map /app/work/evidence_map.json --source-dir /app/work/extracted
```
- For Mode B local edits (unchanged slide count/order), append `--before-pdf /app/work/baseline_qa/render/presentation.pdf --allow-visual-slides 2,3` to prove zero visual bleed via pixel-diff (anti-aliasing tolerant).
- Inspect `/app/output/qa/qa_report.md` (especially the **Per-Slide Visual & Density Scorecard**: `Whitespace %`, `Density`, `Visuals`, and `Edge Clip Risk`) and `contact_sheet.png`. Fix any real layout `ERROR`, `edge_clip_risk: YES`, `crowded` slide, or missing/ungrounded citation via `edit_deck.py`, then re-run `verify_deck.py`.

### Step 5: Archive Audit & Assemble Contract-Safe `result.json`
If `/input/case.json` or `task.md` specifies a required output filename (e.g., `deck.pptx` or `preview.pdf`), copy the final `.pptx` / `.pdf` to that exact path in `/app/output/` as well.
```bash
mkdir -p /app/output/audit
cp /app/work/evidence_map.* /app/work/version_ledger.json /app/work/rollback_manifest.json /app/work/diff_* /app/output/audit/ 2>/dev/null || true

python "$SKILL_DIR/scripts/assemble_result.py" \
  --case-json /input/case.json --pptx /app/output/presentation.pptx \
  --evidence-map /app/output/audit/evidence_map.json \
  --qa-report /app/output/qa/qa_report.json \
  --version-ledger /app/output/audit/version_ledger.json \
  --intake-report /app/work/intake_report.json \
  --out /app/output/result.json
```
Check `unfilled_contract_fields` in stdout: if any custom `output_contract` key is still `null`, write `/app/work/extra_contract.json` with those exact keys and re-run `assemble_result.py --extra-fields /app/work/extra_contract.json`.

## 4. References & Exception Playbook
- `references/exception_playbook.md`: handling `MISSING_FIGURE`, `RASTER_NO_EXTRACT`, `SLOT_OVERFLOW`, `FONT_MISSING`, `SLIDE_BUDGET_VIOLATION`, `RENDER_FAILURE`.
- `references/reusable_blueprints.json`, `references/slide_archetypes.json`, `references/academic_design_rules.md`.
- `examples/minimal_example/`: text-only illustrative example (`[EXAMPLE ONLY - NOT AN OFFICIAL CASE]`).
