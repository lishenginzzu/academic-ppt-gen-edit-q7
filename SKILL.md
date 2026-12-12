---
name: academic-ppt-gen-edit
description: Generate, locally edit, insert verified figures/tables into, and iteratively refine editable academic PowerPoint (.pptx) presentations from research papers, data tables, templates, or starting decks, while preserving slide masters, slide-level evidence provenance, real PDF/PNG rendering, and traceable version diffs with rollback. Use whenever the user or task asks to create an academic presentation (group meeting, proposal, mid-term, thesis defense, conference talk, grant review) or perform targeted edits, audience/language rewrites, figure insertions, or multi-round iterations on an existing academic .pptx deck.
---

# Academic PPT Generation & Surgical Editing Skill

Deterministic, evidence-grounded `.pptx` generation and surgical local editing for Harbor (`SKILL_DIR=/skills/weekly-skill`, budget: **64 requests / 900s**).

## 1. Pick Mode Immediately
| Input | Mode | Fast Path |
|---|---|---|
| Research material + `.pptx` template (no starting deck) | **Mode A (Generate)** | `inspect_workspace` → `extract_sources` + `inspect_pptx` → `build_deck` → `verify_deck` → 1 polish edit (`edit_deck`) if any issue → `assemble_result` |
| Starting `.pptx` deck + edit/adapt instructions | **Mode B (Surgical Edit)** | `inspect_workspace` → `inspect_pptx` (starting deck) + baseline `verify_deck` → `edit_deck` → `verify_deck --before-pdf ...` → `assemble_result` |

## 2. Non-Negotiable Rules
1. **Read real files**: Parse actual PDFs, CSV/XLSX tables, templates, and starting decks under `/input`. Never infer data from filenames or domain labels.
2. **Zero fabrication & exact precision**: Copy numbers, units, symbols, and `Fig./Table/Eq.` IDs verbatim (`94.37%` never becomes `94%`). For raster-only figures without raw data tables, **crop the original PDF figure at high DPI**; never draw fake curves.
3. **Visual polish & template lock**: Use real template masters/layouts (`build_deck.py` auto-matches layouts by placeholder structure and inherits template `accent1/accent2/dk1/lt2` theme colors). Use assertion-evidence claim titles (never `"Method"` or `"Results"`), structured `notes` (`transition`/`emphasis`/`backup_qa`), and high-clarity components (`kpi_cards`, `process_steps`, `columns`, `native_table`, `academic_chart`, `key_takeaway`).
4. **Early checkpoint**: Save a valid rendered `v1` + `/app/output/result.json` by Turn ~20, then refine with remaining budget.
5. **Honest status & contract**: Preserve `case_id` and every field of `/input/case.json`'s `output_contract`. Never claim PDF/PNG rendering succeeded unless files exist on disk.

---

## 3. Execution Recipes

### Step 1: Intake & Early Contract Bootstrap (All Modes)
```bash
python "$SKILL_DIR/scripts/inspect_workspace.py" \
  --input-dir /input --work-dir /app/work --output-dir /app/output \
  --bootstrap-result /app/output/result.json
```
Read `/app/work/intake_report.json`, `/input/case.json`, and `task.md` to lock exact `case_id`, `output_contract`, `slide_count`, `audience`, `duration_minutes`, `language`, template/starting deck paths, and edit instructions.

### Step 2: Source Extraction & PPTX Profiling
```bash
python "$SKILL_DIR/scripts/extract_sources.py" \
  --input-dir /input --out-dir /app/work/extracted --render-pages
python "$SKILL_DIR/scripts/inspect_pptx.py" \
  --pptx /input/template.pptx --out /app/work/template_profile.json
```
- For Mode B, also run `inspect_pptx.py` on the starting deck (`--out /app/work/starting_deck_inventory.json`; recursively inspects `GroupShape`s).
- To crop a composite/vector paper figure cleanly from PDF:
```bash
python "$SKILL_DIR/scripts/extract_sources.py" \
  --crop-pdf /input/paper.pdf --crop-page 4 --crop-box 0.08,0.12,0.92,0.48 \
  --crop-out /app/work/extracted/fig2_crop.png --dpi 240
```

### Step 3A: Mode A — Build Template-Locked Deck (`v1`)
Author `/app/work/deck_spec.json` (schema: `references/schemas/deck_spec.schema.json`; blueprints: `references/reusable_blueprints.json`).
- **Visual richness guidelines**:
  - Method/pipeline slides: add `process_steps` (3–5 numbered steps) + optional diagram crop.
  - Main results slides: add `kpi_cards` (2–4 headline metrics) + `native_table` or 300 DPI `academic_chart` (auto-falls back to `native_chart` if `matplotlib` is absent).
  - Synthesis bottom line: use `key_takeaway` (`build_deck.py` auto-reserves bottom height so zero overlap occurs).
  - Keep bullets concise (≤ 5 bullets; ≤ 16 EN words or ≤ 42 ZH chars/bullet); put transitions, emphasis, and Q&A into structured `notes: {"transition", "emphasis", "backup_qa"}` + `estimated_seconds`.
  - Every slide MUST include `evidence_refs` with `source_file`, `locator`, `claim_or_fact`, and `exact_values`.

```bash
python "$SKILL_DIR/scripts/build_deck.py" \
  --spec /app/work/deck_spec.json --template /input/template.pptx \
  --out-pptx /app/output/presentation.pptx --work-dir /app/work
```

### Step 3B: Mode B (or Polish Round) — Surgical Local Edit & Rollback
1. **Render baseline PDF first** (for Mode B pixel-diff proof):
```bash
python "$SKILL_DIR/scripts/verify_deck.py" \
  --pptx /app/output/presentation.pptx --out-dir /app/work/baseline_qa --target-slides <N>
```
2. **Apply surgical edits** via `/app/work/edit_ops.json` (schema: `references/schemas/edit_ops.schema.json`):
   - Target shapes by `shape_id`, `placeholder_idx`, `shape_name`, or `match_text` (works inside `GroupShape`s).
   - Prefer `replace_substring` (in-place run/paragraph replacement preserving bold/color/bullets) and `move_resize_shape` (bounded geometry fix).
   - **Protected-Token Guard**: Any text edit altering numbers, percentages, or `Fig./Table/Eq.` IDs is blocked unless `allow_fact_change: true` AND `evidence_ref` are set.
```bash
python "$SKILL_DIR/scripts/edit_deck.py" \
  --in-pptx /app/output/presentation.pptx --ops /app/work/edit_ops.json \
  --out-pptx /app/output/presentation.pptx --work-dir /app/work
```
Confirm `master_xml_preserved: true` and `untouched_slides_preserved: true`. To roll back any bad edit:
```bash
python "$SKILL_DIR/scripts/edit_deck.py" \
  --rollback --work-dir /app/work --to-version v1 --out-pptx /app/output/presentation.pptx
```

### Step 4: Real Rendering & Dual QA Gate
```bash
python "$SKILL_DIR/scripts/verify_deck.py" \
  --pptx /app/output/presentation.pptx --out-dir /app/output/qa \
  --target-slides <N> --duration-minutes <M> \
  --evidence-map /app/work/evidence_map.json --source-dir /app/work/extracted
```
- For Mode B local edits (same slide count/order), append:
  `--before-pdf /app/work/baseline_qa/render/presentation.pdf --allow-visual-slides 2,3`
- Inspect `/app/output/qa/qa_report.md` and `contact_sheet.png`. Fix all `ERROR`s (`SLIDE_BUDGET_VIOLATION`, `SHAPE_OVERLAP`, `SHAPE_OUT_OF_BOUNDS`, `MISSING_EVIDENCE_REF`) and review `WARNING`s (`GENERIC_TITLE_WARNING`, `THIN_SPEAKER_NOTES`, `CITATION_NOT_IN_SOURCE`, `UNGROUNDED_DECIMAL_NUMBER`, `POSSIBLE_TEXT_OVERFLOW`, `FONT_MISSING_IN_CONTAINER`) via `edit_deck.py`, then re-run `verify_deck.py`.

### Step 5: Audit Archive & Contract-Safe `result.json`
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

## 4. Failure & Edge-Case Handling
See `references/exception_playbook.md` for `MISSING_FIGURE`, `RASTER_NO_EXTRACT`, `SLOT_OVERFLOW`, `FONT_MISSING`, `SLIDE_BUDGET_VIOLATION`, `RENDER_FAILURE`, and `LOCAL_EDIT_COLLATERAL`.

## 5. Bundled Resources
- `scripts/`: 7 CLI tools + `self_test.py` (`--benchmark-comparison` runs local synthetic baseline comparison).
- `references/`: `reusable_blueprints.json`, `slide_archetypes.json`, `academic_design_rules.md`, `exception_playbook.md`, and JSON schemas.
- `docs/`: `usage_and_troubleshooting.md`, `design_and_comparison.md`.
- `examples/minimal_example/`: Text-only illustrative example (`[EXAMPLE ONLY - NOT AN OFFICIAL CASE]`).
