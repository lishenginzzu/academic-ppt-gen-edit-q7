---
name: academic-ppt-gen-edit
description: Generate, locally edit, insert verified figures/tables into, and iteratively refine editable academic PowerPoint (.pptx) presentations from research papers, data tables, templates, or starting decks, while preserving slide masters, slide-level evidence provenance, real PDF/PNG rendering, and traceable version diffs with rollback. Use whenever the user or task asks to create an academic presentation (group meeting, proposal, mid-term, thesis defense, conference talk, grant review) or perform targeted edits, audience/language rewrites, figure insertions, or multi-round iterations on an existing academic .pptx deck.
---

# Academic PPT Generation & Surgical Editing Skill

Deterministic, evidence-grounded `.pptx` generation and transactional local editing for Harbor. Budget: **64 model requests / 900 seconds**. Save a valid rendered checkpoint early, then refine it.

## 1. Bootstrap and Lock the Actual Case

```bash
export SKILL_DIR="${SKILL_DIR:-/skills/weekly-skill}"
test -f "$SKILL_DIR/SKILL.md" || { echo "SKILL_DIR is invalid: $SKILL_DIR"; exit 2; }
python "$SKILL_DIR/scripts/inspect_workspace.py" \
  --input-dir /input --work-dir /app/work --output-dir /app/output \
  --bootstrap-result /app/output/result.json
```

If the shell does not preserve environment variables between calls, define `SKILL_DIR` in every command block. Read `/app/work/intake_report.json`, `/input/case.json`, and the actual `task.md`. Resolve and write down:

- `case_id` and the complete original `output_contract`;
- exact `TARGET_SLIDES`, `DURATION_MINUTES`, audience, language, and edit instructions;
- actual `TEMPLATE_PPTX` and/or `STARTING_DECK` paths from `input_files`, not assumed names such as `/input/template.pptx`;
- available renderers and fonts from `environment/resources.yaml` and the intake report.

Select the mode from the task, not merely from filenames:

| Case | Mode |
|---|---|
| Research material + template, no starting deck | **A: generate** |
| Starting deck + content/local-edit instructions | **B: transactional edit** |
| Starting deck + separate template + explicit template-adaptation request | **Rebuild from the provided template** with a source-grounded `deck_spec.json` derived from the starting deck, then use Mode B for subsequent local edits |
| No template provided | Mode A is allowed to use the explicit blank fallback; record `template_mode=blank_explicit` |

Never pass a starting deck to `build_deck.py` as a template unless the task explicitly requests rebuilding its pages. Never use a missing template path: V5 treats that as an error rather than silently discarding the template.

## 2. Non-Negotiable Scientific and Delivery Rules

1. Parse the actual PDFs, tables, images, templates, and starting decks. Filenames and domain labels are not scientific evidence.
2. Preserve numbers, units, symbols, and `Fig./Table/Eq.` identifiers verbatim. Raster figures without exact source data must be cropped or embedded, never visually digitized or replaced with invented curves.
3. Every slide needs an evidence reference with `source_file`, `locator`, `claim_or_fact`, and `exact_values` (an empty list is allowed only when no numeric value is claimed). Mode B's automatic starting-PPTX inventory is explicitly **not independent verification**; supplement it with original paper/table locators whenever those materials exist.
4. Use assertion–evidence titles on content slides, concise bullets, and structured speaker notes. Follow the required page order, roles, audience, language, duration, and slide count.
5. Do not claim success from file existence alone. Final PPTX, evidence map, QA report, PDF, and every PNG must belong to the same PPTX SHA-256 and have matching page counts.
6. Preserve every original `output_contract` field. Unknown required fields must be supplied truthfully through `extra_contract_fields.json`; unresolved fields make the result `partial`, not `completed`.

## 3. Extract Sources and Profile the Real PPTX

```bash
python "$SKILL_DIR/scripts/extract_sources.py" \
  --input-dir /input --out-dir /app/work/extracted \
  --render-pages --max-render-pages 30 --dpi 180
```

If this returns `partial`, read `source_manifest.json`: retain successfully extracted sources, record failed sources and truncation, and do not fabricate replacements. For a known PDF figure region:

```bash
python "$SKILL_DIR/scripts/extract_sources.py" \
  --crop-pdf "$PAPER_PDF" --crop-page 4 --crop-box 0.08,0.12,0.92,0.48 \
  --crop-out /app/work/extracted/fig2_crop.png --dpi 240
```

Profile each actual PPTX you will use:

```bash
python "$SKILL_DIR/scripts/inspect_pptx.py" \
  --pptx "$TEMPLATE_PPTX" --out /app/work/template_profile.json
# Mode B: repeat with --pptx "$STARTING_DECK" --out /app/work/starting_deck_inventory.json
```

## 4A. Generate a Template-Locked Deck

Author `/app/work/deck_spec.json` using `references/schemas/deck_spec.schema.json` and `references/reusable_blueprints.json`. The builder validates the schema, exact slide count, chart lengths, finite values, visual provenance, and template paths.

- Use 3–5 `process_steps` for a method pipeline, 2–4 `kpi_cards` for exact headline metrics, and `native_table`, `native_chart`, or `academic_chart` only with exact source data.
- Keep bullets to at most 5 per slide, preferably at most 16 English words or 42 Chinese characters each. Put transitions, emphasis, caveats, and likely Q&A in notes.
- Use `value_labels` when source formatting such as trailing zeros must be printed exactly on an academic chart.
- A missing figure uses `placeholder_missing` / `missing_source_flagged`; the uncertainty must remain visible in the evidence map and result.

```bash
python "$SKILL_DIR/scripts/build_deck.py" \
  --spec /app/work/deck_spec.json --template "$TEMPLATE_PPTX" \
  --out-pptx /app/output/presentation.pptx --work-dir /app/work
```

Omit `--template` only when no template was provided and blank generation is allowed. Do not use `--keep-template-slides` unless the task requires retaining existing pages.

## 4B. Edit a Starting Deck Transactionally

Create the delivery baseline explicitly; this step is mandatory:

```bash
cp -- "$STARTING_DECK" /app/output/presentation.pptx
python "$SKILL_DIR/scripts/verify_deck.py" \
  --pptx /app/output/presentation.pptx --out-dir /app/work/baseline_qa \
  --target-slides "$TARGET_SLIDES" --deadline-seconds 150
```

The baseline invocation may lack an evidence map; final delivery may not. Author `/app/work/edit_ops.json` using `references/schemas/edit_ops.schema.json` and the starting-deck inventory:

- Prefer exact `shape_id` or `placeholder_idx`; `shape_name` and `match_text` must be unique. A failed exact selector aborts the edit rather than modifying a similar shape.
- Prefer `replace_substring` for local wording and `move_resize_shape` for bounded geometry changes.
- The Protected-Token Guard covers integers, formatted decimals, percentages, scientific notation, citations, tables, notes, inserted slides, and captions. An intentional fact change requires both `allow_fact_change: true` and a concrete `evidence_ref`; authorization does not make unsupported content true.
- For a new Mode B deck without an evidence map, the editor creates an honest `uncertain_source_gap` inventory from the starting PPTX. Add original-source evidence where available instead of treating the PPTX itself as independent scientific confirmation.

```bash
python "$SKILL_DIR/scripts/edit_deck.py" \
  --in-pptx /app/output/presentation.pptx --ops /app/work/edit_ops.json \
  --out-pptx /app/output/presentation.pptx --work-dir /app/work
```

Require `master_xml_preserved: true` and `untouched_slides_preserved: true`. `LOCAL_EDIT_COLLATERAL` rejects the candidate before it replaces the current deck or ledger. The editor synchronizes evidence titles, page numbers, version, PPTX hash, diffs, and rollback metadata after every accepted round.

## 5. Render and Audit the Actual Final Deck

```bash
python "$SKILL_DIR/scripts/verify_deck.py" \
  --pptx /app/output/presentation.pptx --out-dir /app/output/qa \
  --target-slides "$TARGET_SLIDES" --duration-minutes "$DURATION_MINUTES" \
  --evidence-map /app/work/evidence_map.json --source-dir /app/work/extracted \
  --deadline-seconds 240
```

For a same-count Mode B edit, append the actual baseline and only the edited page numbers:

```bash
--before-pdf /app/work/baseline_qa/render/presentation.pdf --allow-visual-slides 2,3
```

If pages were inserted, deleted, or reordered, index-only pixel comparison is not sufficient; document that limitation instead of claiming a visual-scope proof. Inspect `qa_report.md` and the real `contact_sheet.png`. Fix all errors and review warnings, then rerun verification. Rendering uses a clean staging directory and enforces `PPTX pages = PDF pages = PNG pages`; stale previews are not published.

## 6. Archive a Self-Contained Audit and Assemble `result.json`

If `output_contract` has required fields outside the built-in semantic set, create `/app/work/extra_contract_fields.json` with truthful values before archiving. Then run:

```bash
python "$SKILL_DIR/scripts/archive_audit.py" \
  --work-dir /app/work --output-dir /app/output \
  --pptx /app/output/presentation.pptx

python "$SKILL_DIR/scripts/assemble_result.py" \
  --case-json /input/case.json --pptx /app/output/presentation.pptx \
  --evidence-map /app/output/audit/evidence_map.json \
  --qa-report /app/output/qa/qa_report.json \
  --version-ledger /app/output/audit/version_ledger.json \
  --intake-report /app/output/audit/intake_report.json \
  --out /app/output/result.json
```

Add `--extra-fields /app/work/extra_contract_fields.json` when that file is needed. The archive contains editable version snapshots, specs, edit operations, diffs, evidence, extraction products, environment intake, and path-rebased rollback commands. Do not edit the PPTX after its final QA. If rollback or another edit occurs, rerun rendering, archive, and result assembly.

To restore a version:

```bash
python "$SKILL_DIR/scripts/edit_deck.py" --rollback \
  --work-dir /app/output/audit --to-version v1 \
  --out-pptx /app/output/presentation.pptx
# Mandatory afterwards: verify_deck -> archive_audit -> assemble_result
```

`completed` requires a current editable PPTX, real full-page PDF/PNG previews, current per-slide evidence, version/recovery materials, zero QA errors, and a valid output contract. Otherwise deliver the available files with `partial` or `failed` and explicit uncertainties.

## 7. Failure Handling and Budget

See `references/exception_playbook.md`. Use `--render-timeout`, `--raster-timeout`, and `--deadline-seconds` to reserve time for archiving and result assembly. By approximately model turn 20, aim to have a rendered `v1` and a bootstrapped `result.json`; refine only after that checkpoint. Never hide a failure with `cp ... || true`, an old PDF, or a hand-written success status.

## 8. Reusable Resources and Local Verification

- `scripts/`: intake, extraction, PPTX profiling, generation, transactional editing, rendering/QA, audit archiving, result assembly, and two test suites.
- `references/`: design rules, failure playbook, reusable page blueprints, and JSON Schemas.
- `examples/minimal_example/`: synthetic text-only example, explicitly not an official case.
- `docs/usage_and_troubleshooting.md`: dependencies, CLI details, limits, and known issues.

```bash
python "$SKILL_DIR/scripts/self_test.py"
python "$SKILL_DIR/scripts/edge_case_test.py"
python "$SKILL_DIR/scripts/self_test.py" --benchmark-comparison
```

The full tests require LibreOffice and Poppler. The comparison is a deliberately simple synthetic script baseline, not a base-Agent result and not an official competition score.
