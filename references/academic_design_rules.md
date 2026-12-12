# Academic PPT Design, Provenance & Editing Rules

This reference defines the non-negotiable standards enforced by `build_deck.py`, `edit_deck.py`, and `verify_deck.py`.

## 1. Narrative & Page Architecture
1. **Claim-Driven Titles (Assertion–Evidence Style)**:
   - Avoid empty section labels (`"Results"`, `"Method"`, `"Experiments"`).
   - Write concise factual claims grounded in the paper (e.g., `"Sparse Attention Reduces Latency by 38.4% Without Accuracy Drop (Table 2)"`).
   - Exception: Title slide, Outline/Agenda, and References slide may use standard structural titles.
2. **One Core Role per Slide**:
   - Every slide declares a semantic `role` (`motivation`, `method_overview`, `main_results`, `ablation_analysis`, `limitations`, etc.).
   - Never dump a paper abstract or multi-sentence paragraph into a single textbox.
3. **Density Budget (Preventing Wall-of-Text & Overflow)**:
   - Maximum **5 top-level bullets** per content slide (3–4 preferred when paired with a figure/table).
   - Target **≤ 16 English words** or **≤ 42 Chinese characters** per bullet.
   - Move detailed derivations, exact experimental boilerplate, and verbal transitions into **Speaker Notes**, not the slide body.
4. **Audience & Language Adaptation**:
   - When rewriting for a different audience (`advisor`, `thesis_committee`, `peer_conference`, `grant_review`) or language (`zh-CN` ↔ `en-US`):
     - **Preserve verbatim**: all mathematical symbols ($p$, $R^2$, $\alpha$, $F_1$), dataset/model proper nouns, exact numeric precision, units, and figure/table numbers (`Fig. 3`, `Table 2`).
     - Adapt emphasis, depth, and framing only — never alter scientific claims or round numbers casually.

## 2. Scientific Fact & Numeric Fidelity (Zero Fabrication)
1. **Exact Precision Rule**:
   - Copy numbers verbatim from the source paper or data table (`94.37%`, `p = 0.0023`, `1.42 ± 0.08 ms`).
   - Do **not** round `94.37%` to `94%` unless the user/task explicitly requests rounding AND the exact value is preserved in speaker notes or `evidence_map.json`.
2. **Zero-Hallucination Policy**:
   - Never invent baseline numbers, confidence intervals, sample sizes ($N$), p-values, or synthetic curves.
   - If a requested metric is absent from the source materials, explicitly state `"Not reported in source"` on the slide/notes and log an entry in `uncertainties`.
3. **Slide-Level Evidence Mapping**:
   - Every slide MUST record at least one `evidence_ref` containing `source_file`, `locator` (page/section/table/figure), `claim_or_fact`, and `exact_values`.

## 3. Figure & Table Provenance Policy
Every visual asset must be classified before insertion:

| Provenance Class | When Allowed | Required Action |
|---|---|---|
| `original_figure_crop` | Raster/vector figure from the paper PDF or provided image asset, where raw numeric series are NOT provided in a table | Crop cleanly from the source PDF/image at ≥ 200 DPI, lock aspect ratio, preserve original figure number, units, and caption citation. **Never** digitize by eye or draw a fake curve. |
| `replotted_from_exact_table` | Exact numeric data exists in CSV/XLSX/JSON or a verbatim paper table | May generate a clean, template-palette-matched native chart (`native_chart`) or crisp high-DPI figure, citing the exact source table & units. |
| `native_table_from_source` | Compact comparison/ablation table (≤ 6 cols × 7 rows) from source | Insert as an editable native PowerPoint table (`native_table`) with exact values, units, and bolded best rows if reported in source. |
| `missing_source_flagged` | Task mentions a figure/data not present in `/input` | Insert a clearly labeled honest notice box (never a fake chart), log in `uncertainties`, and document in `result.json`. |

## 4. Template Preservation & Surgical Editing
1. **Use Real Master & Layouts**:
   - Always start from the case's provided template `.pptx` (or starting deck `.pptx` for edit tasks).
   - Inspect layouts with `inspect_pptx.py` first; populate real placeholders (`title`, `body`, `picture`, `content`) instead of drawing ad-hoc textboxes over them.
   - Never overwrite master theme colors, master font families, or slide footers/slide numbers unless the task explicitly instructs a style change.
2. **Zero Collateral Damage on Local Edits**:
   - Use `edit_deck.py` with targeted `slide_index` and a unique `shape_id`/`placeholder_idx`/`shape_name`/`match_text`.
   - Preserve existing run formatting (`preserve_run_style: true`) when replacing text. Exact replacement inside one run is safest; inspect mixed formatting after cross-run or cross-paragraph replacements.
   - Require the transactional **master/layout/theme/notes-master & untouched-slide invariance check** to pass before a candidate becomes the delivery.
3. **Traceable Versioning & Rollback**:
   - Keep immutable snapshots (`v1.pptx`, `v2.pptx`, ...) in `/app/work/versions/` and archive them under `/app/output/audit/versions/`.
   - Emit machine-readable and Markdown diffs plus `rollback_manifest.json` after every accepted edit round; synchronize evidence and ledger hashes after rollback.

## 5. Rendering & Visual QA Gate
A deck is **not done** until `verify_deck.py` runs real LibreOffice PDF conversion + PNG rasterization and checks:
- Slide count matches task constraints.
- Zero severe shape overlap or out-of-bounds overflow.
- Zero broken/stretched images (aspect-ratio distortion above 6% is flagged).
- Font availability check against installed system fonts (flagging missing fonts honestly).
- Numeric & evidence cross-check passes without ungrounded figures.
