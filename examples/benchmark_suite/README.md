# Reusable Synthetic Academic PPT Mini-Benchmark Suite

> **[SYNTHETIC LOCAL BENCHMARK — NOT OFFICIAL HARBOR CASES]**
> This folder provides a pure UTF-8 text, reusable 3-scenario evaluation task set (`synthetic_tasks.json`) for reproducible local testing and Base-vs-Skill comparison across the core academic PPT workflows. It does **not** contain or imitate any hidden official Harbor test case or answer.

## Included Scenarios (`synthetic_tasks.json`)
1. **`synth_01_experiment_gen` (Mode A — Experimental Paper to Defense Deck)**: Tests exact decimal preservation, crop-vs-replot boundary, KPI cards, native table / 300 DPI chart, structured speaker notes, and slide pacing.
2. **`synth_02_review_audience_adapt` (Mode A/B — Review Synthesis & Audience/Language Adaptation)**: Tests compressing a dense literature review into a 6-slide Chinese/English bilingual committee briefing while keeping terminology, citations, and master footers intact.
3. **`synth_03_surgical_edit_rollback` (Mode B — Multi-Round Surgical Edit & Rollback)**: Tests targeted `replace_substring`, `update_table_cell`, `insert_image`, Protected-Token Guard, OpenXML master/untouched-slide invariance, Mode B auto-bootstrapped `evidence_map.json`, pixel-diff scope audit, and one-command rollback.

## How to Run Fair Local Comparison
Run both a Base Agent (without loading `SKILL.md`) and a Skill Agent (with `SKILL.md`) on the same task spec in `synthetic_tasks.json` under identical budgets, then evaluate both outputs with:
```bash
python scripts/verify_deck.py --pptx <deck.pptx> --out-dir <qa_dir> --target-slides <N> --duration-minutes <M> --evidence-map <evidence_map.json> --source-dir <source_dir>
```
Compare objective metrics: `error_count`, `master_xml_preserved`, `untouched_slides_preserved`, `ungrounded_decimals_flagged`, `unverified_citations`, `whitespace_pct`, `edge_clip_risk`, and turns to valid `v1`.
