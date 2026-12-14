# Minimal Calling Example `[EXAMPLE ONLY - NOT AN OFFICIAL CASE]`

> **Notice**: All files in this directory are synthetic, text-only illustrative examples created solely to demonstrate the Skill's input/output interfaces and CLI workflow. They are **not** official competition cases, whiteboards, or platform evaluation results. No binary `.pptx`/`.pdf`/`.png` files are stored in this submission package.

## Files in This Example
- `sample_paper_excerpt.md`: Synthetic 1-page research excerpt containing exact numbers and a small comparison table.
- `sample_deck_spec.json`: Illustrative declarative specification for building a 4-slide `v1` academic deck.
- `sample_edit_ops.json`: Illustrative surgical edit specification (`v1 -> v2`) compressing Slide 2 for a 5-minute peer talk and updating Slide 3 speaker notes.
- `sample_result_preview.json`: Illustrative structure of `result.json` (placeholder paths; actual runs emit real verified paths under `/app/output`).

## How to Run This Example Locally (Writes Only to a Temp Directory)

```bash
# 1. Build v1 deck + evidence_map.json + versions/v1.pptx
python scripts/build_deck.py \
  --spec examples/minimal_example/sample_deck_spec.json \
  --out-pptx /tmp/example_ppt/presentation.pptx \
  --work-dir /tmp/example_ppt/work

# 2. Apply surgical edit round (v1 -> v2) with master/untouched-slide invariance check
python scripts/edit_deck.py \
  --in-pptx /tmp/example_ppt/presentation.pptx \
  --ops examples/minimal_example/sample_edit_ops.json \
  --out-pptx /tmp/example_ppt/presentation.pptx \
  --work-dir /tmp/example_ppt/work

# 3. Verify rendering (PDF/PNG) & structural/evidence QA
python scripts/verify_deck.py \
  --pptx /tmp/example_ppt/presentation.pptx \
  --out-dir /tmp/example_ppt/qa \
  --target-slides 4 \
  --evidence-map /tmp/example_ppt/work/evidence_map.json \
  --source-dir examples/minimal_example

# 4. Assemble contract-safe result.json
python scripts/assemble_result.py \
  --case-id example-synthetic-001 \
  --pptx /tmp/example_ppt/presentation.pptx \
  --evidence-map /tmp/example_ppt/work/evidence_map.json \
  --qa-report /tmp/example_ppt/qa/qa_report.json \
  --version-ledger /tmp/example_ppt/work/version_ledger.json \
  --out /tmp/example_ppt/result.json
```
