# Minimal Calling Example `[EXAMPLE ONLY - NOT AN OFFICIAL CASE]`

All files in this directory are synthetic, text-only interface examples. They are not official competition cases, whiteboards, or platform evaluation results. No binary `.pptx`, `.pdf`, or `.png` file is stored in the submission package.

## Files

- `sample_case.json`: synthetic case ID and original output contract.
- `sample_paper_excerpt.md`: synthetic research excerpt with exact values and a small table.
- `sample_deck_spec.json`: four-slide declarative specification.
- `sample_edit_ops.json`: one wording-compression operation and one explicitly evidence-authorized notes update.
- `sample_result_preview.json`: selected illustrative output fields with placeholder paths; it is not a captured official result.

## Run End to End

Run from the submission root. The example writes only to `/tmp/example_ppt` and requires LibreOffice plus Poppler for a `completed` result.

```bash
# 1. Inventory the real inputs and bootstrap result.json
python scripts/inspect_workspace.py \
  --input-dir examples/minimal_example \
  --work-dir /tmp/example_ppt/work \
  --output-dir /tmp/example_ppt/output \
  --bootstrap-result /tmp/example_ppt/output/result.json

# 2. Build v1, evidence, v1 diff, version snapshot, and rollback manifest
python scripts/build_deck.py \
  --spec examples/minimal_example/sample_deck_spec.json \
  --out-pptx /tmp/example_ppt/output/presentation.pptx \
  --work-dir /tmp/example_ppt/work

# 3. Apply a transactional local edit (v1 -> v2)
python scripts/edit_deck.py \
  --in-pptx /tmp/example_ppt/output/presentation.pptx \
  --ops examples/minimal_example/sample_edit_ops.json \
  --out-pptx /tmp/example_ppt/output/presentation.pptx \
  --work-dir /tmp/example_ppt/work

# 4. Render the actual final deck and audit all four pages
python scripts/verify_deck.py \
  --pptx /tmp/example_ppt/output/presentation.pptx \
  --out-dir /tmp/example_ppt/output/qa \
  --target-slides 4 --duration-minutes 5 \
  --evidence-map /tmp/example_ppt/work/evidence_map.json \
  --source-dir examples/minimal_example

# 5. Archive editable snapshots and path-rebased provenance
python scripts/archive_audit.py \
  --work-dir /tmp/example_ppt/work \
  --output-dir /tmp/example_ppt/output \
  --pptx /tmp/example_ppt/output/presentation.pptx

# 6. Preserve the supplied contract and authenticate current artifacts
python scripts/assemble_result.py \
  --case-json examples/minimal_example/sample_case.json \
  --pptx /tmp/example_ppt/output/presentation.pptx \
  --evidence-map /tmp/example_ppt/output/audit/evidence_map.json \
  --qa-report /tmp/example_ppt/output/qa/qa_report.json \
  --version-ledger /tmp/example_ppt/output/audit/version_ledger.json \
  --intake-report /tmp/example_ppt/output/audit/intake_report.json \
  --out /tmp/example_ppt/output/result.json
```

Expected final console status for this synthetic example is `deliverable_status: "completed"`, with four PPTX pages, four PDF pages, and four PNG previews. If LibreOffice or Poppler is unavailable, the honest result is `partial`; do not substitute the illustrative preview JSON for a real run.

Inspect `/tmp/example_ppt/output/qa/render/contact_sheet.png` and `/tmp/example_ppt/output/result.json`. The real result contains per-slide evidence, input hashes, version changes, and the disclosed missing-Fig.-2 uncertainty.
