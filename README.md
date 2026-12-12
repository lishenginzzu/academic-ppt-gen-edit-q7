# Academic PPT Generation & Surgical Editing Skill

`academic-ppt-gen-edit` is an evidence-grounded Agent Skill for generating and locally editing editable academic PowerPoint presentations from real research materials and real PPTX templates or starting decks.

## What the Toolchain Enforces

- Real template/layout use; an explicitly supplied missing or corrupt template is a hard error.
- Declarative slide specifications with schema, slide-count, visual-provenance, and exact chart-data validation.
- Transactional local editing with exact shape targeting, scientific-token protection, and master/layout/theme/untouched-slide invariance checks.
- Page-level evidence and version metadata synchronized to the current PPTX SHA-256 after edits and rollback.
- Real LibreOffice PDF rendering, per-slide PNG previews, page-count checks, and actual before/after pixel-scope audit for local edits.
- Self-contained audit archives with editable snapshots and working, path-rebased rollback commands.
- `result.json` assembly that preserves the case's original contract, supports strict JSON Schema (`additionalProperties: false`), and rejects stale QA or previews.

The tools do not prove the semantic truth of a paper, perform OCR on all raster content, or replace manual review of the final rendered slides.

## Repository Layout

```text
SKILL.md
SUBMISSION.md
README.md
scripts/
  inspect_workspace.py
  extract_sources.py
  inspect_pptx.py
  build_deck.py
  edit_deck.py
  verify_deck.py
  archive_audit.py
  assemble_result.py
  self_test.py
  edge_case_test.py
references/
  slide_archetypes.json
  reusable_blueprints.json
  academic_design_rules.md
  exception_playbook.md
  schemas/
docs/
  usage_and_troubleshooting.md
  design_and_comparison.md
examples/minimal_example/
```

## Dependencies

Required for generation/editing:

- Python 3.8+
- `python-pptx >= 0.6.21`
- `lxml >= 4.9`
- `Pillow`
- `jsonschema`

Used when the corresponding input or output is requested:

- `PyMuPDF` (`fitz`), `pdfplumber`, or `pypdf` for PDF extraction; PDF region cropping requires PyMuPDF
- `openpyxl` for XLSX tables
- `matplotlib` for `academic_chart`
- LibreOffice (`soffice`/`libreoffice`) for real PPTX→PDF rendering
- Poppler (`pdftoppm`, `pdfinfo`) for PDF→PNG and independent page-count checks
- `fc-list` for container font checks

Install the Python packages with `python -m pip install python-pptx lxml pillow jsonschema pymupdf openpyxl matplotlib`. System renderers must be installed separately. Always inspect the evaluation container's `environment/resources.yaml`; do not assume a local package is available in Harbor.

## Quick Verification

From the submission root:

```bash
python scripts/self_test.py
python scripts/edge_case_test.py
python scripts/self_test.py --benchmark-comparison
```

The full tests require LibreOffice and Poppler. They create synthetic inputs and real runtime PPTX/PDF/PNG files only in isolated temporary directories; no binary artifacts are written into the submission tree.

Coverage includes:

- a real-template five-slide build, local edit, two-way byte-exact rollback, actual PDF pixel-scope comparison, evidence/hash identity, full-page rendering, and stale-QA rejection;
- Mode B starting-deck editing without a pre-existing evidence map, failed selectors, unauthorized integer edits, strict JSON Schema output, archived-audit rollback, Chinese-name collision handling, and complete CSV extraction;
- a deliberately naive synthetic script comparison, which is not a base-Agent benchmark and not an official score.

For the official execution workflow, read [SKILL.md](SKILL.md). For all CLI options and known limitations, read [docs/usage_and_troubleshooting.md](docs/usage_and_troubleshooting.md). For a runnable text-only interface example, see [examples/minimal_example/README.md](examples/minimal_example/README.md).
