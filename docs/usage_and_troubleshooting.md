# Usage, CLI Reference, Dependencies & Known Limitations

## 1. Execution Order

The supported final pipeline is:

1. `inspect_workspace.py`
2. `extract_sources.py` and `inspect_pptx.py`
3. `build_deck.py` **or** an explicit starting-deck copy followed by `edit_deck.py`
4. `verify_deck.py`
5. `archive_audit.py`
6. `assemble_result.py`

The exact Harbor commands and Mode A/B selection rules are in `SKILL.md`. Do not skip the starting-deck copy, final evidence map, audit archive, or current-artifact QA.

## 2. Dependencies

| Dependency | Purpose | Required behavior |
|---|---|---|
| Python 3.8+ | Runtime | Required |
| `python-pptx >= 0.6.21` | Read/build/edit PPTX | Required |
| `lxml >= 4.9` | Canonical OpenXML hashing and theme inspection | Required |
| `Pillow` | Image fitting, PNG metadata, contact sheets, pixel audit | Required for full QA |
| `jsonschema` | Deck-spec and output-contract validation | Required for strict schema validation; builder has only a limited manual fallback |
| `PyMuPDF` (`fitz`) | PDF text/images, high-DPI region crop, raster fallback | Required for `--crop-pdf`; otherwise one of `pdfplumber`/`pypdf` may provide PDF text |
| `openpyxl` | XLSX extraction | Required when XLSX input exists |
| `matplotlib` | 300-DPI `academic_chart` | Required for that visual kind; native charts do not need it |
| LibreOffice | Real PPTX→PDF rendering | Required for `completed` delivery |
| Poppler `pdftoppm` + `pdfinfo` | PNG rasterization and PDF page count | Recommended; raster fallback uses PyMuPDF |
| `fc-list` | Installed-font inventory | Optional; missing font checks are limited without it |

Install Python dependencies with:

```bash
python -m pip install python-pptx lxml pillow jsonschema pymupdf openpyxl matplotlib
```

Install LibreOffice and Poppler separately. Always inspect `environment/resources.yaml` in the evaluation container.

## 3. CLI Reference

### `inspect_workspace.py`

```bash
python scripts/inspect_workspace.py \
  --input-dir /input --work-dir /app/work --output-dir /app/output \
  --bootstrap-result /app/output/result.json
```

Writes input paths, SHA-256/size provenance, inferred mode, case-contract preview, available modules/renderers, and fonts. The inferred mode is advisory; read `task.md` to resolve template versus starting-deck roles. The bootstrap is an `in_progress` checkpoint, not a valid final result.

### `extract_sources.py`

```bash
python scripts/extract_sources.py \
  --input-dir /input --out-dir /app/work/extracted \
  --render-pages --max-render-pages 30 --dpi 180
```

- PDF text retains page anchors. Page rendering is capped per PDF; the cap does not truncate text extraction.
- Markdown/TXT is normalized to UTF-8 text under `corpus/`.
- CSV/TSV is fully exported. XLSX sheets are exported to CSV plus searchable text; formula cells without cached values are flagged.
- Derived names contain a short hash to prevent Chinese or normalized-name collisions. `source_manifest.json` maps original source names to derived files, and `verify_deck.py` consumes that mapping.
- Any failed/unavailable source produces `status=partial`, a nonzero exit, and an explicit manifest record. Successfully extracted sources remain usable.

Single-figure crop:

```bash
python scripts/extract_sources.py \
  --crop-pdf /input/paper.pdf --crop-page 4 --crop-box 0.08,0.12,0.92,0.48 \
  --crop-out /app/work/extracted/fig2.png --dpi 240
```

The crop is a normalized `(x0,y0,x1,y1)` rectangle and requires PyMuPDF. The page-render cap does not limit a requested single crop.

### `inspect_pptx.py`

```bash
python scripts/inspect_pptx.py --pptx /input/template.pptx --out /app/work/template_profile.json
```

Reports slide dimensions, masters/layouts, placeholders, theme information, existing shapes, and hashes. Run it separately on a starting deck and use its exact shape IDs/names for edit operations.

### `build_deck.py`

```bash
python scripts/build_deck.py \
  --spec /app/work/deck_spec.json --template /input/template.pptx \
  --out-pptx /app/output/presentation.pptx --work-dir /app/work
```

- An explicitly supplied template path that is missing, unreadable, corrupt, or identical to the output path is an error.
- Omit `--template` only when blank generation is allowed. Only this explicit blank path rescales the built-in 4:3 layouts to 16:9; real templates are never geometrically rescaled.
- `--keep-template-slides` retains existing pages and includes them in evidence numbering. Do not use it merely to repair an invalid template path.
- Validates the deck schema, target slide count, chart categories/series lengths, finite values, and visual kind. `value_labels` preserves displayed source precision on academic charts.
- Emits PPTX, `versions/v1.pptx`, current-hash evidence JSON/Markdown, v1 diff, version ledger, and rollback manifest. Output writes are atomic.

### `edit_deck.py`

```bash
python scripts/edit_deck.py \
  --in-pptx /app/output/presentation.pptx --ops /app/work/edit_ops.json \
  --out-pptx /app/output/presentation.pptx --work-dir /app/work
```

- Exact `shape_id`/`placeholder_idx` misses and ambiguous name/text matches abort the round.
- Scientific-token protection covers text, tables, notes, inserted slides, and captions. An intentional fact change needs `allow_fact_change: true` plus a concrete `evidence_ref`.
- Candidate edits are staged. Master/layout/theme/notes-master or untouched-slide collateral prevents promotion of the candidate and returns `LOCAL_EDIT_COLLATERAL`.
- Accepted edits update evidence page numbers/titles/hash/version, diffs, snapshots, ledger, and rollback metadata.
- A missing Mode B evidence map triggers an explicit `uncertain_source_gap` inventory from the starting PPTX. It is not independent scientific verification.

Rollback:

```bash
python scripts/edit_deck.py \
  --rollback --work-dir /app/output/audit --to-version v1 \
  --out-pptx /app/output/presentation.pptx
```

Rollback synchronizes the ledger and evidence to the restored hash. It invalidates prior QA; rerun `verify_deck.py`, `archive_audit.py`, and `assemble_result.py` before delivery.

### `verify_deck.py`

```bash
python scripts/verify_deck.py \
  --pptx /app/output/presentation.pptx --out-dir /app/output/qa \
  --target-slides 10 --duration-minutes 10 \
  --evidence-map /app/work/evidence_map.json --source-dir /app/work/extracted \
  --render-timeout 120 --raster-timeout 90 --deadline-seconds 240
```

Checks include slide count, pacing, recursive group-shape bounds/overlap, estimated text overflow, image aspect ratio, explicit font availability, notes, evidence coverage/title/hash/source references, lexical numeric grounding, and citation existence.

Rendering uses a clean staging directory and records PPTX/PDF/PNG hashes and page metadata. It requires equal PPTX/PDF/PNG page counts before publishing the render. QA errors produce a nonzero exit while preserving JSON/Markdown reports. `--skip-render` is diagnostic only and cannot support final `completed` delivery.

For same-count local edits:

```bash
--before-pdf /app/work/baseline_qa/render/presentation.pdf --allow-visual-slides 2,3
```

Optional repeatable `--visual-window 'slide:x0,y0,x1,y1'` narrows the allowed region. Pixel controls: `--pixel-blur`, `--pixel-threshold`, `--pixel-min-change`. This is a rasterized page-index comparison, not semantic image comparison; do not use it as proof after arbitrary reorder/insert/delete operations.

### `archive_audit.py`

```bash
python scripts/archive_audit.py \
  --work-dir /app/work --output-dir /app/output \
  --pptx /app/output/presentation.pptx
```

Copies editable snapshots, specs, edit operations, diffs, evidence, intake, extracted products, and chart assets into `/app/output/audit`. Ledger and rollback paths are rebound to the archive. `archive_manifest.json` records file sizes and SHA-256 hashes. Evidence files remain byte-identical to those checked by QA.

### `assemble_result.py`

```bash
python scripts/assemble_result.py \
  --case-json /input/case.json --pptx /app/output/presentation.pptx \
  --evidence-map /app/output/audit/evidence_map.json \
  --qa-report /app/output/qa/qa_report.json \
  --version-ledger /app/output/audit/version_ledger.json \
  --intake-report /app/output/audit/intake_report.json \
  --out /app/output/result.json
```

Supports `properties`/JSON Schema, `required_fields`, `fields`, and plain field templates, including nested properties, defaults, enums, required fields, and `additionalProperties: false`. Semantic fields are populated from verified artifacts. For an unrecognized required field:

```bash
--extra-fields /app/work/extra_contract_fields.json
```

Extra fields cannot overwrite verified core identity/status/deliverables. Missing required values, stale QA/evidence hashes, wrong page counts, absent recovery materials, or schema-validation failure prevent `completed`. `partial` means the JSON was written honestly but delivery blockers remain.

## 4. Verification Commands

```bash
python scripts/self_test.py
python scripts/edge_case_test.py
python scripts/self_test.py --benchmark-comparison
```

The first suite exercises real-template generation, local editing, two-way rollback, actual before/after PDF pixel comparison, full-page rendering, archive creation, and stale-QA rejection. The second exercises Mode B without an initial evidence map, strict output Schema, archived rollback, negative edit targets, and source-name collisions. The comparison uses a deliberately naive synthetic script, not a base Agent.

## 5. Known Limitations and Required Manual Review

- **Semantic scientific correctness**: source/exact-value checks are lexical and structural. They do not prove that a paraphrase, chart, or causal claim is scientifically correct. Read the sources and final slides.
- **Raster/OCR**: scanned PDFs and image-only figures may need external OCR or manual reading. The tools do not infer numeric data from pixels.
- **SmartArt/complex XML**: arbitrary SmartArt, animations, embedded OLE objects, and unsupported grouped constructs may not be safely editable. Record the limitation rather than forcing a rewrite.
- **Run formatting**: an exact replacement inside one run preserves its style. Replacements spanning multiple runs/paragraphs may require manual inspection of mixed bold, color, hyperlinks, and bullet formatting.
- **Fonts and text fit**: inherited theme fonts and text overflow are only partially observable through `python-pptx`; the overflow check is an estimate. Inspect the actual PDF/PNG contact sheet, especially for CJK substitution and long titles.
- **Pixel scope**: anti-aliasing tolerance can hide very small visual changes, and page-index diffing is unsuitable for arbitrary structural edits. OpenXML invariance and human review remain necessary.
- **XLSX formulas**: cells without cached values are not recalculated. Recalculate in a spreadsheet application before using their results.
- **Budget control**: extraction/render caps and per-verifier deadlines are implemented, but there is no single watchdog spanning every separate CLI call. The Agent must reserve time for final archive and result assembly.
- **Contract semantics**: unknown custom fields require truthful `--extra-fields`; the assembler cannot infer arbitrary scientific meaning from a field name.
