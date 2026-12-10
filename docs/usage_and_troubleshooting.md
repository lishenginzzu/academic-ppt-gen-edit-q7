# Usage, CLI Reference, Dependencies & Troubleshooting

## 1. Dependencies & Graceful Fallbacks

| Dependency | Role | Required? | Fallback Behavior |
|---|---|---|---|
| Python 3.8+ | Runtime for all scripts | Required | — |
| `python-pptx` (>= 0.6.21) | Reading, building, and editing `.pptx` | Required | — |
| `lxml` (>= 4.9) | Canonicalized OpenXML hashing (`c14n2`) & theme inspection | Required | — |
| `Pillow` (`PIL`) | Aspect-ratio locking, image distortion audit, `contact_sheet.png` | Recommended | Skips contact sheet & pixel aspect audit; falls back to 16:9 box fit |
| `PyMuPDF` (`fitz`) | Primary PDF text/image extraction, high-DPI region cropping, PDF→PNG fallback | Recommended | Falls back to `pdfplumber` → `pypdf` for text; uses `pdftoppm` for PNG |
| `openpyxl` | Reading `.xlsx` data tables | Optional | Only needed when input contains `.xlsx` tables |
| LibreOffice (`soffice` / `libreoffice`) | Real `.pptx` → `.pdf` rendering | Required for visual QA | If absent, `verify_deck.py` reports `render_status: "failed_no_soffice"` honestly; `assemble_result.py` marks `status: "partial"` |
| `pdftoppm` (Poppler) | Fast `.pdf` → `.png` rasterization | Recommended | Automatically falls back to `PyMuPDF` (`fitz`) |
| `fc-list` (fontconfig) | Detecting missing container fonts | Optional | Skips font-availability warning if unavailable |

Always inspect `environment/resources.yaml` and run `scripts/inspect_workspace.py` first in any new container rather than assuming local packages exist.

---

## 2. Complete CLI Reference

### `scripts/inspect_workspace.py`
- **Purpose**: Discover inputs (with SHA-256 hashes), `case.json` contract, `task.md`, installed Python libraries, CLI tools, and system fonts; optionally bootstrap `/app/output/result.json` immediately.
- **Usage**:
  ```bash
  python scripts/inspect_workspace.py --input-dir /input --work-dir /app/work --output-dir /app/output --bootstrap-result /app/output/result.json
  ```
- **Output**: `/app/work/intake_report.json` (and initial `/app/output/result.json` if `--bootstrap-result` is set).

### `scripts/extract_sources.py`
- **Purpose**: Extract real text (with `=== PAGE N ===` anchors), tables, and embedded images from PDF/CSV/TSV/XLSX/MD inputs; also supports exact normalized PDF region cropping.
- **Batch extraction**:
  ```bash
  python scripts/extract_sources.py --input-dir /input --out-dir /app/work/extracted --render-pages --dpi 180
  ```
- **Single-figure high-DPI crop** (normalized `[x0, y0, x1, y1]` in `[0, 1]`):
  ```bash
  python scripts/extract_sources.py --crop-pdf /input/paper.pdf --crop-page 4 --crop-box 0.08,0.12,0.92,0.48 --crop-out /app/work/extracted/fig2.png --dpi 240
  ```

### `scripts/inspect_pptx.py`
- **Purpose**: Profile template layouts, placeholders, theme colors/fonts, and existing deck slides/shapes/XML hashes.
- **Usage**:
  ```bash
  python scripts/inspect_pptx.py --pptx /input/template.pptx --out /app/work/template_profile.json
  ```

### `scripts/build_deck.py`
- **Purpose**: Build an editable `.pptx` from `deck_spec.json` + real template, emit `versions/v1.pptx`, `evidence_map.json/.md`, and `version_ledger.json`.
- **Usage**:
  ```bash
  python scripts/build_deck.py --spec /app/work/deck_spec.json --template /input/template.pptx --out-pptx /app/output/presentation.pptx --work-dir /app/work
  ```
- **Optional flag**: `--keep-template-slides` keeps pre-existing slides in the template instead of clearing them.

### `scripts/edit_deck.py`
- **Purpose**: Apply surgical local edits (`edit_ops.json`, including `replace_substring` and `move_resize_shape`), enforce **Protected-Token Guard** (blocking unauthorized changes to numbers/percentages/Fig/Table/Eq citations) and Master + Untouched-Slide OpenXML invariance, generate `diff_<round>.json/.md`, save `versions/v{N}.pptx`, and update `rollback_manifest.json`.
- **Apply edit round**:
  ```bash
  python scripts/edit_deck.py --in-pptx /app/output/presentation.pptx --ops /app/work/edit_ops_r1.json --out-pptx /app/output/presentation.pptx --work-dir /app/work
  ```
- **One-command rollback**:
  ```bash
  python scripts/edit_deck.py --rollback --work-dir /app/work --to-version v1 --out-pptx /app/output/presentation.pptx
  ```

### `scripts/verify_deck.py`
- **Purpose**: Render `.pptx` → `.pdf` → `.png` + `contact_sheet.png` and audit slide budget, duration pacing sum (`--duration-minutes`), bounds, overlap, overflow, image aspect ratio, missing fonts, speaker notes, evidence/numeric grounding, figure/table/equation citation existence (`CITATION_NOT_IN_SOURCE`), and optional **before/after PDF pixel-diff scope audit** (`--before-pdf`, `--allow-visual-slides`, `--visual-window`). The pixel diff works with either PyMuPDF or a `pdftoppm`+Pillow fallback, and applies a small Gaussian blur + grayscale threshold (`--pixel-blur`, `--pixel-threshold`, `--pixel-min-change`) to absorb LibreOffice sub-pixel anti-aliasing noise on untouched slides.
- **Usage**:
  ```bash
  python scripts/verify_deck.py --pptx /app/output/presentation.pptx --out-dir /app/output/qa --target-slides 10 --duration-minutes 10 --evidence-map /app/work/evidence_map.json --source-dir /app/work/extracted --before-pdf /app/work/baseline.pdf --allow-visual-slides 2,3
  ```
- **Optional flag**: `--skip-render` runs structural/evidence QA only (useful in environments without LibreOffice, though final deliverables should always be rendered where LibreOffice is available).

### `scripts/assemble_result.py`
- **Purpose**: Preserve all original `output_contract` fields and `case_id` from `/input/case.json`, merge source SHA-256/size provenance from `intake_report.json` (`--intake-report`), verify deliverable files exist on disk, and emit `/app/output/result.json`.
- **Usage**:
  ```bash
  python scripts/assemble_result.py --case-json /input/case.json --pptx /app/output/presentation.pptx --evidence-map /app/output/audit/evidence_map.json --qa-report /app/output/qa/qa_report.json --version-ledger /app/output/audit/version_ledger.json --intake-report /app/work/intake_report.json --out /app/output/result.json
  ```
- **Contract escape hatch**: if the case's `output_contract` declares fields beyond the standard set, supply `--extra-fields extra.json` (a JSON object merged last) so no declared field stays `null`.

---

## 3. Slide-Count, Template & Export Constraints
1. **Slide Count**: Always honor the exact slide count / duration specified in `/input/case.json` or `task.md`. Pass `--target-slides N` to `verify_deck.py` to enforce it automatically.
2. **Template Fidelity**: Never discard the provided template `.pptx` to start from a blank default presentation. Always inspect layouts first and target real placeholder indices.
3. **Export Integrity**: Always run `verify_deck.py` without `--skip-render` in the Harbor container so real PDF and PNG previews exist in `/app/output/qa/render/`.
4. **Local-Edit Baseline**: Before the first edit round on an existing deck, render the pre-edit deck (`verify_deck.py --out-dir /app/work/baseline_qa`) and keep its PDF as `--before-pdf` for the post-edit pixel-diff scope audit.

---

## 4. Known Issues & Troubleshooting
- **LibreOffice hangs or fails on parallel/headless runs**: `verify_deck.py` isolates each invocation with `-env:UserInstallation=file:///tmp/lo_profile_<rand>` and `--norestore`. If it still times out on very large embedded images, downscale oversized raster images (> 3000px wide) before inserting.
- **CJK Font Substitution in Linux Containers**: Templates designed on Windows/macOS often specify `Microsoft YaHei`, `SimHei`, or `PingFang SC`. Linux containers typically substitute `Noto Sans CJK SC` or `WenQuanYi Zen Hei`, which have slightly wider glyph metrics. Keep bullet text concise (≤ 42 Chinese characters/bullet) so fallback fonts never clip.
- **Complex SmartArt / Grouped Shapes in Existing Decks**: `python-pptx` has limited support for editing nested SmartArt XML directly. When a starting deck contains SmartArt or grouped shapes that cannot be edited safely in place, document the limitation in `uncertainties` rather than corrupting the slide XML.
- **Scanned (Image-Only) PDFs**: If `extract_sources.py` reports near-zero extracted text characters per page, the PDF may be scanned. Render pages (`--render-pages`) to inspect visually and record OCR/readability uncertainties honestly in `result.json`.
