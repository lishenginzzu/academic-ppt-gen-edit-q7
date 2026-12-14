# Design Rationale, Innovation Evidence & Evaluation Protocol

## 1. Core Design Philosophy

Academic slide generation and editing is fundamentally different from generic marketing deck creation:
- **Scientific correctness outweighs visual ornament**: A single rounded or fabricated p-value or mismatched figure caption invalidates an academic talk.
- **Real institutional templates must be respected**: Universities, labs, and conferences mandate specific `.pptx` Slide Masters, fonts, color schemes, and footers.
- **Iteration is the norm, not the exception**: Advisors and co-authors routinely request targeted edits ("compress Slide 3 for a 10-minute defense", "update Table 2 cell (2,3)", "swap Slide 5 and Slide 6") where collateral damage to other slides or masters is unacceptable.

To solve these systematically within the Harbor execution budget (64 requests, 900s), this Skill separates **LLM reasoning** (reading the paper, choosing the narrative arc, writing claim-driven bullets, drafting targeted edit specs) from **deterministic engineering** (inspecting OpenXML layouts, binding placeholders, locking image aspect ratios, hashing slide masters/untouched slides, rendering PDF/PNGs, auditing geometry/numbers, and assembling contract-safe JSON).

---

## 2. Comparative Positioning Matrix (Innovation Evidence)

| Capability Dimension | Base LLM Agent (Ad-hoc `python-pptx`) | Open-Source Generators (Marp / Beamer / Paper2Slides) | Commercial Add-ins (Copilot / Gamma / Beautiful.ai) | This Skill (`academic-ppt-gen-edit`) |
|---|---|---|---|---|
| **Real `.pptx` Master & Placeholder Lock** | Often creates blank slides with hardcoded coordinates, breaking theme/footers | Mostly outputs Markdown/PDF/HTML; weak native `.pptx` master fidelity | Uses proprietary cloud templates; struggles with arbitrary local university `.pptx` masters | Inspects real `.pptx` masters/layouts via `inspect_pptx.py` and binds real placeholders |
| **Surgical Local Editing + Zero Collateral Damage** | Re-writes whole deck or mutates styles unpredictably across slides | Requires regenerating entire deck from source | Manual GUI edits; no programmatic isolation guarantee | `edit_deck.py` edits exact `(slide_index, shape_id)` (`replace_substring`, `move_resize_shape`, etc.) with **Protected-Token Guard** + **OpenXML SHA-256 invariance guard** + **PDF Pixel-Diff Scope Audit** |
| **Figure Provenance Policy (Crop vs Replot)** | Frequently invents synthetic matplotlib curves or stretches raster images | Often drops figures or embeds raw uncropped pages | Often inserts decorative stock art | Classifies assets (`original_figure_crop` vs `replotted_from_exact_table` vs `missing_source_flagged`); locks aspect ratio; prohibits fake curves |
| **Slide-Level Evidence & Numeric Grounding** | Ad-hoc; prone to casual rounding (`94.37%` → `94%`) | Rarely emits machine-readable slide-to-paper locator maps | No paper-to-slide provenance ledger | Mandatory `evidence_map.json/.md` + automated decimal-number corpus check in `verify_deck.py` |
| **Version Ledger, Slide Diff & Rollback** | Overwrites `.pptx` in place; loses history after 2–3 turns | Git works on Markdown, not native `.pptx` shapes/notes | Cloud version history; not CLI-auditable or offline | Immutable `versions/v{N}.pptx` snapshots + `diff_*.json/.md` + one-command `--rollback` |
| **Closed-Loop Render & Layout QA** | Frequently skips PDF/PNG export or misses overlap/overflow | Relies on manual visual inspection | Cloud preview only; no offline QA JSON | Automated LibreOffice PDF + PNG + `contact_sheet.png` + bounds/overlap/overflow/font/notes QA |

### Clear Scope Boundaries
- This Skill does **not** replace interactive graphic design software for custom vector illustrations or complex animation choreography.
- When LibreOffice is absent from a host environment, structural/XML QA still runs, while visual PDF/PNG verification is honestly flagged as incomplete (`partial`) rather than bypassed.

---

## 3. Reproducible Fair-Comparison Protocol (Base Agent vs Skill Agent)

To objectively verify quality gain and efficiency gain under identical paper, template, and runtime budgets (as in Harbor's 3-case × 3-repetition evaluation):

1. **Identical Inputs & Constraints**: Both Base Agent and Skill Agent receive the exact same `/input/case.json`, `task.md`, source PDF/tables, real `.pptx` template (and starting deck for edit cases), and identical 64-request / 900-second budget.
2. **Objective Quality Metrics**:
   - **Template Preservation Rate**: Master XML SHA-256 match + footer/theme retention.
   - **Layout Integrity**: Count of `SHAPE_OUT_OF_BOUNDS`, `SHAPE_OVERLAP`, `IMAGE_ASPECT_DISTORTION`, and `POSSIBLE_TEXT_OVERFLOW` errors in `verify_deck.py`.
   - **Scientific & Numeric Fidelity**: Zero fabricated figures/curves; exact match of key metrics/units/citations against `evidence_map.json` and source files.
   - **Edit Isolation**: On local edit tasks, `untouched_slides_preserved == true` and availability of slide-by-slide diff + working rollback.
   - **Contract & Render Completeness**: Valid `result.json` preserving all `output_contract` fields + real non-empty PDF and per-slide PNG previews.
3. **Objective Efficiency Metrics**:
   - Model turns to first valid rendered `v1` deliverable.
   - Number of failed/retried script executions and layout-rework rounds.
   - Wall-clock runtime within the 900-second ceiling.
