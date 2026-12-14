# Academic PPT Generation & Surgical Editing Skill (`academic-ppt-gen-edit`)

A modular, evidence-grounded Agent Skill for generating, surgically editing, verifying, and iteratively versioning editable academic PowerPoint (`.pptx`) presentations from real research materials.

## Repository Layout

```text
submission/
├── SKILL.md                               # Agent Skill entry (YAML frontmatter + 6-stage workflow)
├── SUBMISSION.md                          # Competition overview (好任务 / 好作品 / 好效果)
├── README.md                              # This file
├── scripts/
│   ├── inspect_workspace.py               # Stage 1: Case, environment, tool & font intake
│   ├── extract_sources.py                 # Stage 2a: PDF/table/image extractor & high-DPI cropper
│   ├── inspect_pptx.py                    # Stage 2b: Template layout/master & deck XML profiler
│   ├── build_deck.py                      # Stage 3a: Template-locked declarative PPTX builder + evidence map
│   ├── edit_deck.py                       # Stage 3b: Surgical local editor + invariance guard + diff + rollback
│   ├── verify_deck.py                     # Stage 4: LibreOffice PDF/PNG renderer + layout/font/numeric QA
│   ├── assemble_result.py                 # Stage 5: Contract-safe result.json assembler
│   └── self_test.py                       # End-to-end local verification suite (uses temp dir)
├── references/
│   ├── slide_archetypes.json              # Reusable slide blueprints (empirical/survey/theoretical) & pacing
│   ├── academic_design_rules.md           # Claim-driven titles, numeric fidelity, provenance & template rules
│   ├── exception_playbook.md              # Deterministic recovery playbook for 8 failure modes
│   └── schemas/                           # JSON Schemas for deck_spec, edit_ops, evidence_map
├── docs/
│   ├── usage_and_troubleshooting.md       # CLI reference, dependencies, limits & troubleshooting
│   └── design_and_comparison.md           # Architecture, innovation evidence & evaluation protocol
└── examples/
    └── minimal_example/                   # Text-only illustrative example (NOT an official case)
```

## Quickstart (Local Verification)

1. Ensure Python 3.8+ with `python-pptx`, `lxml`, and `Pillow` installed (`pip install python-pptx lxml pillow`). Optional for full PDF extraction & rendering: `pymupdf` (`fitz`), `openpyxl`, `LibreOffice` (`soffice`), and `pdftoppm`.
2. Run the self-contained end-to-end verification suite (writes only to a temporary directory, never pollutes the submission tree):

```bash
python scripts/self_test.py
```

3. For full usage instructions, CLI flags, container notes, and troubleshooting, see `SKILL.md` and `docs/usage_and_troubleshooting.md`.
