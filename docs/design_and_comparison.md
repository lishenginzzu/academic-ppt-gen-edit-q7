# Design Rationale, Verifiable Innovation & Comparison Protocol

## 1. Engineering Boundary

The Skill separates responsibilities that have different failure modes:

- **Agent reasoning**: read the scientific sources, select the narrative arc, decide page roles, write source-grounded claims and notes, and translate user feedback into declarative specifications.
- **Deterministic tools**: profile real PPTX layouts, validate data structures, preserve assets, edit targeted shapes, compare OpenXML parts, render PDF/PNG, bind artifact hashes, archive versions, and assemble the original result contract.

This division does not automate scientific judgment. It makes the consequences of that judgment inspectable and prevents a final file from being authenticated by stale or missing checks.

## 2. Method Improvements Implemented in V5

### Current-artifact identity

The builder and editor record the PPTX SHA-256 in evidence and version metadata. The verifier records the same identity plus PDF and per-page PNG hashes/page counts. The assembler independently recomputes the current PPTX identity and refuses `completed` when QA, evidence, PDF, or PNG files belong to another version.

This closes a specific failure left in V4: a deck edited after QA could still reuse the earlier report and previews.

### Transactional local editing

Edits are applied to a candidate file rather than directly overwriting the delivery. Exact-selector failures, unauthorized scientific-token changes, or master/layout/theme/notes-master/untouched-slide collateral reject the candidate. Only an accepted candidate updates the delivery, snapshots, evidence, diffs, ledger, and rollback manifest.

The invariance check extends beyond slide-master XML to related OPC parts. It remains a technical integrity check, not proof that the edited claim is scientifically correct.

### Evidence and rollback state synchronization

Every accepted edit or rollback updates page numbers, actual titles, PowerPoint slide IDs, deck version, and PPTX hash. A Mode B deck without a map receives a non-empty `uncertain_source_gap` inventory; the status explicitly says that the starting PPTX is not independent scientific verification.

The audit archive copies editable snapshots and rewrites paths. `edge_case_test.py` performs rollback from that archive and checks byte equality with the original starting deck.

### Contract-safe delivery

The assembler supports field-list contracts and JSON Schema-style contracts, including nested properties and `additionalProperties: false`. Unknown required values must come from truthful extra fields. Missing values or invalid schema results downgrade delivery instead of silently retaining `null` placeholders.

## 3. Local Evidence Actually Produced

All evidence below comes from synthetic text-only fixtures that generate real runtime PPTX/PDF/PNG files in temporary directories. These are not official cases, base-Agent trajectories, or platform scores.

### `self_test.py`

Observed in the final V5 run:

- five-slide real-template generation and local editing;
- zero QA errors and zero QA warnings;
- five PDF pages and five PNG previews for five PPTX slides;
- actual pre-edit/post-edit PDF pixel-scope status `pass`, with only Slides 2–3 allowed to change;
- master and untouched-slide invariance `true`;
- rollback to v1 and restoration of v2 both byte-exact, with evidence hashes synchronized;
- current evidence hash matches final QA hash;
- a PPTX modified after QA is rejected for `completed` delivery;
- self-contained audit archive created;
- final synthetic contract status `completed`.

### `edge_case_test.py`

Observed in the final V5 run:

- Mode B baseline evidence created for a three-slide starting deck with no initial map;
- three real PDF/PNG pages, zero QA errors;
- nonexistent shape ID and unauthorized `3 seeds → 5 seeds` both blocked without changing the delivery hash;
- rollback from the archived audit restored the starting deck byte-for-byte;
- strict `additionalProperties: false` result passed JSON Schema validation and was `completed`;
- Chinese names that normalize to the same ASCII stem did not collide;
- two 205-row CSV inputs were fully exported without truncation.

### Minimal example visual review

The documented minimal example was run through `assemble_result.py` and returned `completed`. Its four-page LibreOffice contact sheet was inspected. This review exposed and led to fixes for long-title intrusion, cover-subtitle overflow, and unscaled built-in blank-layout coordinates. The final example returned zero QA errors/warnings and retained its explicit missing-Fig.-2 uncertainty.

## 4. What the Synthetic Comparison Does and Does Not Show

`self_test.py --benchmark-comparison` constructs a deliberately naive two-page script deck with a wrong page count, generic title, missing notes, rounded value, and fabricated citation. In the final local run:

| Metric | Naive synthetic script | Skill pipeline |
|---|---:|---:|
| QA errors | 1 | 0 |
| QA warnings | 5 | 0 |
| Evidence map emitted | No | Yes |
| Protected-token guard | No | Yes |
| Version diff and rollback | No | Yes |

These counts describe that fixture only. They do **not** estimate improvement over the competition's base Agent, scientific content quality, or human-rated visual quality. The comparison is useful as a regression test for whether the claimed mechanisms execute, not as proof of the official 25-point usage-gain dimension.

## 5. Fair Base-Agent Evaluation Protocol

The official comparison must use the same case materials and constraints for both conditions. For each repetition, preserve native trajectories and record:

1. **Completion**: required page count/order/roles/notes, editable PPTX, full PDF/PNG, and valid original output contract.
2. **Scientific fidelity**: exact key values, units, figure/table labels, and page-level source locators checked against the original material; include negative findings and missing evidence.
3. **Template integrity**: real master/layout use, footer/theme retention, missing-font disclosures, and exported visual inspection.
4. **Edit isolation**: untouched-part invariance, actual rendered changes limited to requested pages where applicable, and successful rollback.
5. **Efficiency**: model requests and wall-clock time to first valid rendered checkpoint, failed command count, manual repair count, and final total runtime.

Report all repetitions rather than selecting the best run. Do not replace the base Agent with the deliberately naive script in any formal claim.

## 6. Scope Boundary with Other Presentation Approaches

The package is most useful when a task requires native PPTX editing, existing institutional masters, source-level audit trails, and repeated local changes. A one-way document renderer may be simpler when native PPTX editing, version rollback, and per-page evidence are not required. Interactive design software remains necessary for complex vector illustration, animation, SmartArt-heavy revision, and detailed visual art direction.

No claim of superiority over a specific commercial product or external open-source system is made without a versioned, reproducible comparison.
