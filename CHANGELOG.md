# Changelog

## 1.2.2
- `plan_summary.md` adds a `Translation todo` section listing slides/fields that still look like the source language (without changing status semantics; language check remains a warning by default).
- Storyline `problem` now prefers the Introduction/background quote before abstract/goal text.
- Render adapter probes `PAPERDECK_OFFICE_RENDERER`/`OFFICE_RENDERER_BIN`, tries additional helper CLI variants (`--output-dir`, subcommand forms), records `renderer_probe`, and bounds helper attempts to 240s.
- `run_summary.json` now includes failed audit checks, audit warnings, renderer probe/version/pages/preview counts and helper command count for faster partial diagnosis.
- No new fail checks and no output-contract shape changes in this release.

## 1.2.1
- Restored compatibility of `language_matches_task` to a warning by default; make it a `fail` only when `PAPERDECK_STRICT_LANGUAGE=1`. This avoids turning partially translated cross-language decks into `partial` automatically.
- Claim-style slide titles now require a clean, complete, short phrase (no ellipsis or mid-clause truncation); otherwise the draft falls back to stable section labels.
- Relaxed `notes_reference_evidence` matching to accept natural evidence references (paper/study/data/result/author/引用), reducing false warnings.

## 1.2.0
- Draft planner produces claim-style slide titles from supporting quotes (section labels remain fallback), adds explicit slide `role`, unique-title disambiguation, and a structured `storyline` (`problem`/`method`/`main_result`/`limitation`/`takeaway`) in plan and result.
- Language mismatch is now a `plan_deck.py check` error; audit adds `language_matches_task` and `notes_reference_evidence` (27 checks total).
- Finalize writes `run_summary.json` (status/status_reasons, renderer, audit, template, paper, contract diagnostics) and `contract_validation` in `result.json`.
- `.potx` template conversion fallback added to compatibility handling.
- `evidence_map.json` numeric evidence and audit checks remain aligned with the new 27-check report.
- `evidence_map.json` now adds `bullet_evidence`: each bullet is aligned to its best supporting quote (`quote_id`, page, locator, overlap score, verified flag).
- `language_matches_task` is now a `fail` check; untranslated decks become `status=partial` with `status_reasons` containing `language_mismatch`.
- Equation-like blocks now also get page-region image assets (`paper.json.equations[].image`) for optional visual use; captions/digest record the asset path.

## 1.1.0
- Added explicit target-language checks (`language_mismatch`) in `plan_deck.py check`.
- Improved automatic slide expansion order: continuation slides are inserted beside their section instead of appended after the conclusion.
- Template vs starting-deck conflicts now honor explicit task cues (`template_priority`) before falling back to theme/master/layout hash comparison.
- Added render adapters/probes for environment tools (`office-renderer`, `pdf-render-tool`, `pdf-text-tool`, `ocr-tool`, `font-discovery`), bounded command timeouts, and richer render records.
- OCR is bounded by page/time budgets (`PAPERDECK_MAX_OCR_PAGES`, `PAPERDECK_MAX_OCR_SECONDS`) and can fall back to `ocr-tool`; PDF text fallback can use `pdf-text-tool`.
- Dependency status is recorded during inspection; the pipeline fails early with an explicit message if python-pptx is missing.
- Audit expanded with text-overlap, notes-repetition, footer/page-number, table-structure, system-font-availability, schematic-vs-data, and rendered-text-consistency checks (25 checks total in this release; 27 in 1.2.0).
- OCR now marks result status `partial` consistently with the documented contract; status reasons are recorded; unresolved contract fields also force `partial`.
- Contract mapping has broader aliases and conservative value-shape adaptation for list/dict examples.
- Failure handling preserves an already built editable deck/PDF/previews as a partial deliverable.
- Package validator scans broader credential patterns and warns about Windows absolute paths; requirements declaration added.
- Captions now carry `figure_type` (`schematic`/`data`/`table`/`illustration`) and `is_quantitative`; audit warns when schematic figures are paired with quantitative/result claims, and non-primary papers are marked `supplementary` in source records.
- `extract_paper.py` no longer skips native table detection solely because PyYAML is absent (falls back with a recorded warning if `find_tables` fails) and records equation-like blocks in `paper.json`/digest for review.
- `evidence_map.json` now includes per-slide `numeric_evidence` with the matched source quote, page, locator, and verification flag for every number+unit token.
- Draft planner no longer pairs schematic/illustration figure captions with numeric result sentences: schematic slides now carry caption text and an explicit "not experimental data" note. Verified with a complex two-column synthetic case containing equations, schematic figure, data figure, and table.

## 1.0.0
- Initial submission version: template/starting-deck-aware editable PPTX generation, page-level evidence mapping, speaker notes, LibreOffice/helper render with honest schematic fallback, 18-check audit, contract result assembly, and local synthetic case tests.
