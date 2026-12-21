# Local validation record

This file records the synthetic regression matrix used while developing the Skill.
It is a development record, not a claim about hidden evaluation cases or official
platform scores.

## Synthetic cases

| Case | Input shape | Contract / template | Local audit |
|---|---|---|---|
| Case A | 4-page English paper, 1 data figure, 1 table | template-only, exact 7 slides, 11 contract fields | 27 checks, 0 fail, 1 warn (no local office renderer) |
| Case B | 4-page Chinese paper | starting deck, max 6 slides, nested `deliverables/...` paths | 27 checks, 0 fail, 1 warn |
| Case C | image-only scanned PDF | exact 5 slides, OCR path with bounded OCR and honest fallback | 27 checks, 0 fail, 1 warn |
| Case A10 | Case A paper | exact 10 slides, continuation insertion | 27 checks, 0 fail, 1 warn |
| Case Complex | two-column synthetic paper with equation block, schematic figure, data figure, table | template-only, exact 8 slides | 27 checks, 0 fail, 1 warn; schematic not paired with numeric result bullets |

Additional checks run locally:

- template-vs-starting-deck hash conflict and explicit task priority cues;
- corrupt PDF failure path (writes a truthful failure result, no fabricated deck);
- cross-language plan check (`language_mismatch` is an error in `plan_deck.py check`,
  while the built deck audit is a warning by default unless `PAPERDECK_STRICT_LANGUAGE=1`);
- `plan_summary.md` translation todo generation;
- `evidence_map.json` numeric and per-bullet evidence records;
- `run_summary.json` renderer probe and audit failure diagnostics.

## Environment caveat

The development machine has no LibreOffice/office-renderer, so local PDF/PNG previews
are explicitly labeled schematic fallbacks and local `result.json.status` is `partial`
with `render_partial`. The evaluation container is expected to use the real renderer
when available; `run_summary.json` records `is_real_office_render` and
`renderer_probe` so the difference is visible.
