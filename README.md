# Paper to Academic Slides Skill

A text-only Skill package that turns a **real research paper PDF** into an
**editable, template-aware academic presentation** with page-level evidence mapping,
speaker notes, rendered previews, and a contract-complete `result.json`.

## Start here

- [`SKILL.md`](SKILL.md) — operating manual for the agent: hard rules, fast path,
  plan review requirements, template/starting-deck rules, rendering/audit loop, and
  honest failure handling.
- [`SUBMISSION.md`](SUBMISSION.md) — task understanding, work description, verified
  local test summary, limits, and usage.
- [`references/`](references/) — input/output contract, extraction/evidence rules,
  `plan.json` schema, template/render contract, quality checklist, troubleshooting.
- [`examples/`](examples/) — synthetic minimal case/task/plan examples (explicitly
  labeled; not hidden evaluation cases).
- [`scripts/`](scripts/) — deterministic pipeline:
  `inspect_case.py` → `extract_paper.py` → `plan_deck.py` → `build_deck.py` →
  `render_and_audit.py` → `finalize` (or `run_pipeline.py`), plus
  `validate_package.py`.

## Quick run

```bash
SKILL_DIR=/skills/weekly-skill
python3 "$SKILL_DIR/scripts/inspect_case.py" /input --work /app/work
python3 "$SKILL_DIR/scripts/extract_paper.py" --input /input --work /app/work
python3 "$SKILL_DIR/scripts/plan_deck.py" draft --work /app/work
# review paper_digest.md + plan_summary.md and edit plan.json
python3 "$SKILL_DIR/scripts/plan_deck.py" check --work /app/work
python3 "$SKILL_DIR/scripts/run_pipeline.py" --input /input --work /app/work --output /app/output
```

## Design highlights

- **Actual input reading + evidence**: PyMuPDF text/figures/tables/sections, OCR
  fallback for scanned PDFs, sentence-level quotes with page/block ids, quote and
  number/unit traceability checks.
- **Template fidelity**: keeps master/theme/layouts and protected-part SHA-256
  hashes; supports template-only, starting-deck adaptation, and clean fallback mode.
- **Honest rendering**: uses LibreOffice/helper when available; otherwise writes a
  clearly labeled schematic preview and records `is_real_office_render=false` with
  `status=partial`. Never claims an Office render that did not happen.
- **Contract completeness**: mirrors explicit output paths (for example
  `deliverables/deck.pptx`), maps every `output_contract` field, and records
  inferred/unresolved fields, sources, uncertainty and change log.
- **Robust failure handling**: corrupt/encrypted PDFs and fatal stages still leave a
  truthful `result.json` with `status=failed` and the failing stage/reason.

## Local verification status

Three synthetic cases (English template + exact 7 slides; Chinese starting deck +
max 6 slides + nested contract paths; scanned PDF + OCR + exact 5 slides) and a
corrupt-PDF failure test were run locally. All successful builds passed the
18-check audit with 0 failures and 1 warning (`real_office_render` fallback) on the
development machine, which has no LibreOffice; real Office rendering is expected in
the evaluation container when `office-renderer`/LibreOffice is available.

No API keys, tokens, credentials, binary outputs, or test artifacts are included in
this repository. See [`SUBMISSION.md`](SUBMISSION.md) for full details and limits.
