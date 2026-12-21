---
name: paper-to-academic-slides
description: "Convert a real research paper PDF into an editable academic slide deck that preserves a supplied PPTX template or adapts a starting deck, with page-level evidence mapping, speaker notes, rendered previews, and a contract-complete result.json. Triggers: paper to slides, academic PPT, 论文转PPT, 组会汇报, 答辩PPT, 学术汇报."
---

# Paper to Academic Slides

A deterministic pipeline plus an explicit review loop for turning an actual paper PDF
into an editable `.pptx` that follows the supplied template/starting deck and the
case's output contract. Scripts handle extraction, layout, rendering and auditing;
you (the agent) are responsible for scientific accuracy, concise wording, and honest
reporting of limitations.

## 0. Non-negotiable rules

1. **Read the actual files.** Read `/input/case.json`, `/input/task.md`, the PDF text
   layer, and the supplied template/starting deck. Never assume content from file
   names, labels, or case ids.
2. **Never fabricate.** Every number, unit, figure/table label, citation, author,
   venue, or limitation in the deck must come from the extracted paper text or
   supplementary material. If the PDF is scanned and OCR is unavailable, state the
   limitation instead of inventing content.
3. **Do not claim unperformed rendering.** `render_and_audit.py` records whether the
   previews came from a real Office renderer (`is_real_office_render: true`) or the
   labeled schematic fallback. Keep this distinction in `result.json`; never edit
   `render_record.json` to claim a real render that did not happen.
4. **Preserve the supplied design.** Use the template/starting deck's master, theme,
   layouts and fonts; do not flatten slides into images, rewrite theme colors, or
   replace the template with a default deck. Never modify files under `/input`.
5. **Meet the output contract.** `/app/output/result.json` must contain `case_id` and
   every field listed in `output_contract`, plus the actual pptx, PDF, previews,
   evidence map, plan, sources, uncertainty and change log. If the contract names
   explicit paths (for example `deliverables/deck.pptx`), those exact files must exist.
6. **Be honest about uncertainty.** Missing fonts, missing tables, OCR-only text,
   shortened bullets, clipped backups, fallback rendering, and inferred contract
   fields must be recorded in `result.json` (`uncertainty`, `limitations`,
   `change_log`) and in the audit report.
7. Work inside `/app/work`; write final deliverables only to `/app/output`. Treat the
   model/time budget (64 requests, 900 s) as a reason to use the scripts rather than
   hand-writing XML or iterating on dozens of cosmetic previews.

## 1. Locate the skill and paths

```bash
SKILL_DIR="${PAPERDECK_SKILL_DIR:-/skills/weekly-skill}"
INPUT="${PAPERDECK_INPUT:-/input}"
WORK="${PAPERDECK_WORK:-/app/work}"
OUT="${PAPERDECK_OUT:-/app/output}"
mkdir -p "$WORK" "$OUT"
```

All scripts take explicit paths; run them with `python3` (or `python` if `python3`
is absent). Scripts use only the standard library plus `python-pptx`, `PyMuPDF`
(`pymupdf`/`fitz`) and Pillow when available; missing optional tools degrade
explicitly and are recorded.

## 2. Fast path (use this unless the case is unusual)

```bash
# 1) inspect inputs, template/starting deck, constraints, output contract, tools
python3 "$SKILL_DIR/scripts/inspect_case.py" "$INPUT" --work "$WORK"

# 2) extract the actual PDF (text, sections, captions, figures, tables, quotes)
python3 "$SKILL_DIR/scripts/extract_paper.py" --input "$INPUT" --work "$WORK"

# 3) create a draft slide plan governed by slide-count/language/template rules
python3 "$SKILL_DIR/scripts/plan_deck.py" draft --work "$WORK"

# 4) READ the digest and case requirements, then review/rewrite /app/work/plan.json
#    (see sections 4-6 below; this is where quality is won)
python3 "$SKILL_DIR/scripts/plan_deck.py" normalize --work "$WORK" --fix-count
python3 "$SKILL_DIR/scripts/plan_deck.py" check --work "$WORK"

# 5) build editable PPTX from template/starting deck, render, audit, assemble output
python3 "$SKILL_DIR/scripts/build_deck.py" --work "$WORK" --out "$WORK/deck"
python3 "$SKILL_DIR/scripts/render_and_audit.py" render --work "$WORK" --dpi 120
python3 "$SKILL_DIR/scripts/render_and_audit.py" audit --work "$WORK"
python3 "$SKILL_DIR/scripts/render_and_audit.py" finalize --work "$WORK" --out "$OUT"
```

`run_pipeline.py` chains the same steps and tolerates non-fatal plan warnings:

```bash
# Full automatic draft (overwrites plan.json)
python3 "$SKILL_DIR/scripts/run_pipeline.py" --input "$INPUT" --work "$WORK" --output "$OUT" --redraft

# After you have edited plan.json, rebuild/render/audit/finalize without redrafting
python3 "$SKILL_DIR/scripts/run_pipeline.py" --input "$INPUT" --work "$WORK" --output "$OUT"
```

## 3. What to read before editing the plan

Read these files in this order (they are small):

1. `/input/task.md` and `/input/case.json` — task-specific requirements, audience,
   language, slide count or maximum, template/starting-deck rules, and the exact
   `output_contract` fields/paths.
2. `$WORK/case_info.json` — discovered files, `constraints`, `contract_fields`,
   `contract_paths`, `template_pptx`/`starting_deck_pptx`, `starting_deck_content`,
   `local_tools`, `python_modules`, `warnings`.
3. `$WORK/paper_digest.md` — paper metadata, section outline, captions, and numbered
   evidence quotes with page/block locators. Read it fully; check numbers and units.
4. `$WORK/starting_deck.json` if it exists — the supplied draft's existing titles,
   bullets, layouts, and notes. Keep useful framing/notes where consistent with the
   paper; do not copy unverified claims.
5. `$WORK/plan_summary.md` and `$WORK/plan_issues.json` after drafting — check the
   `Translation todo` section first if the task language differs from the paper; then
   open `$WORK/plan.json`.

If `paper_digest.md` shows `needs_ocr: true`, `text_chars` near zero, or very few
quotes, stop and check whether OCR/another extractable document exists. Do not invent
slides for an unreadable paper; build the honest limited deck described in section 8.

## 4. How to review and improve `plan.json` (most important step)

The draft is an extractive scaffold, not a finished presentation. For each slide:

- **One message per slide.** Keep the title short (English ≈ ≤10 words / ≤80 chars;
  Chinese ≈ ≤20 chars), and keep the `claim` to one sentence. A slide should make one
  defensible point tied to the paper.
- **Bullets are condensed, not pasted.** Use 2–4 bullets, each ≈ ≤24 words English or
  ≤45 CJK chars. Remove citation brackets, line-break fragments and duplicated phrases
  left by PDF extraction. Keep exact numbers, units, conditions and comparators.
- **Language.** Follow `case_info.constraints.language` (or the task's explicit
  instruction). If the paper is English but the request is Chinese (or vice versa),
  translate the slide text into the required language while keeping proper nouns,
  symbols, units and technical terms accurate. Evidence `quote` strings must stay as
  the original paper text so they can be verified against the PDF.
- **Evidence.** Every slide needs at least one evidence entry with the paper file,
  page number and locator (`p.3`, `p.3 Fig. 1`, `p.2 Section 2. Methods`). Use quotes
  copied from `paper_digest.md`/`paper.json`; never paraphrase inside `quote`.
- **Visuals.** Reference extracted visuals by `figure_id` (`fig1`, `table1`, ...), or
  a `visual.path` from `paper.json` assets. Use a table's `rows` when available for a
  native editable PPTX table; an extracted table/figure region image is acceptable
  only when structured rows are unavailable, and must be labeled as a source image.
  Do not present a schematic or a graphical abstract as experimental data.
- **Limitations and uncertainty.** Include a limitations/scope slide when the paper
  states limitations; quote them rather than inventing generic caveats. Mark slides
  built from missing evidence `status: "uncertain"`, and list uncertainties in the
  plan's `uncertainties` field.
- **Speaker notes.** Each slide needs substantive notes (at least 25 characters) that
  explain the transition and the evidence pointer; do not merely repeat the bullets.
  Notes must not introduce numbers absent from the paper.
- **Slide count.** Respect `constraints`:
  - `exact`: exactly N slides (pads with clearly labeled backup slides only if needed);
  - `max`: at most N slides (the draft may use N; trim to the smaller of N and useful
    content);
  - `default`: chosen from duration/paper length; if the task states a count or max,
    it was parsed automatically.
  Run `plan_deck.py normalize --work "$WORK" --fix-count` after changing the number of
  slides or slide structure, then `plan_deck.py check --work "$WORK"` until there are
  zero errors. Warnings should be fixed when practical and otherwise reported.

Plan schema: see `references/plan-schema.md`; a minimal example is in
`examples/example-plan.json`. Key slide fields: `kind` (`title`, `bullets`, `figure`,
`table`, `conclusion`, `section`), `title`, `claim`, `bullets` (list of strings or
`{text, level}`), `visual` (`{type: none|figure|table|image, figure_id, path, caption,
rows, page}`), `notes`, `evidence` (`[{source, page, locator, quote, quote_id,
section, note}]`), `status` (`supported` or `uncertain`).

## 5. Template and starting-deck rules

`inspect_case.py` classifies slide files and records roles in `slide_candidates`:

- **template** (`template_pptx`): a design deck, possibly with example slides. The
  builder opens it, removes example slides, keeps the theme, master, layouts and
  fonts, and fills real layout placeholders. Do not replace it with the built-in
  blank template. `build_summary.json` and `template_record.json` record
  `base_mode`, `template_preserved`, and protected-part hashes.
- **starting deck** (`starting_deck_pptx`): an editable draft to adapt. The builder
  keeps its master/theme/layouts and reuses the first N existing slides in place,
  appending or removing trailing slides to match the plan. Existing content may be
  overwritten by plan content while preserving layout geometry; if the starting deck
  already contains valuable wording or notes, read `starting_deck.json` and carry
  them into `plan.json` first.
- **both template and starting deck**: the starting deck is used as the edit base
  because that is the file the task asks to adapt; the template reference is recorded
  for provenance. If the task explicitly requires the template's design instead, set
  `case_info.json`'s `starting_deck_pptx` to `null` before building (record why in
  `change_log` and `uncertainty`).
- **no template/starting deck**: the builder creates a clean editable 16:9 deck and
  says so; record this limitation.

Preserve footers/slide numbers if the template layout has them; the builder also adds
a footer text and slide-number field when `template_rules.footer_text` is specified
and the layout provides no footer. It never edits files in `/input` and never changes
theme fonts or theme colors.

## 6. Rendering, auditing and fixing

`render_and_audit.py render` converts the PPTX to PDF and slide PNGs plus a contact
sheet. It checks, in order: `PAPERDECK_SKILL_DIR`/env overrides, `soffice`/`libreoffice`,
common install paths, `unoconv`/`pptx2pdf`/`office-renderer` helper conventions
(including common `--input/--output`, `-o`, `render`, `convert` argument forms), and
PowerPoint COM on Windows only if `PAPERDECK_ENABLE_POWERPOINT=1`. If no real Office
renderer is available it writes a clearly labeled schematic fallback preview (PIL)
and records `is_real_office_render: false` with a limitation; the audit then emits a
warning and `finalize` sets `status: "partial"` rather than claiming a real render.
PDF-to-PNG fallback uses PyMuPDF, `pdftoppm`, or `pdf-render-tool`; font discovery
uses `font-discovery` or `fc-list` and records available fonts and helper commands.

`render_and_audit.py audit` runs 27 checks and writes `audit_report.json/.md`:
deck opens; slide count vs plan/constraint; speaker notes present and non-trivial;
notes not merely repeating slide text; notes reference source evidence; no full-slide
image flattening; shapes within slide bounds; estimated text overflow; minimum font
size; text shapes not overlapping; evidence map completeness; figure/table references
resolvable; numbers with units traceable to source; template parts preserved;
footer/page-number consistency; table structure; theme fonts rendered/available;
preview files; PDF page count; real Office render; blank slides; image aspect ratio;
rendered PDF text matching planned titles; schematic figures not presented as
quantitative data; slide text matches target language. The audit result is `success` only when there are zero `fail` checks.
Language mismatch is a warning by default; set `PAPERDECK_STRICT_LANGUAGE=1` to
make it a fail check when a strictly same-language deck is required.

After auditing, read `$WORK/audit_report.md` and `$WORK/plan_issues.json`:

- **Text overflow / too-small font**: shorten bullets in `plan.json`, remove a visual
  or use a simpler layout; re-run `normalize`, `build`, `render`, `audit`, `finalize`.
- **Missing slides / wrong count**: fix `plan.json` slide list and run
  `plan_deck.py normalize --fix-count`.
- **Evidence mismatch / unsupported number**: replace the bullet with a quote-backed
  sentence from `paper.json`; never silently alter a number to make the check pass.
- **Figure/table missing**: use an existing `figure_id` or drop the visual; do not
  point to a nonexistent file.
- **Preview not real office render**: try to enable a renderer if one exists (check
  `case_info.local_tools`, `resources.yaml` hints, `soffice` paths); if none works,
  keep the honest warning/limitation. Do not fake a PDF or PNG.

Re-run only the steps affected by a plan edit; the full pipeline is fast enough for a
few iterations. Keep `change_log` entries for every substantive edit.

## 7. Output contract and handoff

`finalize` copies canonical artifacts to `/app/output` and, when `case.json` names
explicit output paths (for example `deliverables/deck.pptx`), mirrors the matching
artifacts to those exact relative paths under `/app/output`. It writes:

- `result.json`: `case_id`, `status` (`success`/`partial`/`failed`), `status_reasons`,
  `main_result`, `artifacts`, `files`, `editable_file`/`editable_deck`, `pdf`,
  `preview_images`, `evidence_map`, `slide_plan`, `sources`,
  `uncertainty`/`uncertainties`, `limitations`, `change_log`, `render_record`,
  `template_record`, `audit`, `versions`, `dependency_status` (in `case_info.json`),
  plus every original `output_contract` field (mapped by alias or inferred;
  `contract_fields_inferred` / `contract_fields_unresolved` record how). OCR usage,
  fallback render, template open failure, or unresolved contract fields set `partial`
  and list the cause in `status_reasons`.
- `paper_to_slides.pptx` (editable), `paper_to_slides.pdf`, `previews/slide-XX.png`,
  `contact_sheet.png`, `evidence_map.json`, `slide_plan.json`, `speaker_notes.md`,
  `paper_digest.md`, `paper_extraction.json`, `template_record.json`,
  `render_record.json`, `audit_report.json/.md`, and any nested contract paths.

Before finishing, verify:

```bash
python3 -c "import json; r=json.load(open('$OUT/result.json',encoding='utf-8')); print(r['case_id'], r['status'], len(r.get('editable_file','')), len(r.get('preview_images', [])))"
test -s "$OUT/paper_to_slides.pptx" && test -s "$OUT/paper_to_slides.pdf"
```

Check `contract_fields_present` contains every name from
`case_info.contract_fields`, and `contract_paths_created` contains every path from
`case_info.contract_paths`. If the task asks for an additional text file not in the
contract (e.g., a reflection note), write it under `/app/output`, add it to the
manifest/change log, and mention it in `main_result`.

## 8. Edge cases and honest failure handling

- **Scanned/image-only PDF**: extraction attempts `tesseract` (or `ocr-tool`) OCR if
  available and records `ocr_used`/`ocr_langs`/`ocr_dpi` plus a warning to verify
  OCR-derived numbers. OCR is bounded by `PAPERDECK_MAX_OCR_PAGES` (default 24) and
  `PAPERDECK_MAX_OCR_SECONDS` (default 240); `ocr_truncated` records skipped pages.
  If OCR is unavailable or returns too little text, the plan contains an explicit
  extraction limitation slide and original page images (if extractable) instead of
  fabricated science; `result.json.status` should reflect the partial result.
- **Password-protected/broken PDF**: extraction fails cleanly; write a `result.json`
  with `status: "failed"` or `"partial"`, an explicit reason, empty/limited artifacts,
  and no invented slides. Do not crash without a result file.
- **Non-PDF paper source (DOCX/MD/TXT)**: `extract_paper.py` falls back to text
  extraction; keep locators as `p.1` / section names and note the lower locator
  precision.
- **Template has few/odd placeholders**: the builder chooses the best layout by
  placeholder type/area/name, removes empty placeholders, auto-fits font size, and
  records layout choices in `build_summary.json`. If no usable title/body layout
  exists, it adds native text boxes within the slide bounds and records a warning.
- **No python-pptx / no PyMuPDF**: `inspect_case.py` lists `python_modules`,
  `local_tools` and `dependency_status` (critical/optional missing) in
  `case_info.json`. `run_pipeline.py` fails early with a clear stage/reason if
  python-pptx is missing; if another module is missing it uses documented fallbacks
  (pdftotext/pdf-text-tool, pdftoppm/pdf-render-tool) and records a limitation. Try
  `python3 -m pip install --user` only if the environment permits; otherwise report
  the missing dependency rather than producing a fake deck. `requirements.txt`
  declares the dependencies.
- **No output contract**: produce the standard artifacts and a rich `result.json`
  (the finalize step reports `no_output_contract_key` as a warning only).

## 9. Files in this skill

- `scripts/inspect_case.py` — read-only discovery and contract parsing.
- `scripts/extract_paper.py` — PDF text/figure/table extraction + digest.
- `scripts/plan_deck.py` — draft/normalize/check `plan.json`.
- `scripts/build_deck.py` — template-aware editable PPTX builder.
- `scripts/render_and_audit.py` — real-render-or-honest-fallback, 27-check audit,
  output assembly and `result.json`.
- `scripts/run_pipeline.py` — deterministic end-to-end wrapper.
- `scripts/validate_package.py` — package self-check (text-only, sizes, required
  files, no credentials).
- `references/` — schema, evidence, template/render contract, checklist, troubleshooting.
- `examples/` — minimal example inputs/plan, explicitly synthetic.
- `README.md` — public-facing overview and quick run.
- `SUBMISSION.md` — task/work/effect statement and verified local test summary.
- `requirements.txt` — Python/system dependency declaration.
- `CHANGELOG.md` — version history (current 1.2.2).
- `references/local-validation.md` — synthetic regression matrix and local environment caveats.
