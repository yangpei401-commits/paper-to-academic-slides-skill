# Troubleshooting

## Input discovery

**Wrong paper chosen / rubric or template PDF treated as paper**
Check `case_info.paper_candidates` and their scores. Pass the correct PDF via
`--input` directory or edit `case_info.papers`, then rerun `extract_paper.py`. PDFs
whose names include `template`, `rubric`, `guide`, `checklist` or `说明` are penalized.

**Template/starting deck not detected**
Check `case_info.slide_candidates`. If a single multi-slide PPTX is actually the
template, ensure the task/case text does not say edit/adapt/modify/revise it. If
needed, set `template_pptx` / `starting_deck_pptx` explicitly in `case_info.json` and
record the override in `change_log`.

**`case.json` not found**
Pass `--case /path/to/case.json` to `inspect_case.py`; otherwise the script looks at
`/input/case.json`, `/input/input/case.json`, and nested copies.

## Extraction

**`low_extractable_text` / `needs_ocr: true`**
The PDF has no usable text layer. `extract_paper.py` tries `tesseract` (or `ocr-tool`)
if installed, subject to page/time bounds (`PAPERDECK_MAX_OCR_PAGES`,
`PAPERDECK_MAX_OCR_SECONDS`). If OCR runs, `ocr_used: true` and a warning asks you to
verify numbers/units; `status_reasons` includes `ocr_text_requires_verification`. If not,
do not fabricate slides: the planner creates an explicit extraction-limitation slide
plus original page images; `result.status` stays `partial` and the limitation is
recorded. If a clean text version of the paper exists (DOCX/TXT), pass it as a
material or use it to fill the plan with honest locators.

**`pdftotext` fallback used / no figures extracted**
PyMuPDF is preferred for images, captions, tables, and bounds. If only `pdftotext`
is available, text extraction still works but figures/tables are absent; use text-
only slides or provide figure assets from the PDF if a renderer/tool exists, and
record the limitation.

**Tables missing or `find_tables` fails**
PyMuPDF `find_tables` needs PyYAML; when unavailable, the extractor tries a
layout-preserved text-block heuristic and otherwise renders the table region near the
caption as an image. Check `paper.json.tables` for `rows` vs `image` and `method`;
native table rows are preferred. Record image-fallback tables in `limitations`.

**OCR numbers look wrong (e.g., `48 sigma` instead of `4.8 sigma`)**
OCR can merge/drop decimal points. Re-read the actual page image (`assets/`), correct
the plan text only if the paper supports it, keep `ocr_applied` warning and add a
specific uncertainty note. Never invent a corrected number without visual evidence.

**Password-protected or corrupt PDF**
`extract_paper.py` returns `status: "failed"`, error `pdf_requires_password` /
`open_failed`; do not retry endlessly. Write a failed/partial `result.json` with the
reason and any available materials. If another readable copy exists in `/input`,
point extractor at it and record the substitution.

## Planning and checking

**`plan_deck.py check` reports `quote_not_found`**
Quotes must be exact normalized substrings from `paper.json`/`paper_digest.md`. Copy
them verbatim; if a line break split the sentence, take the full sentence from
`paper.json.quotes` or normalize whitespace. Do not edit the paper text to match.

**`numbers_units_not_traceable`**
The bullet contains a value/unit absent from extracted text. Replace with the exact
quoted value, remove the unsupported number, or add the correct evidence quote if it
exists. Check for OCR corruption and unit spacing (`5.2%` vs `5.2 %`). The checker
normalizes some spacing, but writing units exactly as in the paper is safest.

**`notes_too_short` / `notes_repeat_bullets`**
Write 1–3 sentences of speaker notes: what the slide claims, which figure/page
supports it, and the transition to the next slide. Avoid copying the bullet text.

**`slide_count` wrong after edits**
Run `plan_deck.py normalize --work "$WORK" --fix-count`, then `check`. Exact mode
pads with backup slides marked uncertain; max mode drops extra slides. If you changed
the constraint because `task.md` overrides `case.json`, update `plan.json.constraints`
and note it in `change_log`.

**Figure/table reference unresolved**
Use `figure_id` from `paper.json.captions` (e.g., `fig1`, `table1`). Available assets
are under `$WORK/assets/`. If a visual has no extracted asset/rows, either remove the
visual or replace with a text-only slide; do not cite a missing figure.

## Build and template

**Fallback deck built although a template exists**
Check `case_info.template_pptx` / `starting_deck_pptx`. Ensure python-pptx can open the
file (`build_summary.json` records errors). For `.potx`, python-pptx usually opens it;
if not, copy it to `.pptx` under `$WORK` and set `template_pptx` to the copy (never
modify `/input`).

**`template_preserved: false`**
Your plan/build changed protected theme/master/layout parts. Rebuild from the original
input; do not hand-edit the template XML or theme colors. If a custom layout is
required, select the closest template layout rather than editing master parts.

**Text overflows or shrinks too far**
Shorten bullets/title; move one bullet to notes; simplify a two-visual slide; or
choose a layout with more body area. The builder auto-shrinks within floors (body
11.5 pt, title 18 pt, caption 8 pt) and logs clamping; audit reports overflow risk.
Do not remove the source/picture placeholder by flattening the slide.

**Starting deck slides look wrong after build**
The builder reuses existing slides in place and overwrites placeholder text while
keeping geometry. If the starting deck has unusual layouts, inspect
`$WORK/deck/build_summary.json` (`layout_per_slide`) and adjust the layout choice or
use template mode (`starting_deck_pptx: null`) with a documented reason. Read
`starting_deck.json` for original notes/wording worth preserving in `plan.json`.

## Rendering and audit

**`real_office_render` WARN / schematic fallback**
No LibreOffice/helper/PowerPoint engine was found or conversion failed. Check
`case_info.local_tools`, `resources.yaml` hints, and try `soffice` on PATH; install
LibreOffice only if permitted. If unavailable, keep the honest fallback record; do
not write a fake PDF or edit `render_record`. On the evaluation Linux container, a
real engine is expected to be present via `office-renderer`/LibreOffice.

**LibreOffice conversion times out or produces stale/blank PDF**
`render_and_audit.py` deletes stale PDFs/previews before conversion and uses a
temporary user profile. Kill leftover `soffice.bin`/PowerPoint processes and retry.
PowerPoint COM is disabled by default because it can hang; enable only with
`PAPERDECK_ENABLE_POWERPOINT=1` if you know COM works in the environment.

**Audit `template_parts_preserved` fails**
Protected parts changed; see build/template section above. Check the hex hashes in
`template_record.json` to confirm which part changed.

**Audit `no_full_slide_image` fails**
The builder inserted a picture covering the whole slide (e.g., scanned page fallback
in a layout with only a picture placeholder). It should only do this for explicit
image-only fallback slides; if a normal content slide is flattened, rebuild with a
bullets/two-content layout or choose an image `kind: figure` with a text column.
Never solve this by cropping the template logo into an image.

**`theme_fonts_rendered` warns/fails**
The rendering engine substituted theme fonts not installed in the container. Keep the
template fonts (do not edit theme XML); report the substitution in `limitations` and
`render_record.fonts`. If a requested font package is available and permitted, install
it and re-render.

## Packaging and submission

**`validate_package.py` finds a binary or credential file**
Remove `__pycache__`, `*.pyc`, test outputs, PDFs, PPTX, images, tokens, `.env` files
from the skill directory before submission. The skill package must be text-only.

**No GitHub URL bonus**
`GITHUB_URL.txt` is optional. Only add it if a real public repository URL exists; do
not invent one. The 5-point GitHub bonus is forfeited if no repository is available.
