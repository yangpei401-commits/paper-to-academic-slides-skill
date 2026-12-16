# Input / Output Contract

## Runtime layout

The verifier mounts case inputs and installs this skill. The default paths are:

| Path | Meaning |
| --- | --- |
| `/input/case.json` | Case metadata, constraints and `output_contract` (may also be at `/input/input/case.json`; pass `--case` if elsewhere). |
| `/input/task.md` | The task statement; may add audience, language, slide limit, template rules, or extra deliverables. |
| `/input/*` | Actual PDF paper and optional PPTX template / starting deck (nested directories are scanned; files referenced by `case.json` outside `/input` are also discovered). |
| `/app/work` | Scratch directory for `case_info.json`, `paper.json`, `plan.json`, `deck/`, `render/`, audit files. |
| `/app/output` | Final deliverables, including `result.json` and every contract path. |
| `/skills/weekly-skill` | Installed skill root (`SKILL.md`, `scripts/`, `references/`). |

Scripts accept explicit paths (`--input`, `--work`, `--output`, `--case`, `--plan`)
and default to the paths above, so they also run in local tests.

## `inspect_case.py` output (`case_info.json`)

Key fields:

- `case_id`, `case_json`, `task_md`, `input_dir`, `work_dir`
- `files`: `path`, `rel`, `name`, `size`, `kind` (`pdf`, `slide`, `doc`, `image`, `text`, `other`)
- `papers`: ranked paper PDFs with `path`, `rel`, `size`; `paper_candidates` shows scores
- `template_pptx`, `starting_deck_pptx`, `starting_deck_content`, `slide_candidates`
- `materials`: non-PDF supporting documents/images
- `constraints`: `slide_count`, `slide_count_mode` (`exact`, `max`, `unknown`),
  `slide_count_source`, `duration_minutes`, `audience`, `language`,
  `template_rules` (font/color/footer rules found in `case.json`/`task.md`)
- `output_contract`: the raw contract object (if any)
- `contract_fields`: every field name that must appear in `result.json`
- `contract_paths`: explicit relative output paths found in the contract
- `resources_yaml`: located resource description path and relevant tool lines
- `local_tools`, `python_modules`, `warnings`

Constraints are parsed from `case.json` first and then from `task.md` / text
materials using context-bound patterns (to avoid mistaking paper page counts for
slide limits). If both `case.json` and `task.md` specify a count, check
`slide_count_source` and honor the task statement.

## `result.json`

`render_and_audit.py finalize` writes `/app/output/result.json` with:

| Field | Meaning |
| --- | --- |
| `case_id` | Original case id. |
| `status` | `success` when audit passes, no OCR/fallback limitation applies, and a real Office render succeeded; `partial` when fallback render, OCR text, template open failure, or unresolved contract field applies; `failed` for unrecoverable extraction/build failure. |
| `status_reasons` | Machine-readable list of reasons contributing to `partial`/`failed` (for example `render_partial`, `ocr_text_requires_verification`, `contract_fields_unresolved`). |
| `dependency_status` | In `case_info.json`: critical/optional missing Python modules and notes; the pipeline fails early only for missing python-pptx. |
| `main_result` | Structured summary: status, slide count, title, deck paths, key artifacts, audit summary. |
| `editable_file` / `editable_deck` | Path to the editable `.pptx`. |
| `pdf` | Path to the rendered/exported PDF. |
| `preview_images` / `preview_files` | Ordered slide PNG paths (`previews/slide-01.png`, ...). |
| `artifacts` | List of `{path, kind, description, ...}` for every deliverable. |
| `files` / `outputs` | Relative/absolute output file manifest. |
| `evidence_map` | Per-slide evidence entries: slide number/id, title, claim, visual, source/page/locator/quote, `quote_verified`, `page_valid`, `numeric_evidence` (token + matched quote/page/verification), `bullet_evidence` (per-bullet best quote/page/score/verified), notes excerpt, status and uncertainty. |
| `storyline` | Problem / method / main_result / limitation / takeaway summary carried from `plan.json`. |
| `run_summary` / `run_summary.json` | Compact diagnostics: status + status_reasons, renderer/engine/is_real_office_render, audit summary, template preservation, OCR state, dependency/tool records. |
| `slide_plan` | `{path, deck_title, language, slides: [...]}` pointing to `slide_plan.json`. |
| `sources` | Input source records: id, path, sha256, size, pages, kind. |
| `uncertainty` / `uncertainties` | List of honest uncertainties (fallback render, OCR numbers, inferred contract fields, etc.). |
| `limitations` | List of scope/quality limitations. |
| `change_log` | Plan/build/render changes, including contract-field mapping notes. |
| `render_record` / `rendering` | Engine, version, command summary, `is_real_office_render`, PDF path, preview paths, fonts, contact sheet, limitations. |
| `template_record` | Template/starting-deck path, mode, theme fonts/colors, protected-part hashes, `template_preserved`, changed parts. |
| `audit` | Status, summary counts, report paths. |
| `versions` | Python and library versions, skill version. |
| Contract fields | Every name in `contract_fields` is added at the top level. Aliases cover common names (`editable_deck`, `preview_images`, `evidence_map`, `slide_plan`, `sources`, `uncertainty`, `limitations`, `change_log`, `render_record`, `outputs`, etc.). Unknown names are inferred by name cues or filled with `main_result`; `contract_fields_inferred` and `contract_fields_unresolved` record which. |
| `contract_paths_created` | Map of contract-declared relative path → actual written path. |
| `contract_validation` | Expected/present/inferred/unresolved fields and existence check for every contract-declared path. |
| `output_contract_echo` | Raw contract echoed for traceability when present. |

### Nested contract paths

If the contract mentions explicit relative paths such as `deliverables/deck.pptx`,
`deliverables/deck.pdf`, `deliverables/evidence_map.json`, or `deliverables/slide_plan.json`,
`finalize` copies the corresponding artifact to that exact path under `/app/output`
and records it in `contract_paths_created`. Other explicit paths are created when
their basename maps to a canonical artifact; if a required path cannot be produced,
it is reported in `uncertainty` rather than silently omitted.

## Status semantics

- `success`: all audit checks pass and a real Office render (LibreOffice/helper/
  PowerPoint) produced the PDF/PNGs.
- `partial`: deck is usable and editable, but at least one limitation exists —
  commonly schematic fallback preview (no real Office renderer), OCR-derived text,
  template open failure, or an unresolved contract field. The cause is listed in
  `status_reasons`, `limitations`, and `render_record`.
- `failed`: no usable deck could be produced (e.g., unreadable PDF and no text).
  A `result.json` with reasons is still written. If a deck was already built before
  a later stage failed, it is preserved as `partial` with its PDF/previews.

Never change `status` to `success` if `render_record.is_real_office_render` is false
or if audit has failures. The evaluator can inspect these fields.

## Extra deliverables

If `task.md` asks for a file not named in `output_contract` (e.g., a short reflection
or QA report), write it under `/app/output`, add it to `result.json.files`/`artifacts`
and `change_log`, and mention it in `main_result`. Do not rename canonical artifacts
to satisfy one field while breaking another.
