# Quality Checklist

Use this before finalizing. Items marked **[agent]** require reading/judgment;
items marked **[script]** are checked automatically (still inspect the report).

## Inputs and constraints

- [ ] **[agent]** Read `/input/task.md` and `/input/case.json`; noted audience,
      language, slide count/exact-or-max, template/starting-deck instructions, and any
      extra deliverable.
- [ ] **[script]** `case_info.json` lists the right paper PDF, template and/or starting
      deck; verify `paper_candidates` did not pick a rubric/supplement as the paper.
- [ ] **[script]** `constraints.slide_count_mode`, `language`, `template_rules` match
      the task statement; if the task overrides `case.json`, update the plan
      constraints or `case_info.json` and record it in `change_log`.
- [ ] **[script]** `contract_fields` and `contract_paths` captured; note any field
      names that will need explicit mapping.

## Scientific content

- [ ] **[agent]** Title slide uses the actual paper title and authors/year from the
      PDF; no invented venue, year, or author.
- [ ] **[agent]** Every slide has one clear claim; bullets are condensed (≈2–4 bullets,
      short), not raw PDF fragments.
- [ ] **[agent]** All numbers/units in the deck appear in the source with the same
      value and scope; no rounding that changes meaning, no invented comparisons.
- [ ] **[agent]** Figure/table slides describe what the visual actually shows; no
      schematic is presented as experimental data.
- [ ] **[agent]** Limitations/scope slide reflects actual limitations stated in the
      paper (or explains that none were extracted); no generic invented caveats.
- [ ] **[agent]** Language matches the requirement; terms/symbols/units preserved;
      evidence quotes stay in the original language.
- [ ] **[script]** `plan_deck.py check` reports 0 errors; warnings reviewed.

## Visual design and template

- [ ] **[script]** Build mode is `template_only`, `starting_deck`, or documented
      `fallback_from_scratch`; template/starting master, theme, layouts preserved
      (`template_parts_preserved: true`).
- [ ] **[agent]** PPTX opens in PowerPoint/LibreOffice; slides are editable text,
      tables and images (not full-slide bitmaps); inspect a rendered preview or the
      contact sheet.
- [ ] **[script]** Slide count matches plan and exact/max constraint.
- [ ] **[script]** No shape outside slide bounds; no severe text overflow; fonts at or
      above floors; images keep aspect ratio; no blank slides.
- [ ] **[script]** Footer and slide numbers present if the template/layout or
      `template_rules` require them.
- [ ] **[script]** Speaker notes present on every slide and not mere bullet copies.

## Evidence and traceability

- [ ] **[script]** Every slide has ≥1 evidence item with source file, page, locator,
      and (where applicable) exact quote.
- [ ] **[script]** Quotes match extracted paper text; figure/table references resolve;
      numbers with units are traceable.
- [ ] **[agent]** `evidence_map.json` and `slide_plan.json` are consistent with the
      actual PPTX (titles/order match after any edits).
- [ ] **[script]** `sources` records input paths and SHA-256; `render_record` records
      engine/version and real-vs-fallback flag.

## Output contract

- [ ] **[script]** `/app/output/result.json` contains `case_id`, `status`,
      `editable_file`, `pdf`, `preview_images`, `evidence_map`, `slide_plan`,
      `sources`, `uncertainty`, `limitations`, `change_log`, `render_record`,
      `template_record`, `audit`, `versions`.
- [ ] **[script]** Every `contract_fields` name is present at top level;
      `contract_fields_unresolved` reviewed; inferred fields acceptable if documented.
- [ ] **[script]** Every `contract_paths` entry exists under `/app/output` and is
      listed in `contract_paths_created`.
- [ ] **[agent]** Extra deliverables requested in `task.md` exist and are mentioned in
      `result.json` and `change_log`.

## Honesty and status

- [ ] **[script]** `status` is `success` only if audit has no fails/expected warnings
      and `render_record.is_real_office_render` is true; otherwise `partial` (or
      `failed` with reason).
- [ ] **[agent]** `uncertainty`/`limitations` record: fallback render, OCR text,
      inferred contract fields, missing table structure, title/author heuristic
      corrections, truncated tables, or shortened backup slides.
- [ ] **[agent]** No claim of unseen venue metadata, no fake preview/render, no
      invented experimental values, no credential/token text in any output file.

## Submission hygiene (for the Playground bundle)

- [ ] Submission package contains only UTF-8 text files (scripts, Markdown, JSON
      examples); no `.pptx`, `.pdf`, `.docx`, images, caches, or `__pycache__`.
- [ ] ≤ 50 text files, each ≤ 500 KB, total ≤ 2 MB, no symlinks.
- [ ] Root has `SKILL.md` with valid `name` and `description` YAML frontmatter and
      `SUBMISSION.md`.
- [ ] No API token/credentials in any file or command echoed into logs.
