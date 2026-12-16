# `plan.json` Schema (paper-to-slides-plan/v1)

`plan.json` is the single source of truth between extraction and PPTX building.
`plan_deck.py draft` writes an extractive scaffold; you may edit it directly and then
run `plan_deck.py normalize --work <work> --fix-count` and `plan_deck.py check`.

## Top level

```json
{
  "schema": "paper-to-slides-plan/v1",
  "case_id": "case-id",
  "language": "en",
  "deck_title": "Short deck title",
  "subtitle": "Authors / venue / year (only if present in the paper)",
  "constraints": {
    "slide_count": 7,
    "slide_count_mode": "exact",
    "target_slide_count": 7,
    "duration_minutes": 10,
    "audience": "undergraduate research seminar"
  },
  "storyline": {
    "problem": "one-sentence problem from the paper",
    "method": "one-sentence method",
    "main_result": "main quantitative result with comparison/condition",
    "limitation": "reported scope/limitation",
    "takeaway": "closing takeaway"
  },
  "draft_note": "Extractive scaffold ...",
  "slides": [ /* see below */ ],
  "uncertainties": ["..."],
  "change_log": ["..."],
  "source_paper": "paper.pdf"
}
```

`constraints` echoes discovered case rules. `normalize --fix-count` adjusts the
number of slides to `slide_count` (exact) or ≤ `slide_count` (max). `target_slide_count`
is updated to the final slide count.

## Slide object

| Field | Type | Required | Notes |
| --- | --- | --- | --- |
| `id` | string | yes (auto) | Normalized to `s1`, `s2`, ... by `normalize`/`finish`. |
| `kind` | string | yes | `title`, `bullets`, `figure`, `table`, `conclusion`, `section`. |
| `role` | string | no | Drafting role (`question`, `method`, `results`, `limitations`, `conclusion`); used for expansion insertion order and ignored by the builder. |
| `title` | string | yes | Concise slide title; 2–14 words English or ~4–24 CJK chars. |
| `claim` | string | yes | One-sentence takeaway supported by `evidence`. |
| `bullets` | array | yes | Strings or `{"text": "...", "level": 0}`; typically 2–4 bullets, condensed. |
| `visual` | object | yes | `{"type": "none"}` or figure/table/image spec (below). |
| `notes` | string | yes | Speaker notes ≥ 25 chars; transition + evidence pointer; no new numbers. |
| `evidence` | array | yes | One or more evidence items; exact quotes preferred. |
| `status` | string | yes | `supported` or `uncertain`. |

### Visual spec

- Figure: `{"type": "figure", "figure_id": "fig1", "caption": "optional override", "page": 3}`
  (the caption defaults to the extracted caption plus `[source p.N]`).
- Table with structured rows (editable native PPTX table):
  `{"type": "table", "figure_id": "table1", "rows": [["Header", "Value"], ["A", "1.0"]], "caption": "Table 1...", "page": 4}`.
  If `rows` is omitted, the builder resolves rows from the extracted caption/table
  entry; if unavailable it uses the table-region image.
- Extracted image (e.g., scanned page fallback):
  `{"type": "image", "path": "/app/work/assets/paper_p1_img1_xxx.png", "caption": "Original page 1 (image only)", "page": 1}`.
- No visual: `{"type": "none"}`.

`figure_id` values come from `paper.json.captions[].id` (for example `fig1`,
`table1`). The builder also matches by label/title prefix if `figure_id` is missing,
but explicit ids are safest.

### Evidence item

```json
{
  "source": "paper.pdf",
  "page": 3,
  "locator": "p.3 Fig. 1",
  "quote": "exact caption or sentence copied from paper.json",
  "quote_id": "p3_b5_s1",
  "section": "Results",
  "note": "optional"
}
```

- `page` is 1-based and must be within `1..paper.pages`.
- `locator` should include `p.N` plus figure/table/section when relevant.
- `quote` must be an exact normalized substring of extracted paper text when present;
  an empty quote is allowed only for an explicit limitation/placeholder slide (record
  why in `note` and mark `status: "uncertain"`).

## What `plan_deck.py check` validates

Errors (exit 1 unless `--no-fail`):

- slide count violates exact/max constraint or plan's declared slide count;
- missing/empty title, bullets, or notes (< 25 chars);
- bullets/title exceed recommended length or notes duplicate bullets;
- evidence page outside paper range or empty evidence list;
- quote not found in extracted paper text;
- figure/table reference missing or unresolvable;
- number + unit in slide text not traceable to the paper text;
- invalid slide kind/visual type.

Warnings are advisory (e.g., slide below target count, long bullet, missing explicit
limitation cue); fix important ones and report the rest in `uncertainties`.

## Minimal example

See `examples/example-plan.json` for a two-slide synthetic sample. It is illustrative
only and is not tied to any hidden evaluation case.

## Normalization behavior

- `kind` aliases are normalized (`content`→`bullets`, `figure_image`→`figure`, etc.).
- Missing `id`/`status`/`visual` fields are filled safely.
- String bullets are converted to `{text, level: 0}` internally for the builder;
  both forms are accepted in `plan.json`.
- If `slide_count_mode == "exact"` and there are too many slides, non-essential
  slides (backup, extra bullets, then figures) are dropped; if there are too few,
  the draft first expands substantive continuation slides from unused quotes
  (results/method/background/discussion/conclusion) and only then appends clearly
  labeled backup slides.
- If `slide_count_mode == "max"`, slides beyond the limit are dropped; no padding is
  required beyond the target the draft chose, but `normalize --fix-count` will pad to
  the target when the plan has fewer slides than `target_slide_count`.
- Never rely on `--fix-count` to hide missing scientific content: a padded backup
  slide is labeled as backup/uncertain, not as a new finding.
