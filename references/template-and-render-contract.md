# Template, Starting Deck and Render Contract

## Discovery and roles (`inspect_case.py`)

All `.pptx/.ppt/.odp/.potx/.pot/.ppsx` files under `/input` are inspected
(`python-pptx` reads slide count, layout names, size, theme fonts when available).
`case.json` keys mentioning `template`/`starting`/`deck`/`initial`/`template_pptx`/
`starting_deck` and filename/path cues are used to classify each deck:

- **template**: design file; may contain sample/placeholder slides that should be
  replaced. Recorded as `template_pptx`.
- **starting deck**: editable draft to adapt; its existing slides are reused in place.
  Recorded as `starting_deck_pptx`; its text/notes are copied to
  `$WORK/starting_deck.json` for the agent to inspect.
- **single PPTX with ≥2 slides and no explicit role**: treated as template unless the
  case text asks to edit/modify/adapt/revise it (then it is both starting deck and
  template).
- **single PPTX with ≤1 slide**: treated as template.

If both a template and a starting deck exist, their theme/master/layout ZIP parts
are compared by SHA-256. When they share the same design, the starting deck is the
edit base (it carries the draft the task asks to adapt). When their designs differ,
the builder keeps the **template** as the visual base to preserve the required
master/theme/layouts, records `base_selection_reason=template_preferred_design_mismatch`,
keeps the starting deck path in `template_record.starting_deck_reference` (content
still available in `starting_deck.json`), and adds a warning. If both are supplied
and the task explicitly requires a different choice, set `starting_deck_pptx` /
`template_pptx` in `case_info.json` before building and document it in `change_log`
and `uncertainty`.

## Builder behavior (`build_deck.py`)

1. **Base deck**
   - Starting deck: open it, keep its slides and layouts; plan slide i reuses existing
     slide i (in place) for `i < existing_count`; extra plan slides are appended with
     the chosen layout; trailing slides beyond the plan are removed.
   - Template only: open it, remove all existing slides (preserving masters, layouts,
     theme, slide size, and layout-level static shapes such as logos/footers).
   - Neither: open `python-pptx`'s default presentation, set slide size to 16:9
     (13.333 × 7.5 in), and note the fallback mode.
2. **Layout selection (`choose_layout`)**
   - Scores every layout by matching placeholder types (`TITLE`/`CENTER_TITLE`,
     `BODY`/`OBJECT`/`SUBTITLE`, `PICTURE`) and available body area; prefers layouts
     with the largest usable body region, and avoids layouts whose body box is tiny
     when a figure + bullets slide needs a real text column.
   - For figure/table/image slides it prefers `Two Content`/`Title and Content`/large
     body area; for title slides it prefers `Title Slide` (title + subtitle/body).
3. **Filling slides**
   - Uses layout placeholders so the template's positions, fonts, colors, bullet
     hierarchy, and alignment are inherited. Text is written as native text (never
     an image of text).
   - Auto-fits by estimating wrapped line count and shrinking font size in small steps
     (body floor 11.5 pt, title floor 18 pt, caption floor 8 pt) and records any
     clamping in `build_summary.json`.
   - Images are inserted proportionally inside the picture placeholder or body area;
     figures/tables keep their original caption plus `[source p.N]`; native tables are
     built from `visual.rows` (truncated to ≤10 rows with a warning if larger); table
     region images are used only when rows are unavailable, with a caption noting the
     source image.
   - Adds the slide number as a native slide-number field and a footer text; preserves
     layout-provided footer text when present. If `template_rules.footer_text` is
     supplied and the layout has no footer, adds a footer text box.
   - Removes empty body/picture/chart/table placeholders so no "Click to add text"
     prompts remain; deletes leftover placeholder shapes rather than leaving blanks.
   - Writes speaker notes into the slide's notes slide.
4. **Preservation proof (`template_record.json`)**
   - Records base mode (`starting_deck`, `template_only`, `fallback_from_scratch`),
     reference file, theme fonts/colors, slide size, layout names, and SHA-256 of
     protected template parts (theme, master, layouts) before/after build. If a
     protected part changes, `template_parts_preserved` becomes false and the audit
     fails—do not bypass by editing the reference file.

## Rendering (`render_and_audit.py render`)

Discovery order for a real Office renderer:

1. Env overrides `PAPERDECK_SOFFICE` / `SOFFICE_BIN` / `LIBREOFFICE_BIN` /
   `OFFICE_RENDERER` (path or command).
2. `soffice`, `libreoffice`, `lowriter`, `unoconv`, `pptx2pdf`, `office-renderer`,
   `render-office` on `PATH`.
3. Common install paths (`/usr/bin/soffice`, `/usr/lib/libreoffice/program/soffice`,
   `/opt/...`, `/snap/bin/libreoffice`, Windows `C:\Program Files\LibreOffice\...`).
4. Hints parsed from `resources.yaml` (paths/commands near office/pdf/render lines),
   searched under `/input`, `/app/work`, `/app`, `/environment`, etc.

LibreOffice is called headlessly with a temporary user profile
(`--headless --nologo --nodefault --nofirststartwizard -env:UserInstallation=... --convert-to pdf --outdir ...`).
Helper CLIs are tried with common argument styles (`pptx pdf`, `--out`, `--output`,
`--outdir`). PowerPoint COM is **disabled by default** and only attempted when
`PAPERDECK_ENABLE_POWERPOINT=1` (it can hang in sandboxes).

If the real PDF exists, PyMuPDF renders each page to `previews/slide-XX.png` at the
requested DPI, collects embedded fonts, and builds a contact sheet. If no real
renderer is available or conversion fails:

- stale PDFs and old preview PNGs are removed before conversion;
- a **schematic fallback** (Pillow) draws a labeled preview of each plan slide and a
  PDF/PNG/contact sheet; `render_record.is_real_office_render = false`,
  `engine = "schematic-fallback"`, and a limitation string explain that these are
  not real Office renders;
- slides are never claimed to be rendered by Office in `result.json`.

`render_record.json` contains: engine, engine_version, command summary, source PPTX,
PDF path, preview paths, contact sheet, DPI, `is_real_office_render`, fonts,
warnings, limitations, and a content hash of the PPTX.

## Audit checks (`render_and_audit.py audit`)

The audit reads the actual output PPTX (not the plan) and produces 18 checks:

1. `deck_opens` — python-pptx opens the file.
2. `slide_count_matches_plan` — slide count equals plan length.
3. `slide_count_meets_constraint` — obeys exact/max constraint.
4. `speaker_notes_present` — every slide has notes ≥ 25 chars.
5. `no_full_slide_image` — no single picture occupies the full slide (anti-flattening).
6. `shapes_within_slide_bounds` — shape bounding boxes are inside the slide (small
   tolerance).
7. `text_overflow_risk` — estimated text height fits shape height (warn/fail on
   severe risk).
8. `minimum_font_size` — explicit/effective text sizes at or above usable floors.
9. `evidence_map_complete` — every slide has ≥1 evidence item with source/page/locator.
10. `figure_table_refs_resolve` — each referenced figure/table exists in extraction or
    assets.
11. `numbers_units_traceable` — values with units appear in the paper text.
12. `template_parts_preserved` — protected theme/master/layout hashes unchanged.
13. `preview_files_present` — one preview PNG per slide.
14. `pdf_page_count_matches` — PDF page count equals slide count.
15. `real_office_render` — true only if a real Office engine produced the PDF; writes
    a WARN (not FAIL) if the fallback was used, and `finalize` marks status `partial`.
16. `no_blank_slides` — no slide with only decorative/empty content.
17. `theme_fonts_rendered` — compares reference theme fonts with fonts embedded in
    the rendered PDF and warns on complete substitution.
18. `image_aspect_ratio` — inserted images are not meaningfully distorted.

`audit_report.json` holds machine-readable results; `audit_report.md` is the readable
checklist. Fix any `fail` and re-run the affected stages. A WARN for fallback render
is expected on machines without a real Office engine; it must be reported, not hidden.

## Font/theme notes

The builder preserves theme fonts; it does not rewrite theme XML or embed fonts.
If the container lacks a theme font, LibreOffice/PowerPoint will substitute it; the
audit's `theme_fonts_rendered` check and `render_record.fonts` make substitution
observable. Do not silently replace the template's fonts with defaults to make text
fit—shorten wording or adjust plan structure instead.
