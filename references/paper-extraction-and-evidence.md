# Paper Extraction and Evidence

## What `extract_paper.py` does

For each discovered paper PDF (primary paper first):

1. Opens the actual PDF with PyMuPDF (`pymupdf`/`fitz`); falls back to `pdftotext` if
   PyMuPDF is unavailable.
2. Records the actual page count, page size, metadata (title guess, authors guess,
   DOI, arXiv id, year), and a per-page text layer in `paper.json`.
3. If the text layer is nearly empty (scanned/image-only PDF), attempts OCR with
   `tesseract` or an environment-provided `ocr-tool` when available (languages
   `eng+chi_sim` if installed, else `eng` or `chi_sim`). Per-page text and OCR
   metadata (`ocr_used`, `ocr_engine`, `ocr_langs`, `ocr_dpi=300`,
   `ocr_pages_processed`, `ocr_truncated`) are stored and an `ocr_applied` warning is
   emitted. OCR is bounded by `PAPERDECK_MAX_OCR_PAGES` (default 24) and
   `PAPERDECK_MAX_OCR_SECONDS` (default 240). OCR text is lower quality: verify
   numbers and units before using them, and keep both the warning and the OCR
   limitation in `result.json` (OCR sets `status=partial`).
4. Segments text by section using block geometry and headings (`Abstract`,
   `Introduction`, `Methods`, `Results`, `Discussion`, `Conclusion`, `Limitations`,
   `References`, etc., plus numbered/Chinese headings). Inline OCR headings such as
   `Abstract: ...` are split into heading + body blocks.
5. Detects figure/table captions (`Fig. 1`, `Figure 2`, `Table 1`, `图 1`, `表 1`),
   attaches embedded images or renders a vector region above/below the caption as a
   PNG in `$WORK/assets/`, and extracts tables via PyMuPDF `find_tables` when PyYAML
   is available. When structured table extraction is unavailable, a layout-preserved
   text-block heuristic recovers simple tables; otherwise the table region is rendered
   as an image and marked as a table-region fallback.
6. Splits body/abstract text into sentence-level quotes with ids (`p3_b4_s2`), page,
   block, section, `has_number`, `claim_cue`, and `limit_cue` flags.
7. Writes:
   - `$WORK/paper.json` — structured extraction (all documents under `documents`,
     primary paper under `primary`; includes `sections`, `captions`, `figures`,
     `tables`, `quotes`, `pages_text`, metadata, warnings, `needs_ocr`, `ocr_used`).
   - `$WORK/paper_digest.md` — human/agent-readable digest with metadata, outline,
     captions, and quotes formatted as `p.N bB sS [Section] text`.
   - `$WORK/paper_full.txt` — full extracted text for fallback search.

## `paper.json` fields used by the planner

- `name`, `path`, `pages`, `page_size`, `engine`, `status`, `warnings`
- `metadata`: `title`, `authors_guess`, `doi`, `arxiv`, `year`,
  `body_font_size_pt`, `title_guess_confidence` (may be empty/uncertain)
- `sections`: `[{title, page, level}]`
- `captions`: `[{id, kind: figure|table, label, page, text, page, image, image_bbox,
  table_rows, table_bbox, bbox, figure_type, is_quantitative}]`
- `tables`: `[{id, page, caption, rows, bbox, method?, image?, figure_type, is_quantitative}]`
- `quotes`: `[{id, page, block_index, sentence_index, section, text, locator,
  has_number, claim_cue, limit_cue}]`
- `equations`: `[{page, block_index, text, bbox, image?}]` — compact equation-like text blocks
  surfaced in the digest for review; `image` is an optional page-region crop asset; not
  rendered as native slides, inspect page images when exact formula typography matters.
- `text_chars`, `original_text_chars`, `needs_ocr`, `ocr_used`, `ocr_engine`,
  `ocr_langs`, `ocr_dpi`, `ocr_pages_processed`, `ocr_truncated`
- `page_images`: `[{page, path}]` — used only for the honest scanned-page fallback.

## Evidence rules

1. **Every slide** needs at least one evidence item:
   ```json
   {"source": "paper.pdf", "page": 3, "locator": "p.3 Fig. 1",
    "quote": "exact sentence or caption text", "quote_id": "p3_b4_s2", "section": "Results"}
   ```
   `locator` should identify page and, when relevant, figure/table/section.
2. **Quotes must be exact substrings** of the extracted paper text (after whitespace
   normalization). `plan_deck.py check` verifies quote matches and reports
   `quote_not_found` errors. Copy from `paper_digest.md`/`paper.json`; do not
   paraphrase inside `quote`. Bullets can be condensed/translated, but must not add
   numbers or scope absent from the quote/evidence.
3. **Numbers with units** (e.g., `88.0%`, `4 nm`, `120 days`, `5.2%`) are checked
   against the paper text (including whether the unit appears near the value). If a
   number is not traceable, replace it with a quoted value or remove it; never tweak
   the paper text or audit input.
4. **Figure/table references** (`Fig. 3`, `Table 2`, etc.) must resolve to an extracted
   caption label (`fig3`, `table2`) or an existing asset. Use the extracted caption
   label exactly; do not cite figures not present in the PDF.
5. **Metadata uncertainty**: title/authors are heuristics from page-1 geometry/OCR.
   Check them against the visible PDF/digest; if wrong, correct the plan's title slide
   text and report the correction in `change_log`. Never invent a venue or year not
   present in the PDF.
6. **Limitations**: prefer sentences flagged with `limit_cue` (`limited`, `only`,
   `not tested`, `remains`, `future work`, `局限`, `仅`, `有限`, etc.) and set
   `status: "uncertain"` on slides that lack a supporting quote.

## Reading the digest efficiently

- Start with metadata + section outline; confirm title/authors/year/DOI if present.
- Under each section, pick 2–5 quotes that carry the main claim, method, quantitative
  result, comparison, and limitation. Prefer quotes with explicit numbers and units.
- For figures/tables, read the caption and the result sentences referencing them; the
  slide claim should state what the visual shows, not over-interpret it.
- If the paper is very long, limit detailed quotes to sections relevant to the requested
  talk; record omitted sections in `change_log` if scope is reduced.

## Honest limits

- Extraction is heuristic: two-column reading order, footnotes, equations, and floats
  can be misassigned. If a quote looks garbled or has broken line breaks, repair the
  wording in `bullets`/`claim` while keeping `quote` exact, or choose a cleaner quote.
- OCR text may corrupt symbols/numbers; keep the `ocr_applied` warning and state that
  OCR-derived values need verification in `uncertainty`.
- `find_tables` requires optional PyYAML; without it, the text-block heuristic or
  table-region image fallback is recorded in `paper.json`/`paper.json.tables` and
  `build_summary.json`, and must be described honestly.
