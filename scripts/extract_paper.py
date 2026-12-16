#!/usr/bin/env python3
"""Extract structure, sentences, captions, figures and tables from the actual
input paper(s).  Outputs paper.json, paper_digest.md, paper_full.txt and figure
assets under <work>/assets/.

Usage:
    python extract_paper.py --work /app/work [--input /input] [--paper file.pdf ...]
"""
from __future__ import annotations

import argparse
import hashlib
import os
import re
import shutil
import subprocess
import sys
import time
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import (  # noqa: E402
    clip_text, ensure_dir, list_files, norm_ws, read_json, read_text, sha256_file, split_sentences, write_json, write_text,
)

CAPTION_RE = re.compile(
    r"^\s*(?P<label>(?:Supplementary\s+|Extended\s+Data\s+|Appendix\s+)?(?:Fig(?:ure)?\.?|FIGURE|Table|Tab\.?|图|表|附表|附图)\s*[S]?\d+[A-Za-z]?(?:[.\-]\d+)?)\s*[.:：\-—]?\s*(?P<text>.*)",
    re.I | re.S,
)
HEADING_KNOWN = re.compile(
    r"^(?:abstract|summary|introduction|background|related work|materials? and methods?|methods?|methodology|experimental(?: section)?|results?(?: and discussion)?|discussion|conclusions?|limitations?|future work|references|acknowledge?ments?|appendix|"
    r"摘\s*要|引\s*言|绪\s*论|背景|研究方法|方\s*法|实验结果|结\s*果|讨\s*论|结\s*论|局\s*限|参考文献|致\s*谢)\s*$",
    re.I,
)
NUMBERED_HEADING = re.compile(r"^(?:\d+(?:\.\d+){0,2}|[IVX]{1,4}|[一二三四五六七八九十]{1,3})[\.、\s]\s*[\u4e00-\u9fffA-Za-z][^\n]{1,90}$")
NUMERIC_UNIT_RE = re.compile(
    r"(?<![\w.])(\d+(?:\.\d+)?(?:\s*(?:±|\+/-|×|x|X)\s*\d+(?:\.\d+)?)?)\s*(%|‰|°C|°|percent|百分比|个百分点|fold|倍|"
    r"(?:[a-zA-Zμµ]+)(?:\s*[/·]\s*[a-zA-Z]+)?(?:\^?-?\d+)?)",
)
CLAIM_CUES = re.compile(
    r"\b(?:show|shows|shown|demonstrate|demonstrates|find|finds|found|reveal|reveals|indicate|indicates|suggest|suggests|"
    r"improve|improves|improved|increase|increases|increase|decrease|decreases|reduce|reduces|achieve|achieves|outperform|outperforms|"
    r"report|reports|observe|observes|confirm|confirms|conclude|concludes|key|novel|first)\b|"
    r"表明|显示|发现|揭示|证明|证实|提高|降低|提升|减少|改善|优于|实现|首次|关键|结果",
    re.I,
)
LIMIT_CUES = re.compile(
    r"\b(?:limitation|limitations|limited|limit(?:ed)? to|caveat|future work|remains? unclear|not (?:yet )?(?:tested|validated)|further (?:work|study|research)|"
    r"only|restricted|bounded|assume|assumption|remains? to be)\b|局限|不足|尚未|有待|未来工作|后续研究|仅在|仅限于|假设|边界|有限",
    re.I,
)
UNIT_WORDS = {"percent", "百分比", "个百分点", "fold", "倍"}
STOP_NUM = {"1", "2", "3", "4", "5", "6", "7", "8", "9", "10"}
SCHEMATIC_CUES = re.compile(
    r"\b(?:schematic|diagram|flowchart|flow chart|workflow|illustration|conceptual|architecture|pipeline|framework|overview of the (?:method|framework|system)|model structure)\b|"
    r"示意图|流程图|框架图|模型结构|结构图|原理图|概念图",
    re.I,
)
QUANT_CUES = re.compile(
    r"\b(?:accuracy|precision|recall|f1|error|loss|score|rate|latency|time|speedup|improvement|performance|benchmark|comparison|results?|curve|distribution|ablation)\b|"
    r"准确率|精确率|召回率|误差|损失|性能|提升|对比|结果|分布|耗时|消融",
    re.I,
)


def load_fitz():
    try:
        import pymupdf as fitz  # type: ignore
        return fitz, "pymupdf"
    except Exception:
        try:
            import fitz  # type: ignore
            return fitz, "fitz"
        except Exception:
            return None, None


def weighted_median(values):
    vals = sorted(v for v, w in values if w > 0)
    if not vals:
        return 10.0
    total = sum(w for _, w in values)
    acc = 0.0
    for v, w in sorted(values):
        acc += w
        if acc >= total / 2:
            return v
    return vals[-1]


def label_to_key(label):
    s = norm_ws(label).lower()
    s = s.replace("supplementary", "s").replace("extended data", "ed").replace("appendix", "a")
    kind = "table" if ("table" in s or "tab." in s or "表" in s) else "figure"
    m = re.search(r"([sed]?[a]?)(\d+[a-z]?(?:[.\-]\d+)?)", s)
    num = m.group(2).replace(".", "_").replace("-", "_") if m else "x"
    prefix = ""
    if "supplementary" in label.lower() or re.match(r"^\s*s", s):
        prefix = "s"
    elif "extended" in label.lower():
        prefix = "ed"
    return ("table" if kind == "table" else "fig") + prefix + num


def heuristic_table_rows(text_blocks, cap_bbox, page_height):
    """Recover simple tables from layout-preserved text blocks near a table caption."""
    cap_top, cap_bottom = cap_bbox[1], cap_bbox[3]
    below = [b for b in text_blocks if b.get("block_index") != -1 and b["bbox"][1] >= cap_bottom - 4 and b["bbox"][1] - cap_bottom < 340]
    above = [b for b in text_blocks if b["bbox"][3] <= cap_top + 4 and cap_top - b["bbox"][3] < 300]
    order_sets = [sorted(below, key=lambda x: x["bbox"][1]), sorted(above, key=lambda x: x["bbox"][1])]
    for blocks in order_sets:
        rows = []
        for b in blocks[:12]:
            for line in b["text"].splitlines():
                line = line.strip()
                if not line:
                    continue
                cols = re.split(r"\s{2,}|\t+|\s*\|\s*|\s{3,}", line)
                cols = [norm_ws(c) for c in cols if norm_ws(c)]
                if len(cols) >= 2:
                    rows.append(cols)
        if len(rows) >= 2:
            maxc = max(len(r) for r in rows)
            rows = [r + [""] * (maxc - len(r)) for r in rows]
            # Reject prose-like rows: require most cells to be short.
            short_cells = sum(1 for r in rows for c in r if len(c) <= 60)
            total_cells = sum(len(r) for r in rows)
            if short_cells / max(1, total_cells) >= 0.75:
                return rows[:12]
    return None


def find_external_tool(*names):
    for name in names:
        p = shutil.which(name)
        if p:
            return p
    return None


def run_cli(cmd, timeout=120):
    try:
        return subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
    except Exception as exc:
        return subprocess.CompletedProcess(cmd, 1, "", str(exc))


def extract_pdf_text_tool(tool, pdf_path, work_dir, stem):
    """Best-effort adapter for an environment-provided pdf-text-tool CLI."""
    tmp_out = work_dir / f"{stem}.pdf_text_tool.txt"
    variants = [
        [tool, str(pdf_path), "--output", str(tmp_out)],
        [tool, "--input", str(pdf_path), "--output", str(tmp_out)],
        [tool, str(pdf_path), "-o", str(tmp_out)],
        [tool, "--input", str(pdf_path)],
        [tool, str(pdf_path)],
    ]
    for cmd in variants:
        proc = run_cli(cmd, timeout=120)
        text = ""
        if tmp_out.exists():
            try:
                text = read_text(tmp_out)
            except Exception:
                text = ""
        if not text.strip():
            text = (proc.stdout or "").strip()
        if len(text.strip()) >= 40:
            return text, f"pdf-text-tool:{Path(tool).name}"
    return "", None


def extract_ocr_tool(tool, img_path, work_dir, stem, pno):
    """Best-effort adapter for an environment-provided ocr-tool CLI."""
    tmp_out = work_dir / "ocr" / f"{stem}_ocr_tool_p{pno+1}.txt"
    variants = [
        [tool, str(img_path), "--output", str(tmp_out)],
        [tool, "--input", str(img_path), "--output", str(tmp_out)],
        [tool, str(img_path), "-o", str(tmp_out)],
        [tool, "--image", str(img_path)],
        [tool, "--input", str(img_path)],
        [tool, str(img_path)],
    ]
    for cmd in variants:
        proc = run_cli(cmd, timeout=120)
        text = ""
        if tmp_out.exists():
            try:
                text = read_text(tmp_out)
            except Exception:
                text = ""
        if not text.strip():
            text = (proc.stdout or "").strip()
        if len(text.strip()) >= 20:
            return text.strip(), None
    return "", "ocr-tool produced no usable text"


def extract_pdf(pdf_path, work_dir, fitz_mod=None):
    work_dir = Path(work_dir)
    assets_dir = ensure_dir(work_dir / "assets")
    pdf_path = Path(pdf_path)
    stem = re.sub(r"[^A-Za-z0-9_.-]+", "_", pdf_path.stem)[:60] or "paper"
    warnings = []
    result = {
        "file": str(pdf_path), "name": pdf_path.name, "sha256": sha256_file(pdf_path), "stem": stem,
        "engine": None, "pages": 0, "encrypted": False, "ocr_used": False,
        "metadata": {}, "sections": [], "captions": [], "tables": [], "quotes": [],
        "equations": [], "pages_text": [], "page_images": [], "warnings": warnings, "status": "success",
    }
    fitz_mod = fitz_mod or load_fitz()[0]
    if fitz_mod is not None:
        try:
            doc = fitz_mod.open(str(pdf_path))
        except Exception as exc:
            result["status"] = "failed"
            result["error"] = f"cannot_open_pdf: {exc}"
            warnings.append(result["error"])
            return result
        if doc.needs_pass:
            result["encrypted"] = True
            if not doc.authenticate(""):
                result["status"] = "failed"
                result["error"] = "pdf_encrypted_locked"
                warnings.append("PDF is password protected; cannot read without password.")
                return result
        result["engine"] = "pymupdf"
        result["pages"] = len(doc)
        page_blocks = []
        span_sizes = []
        for pno, page in enumerate(doc, start=1):
            try:
                pdict = page.get_text("dict")
            except Exception as exc:
                warnings.append(f"page {pno} text dict failed: {exc}")
                pdict = {"blocks": []}
            ptext = page.get_text("text") or ""
            result["pages_text"].append({"page": pno, "text": ptext, "width": float(page.rect.width), "height": float(page.rect.height)})
            blocks = []
            for bi, b in enumerate(pdict.get("blocks", [])):
                if b.get("type") == 0:
                    lines = []
                    sizes = []
                    fonts = []
                    bold_chars = 0
                    total_chars = 0
                    for line in b.get("lines", []):
                        spans_text = []
                        for sp in line.get("spans", []):
                            t = sp.get("text", "")
                            if not t.strip():
                                spans_text.append(t)
                                continue
                            spans_text.append(t)
                            sz = float(sp.get("size", 0) or 0)
                            sizes.append((sz, len(t)))
                            span_sizes.append((sz, len(t)))
                            fname = sp.get("font", "")
                            fonts.append(fname)
                            if "bold" in fname.lower() or (int(sp.get("flags", 0) or 0) & 16):
                                bold_chars += len(t)
                            total_chars += len(t)
                        lines.append("".join(spans_text))
                    text = "\n".join(l for l in lines if l.strip()).strip()
                    if not text:
                        continue
                    max_size = max((s for s, _ in sizes), default=0.0)
                    blocks.append({
                        "block_index": len(blocks), "type": "text", "text": text,
                        "bbox": [float(x) for x in b.get("bbox", [0, 0, 0, 0])],
                        "max_size": max_size, "fonts": sorted(set(fonts))[:6],
                        "bold_ratio": bold_chars / max(1, total_chars),
                    })
                elif b.get("type") == 1:
                    blocks.append({"block_index": len(blocks), "type": "image", "bbox": [float(x) for x in b.get("bbox", [0, 0, 0, 0])], "text": "", "max_size": 0, "bold_ratio": 0})
            page_blocks.append(blocks)

            # Embedded images.
            page_img_entries = []
            seen_xref = set()
            try:
                for img in page.get_images(full=True):
                    xref = img[0]
                    if xref in seen_xref:
                        continue
                    seen_xref.add(xref)
                    try:
                        rects = page.get_image_rects(xref) or []
                    except Exception:
                        rects = []
                    if not rects:
                        continue
                    raw = doc.extract_image(xref)
                    if not raw or not raw.get("image"):
                        continue
                    w_px, h_px = int(raw.get("width", 0)), int(raw.get("height", 0))
                    if max(w_px, h_px) < 40 or w_px * h_px < 2500:
                        continue
                    ext = raw.get("ext", "png")
                    hsh = hashlib.sha1(raw["image"]).hexdigest()[:10]
                    out_img = assets_dir / f"{stem}_p{pno}_img{len(page_img_entries)+1}_{hsh}.{ext}"
                    if not out_img.exists():
                        out_img.write_bytes(raw["image"])
                    for ri, rect in enumerate(rects):
                        r = [float(rect.x0), float(rect.y0), float(rect.x1), float(rect.y1)]
                        if (r[2] - r[0]) < 36 or (r[3] - r[1]) < 36:
                            continue
                        page_img_entries.append({"page": pno, "rect": r, "path": str(out_img), "width_px": w_px, "height_px": h_px, "source": "embedded", "rect_index": ri})
            except Exception as exc:
                warnings.append(f"page {pno} image extraction failed: {exc}")
            result["page_images"].extend(page_img_entries)
            result["pages_text"][-1]["_images"] = page_img_entries
        doc.close()
        body_size = weighted_median(span_sizes) if span_sizes else 10.0
        result["metadata"]["body_font_size_pt"] = round(body_size, 2)
    else:
        # Fallback: pdftotext -layout, then pdf-text-tool if available.
        text_tool = find_external_tool("pdf-text-tool", "pdf_text_tool")
        raw = None
        if shutil.which("pdftotext"):
            result["engine"] = "pdftotext"
            tmp_txt = work_dir / f"{stem}.pdftotext.txt"
            proc = run_cli(["pdftotext", "-layout", str(pdf_path), str(tmp_txt)], timeout=120)
            if proc.returncode != 0:
                result["status"] = "failed"
                result["error"] = f"pdftotext_failed: {(proc.stderr or '')[:300]}"
                warnings.append(result["error"])
                return result
            raw = read_text(tmp_txt)
        elif text_tool:
            raw, engine = extract_pdf_text_tool(text_tool, pdf_path, work_dir, stem)
            if not raw:
                result["status"] = "failed"
                result["error"] = "pdf_text_tool_failed: no usable text produced"
                warnings.append(result["error"])
                return result
            result["engine"] = engine or "pdf-text-tool"
        else:
            result["status"] = "failed"
            result["error"] = "no_pdf_text_engine: PyMuPDF, pdftotext and pdf-text-tool are all unavailable"
            warnings.append(result["error"])
            return result
        pages_raw = raw.split("\f")
        result["pages"] = len([p for p in pages_raw if p.strip()]) or len(pages_raw)
        page_blocks = []
        for pno, pt in enumerate(pages_raw, start=1):
            if not pt.strip() and pno == len(pages_raw):
                break
            result["pages_text"].append({"page": pno, "text": pt, "width": 595.0, "height": 842.0})
            blocks = []
            for line in pt.splitlines():
                line = line.strip()
                if line:
                    blocks.append({"block_index": len(blocks), "type": "text", "text": line, "bbox": [40.0, 40.0 + 14 * len(blocks), 555.0, 54.0 + 14 * len(blocks)], "max_size": 0, "fonts": [], "bold_ratio": 0})
            page_blocks.append(blocks)
        body_size = 10.0
        result["metadata"]["body_font_size_pt"] = body_size

    if not result["pages"]:
        result["status"] = "failed"
        result["error"] = "pdf_has_no_pages"
        warnings.append("PDF has no pages.")
        return result

    total_chars = sum(len(p.get("text", "")) for p in result["pages_text"])
    low_pages = sum(1 for p in result["pages_text"] if len(p.get("text", "").strip()) < 40)
    result["text_chars"] = total_chars
    result["original_text_chars"] = total_chars
    result["ocr_used"] = False
    result["needs_ocr"] = total_chars < 120
    if result["needs_ocr"]:
        # Attempt OCR when a text layer is missing. Prefer tesseract, then an
        # environment-provided ocr-tool CLI. Bound pages/time so one huge scan cannot
        # consume the whole 900s evaluation budget.
        max_ocr_pages = int(os.environ.get("PAPERDECK_MAX_OCR_PAGES", "24"))
        max_ocr_seconds = float(os.environ.get("PAPERDECK_MAX_OCR_SECONDS", "240"))
        start_ocr = time.time()
        tesseract = find_external_tool("tesseract")
        ocr_tool = find_external_tool("ocr-tool", "ocr_tool")
        ocr_text_ok = False
        if (tesseract or ocr_tool) and fitz_mod is not None:
            try:
                langs_avail = ""
                lang = "eng"
                if tesseract:
                    langs_out = run_cli([tesseract, "--list-langs"], timeout=30)
                    langs_avail = (langs_out.stdout or "") + (langs_out.stderr or "")
                    if "chi_sim" in langs_avail and "eng" in langs_avail:
                        lang = "eng+chi_sim"
                    elif "eng" in langs_avail:
                        lang = "eng"
                    elif "chi_sim" in langs_avail:
                        lang = "chi_sim"
                ocr_dir = ensure_dir(work_dir / "ocr")
                doc_ocr = fitz_mod.open(str(pdf_path))
                if doc_ocr.needs_pass:
                    doc_ocr.authenticate("")
                pages_total = len(doc_ocr)
                pages_to_process = min(pages_total, max_ocr_pages)
                used_engine = None
                for pno in range(pages_to_process):
                    if time.time() - start_ocr > max_ocr_seconds:
                        warnings.append(f"ocr_truncated: time budget {max_ocr_seconds}s reached after {pno} pages")
                        break
                    page = doc_ocr[pno]
                    pix = page.get_pixmap(dpi=300)
                    img_path = ocr_dir / f"{stem}_ocr_p{pno+1}.png"
                    pix.save(str(img_path))
                    ocr_text = ""
                    if tesseract:
                        proc = run_cli([tesseract, str(img_path), "stdout", "-l", lang, "--oem", "1", "--psm", "3"], timeout=120)
                        ocr_text = (proc.stdout or "").strip()
                        if len(ocr_text) >= 20:
                            used_engine = "tesseract"
                    if len(ocr_text) < 20 and ocr_tool:
                        ocr_text, _err = extract_ocr_tool(ocr_tool, img_path, work_dir, stem, pno)
                        if len(ocr_text) >= 20:
                            used_engine = "ocr-tool"
                    if len(ocr_text) >= 20:
                        ocr_text_ok = True
                        result["pages_text"][pno]["text"] = ocr_text
                        blocks = []
                        y = 40.0
                        ocr_head_re = re.compile(
                            r"^(Abstract|Summary|Introduction|Background|Methods?|Methodology|Results?(?:\s+and\s+Discussion)?|Discussion|Conclusions?|Limitations?|References|Acknowledg\w*|摘\s*要|引\s*言|方\s*法|结\s*果|讨\s*论|结\s*论)\s*[:：]\s*(.+)$",
                            re.I,
                        )
                        for line in ocr_text.splitlines():
                            line = line.strip()
                            if not line:
                                y += 6
                                continue
                            mh = ocr_head_re.match(line)
                            if mh:
                                blocks.append({"block_index": len(blocks), "type": "text", "text": norm_ws(mh.group(1)),
                                               "bbox": [40.0, y, 555.0, y + 14.0], "max_size": 0, "fonts": [], "bold_ratio": 0})
                                y += 15.0
                                rest = norm_ws(mh.group(2))
                                if rest:
                                    blocks.append({"block_index": len(blocks), "type": "text", "text": rest,
                                                   "bbox": [40.0, y, 555.0, y + 14.0], "max_size": 0, "fonts": [], "bold_ratio": 0})
                                    y += 15.0
                                continue
                            blocks.append({"block_index": len(blocks), "type": "text", "text": line,
                                           "bbox": [40.0, y, 555.0, y + 14.0], "max_size": 0, "fonts": [], "bold_ratio": 0})
                            y += 15.0
                        page_blocks[pno] = blocks
                if pages_total > max_ocr_pages:
                    warnings.append(f"ocr_truncated: processed {max_ocr_pages}/{pages_total} pages; remaining pages keep original text-layer status")
                doc_ocr.close()
                if ocr_text_ok:
                    result["ocr_used"] = True
                    result["ocr_engine"] = used_engine or "tesseract"
                    result["ocr_langs"] = lang if used_engine == "tesseract" else None
                    result["ocr_dpi"] = 300
                    result["ocr_pages_processed"] = pages_to_process
                    result["ocr_truncated"] = pages_total > pages_to_process or (time.time() - start_ocr > max_ocr_seconds)
                    total_chars = sum(len(p.get("text", "")) for p in result["pages_text"])
                    result["text_chars"] = total_chars
                    result["needs_ocr"] = total_chars < 120
                    warnings.append(f"ocr_applied: {result['ocr_engine']} ({lang if used_engine == 'tesseract' else 'external'}) replaced missing text layer; verify OCR-derived numbers/units.")
            except Exception as exc:
                warnings.append(f"ocr_failed: {exc}")
        if result["needs_ocr"] or not result.get("ocr_used"):
            if not result.get("ocr_used"):
                warnings.append("low_extractable_text: PDF appears scanned or image-only; no OCR tool was available or OCR returned little text.")
    else:
        result["needs_ocr"] = False

    # Metadata: title/authors from page 1 blocks.
    p1 = page_blocks[0] if page_blocks else []
    h1 = max((p.get("height") for p in result["pages_text"][:1] for _ in [0]), default=None)
    page_width = result["pages_text"][0].get("width", 595.0) if result["pages_text"] else 595.0
    page_height = result["pages_text"][0].get("height", 842.0) if result["pages_text"] else 842.0
    first_text_blocks = [b for b in p1 if b["type"] == "text" and b["text"].strip()]
    if first_text_blocks:
        top_band = [b for b in first_text_blocks if b["bbox"][1] < page_height * 0.45] or first_text_blocks[:6]
        title_block = max(top_band, key=lambda b: (round(b.get("max_size", 0), 1), -b["bbox"][1]))
        title_lines = [norm_ws(l) for l in title_block["text"].splitlines() if norm_ws(l)]
        title = " ".join(title_lines)
        if len(title) > 300:
            title = title[:300]
        result["metadata"]["title"] = title
        # Authors: next 1-3 text blocks below title, before abstract, skip journal banners.
        rest = sorted([b for b in first_text_blocks if b["bbox"][1] > title_block["bbox"][3] - 2], key=lambda b: b["bbox"][1])
        author_lines = []
        for b in rest[:4]:
            t = norm_ws(b["text"])
            if not t or len(t) > 400:
                continue
            if re.match(r"^(abstract|摘要|introduction|引言)\b", t, re.I):
                break
            if re.search(r"(doi|arxiv|www\.|http|journal|volume|received|accepted|copyright|©)", t, re.I):
                continue
            author_lines.append(t)
            if len(author_lines) >= 2:
                break
        result["metadata"]["authors_guess"] = "; ".join(author_lines)[:400] if author_lines else ""
        result["metadata"]["title_block_size"] = title_block.get("max_size", 0)

    full_text = "\n".join(p.get("text", "") for p in result["pages_text"])
    doi = re.search(r"\b10\.\d{4,9}/[^\s\"<>]+", full_text)
    arxiv = re.search(r"arXiv[:\s]*(\d{4}\.\d{4,5}(?:v\d+)?)", full_text, re.I)
    result["metadata"]["doi"] = doi.group(0).rstrip(".,;)") if doi else None
    result["metadata"]["arxiv"] = arxiv.group(1) if arxiv else None
    year = None
    for m in re.finditer(r"\b(19\d{2}|20\d{2})\b", " ".join(p.get("text", "") for p in result["pages_text"][:1])):
        y = int(m.group(1))
        if 1950 <= y <= 2100:
            year = y
            break
    result["metadata"]["year_guess"] = year

    # Sections, captions, quotes.
    sections = []
    current_section = {"title": "Front Matter", "page": 1, "level": 0}
    sections.append(current_section)
    quotes = []
    captions = []
    tables = []

    # Try table detection once per document before closing (re-open for tables).
    # Do not gate on PyYAML here: if find_tables() cannot run in this environment,
    # the per-caption heuristic/table-region fallback below still applies.
    table_objs_by_page = {}
    if fitz_mod is not None and result.get("engine") == "pymupdf":
        try:
            tdoc = fitz_mod.open(str(pdf_path))
            if tdoc.needs_pass:
                tdoc.authenticate("")
            for pno in range(1, len(tdoc) + 1):
                page = tdoc[pno - 1]
                if hasattr(page, "find_tables"):
                    try:
                        tabs = page.find_tables()
                        tl = []
                        for t in getattr(tabs, "tables", []):
                            try:
                                rows = t.extract()
                            except Exception:
                                rows = []
                            if rows and any(any(c not in (None, "") for c in row) for row in rows):
                                tl.append({"bbox": [float(x) for x in t.bbox], "rows": [[("" if c is None else str(c)) for c in row] for row in rows]})
                        if tl:
                            table_objs_by_page[pno] = tl
                    except Exception as exc:
                        if pno == 1:
                            warnings.append(f"find_tables unavailable or failed; using heuristic table fallback: {exc}")
            tdoc.close()
        except Exception as exc:
            warnings.append(f"table detection failed: {exc}")

    for pno, blocks in enumerate(page_blocks, start=1):
        text_blocks = [b for b in blocks if b["type"] == "text" and b["text"].strip()]
        page_imgs = [im for im in result["page_images"] if im["page"] == pno]
        used_images = set()
        # First pass: detect headings and captions; record section at each block.
        caption_blocks = {}
        block_sections = {}
        for b in text_blocks:
            t = norm_ws(b["text"].replace("\n", " "))
            first_line = norm_ws(b["text"].splitlines()[0])
            cm = CAPTION_RE.match(first_line)
            is_caption = bool(cm) and not first_line.lower().startswith(("figure shows", "table shows"))
            if is_caption:
                label = norm_ws(cm.group("label"))
                full_cap = norm_ws(b["text"].replace("\n", " "))
                if len(full_cap) < len(label) + 3:
                    # Caption may be in next block immediately below.
                    below = [x for x in text_blocks if x["bbox"][1] > b["bbox"][3] - 2 and x["bbox"][1] - b["bbox"][3] < 30]
                    if below:
                        nb = min(below, key=lambda x: x["bbox"][1])
                        nt = norm_ws(nb["text"].replace("\n", " "))
                        if len(nt) < 400 and not CAPTION_RE.match(nt.splitlines()[0]):
                            full_cap = full_cap + " " + nt
                key = label_to_key(label)
                kind = "table" if key.startswith("table") else "figure"
                # Associate image/table.
                img_path = None
                img_bbox = None
                if kind == "figure":
                    cap_bbox = b["bbox"]
                    best = None
                    for im in page_imgs:
                        if im["path"] in used_images:
                            continue
                        r = im["rect"]
                        x_overlap = min(r[2], cap_bbox[2]) - max(r[0], cap_bbox[0])
                        if x_overlap < 0.15 * page_width and (r[2] - r[0]) > 0.5 * page_width:
                            x_overlap = 0.2 * page_width
                        if x_overlap <= 0:
                            continue
                        # distance: prefer image above caption (dy = cap_top - img_bottom)
                        dy_above = cap_bbox[1] - r[3]
                        dy_below = r[1] - cap_bbox[3]
                        if -20 <= dy_above <= 320:
                            score = abs(dy_above) + 0.2 * abs((r[0] + r[2]) / 2 - (cap_bbox[0] + cap_bbox[2]) / 2) * 0.01
                        elif -20 <= dy_below <= 180:
                            score = abs(dy_below) + 60
                        else:
                            dist = min(abs(dy_above), abs(dy_below))
                            if dist > 450:
                                continue
                            score = dist + 120
                        if best is None or score < best[0]:
                            best = (score, im)
                    if best:
                        img_path = best[1]["path"]
                        img_bbox = best[1]["rect"]
                        used_images.add(img_path)
                    elif fitz_mod is not None and result.get("engine") == "pymupdf":
                        # Render vector-figure region around caption.
                        try:
                            rdoc = fitz_mod.open(str(pdf_path))
                            if rdoc.needs_pass:
                                rdoc.authenticate("")
                            page = rdoc[pno - 1]
                            x0 = max(20.0, min(b["bbox"][0], page_width * 0.06))
                            x1 = min(page_width - 20.0, max(b["bbox"][2], page_width * 0.94))
                            y1 = max(b["bbox"][1] - 4, page_height * 0.15)
                            y0 = max(page_height * 0.08, y1 - page_height * 0.42)
                            clip = fitz_mod.Rect(x0, y0, x1, y1)
                            pix = page.get_pixmap(clip=clip, matrix=fitz_mod.Matrix(2, 2))
                            out_img = assets_dir / f"{stem}_p{pno}_{key}_region.png"
                            pix.save(str(out_img))
                            img_path = str(out_img)
                            img_bbox = [x0, y0, x1, y1]
                            rdoc.close()
                        except Exception as exc:
                            warnings.append(f"vector figure render failed p{pno}: {exc}")
                block_sections[b["block_index"]] = dict(current_section)
                is_schematic = bool(SCHEMATIC_CUES.search(full_cap))
                is_quant = bool(QUANT_CUES.search(full_cap)) or bool(NUMERIC_UNIT_RE.search(full_cap))
                if kind == "table":
                    figure_type = "table"
                elif is_schematic and not is_quant:
                    figure_type = "schematic"
                elif is_quant:
                    figure_type = "data"
                else:
                    figure_type = "illustration"
                entry = {
                    "id": key, "kind": kind, "label": label, "caption": full_cap,
                    "page": pno, "bbox": [float(x) for x in b["bbox"]], "image": img_path, "image_bbox": img_bbox,
                    "block_index": b["block_index"], "section": current_section["title"],
                    "figure_type": figure_type, "is_quantitative": bool(is_quant or kind == "table"),
                }
                # Attach matching table data.
                if kind == "table":
                    if pno in table_objs_by_page:
                        tbest = min(table_objs_by_page[pno], key=lambda tb: abs(tb["bbox"][1] - b["bbox"][1]))
                        entry["table_rows"] = tbest["rows"]
                        entry["table_bbox"] = tbest["bbox"]
                        tables.append({"id": key, "page": pno, "caption": full_cap, "rows": tbest["rows"], "bbox": tbest["bbox"], "image": None, "figure_type": "table", "is_quantitative": True})
                    else:
                        rows = heuristic_table_rows([x for x in text_blocks if x["block_index"] != b["block_index"]], b["bbox"], page_height)
                        if rows:
                            entry["table_rows"] = rows
                            tables.append({"id": key, "page": pno, "caption": full_cap, "rows": rows, "bbox": b["bbox"], "image": None, "method": "text_block_heuristic", "figure_type": "table", "is_quantitative": True})
                        elif fitz_mod is not None and result.get("engine") == "pymupdf":
                            # Render the region near the table caption as an image fallback.
                            try:
                                rdoc = fitz_mod.open(str(pdf_path))
                                if rdoc.needs_pass:
                                    rdoc.authenticate("")
                                page = rdoc[pno - 1]
                                x0 = max(20.0, page_width * 0.06)
                                x1 = min(page_width - 20.0, page_width * 0.94)
                                if b["bbox"][3] < page_height * 0.6:
                                    y0 = max(10.0, b["bbox"][3] + 2)
                                    y1 = min(page_height - 10.0, y0 + page_height * 0.36)
                                else:
                                    y1 = max(10.0, b["bbox"][1] - 2)
                                    y0 = max(10.0, y1 - page_height * 0.36)
                                pix = page.get_pixmap(clip=fitz_mod.Rect(x0, y0, x1, y1), matrix=fitz_mod.Matrix(2, 2))
                                out_img = assets_dir / f"{stem}_p{pno}_{key}_table_region.png"
                                pix.save(str(out_img))
                                entry["image"] = str(out_img)
                                entry["image_bbox"] = [x0, y0, x1, y1]
                                rdoc.close()
                            except Exception as exc:
                                warnings.append(f"table region render failed p{pno}: {exc}")
                captions.append(entry)
                caption_blocks[b["block_index"]] = entry
                continue
            # heading detection
            if b["max_size"] and b["max_size"] > body_size * 1.14 and len(t) <= 180 and not t.endswith("."):
                is_head = True
            elif HEADING_KNOWN.match(t) or (b.get("bold_ratio", 0) > 0.55 and len(t) <= 120 and not t.endswith(".")):
                is_head = True
            elif NUMBERED_HEADING.match(first_line) and not re.match(r"^\d+(?:\.\d+)?\s*[%±]", first_line):
                is_head = True
            else:
                is_head = False
            if is_head and t:
                # Avoid title repeated as heading on first page.
                if pno == 1 and result["metadata"].get("title") and norm_ws(t).lower() == norm_ws(result["metadata"]["title"]).lower():
                    block_sections[b["block_index"]] = dict(current_section)
                    continue
                lvl = 1
                m = re.match(r"^(\d+(?:\.\d+)*)", first_line)
                if m:
                    lvl = m.group(1).count(".") + 1
                current_section = {"title": clip_text(t, 140), "page": pno, "level": lvl}
                sections.append(current_section)
                block_sections[b["block_index"]] = dict(current_section)
                continue
            block_sections[b["block_index"]] = dict(current_section)

        # Second pass: sentences, attributed to the section active at that block.
        for b in text_blocks:
            sec = block_sections.get(b["block_index"], current_section)
            if b["block_index"] in caption_blocks:
                cap = caption_blocks[b["block_index"]]
                sents = split_sentences(cap["caption"])
                for si, s in enumerate(sents[:4]):
                    quotes.append({
                        "id": f"p{pno}_b{b['block_index']}_c{si+1}", "page": pno, "block": b["block_index"],
                        "section": cap.get("section") or sec["title"], "kind": "caption",
                        "text": s, "caption_id": cap["id"], "has_number": bool(NUMERIC_UNIT_RE.search(s)),
                        "claim_cue": bool(CLAIM_CUES.search(s)),
                    })
                continue
            compact_eq = norm_ws(b["text"])
            if (len(compact_eq) <= 300 and re.search(r"(=|≈|≤|≥|∑|∫|√|∇|∂|\\frac|\\sum|\\alpha|\\beta|\\gamma|\\theta)", compact_eq)
                    and not re.match(r"^[A-Z][a-z]+(?:\s+[a-z]+){6,}", compact_eq)
                    and (compact_eq.count("=") >= 1 or re.search(r"[∑∫√∇∂\\]", compact_eq))):
                result.setdefault("equations", []).append({"page": pno, "block_index": b["block_index"], "text": compact_eq, "bbox": [float(x) for x in b.get("bbox", [0, 0, 0, 0])]})
            sents = split_sentences(b["text"])
            for si, s in enumerate(sents):
                if len(s) < 10:
                    continue
                q = {
                    "id": f"p{pno}_b{b['block_index']}_s{si+1}", "page": pno, "block": b["block_index"],
                    "section": sec["title"], "kind": "body", "text": s,
                    "has_number": bool(NUMERIC_UNIT_RE.search(s)), "claim_cue": bool(CLAIM_CUES.search(s)),
                }
                if LIMIT_CUES.search(s):
                    q["limit_cue"] = True
                quotes.append(q)

    # Render equation-like blocks as page-region images (optional visual asset;
    # the text remains in paper.json for quoting/verification).
    if result.get("equations") and fitz_mod is not None and pdf_path.exists():
        try:
            edoc = fitz_mod.open(str(pdf_path))
            if edoc.needs_pass:
                edoc.authenticate("")
            for ei, eq in enumerate(result.get("equations", []), start=1):
                try:
                    pg = int(eq.get("page", 1))
                    bb = eq.get("bbox") or [0, 0, 0, 0]
                    if pg < 1 or pg > len(edoc) or len(bb) != 4:
                        continue
                    x0, y0, x1, y1 = [float(x) for x in bb]
                    if x1 - x0 < 4 or y1 - y0 < 4:
                        continue
                    clip = fitz_mod.Rect(max(0, x0 - 4), max(0, y0 - 4), x1 + 4, y1 + 4)
                    pix = edoc[pg - 1].get_pixmap(clip=clip, matrix=fitz_mod.Matrix(2, 2))
                    out_img = assets_dir / f"{stem}_p{pg}_eq{ei}.png"
                    pix.save(str(out_img))
                    eq["image"] = str(out_img)
                except Exception:
                    pass
            edoc.close()
        except Exception as exc:
            warnings.append(f"equation region render failed: {exc}")

    # Link quotes after captions back to section titles where possible is already recorded.
    result["sections"] = sections
    result["captions"] = captions
    result["tables"] = tables
    result["quotes"] = quotes
    # Remove private _images keys from pages_text copies in JSON.
    for pt in result["pages_text"]:
        pt.pop("_images", None)

    # Consistency hints.
    for cap in captions:
        if cap["kind"] == "figure" and not cap.get("image"):
            warnings.append(f"caption {cap['id']} on p{cap['page']} has no extracted image; use page-level evidence or inspect PDF manually.")
    return result


def build_digest(papers, constraints, max_chars=42000):
    lines = []
    lines.append("# Paper digest (generated from actual input files; use exact quotes/page numbers for evidence)")
    lines.append("")
    if constraints:
        lines.append("## Task constraints")
        lines.append(f"- language: {constraints.get('language')} | audience: {constraints.get('audience')} | duration: {constraints.get('duration_minutes')} min | slide_count: {constraints.get('slide_count')} ({constraints.get('slide_count_mode')})")
        lines.append("")
    for pi, p in enumerate(papers, start=1):
        md = p.get("metadata", {})
        lines.append(f"## Document {pi}: {p.get('name')} ({p.get('pages')} pages, engine={p.get('engine')})")
        lines.append(f"- Title: {md.get('title') or '(not detected)'}")
        if md.get("authors_guess"):
            lines.append(f"- Authors (guess from first-page layout): {md.get('authors_guess')}")
        if md.get("doi"):
            lines.append(f"- DOI: {md.get('doi')}")
        if md.get("arxiv"):
            lines.append(f"- arXiv: {md.get('arxiv')}")
        if md.get("year_guess"):
            lines.append(f"- Year cue: {md.get('year_guess')}")
        if p.get("warnings"):
            lines.append("- Extraction warnings: " + "; ".join(p["warnings"][:6]))
        lines.append("")
        # Abstract
        abs_quotes = [q for q in p.get("quotes", []) if re.search(r"abstract|摘要", q.get("section", ""), re.I)]
        if abs_quotes:
            abs_text = " ".join(q["text"] for q in abs_quotes[:12])
            lines.append("### Abstract / 摘要 (p." + str(abs_quotes[0]["page"]) + ")")
            lines.append(clip_text(abs_text, 1800))
            lines.append("")
        # Sections
        lines.append("### Sections")
        for s in p.get("sections", [])[:40]:
            lines.append(f"- [p.{s['page']}] L{s.get('level', 1)} {s['title']}")
        lines.append("")
        # Captions
        lines.append("### Figures and tables (caption_id | page | label | caption)")
        for c in p.get("captions", [])[:40]:
            img_note = "image=yes" if c.get("image") else "image=no"
            rows_note = f" table_rows={len(c.get('table_rows', []))}" if c.get("table_rows") else ""
            lines.append(f"- `{c['id']}` | p.{c['page']} | {c['label']} | {img_note}{rows_note} | {clip_text(c['caption'], 420)}")
        lines.append("")
        if p.get("equations"):
            lines.append("### Equation-like blocks (text/LaTeX + page-region image asset; inspect image for exact typography)")
            for eq in p.get("equations", [])[:15]:
                img_note = f" image={Path(eq.get('image')).name}" if eq.get("image") else ""
                lines.append(f"- p.{eq['page']} b{eq['block_index']}{img_note}: {clip_text(eq['text'], 220)}")
            lines.append("")
        # Key numeric sentences
        numeric = [q for q in p.get("quotes", []) if q.get("has_number") and q.get("kind") == "body" and len(q["text"]) <= 500]
        # dedupe near duplicates
        seen = set()
        numeric_sel = []
        for q in numeric:
            sig = re.sub(r"\W+", "", q["text"])[:80].lower()
            if sig in seen:
                continue
            seen.add(sig)
            numeric_sel.append(q)
        lines.append("### Numeric sentences (carry exact numbers/units; quote IDs are stable locators)")
        for q in numeric_sel[:70]:
            lines.append(f"- `{q['id']}` p.{q['page']} [{clip_text(q.get('section', ''), 40)}] {clip_text(q['text'], 300)}")
        lines.append("")
        claims = [q for q in p.get("quotes", []) if q.get("claim_cue") and not q.get("has_number") and q.get("kind") == "body" and 25 <= len(q["text"]) <= 480]
        seen = set()
        claim_sel = []
        for q in claims:
            sig = re.sub(r"\W+", "", q["text"])[:80].lower()
            if sig in seen:
                continue
            seen.add(sig)
            claim_sel.append(q)
        lines.append("### Claim sentences")
        for q in claim_sel[:45]:
            lines.append(f"- `{q['id']}` p.{q['page']} [{clip_text(q.get('section', ''), 40)}] {clip_text(q['text'], 300)}")
        lines.append("")
        lim = [q for q in p.get("quotes", []) if q.get("limit_cue") and len(q["text"]) <= 500]
        lines.append("### Limitation / boundary cues")
        for q in lim[:18]:
            lines.append(f"- `{q['id']}` p.{q['page']} {clip_text(q['text'], 300)}")
        if not lim:
            lines.append("- (no explicit limitation sentence detected; cite Discussion/Conclusion scope and mark uncertainty)")
        lines.append("")
        # Page map
        lines.append("### Page map")
        for pt in p.get("pages_text", [])[:80]:
            snippet = clip_text(pt.get("text", ""), 120)
            lines.append(f"- p.{pt['page']}: {snippet}")
        lines.append("")
    text = "\n".join(lines)
    if len(text) > max_chars:
        # Truncate from the middle of long bullet lists while keeping headers.
        text = text[:max_chars] + "\n\n[... digest truncated; inspect paper.json or paper_full.txt for remaining sentences ...]\n"
    return text


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--input", default="/input")
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--paper", action="append", default=None)
    ap.add_argument("--case-info", default=None)
    args = ap.parse_args()
    work_dir = ensure_dir(args.work)
    case_info = read_json(args.case_info or work_dir / "case_info.json", {}) or {}
    paper_paths = args.paper or [p["path"] for p in case_info.get("papers", [])]
    if not paper_paths:
        # Fallback scan for PDFs.
        pdfs = [f["path"] for f in list_files(args.input) if f["kind"] == "pdf"]
        paper_paths = pdfs[:1] if pdfs else []
    if not paper_paths:
        # Non-PDF materials: convert docx/md/txt into a text-only pseudo paper.
        materials = [f["path"] for f in list_files(args.input) if f["kind"] in ("doc", "text") and f["name"].lower() not in ("task.md", "readme.md")]
        if not materials:
            summary = {"status": "failed", "error": "no_input_paper_or_material", "papers": [], "warnings": ["No PDF or text material found under input."]}
            write_json(work_dir / "extraction_summary.json", summary)
            write_json(work_dir / "paper.json", summary)
            print("[extract] FAILED: no input paper/material found")
            return 1
        paper_paths = materials[:1]

    fitz_mod, fitz_name = load_fitz()
    papers = []
    for p in paper_paths:
        pp = Path(p)
        if pp.suffix.lower() == ".pdf":
            res = extract_pdf(pp, work_dir, fitz_mod)
        else:
            txt = ""
            if pp.suffix.lower() == ".docx":
                try:
                    import docx  # type: ignore
                    d = docx.Document(str(pp))
                    txt = "\n".join(par.text for par in d.paragraphs)
                except Exception as exc:
                    txt = ""
                    fitz_name = f"docx_error:{exc}"
            else:
                txt = read_text(pp)
            res = {
                "file": str(pp), "name": pp.name, "sha256": sha256_file(pp), "stem": pp.stem, "engine": "text",
                "pages": max(1, txt.count("\f") + 1), "metadata": {"title": clip_text(txt.splitlines()[0] if txt.strip() else pp.stem, 200)},
                "sections": [], "captions": [], "tables": [], "quotes": [], "pages_text": [{"page": 1, "text": txt}],
                "page_images": [], "warnings": [], "status": "success" if txt.strip() else "failed",
            }
            if not txt.strip():
                res["error"] = "empty_or_unreadable_material"
            else:
                for si, s in enumerate(split_sentences(txt)):
                    if len(s) >= 10:
                        res["quotes"].append({"id": f"p1_b0_s{si+1}", "page": 1, "block": 0, "section": "Document", "kind": "body", "text": s, "has_number": bool(NUMERIC_UNIT_RE.search(s)), "claim_cue": bool(CLAIM_CUES.search(s))})
        papers.append(res)
        stem = res.get("stem", f"paper_{len(papers)}")
        write_json(work_dir / "papers" / f"{stem}.json", res)

    primary = papers[0] if papers else {}
    combined = {
        "schema": "paperdeck/paper-extraction/v1",
        "papers": papers,
        "primary": primary,
        "constraints": case_info.get("constraints", {}),
        "warnings": sorted({w for p in papers for w in p.get("warnings", [])}),
    }
    write_json(work_dir / "paper.json", combined)
    digest = build_digest(papers, case_info.get("constraints", {}))
    write_text(work_dir / "paper_digest.md", digest)
    full_parts = []
    for p in papers:
        full_parts.append(f"===== {p['name']} =====")
        for pt in p.get("pages_text", []):
            full_parts.append(f"--- page {pt['page']} ---\n{pt.get('text','')}")
    write_text(work_dir / "paper_full.txt", "\n".join(full_parts))
    summary = {
        "status": "success" if any(p.get("status") == "success" for p in papers) else "failed",
        "papers": [{"name": p["name"], "file": p["file"], "pages": p["pages"], "engine": p["engine"], "text_chars": p.get("text_chars"), "captions": len(p.get("captions", [])), "tables": len(p.get("tables", [])), "quotes": len(p.get("quotes", [])), "warnings": p.get("warnings", [])} for p in papers],
        "digest_path": str(work_dir / "paper_digest.md"),
        "digest_chars": len(digest),
        "warnings": combined["warnings"],
    }
    write_json(work_dir / "extraction_summary.json", summary)
    print(f"[extract] status={summary['status']} papers={len(papers)} digest_chars={len(digest)}")
    for p in summary["papers"]:
        print(f"[extract] {p['name']}: pages={p['pages']} engine={p['engine']} captions={p['captions']} tables={p['tables']} quotes={p['quotes']}")
    for w in summary["warnings"][:10]:
        print(f"[warn] {w}")
    return 0 if summary["status"] == "success" else 1


if __name__ == "__main__":
    sys.exit(main())
