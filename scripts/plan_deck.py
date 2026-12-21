#!/usr/bin/env python3
"""Create, normalize and validate the slide plan.

Subcommands:
    python plan_deck.py draft    --work /app/work
    python plan_deck.py normalize --work /app/work [--fix-count]
    python plan_deck.py check    --work /app/work [--no-fail]
"""
from __future__ import annotations

import argparse
import json
import math
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import (  # noqa: E402
    clip_text, ensure_dir, norm_for_match, norm_ws, read_json, read_text, split_sentences, write_json, write_text,
)
from extract_paper import CLAIM_CUES, LIMIT_CUES, NUMERIC_UNIT_RE  # noqa: E402

TITLES = {
    "zh": {
        "title": "封面", "question": "研究问题与目标", "method": "方法路线", "results": "关键结果",
        "limitations": "局限与适用边界", "conclusion": "结论与要点", "backup": "证据与来源索引",
        "section": "章节导引",
    },
    "en": {
        "title": "Title", "question": "Research question", "method": "Approach", "results": "Key results",
        "limitations": "Limitations and scope", "conclusion": "Conclusions", "backup": "Evidence and source map",
        "section": "Section",
    },
}


def target_slide_count(constraints, paper=None):
    n = constraints.get("slide_count")
    mode = constraints.get("slide_count_mode") or "unknown"
    dur = constraints.get("duration_minutes")
    if dur:
        rec = int(max(5, min(12, round(dur / 1.5))))
    else:
        rec = 8
    if n:
        if mode == "exact":
            return int(n), "exact", int(n), int(n)
        # max
        target = min(int(n), rec)
        target = max(target, min(int(n), 4))
        return target, "max", 3, int(n)
    return rec, "default", 3, 15


def shorten(text, limit=115):
    text = norm_ws(text)
    if len(text) <= limit:
        return text
    cut = text[:limit]
    for sep in ("；", "; ", "。", ". ", "，", ", ", " "):
        idx = cut.rfind(sep)
        if idx >= limit * 0.55:
            return cut[:idx].strip() + ("…" if sep in (" ", ", ", "，") else "")
    return cut.rstrip() + "…"


def claim_title(text, language, fallback, limit=90):
    """Turn a supporting sentence into a short claim-style slide title.

    Only returns a claim title when it can be made clean, complete, and short;
    otherwise falls back to the stable section label. Never emits an ellipsis
    title (long truncated claims look awkward in the actual deck).
    """
    s = norm_ws(text)
    if not s:
        return fallback
    max_len = min(limit, 24 if language == "zh" else 60)
    if language == "zh":
        s = re.sub(r"^(本文|本研究|该研究|我们)(提出|发现|表明|显示|证明|采用|通过|介绍)?[，,：:\s]*", "", s)
        s = re.split(r"[。；；]", s)[0]
        for sep in ("，", ",", "：", ":"):
            if sep in s:
                head = s.split(sep)[0].strip()
                if len(head) >= 8:
                    s = head
                break
    else:
        s = re.sub(r"^(the\s+)?(results?|experiments?|findings?)\s+(show|shows|indicate|indicates|suggest|suggests)\s+that\s+", "", s, flags=re.I)
        s = re.sub(r"^(we|this paper|this study|our (?:method|approach|study|results?))\s+(propose|propose a|introduce|present|show|shows|find|finds|demonstrate|demonstrates|report|reports|develop|develops)\s+", "", s, flags=re.I)
        s = re.split(r"[.;:]", s)[0].strip()
        s = re.split(r",\s+(?:compared|while|whereas|which|and)\b", s)[0].strip()
    s = s.strip(" .,;:，。；：")
    if len(s) > max_len:
        # Try a clean clause boundary, but never cut mid-clause.
        cut = s[:max_len]
        for sep in (", ", "，", ": ", "：", " - "):
            idx = cut.rfind(sep)
            if idx >= (10 if language == "zh" else 20):
                s = cut[:idx].strip(" .,;:，。；：")
                break
        else:
            return fallback
    if language == "en" and s and s[0].islower():
        s = s[0].upper() + s[1:]
    if len(s) < (4 if language == "zh" else 12) or "…" in s or "..." in s:
        return fallback
    return clip_text(s, limit)


def bullet_text(item):
    if isinstance(item, dict):
        return norm_ws(item.get("text", "")), int(item.get("level", 0) or 0)
    return norm_ws(item), 0


def find_quotes(paper, cues, limit=12, min_len=25, max_len=420, section_pat=None, exclude_ids=None):
    exclude_ids = set(exclude_ids or [])
    out = []
    for q in paper.get("quotes", []):
        if q.get("id") in exclude_ids or q.get("kind") != "body":
            continue
        t = q.get("text", "")
        if len(t) < min_len or len(t) > max_len:
            continue
        if section_pat and not re.search(section_pat, q.get("section", ""), re.I):
            continue
        if cues and not cues.search(t):
            continue
        out.append(q)
        if len(out) >= limit:
            break
    return out


def q_evidence(q, paper_name):
    return {
        "source": paper_name, "page": q.get("page", 1), "section": q.get("section", ""),
        "quote": clip_text(q.get("text", ""), 420), "quote_id": q.get("id"),
        "locator": f"p.{q.get('page', 1)}" + (f" [{q.get('section')}]" if q.get("section") else ""),
    }


def cap_evidence(cap, paper_name):
    ev = {
        "source": paper_name, "page": cap.get("page", 1), "section": cap.get("section", ""),
        "quote": clip_text(cap.get("caption", ""), 420), "quote_id": f"caption:{cap.get('id')}",
        "locator": f"p.{cap.get('page', 1)} {cap.get('label', '')}".strip(),
    }
    if cap.get("kind") == "table":
        ev["table"] = cap.get("label") or cap.get("id")
    else:
        ev["figure"] = cap.get("label") or cap.get("id")
    ev["figure_id"] = cap.get("id")
    return ev


def note_for(kind, locator, claim, next_title, language, section="", title=""):
    shown = clip_text(title or claim, 60).rstrip("….") or "this slide"
    sec = (str(section or "") + " " + shown).lower()

    def has(words):
        return any(w in sec for w in words)

    if language == "zh":
        base = f"证据定位：{locator}。" if locator else ""
        if kind == "title":
            return "开场说明论文题目与作者信息，直接点出本次汇报要回答的核心问题，并概述证据来自哪些图、表或章节。不要逐字念标题。"
        if kind == "figure":
            tail = f"下一页过渡到「{clip_text(next_title, 40)}」。" if next_title else ""
            return base + f"围绕「{shown}」先说明图/表展示的对象、变量与单位，再指向支持本页主张的那一处变化或对比；不要把示意图当实验数据，也不要把图注之外的解释当成本文结论。若被追问样本、误差或实验条件，回到原文“{section or locator}”核对。{tail}"
        tail = f"讲完这一页后过渡到「{clip_text(next_title, 40)}」，说明它承接了本页的哪条证据。" if next_title else "结尾留出提问时间，只回答原文证据支持的范围。"
        if has(("method", "approach", "方法", "实验", "训练", "流程")):
            return base + f"围绕「{shown}」按输入—处理—输出的顺序讲清关键步骤与参数，只点出原文给出的模块/设置，不补充未报告的细节；回到 {locator or '原文'} 说明每个参数或对比条件对应的句子。{tail}"
        if has(("result", "discussion", "结果", "讨论", "评估")):
            return base + f"围绕「{shown}」先指出比较对象、指标与单位，再指向 {locator or '原文'} 中支持该数值或趋势的句子/图表；说明提升是相对哪个基线，遇到未报告的条件直接说明未验证。{tail}"
        if has(("limitation", "局限", "边界", "未来")):
            return base + f"围绕「{shown}」说明结论成立的数据范围、任务条件与未测试场景，强调这些是原文明确写出的边界而非泛泛而谈；被追问时回到 {locator or '原文'} 引用对应句子。{tail}"
        if has(("conclusion", "结论", "总结")):
            return base + f"围绕「{shown}」收束主线：重申问题、方法、最重要的定量结果与适用条件，不引入页面之外的新数据；回到 {locator or '原文'} 标明结论出处。{tail}"
        return base + f"围绕「{shown}」先给出一句结论，再回到原文 {locator or '相关段落'} 指出支撑该结论的具体句子，说明关键条件、比较对象或适用边界；不要把要点逐条念完，被追问时只补充原文有依据的细节。{tail}"
    base = f"Evidence: {locator}. " if locator else ""
    if kind == "title":
        return "Open with the paper title, authors, and the single question this talk answers. Preview which figures, tables, or sections carry the evidence. Do not read the title verbatim."
    if kind == "figure":
        tail = f" Transition to the next slide: {clip_text(next_title, 50)}." if next_title else ""
        return base + f"Frame '{shown}' by naming what the figure/table shows and its units, then point to the specific pattern or comparison supporting the claim. Do not present schematics as data or extend the caption beyond what the paper states. Refer back to '{section or locator}' for sample size or conditions if asked.{tail}"
    tail = f" Transition to {clip_text(next_title, 50)} and state which evidence it continues." if next_title else " Close by stating the scope supported by the paper."
    if has(("method", "approach", "experimental", "training")):
        return base + f"Frame '{shown}' as an input-process-output summary: name only the modules and settings the paper reports, and point to {locator or 'the source'} for each parameter or comparison condition. Avoid adding implementation details not stated in the paper.{tail}"
    if has(("result", "discussion", "evaluation")):
        return base + f"Frame '{shown}' by naming the comparison group, metric, and unit, then point to {locator or 'the source'} for the sentence/visual supporting the reported value or trend; state explicitly which baseline the gain is relative to.{tail}"
    if has(("limitation", "scope", "future")):
        return base + f"Frame '{shown}' by stating the reported data range, task conditions, and untested settings; make clear these boundaries are stated in the paper and return to {locator or 'the source'} if asked for the exact wording.{tail}"
    if has(("conclusion", "summary")):
        return base + f"Frame '{shown}' as the closing takeaway: restate the problem, method, key quantitative result, and scope without introducing new numbers; cite {locator or 'the source'} for the concluding statement.{tail}"
    return base + f"Frame '{shown}' with a one-sentence takeaway, then point to {locator or 'the source'} for the specific sentence or visual that supports it. Clarify the key condition or comparison without reading the bullets verbatim; stay within the reported scope if asked for detail.{tail}"


def draft_plan(work_dir):
    work_dir = Path(work_dir)
    case_info = read_json(work_dir / "case_info.json", {}) or {}
    paper_combined = read_json(work_dir / "paper.json", {}) or {}
    paper = paper_combined.get("primary") or {}
    if not paper or paper.get("status") == "failed":
        return None, [{"severity": "error", "code": "no_extracted_paper", "message": "paper.json missing or extraction failed"}]
    constraints = case_info.get("constraints", {})
    language = constraints.get("language") or "zh"
    bullet_limit = 72 if language == "zh" else 125
    title_limit = 48 if language == "zh" else 110
    label = TITLES.get(language, TITLES["en"])
    target, mode, min_allowed, max_allowed = target_slide_count(constraints, paper)
    paper_name = paper.get("name", "paper.pdf")
    meta = paper.get("metadata", {})
    quotes = paper.get("quotes", [])
    captions = paper.get("captions", [])
    sections = paper.get("sections", [])
    quotes_by_id = {q["id"]: q for q in quotes}
    issues = []

    deck_title = norm_ws(meta.get("title") or case_info.get("case_id") or "Academic presentation")
    subtitle_parts = []
    if meta.get("authors_guess"):
        subtitle_parts.append(clip_text(meta["authors_guess"], 140))
    if meta.get("year_guess") and str(meta["year_guess"]) not in (meta.get("authors_guess") or ""):
        subtitle_parts.append(str(meta["year_guess"]))
    if not subtitle_parts:
        subtitle_parts.append(paper_name)
    subtitle = " · ".join(subtitle_parts)

    slides = []
    # 1. Title slide.
    slides.append({
        "id": "s1", "kind": "title", "role": "title", "title": clip_text(deck_title, 180), "subtitle": subtitle,
        "claim": clip_text(deck_title, 180), "bullets": [],
        "visual": {"type": "none"}, "notes": note_for("title", f"p.1", deck_title, "", language),
        "evidence": [{"source": paper_name, "page": 1, "section": "Title/Front matter", "locator": "p.1", "quote": clip_text(deck_title, 300), "quote_id": "title"}],
        "status": "supported",
    })

    # Helper to pick section-focused quotes (body only; never front-matter metadata).
    title_norm = norm_for_match(meta.get("title") or "")
    authors_norm = norm_for_match(meta.get("authors_guess") or "")

    def is_body_quote(q):
        if q.get("kind") != "body" or len(q.get("text", "")) < 20:
            return False
        t = norm_for_match(q.get("text", ""))
        if title_norm and (t == title_norm or (len(t) < len(title_norm) * 1.2 and t in title_norm)):
            return False
        if authors_norm and len(t) >= 12 and t in authors_norm:
            return False
        if q.get("section") in ("Front Matter", "Title/Front matter", ""):
            # If the paper has no detected section headings (e.g., OCR-only or letter-style),
            # allow substantive front-matter sentences but reject journal/DOI boilerplate.
            if re.search(r"(doi|arxiv|www\.|https?://|journal|copyright|©|received|accepted|volume\s+\d)", t, re.I):
                return False
            if len(q.get("text", "")) < 35:
                return False
        return True

    body_quotes = [q for q in quotes if is_body_quote(q)]
    abstract_q = [q for q in body_quotes if re.search(r"abstract|摘要", q.get("section", ""), re.I) and len(q.get("text", "")) >= 25]
    intro_q = [q for q in body_quotes if re.search(r"introduction|background|引言|背景|绪论", q.get("section", ""), re.I) and len(q.get("text", "")) >= 25]
    method_q = [q for q in body_quotes if re.search(r"method|methodology|materials|experimental|approach|方法|实验", q.get("section", ""), re.I) and len(q.get("text", "")) >= 25]
    result_q = [q for q in body_quotes if re.search(r"result|discussion|结果|讨论", q.get("section", ""), re.I) and len(q.get("text", "")) >= 25]
    conclusion_q = [q for q in body_quotes if re.search(r"conclusion|summary|结论|总结", q.get("section", ""), re.I) and len(q.get("text", "")) >= 25]
    limit_q = [q for q in body_quotes if q.get("limit_cue") and len(q.get("text", "")) >= 20]
    goal_pool = abstract_q + intro_q[:6] + body_quotes[:10]
    goal_q = [q for q in goal_pool if CLAIM_CUES.search(q.get("text", ""))] or (abstract_q[:1] or intro_q[:1] or body_quotes[:1])

    def add_content_slide(sid, kind, title, bullets, evqs, extra_notes="", role=None):
        clean_bullets = []
        for b in bullets[:4]:
            txt = shorten(b, bullet_limit)
            if txt and all(norm_for_match(txt) != norm_for_match(x) for x in clean_bullets):
                clean_bullets.append(txt)
        evs = [q_evidence(q, paper_name) for q in evqs[:4]]
        if not evs:
            if slides and slides[-1].get("evidence"):
                evs = [slides[-1]["evidence"][0]]
            else:
                evs = [{"source": paper_name, "page": 1, "locator": "p.1", "quote": "", "note": "source front matter"}]
        loc = evs[0]["locator"] if evs else "paper"
        clean_title = clip_text(title, title_limit)
        if any(s.get("title") == clean_title for s in slides):
            n = 2
            while True:
                suffix = f" ({n})" if language == "en" else f"（{n}）"
                cand = clip_text(clean_title, max(12, title_limit - len(suffix))) + suffix
                if all(s.get("title") != cand for s in slides):
                    clean_title = cand
                    break
                n += 1
        slides.append({
            "id": sid, "kind": kind, "role": role or kind, "title": clean_title, "claim": clip_text(bullets[0] if bullets else title, 160),
            "bullets": clean_bullets, "visual": {"type": "none"},
            "notes": "", "notes_extra": extra_notes,
            "evidence": evs, "status": "supported",
        })

    extra_uncertainties = []
    if paper.get("ocr_used"):
        extra_uncertainties.append(
            "PDF 文本来自 OCR，数值、单位与符号需对照原始页面图像核验。" if language == "zh" else
            "Text was obtained via OCR; numeric values, units and symbols should be verified against the original page images."
        )

    def finish(slides):
        slides = fit_slide_count(slides, target, mode, max_allowed)
        for i, sl in enumerate(slides):
            next_title = slides[i + 1]["title"] if i + 1 < len(slides) else ""
            loc = sl["evidence"][0].get("locator", "") if sl.get("evidence") else ""
            if not sl.get("notes"):
                sl["notes"] = note_for(sl.get("kind", "bullets"), loc, sl.get("claim", ""), next_title, language, sl["evidence"][0].get("section", "") if sl.get("evidence") else "", sl.get("title", ""))
            sl.pop("notes_extra", None)
            sl["id"] = f"s{i+1}"
        plan = {
            "schema": "paper-to-slides-plan/v1",
            "case_id": case_info.get("case_id", "case"),
            "language": language,
            "deck_title": deck_title,
            "subtitle": subtitle,
            "constraints": {"slide_count": constraints.get("slide_count"), "slide_count_mode": constraints.get("slide_count_mode"), "target_slide_count": len(slides), "duration_minutes": constraints.get("duration_minutes"), "audience": constraints.get("audience")},
            "storyline": {},
            "draft_note": "Extractive scaffold generated from actual paper text. Review/condense bullets, translate if needed, and verify every number/unit against evidence before delivery.",
            "slides": slides,
            "uncertainties": ([u for u in (["幻灯片页数未在题目中明确，按默认节奏选取。" if mode == "default" else ""] + extra_uncertainties) if u] if language == "zh" else [u for u in (["Slide count not specified; chosen from duration/default." if mode == "default" else ""] + extra_uncertainties) if u]),
            "change_log": ["Draft plan generated automatically from extraction (" + str(paper.get("name", "")) + ")."],
            "source_paper": paper_name,
        }
        def _story_pick(pool):
            for q in pool or []:
                txt = q.get("text", "")
                if txt and len(txt) >= 20:
                    return clip_text(shorten(txt, 180), 180)
            return ""
        result_num = [q for q in result_q if q.get("has_number")] or [q for q in body_quotes if q.get("has_number")]
        plan["storyline"] = {
            "problem": _story_pick(intro_q[:3]) or _story_pick(goal_q) or _story_pick(abstract_q[:1]),
            "method": _story_pick(method_q) or _story_pick(abstract_q[1:2]),
            "main_result": _story_pick(result_num),
            "limitation": _story_pick(limit_q),
            "takeaway": _story_pick(conclusion_q) or _story_pick(abstract_q[-1:]),
        }
        if any(s.get("status") == "uncertain" for s in slides):
            plan["uncertainties"].append("部分页面缺少明确原文局限性/边界句，已标注 uncertain，需人工核对。" if language == "zh" else "Some slides lack explicit limitation statements in the source and are marked uncertain.")
        return plan, issues

    if not body_quotes:
        # No extractable body text (e.g., scanned PDF without OCR). Produce an honest
        # limited deck: no invented scientific claims, explicit limitation slide, and
        # original page images when available.
        if language == "zh":
            lim_title = "文本提取受限"
            lim_bullets = [
                "自动抽取未获得可用的论文正文：PDF 可能为扫描件且当前环境未提供可用 OCR。",
                "本版本不生成未经原文支持的科学结论；请查看原始页面图像或提供可提取文本/OCR 后重跑。",
            ]
            lim_claim = "无法从 PDF 文本层提取论文内容，未生成未经核实的科学主张。"
        else:
            lim_title = "Text extraction limitation"
            lim_bullets = [
                "No usable body text could be extracted: the PDF appears scanned or image-only and OCR was unavailable or returned little text.",
                "No scientific claims are generated without source text; inspect the original page images or rerun with OCR/text-layer input.",
            ]
            lim_claim = "The PDF text layer was not extractable, so no unverified scientific claims were generated."
        slides.append({
            "id": f"s{len(slides)+1}", "kind": "bullets", "title": lim_title, "claim": lim_claim,
            "bullets": lim_bullets, "visual": {"type": "none"}, "notes": "",
            "evidence": [{"source": paper_name, "page": 1, "locator": "p.1", "quote": "", "note": "source PDF page 1 (text layer unavailable)"}],
            "status": "uncertain",
        })
        extra_uncertainties.append(lim_claim)
        page_imgs = paper.get("page_images", []) or []
        for im in page_imgs:
            if len(slides) >= target:
                break
            pg = im.get("page", 1)
            img_path = im.get("path")
            if not img_path:
                continue
            cap_txt = ("Original scanned page %d (image only; no extracted text)" % pg) if language == "en" else ("原始扫描页 %d（仅图像，未提取文本）" % pg)
            slides.append({
                "id": f"s{len(slides)+1}", "kind": "figure",
                "title": ("Source page %d (image only)" % pg) if language == "en" else ("原始页面 %d（仅图像）" % pg),
                "claim": "Source page image shown without generated scientific interpretation.",
                "bullets": [cap_txt], "visual": {"type": "image", "path": img_path, "caption": cap_txt, "page": pg},
                "notes": "", "evidence": [{"source": paper_name, "page": pg, "locator": f"p.{pg}", "quote": "", "note": "original page image; no text layer"}],
                "status": "uncertain",
            })
        return finish(slides)

    # 2. Research question.
    q_bullets = [q["text"] for q in goal_q[:2]]
    if abstract_q:
        q_bullets += [q["text"] for q in abstract_q[1:3]]
    q_title = claim_title(q_bullets[0] if q_bullets else "", language, label["question"], title_limit)
    add_content_slide("s2", "bullets", q_title, q_bullets[:3], goal_q[:2] or abstract_q[:1], role="question")

    # 3. Method.
    if method_q:
        m_sel = method_q[:3]
    else:
        m_sel = [q for q in abstract_q[:4] if re.search(r"method|approach|we |本文|采用|通过|方法", q.get("text", ""), re.I)][:3] or abstract_q[1:3]
    if m_sel:
        m_title = claim_title(m_sel[0]["text"], language, label["method"], title_limit)
        add_content_slide("s3", "bullets", m_title, [q["text"] for q in m_sel[:3]], m_sel[:2], role="method")

    # 4. Results figure/table slides (prefer captions with images/rows, from result-like pages).
    result_caps = [c for c in captions if c.get("image") or c.get("table_rows")]
    if not result_caps:
        result_caps = captions[:]
    # prefer captions associated with result/discussion sections/pages
    result_pages = {q.get("page") for q in result_q}
    result_caps = sorted(result_caps, key=lambda c: (0 if c.get("page") in result_pages else 1, c.get("page", 1)))
    n_results = 2 if target <= 6 else (3 if target <= 9 else 4)
    n_results = max(1, min(n_results, len(result_caps))) if result_caps else 0
    for ri, cap in enumerate(result_caps[:n_results]):
        label_txt = norm_ws(cap.get("label", ""))
        cap_body = cap.get("caption", "")
        # Remove the leading label ("Fig. 1." / "图 1") before sentence splitting.
        if label_txt:
            cap_body = re.sub(r"^\s*" + re.escape(label_txt) + r"\s*[.:：\-—]?\s*", "", cap_body)
        cap_sents = split_sentences(cap_body)
        cap_short = shorten(cap_sents[0] if cap_sents else cap_body, 72)
        is_schematic = cap.get("figure_type") == "schematic"
        sep = "：" if language == "zh" else ": "
        title = f"{label_txt}{sep}{cap_short}" if label_txt else cap_short
        if is_schematic:
            # Do not pair a schematic/illustration caption with numeric result
            # sentences on the same page; use caption text and non-numeric context.
            page_q = [q for q in body_quotes if q.get("page") == cap.get("page") and not q.get("has_number") and len(q.get("text", "")) >= 25][:2]
        else:
            # Choose numeric sentences on same page or in results section (exclude captions).
            page_q = [q for q in result_q if q.get("page") == cap.get("page") and q.get("has_number")][:2]
            if not page_q:
                page_q = [q for q in body_quotes if q.get("page") == cap.get("page") and q.get("has_number")][:2]
            if not page_q:
                page_q = [q for q in result_q if q.get("has_number")][ri:ri+2]
            if not page_q:
                page_q = [q for q in body_quotes if q.get("page") == cap.get("page") and q.get("claim_cue")][:2]
        bullet_texts = []
        for q in page_q:
            t = shorten(q["text"], bullet_limit)
            if all(norm_for_match(t) != norm_for_match(b) for b in bullet_texts):
                bullet_texts.append(t)
        if is_schematic:
            bullet_texts = []
            for s in cap_sents[:2]:
                t = shorten(s, bullet_limit)
                if t and all(norm_for_match(t) != norm_for_match(b) for b in bullet_texts):
                    bullet_texts.append(t)
            banner = "示意图/流程图，仅用于说明结构或流程，不作为实验数据。" if language == "zh" else "Schematic/illustration only; not experimental data."
            if all(norm_for_match(banner) != norm_for_match(b) for b in bullet_texts):
                bullet_texts.append(banner)
            bullet_texts = bullet_texts[:3]
        if not bullet_texts and cap_short:
            bullet_texts.append(shorten(cap_short, bullet_limit))
        evs = [cap_evidence(cap, paper_name)] + [q_evidence(q, paper_name) for q in page_q[:2]]
        slides.append({
            "id": f"s{len(slides)+1}", "kind": "figure" if cap.get("kind") == "figure" else "table", "role": "results",
            "title": clip_text(title, title_limit), "claim": clip_text(cap.get("caption", title), 160),
            "bullets": bullet_texts[:3],
            "visual": {"type": "figure" if cap.get("kind") == "figure" else "table", "figure_id": cap.get("id"), "caption": cap.get("caption", ""), "page": cap.get("page"), "figure_type": cap.get("figure_type"), "is_quantitative": cap.get("is_quantitative")},
            "notes": "", "evidence": evs, "status": "supported",
        })

    # If no captions at all, add one key-results bullet slide from numeric sentences.
    if n_results == 0:
        numq = [q for q in result_q if q.get("has_number")][:3] or [q for q in quotes if q.get("has_number")][:3]
        if numq:
            r_title = claim_title(numq[0]["text"], language, label["results"], title_limit)
            add_content_slide(f"s{len(slides)+1}", "bullets", r_title, [q["text"] for q in numq], numq[:2], role="results")

    # 5. Limitations.
    if limit_q:
        lim_sel = limit_q[:2]
        l_title = claim_title(lim_sel[0]["text"], language, label["limitations"], title_limit)
        add_content_slide(f"s{len(slides)+1}", "bullets", l_title, [q["text"] for q in lim_sel], lim_sel, role="limitations")
    else:
        disc_q = [q for q in quotes if re.search(r"discussion|conclusion|讨论|结论", q.get("section", ""), re.I) and len(q.get("text", "")) >= 30][-2:]
        lim_slide = {
            "id": f"s{len(slides)+1}", "kind": "bullets", "role": "limitations", "title": label["limitations"],
            "claim": "本文结论的适用边界（未在原文中找到明确局限性陈述）" if language == "zh" else "Scope of the reported claims (no explicit limitation sentence detected)",
            "bullets": [
                ("仅在原文报告的数据、条件与任务范围内成立；不把相关性表述为因果。" if language == "zh" else "Claims hold within the reported data, conditions, and tasks; do not turn correlation into causation."),
                ("原文未明确列出的泛化边界需要标注为未验证，而非补造。" if language == "zh" else "Generalization boundaries not stated in the paper are marked unverified rather than invented."),
            ],
            "visual": {"type": "none"},
            "notes": "", "evidence": [q_evidence(q, paper_name) for q in (disc_q or quotes[-1:])],
            "status": "uncertain",
        }
        slides.append(lim_slide)

    # 6. Conclusion.
    c_sel = conclusion_q[:3] if conclusion_q else (abstract_q[-2:] if len(abstract_q) >= 2 else body_quotes[-2:])
    if len(c_sel) < 2 and abstract_q and abstract_q[-1]["id"] not in {q["id"] for q in c_sel}:
        c_sel += abstract_q[-1:]
    if len(c_sel) < 1:
        c_sel = body_quotes[-1:] or quotes[-1:]
    c_title = claim_title(c_sel[0]["text"], language, label["conclusion"], title_limit)
    add_content_slide(f"s{len(slides)+1}", "conclusion", c_title, [q["text"] for q in c_sel[:3]], c_sel[:2], role="conclusion")

    # 6b. If more slides are required (exact/large target), expand with substantive
    # continuation slides from unused quotes before falling back to backup padding.
    used_ids = {e.get("quote_id") for s in slides for e in (s.get("evidence") or []) if e.get("quote_id")}
    used_bullets = {norm_for_match(b) for s in slides for b in (s.get("bullets") or [])}

    def next_unused(pool):
        out = []
        for q in pool:
            if q.get("id") in used_ids:
                continue
            txt = q.get("text", "")
            if len(txt) < 25 or norm_for_match(txt) in used_bullets or norm_for_match(shorten(txt, bullet_limit)) in used_bullets:
                continue
            out.append(q)
        return out

    discussion_q = [q for q in body_quotes if re.search(r"discussion|conclusion|讨论|结论", q.get("section", ""), re.I)]
    continuation = [
        ("results", label["results"] + (" (cont.)" if language == "en" else "（补充）"), result_q + abstract_q),
        ("method", label["method"] + (" details" if language == "en" else "细节"), method_q),
        ("background", "Background" if language == "en" else "研究背景", intro_q + goal_pool),
        ("discussion", "Discussion and scope" if language == "en" else "讨论与适用边界", discussion_q),
        ("conclusion", label["conclusion"] + (" (cont.)" if language == "en" else "（补充）"), conclusion_q + abstract_q),
    ]

    def insertion_index(kind):
        if kind == "background":
            return min(2, len(slides))
        if kind == "method":
            for i, s in enumerate(slides):
                if s.get("role") == "method":
                    return i + 1
            return min(3, len(slides))
        if kind == "results":
            for i, s in enumerate(slides):
                if s.get("role") == "limitations":
                    return i
            for i, s in enumerate(slides):
                if s.get("kind") == "conclusion":
                    return i
            return len(slides)
        if kind == "discussion":
            for i, s in enumerate(slides):
                if s.get("kind") == "conclusion":
                    return i
            return len(slides)
        return len(slides)

    while len(slides) < target:
        added = False
        for kind, title, pool in continuation:
            cands = next_unused(pool)[:2]
            if not cands:
                continue
            btexts = []
            for q in cands:
                t = shorten(q["text"], bullet_limit)
                if norm_for_match(t) in used_bullets:
                    continue
                if all(norm_for_match(t) != norm_for_match(x) for x in btexts):
                    btexts.append(t)
            if not btexts:
                continue
            uniq_title = clip_text(title, title_limit)
            n = 1
            while any(s.get("title") == uniq_title for s in slides):
                n += 1
                suffix = f" ({n})" if language == "en" else f"（{n}）"
                uniq_title = clip_text(title, max(12, title_limit - len(suffix))) + suffix
            new_slide = {
                "id": f"s{len(slides)+1}", "kind": "bullets", "role": kind, "title": uniq_title,
                "claim": clip_text(btexts[0], 160), "bullets": btexts, "visual": {"type": "none"},
                "notes": "", "evidence": [q_evidence(q, paper_name) for q in cands], "status": "supported",
            }
            slides.insert(max(1, min(insertion_index(kind), len(slides))), new_slide)
            for q in cands:
                used_ids.add(q.get("id"))
            for b in btexts:
                used_bullets.add(norm_for_match(b))
            added = True
            break
        if not added:
            break

    # 7. Source/evidence backup slide if room.
    if len(slides) < target:
        used_caps = result_caps[:n_results]
        labels_used = ", ".join(str(c.get("label", c.get("id", ""))) for c in used_caps)
        if language == "zh":
            b1 = "主文献：{0}（{1} 页）".format(paper_name, paper.get("pages", "?"))
            b2 = ("证据图/表：" + labels_used) if used_caps else "正文与摘要句子"
            b3 = "详细逐页证据映射见 result.json 的 evidence_map 与 notes。"
        else:
            b1 = f"Primary source: {paper_name} ({paper.get('pages', '?')} pages)"
            b2 = ("Figures/tables used: " + labels_used) if used_caps else "Body and abstract sentences"
            b3 = "See evidence_map and slide notes in result.json for per-slide locators."
        src_bullets = [b1, b2, b3]
        slides.append({
            "id": f"s{len(slides)+1}", "kind": "bullets", "title": label["backup"], "claim": src_bullets[0],
            "bullets": src_bullets, "visual": {"type": "none"}, "notes": "",
            "evidence": [{"source": paper_name, "page": 1, "locator": "p.1", "quote": clip_text(deck_title, 200), "quote_id": "title"}],
            "status": "supported",
        })

    return finish(slides)


def fit_slide_count(slides, target, mode, max_allowed):
    slides = slides[:]
    # Protect title (0) and last conclusion if possible.
    def drop_candidate():
        for i in range(len(slides) - 1, 0, -1):
            kind = slides[i].get("kind")
            if kind in ("conclusion", "title"):
                continue
            # Prefer dropping backup/source, then extra bullet slides, then figure slides.
            if slides[i].get("title", "") in (TITLES["zh"]["backup"], TITLES["en"]["backup"]):
                return i
        for i in range(len(slides) - 1, 0, -1):
            if slides[i].get("kind") not in ("conclusion", "title") and slides[i].get("kind") != "figure":
                return i
        for i in range(len(slides) - 2, 0, -1):
            if slides[i].get("kind") != "conclusion":
                return i
        return None

    if mode == "exact":
        while len(slides) > target:
            i = drop_candidate()
            if i is None:
                break
            slides.pop(i)
    elif len(slides) > max_allowed:
        while len(slides) > max_allowed:
            i = drop_candidate()
            if i is None:
                break
            slides.pop(i)
    # Pad if exact target not reached: duplicate last evidence into backup slides (marked backup).
    while len(slides) < target and len(slides) < max_allowed:
        base = slides[-1] if slides else None
        if not base:
            break
        backup = {
            "id": "sx", "kind": "bullets", "title": f"{base.get('title', '')} (backup)"[:110],
            "claim": "补充证据与问答备用页", "bullets": (base.get("bullets") or [base.get("claim", "")])[:3],
            "visual": {"type": "none"}, "notes": "备用页：仅在问答或补充说明时展开；正常汇报可按既定顺序跳过，若被追问证据定位再翻到本页核对原始出处。",
            "evidence": base.get("evidence", []), "status": "uncertain",
        }
        slides.append(backup)
    return slides


def normalize_plan(plan, paper_combined, case_info, fix_count=False):
    issues = []
    if not isinstance(plan, dict):
        return plan, [{"severity": "error", "code": "plan_not_object", "message": "plan.json must be a JSON object"}]
    paper = (paper_combined or {}).get("primary") or {}
    caps = paper.get("captions", [])
    cap_by_id = {c.get("id"): c for c in caps}
    cap_by_label = {norm_for_match(c.get("label", "")): c for c in caps}
    cap_by_key = {re.sub(r"[^a-z0-9]", "", str(c.get("label", "")).lower()): c for c in caps}
    constraints = case_info.get("constraints", {})

    plan.setdefault("schema", "paper-to-slides-plan/v1")
    plan.setdefault("case_id", case_info.get("case_id", "case"))
    plan.setdefault("language", constraints.get("language") or "zh")
    plan.setdefault("constraints", {"slide_count": constraints.get("slide_count"), "slide_count_mode": constraints.get("slide_count_mode")})
    if not plan.get("deck_title"):
        plan["deck_title"] = (paper.get("metadata", {}) or {}).get("title") or plan.get("case_id", "Academic presentation")
    slides = plan.get("slides") or plan.get("outline") or []
    if isinstance(slides, dict):
        slides = list(slides.values())
    norm_slides = []
    for i, raw in enumerate(slides):
        if not isinstance(raw, dict):
            raw = {"title": str(raw), "bullets": []}
        sl = dict(raw)
        # Aliases.
        if not sl.get("title") and sl.get("heading"):
            sl["title"] = sl["heading"]
        if not sl.get("claim"):
            sl["claim"] = sl.get("takeaway") or sl.get("message") or sl.get("title", "")
        if "bullets" not in sl:
            sl["bullets"] = sl.get("points") or sl.get("content") or sl.get("body") or []
        if isinstance(sl.get("bullets"), str):
            sl["bullets"] = [x.strip() for x in re.split(r"[\n;；]+", sl["bullets"]) if x.strip()]
        new_bullets = []
        for b in sl.get("bullets", []) or []:
            txt, lvl = bullet_text(b)
            if txt:
                nb = {"text": txt, "level": lvl}
                new_bullets.append(nb if lvl else txt)
        sl["bullets"] = new_bullets
        notes = sl.get("notes") or sl.get("speaker_notes") or sl.get("narration") or sl.get("note") or ""
        sl["notes"] = norm_ws(notes) if isinstance(notes, str) else " ".join(str(x) for x in notes)
        ev = sl.get("evidence") or sl.get("sources") or sl.get("citations") or []
        if isinstance(ev, dict):
            ev = [ev]
        if isinstance(ev, str):
            ev = [{"locator": ev}]
        sl["evidence"] = [e for e in ev if isinstance(e, dict)]
        vis = sl.get("visual") or sl.get("figure") or sl.get("image") or {"type": "none"}
        if isinstance(vis, str):
            vis = {"type": "figure", "figure_id": vis}
        if not isinstance(vis, dict):
            vis = {"type": "none"}
        vis.setdefault("type", "none")
        # Resolve figure by id/label/title.
        fid = vis.get("figure_id") or vis.get("id") or vis.get("label") or vis.get("figure")
        if fid is None and (vis.get("path") or vis.get("rows")):
            pass
        elif fid:
            cap = cap_by_id.get(fid) or cap_by_label.get(norm_for_match(fid)) or cap_by_key.get(re.sub(r"[^a-z0-9]", "", str(fid).lower()))
            if cap:
                vis["figure_id"] = cap.get("id")
                vis.setdefault("caption", cap.get("caption", ""))
                vis.setdefault("page", cap.get("page"))
                if cap.get("image"):
                    vis["path"] = cap.get("image")
                if cap.get("table_rows"):
                    vis.setdefault("rows", cap.get("table_rows"))
                if vis.get("type") in ("none", "", None):
                    vis["type"] = cap.get("kind", "figure")
            else:
                issues.append({"severity": "warn", "code": "visual_figure_unresolved", "slide": i + 1, "message": f"figure_id '{fid}' not found in extracted captions"})
        # If kind says figure/table and visual missing figure_id, auto-pick the first available caption.
        if sl.get("kind") in ("figure", "table") and vis.get("type") in ("none", "", None):
            kind = sl["kind"]
            cap = next((c for c in caps if c.get("kind") == kind and (c.get("image") or c.get("table_rows") or kind == "table")), None)
            if cap:
                vis.update({"type": kind, "figure_id": cap.get("id"), "caption": cap.get("caption", ""), "page": cap.get("page"), "path": cap.get("image")})
                if cap.get("table_rows"):
                    vis.setdefault("rows", cap.get("table_rows"))
                if not any(e.get("figure_id") == cap.get("id") or e.get("figure") == cap.get("label") or e.get("table") == cap.get("label") for e in sl["evidence"]):
                    sl["evidence"].append(cap_evidence(cap, paper.get("name", "paper.pdf")))
                issues.append({"severity": "warn", "code": "visual_autofilled", "slide": i + 1, "message": f"attached figure {cap.get('id')} to {kind} slide"})
        sl["visual"] = vis
        sl.setdefault("kind", "figure" if vis.get("type") == "figure" else ("table" if vis.get("type") == "table" else "bullets"))
        sl.setdefault("status", "supported" if sl["evidence"] else "uncertain")
        sl["id"] = sl.get("id") or f"s{i+1}"
        norm_slides.append(sl)
    plan["slides"] = norm_slides
    plan.setdefault("uncertainties", [])
    plan.setdefault("change_log", [])

    # Count handling.
    n = constraints.get("slide_count")
    mode = constraints.get("slide_count_mode") or "unknown"
    target, tmode, min_allowed, max_allowed = target_slide_count(constraints, paper)
    if mode == "exact" and n and len(plan["slides"]) != int(n):
        if fix_count:
            plan["slides"] = fit_slide_count(plan["slides"], int(n), "exact", int(n))
            plan["change_log"].append(f"Slide count adjusted to exact constraint {n}.")
            for i, s in enumerate(plan["slides"]):
                s["id"] = s.get("id") or f"s{i+1}"
        else:
            issues.append({"severity": "error", "code": "slide_count_mismatch", "message": f"plan has {len(plan['slides'])} slides but exact constraint is {n}"})
    if mode == "max" and n and len(plan["slides"]) > int(n):
        if fix_count:
            plan["slides"] = fit_slide_count(plan["slides"], int(n), "max", int(n))
            plan["change_log"].append(f"Slides trimmed to max constraint {n}.")
        else:
            issues.append({"severity": "error", "code": "slide_count_exceeds_max", "message": f"plan has {len(plan['slides'])} slides but max constraint is {n}"})
    plan["constraints"]["target_slide_count"] = len(plan["slides"])
    return plan, issues


def check_plan(plan, paper_combined, case_info):
    issues = []
    paper = (paper_combined or {}).get("primary") or {}
    caps = paper.get("captions", [])
    captions_text = " ".join(c.get("caption", "") for c in caps)
    paper_text = " ".join(pt.get("text", "") for pt in paper.get("pages_text", []))
    paper_norm = norm_for_match(paper_text)
    quotes_norm = norm_for_match(" ".join(q.get("text", "") for q in paper.get("quotes", [])))
    slide_texts = []
    for i, sl in enumerate(plan.get("slides", [])):
        sn = i + 1
        title = norm_ws(sl.get("title", ""))
        bullets = [bullet_text(b)[0] for b in sl.get("bullets", [])]
        notes = norm_ws(sl.get("notes", ""))
        evidence = sl.get("evidence", [])
        slide_all = " ".join([title] + bullets)
        slide_texts.append(slide_all)
        if not title:
            issues.append({"severity": "error", "code": "missing_title", "slide": sn, "message": "slide has no title"})
        lang_check = plan.get("language") or "en"
        title_warn = 48 if lang_check == "zh" else 110
        bullet_warn = 75 if lang_check == "zh" else 135
        if len(title) > title_warn:
            issues.append({"severity": "warn", "code": "long_title", "slide": sn, "message": f"title length {len(title)} > {title_warn} chars"})
        if len(bullets) > 6:
            issues.append({"severity": "error", "code": "too_many_bullets", "slide": sn, "message": f"{len(bullets)} bullets > 6"})
        for b in bullets:
            if len(b) > bullet_warn:
                issues.append({"severity": "warn", "code": "long_bullet", "slide": sn, "message": f"bullet length {len(b)} > {bullet_warn} chars"})
        for txt in [title] + list(bullets):
            if not isinstance(txt, str) or len(txt.strip()) < 10:
                continue
            cjk = len(re.findall(r"[\u4e00-\u9fff]", txt))
            latin = len(re.findall(r"[A-Za-z]", txt))
            if lang_check == "zh" and cjk == 0 and latin >= 12:
                issues.append({"severity": "error", "code": "language_mismatch", "slide": sn, "message": "target language is zh but text looks English; translate/rewrite before delivery"})
            elif lang_check == "en" and cjk >= 6 and cjk > latin:
                issues.append({"severity": "error", "code": "language_mismatch", "slide": sn, "message": "target language is en but text looks Chinese; translate/rewrite before delivery"})
        if not evidence:
            issues.append({"severity": "error", "code": "missing_evidence", "slide": sn, "message": "slide has no evidence locator"})
        for e in evidence:
            pg = e.get("page")
            if pg is not None:
                try:
                    pg = int(pg)
                    if not (1 <= pg <= max(1, paper.get("pages", 1))):
                        issues.append({"severity": "error", "code": "page_out_of_range", "slide": sn, "message": f"evidence page {pg} outside 1..{paper.get('pages')}"})
                except Exception:
                    issues.append({"severity": "warn", "code": "page_not_int", "slide": sn, "message": f"evidence page '{pg}' is not an integer"})
            q = e.get("quote")
            if q and len(q) >= 18:
                qn = norm_for_match(q)
                if qn not in paper_norm and qn not in quotes_norm:
                    # Allow ellipsis-truncated quote.
                    head = re.split(r"…|\.\.\.", q)[0].strip()
                    if len(head) >= 18 and norm_for_match(head) not in paper_norm:
                        issues.append({"severity": "warn", "code": "quote_not_found", "slide": sn, "message": f"quote not found verbatim: {clip_text(q, 80)}"})
        if len(notes) < 25:
            issues.append({"severity": "error", "code": "notes_too_short", "slide": sn, "message": f"notes length {len(notes)} < 25; add substantive speaker notes"})
        else:
            # Notes should not simply repeat the slide text.
            st = norm_for_match(title + " " + " ".join(bullets))
            nt = norm_for_match(notes)
            if nt and st and (nt in st or st in nt) and len(st) > 30:
                issues.append({"severity": "warn", "code": "notes_repeat_slide", "slide": sn, "message": "notes nearly duplicate slide text"})
            else:
                # token overlap on Chinese bigrams / English words.
                def toks(s):
                    en = re.findall(r"[a-z0-9]+", s.lower())
                    zh = re.findall(r"[\u4e00-\u9fff]{2}", s)
                    return set(en + zh)
                a, b = toks(st), toks(nt)
                if a and b:
                    jac = len(a & b) / len(a | b)
                    if jac > 0.8:
                        issues.append({"severity": "warn", "code": "notes_high_overlap", "slide": sn, "message": f"notes/slide token overlap {jac:.2f} > 0.8"})
        # Figure / table reference consistency.
        refs = set()
        for m in re.finditer(r"(?:fig(?:ure)?\.?|图)\s*([S]?\d+[A-Za-z]?)", slide_all + " " + notes, re.I):
            refs.add("fig" + m.group(1).lower())
        for m in re.finditer(r"(?:table|tab\.?|表)\s*([S]?\d+[A-Za-z]?)", slide_all + " " + notes, re.I):
            refs.add("table" + m.group(1).lower())
        known_ids = {c.get("id", "").lower() for c in caps}
        known_keys = {re.sub(r"[^a-z0-9]", "", str(c.get("label", "")).lower()) for c in caps} | {re.sub(r"[^a-z0-9]", "", c.get("id", "").lower()) for c in caps}
        for r in refs:
            rk = re.sub(r"[^a-z0-9]", "", r)
            if caps and rk not in known_keys and r not in known_ids:
                issues.append({"severity": "error", "code": "figure_ref_not_found", "slide": sn, "message": f"referenced '{r}' not found in extracted figure/table captions ({sorted(known_ids)})"})
        # Numbers with units must exist in source text (ignore slide numbers / common structural counts).
        for m in NUMERIC_UNIT_RE.finditer(slide_all):
            num, unit = m.group(1), m.group(2)
            if unit.lower() in ("m", "s", "h", "g", "l", "a", "v", "w", "k") and len(num) <= 2 and num in {"1", "2", "3", "4", "5", "6", "7", "8", "9", "10"}:
                continue
            token = norm_for_match(num + unit)
            token_sp = norm_for_match(num + " " + unit)
            if token not in paper_norm and token_sp not in paper_norm:
                # Check numeric part alone for unit synonyms like 倍/fold.
                if norm_for_match(num) not in paper_norm:
                    issues.append({"severity": "warn", "code": "number_not_in_source", "slide": sn, "message": f"numeric token '{num} {unit}' not found in paper text; verify or remove"})
        # Visual check.
        vis = sl.get("visual", {})
        if vis.get("type") in ("figure", "table"):
            if vis.get("type") == "figure" and not vis.get("path") and not vis.get("figure_id"):
                issues.append({"severity": "warn", "code": "figure_without_image", "slide": sn, "message": "figure visual has neither path nor figure_id"})
            if vis.get("figure_id") and vis["figure_id"] not in {c.get("id") for c in caps}:
                issues.append({"severity": "warn", "code": "visual_figure_unknown", "slide": sn, "message": f"visual figure_id {vis['figure_id']} not in extraction"})
    # Check count.
    n = (case_info.get("constraints") or {}).get("slide_count")
    mode = (case_info.get("constraints") or {}).get("slide_count_mode") or "unknown"
    if n and mode == "exact" and len(plan.get("slides", [])) != int(n):
        issues.append({"severity": "error", "code": "slide_count_mismatch", "message": f"{len(plan.get('slides', []))} slides vs exact {n}"})
    if n and mode == "max" and len(plan.get("slides", [])) > int(n):
        issues.append({"severity": "error", "code": "slide_count_exceeds_max", "message": f"{len(plan.get('slides', []))} slides vs max {n}"})
    # Duplicate slide titles.
    seen = {}
    for i, sl in enumerate(plan.get("slides", [])):
        t = norm_for_match(sl.get("title", ""))
        if t and t in seen:
            issues.append({"severity": "warn", "code": "duplicate_title", "slide": i + 1, "message": f"same title as slide {seen[t]+1}"})
        seen.setdefault(t, i)
    return issues


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("mode", choices=["draft", "normalize", "check"])
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--plan", default=None)
    ap.add_argument("--fix-count", action="store_true")
    ap.add_argument("--no-fail", action="store_true")
    args = ap.parse_args()
    work_dir = Path(args.work)
    plan_path = Path(args.plan) if args.plan else work_dir / "plan.json"
    case_info = read_json(work_dir / "case_info.json", {}) or {}
    paper_combined = read_json(work_dir / "paper.json", {}) or {}

    if args.mode == "draft":
        plan, issues = draft_plan(work_dir)
        if plan is None:
            write_json(work_dir / "plan_issues.json", {"issues": issues})
            print("[plan] failed to draft:", issues)
            return 1
        plan, more = normalize_plan(plan, paper_combined, case_info, fix_count=True)
        issues += more
        write_json(plan_path, plan)
        write_json(work_dir / "plan_issues.json", {"issues": issues})
        print(f"[plan] drafted {len(plan['slides'])} slides -> {plan_path}")
    elif args.mode == "normalize":
        plan = read_json(plan_path, None)
        if plan is None:
            print(f"[plan] missing {plan_path}")
            return 1
        plan, issues = normalize_plan(plan, paper_combined, case_info, fix_count=args.fix_count)
        write_json(plan_path, plan)
        write_json(work_dir / "plan_issues.json", {"issues": issues})
        print(f"[plan] normalized {len(plan.get('slides', []))} slides -> {plan_path}")
    else:
        plan = read_json(plan_path, None)
        if plan is None:
            print(f"[plan] missing {plan_path}")
            return 1
        plan, more = normalize_plan(plan, paper_combined, case_info, fix_count=False)
        write_json(plan_path, plan)
        issues = more + check_plan(plan, paper_combined, case_info)
        write_json(work_dir / "plan_issues.json", {"issues": issues})
        errors = [x for x in issues if x.get("severity") == "error"]
        print(f"[plan] checked {len(plan.get('slides', []))} slides: {len(errors)} errors, {len(issues)-len(errors)} warnings")
        for x in issues[:30]:
            print(f"  [{x.get('severity')}] slide {x.get('slide', '-')}: {x.get('code')} - {x.get('message')}")
        if errors and not args.no_fail:
            return 1
    # Also write a human summary.
    plan = read_json(plan_path, {}) or {}
    lines = [f"# Slide plan summary ({plan.get('case_id')})", f"- title: {plan.get('deck_title')}", f"- language: {plan.get('language')}", f"- slides: {len(plan.get('slides', []))}", ""]
    target_lang = plan.get("language") or "en"
    def _wrong_language(txt):
        if not isinstance(txt, str) or len(txt.strip()) < 10:
            return False
        cjk = len(re.findall(r"[\u4e00-\u9fff]", txt))
        latin = len(re.findall(r"[A-Za-z]", txt))
        if target_lang == "zh":
            return cjk == 0 and latin >= 12
        if target_lang == "en":
            return cjk >= 6 and cjk > latin
        return False
    translation_todo = []
    for i, sl in enumerate(plan.get("slides", []), 1):
        fields = []
        if _wrong_language(sl.get("title", "")):
            fields.append("title")
        if _wrong_language(sl.get("claim", "")):
            fields.append("claim")
        if any(_wrong_language(b if isinstance(b, str) else b.get("text", "")) for b in (sl.get("bullets") or [])):
            fields.append("bullets")
        if _wrong_language(sl.get("notes", "")):
            fields.append("notes")
        if fields:
            translation_todo.append((i, fields, clip_text(sl.get("title", ""), 60)))
    if translation_todo:
        lines.append(f"## Translation todo (target language: {target_lang})")
        lines.append("The following slides still look like the source language. Rewrite title/claim/bullets/notes into the target language; keep evidence.quote in the original paper language so it remains verifiable.")
        for i, fields, ttl in translation_todo:
            lines.append(f"- slide {i}: translate {', '.join(fields)} — {ttl}")
        lines.append("")
    for i, sl in enumerate(plan.get("slides", []), 1):
        lines.append(f"{i}. **{sl.get('title')}** [{sl.get('kind')}]")
        lines.append(f"   - claim: {sl.get('claim')}")
        for b in sl.get("bullets", []) or []:
            lines.append(f"   - {bullet_text(b)[0]}")
        vis = sl.get("visual") or {}
        if vis.get("type") not in ("none", None, ""):
            lines.append(f"   - visual: {vis.get('type')} {vis.get('figure_id') or vis.get('path') or ''}")
        lines.append(f"   - evidence: {', '.join(str(e.get('locator') or e.get('page')) for e in sl.get('evidence', []))}")
        lines.append(f"   - notes: {clip_text(sl.get('notes', ''), 240)}")
        lines.append("")
    write_text(work_dir / "plan_summary.md", "\n".join(lines))
    return 0


if __name__ == "__main__":
    sys.exit(main())
