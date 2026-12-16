#!/usr/bin/env python3
"""Build an editable PPTX from plan.json, preserving the supplied template's
masters/layouts/theme and optionally adapting a starting deck.

Usage:
    python build_deck.py --work /app/work [--out /app/work/deck] [--pptx-name paper_to_slides.pptx]
"""
from __future__ import annotations

import argparse
import copy
import hashlib
import json
import math
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import (  # noqa: E402
    clip_text, ensure_dir, norm_ws, read_json, sha256_file, write_json, write_text,
)

EMU_PER_INCH = 914400.0


def import_pptx():
    try:
        import pptx  # type: ignore
        from pptx import Presentation  # type: ignore
        from pptx.util import Inches, Pt, Emu  # type: ignore
        from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER  # type: ignore
        from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE  # type: ignore
        from pptx.oxml.ns import qn  # type: ignore
        from pptx.dml.color import RGBColor  # type: ignore
        return {
            "pptx": pptx, "Presentation": Presentation, "Inches": Inches, "Pt": Pt, "Emu": Emu,
            "MSO_SHAPE_TYPE": MSO_SHAPE_TYPE, "PP_PLACEHOLDER": PP_PLACEHOLDER, "PP_ALIGN": PP_ALIGN,
            "MSO_ANCHOR": MSO_ANCHOR, "MSO_AUTO_SIZE": MSO_AUTO_SIZE, "qn": qn, "RGBColor": RGBColor,
        }
    except Exception as exc:
        raise RuntimeError("python-pptx is required to build PPTX files: " + str(exc))


def prefix_snapshot(path):
    """Return hashes of theme/master/layout XML and presentation metadata."""
    snap = {"path": str(path), "exists": bool(path and Path(path).exists()), "zip_entries": {}}
    if not path or not Path(path).exists():
        return snap
    try:
        with zipfile.ZipFile(path) as z:
            for name in z.namelist():
                if re.match(r"ppt/(theme/theme\d+\.xml|slideMasters/slideMaster\d+\.xml|slideLayouts/slideLayout\d+\.xml|presentation\.xml)$", name):
                    snap["zip_entries"][name] = hashlib.sha256(z.read(name)).hexdigest()
        snap["sha256"] = sha256_file(path)
    except Exception as exc:
        snap["error"] = str(exc)
    return snap


def theme_fonts(path):
    fonts = []
    if not path or not Path(path).exists():
        return fonts
    try:
        with zipfile.ZipFile(path) as z:
            for name in z.namelist():
                if re.match(r"ppt/theme/theme\d+\.xml$", name):
                    xml = z.read(name).decode("utf-8", "replace")
                    fonts += re.findall(r'<a:(?:latin|ea|cs)\s+typeface="([^"]*)"', xml)
        return sorted(set(f for f in fonts if f))
    except Exception:
        return fonts


def slide_size_inches(prs):
    return prs.slide_width / EMU_PER_INCH, prs.slide_height / EMU_PER_INCH


def delete_slide(prs, index):
    sldIdLst = prs.slides._sldIdLst
    slides = list(sldIdLst)
    if index < 0 or index >= len(slides):
        return False
    sldId = slides[index]
    rId = sldId.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
    try:
        prs.part.drop_rel(rId)
    except Exception:
        pass
    sldIdLst.remove(sldId)
    return True


def delete_all_slides(prs):
    while len(prs.slides) > 0:
        delete_slide(prs, 0)


def remove_shape(shape):
    el = shape._element
    parent = el.getparent()
    if parent is not None:
        parent.remove(el)


def ph_type_name(ph):
    try:
        return str(ph.placeholder_format.type).split(" ")[0].upper()
    except Exception:
        return ""


def ph_info(layout):
    out = []
    for ph in layout.placeholders:
        t = ph_type_name(ph)
        try:
            idx = ph.placeholder_format.idx
        except Exception:
            idx = -1
        try:
            area = (float(ph.width or 0) / EMU_PER_INCH) * (float(ph.height or 0) / EMU_PER_INCH)
        except Exception:
            area = 0.0
        out.append({"shape": ph, "type": t, "idx": idx, "name": ph.name.lower(),
                    "left": ph.left, "top": ph.top, "width": ph.width, "height": ph.height, "area": area})
    return out


def has_type(phs, types):
    return any(p["type"] in types for p in phs)


def choose_layout(prs, kind, visual_type, has_bullets):
    layouts = list(prs.slide_layouts)
    if not layouts:
        raise RuntimeError("presentation has no slide layouts")
    scored = []
    for i, layout in enumerate(layouts):
        phs = ph_info(layout)
        types = {p["type"] for p in phs}
        name = (layout.name or "").lower()
        score = 0.0
        n_content = sum(1 for p in phs if p["type"] in ("BODY", "OBJECT", "PICTURE"))
        body_phs = [p for p in phs if p["type"] in ("BODY", "OBJECT")]
        picture_phs = [p for p in phs if p["type"] == "PICTURE"]
        max_body_area = max((p["area"] for p in body_phs), default=0.0)
        total_body_area = sum(p["area"] for p in body_phs)
        n_body = len(body_phs)
        is_vertical = "vertical" in name or "竖排" in name
        if is_vertical:
            score -= 20
        if re.search(r"\b(blank|空白)\b", name):
            score -= 10
        # Layouts whose only text area is a tiny caption cannot hold real bullet content.
        if kind not in ("title", "section") and body_phs and max_body_area < 1.8:
            score -= 9
        if kind == "title":
            if "CENTER_TITLE" in types:
                score += 6
            if "SUBTITLE" in types:
                score += 4
            if re.search(r"title slide|title only|封面|标题幻灯片|首页", name):
                score += 5
            if "PICTURE" in types:
                score -= 2
            if "OBJECT" in types or "BODY" in types:
                score -= 2
        elif kind == "section":
            if "TITLE" in types or "CENTER_TITLE" in types:
                score += 2
            if re.search(r"section|章节|节标题|部分", name):
                score += 8
            if "BODY" in types:
                score += 1
            if "PICTURE" in types:
                score -= 2
        elif kind == "figure" and visual_type in ("figure", "image"):
            if "TITLE" in types:
                score += 2
            if "CENTER_TITLE" in types:
                score -= 3
            if has_bullets:
                # Figure + bullets: strongly prefer two real content areas (or a large picture plus large body).
                if n_body >= 2:
                    score += 10
                    if n_body > 2:
                        score -= 5
                elif "PICTURE" in types and max_body_area >= 2.5:
                    score += 7
                elif "PICTURE" in types and max_body_area >= 1.8:
                    score += 3
                if re.search(r"two content|两栏|两列|content with caption|带标题的内容", name):
                    score += 4
                if re.search(r"title and content|标题和内容", name):
                    score += 3
                if re.search(r"picture with caption|图片|图文|带标题的图片", name):
                    score -= 2
            else:
                if "PICTURE" in types:
                    score += 5
                if re.search(r"picture with caption|图片|图文|带标题的图片", name):
                    score += 6
                if re.search(r"title only|仅标题", name):
                    score += 2
        elif kind == "table":
            if "TITLE" in types:
                score += 2
            if re.search(r"title only|仅标题", name):
                score += 4
            if re.search(r"title and content|标题和内容", name):
                score += 2
            if "PICTURE" in types:
                score -= 2
            if "CENTER_TITLE" in types:
                score -= 3
        else:  # bullets / conclusion
            if "TITLE" in types and not "CENTER_TITLE" in types:
                score += 3
            if body_phs:
                score += 2 + min(4.0, max_body_area * 0.5)
            if n_body == 1:
                score += 2
            if re.search(r"title and content|标题和内容|正文", name):
                score += 5
            if re.search(r"two content|comparison|两栏|比较", name):
                score -= 1
            if "PICTURE" in types:
                score -= 1
            if "CENTER_TITLE" in types:
                score -= 3
        scored.append((score, -i, layout))
    scored.sort(key=lambda x: (x[0], x[1]), reverse=True)
    return scored[0][2]


def list_placeholder_shapes(slide):
    out = []
    for sh in slide.shapes:
        if sh.is_placeholder:
            out.append(sh)
    return out


def find_slide_ph(slide, types):
    for ph in slide.placeholders:
        if ph_type_name(ph) in types:
            return ph
    return None


def clear_text(shape):
    try:
        tf = shape.text_frame
        tf.clear()
        tf.word_wrap = True
    except Exception:
        pass


def set_text_items(shape, items, is_title=False):
    """Fill a text frame with paragraphs. items: str or dict(text, level)."""
    if isinstance(items, str):
        items = [items]
    items = [x for x in (items or []) if x is not None and (str(x) if not isinstance(x, dict) else x.get("text", "")).strip()]
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    try:
        tf.auto_size = None
    except Exception:
        pass
    if not items:
        return
    first = True
    for item in items:
        if isinstance(item, dict):
            txt = str(item.get("text", ""))
            lvl = int(item.get("level", 0) or 0)
        else:
            txt = str(item)
            lvl = 0
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.text = txt
        try:
            p.level = min(max(lvl, 0), 8)
        except Exception:
            pass


def char_units(text):
    units = 0.0
    for ch in text:
        o = ord(ch)
        if ch == "\n":
            units += 5
        elif 0x4E00 <= o <= 0x9FFF or 0x3000 <= o <= 0x303F or 0xFF00 <= o <= 0xFFEF:
            units += 1.0
        elif ch.isspace():
            units += 0.28
        elif ch.isupper() or ch.isdigit():
            units += 0.58
        else:
            units += 0.48
    return units


def shape_width_height_in(shape):
    try:
        w = shape.width / EMU_PER_INCH
        h = shape.height / EMU_PER_INCH
        if w <= 0.1 or h <= 0.1:
            return 4.0, 1.0
        return w, h
    except Exception:
        return 4.0, 1.0


def effective_font_size(shape, default_size):
    # 1) explicit run/endPara properties in shape XML
    xml = shape._element.xml if hasattr(shape._element, "xml") else ""
    sizes = []
    for m in re.finditer(r'<a:(?:rPr|defRPr|endParaRPr)[^>]*\bsz="(\d+)"', xml):
        sizes.append(int(m.group(1)) / 100.0)
    if sizes:
        return max(6.0, sum(sizes) / len(sizes))
    # 2) layout placeholder with same idx
    try:
        if shape.is_placeholder:
            idx = shape.placeholder_format.idx
            layout = shape.part.slide.slide_layout
            for ph in layout.placeholders:
                if ph.placeholder_format.idx == idx:
                    lxml = ph._element.xml
                    for m in re.finditer(r'<a:(?:rPr|defRPr|endParaRPr)[^>]*\bsz="(\d+)"', lxml):
                        sizes.append(int(m.group(1)) / 100.0)
                    if sizes:
                        return max(6.0, sum(sizes) / len(sizes))
    except Exception:
        pass
    return float(default_size)


def estimate_text_overflow(shape, default_size):
    """Return (needed_pt_height, available_pt_height, font_size, n_lines)."""
    try:
        tf = shape.text_frame
    except Exception:
        return 0.0, 1.0, default_size, 0
    w_in, h_in = shape_width_height_in(shape)
    font = effective_font_size(shape, default_size)
    avail_w = max(10.0, w_in * 72.0 - 14.0)
    avail_h = max(10.0, h_in * 72.0 - 10.0)
    n_lines = 0
    paras = 0
    for p in tf.paragraphs:
        txt = p.text or ""
        if not txt.strip():
            continue
        paras += 1
        lvl = int(getattr(p, "level", 0) or 0)
        fs = font * (1.0 - 0.06 * min(lvl, 3))
        units = char_units(txt)
        cap = avail_w / max(6.0, fs)
        n_lines += max(1, math.ceil(units / max(1.0, cap)))
    spacing = 5.0 * max(0, paras - 1)
    needed = n_lines * font * 1.24 + spacing
    return needed, avail_h, font, n_lines


def set_all_font_sizes(shape, size_pt):
    try:
        for p in shape.text_frame.paragraphs:
            for r in p.runs:
                r.font.size = Pt(size_pt)
    except Exception:
        pass


Pt = None
Inches = None
Emu = None
PP_ALIGN = None
MSO_ANCHOR = None
MSO_AUTO_SIZE = None
qn = None
RGBColor = None
PP_PLACEHOLDER = None
MSO_SHAPE_TYPE = None


def _init_globals():
    global Pt, Inches, Emu, PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE, qn, RGBColor, PP_PLACEHOLDER, MSO_SHAPE_TYPE
    if Pt is not None:
        return
    mods = import_pptx()
    Pt = mods["Pt"]
    Inches = mods["Inches"]
    Emu = mods["Emu"]
    PP_ALIGN = mods["PP_ALIGN"]
    MSO_ANCHOR = mods["MSO_ANCHOR"]
    MSO_AUTO_SIZE = mods["MSO_AUTO_SIZE"]
    qn = mods["qn"]
    RGBColor = mods["RGBColor"]
    PP_PLACEHOLDER = mods["PP_PLACEHOLDER"]
    MSO_SHAPE_TYPE = mods["MSO_SHAPE_TYPE"]


try:
    _init_globals()
except Exception:
    pass


def auto_fit_shape(shape, default_size, floor_size, slide_idx, kind_tag, autofit_log):
    needed, avail, font, nlines = estimate_text_overflow(shape, default_size)
    if needed <= avail * 1.02 or nlines == 0:
        return True
    # Estimate shrink factor and apply once if needed.
    factor = max(0.5, min(0.96, (avail / needed) ** 0.65))
    target = max(floor_size, round(font * factor * 2) / 2)
    if target < font:
        set_all_font_sizes(shape, target)
        autofit_log.append({"slide": slide_idx, "shape": shape.name, "role": kind_tag, "from_pt": font, "to_pt": target, "reason": "estimated_overflow"})
        needed2, avail2, font2, _ = estimate_text_overflow(shape, target)
        return needed2 <= avail2 * 1.08
    return False


def add_textbox(slide, left_in, top_in, width_in, height_in, text, font_pt=14.0, bold=False, align=None, color=None):
    tb = slide.shapes.add_textbox(Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.clear()
    p = tf.paragraphs[0]
    p.text = text
    if align is not None:
        p.alignment = align
    for r in p.runs:
        r.font.size = Pt(font_pt)
        if bold:
            r.font.bold = True
        if color is not None:
            r.font.color.rgb = color
    return tb


def set_slide_number_field(text_frame, number):
    _init_globals()
    tf = text_frame
    tf.clear()
    p = tf.paragraphs[0]
    try:
        p.alignment = PP_ALIGN.RIGHT
    except Exception:
        pass
    fld = p._p.makeelement(qn("a:fld"), {"id": "{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}", "type": "slidenum"})
    rPr = fld.makeelement(qn("a:rPr"), {"lang": "en-US"})
    t = fld.makeelement(qn("a:t"), {})
    t.text = str(number)
    fld.append(rPr)
    fld.append(t)
    p._p.append(fld)
    # Add a fallback run is unnecessary; PowerPoint/LibreOffice update the field.


def layout_footer_text(layout):
    for ph in layout.placeholders:
        t = ph_type_name(ph)
        if t == "FOOTER":
            txt = norm_ws(getattr(ph, "text", "") or "")
            return txt, ph
    return "", None


def add_footer_and_number(slide, layout, slide_index, footer_override=None, language="zh", prs=None):
    _init_globals()
    if prs is None:
        prs = slide.part.presentation_part.presentation
    sw, sh = prs.slide_width / EMU_PER_INCH, prs.slide_height / EMU_PER_INCH
    # Footer.
    ftxt, fph = layout_footer_text(layout)
    if footer_override:
        ftxt = footer_override
    # If footer placeholder already exists on the slide (reused slide), fill it.
    existing_footer = find_slide_ph(slide, {"FOOTER"})
    if ftxt:
        if existing_footer is not None:
            clear_text(existing_footer)
            set_text_items(existing_footer, [ftxt])
        else:
            left, top, width, height = 0.45, sh - 0.42, max(2.0, sw - 2.4), 0.28
            if fph is not None:
                try:
                    left, top, width, height = fph.left / EMU_PER_INCH, fph.top / EMU_PER_INCH, fph.width / EMU_PER_INCH, max(0.22, fph.height / EMU_PER_INCH)
                    if width < 1.0 or top < sh * 0.7:
                        raise ValueError
                except Exception:
                    left, top, width, height = 0.45, sh - 0.42, max(2.0, sw - 2.4), 0.28
            tb = add_textbox(slide, left, top, width, height, ftxt, font_pt=9.5)
            tb.name = "Template Footer"
    # Slide number.
    existing_num = find_slide_ph(slide, {"SLIDE_NUMBER"})
    if existing_num is not None:
        try:
            set_slide_number_field(existing_num.text_frame, slide_index)
        except Exception:
            pass
    else:
        _, nph = layout_footer_text(layout)
        # Look up slide-number placeholder on layout.
        n_ph_layout = None
        for ph in layout.placeholders:
            if ph_type_name(ph) == "SLIDE_NUMBER":
                n_ph_layout = ph
                break
        if n_ph_layout is not None:
            try:
                left = n_ph_layout.left / EMU_PER_INCH
                top = n_ph_layout.top / EMU_PER_INCH
                width = max(0.35, n_ph_layout.width / EMU_PER_INCH)
                height = max(0.22, n_ph_layout.height / EMU_PER_INCH)
                if top < sh * 0.7 or left < sw * 0.5:
                    raise ValueError
            except Exception:
                left, top, width, height = sw - 1.0, sh - 0.42, 0.55, 0.28
        else:
            left, top, width, height = sw - 1.0, sh - 0.42, 0.55, 0.28
        tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
        tb.name = "Slide Number"
        try:
            set_slide_number_field(tb.text_frame, slide_index)
        except Exception:
            tb.text_frame.text = str(slide_index)


def fit_image_box(img_path, box_left, box_top, box_w, box_h):
    try:
        from PIL import Image  # type: ignore
        with Image.open(img_path) as im:
            iw, ih = im.size
    except Exception:
        iw, ih = 4, 3
    aspect = iw / max(1, ih)
    box_aspect = box_w / max(0.01, box_h)
    if aspect >= box_aspect:
        w = box_w
        h = w / aspect
    else:
        h = box_h
        w = h * aspect
    left = box_left + (box_w - w) / 2
    top = box_top + (box_h - h) / 2
    return left, top, w, h


def content_area_box(slide, prs, title_shape=None):
    sw, sh = slide_size_inches(prs)
    left, top, width, height = 0.55, 1.35, sw - 1.1, sh - 2.0
    if title_shape is not None:
        try:
            tbottom = (title_shape.top + title_shape.height) / EMU_PER_INCH
            if 0.5 <= tbottom < sh * 0.5:
                top = max(0.95, tbottom + 0.12)
        except Exception:
            pass
    if top >= sh - 0.8:
        top = 1.25
    return left, top, max(2.0, width), max(1.2, sh - top - 0.62)


def delete_empty_content_placeholders(slide, keep_title=True):
    for ph in list(slide.placeholders):
        t = ph_type_name(ph)
        if t in ("DATE", "FOOTER", "SLIDE_NUMBER", "HEADER"):
            continue
        if keep_title and t in ("TITLE", "CENTER_TITLE"):
            continue
        if t in ("PICTURE", "CHART", "TABLE", "MEDIA_CLIP", "ORG_CHART", "BITMAP"):
            remove_shape(ph)
            continue
        try:
            has_text = bool(norm_ws(ph.text_frame.text))
        except Exception:
            has_text = False
        if not has_text and t in ("BODY", "OBJECT", "SUBTITLE", "VERTICAL_BODY", "VERTICAL_OBJECT"):
            remove_shape(ph)


def fill_title_slide(slide, sl, prs, language, footer_override, autofit_log, slide_idx):
    title_shape = find_slide_ph(slide, {"CENTER_TITLE", "TITLE"})
    subtitle_shape = find_slide_ph(slide, {"SUBTITLE", "BODY", "OBJECT"})
    title_text = sl.get("title", "")
    subtitle_text = sl.get("subtitle") or ""
    if title_shape is not None:
        set_text_items(title_shape, [title_text])
        auto_fit_shape(title_shape, 32, 18, slide_idx, "title", autofit_log)
    else:
        sw, sh = slide_size_inches(prs)
        tb = add_textbox(slide, 0.7, 1.6, sw - 1.4, 1.3, title_text, font_pt=32, bold=True)
        title_shape = tb
    if subtitle_text:
        if subtitle_shape is not None:
            set_text_items(subtitle_shape, [subtitle_text])
            auto_fit_shape(subtitle_shape, 18, 11, slide_idx, "subtitle", autofit_log)
        else:
            sw, sh = slide_size_inches(prs)
            add_textbox(slide, 0.9, sh * 0.62, sw - 1.8, 0.8, subtitle_text, font_pt=18)
    # If bullets were supplied on title slide, put them in a body placeholder or omit.
    bullets = sl.get("bullets") or []
    if bullets:
        body_ph = find_slide_ph(slide, {"BODY", "OBJECT"})
        if body_ph is not None:
            set_text_items(body_ph, bullets)
            auto_fit_shape(body_ph, 16, 11, slide_idx, "body", autofit_log)
        else:
            sw, sh = slide_size_inches(prs)
            add_textbox(slide, 0.9, sh * 0.76, sw - 1.8, 0.7, " · ".join(str(b if not isinstance(b, dict) else b.get("text", "")) for b in bullets[:2]), font_pt=14)
    delete_empty_content_placeholders(slide, keep_title=True)


def fill_content_slide(slide, sl, prs, paper, language, footer_override, autofit_log, slide_idx, warnings):
    sw, sh = slide_size_inches(prs)
    title_shape = find_slide_ph(slide, {"TITLE", "CENTER_TITLE"})
    if title_shape is not None:
        set_text_items(title_shape, [sl.get("title", "")])
        auto_fit_shape(title_shape, 28, 18, slide_idx, "title", autofit_log)
    else:
        tb = add_textbox(slide, 0.55, 0.35, sw - 1.1, 0.8, sl.get("title", ""), font_pt=26, bold=True)
        title_shape = tb
    bullets = sl.get("bullets") or []
    vis = sl.get("visual") or {}
    vis_type = vis.get("type", "none")
    has_visual = vis_type in ("figure", "table", "image") and (vis.get("path") or vis.get("rows") or vis.get("figure_id"))
    has_bullets = bool(bullets)
    title_bottom = content_area_box(slide, prs, title_shape)[1]

    # Categorize existing placeholders.
    body_phs = []
    pic_ph = None
    for ph in list(slide.placeholders):
        t = ph_type_name(ph)
        if t in ("BODY", "OBJECT", "VERTICAL_BODY", "VERTICAL_OBJECT"):
            body_phs.append(ph)
        elif t == "PICTURE":
            pic_ph = ph
    body_phs.sort(key=lambda s: ((s.top or 0), (s.left or 0)))
    stale_visual_shapes = []
    for sh in list(slide.shapes):
        if sh.is_placeholder:
            continue
        try:
            if sh.shape_type in (13, 19, 3) or sh.has_table or getattr(sh, "has_chart", False):  # PICTURE/TABLE/CHART+SmartArt
                area = (sh.width or 0) * (sh.height or 0) / (prs.slide_width * prs.slide_height)
                if area > 0.08:
                    stale_visual_shapes.append(sh)
        except Exception:
            pass

    # Determine geometry boxes.
    left, top, width, height = content_area_box(slide, prs, title_shape)
    visual_box = None
    bullets_box = None
    if has_bullets and has_visual:
        if len(body_phs) >= 2:
            bph, vph = body_phs[0], body_phs[1]
            bullets_box = (bph.left / EMU_PER_INCH, bph.top / EMU_PER_INCH, bph.width / EMU_PER_INCH, bph.height / EMU_PER_INCH)
            visual_box = (vph.left / EMU_PER_INCH, vph.top / EMU_PER_INCH, vph.width / EMU_PER_INCH, vph.height / EMU_PER_INCH)
            for extra_ph in body_phs[1:]:
                remove_shape(extra_ph)
            body_phs = [bph]
        elif pic_ph is not None and len(body_phs) == 1:
            bph = body_phs[0]
            bullets_box = (bph.left / EMU_PER_INCH, bph.top / EMU_PER_INCH, bph.width / EMU_PER_INCH, bph.height / EMU_PER_INCH)
            visual_box = (pic_ph.left / EMU_PER_INCH, pic_ph.top / EMU_PER_INCH, pic_ph.width / EMU_PER_INCH, pic_ph.height / EMU_PER_INCH)
            remove_shape(pic_ph)
            pic_ph = None
        elif len(body_phs) == 1:
            bph = body_phs[0]
            # Split body placeholder into left bullets column and right visual column.
            bl = bph.left / EMU_PER_INCH
            bt = bph.top / EMU_PER_INCH
            bw = bph.width / EMU_PER_INCH
            bh = bph.height / EMU_PER_INCH
            gap = 0.25
            bw_left = bw * 0.43
            # Setting a placeholder dimension creates an explicit xfrm; set all four
            # geometry fields so inherited height/position are not lost (cy=0 bug).
            bph.left = Inches(bl)
            bph.top = Inches(bt)
            bph.width = Inches(bw_left)
            bph.height = Inches(bh)
            bullets_box = (bl, bt, bw_left, bh)
            visual_box = (bl + bw_left + gap, bt, max(1.5, bw - bw_left - gap), bh)
        else:
            gap = 0.25
            left_w = width * 0.43
            bullets_box = (left, top, left_w, height)
            visual_box = (left + left_w + gap, top, max(1.5, width - left_w - gap), height)
    elif has_visual:
        if pic_ph is not None:
            visual_box = (pic_ph.left / EMU_PER_INCH, pic_ph.top / EMU_PER_INCH, pic_ph.width / EMU_PER_INCH, pic_ph.height / EMU_PER_INCH)
            remove_shape(pic_ph)
        elif len(body_phs) == 1:
            bph = body_phs[0]
            visual_box = (bph.left / EMU_PER_INCH, bph.top / EMU_PER_INCH, bph.width / EMU_PER_INCH, bph.height / EMU_PER_INCH)
            remove_shape(bph)
            body_phs = []
        for ph in body_phs:
            remove_shape(ph)
        body_phs = []
    else:
        visual_box = None
        if len(body_phs) > 1:
            for extra in body_phs[1:]:
                remove_shape(extra)
            body_phs = body_phs[:1]

    # Fill bullets.
    if has_bullets:
        if body_phs:
            bph = body_phs[0]
            set_text_items(bph, bullets)
            auto_fit_shape(bph, 18, 11.5, slide_idx, "body", autofit_log)
        else:
            bl, bt, bw, bh = bullets_box or (left, top, width * 0.46 if has_visual else width, height)
            tb = slide.shapes.add_textbox(Inches(bl), Inches(bt), Inches(bw), Inches(bh))
            tb.name = "Body Text"
            set_text_items(tb, bullets)
            for p in tb.text_frame.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(18)
            auto_fit_shape(tb, 18, 11.5, slide_idx, "body", autofit_log)
    else:
        for ph in body_phs:
            remove_shape(ph)

    # Clean stale content pictures before inserting new visual.
    for sh in stale_visual_shapes:
        remove_shape(sh)

    # Insert visual.
    if has_visual and visual_box:
        vl, vt, vw, vh = visual_box
        # Reserve caption space.
        caption_text = vis.get("caption") or ""
        if not caption_text and vis.get("figure_id"):
            for c in (paper.get("captions", []) if paper else []):
                if c.get("id") == vis.get("figure_id"):
                    caption_text = c.get("caption", "")
                    break
        page_ref = vis.get("page")
        if not page_ref and vis.get("figure_id") and paper:
            for c in paper.get("captions", []):
                if c.get("id") == vis.get("figure_id"):
                    page_ref = c.get("page")
                    break
        caption_h = min(0.75, max(0.32, vh * 0.22)) if caption_text else 0.0
        img_h = max(0.8, vh - caption_h - 0.05)
        rows = vis.get("rows")
        if vis_type == "table" and not rows and vis.get("figure_id") and paper:
            for c in paper.get("captions", []):
                if c.get("id") == vis.get("figure_id"):
                    rows = c.get("table_rows")
                    break
        if vis_type == "table" and rows:
            rows = [[("" if c is None else str(c)) for c in r] for r in rows]
            max_rows = 10
            truncated_rows = False
            if len(rows) > max_rows:
                rows = rows[:max_rows]
                truncated_rows = True
                warnings.append(f"slide {slide_idx}: table truncated to {max_rows} rows; full table remains in paper.json and evidence")
            nrows = len(rows)
            ncols = max(len(r) for r in rows)
            rows = [r + [""] * (ncols - len(r)) for r in rows]
            tbl_top = vt
            tbl_h = img_h
            # width ratios by content length.
            col_weights = []
            for c in range(ncols):
                mx = max(len(rows[r][c]) for r in range(nrows))
                col_weights.append(max(6, min(42, mx)))
            total_w = sum(col_weights)
            shape = slide.shapes.add_table(nrows, ncols, Inches(vl), Inches(tbl_top), Inches(vw), Inches(tbl_h))
            shape.name = "Data Table"
            table = shape.table
            for ci, wgt in enumerate(col_weights):
                table.columns[ci].width = int(Inches(vw) * wgt / total_w)
            for ri in range(nrows):
                for ci in range(ncols):
                    cell = table.cell(ri, ci)
                    cell.text = rows[ri][ci]
                    for p in cell.text_frame.paragraphs:
                        for r in p.runs:
                            r.font.size = Pt(10.5 if nrows <= 5 else (9.5 if nrows <= 7 else 8.5))
                            if ri == 0:
                                r.font.bold = True
            if truncated_rows:
                caption_text = (caption_text + " " if caption_text else "") + ("[仅显示前 10 行，完整表见原文]" if language == "zh" else "[first 10 rows shown; see source for full table]")
        else:
            img_path = vis.get("path")
            if not img_path and vis.get("figure_id") and paper:
                for c in paper.get("captions", []):
                    if c.get("id") == vis.get("figure_id"):
                        img_path = c.get("image")
                        break
            if img_path and Path(img_path).exists():
                il, it, iw, ih = fit_image_box(img_path, vl, vt, vw, img_h)
                pic = slide.shapes.add_picture(img_path, Inches(il), Inches(it), Inches(iw), Inches(ih))
                pic.name = f"Figure {vis.get('figure_id') or ''}".strip()
                # Add thin border? keep template clean.
            else:
                msg = "图示不可用：请在原文对应页核对。" if language == "zh" else "Visual not available; check the cited source page."
                add_textbox(slide, vl, vt, vw, img_h, msg, font_pt=12)
                warnings.append(f"slide {slide_idx}: visual image missing for {vis.get('figure_id') or vis.get('path')}")
        if caption_text:
            cap_y = vt + vh - caption_h
            cap_text = caption_text
            if page_ref:
                cap_text = caption_text + ("  " if language == "zh" else "  ") + (f"[来源 p.{page_ref}]" if language == "zh" else f"[source p.{page_ref}]")
            tb = add_textbox(slide, vl, cap_y, vw, caption_h, cap_text, font_pt=10)
            tb.name = "Figure Caption"
            auto_fit_shape(tb, 10, 8, slide_idx, "caption", autofit_log)

    delete_empty_content_placeholders(slide, keep_title=True)


def decks_share_design(a, b):
    """Return True if two decks appear to share the same theme/master/layout parts."""
    try:
        za, zb = zipfile.ZipFile(a), zipfile.ZipFile(b)
        try:
            names_a = set(za.namelist())
            names_b = set(zb.namelist())
            protected = [n for n in (names_a | names_b)
                         if n.startswith(("ppt/theme/", "ppt/slideMasters/", "ppt/slideLayouts/"))]
            if not protected:
                return True
            for n in protected:
                if n not in names_a or n not in names_b:
                    return False
                if hashlib.sha256(za.read(n)).hexdigest() != hashlib.sha256(zb.read(n)).hexdigest():
                    return False
            return True
        finally:
            za.close()
            zb.close()
    except Exception:
        return True


def open_presentation_compat(Presentation, path, work_dir, warnings):
    p = Path(path)
    try:
        return Presentation(str(p))
    except Exception as first_exc:
        if p.suffix.lower() in (".ppt", ".odp", ".pot", ".potx"):
            exe = shutil.which("soffice") or shutil.which("libreoffice")
            if exe:
                conv_dir = ensure_dir(Path(work_dir) / "_compat")
                try:
                    subprocess.run([exe, "--headless", "--nologo", "--nodefault", "--convert-to", "pptx", "--outdir", str(conv_dir), str(p)], capture_output=True, text=True, timeout=180)
                    cand = conv_dir / (p.stem + ".pptx")
                    if cand.exists():
                        warnings.append(f"Converted legacy/OpenDocument deck {p.name} to PPTX via {Path(exe).name} for compatibility.")
                        return Presentation(str(cand))
                except Exception as conv_exc:
                    warnings.append(f"compat conversion failed for {p.name}: {conv_exc}")
        raise first_exc


def build(work_dir, out_dir=None, pptx_name="paper_to_slides.pptx"):
    _init_globals()
    mods = import_pptx()
    Presentation = mods["Presentation"]
    work_dir = Path(work_dir)
    out_dir = ensure_dir(out_dir or (work_dir / "deck"))
    case_info = read_json(work_dir / "case_info.json", {}) or {}
    paper_combined = read_json(work_dir / "paper.json", {}) or {}
    paper = paper_combined.get("primary") or {}
    plan = read_json(work_dir / "plan.json", None)
    if plan is None:
        raise RuntimeError(f"plan.json not found in {work_dir}; run plan_deck.py first")
    plan, _ = __import__("plan_deck").normalize_plan(plan, paper_combined, case_info, fix_count=True)
    write_json(work_dir / "plan.json", plan)

    template_path = case_info.get("template_pptx")
    starter_path = case_info.get("starting_deck_pptx")
    has_reuse = any(isinstance(s.get("reuse_slide"), int) or (isinstance(s.get("reuse_slide"), str) and s.get("reuse_slide").isdigit()) for s in plan.get("slides", []))
    warnings = []
    autofit_log = []

    original_starter_path = starter_path
    base_selection_reason = "default"
    priority = (case_info.get("constraints") or {}).get("template_priority") or "auto"
    if starter_path and template_path and Path(starter_path).exists() and Path(template_path).exists():
        if priority == "starting_deck":
            base_selection_reason = "starting_deck_priority_task"
            warnings.append("Task cues explicitly ask to edit/adapt the starting deck; keeping the starting deck as the edit base even though a template was supplied.")
        elif priority == "template":
            base_selection_reason = "template_priority_task"
            warnings.append("Task cues explicitly require the supplied template; using the template as the visual base and keeping starting-deck content in starting_deck.json.")
            starter_path = None
        elif decks_share_design(starter_path, template_path):
            base_selection_reason = "starting_deck_matches_template_design"
        else:
            base_selection_reason = "template_preferred_design_mismatch"
            warnings.append("Starting deck theme/master/layout parts differ from the supplied template; using the template as the visual base to preserve the required design. Starting deck content remains recorded in starting_deck.json.")
            starter_path = None
    elif starter_path and not template_path:
        base_selection_reason = "starting_deck_only"
    elif template_path and not starter_path:
        base_selection_reason = "template_only"
    base_error = None
    template_failed = False
    if starter_path and Path(starter_path).exists():
        try:
            prs = open_presentation_compat(Presentation, starter_path, work_dir, warnings)
            base_mode = "starting_deck"
            ref_path = starter_path
            if not has_reuse:
                # Adapt the starting deck in place: reuse existing slides up to the plan
                # length, add new slides for any extra plan entries, then remove leftovers.
                n_existing = len(prs.slides)
                for i, sl in enumerate(plan["slides"]):
                    if i < n_existing:
                        sl["reuse_slide"] = i
            elif not any(isinstance(s.get("reuse_slide"), int) for s in plan.get("slides", [])):
                prs = open_presentation_compat(Presentation, starter_path, work_dir, warnings)
        except Exception as exc:
            base_error = f"starting_deck_open_failed: {exc}"
            warnings.append(base_error)
    if base_error is None and "base_mode" not in locals() and template_path and Path(template_path).exists():
        try:
            prs = open_presentation_compat(Presentation, template_path, work_dir, warnings)
            delete_all_slides(prs)
            base_mode = "template_only"
            ref_path = template_path
        except Exception as exc:
            base_error = f"template_open_failed: {exc}"
            warnings.append(base_error)
    if base_error is None and "base_mode" not in locals():
        prs = Presentation()
        # Default to widescreen unless the task mentions 4:3.
        blob = json.dumps(case_info, ensure_ascii=False)
        if "4:3" not in blob and "4：3" not in blob:
            prs.slide_width = Inches(13.333)
            prs.slide_height = Inches(7.5)
        base_mode = "fallback_from_scratch"
        ref_path = None
        base_selection_reason = "fallback_no_template"
        warnings.append("No usable PPTX template or starting deck supplied; built a clean editable 16:9 presentation from scratch.")
    if base_error is not None:
        prs = Presentation()
        blob = json.dumps(case_info, ensure_ascii=False)
        if "4:3" not in blob and "4：3" not in blob:
            prs.slide_width = Inches(13.333)
            prs.slide_height = Inches(7.5)
        base_mode = "fallback_from_scratch"
        ref_path = template_path or starter_path
        template_failed = True
        base_selection_reason = "base_open_failed"
        warnings.append("Could not open the supplied template/starting deck; built a fallback deck and recorded template_preserved=false. Check the reference file format/corruption.")

    before_snap = prefix_snapshot(ref_path)
    ref_fonts = theme_fonts(ref_path)
    language = plan.get("language") or case_info.get("constraints", {}).get("language") or "zh"
    footer_override = (case_info.get("constraints", {}).get("template_rules") or {}).get("footer_text")
    if not footer_override and isinstance((case_info.get("constraints", {}).get("template_rules") or {}).get("footer"), str):
        footer_override = case_info["constraints"]["template_rules"]["footer"]

    slide_map = []
    used_reuse = set()
    for idx, sl in enumerate(plan.get("slides", [])):
        reuse_idx = sl.get("reuse_slide")
        slide = None
        layout = None
        if reuse_idx is not None:
            try:
                ridx = int(str(reuse_idx).replace("slide-", "").replace("slide", "").strip()) if isinstance(reuse_idx, str) else int(reuse_idx)
                if base_mode == "starting_deck" and ridx >= 1 and "slide" in str(reuse_idx).lower():
                    ridx -= 1
                if 0 <= ridx < len(prs.slides) and ridx not in used_reuse:
                    slide = prs.slides[ridx]
                    layout = slide.slide_layout
                    used_reuse.add(ridx)
            except Exception:
                slide = None
        if slide is None:
            kind = sl.get("kind") or ("figure" if (sl.get("visual") or {}).get("type") == "figure" else "bullets")
            vis = sl.get("visual") or {}
            layout = choose_layout(prs, kind, vis.get("type", "none"), bool(sl.get("bullets")))
            slide = prs.slides.add_slide(layout)
        # Fill content.
        if idx == 0 and (sl.get("kind") == "title" or (sl.get("subtitle") and not sl.get("bullets") and (sl.get("visual") or {}).get("type", "none") == "none")):
            fill_title_slide(slide, sl, prs, language, footer_override, autofit_log, idx + 1)
        else:
            fill_content_slide(slide, sl, prs, paper, language, footer_override, autofit_log, idx + 1, warnings)
        # Notes.
        try:
            notes_tf = slide.notes_slide.notes_text_frame
            notes_tf.text = sl.get("notes", "")
        except Exception as exc:
            warnings.append(f"slide {idx+1}: failed to set notes: {exc}")
        add_footer_and_number(slide, layout, idx + 1, footer_override, language, prs)
        slide_map.append({
            "plan_slide_id": sl.get("id"), "output_slide": idx + 1, "title": sl.get("title"),
            "layout": layout.name if layout is not None else None, "reused_slide": reuse_idx,
            "kind": sl.get("kind"),
        })

    # If starting deck still has extra slides not reused, remove them from the end.
    if base_mode in ("starting_deck", "starting_deck_inplace") and len(prs.slides) > len(plan.get("slides", [])):
        # Only remove slides that were not reused; iterate backwards.
        for i in range(len(prs.slides) - 1, -1, -1):
            if i not in used_reuse and len(prs.slides) > len(plan.get("slides", [])):
                delete_slide(prs, i)
        warnings.append("Removed extra slides from the starting deck that had no plan mapping.")

    out_pptx = Path(out_dir) / pptx_name
    prs.save(str(out_pptx))
    after_snap = prefix_snapshot(out_pptx)

    # Verify reopening and collect shape stats.
    reopened = Presentation(str(out_pptx))
    stats = {"slides": len(reopened.slides), "shapes": 0, "text_shapes": 0, "pictures": 0, "tables": 0, "notes_slides": 0, "bounds_issues": []}
    sw, sh = slide_size_inches(reopened)
    for si, s in enumerate(reopened.slides, 1):
        stats["shapes"] += len(s.shapes)
        for shp in s.shapes:
            if getattr(shp, "has_text_frame", False) and norm_ws(shp.text_frame.text):
                stats["text_shapes"] += 1
            try:
                if shp.shape_type == 13:
                    stats["pictures"] += 1
                if shp.has_table:
                    stats["tables"] += 1
            except Exception:
                pass
            try:
                x0, y0 = shp.left / EMU_PER_INCH, shp.top / EMU_PER_INCH
                x1, y1 = x0 + shp.width / EMU_PER_INCH, y0 + shp.height / EMU_PER_INCH
                if x0 < -0.15 or y0 < -0.15 or x1 > sw + 0.15 or y1 > sh + 0.15:
                    stats["bounds_issues"].append({"slide": si, "shape": shp.name, "bbox_in": [round(x0, 2), round(y0, 2), round(x1, 2), round(y1, 2)]})
            except Exception:
                pass
        try:
            if s.has_notes_slide and norm_ws(s.notes_slide.notes_text_frame.text):
                stats["notes_slides"] += 1
        except Exception:
            pass

    # Compare protected template parts.
    preserved = True
    differences = []
    for name, h in before_snap.get("zip_entries", {}).items():
        if name.startswith("ppt/theme/") or name.startswith("ppt/slideMasters/") or name.startswith("ppt/slideLayouts/"):
            if after_snap.get("zip_entries", {}).get(name) != h:
                preserved = False
                differences.append(name)
    if template_failed:
        preserved = False
        differences.append("base_open_failed")
    template_record = {
        "base_mode": base_mode,
        "base_selection_reason": base_selection_reason,
        "starting_deck_reference": original_starter_path,
        "reference_file": ref_path,
        "output_file": str(out_pptx),
        "template_parts_preserved": preserved,
        "changed_protected_parts": differences,
        "reference_theme_fonts": ref_fonts,
        "slide_size_in": [round(sw, 3), round(sh, 3)],
        "layouts_available": [l.name for l in prs.slide_layouts],
        "before_sha256": before_snap.get("sha256"),
        "output_sha256": after_snap.get("sha256"),
        "before_entries": before_snap.get("zip_entries", {}),
        "output_entries": {k: v for k, v in after_snap.get("zip_entries", {}).items() if k.startswith(("ppt/theme/", "ppt/slideMasters/", "ppt/slideLayouts/"))},
    }
    write_json(work_dir / "template_record.json", template_record)

    build_summary = {
        "status": "success",
        "pptx": str(out_pptx),
        "pptx_bytes": out_pptx.stat().st_size,
        "pptx_sha256": sha256_file(out_pptx),
        "base_mode": base_mode,
        "template_preserved": preserved,
        "slide_count": stats["slides"],
        "stats": stats,
        "warnings": warnings,
        "autofit_actions": autofit_log,
        "slide_map": slide_map,
    }
    write_json(out_dir / "build_summary.json", build_summary)
    write_json(work_dir / "build_summary.json", build_summary)
    print(f"[build] wrote {out_pptx} ({stats['slides']} slides, {out_pptx.stat().st_size} bytes, mode={base_mode}, template_preserved={preserved})")
    for w in warnings[:12]:
        print(f"[warn] {w}")
    return 0


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--out", default=None)
    ap.add_argument("--pptx-name", default="paper_to_slides.pptx")
    args = ap.parse_args()
    try:
        return build(args.work, args.out, args.pptx_name)
    except Exception as exc:
        import traceback
        traceback.print_exc()
        write_json(Path(args.work) / "build_error.json", {"status": "failed", "error": str(exc)})
        return 1


if __name__ == "__main__":
    sys.exit(main())
