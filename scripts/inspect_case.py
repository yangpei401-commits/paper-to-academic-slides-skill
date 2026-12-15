#!/usr/bin/env python3
"""Read-only case inspection: discover inputs, template/starting deck, constraints,
output_contract and available tools.  Usage:
    python inspect_case.py /input --work /app/work [--json]
"""
from __future__ import annotations

import argparse
import importlib.util
import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import (  # noqa: E402
    SKILL_VERSION, ensure_dir, file_kind, find_key_values, find_resources_yaml, first_string_matching,
    language_of_text, list_files, norm_ws, parse_pptx_meta, read_json, read_text, which_all, write_json,
)

ARTIFACT_EXT_RE = re.compile(r"[^\s\"'<>|]+\.(?:pptx|pdf|png|jpg|jpeg|json|md|txt|csv|xlsx|svg)", re.I)


def detect_case_json(input_dir):
    root = Path(input_dir)
    preferred = [root / "case.json", root / "input" / "case.json"]
    for p in preferred:
        if p.exists():
            return p
    for f in sorted(root.rglob("*.json")):
        if f.name.lower() in {"case.json", "task.json"}:
            return f
    for f in sorted(root.rglob("*.json")):
        d = read_json(f, None)
        if isinstance(d, dict) and any(k.lower() in {"case_id", "output_contract", "paper", "task"} for k in d):
            return f
    return None


def detect_task_md(input_dir):
    root = Path(input_dir)
    for name in ("task.md", "README.md", "brief.md", "instructions.md"):
        p = root / name
        if p.exists():
            return p
    cands = sorted(root.rglob("*.md"))
    return cands[0] if cands else None


def flatten_strings(obj, limit=5000):
    out = []
    if isinstance(obj, str):
        out.append(obj)
    elif isinstance(obj, dict):
        for v in obj.values():
            out.extend(flatten_strings(v, limit - len(out)))
            if len(out) >= limit:
                break
    elif isinstance(obj, list):
        for v in obj:
            out.extend(flatten_strings(v, limit - len(out)))
            if len(out) >= limit:
                break
    return out[:limit]


def classify_slide_files(files, case_obj, blob):
    slides = [f for f in files if f["kind"] == "slides"]

    def mentioned(entry, aliases):
        rel = entry["rel"].lower()
        name = entry["name"].lower()
        for k, v in find_key_values(case_obj, aliases):
            for s in flatten_strings(v):
                sl = s.lower().replace("\\", "/")
                if name in sl or rel in sl or sl.endswith(name):
                    return True
        return False

    template_hits, starter_hits = set(), set()
    for i, e in enumerate(slides):
        if mentioned(e, ["template", "template_pptx", "template_path", "master", "layout_template", "模板"]):
            template_hits.add(i)
        if mentioned(e, ["starting_deck", "start_deck", "starting_pptx", "starter", "starter_deck", "draft_deck", "initial_deck", "deck_to_edit", "input_deck", "起始", "初稿", "待修改"]):
            starter_hits.add(i)

    for i, e in enumerate(slides):
        name = e["name"].lower()
        rel = e["rel"].lower()
        meta = parse_pptx_meta(e["path"])
        e["pptx_meta"] = meta
        cue_template = any(w in name or w in rel for w in ("template", "模板", "master", "主题模板", "母版"))
        cue_starter = any(w in name or w in rel for w in ("starter", "starting", "start_", "start-", "draft", "initial", "初稿", "起始", "待修改", "todraft"))
        if cue_template and i not in starter_hits:
            template_hits.add(i)
        if cue_starter and i not in template_hits:
            starter_hits.add(i)

    # Heuristic disambiguation.
    if not template_hits and not starter_hits and slides:
        if len(slides) == 1:
            e = slides[0]
            n = e["pptx_meta"].get("slide_count") or 0
            if n <= 1:
                template_hits.add(0)
            elif any(w in blob.lower() for w in ("starting deck", "starter", "draft deck", "edit/adapt", "adapt", "revise", "modify the deck", "modify the presentation", "edit the deck", "编辑", "修改", "起始", "初稿", "草稿")):
                starter_hits.add(0)
                template_hits.add(0)
            else:
                template_hits.add(0)
        else:
            # Prefer layouts count vs slide count.
            ranked_t = sorted(range(len(slides)), key=lambda i: ((slides[i]["pptx_meta"].get("layout_count") or 0) - 2 * (slides[i]["pptx_meta"].get("slide_count") or 0)), reverse=True)
            template_hits.add(ranked_t[0])
            for i in range(len(slides)):
                if i not in template_hits:
                    starter_hits.add(i)
    if template_hits and not starter_hits and len(slides) > 1:
        for i in range(len(slides)):
            if i not in template_hits and not slides[i]["pptx_meta"].get("layout_count") == 0:
                # A second deck with actual slides is likely the starting deck.
                n = slides[i]["pptx_meta"].get("slide_count") or 0
                if n >= 2:
                    starter_hits.add(i)
    if starter_hits and not template_hits:
        template_hits |= starter_hits  # starting deck also supplies master/layouts

    template = slides[sorted(template_hits)[0]]["path"] if template_hits else None
    starter = None
    starter_candidates = [i for i in sorted(starter_hits) if slides[i]["path"] != template]
    if starter_candidates:
        starter = slides[starter_candidates[0]]["path"]
    elif template:
        # Same file may be both template and starting deck only when explicitly asked to edit it.
        for i in sorted(starter_hits):
            if slides[i]["path"] == template:
                starter = template
    roles = []
    for i, e in enumerate(slides):
        role = "material"
        if e["path"] == template:
            role = "template"
        if e["path"] == starter:
            role = "starting_deck" if role == "material" else "template+starting_deck"
        roles.append({"role": role, **e})
    return template, starter, roles


def find_explicit_number(case_obj, keys, max_mode_keys=None):
    max_mode_keys = set(max_mode_keys or [])
    for k, v in find_key_values(case_obj, keys):
        if isinstance(v, dict):
            for mk in ("max", "maximum", "upper", "limit", "max_slides", "maximum_slides"):
                mv = v.get(mk)
                if isinstance(mv, (int, float)) and not isinstance(mv, bool) and 2 <= int(mv) <= 100:
                    return int(mv), "max", f"case.json:{k}.{mk}"
            for ek in ("exact", "count", "target", "value", "slides", "slide_count"):
                ev = v.get(ek)
                if isinstance(ev, (int, float)) and not isinstance(ev, bool) and 2 <= int(ev) <= 100:
                    return int(ev), "exact", f"case.json:{k}.{ek}"
            continue
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            n = int(v)
            if 2 <= n <= 100:
                norm = str(k).lower().replace("_", "").replace("-", "")
                mode = "max" if (norm in max_mode_keys or any(w in norm for w in ("max", "limit", "upper"))) else "exact"
                return n, mode, f"case.json:{k}"
        if isinstance(v, str) and re.fullmatch(r"\s*\d+\s*", v):
            n = int(v)
            if 2 <= n <= 100:
                norm = str(k).lower().replace("_", "").replace("-", "")
                mode = "max" if (norm in max_mode_keys or any(w in norm for w in ("max", "limit", "upper"))) else "exact"
                return n, mode, f"case.json:{k}"
    return None


def parse_slide_count(text, explicit=None):
    if explicit:
        return explicit[0], explicit[1], explicit[2]
    # Contextual patterns only; avoids mistaking paper page counts for slide limits.
    ctx = r"(?:slides?|ppt|pptx|deck|presentation|talk|幻灯片|演示文稿|演示|汇报|PPT)"
    patterns_max = [
        rf"(?:最多|不超过|不得超过|不多于|至多|上限(?:为|是)?|控制在|限(?:制)?(?:在|为)?)\s*(\d+)\s*(?:页|张|slides?|pages?)",
        rf"(?:max(?:imum)?|at most|no more than|up to|not exceed|≤|<=|within|limited to)\s*(\d+)\s*(?:slides?|pages?|张)",
        rf"(\d+)\s*(?:页|张|slides?|pages?)\s*(?:以内|之内|或更少|or fewer|max(?:imum)?|limit)",
        rf"(\d+)\s*[- ]?slides?\s*(?:max(?:imum)?|limit)",
        rf"{ctx}[^\n。.{{}}]{{0,30}}(?:最多|不超过|不得超过|上限|max(?:imum)?|at most|no more than)\s*(\d+)\s*(?:页|张|slides?|pages?)",
        rf"(?:slides?|pages?)[^\n。.{{}}]{{0,20}}(?:max(?:imum)?|limit|上限)[^\d]{{0,8}}(\d+)",
        rf"页数(?:上限|限制|不超过|最多|≤|<=)?\s*[：:=]?\s*(\d+)",
    ]
    # Range like "5-8 slides" / "5 至 8 页": treat upper bound as max.
    m_range = re.search(r"(?<![\d.])\d+\s*[-–~至到]\s*(\d+)\s*(?:页|张|slides?|pages?)", text, re.I)
    if m_range:
        n = int(m_range.group(1))
        if 2 <= n <= 100:
            return n, "max", "text:range-upper-bound"
    patterns_exact = [
        rf"(?:恰好|固定(?:为)?|共(?:需)?|总共(?:需)?|限制为|使用|输出|生成)\s*(\d+)\s*(?:页|张)(?:幻灯片|PPT|演示|汇报|以内)?",
        rf"(?:exactly|fixed (?:at|to)|total of|in total|use|produce|generate|create)\s*(\d+)\s*(?:slides?|pages?)",
        rf"(\d+)\s*[- ]?(?:slide|page)\s*(?:deck|presentation|talk)",
        rf"{ctx}[^\n。.{{}}]{{0,16}}(?:共|共需|固定为?|恰好|exactly)\s*(\d+)\s*(?:页|张|slides?|pages?)",
    ]
    for pat in patterns_max:
        m = re.search(pat, text, re.I)
        if m:
            n = int(m.group(1))
            if 2 <= n <= 100:
                return n, "max", "text:max-pattern"
    for pat in patterns_exact:
        m = re.search(pat, text, re.I)
        if m:
            n = int(m.group(1))
            if 2 <= n <= 100:
                return n, "exact", "text:exact-pattern"
    return None, None, None


def parse_duration(text, case_obj):
    vals = find_key_values(case_obj, ["duration_minutes", "duration", "minutes", "talk_minutes", "time_minutes", "时长"])
    for k, v in vals:
        if isinstance(v, (int, float)) and 1 <= v <= 240:
            return int(v), f"case.json:{k}"
        if isinstance(v, str):
            m = re.search(r"(\d+)", v)
            if m and 1 <= int(m.group(1)) <= 240:
                return int(m.group(1)), f"case.json:{k}"
    for pat in [r"(\d+)\s*(?:分钟|min(?:ute)?s?)(?:的)?(?:学术)?(?:汇报|报告|演讲|presentation|talk)?", r"(?:时长|duration|time)[^\d]{0,8}(\d+)"]:
        m = re.search(pat, text, re.I)
        if m and 1 <= int(m.group(1)) <= 240:
            return int(m.group(1)), "text:duration-pattern"
    return None, None


def parse_audience(text, case_obj):
    v = first_string_matching(case_obj, ["audience", "target_audience", "listeners", "听众", "受众"])
    if v:
        return norm_ws(v)[:200], "case.json"
    m = re.search(r"(?:audience|听众|受众|面向)[：:]\s*([^\n。；;]{2,80})", text, re.I)
    if m:
        return norm_ws(m.group(1)), "text:pattern"
    return None, None


def parse_language(text, case_obj):
    v = first_string_matching(case_obj, ["language", "lang", "语言", "presentation_language"])
    if v:
        vl = v.lower()
        if any(w in vl for w in ("zh", "中文", "汉语", "chinese")):
            return "zh", "case.json"
        if any(w in vl for w in ("en", "英文", "english")):
            return "en", "case.json"
    # Explicit task language cues (both word orders and English phrasing).
    lang_patterns = [
        r"(?:用|使用|以)\s*(中文|英文|英语|汉语|English|Chinese)",
        r"(中文|英文|英语|汉语|English|Chinese)\s*(?:PPT|ppt|幻灯片|演示文稿|演示|汇报|演讲|slides?|presentation|deck)",
        r"(?:PPT|ppt|幻灯片|演示文稿|slides?|presentation|deck)\s*(?:用|使用|以|in|into|of)?\s*(中文|英文|英语|汉语|English|Chinese)",
        r"(?:制作|生成|输出|做|write|make|create|prepare)[^\n。；;]{0,16}(?:英文|英语|中文|汉语|English|Chinese)\s*(?:PPT|ppt|幻灯片|演示|slides?|presentation|deck)?",
        r"\b(?:in|into)\s+(English|Chinese)\b",
        r"\b(English|Chinese)\s+(?:slides?|presentation|deck|version)\b",
    ]
    for pat in lang_patterns:
        m = re.search(pat, text, re.I)
        if m:
            tok = (m.group(1) or "").lower()
            if tok in ("中文", "汉语", "chinese"):
                return "zh", "text:explicit-language"
            if tok in ("英文", "英语", "english"):
                return "en", "text:explicit-language"
    # Bilingual request: default to Chinese only when explicitly asked for both.
    if re.search(r"(中英双语|双语\s*(?:PPT|幻灯片|汇报)|bilingual)", text, re.I):
        return "zh", "text:bilingual-default-zh"
    return language_of_text(text), "text:language-heuristic"


def parse_template_rules(text, case_obj):
    rules = {}
    for k, v in find_key_values(case_obj, ["font", "fonts", "font_family", "font_size", "font_sizes", "color", "colors", "palette", "footer", "footer_text", "slide_size", "aspect_ratio", "theme", "template_rules", "style_rules"]):
        if not isinstance(v, (dict, list)) or k in ("template_rules", "style_rules"):
            rules[k] = v
    # Text cues with quoted literal values.
    for key, pat in {
        "footer_text": r"(?:页脚|footer)(?:文字|text)?\s*[：:=]\s*[“\"'「]?([^”\"'」\n。；;]{1,80})",
        "template_name": r"(?:模板|template)(?:文件名|名称|name)?\s*[：:=]\s*([\w\-./\u4e00-\u9fff]{2,80})",
    }.items():
        m = re.search(pat, text, re.I)
        if m and key not in rules:
            rules[key] = norm_ws(m.group(1))
    return rules


def collect_contract_fields(contract):
    fields = []

    def add(name):
        name = str(name).strip()
        if name and name not in fields:
            fields.append(name)

    if isinstance(contract, dict):
        if isinstance(contract.get("properties"), dict):
            for name in contract["properties"].keys():
                add(name)
            for name in contract.get("required", []) or []:
                add(name)
        elif isinstance(contract.get("fields"), (dict, list)):
            f = contract["fields"]
            if isinstance(f, dict):
                for name in f.keys():
                    add(name)
            else:
                for item in f:
                    if isinstance(item, str):
                        add(item)
                    elif isinstance(item, dict):
                        for k in ("name", "field", "key", "id", "path"):
                            if item.get(k):
                                add(item[k])
                                break
        elif isinstance(contract.get("required_fields"), list):
            for name in contract["required_fields"]:
                add(name)
        elif isinstance(contract.get("required"), list) and not isinstance(contract.get("properties"), dict):
            for name in contract["required"]:
                add(name)
            for k, v in contract.items():
                if k not in ("required", "description", "notes", "note", "version", "type"):
                    add(k)
        else:
            meta = {"description", "notes", "note", "comment", "version", "type", "schema", "instructions", "summary"}
            for k in contract.keys():
                if k.lower() not in meta:
                    add(k)
    elif isinstance(contract, list):
        for item in contract:
            if isinstance(item, str):
                add(item)
            elif isinstance(item, dict):
                for k in ("name", "field", "key", "id", "path"):
                    if item.get(k):
                        add(item[k])
                        break
    return fields


def parse_contract_from_text(text):
    """Best-effort contract extraction from task.md when case.json has none."""
    fields = []
    paths = []
    if not text:
        return None, fields, paths
    # 1) Fenced JSON block containing output_contract.
    for block in re.findall(r"```(?:json)?\s*(\{.*?\})\s*```", text, re.S):
        try:
            obj = json.loads(block)
            if isinstance(obj, dict) and isinstance(obj.get("output_contract"), (dict, list)):
                contract = obj["output_contract"]
                return contract, collect_contract_fields(contract), extract_contract_paths(contract)
        except Exception:
            continue
    # 2) Line-based cues.
    lines = text.splitlines()
    for i, line in enumerate(lines):
        low = line.lower()
        if any(w in low for w in ("output_contract", "output contract", "输出契约", "交付物", "deliverables", "required output", "output format")):
            window = "\n".join(lines[i:i + 6])
            for tok in re.findall(r"`([^`]+)`", window):
                tok = tok.strip()
                if re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", tok) and tok not in fields:
                    fields.append(tok)
                if re.search(r"\.(?:pptx|pdf|json|png|md|txt)$", tok, re.I):
                    paths.append(tok)
            m = re.search(r"(?:fields?|字段)\s*[:：]\s*(.+)", line, re.I)
            if m:
                for name in re.split(r"[,，/;；、\s]+", m.group(1)):
                    name = name.strip("`'\".")
                    if re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", name) and name not in fields:
                        fields.append(name)
    return None, fields, paths


def extract_contract_paths(contract):
    paths = []
    if isinstance(contract, str):
        for m in ARTIFACT_EXT_RE.finditer(contract):
            paths.append(m.group(0).strip("()[]{},;。；，"))
    elif isinstance(contract, dict):
        for k, v in contract.items():
            if isinstance(v, str) and ARTIFACT_EXT_RE.fullmatch(v.strip()):
                paths.append(v.strip())
            else:
                paths.extend(extract_contract_paths(v))
    elif isinstance(contract, list):
        for v in contract:
            paths.extend(extract_contract_paths(v))
    out = []
    for p in paths:
        p = p.replace("\\", "/").lstrip("./")
        if p not in out:
            out.append(p)
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("input_dir", nargs="?", default="/input")
    ap.add_argument("--case", default=None)
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--json", action="store_true", help="print only JSON")
    args = ap.parse_args()

    input_dir = Path(args.input_dir).resolve()
    work_dir = ensure_dir(args.work)
    files = list_files(input_dir)
    case_path = Path(args.case).resolve() if args.case else detect_case_json(input_dir)
    case_obj = read_json(case_path, {}) if case_path and case_path.exists() else {}
    if not isinstance(case_obj, dict):
        case_obj = {"value": case_obj}
    # Also include existing files referenced from case.json outside input_dir.
    try:
        known = {str(Path(f["path"]).resolve()) for f in files}
        base_dirs = [input_dir, case_path.parent if case_path else input_dir, Path("/input"), Path("/app/input")]
        for s in flatten_strings(case_obj):
            cand = s.strip().strip('"\'')
            if not cand or len(cand) > 400:
                continue
            if not re.search(r"\.(?:pdf|pptx|potx|docx|md|txt|csv|xlsx|json|png|jpg|jpeg|svg)$", cand, re.I):
                continue
            p = Path(cand)
            if not p.is_absolute():
                found = None
                for bd in base_dirs:
                    if (bd / cand).exists():
                        found = (bd / cand).resolve()
                        break
                p = found if found else p
            try:
                if p.exists() and p.is_file() and str(p.resolve()) not in known:
                    known.add(str(p.resolve()))
                    files.append({"path": str(p), "rel": p.name, "name": p.name, "size": p.stat().st_size, "kind": file_kind(p), "external": True})
            except Exception:
                pass
    except Exception:
        pass
    task_path = detect_task_md(input_dir)
    task_text = read_text(task_path) if task_path else ""
    extra_text = "\n".join(read_text(f["path"])[:20000] for f in files if f["kind"] == "text" and f["name"].lower() not in ("task.md", "readme.md") and f["size"] < 200000)
    case_dump = json.dumps(case_obj, ensure_ascii=False)
    blob = case_dump + "\n" + task_text + "\n" + extra_text

    # Papers / materials.
    papers = []
    for f in files:
        if f["kind"] == "pdf":
            score = 0
            nm = (f["name"] + " " + f["rel"]).lower()
            if any(w in nm for w in ("template", "模板", "guide", "rubric", "checklist", "rule", "说明")):
                score -= 5
            if any(w in nm for w in ("paper", "article", "manuscript", "论文", "文献", "preprint")):
                score += 3
            if f["size"] > 200000:
                score += 1
            f["paper_score"] = score
            papers.append(f)
    papers_ranked = sorted(papers, key=lambda x: (x["paper_score"], x["size"]), reverse=True)
    paper_files = [p["path"] for p in papers_ranked if p["paper_score"] >= 0] or [p["path"] for p in papers_ranked]
    if not paper_files and papers_ranked:
        paper_files = [papers_ranked[0]["path"]]

    template, starter, slide_roles = classify_slide_files(files, case_obj, blob)
    starting_deck_content = None
    if starter and Path(starter).exists():
        try:
            from pptx import Presentation  # type: ignore
            dprs = Presentation(starter)
            deck_slides = []
            for si, s in enumerate(dprs.slides, 1):
                texts = []
                title = ""
                for sh in s.shapes:
                    if getattr(sh, "has_text_frame", False):
                        t = norm_ws(sh.text_frame.text)
                        if t:
                            texts.append(t[:500])
                            try:
                                if sh.is_placeholder and str(sh.placeholder_format.type).startswith(("TITLE", "CENTER_TITLE")) and not title:
                                    title = t[:300]
                            except Exception:
                                pass
                notes = ""
                try:
                    if s.has_notes_slide:
                        notes = norm_ws(s.notes_slide.notes_text_frame.text)[:600]
                except Exception:
                    pass
                deck_slides.append({"slide": si, "layout": s.slide_layout.name, "title": title, "texts": texts[:8], "notes": notes})
            starting_deck_content = {"path": starter, "slide_count": len(deck_slides), "slides": deck_slides}
            write_json(work_dir / "starting_deck.json", starting_deck_content)
        except Exception as exc:
            starting_deck_content = {"path": starter, "error": str(exc)}

    # Constraints.
    slide_explicit = find_explicit_number(
        case_obj,
        ["slide_count", "slides", "num_slides", "number_of_slides", "max_slides", "maximum_slides", "max_slide_count", "slide_limit", "page_limit", "页数", "幻灯片数量"],
        max_mode_keys={"maxslides", "maximumslides", "maxslidecount", "slidelimit", "pagelimit", "页数上限"},
    )
    slide_n, slide_mode, slide_src = parse_slide_count(blob, slide_explicit)
    duration, duration_src = parse_duration(blob, case_obj)
    audience, audience_src = parse_audience(blob, case_obj)
    language, language_src = parse_language(blob, case_obj)
    template_rules = parse_template_rules(blob, case_obj)
    low_blob = (task_text + "\n" + extra_text).lower()
    starter_priority_cues = ("starting deck", "edit/adapt", "edit the deck", "modify the deck",
                             "modify the presentation", "adapt the deck", "起始", "初稿", "待修改", "草稿")
    template_priority_cues = ("use the template", "follow the template", "template must", "use template",
                              "按模板", "使用模板", "必须使用模板", "模板要求")
    if any(c in low_blob for c in starter_priority_cues) and not any(c in low_blob for c in template_priority_cues):
        template_priority, template_priority_source = "starting_deck", "text:starter-edit-cue"
    elif any(c in low_blob for c in template_priority_cues):
        template_priority, template_priority_source = "template", "text:template-cue"
    else:
        template_priority, template_priority_source = "auto", "default:compare-hash"

    # Contract.
    contract = None
    for k, v in find_key_values(case_obj, ["output_contract", "outputcontract", "deliverable_contract", "输出契约"]):
        contract = v
        break
    if contract is None:
        for k, v in find_key_values(case_obj, ["outputs", "deliverables", "expected_outputs", "required_outputs"]):
            if isinstance(v, (dict, list)) and any(isinstance(x, (dict, list)) for x in (v.values() if isinstance(v, dict) else v)):
                contract = v
                break
    contract_fields = collect_contract_fields(contract) if contract is not None else []
    contract_paths = extract_contract_paths(contract) if contract is not None else []
    if contract is None:
        tc_contract, tc_fields, tc_paths = parse_contract_from_text(task_text + "\n" + extra_text)
        if tc_contract is not None:
            contract = tc_contract
            contract_fields = collect_contract_fields(contract)
            contract_paths = extract_contract_paths(contract)
        else:
            contract_fields = list(dict.fromkeys(tc_fields))
            contract_paths = list(dict.fromkeys(tc_paths))

    res_path, res_text = find_resources_yaml(input_dir, work_dir)
    tool_lines = []
    for line in res_text.splitlines():
        if any(w in line.lower() for w in ("pdf", "office", "soffice", "libreoffice", "powerpoint", "font", "ocr", "tesseract", "python", "harness", "render")):
            tool_lines.append(line.strip())

    case_id = None
    for k, v in find_key_values(case_obj, ["case_id", "caseid", "id", "input_id", "sample_id", "instance_id"]):
        if isinstance(v, (str, int)) and str(v).strip():
            case_id = str(v).strip()
            break
    if not case_id and case_path:
        case_id = case_path.parent.name or "case"
    if not case_id:
        case_id = "case"

    warnings = []
    if not paper_files:
        warnings.append("no_pdf_paper_found: input may be a non-PDF paper or missing; check materials list")
    if not template and not starter:
        warnings.append("no_pptx_template_or_starting_deck: a clean fallback deck will be generated")
    if slide_n is None:
        warnings.append("slide_count_not_specified: default deck size will be chosen from duration/paper")
    if contract is None:
        warnings.append("no_output_contract_key: standard result.json fields + result.json path will be used")
    for p in template_rules.values():
        if isinstance(p, str) and "\\" in p:
            pass

    modules = {}
    dependency_status = {"critical_missing": [], "optional_missing": [], "notes": []}
    module_specs = [
        ("pptx", "python-pptx", True),
        ("pymupdf", "pymupdf", True),
        ("fitz", "pymupdf(fitz)", True),
        ("PIL", "Pillow", True),
        ("docx", "python-docx", False),
        ("yaml", "PyYAML", False),
        ("lxml", "lxml", False),
        ("openpyxl", "openpyxl", False),
        ("xlsxwriter", "XlsxWriter", False),
    ]
    for mod_name, label, critical in module_specs:
        try:
            spec = importlib.util.find_spec(mod_name)
            if spec is not None:
                ver = None
                try:
                    m = __import__(mod_name)
                    ver = getattr(m, "__version__", None)
                except Exception:
                    pass
                modules[label] = ver or "available"
            else:
                if critical:
                    dependency_status["critical_missing"].append(label)
                else:
                    dependency_status["optional_missing"].append(label)
        except Exception:
            if critical:
                dependency_status["critical_missing"].append(label)
            else:
                dependency_status["optional_missing"].append(label)
    if "python-pptx" not in modules:
        dependency_status["notes"].append("python-pptx is required to build editable PPTX; build stage will fail clearly.")
    if "pymupdf" not in modules and "pymupdf(fitz)" not in modules:
        dependency_status["notes"].append("PyMuPDF is unavailable; PDF extraction falls back to pdftotext/pdf-text-tool if present, and preview rendering falls back to pdftoppm.")
    if "PyYAML" not in modules:
        dependency_status["notes"].append("PyYAML is unavailable; native table extraction is skipped in favor of heuristic table extraction.")
    local_tools = which_all([
        "python3", "python", "soffice", "libreoffice", "lowriter", "libreoffice_headless",
        "pdftotext", "pdftoppm", "pdfinfo", "tesseract", "fc-list", "fc-match",
        "office-renderer", "office_render", "render-office", "render_pptx", "pptx2pdf", "pptx_to_pdf",
        "pdf-text-tool", "pdf_text_tool", "pdf-render-tool", "pdf_render_tool",
        "ocr-tool", "ocr_tool", "font-discovery", "font_discovery", "unoconv", "gs", "magick",
    ])
    info = {
        "schema": "paperdeck/case-info/v1",
        "skill_version": SKILL_VERSION,
        "input_dir": str(input_dir),
        "work_dir": str(work_dir),
        "case_id": case_id,
        "case_json": str(case_path) if case_path else None,
        "case_json_keys": sorted(case_obj.keys()) if isinstance(case_obj, dict) else [],
        "task_md": str(task_path) if task_path else None,
        "files": [{k: f[k] for k in ("path", "rel", "name", "size", "kind")} for f in files],
        "papers": [{"path": str(p), "rel": str(Path(p).relative_to(input_dir)).replace("\\", "/"), "size": Path(p).stat().st_size if Path(p).exists() else 0} for p in paper_files],
        "paper_candidates": [{"path": p["path"], "rel": p["rel"], "paper_score": p.get("paper_score", 0)} for p in papers_ranked],
        "template_pptx": template,
        "starting_deck_pptx": starter,
        "starting_deck_content": starting_deck_content,
        "slide_candidates": slide_roles,
        "materials": [f for f in files if f["kind"] in ("doc", "image", "text") and f["name"].lower() not in ("task.md", "readme.md")],
        "constraints": {
            "slide_count": slide_n,
            "slide_count_mode": slide_mode or "unknown",
            "slide_count_source": slide_src,
            "duration_minutes": duration,
            "duration_source": duration_src,
            "audience": audience,
            "audience_source": audience_src,
            "language": language,
            "language_source": language_src,
            "template_rules": template_rules,
            "template_priority": template_priority,
            "template_priority_source": template_priority_source,
        },
        "output_contract": contract,
        "contract_fields": contract_fields,
        "contract_paths": contract_paths,
        "resources_yaml": {
            "path": str(res_path) if res_path else None,
            "exists": bool(res_path),
            "tool_lines": tool_lines[:80],
        },
        "local_tools": local_tools,
        "python_modules": modules,
        "dependency_status": dependency_status,
        "warnings": warnings,
    }
    out_path = write_json(work_dir / "case_info.json", info)
    if args.json:
        print(json.dumps(info, ensure_ascii=False, indent=2))
    else:
        print(f"[case] id={case_id} input={input_dir}")
        print(f"[case] papers={len(paper_files)} template={template} starting_deck={starter}")
        c = info["constraints"]
        print(f"[case] slides={c['slide_count']} ({c['slide_count_mode']}, {c['slide_count_source']}) duration={c['duration_minutes']} language={c['language']} audience={c['audience']}")
        print(f"[case] contract_fields={contract_fields} contract_paths={contract_paths}")
        for w in warnings:
            print(f"[warn] {w}")
        print(f"[case] wrote {out_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
