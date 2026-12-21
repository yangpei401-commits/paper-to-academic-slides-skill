"""Shared helpers for the paper-to-academic-slides skill.

Pure standard-library helpers live here so every script can import them without
optional third-party packages.  Python 3.9+ is assumed.
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import sys
import unicodedata
import zipfile
from pathlib import Path

SKILL_VERSION = "1.2.1"
SKILL_ROOT = Path(__file__).resolve().parent.parent

TEXT_EXTS = {".md", ".txt", ".json", ".yaml", ".yml", ".csv", ".tsv", ".tex", ".bib", ".html", ".htm", ".xml", ".rst"}
PAPER_EXTS = {".pdf"}
SLIDE_EXTS = {".pptx", ".ppt", ".odp", ".potx", ".pot", ".ppsx"}
DOC_EXTS = {".docx", ".doc", ".odt"}
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".tif", ".tiff", ".svg", ".emf", ".bmp"}


def ensure_dir(path):
    p = Path(path)
    p.mkdir(parents=True, exist_ok=True)
    return p


def read_text(path, default=""):
    try:
        return Path(path).read_text(encoding="utf-8-sig", errors="replace")
    except Exception:
        return default


def read_json(path, default=None):
    try:
        return json.loads(Path(path).read_text(encoding="utf-8-sig"))
    except Exception:
        return default


def write_json(path, obj):
    ensure_dir(Path(path).parent)
    Path(path).write_text(json.dumps(obj, ensure_ascii=False, indent=2), encoding="utf-8")
    return str(path)


def write_text(path, text):
    ensure_dir(Path(path).parent)
    Path(path).write_text(text, encoding="utf-8")
    return str(path)


def sha256_file(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def relpath(path, base):
    try:
        return str(Path(path).resolve().relative_to(Path(base).resolve()))
    except Exception:
        return str(path)


def norm_ws(s):
    s = str(s or "")
    for a, b in (("ﬁ", "fi"), ("ﬂ", "fl"), ("ﬀ", "ff"), ("ﬃ", "ffi"), ("ﬄ", "ffl"), ("\u00ad", ""), ("\u200b", ""), ("\ufeff", "")):
        s = s.replace(a, b)
    s = re.sub(r"\s+", " ", unicodedata.normalize("NFC", s)).strip()
    # Remove spurious spaces introduced by line breaks between CJK characters/punctuation.
    s = re.sub(r"(?<=[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef])\s+(?=[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef])", "", s)
    return s


def norm_for_match(s):
    # Matching-only normalization: NFKC harmonizes full-width/CJK punctuation and
    # compatibility characters; display text keeps NFC via norm_ws().
    s = unicodedata.normalize("NFKC", norm_ws(s)).lower()
    s = s.replace("–", "-").replace("—", "-").replace("−", "-").replace("×", "x").replace("✕", "x")
    s = s.replace("μ", "u").replace("µ", "u").replace("％", "%")
    s = re.sub(r"[\s\u00a0]+", "", s)
    return s


def clip_text(s, n=160):
    s = norm_ws(s)
    if len(s) <= n:
        return s
    cut = s[: n - 1]
    for sep in ("。", ". ", "；", "; ", ", ", "，", " "):
        idx = cut.rfind(sep)
        if idx > n * 0.55:
            return cut[: idx + len(sep)].strip() + "…"
    return cut.rstrip() + "…"


def split_sentences(text):
    """Sentence splitter that keeps Chinese/English punctuation and decimals intact."""
    text = norm_ws(text)
    if not text:
        return []
    # Protect common abbreviations and decimals.
    protected = re.sub(r"(?<=\d)\.(?=\d)", "∯", text)
    parts = re.split(r"(?<=[。！？!?；;])\s*|(?<=[.])\s+(?=[A-Z0-9(\[“\"'])", protected)
    out = []
    for p in parts:
        p = p.replace("∯", ".").strip()
        if p:
            out.append(p)
    return out


def file_kind(path):
    ext = Path(path).suffix.lower()
    if ext in PAPER_EXTS:
        return "pdf"
    if ext in SLIDE_EXTS:
        return "slides"
    if ext in DOC_EXTS:
        return "doc"
    if ext in IMAGE_EXTS:
        return "image"
    if ext == ".json":
        return "json"
    if ext in TEXT_EXTS:
        return "text"
    return "other"


def list_files(root, max_depth=8):
    root = Path(root)
    out = []
    if not root.exists():
        return out
    for dirpath, dirnames, filenames in os.walk(root):
        rel_depth = len(Path(dirpath).relative_to(root).parts)
        if rel_depth >= max_depth:
            dirnames[:] = []
        dirnames[:] = [d for d in dirnames if d not in {".git", "__pycache__", "node_modules", ".venv", "venv"}]
        for fn in sorted(filenames):
            p = Path(dirpath) / fn
            try:
                size = p.stat().st_size
            except Exception:
                size = 0
            out.append({"path": str(p), "rel": str(p.relative_to(root)).replace("\\", "/"), "name": fn, "size": size, "kind": file_kind(p)})
    return out


def find_key_values(obj, key_aliases):
    """Recursively yield (key, value) where normalized key matches any alias."""
    aliases = {a.lower().replace("_", "").replace("-", "") for a in key_aliases}
    found = []
    if isinstance(obj, dict):
        for k, v in obj.items():
            nk = str(k).lower().replace("_", "").replace("-", "")
            if nk in aliases:
                found.append((k, v))
            found.extend(find_key_values(v, key_aliases))
    elif isinstance(obj, list):
        for item in obj:
            found.extend(find_key_values(item, key_aliases))
    return found


def first_string_matching(obj, key_aliases):
    for k, v in find_key_values(obj, key_aliases):
        if isinstance(v, str) and v.strip():
            return v.strip()
        if isinstance(v, (int, float)):
            return str(v)
    return None


def parse_pptx_meta(path):
    """Return lightweight metadata about a PPTX without requiring python-pptx."""
    info = {"path": str(path), "name": Path(path).name, "size": 0, "slide_count": None, "layout_count": None, "slide_names": [], "valid": False, "error": None}
    try:
        info["size"] = Path(path).stat().st_size
        if Path(path).suffix.lower() == ".pptx":
            with zipfile.ZipFile(path) as z:
                names = z.namelist()
                slides = [n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n)]
                layouts = [n for n in names if re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", n)]
                info["slide_count"] = len(slides)
                info["layout_count"] = len(layouts)
                info["valid"] = "ppt/presentation.xml" in names
                if not info["valid"] and "ppt/presentation.xml" in names:
                    info["valid"] = True
        else:
            info["valid"] = True
    except Exception as exc:
        info["error"] = str(exc)
    return info


def find_resources_yaml(input_dir=None, work_dir=None):
    candidates = []
    if input_dir:
        candidates += [Path(input_dir) / "environment" / "resources.yaml", Path(input_dir).parent / "environment" / "resources.yaml", Path(input_dir) / "resources.yaml"]
    if work_dir:
        candidates += [Path(work_dir).parent / "environment" / "resources.yaml", Path(work_dir) / "environment" / "resources.yaml"]
    candidates += [Path("/app/environment/resources.yaml"), Path("/environment/resources.yaml"), Path("environment/resources.yaml"), Path(__file__).resolve().parent.parent / "environment" / "resources.yaml"]
    for c in candidates:
        try:
            if c.exists() and c.is_file():
                return c, read_text(c)
        except Exception:
            pass
    return None, ""


def which_all(names):
    out = {}
    for name in names:
        found = shutil.which(name)
        if found:
            out[name] = found
    return out


def language_of_text(text):
    cn = len(re.findall(r"[\u4e00-\u9fff]", text or ""))
    en = len(re.findall(r"[A-Za-z]", text or ""))
    if cn == 0 and en == 0:
        return "zh"
    return "zh" if cn / max(1, cn + en * 0.25) > 0.3 else "en"


def default_work_outputs():
    return Path("/app/work") if Path("/app").exists() else Path.cwd() / "work"
