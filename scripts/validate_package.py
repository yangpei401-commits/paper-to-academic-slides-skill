#!/usr/bin/env python3
"""Validate the paper-to-academic-slides skill package.

Checks: text-only files, file count/size/total limits, no symlinks, required files,
YAML frontmatter in SKILL.md, Python syntax, JSON examples, and no credential-like
strings.  Usage:
    python3 validate_package.py [--root /path/to/skill_root] [--json]
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

TEXT_EXTS = {".md", ".py", ".json", ".txt", ".yaml", ".yml", ".csv", ".toml", ".cfg", ".ini"}
ALLOWED_EXTRA = {"LICENSE", "GITHUB_URL.txt"}
BINARY_EXT_ERROR = {".pptx", ".ppt", ".potx", ".pdf", ".docx", ".xlsx", ".png", ".jpg", ".jpeg", ".gif", ".zip", ".whl", ".pyc", ".so", ".dll", ".exe"}
REQUIRED = [
    "SKILL.md", "SUBMISSION.md",
    "scripts/inspect_case.py", "scripts/extract_paper.py", "scripts/plan_deck.py",
    "scripts/build_deck.py", "scripts/render_and_audit.py", "scripts/run_pipeline.py",
    "references/input-output-contract.md", "references/paper-extraction-and-evidence.md",
    "references/plan-schema.md", "references/template-and-render-contract.md",
    "references/quality-checklist.md", "references/troubleshooting.md",
]
SECRET_PATTERNS = [
    re.compile(r"\basp_[A-Za-z0-9]{20,}\b"),
    re.compile(r"\bsk-[A-Za-z0-9_-]{20,}\b"),
    re.compile(r"\bgh[pousr]_[A-Za-z0-9]{20,}\b"),
    re.compile(r"\bgithub_pat_[A-Za-z0-9_]{20,}\b"),
    re.compile(r"(?i)\bBearer\s+[A-Za-z0-9._\-]{20,}"),
    re.compile(r"(?i)(?:api[_-]?key|token|secret|password)\s*[:=]\s*['\"]?[A-Za-z0-9_\-]{16,}"),
    re.compile(r"(?i)\b(?:PLAYGROUND_TOKEN|GITHUB_TOKEN|GH_TOKEN|OPENAI_API_KEY)\s*[:=]\s*['\"]?[A-Za-z0-9_\-]{12,}"),
    re.compile(r"\bAKIA[0-9A-Z]{16}\b"),
]
WINDOWS_ABS_RE = re.compile(r"\b[A-Za-z]:\\[^\s\"'`]+")


def parse_frontmatter(text):
    if not text.startswith("---"):
        return None, "SKILL.md must start with YAML frontmatter (---)"
    m = re.match(r"^---\s*\n(.*?)\n---\s*\n", text, re.S)
    if not m:
        return None, "SKILL.md frontmatter must be closed with ---"
    block = m.group(1)
    data = {}
    for line in block.splitlines():
        if not line.strip() or line.lstrip().startswith("#"):
            continue
        if ":" not in line:
            return None, f"invalid frontmatter line: {line!r}"
        k, v = line.split(":", 1)
        v = v.strip()
        if len(v) >= 2 and v[0] == v[-1] and v[0] in "\"'":
            v = v[1:-1]
        data[k.strip()] = v
    return data, None


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--root", default=None)
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()
    root = Path(args.root).resolve() if args.root else Path(__file__).resolve().parent.parent
    errors = []
    warnings = []
    files = []
    total_bytes = 0
    for p in sorted(root.rglob("*")):
        if p.is_dir():
            if p.name in ("__pycache__", ".git", ".pytest_cache"):
                errors.append(f"forbidden directory present: {p.relative_to(root)}")
            continue
        if p.is_symlink():
            errors.append(f"symlink not allowed: {p.relative_to(root)}")
            continue
        rel = p.relative_to(root).as_posix()
        ext = p.suffix.lower()
        size = p.stat().st_size
        total_bytes += size
        files.append({"path": rel, "size": size})
        if ext in BINARY_EXT_ERROR or (ext not in TEXT_EXTS and p.name not in ALLOWED_EXTRA):
            errors.append(f"non-text or disallowed file: {rel}")
        if size > 500 * 1024:
            errors.append(f"file exceeds 500KB: {rel} ({size} bytes)")
        try:
            text = p.read_text(encoding="utf-8")
        except Exception as exc:
            errors.append(f"not readable as UTF-8 text: {rel} ({exc})")
            continue
        for pat in SECRET_PATTERNS:
            if pat.search(text):
                errors.append(f"credential-like string found in {rel}")
        if ext in (".md", ".json", ".txt", ".py") and WINDOWS_ABS_RE.search(text):
            warnings.append(f"Windows absolute path-like text in {rel}; prefer portable paths in docs unless documenting a platform convention")
        if ext == ".py":
            try:
                compile(text, str(p), "exec")
            except SyntaxError as exc:
                errors.append(f"python syntax error in {rel}: {exc}")
        if ext == ".json":
            try:
                json.loads(text)
            except Exception as exc:
                errors.append(f"invalid JSON in {rel}: {exc}")
        if rel == "SKILL.md":
            fm, err = parse_frontmatter(text)
            if err:
                errors.append(err)
            else:
                name = fm.get("name", "")
                desc = fm.get("description", "")
                if not name or not re.fullmatch(r"[a-z0-9][a-z0-9-]{1,62}", name):
                    errors.append(f"SKILL.md frontmatter name invalid: {name!r} (use lowercase/hyphen)")
                if not desc or len(desc) < 20:
                    errors.append("SKILL.md frontmatter description missing/too short")
                for script in re.findall(r"scripts/([A-Za-z0-9_]+\.py)", text):
                    if not (root / "scripts" / script).exists():
                        errors.append(f"SKILL.md references missing script: scripts/{script}")
    for req in REQUIRED:
        if not (root / req).exists():
            errors.append(f"missing required file: {req}")
    if len(files) > 50:
        errors.append(f"too many files: {len(files)} (max 50)")
    if total_bytes > 2 * 1024 * 1024:
        errors.append(f"total size {total_bytes} bytes exceeds 2MB")
    result = {
        "root": str(root),
        "status": "ok" if not errors else "failed",
        "file_count": len(files),
        "total_bytes": total_bytes,
        "errors": errors,
        "warnings": warnings,
    }
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print(f"[package] status={result['status']} files={len(files)} total_bytes={total_bytes}")
        for e in errors:
            print(f"  [ERROR] {e}")
        for w in warnings:
            print(f"  [WARN] {w}")
    return 0 if not errors else 1


if __name__ == "__main__":
    sys.exit(main())
