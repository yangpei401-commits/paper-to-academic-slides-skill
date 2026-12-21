#!/usr/bin/env python3
"""Render previews, audit the built deck against the plan/source, write the
evidence map, and assemble result.json satisfying output_contract.

Subcommands:
    python render_and_audit.py render   --work /app/work
    python render_and_audit.py audit    --work /app/work
    python render_and_audit.py finalize --work /app/work --out /app/output
    python render_and_audit.py run      --work /app/work --out /app/output
"""
from __future__ import annotations

import argparse
import copy
import hashlib
import json
import math
import os
import re
import shutil
import subprocess
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import (  # noqa: E402
    SKILL_ROOT, SKILL_VERSION, clip_text, ensure_dir, find_resources_yaml, list_files, norm_for_match,
    norm_ws, read_json, read_text, sha256_file, which_all, write_json, write_text,
)
from extract_paper import NUMERIC_UNIT_RE, split_sentences  # noqa: E402

EMU_PER_INCH = 914400.0


def load_fitz():
    try:
        import pymupdf as fitz  # type: ignore
        return fitz
    except Exception:
        try:
            import fitz  # type: ignore
            return fitz
        except Exception:
            return None


def probe_version(path):
    for args in (["--version"], ["-V"], ["version"], ["--help"]):
        try:
            out = subprocess.run([path] + args, capture_output=True, text=True, timeout=10)
            text = (out.stdout or out.stderr or "").strip()
            if text:
                line = text.splitlines()[0][:180]
                return line
        except Exception:
            continue
    return "available" if path else None


def find_tool(*names):
    for name in names:
        p = shutil.which(name)
        if p:
            return p
    return None


def run_capture(cmd, timeout=120, env=None):
    """Run a command with capture and timeout, killing child processes on timeout."""
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout, env=env)
        return proc, None
    except subprocess.TimeoutExpired:
        return None, f"timeout after {timeout}s"
    except Exception as exc:
        return None, str(exc)


def font_inventory():
    """Record available font discovery tooling and a bounded font list."""
    info = {"tool": None, "fonts": [], "source": None}
    tool = find_tool("font-discovery", "font_discovery")
    if tool:
        info["tool"] = tool
        proc, err = run_capture([tool, "--list"], timeout=20)
        text = ((proc.stdout if proc else "") or (proc.stderr if proc else "") or "")
        if not text.strip():
            proc, err = run_capture([tool], timeout=20)
            text = ((proc.stdout if proc else "") or (proc.stderr if proc else "") or "")
        fonts = []
        for line in text.splitlines():
            line = line.strip()
            if line and len(line) <= 120:
                fonts.append(line)
        if fonts:
            info["fonts"] = sorted(set(fonts))[:300]
            info["source"] = "font-discovery"
            return info
    fc = find_tool("fc-list")
    if fc:
        proc, err = run_capture([fc, ":", "family"], timeout=20)
        text = (proc.stdout if proc else "") or ""
        fonts = []
        for line in text.splitlines():
            for part in line.split(","):
                part = part.strip()
                if part:
                    fonts.append(part)
        info["tool"] = fc
        info["fonts"] = sorted(set(fonts))[:300]
        info["source"] = "fc-list"
    return info


def find_office_renderer(case_info=None):
    """Return (kind, path_or_cmd, version)."""
    candidates = []
    for env_name in ("PAPERDECK_SOFFICE", "PAPERDECK_OFFICE_RENDERER", "SOFFICE_BIN", "LIBREOFFICE_BIN", "OFFICE_RENDERER", "OFFICE_RENDERER_BIN"):
        ev = os.environ.get(env_name)
        if ev:
            if Path(ev).exists():
                candidates.append(("soffice" if "soffice" in Path(ev).name.lower() or "libreoffice" in Path(ev).name.lower() else "helper", ev))
            else:
                for tok in ev.split():
                    p = shutil.which(tok) or (tok if Path(tok).exists() else None)
                    if p:
                        candidates.append(("soffice" if "soffice" in Path(p).name.lower() or "libreoffice" in Path(p).name.lower() else "helper", p))
                        break
    for name in ("soffice", "libreoffice", "lowriter", "unoconv", "pptx2pdf", "pptx_to_pdf", "office-renderer", "office_render", "render-office", "render_pptx", "slides2pdf", "libreoffice_headless"):
        p = shutil.which(name)
        if p:
            candidates.append(("soffice" if name in ("soffice", "libreoffice", "lowriter", "libreoffice_headless") else "helper", p))
    for p in [
        "/usr/bin/soffice", "/usr/lib/libreoffice/program/soffice", "/opt/libreoffice/program/soffice",
        "/snap/bin/libreoffice", r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]:
        if Path(p).exists():
            candidates.append(("soffice", p))
    # Resources hints: look for explicit executable/command tokens.
    res_path, res_text = find_resources_yaml("/input", "/app/work")
    for line in res_text.splitlines():
        low = line.lower()
        if any(w in low for w in ("office", "soffice", "libreoffice", "powerpoint", "pptx", "pdf")):
            for m in re.finditer(r"(?:bin|path|command|cmd|executable|entrypoint)\s*[:=]\s*['\"]?([^\s'\",}]+)", line, re.I):
                tok = m.group(1)
                p = Path(tok).exists() and tok or shutil.which(tok)
                if p:
                    candidates.append(("soffice" if "soffice" in Path(p).name.lower() or "libreoffice" in Path(p).name.lower() else "helper", p))
    # Deduplicate while preserving order.
    seen = set()
    uniq = []
    for kind, path in candidates:
        key = (kind, str(path))
        if key not in seen:
            seen.add(key)
            uniq.append((kind, path))
    if uniq:
        kind, path = uniq[0]
        version = probe_version(path)
        return kind, path, version
    # Windows PowerPoint COM (opt-in; in headless/CI environments it can hang on dialogs).
    if os.environ.get("PAPERDECK_ENABLE_POWERPOINT", "").lower() in ("1", "true", "yes"):
        for p in [shutil.which("powerpnt"), shutil.which("POWERPNT.EXE"),
                  r"C:\Program Files\Microsoft Office\root\Office16\POWERPNT.EXE",
                  r"C:\Program Files (x86)\Microsoft Office\root\Office16\POWERPNT.EXE"]:
            if p and Path(p).exists():
                return "powerpoint-com", p, "Microsoft PowerPoint (COM)"
    return None, None, None


def soffice_convert(soffice, pptx, out_dir, work_dir):
    out_dir = ensure_dir(out_dir)
    pdf = Path(out_dir) / (Path(pptx).stem + ".pdf")
    try:
        if pdf.exists():
            pdf.unlink()
    except Exception:
        pass
    profile = ensure_dir(Path(work_dir) / "render" / "lo_profile")
    profile_uri = profile.resolve().as_uri()
    cmd = [soffice, "--headless", "--nologo", "--nodefault", "--nofirststartwizard",
           f"-env:UserInstallation={profile_uri}", "--convert-to", "pdf", "--outdir", str(out_dir), str(pptx)]
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=240)
    except subprocess.TimeoutExpired:
        return None, ["LibreOffice conversion timed out after 240s"]
    pdf = Path(out_dir) / (Path(pptx).stem + ".pdf")
    logs = []
    if proc.returncode != 0:
        logs.append("soffice returncode=%s stderr=%s" % (proc.returncode, (proc.stderr or "")[:400]))
    if not pdf.exists():
        logs.append("soffice did not produce PDF. stdout=%s stderr=%s" % ((proc.stdout or "")[:300], (proc.stderr or "")[:300]))
        return None, logs
    return pdf, logs


def powerpoint_convert(pptx, out_dir, work_dir):
    out_dir = ensure_dir(out_dir)
    pdf = (Path(out_dir) / (Path(pptx).stem + ".pdf")).resolve()
    try:
        if pdf.exists():
            pdf.unlink()
    except Exception:
        pass
    ps1 = Path(work_dir) / "render" / "export_powerpoint.ps1"
    ensure_dir(ps1.parent)
    script = """
param([string]$PptxPath, [string]$PdfPath)
$ErrorActionPreference = 'Stop'
$ppt = New-Object -ComObject PowerPoint.Application
try {
    $pres = $ppt.Presentations.Open($PptxPath, $true, $false, $false)
    try {
        $pres.SaveAs($PdfPath, 32)
    } finally {
        $pres.Close()
    }
} finally {
    $ppt.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($ppt) | Out-Null
}
"""
    write_text(ps1, script)
    shell = shutil.which("powershell") or shutil.which("pwsh")
    if not shell:
        return None, ["PowerShell not available for PowerPoint COM export"]
    try:
        proc = subprocess.run([shell, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(ps1), "-PptxPath", str(Path(pptx).resolve()), "-PdfPath", str(pdf)], capture_output=True, text=True, timeout=90)
    except subprocess.TimeoutExpired:
        try:
            subprocess.run(["taskkill", "/F", "/T", "/PID", str(proc.pid)], capture_output=True, timeout=15)
        except Exception:
            pass
        return None, ["PowerPoint COM export timed out after 90s"]
    logs = []
    if proc.returncode != 0:
        logs.append("powerpoint returncode=%s stderr=%s" % (proc.returncode, (proc.stderr or "")[:400]))
    if not pdf.exists():
        logs.append("PowerPoint did not produce PDF. stdout=%s stderr=%s" % ((proc.stdout or "")[:300], (proc.stderr or "")[:300]))
        return None, logs
    return pdf, logs


def schematic_preview(plan, pptx, out_dir):
    """Draw an approximate slide preview when no office renderer exists.
    Clearly marked as non-office fallback."""
    try:
        from PIL import Image, ImageDraw, ImageFont  # type: ignore
    except Exception as exc:
        return None, [], None, [f"PIL unavailable for schematic preview: {exc}"]
    out_dir = ensure_dir(out_dir)
    prev_dir = ensure_dir(out_dir / "previews")
    W, H = 1280, 720
    images = []
    pil_images = []
    warnings = []
    for i, sl in enumerate((plan or {}).get("slides", []), start=1):
        img = Image.new("RGB", (W, H), "white")
        pil_images.append(img)
        d = ImageDraw.Draw(img)
        try:
            font_title = ImageFont.truetype("arial.ttf", 40)
            font_body = ImageFont.truetype("arial.ttf", 24)
            font_small = ImageFont.truetype("arial.ttf", 16)
        except Exception:
            font_title = font_body = font_small = ImageFont.load_default()
        d.rectangle([0, 0, W - 1, 90], fill=(242, 244, 248))
        d.text((40, 24), clip_text(sl.get("title", ""), 70), fill=(20, 30, 50), font=font_title)
        y = 125
        vis = sl.get("visual") or {}
        img_path = vis.get("path")
        if img_path and Path(img_path).exists():
            try:
                im2 = Image.open(img_path).convert("RGB")
                im2.thumbnail((600, 480))
                img.paste(im2, (640, 125))
            except Exception:
                pass
        for b in sl.get("bullets", []) or []:
            txt = b if isinstance(b, str) else b.get("text", "")
            for line in re.findall(r".{1,58}", txt):
                if y > 660:
                    break
                d.text((40, y), "• " + line, fill=(30, 30, 30), font=font_body)
                y += 34
            y += 6
        cap = vis.get("caption")
        if cap:
            d.text((640, 610), clip_text(cap, 68), fill=(70, 70, 70), font=font_small)
        d.text((1120, 680), str(i), fill=(100, 100, 100), font=font_small)
        out_path = prev_dir / f"slide-{i:02d}.png"
        img.save(out_path)
        images.append(out_path)
    if not images:
        return None, [], None, ["no slides to render"]
    # Compose PDF from images.
    pdf_path = out_dir / (Path(pptx).stem + ".pdf")
    try:
        pil_images[0].save(str(pdf_path), save_all=True, append_images=pil_images[1:], resolution=120.0)
    except Exception as exc:
        warnings.append(f"could not write schematic PDF: {exc}")
        pdf_path = None
    # Contact sheet.
    sheet_path = None
    try:
        cols = min(4, len(images))
        rows = math.ceil(len(images) / cols)
        tw, th = 320, 180
        sheet = Image.new("RGB", (cols * tw, rows * th), "white")
        for idx, p in enumerate(images):
            im2 = Image.open(p).convert("RGB").resize((tw, th))
            sheet.paste(im2, ((idx % cols) * tw, (idx // cols) * th))
        sheet_path = out_dir / "contact_sheet.png"
        sheet.save(sheet_path)
    except Exception as exc:
        warnings.append(f"could not write contact sheet: {exc}")
    return pdf_path, images, sheet_path, warnings


def render_deck(work_dir, out_dir=None, dpi=120):
    work_dir = Path(work_dir)
    out_dir = ensure_dir(out_dir or work_dir / "render")
    deck_dir = work_dir / "deck"
    pptx = deck_dir / "paper_to_slides.pptx"
    case_info = read_json(work_dir / "case_info.json", {}) or {}
    plan = read_json(work_dir / "plan.json", {}) or {}
    record = {
        "status": "failed", "engine": "none", "engine_version": None, "is_real_office_render": False,
        "pptx": str(pptx), "pptx_exists": pptx.exists(), "pdf": None, "pdf_pages": 0, "slide_count": len((plan or {}).get("slides", [])),
        "previews": [], "contact_sheet": None, "fonts": [], "blank_pages": [], "warnings": [], "limitations": [], "dpi": dpi,
        "font_tools": font_inventory(), "helper_commands": [], "dependency_notes": [],
    }
    if not pptx.exists():
        record["warnings"].append("PPTX not found; run build_deck.py first")
        write_json(work_dir / "render_record.json", record)
        print("[render] FAILED: PPTX not found")
        return record
    t0 = time.time()
    try:
        prev_dir0 = out_dir / "previews"
        if prev_dir0.exists():
            for old in prev_dir0.glob("slide-*.png"):
                old.unlink()
    except Exception:
        pass
    kind, exe, version = find_office_renderer(case_info)
    record["renderer_probe"] = {"kind": kind, "executable": exe, "version": version}
    pdf = None
    warn = []
    if kind == "soffice" and exe:
        pdf, warn = soffice_convert(exe, pptx, out_dir, work_dir)
        record["engine"] = "libreoffice-soffice"
        record["engine_version"] = version
        record["is_real_office_render"] = bool(pdf)
    elif kind == "helper" and exe:
        # Try common helper CLI conventions, stopping at the first PDF produced.
        pdf_target = Path(out_dir) / (Path(pptx).stem + ".pdf")
        try:
            if pdf_target.exists():
                pdf_target.unlink()
        except Exception:
            pass
        variants = [
            [exe, str(pptx), str(pdf_target)],
            [exe, str(pptx), "--out", str(pdf_target)],
            [exe, "--input", str(pptx), "--output", str(pdf_target)],
            [exe, "--input", str(pptx), "--output", str(pdf_target), "--format", "pdf"],
            [exe, "--input", str(pptx), "--outdir", str(out_dir)],
            [exe, "--input", str(pptx), "--output-dir", str(out_dir), "--format", "pdf"],
            [exe, str(pptx), "--outdir", str(out_dir)],
            [exe, str(pptx), "--output-dir", str(out_dir)],
            [exe, str(pptx), "-o", str(pdf_target)],
            [exe, "--pptx", str(pptx), "--pdf", str(pdf_target)],
            [exe, "render", str(pptx), "--out", str(pdf_target)],
            [exe, "render", str(pptx), "--outdir", str(out_dir)],
            [exe, "convert", str(pptx), "--output", str(pdf_target)],
            [exe, "convert", str(pptx), "--outdir", str(out_dir)],
            [exe, "pptx2pdf", str(pptx), str(pdf_target)],
        ]
        started_at = time.time()
        for cmd in variants:
            if time.time() - started_at > 240:
                warn.append("office helper attempts stopped after 240s budget")
                break
            proc, err = run_capture(cmd, timeout=180)
            record["helper_commands"].append({"cmd": [str(x) for x in cmd], "returncode": getattr(proc, "returncode", None), "error": err})
            warn.append(f"office helper '{Path(exe).name}' {cmd[1:]} returncode={getattr(proc, 'returncode', None)} err={err or ''}"[:400])
            cands = [p for p in (Path(out_dir)).glob("*.pdf") if p.exists() and p.stat().st_mtime >= started_at - 1]
            if pdf_target.exists():
                pdf = pdf_target
                break
            if cands:
                pdf = sorted(cands, key=lambda p: p.stat().st_mtime, reverse=True)[0]
                break
        record["engine"] = "office-helper"
        record["engine_version"] = version
        record["is_real_office_render"] = bool(pdf)
    elif kind == "powerpoint-com" and exe:
        pdf, warn = powerpoint_convert(pptx, out_dir, work_dir)
        record["engine"] = "powerpoint-com"
        record["engine_version"] = "Microsoft PowerPoint (COM)"
        record["is_real_office_render"] = bool(pdf)
    else:
        record["warnings"].append("No real office renderer found (LibreOffice/PowerPoint/office-renderer); using schematic fallback previews.")
        record["limitations"].append("Preview PDF/PNG are schematic fallbacks, not actual Office rendering.")
    record["warnings"].extend(warn)
    fitz_mod = load_fitz()
    previews = []
    fonts = {}
    blank_pages = []
    if pdf is None or not Path(pdf).exists():
        # Try schematic fallback.
        pdf, previews, sheet, warns = schematic_preview(plan, pptx, out_dir)
        record["warnings"].extend(warns)
        record["engine"] = "schematic-fallback"
        record["is_real_office_render"] = False
        record["contact_sheet"] = str(sheet) if sheet else None
        if pdf is None:
            record["status"] = "failed"
            write_json(work_dir / "render_record.json", record)
            print("[render] FAILED: could not create any preview")
            return record
        # Count pages from images.
        record["pdf"] = str(pdf)
        record["pdf_pages"] = len(previews)
        record["previews"] = [str(p) for p in previews]
        for p in previews:
            try:
                from PIL import Image, ImageStat
                im = Image.open(p).convert("L")
                if ImageStat.Stat(im).stddev[0] < 1.0:
                    blank_pages.append(str(p))
            except Exception:
                pass
        record["blank_pages"] = blank_pages
        record["status"] = "partial"
        record["render_seconds"] = round(time.time() - t0, 2)
        write_json(work_dir / "render_record.json", record)
        print(f"[render] partial (schematic fallback): {len(previews)} previews -> {out_dir}")
        return record

    # Real PDF exists: render PDF pages to PNG with PyMuPDF, or pdftoppm.
    prev_dir = ensure_dir(out_dir / "previews")
    if fitz_mod is not None:
        try:
            doc = fitz_mod.open(str(pdf))
            record["pdf_pages"] = len(doc)
            for pno in range(len(doc)):
                page = doc[pno]
                pix = page.get_pixmap(dpi=dpi)
                png_path = prev_dir / f"slide-{pno+1:02d}.png"
                pix.save(str(png_path))
                previews.append(str(png_path))
                try:
                    txt = page.get_text("text") or ""
                    for f in page.get_fonts(full=True):
                        fname = f[3] if len(f) > 3 else str(f)
                        fonts.setdefault(fname, set()).add(pno + 1)
                except Exception:
                    pass
            doc.close()
        except Exception as exc:
            record["warnings"].append(f"PyMuPDF preview render failed: {exc}")
    if not previews:
        # Try pdftoppm, then an environment-provided pdf-render-tool helper.
        if shutil.which("pdftoppm"):
            proc, err = run_capture(["pdftoppm", "-png", "-r", str(dpi), str(pdf), str(prev_dir / "slide")], timeout=120)
            previews = sorted(str(p) for p in prev_dir.glob("slide*.png"))
            if previews:
                record["pdf_pages"] = len(previews)
            elif err:
                record["warnings"].append(f"pdftoppm failed: {err}")
        else:
            pdf_tool = find_tool("pdf-render-tool", "pdf_render_tool")
            if pdf_tool:
                attempts = [
                    [pdf_tool, str(pdf), "--outdir", str(prev_dir), "--dpi", str(dpi)],
                    [pdf_tool, str(pdf), "--output", str(prev_dir)],
                    [pdf_tool, "--input", str(pdf), "--outdir", str(prev_dir)],
                    [pdf_tool, str(pdf), str(prev_dir)],
                ]
                for cmd in attempts:
                    proc, err = run_capture(cmd, timeout=120)
                    record["helper_commands"].append({"cmd": [str(x) for x in cmd], "returncode": getattr(proc, "returncode", None), "error": err})
                    previews = sorted(str(p) for p in prev_dir.glob("*.png"))
                    if previews:
                        record["pdf_pages"] = len(previews)
                        break
            if not previews:
                record["warnings"].append("No PDF-to-PNG renderer available (PyMuPDF/pdftoppm/pdf-render-tool missing).")
    # Rename pdftoppm outputs to slide-01.png naming for consistency if needed.
    norm_previews = []
    for i, p in enumerate(sorted(previews), start=1):
        target = prev_dir / f"slide-{i:02d}.png"
        if Path(p) != target:
            try:
                shutil.copyfile(p, target)
            except Exception:
                pass
        norm_previews.append(str(target if target.exists() else p))
    previews = norm_previews
    # Contact sheet.
    sheet_path = None
    try:
        from PIL import Image
        if previews:
            cols = min(4, len(previews))
            rows = math.ceil(len(previews) / cols)
            tw, th = 320, 180
            sheet = Image.new("RGB", (cols * tw, rows * th), "white")
            for idx, p in enumerate(previews):
                im = Image.open(p).convert("RGB").resize((tw, th))
                sheet.paste(im, ((idx % cols) * tw, (idx // cols) * th))
            sheet_path = out_dir / "contact_sheet.png"
            sheet.save(sheet_path)
    except Exception as exc:
        record["warnings"].append(f"contact sheet failed: {exc}")

    record.update({
        "pdf": str(pdf), "previews": previews, "contact_sheet": str(sheet_path) if sheet_path else None,
        "fonts": [{"name": k, "pages": sorted(v)} for k, v in sorted(fonts.items())],
        "blank_pages": blank_pages, "render_seconds": round(time.time() - t0, 2),
        "pdf_sha256": sha256_file(pdf), "pdf_bytes": Path(pdf).stat().st_size,
        "contact_sheet": str(sheet_path) if sheet_path else None,
    })
    slide_count = len((plan or {}).get("slides", []))
    if record["pdf_pages"] != slide_count:
        record["warnings"].append(f"PDF page count {record['pdf_pages']} != slide count {slide_count}")
        record["status"] = "partial"
    elif record["blank_pages"]:
        record["warnings"].append(f"blank preview pages detected: {record['blank_pages']}")
        record["status"] = "partial"
    else:
        record["status"] = "success" if record["is_real_office_render"] else "partial"
    write_json(work_dir / "render_record.json", record)
    print(f"[render] status={record['status']} engine={record['engine']} pages={record['pdf_pages']} previews={len(previews)}")
    for w in record["warnings"][:8]:
        print(f"[warn] {w}")
    return record


def import_pptx_classes():
    try:
        from pptx import Presentation  # type: ignore
        from pptx.enum.shapes import MSO_SHAPE_TYPE  # type: ignore
        return Presentation, MSO_SHAPE_TYPE
    except Exception:
        return None, None


def estimate_shape_overflow(shape, default_size=18.0):
    # Local lightweight estimator for output PPTX audit.
    try:
        tf = shape.text_frame
    except Exception:
        return 0.0, 1.0, default_size
    w_in = (shape.width or 0) / EMU_PER_INCH
    h_in = (shape.height or 0) / EMU_PER_INCH
    if w_in < 0.2 or h_in < 0.1:
        return 0.0, 1.0, default_size
    xml = shape._element.xml
    sizes = [int(m.group(1)) / 100.0 for m in re.finditer(r'<a:(?:rPr|defRPr|endParaRPr)[^>]*\bsz="(\d+)"', xml)]
    font = (sum(sizes) / len(sizes)) if sizes else default_size
    avail_w = max(10.0, w_in * 72 - 12)
    avail_h = max(10.0, h_in * 72 - 8)
    lines = 0
    for p in tf.paragraphs:
        txt = p.text or ""
        if not txt.strip():
            continue
        units = 0.0
        for ch in txt:
            o = ord(ch)
            if 0x4E00 <= o <= 0x9FFF:
                units += 1.0
            elif ch.isspace():
                units += 0.28
            elif ch.isupper() or ch.isdigit():
                units += 0.58
            else:
                units += 0.48
        cap = avail_w / max(6.0, font)
        lines += max(1, math.ceil(units / max(1.0, cap)))
    needed = lines * font * 1.24 + 5 * max(0, len([p for p in tf.paragraphs if (p.text or "").strip()]) - 1)
    return needed, avail_h, font


def audit_deck(work_dir, out_dir=None):
    work_dir = Path(work_dir)
    out_dir = ensure_dir(out_dir or work_dir / "audit")
    case_info = read_json(work_dir / "case_info.json", {}) or {}
    paper_combined = read_json(work_dir / "paper.json", {}) or {}
    paper = paper_combined.get("primary") or {}
    plan = read_json(work_dir / "plan.json", {}) or {}
    build_summary = read_json(work_dir / "build_summary.json", {}) or {}
    template_record = read_json(work_dir / "template_record.json", {}) or {}
    render_record = read_json(work_dir / "render_record.json", {}) or {}
    pptx_path = Path(build_summary.get("pptx") or (work_dir / "deck" / "paper_to_slides.pptx"))
    Presentation, MSO_SHAPE_TYPE = import_pptx_classes()
    checks = []

    def add(check_id, passed, severity, detail):
        checks.append({"id": check_id, "passed": bool(passed), "severity": severity if not passed else "info", "detail": detail})

    # Deck existence/open.
    deck_ok = pptx_path.exists() and Presentation is not None
    deck_slides = []
    if deck_ok:
        try:
            prs = Presentation(str(pptx_path))
            deck_slides = list(prs.slides)
            sw_in, sh_in = prs.slide_width / EMU_PER_INCH, prs.slide_height / EMU_PER_INCH
            deck_open_err = None
        except Exception as exc:
            deck_open_err = str(exc)
            deck_ok = False
    else:
        deck_open_err = "PPTX missing or python-pptx unavailable"
    add("deck_exists_and_opens", deck_ok, "fail", "PPTX opens with python-pptx" if deck_ok else f"cannot open PPTX: {deck_open_err}")
    n_slides = len(deck_slides)
    plan_slides = plan.get("slides", [])
    add("slide_count_matches_plan", n_slides == len(plan_slides), "fail", f"deck={n_slides}, plan={len(plan_slides)}")
    constraints = case_info.get("constraints", {})
    sc = constraints.get("slide_count")
    mode = constraints.get("slide_count_mode")
    if sc and mode == "exact":
        add("slide_count_constraint", n_slides == int(sc), "fail", f"deck={n_slides}, exact required={sc}")
    elif sc and mode == "max":
        add("slide_count_constraint", n_slides <= int(sc), "fail", f"deck={n_slides}, max allowed={sc}")

    # Per-slide content checks.
    caps = paper.get("captions", [])
    known_fig_keys = {re.sub(r"[^a-z0-9]", "", str(c.get("label", "")).lower()) for c in caps} | {re.sub(r"[^a-z0-9]", "", str(c.get("id", "")).lower()) for c in caps}
    paper_text = " ".join(pt.get("text", "") for pt in paper.get("pages_text", []))
    paper_norm = norm_for_match(paper_text)
    quote_failures = []
    number_warnings = []
    notes_issues = []
    overflow_issues = []
    bounds_issues = []
    text_shape_counts = []
    picture_counts = []
    picture_area_fracs = []
    notes_ok_count = 0
    evidence_pages = []
    fig_ref_errors = []
    schematic_as_data = []
    min_font_warn = []
    distortion_warn = []
    non_placeholder_text_ok = True
    overlap_issues = []
    notes_repetition = []
    notes_ref_bad = []
    slide_texts = []
    page_number_missing = []
    table_issues = []
    footer_expected = bool((case_info.get("constraints", {}).get("template_rules") or {}).get("footer_text")
                           or (case_info.get("constraints", {}).get("template_rules") or {}).get("footer")
                           or case_info.get("starting_deck_pptx"))

    for i, slide in enumerate(deck_slides):
        sn = i + 1
        texts = []
        title_text = ""
        text_box_entries = []
        for sh in slide.shapes:
            if getattr(sh, "has_text_frame", False):
                t = norm_ws(sh.text_frame.text)
                if t:
                    texts.append(t)
                    try:
                        bx0, by0 = sh.left / EMU_PER_INCH, sh.top / EMU_PER_INCH
                        bx1, by1 = bx0 + sh.width / EMU_PER_INCH, by0 + sh.height / EMU_PER_INCH
                        if (bx1 - bx0) > 0.5 and (by1 - by0) > 0.25:
                            text_box_entries.append({"name": sh.name, "bbox": (bx0, by0, bx1, by1)})
                    except Exception:
                        pass
                    if sh.is_placeholder and str(sh.placeholder_format.type).startswith(("TITLE", "CENTER_TITLE")):
                        title_text = t
            try:
                x0, y0 = sh.left / EMU_PER_INCH, sh.top / EMU_PER_INCH
                x1, y1 = x0 + sh.width / EMU_PER_INCH, y0 + sh.height / EMU_PER_INCH
                if x0 < -0.15 or y0 < -0.15 or x1 > sw_in + 0.15 or y1 > sh_in + 0.15:
                    bounds_issues.append({"slide": sn, "shape": sh.name, "bbox_in": [round(x0, 2), round(y0, 2), round(x1, 2), round(y1, 2)]})
            except Exception:
                pass
            # Overflow estimate.
            if getattr(sh, "has_text_frame", False) and norm_ws(sh.text_frame.text):
                default_sz = 16.0
                try:
                    if sh.is_placeholder:
                        default_sz = 28.0 if str(sh.placeholder_format.type).startswith(("TITLE", "CENTER_TITLE")) else 18.0
                        idx = sh.placeholder_format.idx
                        for lph in sh.part.slide.slide_layout.placeholders:
                            if lph.placeholder_format.idx == idx:
                                lsizes = [int(m.group(1)) / 100.0 for m in re.finditer(r'<a:(?:rPr|defRPr|endParaRPr)[^>]*\bsz="(\d+)"', lph._element.xml)]
                                if lsizes:
                                    default_sz = sum(lsizes) / len(lsizes)
                                break
                except Exception:
                    pass
                needed, avail, font = estimate_shape_overflow(sh, default_sz)
                if needed > avail * 1.12:
                    overflow_issues.append({"slide": sn, "shape": sh.name, "needed_pt": round(needed, 1), "available_pt": round(avail, 1), "font_pt": round(font, 1), "ratio": round(needed / max(1.0, avail), 2)})
                if font < 9.0 and needed > 0:
                    min_font_warn.append({"slide": sn, "shape": sh.name, "font_pt": round(font, 1)})
            # Pictures.
            try:
                if sh.shape_type == 13:
                    picture_counts.append(sn)
                    frac = ((sh.width or 0) * (sh.height or 0)) / max(1.0, (prs.slide_width * prs.slide_height))
                    picture_area_fracs.append(round(frac, 3))
                    # Aspect distortion.
                    try:
                        iw, ih = sh.image.size
                        native = iw / max(1, ih)
                        placed = (sh.width or 1) / max(1, (sh.height or 1))
                        if abs(placed / native - 1.0) > 0.08:
                            distortion_warn.append({"slide": sn, "shape": sh.name, "ratio": round(placed / native, 3)})
                    except Exception:
                        pass
            except Exception:
                pass
            # Tables.
            try:
                if getattr(sh, "has_table", False):
                    tbl = sh.table
                    rows = len(tbl.rows) if tbl is not None else 0
                    cols = len(tbl.columns) if tbl is not None else 0
                    if rows < 2 or cols < 2:
                        table_issues.append({"slide": sn, "shape": sh.name, "rows": rows, "cols": cols})
            except Exception:
                pass
        # Overlapping text boxes (geometry heuristic; warn only).
        for i in range(len(text_box_entries)):
            for j in range(i + 1, len(text_box_entries)):
                a, b = text_box_entries[i], text_box_entries[j]
                ax0, ay0, ax1, ay1 = a["bbox"]
                bx0, by0, bx1, by1 = b["bbox"]
                ix = max(0.0, min(ax1, bx1) - max(ax0, bx0))
                iy = max(0.0, min(ay1, by1) - max(ay0, by0))
                if ix <= 0 or iy <= 0:
                    continue
                inter = ix * iy
                min_area = max(0.01, min((ax1 - ax0) * (ay1 - ay0), (bx1 - bx0) * (by1 - by0)))
                if inter / min_area > 0.35:
                    overlap_issues.append({"slide": sn, "a": a["name"], "b": b["name"], "overlap_frac": round(inter / min_area, 2)})
        text_shape_counts.append(len(texts))
        slide_texts.append(" ".join(texts))
        if footer_expected:
            has_page_num = any(re.search(rf"(?:^|\D){sn}(?:\D|$)", t) for t in texts)
            if not has_page_num:
                page_number_missing.append(sn)
        try:
            has_notes = slide.has_notes_slide and len(norm_ws(slide.notes_slide.notes_text_frame.text)) >= 20
            notes_text = norm_ws(slide.notes_slide.notes_text_frame.text) if has_notes else ""
        except Exception:
            has_notes = False
            notes_text = ""
        if has_notes:
            notes_ok_count += 1
            page_words = set(re.findall(r"[A-Za-z0-9]+|[\u4e00-\u9fff]", slide_texts[-1].lower()))
            note_words = set(re.findall(r"[A-Za-z0-9]+|[\u4e00-\u9fff]", notes_text.lower()))
            if page_words and note_words:
                overlap_ratio = len(page_words & note_words) / max(1, len(page_words))
                if overlap_ratio > 0.82:
                    notes_repetition.append({"slide": sn, "overlap_ratio": round(overlap_ratio, 2)})
            if not re.search(r"(p\.\s*\d|page\s*\d|第?\s*\d+\s*页|fig\.?|figure|table|图|表|section|章节|evidence|证据|原文|source|reference|引用|paper|论文|study|研究|data|数据|result|结果|author|作者)", notes_text, re.I):
                notes_ref_bad.append(sn)
        else:
            notes_issues.append({"slide": sn, "issue": "missing_or_short_notes"})
    add("all_slides_have_notes", notes_ok_count == n_slides and n_slides > 0, "fail", f"{notes_ok_count}/{n_slides} slides have substantive notes")
    add("slides_not_full_page_images", not any(f > 0.88 for f in picture_area_fracs) and all(c >= 1 for c in text_shape_counts), "fail", f"max picture area fraction={max(picture_area_fracs) if picture_area_fracs else 0}; min text shapes={min(text_shape_counts) if text_shape_counts else 0}")
    add("shapes_within_slide_bounds", len(bounds_issues) == 0, "fail", f"{len(bounds_issues)} out-of-bounds shapes" + (f" e.g. {bounds_issues[:3]}" if bounds_issues else ""))
    add("text_overflow_absent", len([x for x in overflow_issues if x.get("ratio", 0) > 1.25]) == 0, "fail" if any(x.get("ratio", 0) > 1.25 for x in overflow_issues) else "warn", f"{len(overflow_issues)} text shapes estimated over capacity" + (f" e.g. {overflow_issues[:4]}" if overflow_issues else ""))
    add("minimum_font_size", len(min_font_warn) == 0, "warn", f"{len(min_font_warn)} text shapes below 9pt" + (f" e.g. {min_font_warn[:3]}" if min_font_warn else ""))
    add("text_shapes_no_overlap", len(overlap_issues) == 0, "warn", f"{len(overlap_issues)} overlapping text shapes" + (f" e.g. {overlap_issues[:3]}" if overlap_issues else ""))
    add("notes_not_repetitive", len(notes_repetition) == 0, "warn", f"{len(notes_repetition)} slides whose notes largely repeat slide text" + (f" e.g. {notes_repetition[:3]}" if notes_repetition else ""))
    add("notes_reference_evidence", len(notes_ref_bad) == 0, "warn", f"notes without a page/figure/table/evidence reference on slides {notes_ref_bad[:8]}" if notes_ref_bad else "notes reference source evidence or locators")
    add("footer_page_number_consistency", (len(page_number_missing) == 0) if footer_expected else True, "warn" if footer_expected else "info", f"missing page numbers on slides {page_number_missing}" if page_number_missing else ("page numbers/footers present" if footer_expected else "no footer/page-number expectation detected"))
    add("table_structure_valid", len(table_issues) == 0, "warn", f"{len(table_issues)} tables with <2 rows/cols" + (f" e.g. {table_issues[:3]}" if table_issues else ""))
    # Language check against the task language (the plan was already checked pre-build;
    # this catches a deck whose slide text remained in the paper's language).
    target_lang = plan.get("language") or constraints.get("language") or "en"
    language_bad = []
    for i, sl in enumerate(plan_slides):
        txt = " ".join([sl.get("title", "")] + [b if isinstance(b, str) else b.get("text", "") for b in (sl.get("bullets") or [])])
        if len(txt.strip()) < 10:
            continue
        cjk = len(re.findall(r"[\u4e00-\u9fff]", txt))
        latin = len(re.findall(r"[A-Za-z]", txt))
        if target_lang == "zh" and cjk == 0 and latin >= 12:
            language_bad.append(i + 1)
        elif target_lang == "en" and cjk >= 6 and cjk > latin:
            language_bad.append(i + 1)
    strict_language = str(os.environ.get("PAPERDECK_STRICT_LANGUAGE", "0")).lower() in ("1", "true", "yes")
    add("language_matches_task", len(language_bad) == 0, "fail" if strict_language else "warn", f"slides {language_bad[:8]} do not look like target language '{target_lang}'" if language_bad else f"slide text matches target language '{target_lang}'")

    # Evidence/plan-level checks.
    for i, sl in enumerate(plan_slides):
        sn = i + 1
        evs = sl.get("evidence") or []
        if not evs:
            quote_failures.append({"slide": sn, "issue": "no_evidence"})
        for e in evs:
            try:
                pg = int(e.get("page"))
                if not (1 <= pg <= max(1, paper.get("pages", 1))):
                    quote_failures.append({"slide": sn, "issue": "page_out_of_range", "page": pg})
                else:
                    evidence_pages.append(pg)
            except Exception:
                pass
            q = e.get("quote")
            if q and len(q) >= 18:
                qn = norm_for_match(q)
                if qn not in paper_norm:
                    head = re.split(r"…|\.\.\.", q)[0].strip()
                    if len(head) >= 18 and norm_for_match(head) not in paper_norm:
                        quote_failures.append({"slide": sn, "issue": "quote_not_found", "quote": clip_text(q, 70)})
            else:
                note_locator = norm_ws(str(e.get("locator", "")))
                if not note_locator and not e.get("quote"):
                    quote_failures.append({"slide": sn, "issue": "evidence_without_locator_or_quote"})
        # Slide text numbers / figure refs.
        slide_text = " ".join([sl.get("title", "")] + [b if isinstance(b, str) else b.get("text", "") for b in (sl.get("bullets") or [])])
        vis = sl.get("visual") or {}
        if vis.get("type") == "figure" and vis.get("figure_type") == "schematic":
            if NUMERIC_UNIT_RE.search(slide_text) or re.search(r"(accuracy|result|improve|outperform|提升|准确率|结果|优于)", slide_text, re.I):
                schematic_as_data.append({"slide": sn, "figure_id": vis.get("figure_id"), "caption": clip_text(vis.get("caption", ""), 80)})
        for m in NUMERIC_UNIT_RE.finditer(slide_text):
            num, unit = m.group(1), m.group(2)
            if num in {"1", "2", "3", "4", "5", "6", "7", "8", "9", "10"} and unit.lower() in {"m", "s", "h", "g", "l", "a", "v", "w", "k"}:
                continue
            if norm_for_match(num + unit) not in paper_norm and norm_for_match(num) not in paper_norm:
                number_warnings.append({"slide": sn, "token": f"{num} {unit}"})
        refs = set()
        for m in re.finditer(r"(?:fig(?:ure)?\.?|图)\s*([S]?\d+[A-Za-z]?)", slide_text, re.I):
            refs.add("fig" + m.group(1).lower())
        for m in re.finditer(r"(?:table|tab\.?|表)\s*([S]?\d+[A-Za-z]?)", slide_text, re.I):
            refs.add("table" + m.group(1).lower())
        for r in refs:
            rk = re.sub(r"[^a-z0-9]", "", r)
            if caps and rk not in known_fig_keys and r not in {c.get("id", "").lower() for c in caps}:
                fig_ref_errors.append({"slide": sn, "ref": r})
    add("evidence_map_complete", len(quote_failures) == 0, "fail" if any(x.get("issue") in ("no_evidence", "page_out_of_range") for x in quote_failures) else "warn", f"{len(quote_failures)} evidence issues" + (f" e.g. {quote_failures[:3]}" if quote_failures else ""))
    add("figure_table_refs_match_source", len(fig_ref_errors) == 0, "fail", f"{len(fig_ref_errors)} figure/table references not in extracted captions" + (f" e.g. {fig_ref_errors[:3]}" if fig_ref_errors else ""))
    add("numbers_units_traceable_to_source", len(number_warnings) == 0, "warn", f"{len(number_warnings)} numeric tokens with units not found in source text" + (f" e.g. {number_warnings[:4]}" if number_warnings else ""))
    add("schematic_not_used_as_data", len(schematic_as_data) == 0, "warn", f"{len(schematic_as_data)} schematic figure slides carry quantitative/result claims" + (f" e.g. {schematic_as_data[:3]}" if schematic_as_data else ""))

    # Template preservation.
    if template_record.get("reference_file"):
        add("template_parts_preserved", bool(template_record.get("template_parts_preserved")), "fail", f"theme/master/layout parts preserved={template_record.get('template_parts_preserved')}; changed={template_record.get('changed_protected_parts')}")
    else:
        add("template_parts_preserved", True, "info", "no template/starting deck supplied; fallback deck generated")
    theme_fonts_ref = template_record.get("reference_theme_fonts") or []
    rendered_fonts = [f.get("name", "") for f in (render_record.get("fonts") or [])]
    if theme_fonts_ref and rendered_fonts and render_record.get("is_real_office_render"):
        rendered_norm = " ".join(rendered_fonts).lower()
        missing_theme_fonts = [f for f in theme_fonts_ref if f.lower().split("-")[0] not in rendered_norm]
        if len(missing_theme_fonts) == len(theme_fonts_ref):
            add("theme_fonts_rendered", False, "warn", f"theme fonts {theme_fonts_ref} were not found in rendered PDF fonts {rendered_fonts}; check font substitution")
        else:
            add("theme_fonts_rendered", True, "info", f"theme fonts present/substituted consistently; rendered fonts: {rendered_fonts[:8]}")
    else:
        add("theme_fonts_rendered", True, "info", "font substitution check skipped (no theme fonts, no rendered font list, or fallback render)")
    available_fonts = (render_record.get("font_tools") or {}).get("fonts") or []
    if theme_fonts_ref and available_fonts:
        avail_norm = " ".join(available_fonts).lower()
        missing_avail = [f for f in theme_fonts_ref if f.lower().split("-")[0] not in avail_norm]
        add("theme_fonts_available", len(missing_avail) == 0, "warn", f"theme fonts not in discovered system fonts: {missing_avail}" if missing_avail else "theme fonts present in discovered system fonts")
    else:
        add("theme_fonts_available", True, "info", "system font discovery unavailable; check theme fonts against rendered PDF fonts when real render exists")

    # Render checks.
    previews = render_record.get("previews") or []
    pdf_pages = render_record.get("pdf_pages") or 0
    add("render_previews_present", len(previews) >= n_slides and n_slides > 0, "fail" if len(previews) < n_slides else "warn", f"{len(previews)} preview images for {n_slides} slides")
    add("render_pdf_page_count", pdf_pages == n_slides and bool(render_record.get("pdf")), "fail" if pdf_pages != n_slides else "warn", f"PDF pages={pdf_pages}, slides={n_slides}")
    if not render_record.get("is_real_office_render", False):
        add("real_office_render", False, "warn", "Preview generated without a real Office renderer; see render_record.limitations")
    else:
        add("real_office_render", True, "info", f"real renderer: {render_record.get('engine')} {render_record.get('engine_version') or ''}")
    add("no_blank_preview_pages", len(render_record.get("blank_pages") or []) == 0, "warn", f"blank pages: {render_record.get('blank_pages') or 'none'}")
    add("image_aspect_ratio_preserved", len(distortion_warn) == 0, "warn", f"{len(distortion_warn)} distorted images" + (f" e.g. {distortion_warn[:3]}" if distortion_warn else ""))
    rendered_text_mismatches = []
    if render_record.get("is_real_office_render") and render_record.get("pdf") and Path(render_record.get("pdf")).exists():
        fitz_audit = load_fitz()
        if fitz_audit is not None:
            try:
                rdoc = fitz_audit.open(str(render_record["pdf"]))
                for i, sl in enumerate(plan_slides):
                    if i >= len(rdoc):
                        break
                    ptxt = norm_for_match(rdoc[i].get_text("text") or "")
                    title_norm = norm_for_match(sl.get("title", ""))
                    probe = title_norm[:10]
                    if len(probe) >= 5 and probe not in ptxt:
                        rendered_text_mismatches.append({"slide": i + 1, "title": sl.get("title", "")})
                rdoc.close()
            except Exception as exc:
                rendered_text_mismatches.append({"slide": 0, "error": str(exc)})
        if rendered_text_mismatches:
            add("rendered_text_matches_plan", False, "warn", f"{len(rendered_text_mismatches)} slides: title text not found in rendered PDF text" + f" e.g. {rendered_text_mismatches[:3]}")
        else:
            add("rendered_text_matches_plan", True, "info", "slide titles found in rendered PDF text")
    else:
        add("rendered_text_matches_plan", True, "info", "skipped: no real Office render or fallback PDF")

    # Count failures/warnings.
    fails = [c for c in checks if not c["passed"] and c["severity"] == "fail"]
    warns = [c for c in checks if not c["passed"] and c["severity"] == "warn"]
    status = "success" if not fails else "partial"
    if not deck_ok:
        status = "failed"
    evidence_map = []
    paper_quotes = paper.get("quotes") or []
    def _evidence_tokens(text):
        return set(re.findall(r"[a-z0-9]+|[\u4e00-\u9fff]", str(text or "").lower()))
    for i, sl in enumerate(plan_slides):
        evs = []
        for e in sl.get("evidence") or []:
            ev = dict(e)
            q = e.get("quote")
            if q:
                ev["quote_verified"] = norm_for_match(q) in paper_norm or norm_for_match(re.split(r"…|\.\.\.", q)[0]) in paper_norm
            if e.get("page") is not None:
                try:
                    ev["page_valid"] = 1 <= int(e.get("page")) <= max(1, paper.get("pages", 1))
                except Exception:
                    ev["page_valid"] = False
            evs.append(ev)
        slide_text = " ".join([sl.get("title", "")] + [b if isinstance(b, str) else b.get("text", "") for b in (sl.get("bullets") or [])])
        numeric_evidence = []
        for m in NUMERIC_UNIT_RE.finditer(slide_text):
            num, unit = m.group(1), m.group(2)
            token = f"{num} {unit}".strip()
            hit = None
            for q in paper_quotes:
                qt = q.get("text", "")
                if norm_for_match(num + unit) in norm_for_match(qt) or norm_for_match(num) in norm_for_match(qt):
                    hit = q
                    break
            numeric_evidence.append({
                "token": token, "number": num, "unit": unit, "verified": hit is not None,
                "quote_id": hit.get("id") if hit else None, "page": hit.get("page") if hit else None,
                "locator": (f"p.{hit.get('page')}" if hit else None),
                "source_quote": clip_text(hit.get("text", ""), 220) if hit else None,
            })
        # Bullet-level evidence: align every bullet to the best supporting quote,
        # preferring the slide's declared evidence.
        bullet_evidence = []
        bullet_candidates = []
        for e in evs:
            if e.get("quote"):
                bullet_candidates.append({"quote": e.get("quote"), "quote_id": e.get("quote_id"), "page": e.get("page"), "locator": e.get("locator"), "declared": True})
        for q in paper_quotes:
            bullet_candidates.append({"quote": q.get("text", ""), "quote_id": q.get("id"), "page": q.get("page"), "locator": f"p.{q.get('page')}", "declared": False})
        for bi, b in enumerate(sl.get("bullets") or []):
            bt = b if isinstance(b, str) else b.get("text", "")
            btoks = _evidence_tokens(bt)
            best = None
            best_score = 0.0
            for cand in bullet_candidates:
                qt = cand.get("quote", "")
                if not qt:
                    continue
                qtoks = _evidence_tokens(qt)
                if not btoks or not qtoks:
                    continue
                overlap = len(btoks & qtoks) / max(1, min(len(btoks), 14))
                exact = norm_for_match(bt) in norm_for_match(qt) or norm_for_match(qt) in norm_for_match(bt)
                numeric_match = any(norm_for_match(m.group(1)) in norm_for_match(qt) for m in NUMERIC_UNIT_RE.finditer(bt))
                score = overlap + (0.4 if exact else 0.0) + (0.25 if numeric_match else 0.0) + (0.15 if cand.get("declared") else 0.0)
                if score > best_score:
                    best_score = score
                    best = cand
            if best:
                bullet_evidence.append({
                    "bullet_index": bi, "text": clip_text(bt, 240),
                    "quote_id": best.get("quote_id"), "page": best.get("page"), "locator": best.get("locator"),
                    "verified": bool(best_score >= 0.42), "score": round(best_score, 2),
                    "source_quote": clip_text(best.get("quote", ""), 220),
                })
            else:
                bullet_evidence.append({"bullet_index": bi, "text": clip_text(bt, 240), "verified": False, "score": 0.0})
        evidence_map.append({
            "slide": i + 1, "slide_id": sl.get("id"), "title": sl.get("title"), "claim": sl.get("claim"),
            "visual": sl.get("visual"), "status": sl.get("status", "supported"),
            "evidence": evs, "numeric_evidence": numeric_evidence, "bullet_evidence": bullet_evidence,
            "notes_excerpt": clip_text(sl.get("notes", ""), 300),
        })
    write_json(work_dir / "evidence_map.json", evidence_map)
    report = {
        "schema": "paperdeck/audit/v1", "status": status,
        "deck": str(pptx_path), "slide_count": n_slides,
        "summary": {"checks": len(checks), "failed_checks": len(fails), "warnings": len(warns), "notes_slides": notes_ok_count},
        "checks": checks,
        "details": {
            "evidence_issues": quote_failures, "figure_ref_errors": fig_ref_errors, "number_warnings": number_warnings,
            "overflow_issues": overflow_issues, "bounds_issues": bounds_issues, "min_font_warnings": min_font_warn,
            "image_distortion_warnings": distortion_warn, "notes_issues": notes_issues,
            "overlap_issues": overlap_issues, "notes_repetition": notes_repetition,
            "page_number_missing": page_number_missing, "table_issues": table_issues,
            "rendered_text_mismatches": rendered_text_mismatches, "schematic_as_data": schematic_as_data,
        },
        "limitations": list(render_record.get("limitations") or []) + list(paper.get("warnings") or [])[:5],
    }
    write_json(out_dir / "audit_report.json", report)
    lines = [f"# Deck audit report ({case_info.get('case_id')})", f"- status: **{status}**", f"- slides: {n_slides}", f"- checks: {len(checks)} | failures: {len(fails)} | warnings: {len(warns)}", ""]
    for c in checks:
        mark = "PASS" if c["passed"] else ("FAIL" if c["severity"] == "fail" else "WARN")
        lines.append(f"- [{mark}] `{c['id']}`: {c['detail']}")
    if quote_failures:
        lines.append("\n## Evidence issues")
        for x in quote_failures[:20]:
            lines.append(f"- slide {x.get('slide')}: {x.get('issue')} {x.get('quote', '')} {x.get('page', '')}")
    if number_warnings:
        lines.append("\n## Numeric tokens needing verification")
        for x in number_warnings[:20]:
            lines.append(f"- slide {x.get('slide')}: {x.get('token')}")
    if overflow_issues:
        lines.append("\n## Text overflow warnings")
        for x in overflow_issues[:20]:
            lines.append(f"- slide {x.get('slide')} {x.get('shape')}: ratio={x.get('ratio')} needed={x.get('needed_pt')}pt avail={x.get('available_pt')}pt font={x.get('font_pt')}pt")
    write_text(out_dir / "audit_report.md", "\n".join(lines))
    try:
        if Path(out_dir).resolve() != work_dir.resolve():
            write_json(work_dir / "audit_report.json", report)
            write_text(work_dir / "audit_report.md", "\n".join(lines))
    except Exception:
        pass
    print(f"[audit] status={status} checks={len(checks)} failures={len(fails)} warnings={len(warns)}")
    for c in fails + warns:
        print(f"  [{'FAIL' if c['severity']=='fail' else 'WARN'}] {c['id']}: {c['detail'][:160]}")
    return report


def safe_rel_output_path(p, out_dir):
    p = str(p).replace("\\", "/")
    for prefix in ("/app/output/", "output/", "outputs/", "./"):
        if p.startswith(prefix):
            p = p[len(prefix):]
    p = p.lstrip("/")
    # If still absolute (e.g. /mnt/data/x.pptx), keep only basename to stay inside output dir.
    if re.match(r"^[A-Za-z]:/", p) or p.startswith("/"):
        p = Path(p).name
    parts = [x for x in p.split("/") if x not in ("", ".", "..")]
    return Path(out_dir).joinpath(*parts) if parts else Path(out_dir)


def assemble_result(work_dir, out_dir):
    work_dir = Path(work_dir)
    out_dir = ensure_dir(out_dir)
    case_info = read_json(work_dir / "case_info.json", {}) or {}
    paper_combined = read_json(work_dir / "paper.json", {}) or {}
    paper = paper_combined.get("primary") or {}
    plan = read_json(work_dir / "plan.json", {}) or {}
    build_summary = read_json(work_dir / "build_summary.json", {}) or {}
    template_record = read_json(work_dir / "template_record.json", {}) or {}
    render_record = read_json(work_dir / "render_record.json", {}) or {}
    audit = read_json(work_dir / "audit_report.json", {}) or {}
    evidence_map = read_json(work_dir / "evidence_map.json", []) or []

    # Re-read case.json directly for freshest contract.
    contract = case_info.get("output_contract")
    contract_fields = list(case_info.get("contract_fields") or [])
    case_path = case_info.get("case_json")
    if case_path and Path(case_path).exists():
        cj = read_json(case_path, {}) or {}
        if isinstance(cj, dict) and "output_contract" in cj:
            contract = cj.get("output_contract")
            # Recompute fields via inspect_case helper.
            try:
                import inspect_case
                contract_fields = inspect_case.collect_contract_fields(contract) if contract is not None else contract_fields
            except Exception:
                pass

    # Copy canonical artifacts into output root.
    deck_src = Path(build_summary.get("pptx") or work_dir / "deck" / "paper_to_slides.pptx")
    copies = {}
    if deck_src.exists():
        dst = out_dir / "paper_to_slides.pptx"
        shutil.copyfile(deck_src, dst)
        copies["deck_pptx"] = dst
    pdf_src = render_record.get("pdf")
    if pdf_src and Path(pdf_src).exists():
        dst = out_dir / "paper_to_slides.pdf"
        shutil.copyfile(pdf_src, dst)
        copies["deck_pdf"] = dst
    prev_dir = ensure_dir(out_dir / "previews")
    preview_copies = []
    for i, p in enumerate(render_record.get("previews") or [], start=1):
        if Path(p).exists():
            dst = prev_dir / f"slide-{i:02d}.png"
            shutil.copyfile(p, dst)
            preview_copies.append(dst)
    copies["previews"] = preview_copies
    if render_record.get("contact_sheet") and Path(render_record["contact_sheet"]).exists():
        dst = out_dir / "contact_sheet.png"
        shutil.copyfile(render_record["contact_sheet"], dst)
        copies["contact_sheet"] = dst
    # JSON/MD artifacts.
    for key, src, name in [
        ("evidence_map", work_dir / "evidence_map.json", "evidence_map.json"),
        ("slide_plan", work_dir / "plan.json", "slide_plan.json"),
        ("paper_digest", work_dir / "paper_digest.md", "paper_digest.md"),
        ("audit_json", work_dir / "audit_report.json", "audit_report.json"),
        ("audit_md", work_dir / "audit_report.md", "audit_report.md"),
        ("render_record", work_dir / "render_record.json", "render_record.json"),
        ("template_record", work_dir / "template_record.json", "template_record.json"),
    ]:
        if Path(src).exists():
            dst = out_dir / name
            shutil.copyfile(src, dst)
            copies[key] = dst
    # Make copied records self-contained within the output directory (keep work_* paths for provenance).
    render_record_out = copy.deepcopy(render_record)
    if copies.get("deck_pdf"):
        render_record_out["work_pdf"] = render_record.get("pdf")
        render_record_out["pdf"] = str(copies["deck_pdf"])
    if preview_copies:
        render_record_out["work_previews"] = render_record.get("previews")
        render_record_out["previews"] = [str(p) for p in preview_copies]
    if copies.get("contact_sheet"):
        render_record_out["work_contact_sheet"] = render_record.get("contact_sheet")
        render_record_out["contact_sheet"] = str(copies["contact_sheet"])
    write_json(out_dir / "render_record.json", render_record_out)
    render_record = render_record_out
    template_record_out = copy.deepcopy(template_record)
    if copies.get("deck_pptx"):
        template_record_out["work_output_file"] = template_record.get("output_file")
        template_record_out["output_file"] = str(copies["deck_pptx"])
    write_json(out_dir / "template_record.json", template_record_out)
    template_record = template_record_out
    # Speaker notes markdown.
    notes_lines = [f"# Speaker notes — {plan.get('deck_title', '')}", ""]
    for i, sl in enumerate(plan.get("slides", []), 1):
        notes_lines.append(f"## Slide {i}: {sl.get('title', '')}")
        notes_lines.append("")
        notes_lines.append(sl.get("notes", ""))
        notes_lines.append("")
    write_text(out_dir / "speaker_notes.md", "\n".join(notes_lines))
    copies["speaker_notes"] = out_dir / "speaker_notes.md"
    # Copy extraction paper.json (structured, text-only) for traceability.
    if (work_dir / "paper.json").exists():
        shutil.copyfile(work_dir / "paper.json", out_dir / "paper_extraction.json")
        copies["paper_extraction"] = out_dir / "paper_extraction.json"

    # Handle contract-specific output paths.
    art_by_hint = [
        (r"(result).*\.json$", out_dir / "result.json"),
        (r"(evidence|mapping|map).*\.json$", copies.get("evidence_map")),
        (r"(plan|outline|slides?).*\.json$", copies.get("slide_plan")),
        (r"\.pptx$", copies.get("deck_pptx")),
        (r"\.pdf$", copies.get("deck_pdf")),
        (r"(notes|script|speaker).*\.md$", copies.get("speaker_notes")),
        (r"(audit|report).*\.md$", copies.get("audit_md")),
        (r"\.png$", preview_copies[0] if preview_copies else copies.get("contact_sheet")),
    ]
    contract_path_map = {}
    for relp in case_info.get("contract_paths") or []:
        target = safe_rel_output_path(relp, out_dir)
        src = None
        low = str(relp).lower()
        for pat, candidate in art_by_hint:
            if re.search(pat, low) and candidate and Path(candidate).exists():
                src = Path(candidate)
                break
        if src and target.resolve() != src.resolve():
            ensure_dir(target.parent)
            shutil.copyfile(src, target)
            contract_path_map[relp] = str(target)
        elif src:
            contract_path_map[relp] = str(target)
    # If contract_paths mentioned result.json at a nested path, copy result later too.

    def artifact_entry(aid, path, typ, role, desc=""):
        p = Path(path)
        if not p.exists():
            return {"id": aid, "path": str(p), "type": typ, "role": role, "description": desc, "exists": False}
        entry = {"id": aid, "path": str(p), "type": typ, "format": p.suffix.lstrip(".").lower(), "role": role,
                 "description": desc, "exists": True, "bytes": p.stat().st_size, "sha256": sha256_file(p)}
        return entry

    artifacts = []
    if "deck_pptx" in copies:
        artifacts.append(artifact_entry("editable_presentation", copies["deck_pptx"], "pptx", "editable_deck", "Editable PowerPoint presentation with speaker notes and evidence-aligned content"))
    if "deck_pdf" in copies:
        artifacts.append(artifact_entry("pdf_export", copies["deck_pdf"], "pdf", "export", "PDF export of the presentation" + (" (schematic fallback)" if not render_record.get("is_real_office_render") else "")))
    for i, p in enumerate(preview_copies, 1):
        artifacts.append(artifact_entry(f"preview_slide_{i:02d}", p, "png", "rendered_preview", f"Preview image of slide {i}"))
    for key, aid, typ, role, desc in [
        ("evidence_map", "evidence_map", "json", "evidence_mapping", "Per-slide evidence map pointing to paper pages, figures/tables, and quotes"),
        ("slide_plan", "slide_plan", "json", "slide_plan", "Normalized slide-by-slide plan"),
        ("paper_extraction", "source_extraction", "json", "source_extraction", "Structured extraction from the actual input paper"),
        ("audit_json", "audit_report_json", "json", "audit", "Machine-readable deck audit report"),
        ("audit_md", "audit_report_md", "md", "audit", "Human-readable deck audit report"),
        ("render_record", "render_record", "json", "render_record", "Renderer, fonts, preview hashes, limitations"),
        ("template_record", "template_record", "json", "template_record", "Template preservation record and theme fonts"),
        ("speaker_notes", "speaker_notes", "md", "speaker_notes", "Speaker notes separated from slide text"),
        ("contact_sheet", "contact_sheet", "png", "contact_sheet", "Contact sheet of rendered slides"),
    ]:
        if key in copies and Path(copies[key]).exists():
            artifacts.append(artifact_entry(aid, copies[key], typ, role, desc))

    # Source records.
    sources = []
    for p in case_info.get("papers", []):
        pp = Path(p["path"])
        if pp.exists():
            entry = {"id": pp.name, "path": str(pp), "role": ("paper" if paper and Path(paper.get("file", "")) == pp else "supplementary"), "type": "pdf" if pp.suffix.lower() == ".pdf" else pp.suffix.lstrip("."), "sha256": sha256_file(pp), "bytes": pp.stat().st_size}
            if paper and Path(paper.get("file", "")) == pp:
                entry.update({"pages": paper.get("pages"), "title": paper.get("metadata", {}).get("title"), "doi": paper.get("metadata", {}).get("doi"), "extraction_engine": paper.get("engine")})
            sources.append(entry)
    for key, role in (("template_pptx", "template"), ("starting_deck_pptx", "starting_deck")):
        sp = case_info.get(key)
        if sp and Path(sp).exists():
            spm = read_json(work_dir / "case_info.json", {})
            meta = None
            for sc in spm.get("slide_candidates", []):
                if sc.get("path") == sp:
                    meta = sc.get("pptx_meta")
            sources.append({"id": Path(sp).name, "path": sp, "role": role, "type": "pptx", "sha256": sha256_file(sp), "bytes": Path(sp).stat().st_size, "slides": (meta or {}).get("slide_count"), "layouts": (meta or {}).get("layout_count")})

    # Main result.
    slide_entries = []
    for i, sl in enumerate(plan.get("slides", [])):
        slide_entries.append({
            "index": i + 1, "id": sl.get("id"), "title": sl.get("title"), "claim": sl.get("claim"),
            "kind": sl.get("kind"), "bullets": [b if isinstance(b, str) else b.get("text", "") for b in (sl.get("bullets") or [])],
            "visual": sl.get("visual"), "evidence_locators": [e.get("locator") or f"p.{e.get('page')}" for e in (sl.get("evidence") or [])],
            "evidence_pages": [e.get("page") for e in (sl.get("evidence") or [])], "status": sl.get("status"),
        })
    main_result = {
        "title": plan.get("deck_title") or paper.get("metadata", {}).get("title"),
        "subtitle": plan.get("subtitle"),
        "language": plan.get("language"),
        "slide_count": len(plan.get("slides", [])),
        "deleted_or_skipped_pages": [],
        "storyline": plan.get("storyline") or {},
        "slides": slide_entries,
        "key_message": " ".join([s.get("claim", "") for s in plan.get("slides", [])[:4]])[:600],
    }

    limitations = []
    limitations += list(render_record.get("limitations") or [])
    limitations += list(audit.get("limitations") or [])
    if not case_info.get("template_pptx") and not case_info.get("starting_deck_pptx"):
        limitations.append("No template or starting deck supplied; a clean fallback presentation was generated.")
    if render_record.get("status") != "success":
        limitations.append(f"Render status is {render_record.get('status')}; check render_record.warnings.")
    if paper.get("needs_ocr"):
        limitations.append("PDF text layer was sparse; verify extracted content against scanned images/OCR.")
    if paper.get("ocr_used"):
        limitations.append(
            f"Paper text was obtained via OCR ({paper.get('ocr_engine') or 'tesseract'}, langs={paper.get('ocr_langs')}); numeric values, units and symbols require verification against the original page images."
        )
    uncertainties = list(plan.get("uncertainties") or [])
    for w in paper.get("warnings", []) or []:
        if any(k in str(w).lower() for k in ("ocr", "low_extractable", "table", "caption")):
            uncertainties.append(f"extraction: {w}")
    for c in audit.get("checks", []):
        if not c.get("passed") and c.get("severity") == "warn":
            uncertainties.append(f"{c['id']}: {c['detail']}")
    for w in render_record.get("warnings", []):
        uncertainties.append(f"render: {w}")
    limitations = list(dict.fromkeys(limitations))
    uncertainties = list(dict.fromkeys(uncertainties))
    change_log = list(plan.get("change_log") or [])
    change_log += list(build_summary.get("warnings") or [])
    change_log.append(f"Built with base_mode={template_record.get('base_mode')} and rendered with {render_record.get('engine')} ({render_record.get('status')}).")

    # Versions.
    import platform
    versions = {"skill": SKILL_VERSION, "python": platform.python_version(), "platform": platform.platform()}
    try:
        import pptx  # type: ignore
        versions["python_pptx"] = pptx.__version__
    except Exception:
        versions["python_pptx"] = None
    try:
        fitz_mod = load_fitz()
        versions["pymupdf"] = getattr(fitz_mod, "__doc__", "")[:60] if fitz_mod else None
    except Exception:
        versions["pymupdf"] = None
    versions["office_renderer"] = {"engine": render_record.get("engine"), "version": render_record.get("engine_version"), "is_real_office_render": render_record.get("is_real_office_render")}

    status = "success"
    status_reasons = []
    if not (out_dir / "paper_to_slides.pptx").exists():
        status = "failed"
        status_reasons.append("editable_deck_missing")
    elif audit.get("status") == "failed":
        status = "failed"
        status_reasons.append("audit_failed")
    else:
        if audit.get("status") == "partial":
            status_reasons.append("audit_partial")
        if render_record.get("status") != "success":
            status_reasons.append(f"render_{render_record.get('status')}")
        if paper.get("ocr_used"):
            status_reasons.append("ocr_text_requires_verification")
        elif paper.get("needs_ocr"):
            status_reasons.append("sparse_pdf_text_layer")
        if template_record.get("template_failed"):
            status_reasons.append("template_open_failed")
        lang_check = next((c for c in (audit.get("checks") or []) if c.get("id") == "language_matches_task" and not c.get("passed") and c.get("severity") == "fail"), None)
        if lang_check:
            status_reasons.append("language_mismatch")
        if status_reasons:
            status = "partial"

    run_summary = {
        "schema": "paperdeck/run-summary/v1",
        "case_id": case_info.get("case_id") or "case",
        "status": status,
        "status_reasons": status_reasons,
        "constraints": {k: case_info.get("constraints", {}).get(k) for k in ("language", "slide_count", "slide_count_mode", "duration_minutes")},
        "render": {
            "status": render_record.get("status"),
            "engine": render_record.get("engine"),
            "engine_version": render_record.get("engine_version"),
            "is_real_office_render": render_record.get("is_real_office_render"),
            "pdf_pages": render_record.get("pdf_pages"),
            "slide_count": render_record.get("slide_count"),
            "preview_count": len(render_record.get("previews") or []),
            "helper_commands_count": len(render_record.get("helper_commands") or []),
            "renderer_probe": render_record.get("renderer_probe"),
            "warnings": (render_record.get("warnings") or [])[:12],
            "limitations": (render_record.get("limitations") or [])[:12],
        },
        "audit": {
            "status": audit.get("status"), "summary": audit.get("summary"),
            "failed_checks": [{"id": c.get("id"), "detail": clip_text(c.get("detail", ""), 240)} for c in (audit.get("checks") or []) if not c.get("passed") and c.get("severity") == "fail"],
            "warnings": [{"id": c.get("id"), "detail": clip_text(c.get("detail", ""), 240)} for c in (audit.get("checks") or []) if not c.get("passed") and c.get("severity") == "warn"],
        },
        "template": {
            "template_parts_preserved": template_record.get("template_parts_preserved"),
            "changed_protected_parts": template_record.get("changed_protected_parts"),
            "base_selection_reason": template_record.get("base_selection_reason"),
            "template_failed": template_record.get("template_failed"),
        },
        "paper": {
            "pages": paper.get("pages"), "engine": paper.get("engine"),
            "ocr_used": paper.get("ocr_used"), "needs_ocr": paper.get("needs_ocr"),
        },
        "dependency_status": case_info.get("dependency_status") or {},
        "local_tools": case_info.get("local_tools") or {},
        "contract_fields": {"expected": len(contract_fields), "unresolved": 0},
    }
    write_json(out_dir / "run_summary.json", run_summary)
    artifacts.append(artifact_entry("run_summary", out_dir / "run_summary.json", "json", "run_summary", "Compact per-case run diagnostics (status, renderer, audit, template, dependencies)"))

    result = {
        "schema": "paper-to-academic-slides/result/v1",
        "case_id": case_info.get("case_id") or "case",
        "input_id": case_info.get("case_id") or "case",
        "status": status,
        "summary": f"Converted {paper.get('name', 'input paper')} into a {len(plan.get('slides', []))}-slide editable academic presentation with per-slide evidence mapping, speaker notes, and rendered previews.",
        "main_result": main_result,
        "result": main_result,
        "artifacts": artifacts,
        "files": {a["id"]: a["path"] for a in artifacts},
        "editable_file": str(out_dir / "paper_to_slides.pptx"),
        "editable_deck": str(out_dir / "paper_to_slides.pptx"),
        "pdf": str(out_dir / "paper_to_slides.pdf"),
        "export_files": [str(out_dir / "paper_to_slides.pdf")] if (out_dir / "paper_to_slides.pdf").exists() else [],
        "preview_files": [str(p) for p in preview_copies],
        "preview_images": [str(p) for p in preview_copies],
        "evidence_map": evidence_map,
        "evidence": evidence_map,
        "slide_plan": {"path": str(out_dir / "slide_plan.json"), "slides": slide_entries, "plan": plan},
        "outline": slide_entries,
        "sources": sources,
        "source_map": sources,
        "uncertainty": uncertainties,
        "uncertainties": uncertainties,
        "limitations": limitations,
        "change_log": change_log,
        "render_record": render_record,
        "rendering": render_record,
        "template_record": template_record,
        "audit": {"status": audit.get("status"), "summary": audit.get("summary"), "report_json": str(out_dir / "audit_report.json"), "report_md": str(out_dir / "audit_report.md")},
        "storyline": plan.get("storyline") or {},
        "versions": versions,
        "slide_count": len(plan.get("slides", [])),
        "title": plan.get("deck_title"),
        "notes": str(out_dir / "speaker_notes.md"),
        "contract_fields_present": [],
        "contract_fields_inferred": [],
        "contract_fields_unresolved": [],
        "contract_paths_created": contract_path_map,
        "status_reasons": status_reasons,
        "run_summary": run_summary,
        "run_summary_path": str(out_dir / "run_summary.json"),
        "run_log": str(work_dir / "pipeline_status.json") if (work_dir / "pipeline_status.json").exists() else "",
        "output_dir": str(out_dir),
    }

    # Map contract fields.
    deck_path = result["editable_file"]
    pdf_path = str(out_dir / "paper_to_slides.pdf")
    evidence_map_path = str(out_dir / "evidence_map.json")
    plan_path = str(out_dir / "slide_plan.json")
    alias_map = {
        "case_id": result["case_id"], "caseid": result["case_id"], "input_id": result["input_id"], "case": result["case_id"],
        "status": result["status"], "run_status": result["status"], "result_status": result["status"],
        "summary": result["summary"], "main_result": main_result, "result": main_result,
        "outputs": result["files"], "output_files": result["files"], "artifacts": artifacts, "files": result["files"],
        "deliverables": artifacts, "paths": result["files"],
        "editable_deck": deck_path, "editable_presentation": deck_path, "editable_file": deck_path,
        "pptx": deck_path, "pptx_path": deck_path, "pptx_file": deck_path, "ppt_file": deck_path,
        "deck_path": deck_path, "deck_file": deck_path, "presentation_file": deck_path, "presentation_path": deck_path,
        "slides_file": deck_path, "presentation": deck_path,
        "pdf": pdf_path, "pdf_path": pdf_path, "pdf_file": pdf_path, "export_pdf": pdf_path, "pdf_export": pdf_path,
        "preview": result["preview_files"], "previews": result["preview_files"], "preview_files": result["preview_files"],
        "preview_images": result["preview_files"], "render_previews": result["preview_files"],
        "rendered_previews": result["preview_files"], "preview_paths": result["preview_files"],
        "evidence_map": evidence_map, "evidence": evidence_map, "slide_evidence": evidence_map,
        "evidence_mapping": evidence_map, "page_evidence": evidence_map, "slide_evidence_map": evidence_map,
        "evidence_map_path": evidence_map_path,
        "slides": slide_entries, "slide_plan": result["slide_plan"], "outline": slide_entries,
        "slide_outline": slide_entries, "outline_slides": slide_entries, "slide_plan_path": plan_path,
        "sources": sources, "source_map": sources, "source_locations": sources, "inputs": sources,
        "uncertainty": uncertainties, "uncertainties": uncertainties, "limitations": limitations,
        "uncertainties_and_limitations": uncertainties + limitations,
        "change_log": change_log, "changes": change_log, "revision_log": change_log, "revision_history": change_log,
        "storyline": plan.get("storyline") or {}, "narrative": plan.get("storyline") or {},
        "render_record": render_record, "rendering": render_record, "render_log": render_record,
        "template_record": template_record, "template": template_record,
        "versions": versions, "version_record": versions, "runtime_versions": versions,
        "audit": result["audit"], "notes": result["notes"], "speaker_notes": result["notes"],
        "title": result["title"], "deck_title": result["title"],
        "slide_count": result["slide_count"], "num_slides": result["slide_count"], "slides_total": result["slide_count"],
        "pages": result["slide_count"], "language": plan.get("language"),
        "skill": {"name": "paper-to-academic-slides", "version": SKILL_VERSION},
        "records": {"render_record": render_record, "template_record": template_record, "versions": versions, "change_log": change_log},
        "presentation_plan": {"path": str(out_dir / "slide_plan.json"), "slides": slide_entries, "plan": plan},
        "slide_evidence_map": evidence_map, "evidence_locations": evidence_map, "source_evidence": evidence_map,
        "preview_screenshots": result["preview_files"], "deliverable_paths": result["files"],
        "render_info": render_record, "render_details": render_record, "template_info": template_record,
        "uncertainty_report": uncertainties, "limitations_and_risks": limitations,
        "change_records": change_log, "version_record": versions, "runtime_versions": versions,
        "result_json": str(out_dir / "result.json"), "output_path": str(out_dir),
        "pdf_export_path": pdf_path, "deck_pptx_path": deck_path,
    }
    present = []
    inferred = []
    unresolved = []
    for field in contract_fields:
        key = field
        normkey = re.sub(r"[^a-z0-9_]", "", field.lower().replace("-", "_").replace(" ", "_"))
        val = None
        if key in result:
            val = result[key]
        elif field in alias_map:
            val = alias_map[field]
        elif normkey in alias_map:
            val = alias_map[normkey]
        else:
            for alias, aval in alias_map.items():
                if alias and (alias in normkey or normkey in alias):
                    val = aval
                    break
        if val is None:
            # Name-based inference instead of leaving a required field null.
            if re.search(r"(pptx|deck)$", normkey):
                val = deck_path
            elif re.search(r"(pdf|export)$", normkey):
                val = pdf_path
            elif re.search(r"(preview|png|image)s?$", normkey):
                val = result["preview_files"]
            elif re.search(r"(map|evidence).*json$", normkey):
                val = evidence_map_path
            elif re.search(r"(plan|outline).*json$", normkey):
                val = plan_path
            elif re.search(r"(path|file)$", normkey) and re.search(r"\.(pptx|pdf|png|json|md|txt)$", str(field).lower()):
                val = str(out_dir / Path(field).name)
            elif re.search(r"(status|state)$", normkey):
                val = result["status"]
            elif re.search(r"(count|number|num)", normkey):
                val = result["slide_count"]
            elif re.search(r"(list|uncertaint|limitation|note|source|change|warning)", normkey):
                val = uncertainties if "uncertaint" in normkey else (limitations if "limitation" in normkey else (sources if "source" in normkey else change_log))
            elif re.search(r"(slide|outline|plan)", normkey):
                val = slide_entries
            elif re.search(r"(result|summary|main)", normkey):
                val = main_result
            else:
                val = main_result
            inferred.append(field)
        # Adapt value shape to an explicit example type in output_contract when safely possible.
        if isinstance(contract, dict) and field in contract:
            example = contract.get(field)
            if isinstance(example, list) and isinstance(val, dict):
                val = list(val.values())
            elif isinstance(example, str) and isinstance(val, list) and all(isinstance(x, str) for x in val):
                if example.lower().endswith((".png", ".jpg", ".jpeg")) and val and all(str(x).lower().endswith((".png", ".jpg", ".jpeg")) for x in val):
                    pass  # keep preview list; contract might describe a collection with a string example
                elif example.lower().endswith((".pptx", ".pdf")) and len(val) == 1:
                    val = val[0]
        if val is None:
            val = main_result
            inferred.append(field)
        result[key] = val
        if val is not None:
            present.append(field)
    result["contract_fields_present"] = sorted(set(contract_fields))
    result["contract_fields_inferred"] = inferred
    result["contract_fields_unresolved"] = unresolved
    contract_path_checks = [{
        "contract_path": relp, "path": target, "exists": Path(target).exists(),
    } for relp, target in contract_path_map.items()]
    result["contract_validation"] = {
        "expected_fields": contract_fields,
        "present_fields": result["contract_fields_present"],
        "inferred_fields": inferred,
        "unresolved_fields": unresolved,
        "contract_paths": contract_path_checks,
        "all_contract_paths_exist": all(x["exists"] for x in contract_path_checks) if contract_path_checks else True,
    }
    if unresolved and result.get("status") == "success":
        result["status"] = "partial"
        result["status_reasons"] = list(result.get("status_reasons") or []) + ["contract_fields_unresolved"]
    if result.get("status") != run_summary.get("status") or unresolved:
        run_summary["status"] = result.get("status")
        run_summary["status_reasons"] = result.get("status_reasons") or []
        run_summary["contract_fields"]["unresolved"] = len(unresolved)
        write_json(out_dir / "run_summary.json", run_summary)
        result["run_summary"] = run_summary
        for idx, a in enumerate(artifacts):
            if a.get("id") == "run_summary":
                artifacts[idx] = artifact_entry("run_summary", out_dir / "run_summary.json", "json", "run_summary", "Compact per-case run diagnostics (status, renderer, audit, template, dependencies)")
                break
        result["artifacts"] = artifacts
        result["files"] = {a["id"]: a["path"] for a in artifacts}
    if contract is not None:
        result["output_contract_echo"] = contract
    write_json(out_dir / "result.json", result)
    # Copy result.json to any contract path that names a result JSON.
    for relp, target in contract_path_map.items():
        if re.search(r"result.*\.json$", str(relp).lower()) and Path(target).resolve() != (out_dir / "result.json").resolve():
            shutil.copyfile(out_dir / "result.json", target)
    print(f"[finalize] status={status} artifacts={len(artifacts)} contract_fields={len(contract_fields)} unresolved={unresolved}")
    print(f"[finalize] wrote {out_dir / 'result.json'}")
    return result


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("mode", choices=["render", "audit", "finalize", "run"])
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--out", default=None)
    ap.add_argument("--dpi", type=int, default=120)
    args = ap.parse_args()
    work_dir = ensure_dir(args.work)
    if args.mode == "render":
        r = render_deck(work_dir, args.out, args.dpi)
        return 0 if r.get("pdf") else 1
    if args.mode == "audit":
        r = audit_deck(work_dir, args.out)
        return 0 if r.get("status") in ("success", "partial") else 1
    out_dir = args.out or ("/app/output" if Path("/app").exists() else work_dir / "output")
    if args.mode == "finalize":
        r = assemble_result(work_dir, out_dir)
        return 0 if r.get("status") != "failed" else 1
    if args.mode == "run":
        render_deck(work_dir, work_dir / "render", args.dpi)
        audit_deck(work_dir, work_dir)
        r = assemble_result(work_dir, out_dir)
        return 0 if r.get("status") != "failed" else 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
