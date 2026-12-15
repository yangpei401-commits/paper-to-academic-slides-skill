#!/usr/bin/env python3
"""End-to-end pipeline: inspect -> extract -> draft plan (if missing) ->
normalize/check -> build PPTX -> render -> audit -> finalize result.json.

Usage:
    python run_pipeline.py --input /input --work /app/work --output /app/output
"""
from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent


def run_step(name, cmd, cwd=None, timeout=300):
    print(f"\n=== [{name}] {' '.join(str(c) for c in cmd)} ===", flush=True)
    env = os.environ.copy()
    try:
        proc = subprocess.run([str(c) for c in cmd], cwd=cwd, capture_output=True, text=True, timeout=timeout, env=env)
    except subprocess.TimeoutExpired:
        print(f"[{name}] TIMEOUT after {timeout}s")
        return 124, "", "timeout"
    out = (proc.stdout or "").rstrip()
    err = (proc.stderr or "").rstrip()
    if out:
        print(out)
    if err:
        print("[stderr]", err[-2000:])
    print(f"=== [{name}] exit={proc.returncode} ===", flush=True)
    return proc.returncode, out, err


def write_failure_result(work, output, stage, reason, input_dir=None):
    """Always leave a contract-visible result.json when a fatal step stops the pipeline."""
    result_path = Path(output) / "result.json"
    if result_path.exists():
        return False
    sys.path.insert(0, str(HERE))
    try:
        from common import SKILL_VERSION, read_json, write_json, sha256_file
    except Exception:
        return False
    work = Path(work)
    output = Path(output)
    case_info = read_json(work / "case_info.json", {}) or {}
    paper = read_json(work / "paper.json", {}) or {}
    case_id = case_info.get("case_id")
    case_obj_fallback = {}
    if not case_id:
        try:
            in_dir = Path(input_dir) if input_dir else Path("/input")
            for cand in (in_dir / "case.json", in_dir / "input" / "case.json"):
                cobj = read_json(cand, {}) if cand.exists() else {}
                if isinstance(cobj, dict):
                    if not case_obj_fallback:
                        case_obj_fallback = cobj
                    for k in ("case_id", "caseid", "id", "input_id", "sample_id", "instance_id"):
                        if isinstance(cobj.get(k), (str, int)) and str(cobj.get(k)).strip():
                            case_id = str(cobj.get(k)).strip()
                            break
                if case_id:
                    break
        except Exception:
            pass
    case_id = case_id or "unknown-case"
    contract_fields = case_info.get("contract_fields") or []
    if not contract_fields and case_obj_fallback:
        try:
            from inspect_case import collect_contract_fields, find_key_values
            for k, v in find_key_values(case_obj_fallback, ["output_contract", "outputcontract", "deliverable_contract", "输出契约"]):
                contract_fields = collect_contract_fields(v)
                break
        except Exception:
            pass
    summary = {"status": "failed", "stage": stage, "reason": reason, "case_id": case_id, "artifacts": []}
    sources = []
    for f in case_info.get("files", []) or []:
        try:
            p = Path(f.get("path", ""))
            if p.exists() and p.is_file():
                sources.append({"id": f.get("name") or p.name, "path": str(p), "kind": f.get("kind"), "size": p.stat().st_size, "sha256": sha256_file(p)})
        except Exception:
            pass
    result = {
        "schema": "paper-to-slides-result/v1",
        "case_id": case_id,
        "status": "failed",
        "main_result": summary,
        "editable_file": None,
        "editable_deck": None,
        "pdf": None,
        "preview_images": [],
        "preview_files": [],
        "artifacts": [],
        "files": [],
        "evidence_map": [],
        "slide_plan": {"path": None, "slides": []},
        "sources": sources,
        "uncertainty": [f"Pipeline stopped at {stage}: {reason}"],
        "uncertainties": [f"Pipeline stopped at {stage}: {reason}"],
        "limitations": ["Fatal stage failure; no fabricated deck or scientific claims were produced."],
        "change_log": [f"Failed at {stage}: {reason}"],
        "render_record": {"status": "not_run", "is_real_office_render": False},
        "template_record": {},
        "audit": {"status": "not_run"},
        "versions": {"skill": SKILL_VERSION, "python": sys.version.split()[0]},
        "error": {"stage": stage, "reason": reason},
        "contract_fields_present": [],
        "contract_fields_inferred": [],
        "contract_fields_unresolved": [],
        "contract_paths_created": {},
    }
    for field in contract_fields or []:
        if field not in result:
            result[field] = summary
        result["contract_fields_present"].append(field)
    write_json(result_path, result)
    return True


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--input", default="/input")
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--output", default=None)
    ap.add_argument("--case", default=None)
    ap.add_argument("--plan", default=None)
    ap.add_argument("--dpi", type=int, default=120)
    ap.add_argument("--redraft", action="store_true", help="overwrite an existing plan.json with a fresh draft")
    ap.add_argument("--extract-only", action="store_true")
    ap.add_argument("--no-render", action="store_true")
    args = ap.parse_args()
    work = Path(args.work)
    work.mkdir(parents=True, exist_ok=True)
    output = Path(args.output) if args.output else (Path("/app/output") if Path("/app").exists() else work / "output")
    output.mkdir(parents=True, exist_ok=True)
    py = sys.executable or "python3"
    plan_path = Path(args.plan) if args.plan else work / "plan.json"
    steps = []

    def step(name, args_list, timeout=300, allow_fail=False):
        rc, out, err = run_step(name, [py] + args_list, timeout=timeout)
        steps.append({"step": name, "returncode": rc})
        if rc != 0 and not allow_fail:
            raise SystemExit(f"Pipeline stopped at {name} (exit {rc})")
        return rc

    failed = None
    try:
        # 1 inspect
        inspect_cmd = [str(HERE / "inspect_case.py"), args.input, "--work", str(work)]
        if args.case:
            inspect_cmd += ["--case", args.case]
        step("inspect", inspect_cmd)
        # 2 extract
        step("extract", [str(HERE / "extract_paper.py"), "--input", args.input, "--work", str(work)])
        if args.extract_only:
            return 0
        # 3 plan
        if args.redraft or not plan_path.exists():
            step("plan_draft", [str(HERE / "plan_deck.py"), "draft", "--work", str(work)])
        else:
            step("plan_normalize", [str(HERE / "plan_deck.py"), "normalize", "--work", str(work), "--fix-count"], allow_fail=True)
        # Always normalize/check actual plan path.
        if plan_path.resolve() != (work / "plan.json").resolve():
            # Copy external plan into work/plan.json for downstream scripts.
            import shutil
            shutil.copyfile(plan_path, work / "plan.json")
            step("plan_normalize", [str(HERE / "plan_deck.py"), "normalize", "--work", str(work), "--fix-count"], allow_fail=True)
        step("plan_check", [str(HERE / "plan_deck.py"), "check", "--work", str(work)], allow_fail=True)
        # 4 build
        step("build", [str(HERE / "build_deck.py"), "--work", str(work), "--out", str(work / "deck")])
        # 5 render
        if not args.no_render:
            step("render", [str(HERE / "render_and_audit.py"), "render", "--work", str(work), "--dpi", str(args.dpi)], timeout=360)
        # 6 audit
        step("audit", [str(HERE / "render_and_audit.py"), "audit", "--work", str(work)], timeout=180)
        # 7 finalize
        step("finalize", [str(HERE / "render_and_audit.py"), "finalize", "--work", str(work), "--out", str(output)], timeout=180)
    except SystemExit as exc:
        failed = str(exc)
    except Exception as exc:
        failed = f"{type(exc).__name__}: {exc}"

    if failed is not None:
        stage = "pipeline"
        if "Pipeline stopped at " in failed:
            stage = failed.split("Pipeline stopped at ", 1)[1].split(" ", 1)[0]
        reason = failed
        try:
            paper = json.loads((work / "paper.json").read_text(encoding="utf-8")) if (work / "paper.json").exists() else {}
            pr = paper.get("primary") or {}
            if pr.get("error"):
                reason += f" | extraction_error={pr.get('error')}"
        except Exception:
            pass
        wrote = write_failure_result(work, output, stage, reason, input_dir=args.input)
        status = {
            "status": "failed",
            "input": args.input, "work": str(work), "output": str(output),
            "stage": stage, "error": reason, "steps": steps,
            "result_json": str(output / "result.json"),
            "result_json_exists": (output / "result.json").exists(),
            "failure_result_written": wrote,
        }
        (work / "pipeline_status.json").write_text(json.dumps(status, ensure_ascii=False, indent=2), encoding="utf-8")
        print("\n=== pipeline failed ===")
        print(json.dumps(status, ensure_ascii=False, indent=2))
        return 1

    status = {
        "status": "completed",
        "input": args.input, "work": str(work), "output": str(output),
        "steps": steps,
        "result_json": str(output / "result.json"),
        "result_json_exists": (output / "result.json").exists(),
        "pptx_exists": (output / "paper_to_slides.pptx").exists(),
        "pdf_exists": (output / "paper_to_slides.pdf").exists(),
    }
    (work / "pipeline_status.json").write_text(json.dumps(status, ensure_ascii=False, indent=2), encoding="utf-8")
    print("\n=== pipeline complete ===")
    print(json.dumps(status, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
