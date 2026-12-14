#!/usr/bin/env python3
"""Offline demo of the full pipeline (no network, no model): builds a temporary case from
example_input.json, runs prepare -> build (example_spec.json) -> finish, and prints the
status, the files and the verification summary. Usage: python3 run_demo.py [out_dir]"""
import json
import os
import subprocess
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
SCRIPTS = HERE.parent / "scripts"


def run(step, env, *args):
    r = subprocess.run([sys.executable, "-B", str(SCRIPTS / step), *args], env=env, capture_output=True, text=True, timeout=300)
    last = (r.stdout or "").strip().splitlines()[-1] if (r.stdout or "").strip() else ""
    try:
        return json.loads(last)
    except Exception:
        return {"ok": False, "raw": last or r.stderr[-400:]}


def main():
    root = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(tempfile.mkdtemp(prefix="route_demo_"))
    inp, work, out = root / "input", root / "work", root / "output"
    for d in (inp / "artifacts", work, out):
        d.mkdir(parents=True, exist_ok=True)
    case = json.loads((HERE / "example_input.json").read_text(encoding="utf-8"))
    lines = case.pop("_methods_text")
    (inp / "case.json").write_text(json.dumps(case, ensure_ascii=False, indent=1), encoding="utf-8")
    (inp / "task.md").write_text("# Task\n" + case["task"] + "\n", encoding="utf-8")
    (inp / "methods.md").write_text("\n".join(lines) + "\n", encoding="utf-8")  # line i -> span methods:p<i>-s01
    (inp / "artifacts" / "figure-workorder.json").write_text(json.dumps({"figure_id": "demo", "source": "methods.md"}), encoding="utf-8")
    env = dict(os.environ, ROUTE_INPUT_DIR=str(inp), ROUTE_WORK_DIR=str(work), ROUTE_OUTPUT_DIR=str(out), PYTHONDONTWRITEBYTECODE="1")
    p = run("prepare.py", env)
    (work / "route_spec.json").write_text((HERE / "example_spec.json").read_text(encoding="utf-8"), encoding="utf-8")
    b = run("build.py", env)
    f = run("finish.py", env)
    res = json.loads((out / "result.json").read_text(encoding="utf-8"))
    print(json.dumps({"prepare_ok": p.get("ok"), "build_status": b.get("status"), "build_hard_fails": b.get("hard_fails"),
                      "finish_status": f.get("status"), "result_status": res.get("status"),
                      "checks": (res.get("compliance_checks") or {}).get("summary"),
                      "files": sorted(str(x.relative_to(out)) for x in out.rglob("*") if x.is_file()),
                      "output_dir": str(out)}, ensure_ascii=False, indent=1))
    return 0 if res.get("status") == "complete" else 1


if __name__ == "__main__":
    sys.exit(main())
