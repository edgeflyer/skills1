#!/usr/bin/env python3
"""示例 / demo: a complete run on small synthetic data, no other files needed.

    python3 examples/run_demo.py [output_dir]            (default: ./chart_demo)
    python3 examples/run_demo.py --edit [output_dir]     replay examples/example_edit_case.json (an edit task)

It writes a tiny case (CSV with an n.d. cell and an SEM column, a JSON-Schema output_contract),
runs prepare.py -> build.py with the spec below, and prints what to look at.
The data are invented for the demo; the printed results are not a formal case result.
"""
import json
import os
import subprocess
import sys
from pathlib import Path

SCRIPTS = Path(__file__).resolve().parent.parent / "scripts"
EDIT = "--edit" in sys.argv
argv = [a for a in sys.argv[1:] if a != "--edit"]
root = Path(argv[0] if argv else ("chart_demo_edit" if EDIT else "chart_demo")).resolve()
inp, work, out = root / "input", root / "work", root / "output"
for d in (inp, work, out):
    d.mkdir(parents=True, exist_ok=True)
env = dict(os.environ, CHART_INPUT_DIR=str(inp), CHART_WORK_DIR=str(work), CHART_OUTPUT_DIR=str(out), PYTHONDONTWRITEBYTECODE="1")


def run(step):
    p = subprocess.run([sys.executable, "-B", str(SCRIPTS / step)], env=env, capture_output=True, text=True, timeout=900)
    last = (p.stdout.strip().splitlines() or ["{}"])[-1]
    print(f"[{step}] exit {p.returncode}: {last[:400]}")
    return p.returncode


if EDIT:  # self-contained edit example: every input is inside the JSON
    ex = json.loads((Path(__file__).resolve().parent / "example_edit_case.json").read_text(encoding="utf-8"))
    for name, text in ex["files"].items():
        (inp / name).write_text(text, encoding="utf-8")
    (inp / "case.json").write_text(json.dumps(ex["case"], ensure_ascii=False, indent=1), encoding="utf-8")
    (work / "chart_spec.json").write_text(json.dumps(ex["chart_spec_written_by_the_model"], ensure_ascii=False, indent=1), encoding="utf-8")
    (work / "state.json").unlink(missing_ok=True)
    if run("prepare.py") or run("build.py") not in (0,):
        sys.exit(1)
    res = json.loads((out / "result.json").read_text(encoding="utf-8"))
    diff = json.loads((out / "edit" / "edit_diff.json").read_text(encoding="utf-8"))
    print("\nstatus:", res["status"], "| meaning preserved:", diff.get("meaning_preserved"), "| unit factor:", diff.get("unit_factor_applied"))
    print("text removed:", diff.get("text_removed")[:6], "| added:", diff.get("text_added")[:6])
    print("open:", out / "figure3b.svg", "|", out / "edit" / "edit_diff.json", "|", out / "verification.json")
    sys.exit(0)

(inp / "demo_data.csv").write_text(
    "mouse,WT Day 0 (pg/mL),WT Day 3 (pg/mL),KO Day 0 (pg/mL),KO Day 3 (pg/mL)\n"
    "m1,10.6,74.1,13.8,32.9\nm2,11.4,87.6,8.1,29.6\nm3,19.2,79.4,14.3,27.5\n"
    "m4,7.5,71.0,7.6,34.5\nm5,13.5,81.0,10.0,n.d.\nm6,11.3,73.6,8.3,33.0\n", encoding="utf-8")
contract = {"type": "object", "required": ["case_id", "status", "figure", "issues"], "additionalProperties": False,
            "properties": {"case_id": {"type": "string"}, "status": {"type": "string", "enum": ["success", "partial", "failed"]},
                           "figure": {"type": "object", "required": ["svg", "pdf", "png"],
                                      "properties": {"svg": {"type": "string"}, "pdf": {"type": "string"}, "png": {"type": "string"}}},
                           "issues": {"type": "array"}}}
(inp / "case.json").write_text(json.dumps({"case_id": "demo-example", "task": "Bar chart of serum IL-6, mean ± SEM with replicate dots.",
                                           "output_contract": contract}, indent=1), encoding="utf-8")
spec = {"figure": {"name": "demo_fig", "style": "nature", "width": "single", "height_mm": 60, "dpi": 300},
        "panels": [{"id": "a", "type": "bar", "y_label": "Serum IL-6 (pg/mL)", "error": "sem", "show_points": True,
                    "series": [{"name": "WT", "data": {"Day 0": "S1!B2:B7", "Day 3": "S1!C2:C7"}},
                               {"name": "KO", "data": {"Day 0": "S1!D2:D7", "Day 3": "S1!E2:E7"}}]}]}
(work / "chart_spec.json").write_text(json.dumps(spec, indent=1), encoding="utf-8")
(work / "state.json").unlink(missing_ok=True)  # a rerun of the demo starts a fresh time budget

for step in ("prepare.py", "build.py"):
    code = run(step)
    if code not in (0,) and step == "build.py":
        sys.exit(code)

res = json.loads((out / "result_full.json").read_text(encoding="utf-8"))
print("\nstatus:", res["status"], "| case_status:", res["case_status"]["state"], "| material_status:", res["material_status"]["state"])
print("deliverables:", res["figure"])
for item in res["verification"]:
    print(f"  {item['status']:5} {item['check']}")
mm = json.loads((out / "mark_map.json").read_text(encoding="utf-8"))
mid = next(k for k, v in mm.items() if v["role"] == "bar" and v["category"] == "Day 3" and v["series"] == "KO")
print(f"\nmark {mid}: value {mm[mid]['value']:.4g} from {mm[mid]['src']} ({mm[mid]['derivation']})")
print("open:", out / "demo_fig.svg", "|", out / "mark_map.csv", "|", out / "verification.json")
