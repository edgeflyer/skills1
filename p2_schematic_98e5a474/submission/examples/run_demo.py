"""[EXAMPLE ONLY] Offline tutorial and synthetic fixture, unrelated to evaluation.

From the Skill directory run python3 -B examples/run_demo.py
or append a new directory outside the Skill as the destination.
The script builds a test rack, then edits its actual SVG, with separate inputs
and outputs. Check new/output/fig/test.svg, edit/output/fig/updated.svg,
the JSON records and both exports. In the new source directory try changing
a value in data/times.csv and running python3 -B scripts/schematic_svg.py.
"""

import json, os, sys, subprocess, tempfile, shutil
from pathlib import Path

EX = Path(__file__).resolve().parent
ROOT = EX.parent


def main():
    if len(sys.argv) > 1:
        base = Path(sys.argv[1]).resolve()
        if ROOT == base or ROOT in base.parents:
            raise SystemExit("Use an empty destination outside the Skill.")
        base.mkdir(parents=True, exist_ok=False)
    else:
        base = Path(tempfile.mkdtemp(prefix="schematic-demo-"))
    print("[EXAMPLE ONLY]", base, flush=True)
    for mode in ("new", "edit"):
        d = base / mode
        inputs = d / "input"
        inputs.mkdir(parents=True)
        env = dict(os.environ, SCHEM_ROOT=str(d), PYTHONDONTWRITEBYTECODE="1")

        def run(tool):
            return subprocess.check_output(
                [sys.executable, "-B", str(ROOT / "scripts" / (tool + ".py"))],
                cwd=d,
                text=True,
                env=env,
                timeout=180,
            )

        def put(name, s):
            (inputs / name).write_text(s, encoding="utf-8")

        put(
            "case.json",
            json.dumps(
                {
                    "case_id": "demo-" + mode,
                    "output_contract": [
                        "case_id",
                        "status",
                        "figure",
                        "sources",
                        "uncertainty",
                        "change_records",
                    ],
                }
            ),
        )
        if mode == "new":
            put("task.md", "[EXAMPLE ONLY] Draw the test rack and its timing values.")
            put(
                "notes.txt",
                "Test rack contains Clock, Gate and Sensor.\nClock feeds Gate.\nGate inhibits Sensor.\nSensor may feed back to Clock.",
            )
            put("times.csv", "Device,Family,Delay (ms)\nClock,Logic,4\nGate,Logic,6\nSensor,Readout,9\n")
            f = "example_schematic_spec.json"
        else:
            put("task.md", "[EXAMPLE ONLY] Change Sensor to Reader. Replace blue by teal throughout.")
            shutil.copyfile(base / "new/output/schematic.svg", inputs / "source.svg")
            f = "example_edit_spec.json"
        print(run("prepare")[:800], flush=True)
        shutil.copyfile(EX / f, d / "work/schematic_spec.json")
        result = run("build")
        print(result, flush=True)
        if not json.loads(result.strip().splitlines()[-1])["ok"]:
            raise SystemExit("Review the hint above.")
        data = json.loads((d / "output/result.json").read_text(encoding="utf-8"))
        assert (d / "output" / data["figure"]).read_bytes() == (d / "output/schematic.svg").read_bytes()
    print("[EXAMPLE ONLY] Verified outputs:", base)


if __name__ == "__main__":
    main()
