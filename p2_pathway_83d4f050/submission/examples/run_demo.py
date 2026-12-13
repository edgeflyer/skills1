#!/usr/bin/env python3
"""[EXAMPLE ONLY] Offline demo of the SVG engine: renders examples/example_spec.json
into an editable SVG and re-reads it. Needs only Python 3.8+ (standard library);
it does NOT exercise the /input and /app/output runtime contract, so it is no
substitute for prepare.py -> build.py on a real case.

Usage: python3 run_demo.py [--png]   (writes ./demo_out/example_pathway.svg)
"""
from __future__ import annotations

import json
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.dont_write_bytecode = True
sys.path.insert(0, str(HERE.parent / "scripts"))
import pathway_svg as P  # noqa: E402


def main() -> None:
    spec = json.loads((HERE / "example_spec.json").read_text(encoding="utf-8"))
    outdir = HERE / "demo_out"
    outdir.mkdir(exist_ok=True)
    rep = P.build_svg(spec, {"fonts": {"sans": "DejaVu Sans"}}, {"sans": "DejaVu Sans"},
                      outdir / "example_pathway.svg", {"cell_rows": {}})
    print(f"svg: {rep['svg']}  sha256={rep['sha256'][:16]}  nodes={len(rep['nodes'])} edges={len(rep['edges'])}")
    parsed = P.parse_svg(outdir / "example_pathway.svg")
    print(f"re-read: {len(parsed['nodes'])} node groups, {len(parsed['edges'])} edges, "
          f"{parsed['text_elements']} text elements, outlined_glyphs={parsed['outlined_glyphs']}")
    warns = P.geometry_checks(parsed, spec)
    print(f"geometry warnings: {[w['code'] for w in warns] or 'none'}")
    if "--png" in sys.argv:
        export = P.export_pdf_png(outdir / "example_pathway.svg", outdir / "example_pathway", dpi=300)
        print(f"exports: pdf={export.get('pdf')} png={export.get('png')} tools={export.get('tools')}")


if __name__ == "__main__":
    main()
