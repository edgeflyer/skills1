---
name: source-bound-pathway
description: Draw or edit publication-grade biological mechanism/pathway diagrams from paper text and tables, binding every node, edge, and data mark to a verified source span (p3-s04) or cell (S1!B4). Deterministic editable SVG with SBGN glyphs, zero-overlap compartments, obstacle-avoiding routing, vector PDF + >=300 DPI PNG, read-back checks, source-preserving SVG edits, and contract-compliant result.json. Use for 生物机制图、信号通路图、通路图编辑.
---

# Source-bound pathway

You make the scientific decisions (entities, relations, compartments, legend, charts, edits); the CLI scripts handle layout, deterministic SVG rendering, vector PDF / >=300 DPI PNG export, independent SVG/font/DPI read-back checks, and `result.json` assembly. Never invent sources, numbers, or units absent from the input, never write matplotlib, and never hand-edit `result.json`. Do not read `scripts/*.py`; act on the JSON hints printed by the CLI.

## Workflow (4–6 commands)

1. **Prepare** (writes an honest `incomplete` `result.json` skeleton first, then inventories `/input`):

```bash
S=/skills/weekly-skill/scripts; [ -f "$S/prepare.py" ] || S=$(dirname "$(ls /skills/*/scripts/prepare.py 2>/dev/null | head -1)"); python3 "$S/prepare.py"
```

   Prints `task.md`, `figure-workorder.json`, exact `output_contract` fields/enums/file hints, span IDs (`paper_0e0980f5:p3-s04`; short `p3-s04` if unique; full catalog in `/app/work/spans/catalog.jsonl`), table IDs + headers (`S1!B2`, `S1!B2:C5`), SVG labels/colours, fonts, and exporters.
2. **Write `/app/work/pathway_spec.json`** citing only verified span IDs, `task:<line>`, cells, or verbatim quotes. Read `resources/pathway_checklist.md` first.
3. **Build, export & verify**:

```bash
python3 "${S:-/skills/weekly-skill/scripts}/build.py"
```

4. **Act on the final JSON line's `next` field**:
   - `"done"` -> stop; deliverables and `result.json` are complete.
   - `"repair_spec"` -> fix the reported `where`/`hint`, rerun `build.py` (at most 2x; failed runs never touch the previous good figure).
   - `"repair_contract"` -> fill `pathway_spec.json -> contract_values`, run `python3 "$S/finish.py"` (seconds, no re-render).
   - `"final"` -> run `python3 "$S/finish.py" --final` and stop.

## Minimal spec examples

### New diagram + putative edge + encoding + chart

```json
{
  "figure": {"name": "il6_fig03", "title": "IL-6/JAK1/STAT3 signalling", "width_mm": 190, "height_mm": 165, "dpi": 300},
  "compartments": [
    {"id": "ec", "label": "Extracellular", "zone": "extracellular"},
    {"id": "pm", "label": "Plasma membrane", "zone": "membrane"},
    {"id": "cy", "label": "Cytoplasm", "zone": "cytoplasm"},
    {"id": "nu", "label": "Nucleus", "zone": "nucleus", "double_membrane": true}
  ],
  "nodes": [
    {"id": "IL6", "label": "IL-6", "kind": "ligand", "compartment": "ec", "source": "p1-s01"},
    {"id": "IL6R", "label": "IL-6R", "kind": "receptor", "compartment": "pm", "source": "p1-s02"},
    {"id": "JAK1", "label": "JAK1", "kind": "kinase", "compartment": "cy", "source": "p1-s03"},
    {"id": "pSTAT3", "label": "p-STAT3", "kind": "protein", "modified": "phosphorylated", "compartment": "cy", "source": "p1-s04"},
    {"id": "Socs3", "label": "Socs3", "kind": "gene", "species": "mouse", "compartment": "nu", "source": "p1-s05"},
    {"id": "SOCS3", "label": "SOCS3", "kind": "protein", "compartment": "cy", "source": "p1-s06"}
  ],
  "edges": [
    {"id": "e1", "from": "IL6", "to": "IL6R", "type": "bind", "source": "p1-s02"},
    {"id": "e2", "from": "IL6R", "to": "JAK1", "type": "activate", "source": "p1-s03"},
    {"id": "e3", "from": "JAK1", "to": "pSTAT3", "type": "phosphorylate", "source": "p1-s04"},
    {"id": "e4", "from": "pSTAT3", "to": "Socs3", "type": "express", "source": "p1-s05"},
    {"id": "e5", "from": "SOCS3", "to": "JAK1", "type": "inhibit", "effect": "feedback", "source": "p1-s06"},
    {"id": "e6", "from": "pSTAT3", "to": "SOCS3", "type": "activate", "certainty": "putative", "source": "p1-s07"}
  ],
  "encoding": {"node_fill": {"cells": {"Socs3": "S1!B3"}, "scale": {"label": "Expression (units unspecified)", "colors": ["#2166AC", "#FFFFFF", "#B2182B"], "vmin": -4, "vmax": 4}}},
  "charts": [{"id": "expr_bar", "type": "bar", "x_mm": 6, "width_mm": 96, "height_mm": 44, "x_label": "Gene", "y_label": "Expression (units unspecified)",
              "series": [{"name": "WT", "color": "#0072B2", "data": {"Il6": "S1!B2", "Socs3": "S1!B3"}},
                         {"name": "KO", "color": "#D55E00", "data": {"Il6": "S1!C2", "Socs3": "S1!C3"}}]}]
}
```

### Source-preserving in-place SVG edit (edited original = primary deliverable)

```json
{
  "figure": {"name": "edited_figure", "width_mm": 160, "height_mm": 90, "dpi": 300},
  "edit": {
    "mode": "inplace", "base": "supplied.svg", "instructions": "Recolor A and rename C",
    "ops": [
      {"op": "recolor", "selector": {"tag": "rect", "stroke": "#000000"}, "fill": "#FFCCCC", "stroke": "#B2182B"},
      {"op": "relabel", "selector": {"tag": "text", "text": "C"}, "text": "C (renamed)"}
    ]
  }
}
```

Topology edits (add/remove nodes/edges, swap arrows): use `"mode": "rebuild"` with `nodes`/`edges` + optional `"before"` -> `edit/before_after_diff.json`.

## Rules

- **Entities**: `kind` in `protein`, `gene`, `rna`, `complex`, `compound`, `cell`, `receptor`, `ligand`, `kinase`, `phosphatase`, `transcription_factor`, `unspecified`. Genes/RNA italic (human *IL6*, mouse/rat *Il6*, yeast *CDC28*, zebrafish *il6*; unknown species keeps spelling). `modified` adds an offset P/Ub/Ac/Me badge.
- **Relations**: `activate` (filled arrow), `inhibit` (T-bar), `phosphorylate` (circle+P), `dephosphorylate`, `ubiquitinate` (circle+Ub), `bind` (plain line), `translocate` (dashed arrow), `recruit` (open arrow), `catalyze`/`express` (open circle), `putative` (dashed+`?`). Uncertain claims MUST set `"certainty":"putative"` (unified across SVG, legend, `element_map`).
- **Compartments**: `zone` in `extracellular`, `membrane`, `cytoplasm`, `organelle`, `nucleus`.
- **Source & unit honesty**: `source` required on every node/edge; missing cells skipped (never `0.0`); NEVER invent units absent from CSV/paper (use `"Expression (units unspecified)"` or exact column headers).
- **Edit ops**: `relabel` (`<tspan>`-safe), `recolor` (XML + inline `style`), `font`, `style`, `set_attr`, `delete` (non-structural labels only). Exact text match by default (`"text_match":"contains"` for substring).

## Failure codes (`verification.json` checks 9 invariants)

| Code | Action |
|---|---|
| `SPEC_JSON` / `SPEC_SHAPE` | Fix JSON; require `figure.name`, `width_mm`/`height_mm` 40–600, unique `nodes[].id` |
| `EDGE_TYPE_INVALID` / `EDGE_ENDPOINT_MISSING` / `NODE_KIND_INVALID` | Use valid types/kinds; `from`/`to` in `nodes[].id` |
| `SOURCE_REF_NOT_FOUND` | Cite exact span ID, `task:<line>`, cell ref, or verbatim quote from `prepare.py` |
| `COMPARTMENT_UNKNOWN` / `COMPARTMENT_MISSING` | Declare compartment in `compartments[]` or use canonical zone |
| `CHART_GEOMETRY_MISMATCH` | Verify chart cell refs and `ymin`/`ymax` |
| `EDIT_*` | Fix base/selector; topology changes require `mode="rebuild"` |
| `CJK_FONT_MISSING` / `EXPORT_*` / `BUILD_TIMEOUT` | Previous figure kept; simplify or run `finish.py --final` |
| `CONTRACT_FIELD_UNFILLED` / `CONTRACT_SCHEMA_VIOLATION` | Fill `contract_values`, run `finish.py` |
