---
name: apparatus-route-figure
description: Draw source-bound, editable scientific apparatus diagrams, experimental process flowcharts and technical-route (roadmap) figures from a paper/task, or edit a supplied third-party SVG in place. Material / energy / information flows are encoded distinctly and grayscale-safe; every unit, connector, phase and inset is tied to a source span; outputs SVG + vector PDF + 300 dpi PNG + element map + result.json. Use for 实验装置图, 工艺流程图, 技术路线图, set-up schematics, workflow figures and SVG relabel/recolor/reverse-arrow edits.
---

# Apparatus / process / technical-route figures

Scripts do the checkable work (layout, routing, legend, exports, read-back, pixel checks, source
binding, result.json). You do one thing: read the source and write
`/app/work/route_spec.json`. Plan for **4-6 tool calls**:

```bash
python3 /skills/weekly-skill/scripts/prepare.py   # 1. task, contract, numbered source spans, supplied SVGs
# 2. write /app/work/route_spec.json (one file write)
python3 /skills/weekly-skill/scripts/build.py     # 3. render + verify + publish; read `next` in its last line
# 4. next=repair_spec: fix what each failure names (path / where), run build.py again
#    next=repair_contract: add the named keys to contract_values, then
#    python3 /skills/weekly-skill/scripts/finish.py
# fallback, only when out of time: python3 /skills/weekly-skill/scripts/finish.py --final
```

`done` = stop (also when the only failures are missing tools: status stays honest). The last good figure
is kept on failure; `finish.py` does not re-render. To revise your own figure, edit the spec and rerun build: `edit/revision_diff.json`
lists every change. Do not edit the SVG
or result.json by hand or call other drawing helpers. Never install packages or hunt for other Pythons:
export falls back to built-in PDF/PNG writers; an `EXPORT_*` failure is reported as is.

## route_spec.json

```json
{
 "figure": {"name": "flow_setup", "mode": "apparatus", "title": "...", "width_mm": 180, "lang": "en"},
 "nodes": [
  {"id": "P1", "no": "2", "label": "Syringe pump P1", "kind": "pump", "params": "0.50 mL/min",
   "source": "paper_56e1651c:p1-s03"},
  {"id": "R1", "no": "5", "label": "Photoreactor R1", "kind": "reactor", "params": "10 mL, 25 °C",
   "source": ["paper_56e1651c:p1-s05", "paper_56e1651c:p1-s06"]}
 ],
 "edges": [
  {"from": "P1", "to": "R1", "flow": "material", "label": "substrate", "source": "paper_56e1651c:p1-s04"},
  {"from": "R1", "to": "P1", "flow": "material", "role": "recycle", "exit_condition": "conversion >= 95 %", "source": "paper_56e1651c:p2-s01"},
  {"from": "R1", "to": "P1", "flow": "information", "certainty": "inferred", "note": "control implied, not stated"}
 ],
 "insets": [{"letter": "A", "focus": ["R1"], "title": "Photoreactor R1",
             "nodes": [{"id": "coil", "label": "PFA coil", "kind": "reactor", "source": "paper_56e1651c:p1-s05"}], "edges": []}],
 "phases": [], "uncertainty": [{"item": "MFC model", "type": "missing", "reason": "not in the paper"}],
 "contract_values": {}
}
```

Edge ends must be declared node ids, every `source` an id prepare printed; energy / waste /
control flows are written the same way.

- **mode**: `apparatus` (units + flows, LR), `process` (numbered steps, TB, fork/join, loops, decisions),
  `roadmap` (phases x lanes; also needs `phases[]` with id/label/period/goal/source and `node.phase`,
  optional `node.lane`: goal/input/method/output).
- **kind** (icon + fill): reservoir, tank, pump, valve, mixer, reactor, column, separator, filter, heater,
  cooler, light_source, power_supply, electrode, sensor, detector, analyzer, controller, computer, collector,
  product, waste, component; process: start, step, decision, data, end; roadmap: goal, input, method, task,
  output, milestone, deliverable.
- **flow**: material (blue solid, filled triangle), energy (orange dash 8-4, barb), information (green dotted,
  open V), waste (grey dash-dot), sequence (process order), dependency (roadmap). Chinese aliases work
  (物料/能量/信息/废液/流程/依赖). The legend is generated from the same style table.
- **source** (required): a span id exactly as prepare printed (`paper_xxxxxxxx:p3-s04`), `task:<line>`, `workorder:<n>`, a table
  cell/range (`S1!B4:B9`) or a verbatim quote of 12+ characters. A list is allowed. A ref that does not exist
  is a hard failure (nothing is published). An inferred element may omit it but must say `certainty: "inferred"`.
- **params / labels**: copy values with units as written. A number missing from the cited text is flagged
  (VALUE_NOT_IN_SOURCE). Same-type units must have different labels (V1 / V2).
- **loops**: `role` loop/recycle/return/feedback/repeat, routed on an outer channel. Give `exit_condition` from
  the source, or `"source_unspecified"` (drawn as "exit condition: not stated in source" + uncertainty).
- **ports** (optional): `from_port` / `to_port` = outlet, inlet, top, bottom, left, right, jacket, vent, drain.
- **layout knobs** (only when build reports EDGE_CROSSES_NODE / NODE_OVERLAP): `figure.direction` LR/TB,
  `figure.wrap` true/false, `node.col` / `node.row` integers. `figure.strict_width: true` makes a canvas
  wider than `width_mm` a failure (default: a warning).
- **contract_values**: only for contract fields the build cannot fill (build names them).

Judgement calls (what is a unit, flow direction, insets, numbering, phases, what is inferred):
`resources/engineering_checklist.md`.

## In-place edit of a supplied SVG (third-party, no ids needed)

When the task asks to change an existing figure, keep it and edit it; do not redraw:

```json
{"figure": {"name": "figure_edited"},
 "edit": {"mode": "inplace", "base": "artifacts/figure.svg", "instructions": "quote the request",
  "ops": [
   {"op": "relabel", "selector": {"text": "Pump", "index": 0}, "text": "Syringe pump P1"},
   {"op": "recolor", "selector": {"tag": "path", "stroke": "#ff0000", "index": 1}, "stroke": "#C85A17"},
   {"op": "reverse_arrow", "selector": {"tag": "line", "stroke": "#333333", "index": 2}},
   {"op": "add_label", "selector": {"text": "Reactor"}, "text": "25 °C", "position": "below"},
   {"op": "set_font", "selector": {"text": "Title"}, "size": "14"}]}}
```

Selectors come from prepare's `text` / `conn` lines (text, index, id, tag, stroke, fill); a conn index
needs its stroke. `<tspan>`s and inline `style=` are handled; recolor also recolours a separate arrowhead; reverse_arrow
moves and rotates it. A topology guard proves every untargeted element is unchanged and publishes
`edit/before_after_diff.json`, `edit/change_records.json`, `edit/topology_signature.json`. A changed base
file is refused (EDIT_BASE_CHANGED). To change the topology itself, write a
normal spec with `"edit": {"mode": "rebuild", "base": "..."}` (the diff is still published).

## What build.py checks (do not re-check by hand)

Staged render in a killable child; `complete` needs every hard check: units/connectors drawn with correct endpoints,
arrowhead at the target, no dangling end, no connector through a non-endpoint unit, no overlap, text inside the canvas, legend style = drawn style, magnifier encloses its focus, every glyph and CJK character in the PDF, embedded images in PDF and PNG,
PNG at 300 dpi with every unit inked. Warnings only: grayscale distinctness, PDF page size (after a
retry), `source/make_figure.py` rerun SHA-256, pixel colour/title, uninspected pixels.
Outputs in /app/output: `<name>.svg/.pdf/.png`, `element_map.json/.csv`, `source_to_elements.json`,
`source/`, `result.json` (every output_contract field, honest status), `verification.json`.
