---
name: source-bound-pathway
description: Draw or edit biological mechanism/pathway diagrams from paper text and tables, where every node, edge and colour mark is bound to a source span (p3-s04) or cell (S1!B4). Deterministic editable SVG with SBGN glyphs, compartments, gene/protein naming, vector PDF + >=300 DPI PNG, read-back checks, in-place edits with topology-invariance signature, result.json for any output_contract form. Use for 生物机制图、信号通路图、通路图编辑.
---

# Source-bound pathway

You make the scientific decisions (entities / relations / compartments / legend / edits); scripts do the rest. Never compute statistics or copy numbers into the spec (cite refs), never open PNG/PDF, write matplotlib, edit result.json, or invent sources; keep uncertain relations as putative. Do not read scripts/ source; on errors read build's hints.

## When to use / Inputs / Outputs

- Use for: mechanism/pathway diagrams from papers; expression colour encoding; editing an existing SVG (edited original = primary deliverable); data charts.
- Input: `/input/case.json`, `task.md`, `artifacts/figure-workorder.json`, PDFs, tables, SVGs.
- Output (`/app/output`): `<name>.svg/.pdf/.png`, `element_map.json/.csv`, `verification.json`, `source/`, `edit/` when editing, `result.json`.

## Workflow

1. Prepare (writes an incomplete result.json skeleton first, then reads everything):

```bash
S=/skills/weekly-skill/scripts; [ -f "$S/prepare.py" ] || S=$(dirname "$(ls /skills/*/scripts/prepare.py 2>/dev/null | head -1)"); python3 "$S/prepare.py"
```

   prepare prints task.md, workorder, the contract's exact keys, span ids (`paper_0e0980f5:p3-s04`; short `p3-s04` OK if unique), table ids with headers (cite `S1!B4:B9`), SVG labels/colours, fonts, renderers.
2. Write `/app/work/pathway_spec.json` (format below). `source` cites only prepare's span ids / cells / verbatim text; same-named files use relative paths.
3. Build and verify:

```bash
python3 "${S:-/skills/weekly-skill/scripts}/build.py"
```

   Last JSON line: `status`, `hard_fails` (each with `where` + `hint`), `next`: `done` = stop; `repair_spec` = fix per hint, rerun at most 2x (a rejected spec / timeout / crash never touches the previous figure); `repair_contract` = add `contract_values`, run finish.py; `final` = stop (`python3 "$S/finish.py" --final`).

## pathway_spec.json format (complete example)

```json
{
"figure": {"name": "il6_fig03", "width_mm": 190, "height_mm": 130, "dpi": 300},
"compartments": [
{"id": "ec", "label": "Extracellular", "zone": "extracellular"},
{"id": "pm", "label": "Plasma membrane", "zone": "membrane"},
{"id": "cy", "label": "Cytoplasm", "zone": "cytoplasm"},
{"id": "nu", "label": "Nucleus", "zone": "nucleus"}
],
"nodes": [
{"id": "IL6", "label": "IL-6", "kind": "protein", "compartment": "ec", "source": "p3-s04"},
{"id": "IL6R", "label": "IL-6R", "kind": "receptor", "compartment": "pm", "source": "p3-s05"},
{"id": "STAT3", "label": "STAT3", "kind": "protein", "compartment": "cy", "source": "p3-s07"},
{"id": "pSTAT3", "label": "p-STAT3", "kind": "protein", "modified": "phosphorylated", "compartment": "cy", "source": "p3-s07"},
{"id": "Socs3", "label": "Socs3", "kind": "gene", "species": "mouse", "compartment": "nu", "source": "p3-s09"}
],
"edges": [
{"id": "e1", "from": "IL6", "to": "IL6R", "type": "bind", "source": "p3-s05"},
{"id": "e2", "from": "IL6R", "to": "STAT3", "type": "activate", "source": "p3-s07"},
{"id": "e3", "from": "STAT3", "to": "pSTAT3", "type": "phosphorylate", "source": "p3-s07"},
{"id": "e4", "from": "pSTAT3", "to": "Socs3", "type": "express", "source": "p3-s09"},
{"id": "e5", "from": "Socs3", "to": "IL6R", "type": "inhibit", "source": "p3-s10"}
]
}
```

## Spec rules (details in resources/pathway_checklist.md - read it before writing the spec)

- **Entities**: `kind` in protein / gene / rna / complex / compound / cell / receptor / ligand / kinase / phosphatase / transcription_factor / unspecified. genes/rna italic; genes with `species` get species case (human *IL6*, mouse *Il6*), recorded in changes; proteins upright. `modified` adds a P/Ub badge. Receptors sit in the membrane.
- **Relations**: `type` in activate (filled arrow) / inhibit (flat T-bar) / phosphorylate (P circle) / dephosphorylate / ubiquitinate (Ub circle) / bind (plain line) / translocate (dashed arrow) / recruit (open arrow) / catalyze / express (open circle) / putative (dashed + ?).
- **Uncertainty**: may/suggest/correlate/possibly or direction unstated -> `"certainty": "putative"` (dashed + ?). Never a definite arrow for a correlation.
- **Compartments**: zones extracellular / membrane / cytoplasm / organelle / nucleus, stacked top to bottom; nuclear envelope: `double_membrane`.
- **Source binding**: `source` required on nodes and edges; only span ids (`p3-s04`), `task:<line>`, cells (`S1!B4`, `S1!B4:B9`) or verbatim quotes; fabricated refs hard-fail.
- **Data encoding**: `encoding.node_fill` maps cell values onto a blues/reds scale (legend states low->high); `charts`: bar/dot/line/heatmap (examples/example_spec.json); every mark carries data-src; the axis auto-fits the data (ymin/ymax only narrow or state the range); bar heights are read back and checked.
- **Editing a supplied SVG**: top-level `"edit": {"base": "file.svg", "mode": "inplace", "instructions": "task text", "ops": [...]}`. inplace = primary deliverable: edited original + topology-invariance signature; ops relabel / recolor / font / style / delete / set_attr; selectors match tag / id / stroke / fill / font_size / attrs, text matches EXACTLY (`"text_match": "contains"` for substrings). Topology changes: `"mode": "rebuild"` + nodes/edges, optional `"before"` -> before_after_diff.json.


## Validation

`verification.json`: 9 checks, each pass / warn / fail with evidence - contract & schema; SVG re-read vs spec/sources; naming and edge types; compartments, arrows, chart-bar reconciliation, bounds; legend vs glyphs; PDF vector + fonts, PNG dpi; inplace topology signature; source/ rerun hash. `case_status` complete only with zero hard fails.

## Failure modes

| Symptom (code) | Action |
|---|---|
| SPEC_JSON / SPEC_SHAPE | fix JSON; figure.name required; width_mm/height_mm 40-600; node ids unique |
| EDGE_TYPE_INVALID / EDGE_ENDPOINT_MISSING / NODE_KIND_INVALID | use the type list; from/to = node ids |
| SOURCE_REF_NOT_FOUND / CELL_REF_OUT_OF_RANGE | cite an id/cell prepare actually printed; empty or unresolvable sources are rejected |
| COMPARTMENT_UNKNOWN / COMPARTMENT_MISSING | declare it in compartments[]; every declared compartment must be drawn |
| CHART_GEOMETRY_MISMATCH | bar/dot heights are read back and compared with the values; fix data refs or axis limits |
| EDIT_BASE_NOT_FOUND / EDIT_OP_NO_MATCH / EDIT_TOPOLOGY_CHANGED / EDIT_BASE_CHANGED | base under /input; selectors from prepare's labels/colours; topology changes need rebuild |
| CONTRACT_FIELD_UNFILLED / CONTRACT_SCHEMA_VIOLATION | add contract_values, run finish.py |
| EXPORT_PDF/PNG_FAILED, EXPORT_PNG_DPI, BUILD_TIMEOUT/CRASH | previous figure kept; degrade honestly into runtime_failure; simplify spec or finish --final |
| TEXT_OVERLAP / EDGE_ENDPOINT_OFF / GENE_SPECIES_MISMATCH (soft) | figure still delivered; noted in soft_warnings |

Any `{"ok":false,...}`: non-zero exit, fix per the hint, rerun.

## Budget

900 s / 64 requests; aim 6-10 calls: prepare 1, spec 1, build 1-3, finish 0-1. staging render -> checks -> atomic publish; deadline 870 s.
