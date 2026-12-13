# Submission notes — challenge-83d4f050 (biological_mechanism_pathway)

## What was built

A spec-driven, source-bound pathway-drawing Skill. The harness agent writes
`/app/work/pathway_spec.json` (format fully documented in SKILL.md); three thin CLI entry
points do the rest:

1. `python3 <scripts>/prepare.py` — writes an honest `incomplete` skeleton to
   `/app/output/result.json` **before** reading materials, then inventories inputs, builds the
   span catalog (`/app/work/spans/catalog.jsonl`) and table cells, profiles existing SVGs,
   fonts and renderers, and prints everything the model needs to cite sources.
2. `python3 <scripts>/build.py` — preflight -> staged render in a killable child process
   (hard timeout) -> independent reverse read -> vector PDF + 300 DPI PNG export ->
   `element_map.json/.csv` -> identical-rerun proof (`source/make_figure.py`) -> atomic publish.
   A rejected spec, timeout, crash or tamper never touches the previous good figure.
3. `python3 <scripts>/finish.py [--final]` — rewrites result.json from the last build in seconds
   (no re-render), supports `output_contract` as list / dict / strict JSON Schema.

## Design decisions (and why)

- **No matplotlib, no network, no model delegation for drawing**: the SVG engine is pure stdlib
  (≈25 KB), so renders are byte-deterministic and the harness budget stays ~6-10 calls.
- **Every element is source-bound**: nodes/edges cite prepare's span ids or cells; chart marks
  carry `data-src`; `element_map.json`/`.csv` are bidirectional. Fabricated refs hard-fail.
- **SBGN-style glyphs with explicit endpoint semantics** (activate arrow, inhibit T-bar,
  P/Ub circle, dashed translocate, dashed+? putative), compartment topology, Okabe-Ito palette,
  gene italic / protein upright with species case.
- **Editable SVG only**: labels stay real `<text>`; zero outlined glyph paths; export via whatever
  renderer exists (chromium/soffice/cairosvg/rsvg/inkscape/fitz) with per-tool hard timeouts.
- **In-place edit is the primary deliverable for editing tasks**: ops change only what the
  selector matches; a topology-invariance signature proves it; a base file modified since the
  last verified edit is intercepted (`EDIT_BASE_CHANGED`) instead of silently redrawn.
- **Honest degradation**: 6-8 hard-fail classes with precise `where` + copyable hints; everything
  else is a soft warning plus classified uncertainty (material_missing / undeterminable /
  runtime_failure). Success-only status enums are never faked; no-status schemas are not
  self-inserted.

## Local evidence

`work/tests/run_tests.py` — 5 end-to-end cases, 77 checks, all passing against the real scripts:

| case | coverage | result |
|---|---|---|
| 1 | classic pathway build: spans, encoding, chart, reverse read, rerun hash, cross-process determinism, exports | 28/28 |
| 2 | in-place edit + 4 tamper interceptions (delete edge / move node / inhibit->activate / nested `<g transform>`), previous figure kept | 19/19 |
| 3 | CJK labels, duplicate filenames, corrupt PDF, fabricated refs, bad kinds, species rename | 13/13 |
| 4 | contract as list / dict / strict nested schema / no-status / success-only enum | 7/7 |
| 5 | child hang + crash: bounded timeout, previous SVG/result.json preserved; finish --final fast | 10/10 |

`submission/examples/run_demo.py` renders the complete example spec offline and re-reads the
resulting SVG (10 nodes, 10 edges, 0 outlined glyphs, 0 geometry warnings, identical rerun hash).
