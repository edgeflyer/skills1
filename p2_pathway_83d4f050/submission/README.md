# source-bound-pathway

A Bohrium weekly-challenge Skill that reconstructs or edits biological mechanism / pathway
diagrams (SBGN-style) directly from a paper's text spans and tables. Every node, edge, legend
row and colour mark is bound to a source span (`p3-s04`) or cell (`S1!B4`) — nothing is invented.

## Layout

```
SKILL.md                 agent-facing workflow + full spec format + failure table (≈7.4 KB)
scripts/prepare.py       inventory / spans / tables / fonts / contract; honest skeleton result.json
scripts/build.py         preflight -> staged child render -> verify -> atomic publish; timeout isolation
scripts/finish.py        contract payloads, validation, result.json writer (also used by prepare/build)
scripts/pathway_svg.py   deterministic SVG engine: layout, glyphs, encoding, charts, export, read-back
scripts/common.py        paths, state, tables, spans, contracts, run() with hard timeouts
resources/sbgn_styles.json         edge glyphs + Chinese verb mapping + palettes + naming rules
resources/pathway_checklist.md     pre-spec checklist: semantics, compartments, honesty, edit ops
examples/example_input.json        complete input contract example
examples/example_spec.json         complete spec with encoding + chart + compartments
examples/run_demo.py               offline demo (no harness): renders + re-reads the example
```

## Key properties

- **Deterministic editable SVG** (pure stdlib, real `<text>`, zero outlined glyphs): sha256-stable
  ids, zero-overlap compartment packing, obstacle-avoiding rounded-corner edge routing, top-layer
  glyph/PTM overlays, `data-entity` / `data-relation` / `data-src` attributes, bidirectional
  `element_map.json/.csv` + `source_to_elements.json`.
- **SBGN endpoint semantics**: activate = solid filled arrow; inhibit = flat T-bar; phosphorylate /
  ubiquitinate = P / Ub circle; bind = plain undirected line; translocate = dashed arrow;
  catalyze / express = open circle; putative = dashed + "?". Compartments stacked extracellular ->
  membrane (bilayer) -> cytoplasm -> organelle -> nucleus (double envelope).
- **Source-bound & unit-honest**: span/cell refs resolved against prepare's catalog plus span text-hit
  consistency check; fabricated refs hard-fail (`SOURCE_REF_NOT_FOUND`); missing cells are skipped
  explicitly (never `0.0`); species-aware gene vs protein naming (human *IL6*, mouse *Il6*, yeast
  *CDC28*, unknown species verbatim).
- **Real exports & CJK safety**: tight-bounded vector PDF + >=300 DPI PNG through available container
  renderers (chromium / fitz / cairosvg / rsvg / inkscape / soffice, hard timeouts) with macOS/Linux
  CJK font fallback chains and post-export CJK font/text verification (`CJK_FONT_MISSING`).
- **Edit mode**: in-place edits of third-party ID-less SVGs (`<tspan>` split text, inline CSS
  `style="..."`, non-structural label `delete`) with structural multiset topology invariance and
  explicit `<g transform>` / `marker-end` guards; base-file tamper interception (`EDIT_BASE_CHANGED`);
  rebuild mode publishes `edit/before_after_diff.json`.
- **Honest failure handling**: previous good output is never touched by a rejected spec, timeout or
  crash; persisted `last_failed_report.json` surfaces real errors to `finish.py --final` (even on cold
  runs without `state.json`).
- **Contract support**: `output_contract` as list / dict / strict JSON Schema (`pattern`, `oneOf`,
  nested `additionalProperties:false`, `status_key`, dict enums, materialized relative subpaths such as
  `figures/requested.pdf`, non-upgrading and non-downgrading `map_status`).

## Verification

`work/tests/run_tests.py` (5 classic cases, 88 checks) and `work/tests/run_adversarial.py` (4 adversarial
groups, 45 checks) exercise all scripts end-to-end (`133/133` passing). `submission/examples/run_demo.py`
renders and verifies the example spec offline.
