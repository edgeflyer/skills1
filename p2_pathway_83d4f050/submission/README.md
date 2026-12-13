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
  ids, `data-entity` / `data-relation` / `data-src` attributes, `element_map.json/.csv` both directions.
- **SBGN endpoint semantics**: activate = solid filled arrow; inhibit = flat T-bar; phosphorylate /
  ubiquitinate = P / Ub circle; bind = plain undirected line; translocate = dashed arrow; putative =
  dashed + "?". Compartments stacked extracellular -> membrane -> cytoplasm -> organelle -> nucleus.
- **Source-bound**: span/cell refs resolved against prepare's catalog; fabricated refs hard-fail
  (`SOURCE_REF_NOT_FOUND`) and are never invented; gene vs protein naming (human *IL6*, mouse *Il6*).
- **Real exports**: vector PDF + >=300 DPI PNG through whatever renderer the container has
  (chromium / soffice / cairosvg / rsvg / inkscape / fitz, hard timeouts) with a PIL fallback for PNG.
- **Edit mode**: in-place edits of a supplied SVG (even without ids) with a topology-invariance
  signature; a base file changed since the last verified edit is intercepted (`EDIT_BASE_CHANGED`);
  rebuild mode writes `before_after_diff.json`.
- **Honest failure handling**: previous good output is never touched by a rejected spec, timeout or
  crash; hard fails carry `where` + copyable hints; uncertainty is classified into
  material_missing / undeterminable / runtime_failure.
- **Contract support**: `output_contract` as list / dict / strict JSON Schema (nested
  `additionalProperties:false`, relative subpaths, no-status schemas never self-insert, success-only
  enums are never faked).

## Verification

`work/tests/run_tests.py` runs the real scripts end-to-end in 5 isolated cases (77 checks):
classic build, in-place edit + 4 tamper interceptions, CJK + adversarial inputs, 4 contract forms,
timeout/crash preservation. `submission/examples/run_demo.py` renders the example offline.
