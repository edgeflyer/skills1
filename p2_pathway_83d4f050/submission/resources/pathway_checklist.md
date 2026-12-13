# Pathway correctness checklist (read before writing pathway_spec.json)

## 0. Verb -> edge type mapping (Chinese/English)

促进/激活/stimulate/induce -> activate; 抑制/阻断/repress -> inhibit; 磷酸化 -> phosphorylate; 泛素化 -> ubiquitinate; 结合/相互作用 -> bind; 转运/入核/translocate -> translocate; 募集 -> recruit; 表达/转录 -> express; 剪切/催化 -> catalyze; 可能/未知/提示/相关性 -> putative + certainty=putative.

## 1. Entity naming (do not skip)

- **Gene vs protein**: genes are *italic* and follow species case - human *IL6*, mouse *Il6*, budding yeast *CDC28*, zebrafish *il6* (unknown species keeps source spelling verbatim); proteins are upright IL-6/IL6. Never mix.
- **RNA**: italic (e.g. *Il6* mRNA). **Complex**: upright, subunits listed (IL-6/IL-6R/GP130). **Compound**: upright chemical name.
- **Modified states are explicit nodes** (p-STAT3, Ub-p53) with `"modified": "phosphorylated"`; do not silently use the same node id for modified and unmodified forms.
- **The source spelling wins**: if the paper writes an entity differently, keep the paper's spelling and note it, never "correct" it silently.
- **Same name, different meanings**: IL6 (human gene) vs IL-6 (protein) vs Il6 (mouse gene) are three different entities with different ids.

## 2. Relation semantics (every edge is a claim)

- Map verbs exactly: 促进/激活 -> activate; 抑制/阻断 -> inhibit; 磷酸化 -> phosphorylate; 泛素化 -> ubiquitinate; 结合 -> bind; 转运/入核 -> translocate; 募集 -> recruit; 表达 -> express; 剪切/催化 -> catalyze.
- **Direction**: A activates B means the arrowhead points at B. A is phosphorylated by B means B -> A. Cross-check against the source sentence.
- **Uncertain relations stay uncertain**: may / suggest / correlate / possibly / unknown -> `"certainty": "putative"` (dashed line + ?). Never draw a definite arrow for a correlation.
- **Undirected facts stay undirected**: "A binds B" is a plain line with no arrowhead.
- **No invented edges**: an edge needs a source span that says the relation; an edge between two co-mentioned entities without a stated relation must not exist.

## 3. Compartments and direction

- Receptor sits on the membrane; ligand extracellular; transcription factor moves to the nucleus before regulating a gene.
- A translocate edge must cross the compartment boundary it claims to cross.
- Feedback loops are allowed (the layout settles them deterministically) but the source must state them.

## 4. Legend and data encoding

- Every edge type actually used has a legend row with the same glyph; colours and line styles in the legend match the drawing.
- Expression/score colour scales and chart axes state their unit ONLY when present in the source paper/table; if the CSV/table omits units, label as `"Expression (units unspecified)"` or the exact column header — NEVER invent units such as `mRNA log2FC`. Each coloured element and chart mark carries `data-src` with its cell.

## 5. Honesty

- Material that cannot be read (encrypted/scanned PDF), missing values, and export failures go into result.json -> uncertainty as material_missing / undeterminable / runtime_failure - never guessed, never drawn.
- `status` is complete only when there is no hard failure; a success-only contract vocabulary never gets a fake success.

## 6. In-place edit ops (detail)

- `relabel`: `{"op":"relabel","selector":{"text":"old label"},"text":"new label"}` (handles split `<tspan>` labels automatically; selector keys: `tag`, `id`, `text`, `stroke`, `fill`, `font_size`, `attrs`; text matches EXACTLY - use `{"text":"STAT3","text_match":"contains"}` for substrings, so "IL6" never hits "IL6R").
- `recolor`: `{"op":"recolor","selector":{"stroke":"#000000"},"stroke":"#0072B2","fill":"#E6F2F9"}` (updates both XML attributes and inline `style="..."` CSS properties).
- `font`: `{"op":"font","selector":{"tag":"text"},"family":"Arial","size":"11"}`.
- `style`: `{"op":"style","selector":{"id":"legend-box"},"props":{"stroke-width":"1.2"}}`.
- `delete`: `{"op":"delete","selector":{"text":"deprecated label"}}` (non-structural annotations only; deleting edges/shapes requires `mode=rebuild`); `set_attr`: generic non-topology attribute write.
- The script proves `geometry_preserved` by comparing structural before/after topology signatures of every untouched element and explicitly intercepting `<g transform>`, `marker-end`, and geometry mutations; selectors that match nothing hard-fail (`EDIT_OP_NO_MATCH`). Moving nodes / deleting edges / changing glyphs requires `mode=rebuild`.
