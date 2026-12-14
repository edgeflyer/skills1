# apparatus-route-figure

A skill for challenge-9034312d (experimental apparatus diagrams and technical-route figures).
It turns a paper and task into an editable figure where every unit, connector, phase and inset
links back to a sentence or table cell of the source. It can also edit a supplied third-party
SVG in place without redrawing it.

## Files

| Path | Role |
|---|---|
| `SKILL.md` | What the agent reads: the 2-command workflow, the `route_spec.json` format, edit ops |
| `scripts/prepare.py` | Lists inputs, normalises the output_contract, splits the PDF/text into citable spans (`<file>:p3-s04`, `task:12`, work-order leaves `workorder:3`), profiles tables and supplied SVGs (text/connector selectors), probes fonts and exporters, writes an honest skeleton `result.json` |
| `scripts/build.py` | Validates the spec (strict numbers, ids, flows, phases, insets), resolves every source, renders in a killable child process, exports, reads the SVG back, inspects pixels, writes the element map and a self-contained `source/` package, proves the rerun hash, then publishes file by file (a failed check never replaces the last verified figure; `result.json` is written before the published-source hash is re-checked) |
| `scripts/finish.py` | Fills every contract field (list / dict / JSON Schema), maps status into the contract's own words without ever upgrading a failure, writes `verification.json`; `--final` is a cold fallback that finishes in seconds |
| `scripts/diagram_svg.py` | Layout and SVG engine: layered grid with boustrophedon fold, auxiliary energy/information units on band lines, port-level orthogonal A* routing, loops on outer channels (a direct route when no channel is clean), inset placement in free space, measured CJK wrapping, legend generated from the style table, independent XML read-back checks |
| `scripts/svg_io.py` | Export chain (Chromium print with `@page` = figure size, then cairosvg / rsvg / Inkscape / PyMuPDF, then the built-in writer, then LibreOffice; PNG via pdftoppm, PyMuPDF, cairosvg, rsvg, Inkscape, Chromium, the built-in rasteriser or PIL), PDF font and text checks, raster decoding without PIL, pixel inspection, generic SVG profiling, in-place edit ops and the topology guard |
| `scripts/pdf_writer.py` | Standard-library SVG to vector PDF writer used when no renderer is installed (honours `<style>` rules with tag / .class / #id selectors, styles set on the `<svg>` root, and user-space `clip-path`): real text with an embedded, glyph-subset TrueType font found on the machine (system paths, font-folder scan, or fonts bundled with Python packages) (Type0/Identity-H + ToUnicode, so text and CJK stay searchable), transforms, paths with arcs, markers, dashes, opacity; base-14 Helvetica / STSong-Light when no font file exists |
| `scripts/pdf_text.py` | Standard-library PDF text extraction used when neither PyMuPDF nor pdftotext exists (or pdftotext fails): classic and object-stream PDFs, Flate / ASCII85 / ASCIIHex / LZW / RunLength streams, inherited page resources, Form XObjects, simple fonts and ToUnicode CMaps, UTF-16 CJK encodings, word gaps from glyph widths |
| `scripts/png_raster.py` | Standard-library PDF to PNG rasteriser, the last PNG fallback: draws the vector PDF (paths, dashes and round-cap dots, joins, opacity, clipping rectangles, 8-bit images with soft masks; JPEG through PIL when present) and its text from the embedded TrueType glyph outlines at 300 dpi, anti-aliased with four sub-scanlines and exact span-end coverage, so the PNG matches the PDF without PIL, poppler or a browser; it always draws the built-in writer's PDF and counts any text it could not draw |
| `scripts/common.py` | Paths, state, contract normalisation (list, dict, JSON Schema including a root `$ref` / `allOf` and object-valued status), status mapping (English and Chinese labels, negations such as 无错误 / error-free / `no_errors`), PDF spans, table cells (blank rows keep their addresses), font probe |
| `resources/flow_styles.json` | Single style table for flows, unit categories and unit kinds (drawing and legend both read it) |
| `resources/engineering_checklist.md` | The judgement calls left to the model: units, flow direction, insets, step numbers, loops, phases, certainty |
| `examples/` | `example_input.json`, `example_spec.json` and `run_demo.py` (offline end-to-end demo) |

## Use

```bash
python3 /skills/weekly-skill/scripts/prepare.py
# write /app/work/route_spec.json (see SKILL.md)
python3 /skills/weekly-skill/scripts/build.py      # read `next` in its last JSON line
# next=repair_spec: fix the spec, run build.py again
python3 /skills/weekly-skill/scripts/finish.py     # next=repair_contract: after adding contract_values (no re-render)
python3 /skills/weekly-skill/scripts/finish.py --final   # fallback, only when out of time
```

Directories default to `/input`, `/app/work`, `/app/output`. Override them with
`ROUTE_INPUT_DIR`, `ROUTE_WORK_DIR`, `ROUTE_OUTPUT_DIR`.

Offline demo (no model, no network):

```bash
python3 examples/run_demo.py /tmp/route_demo
```

## Encoding

| Flow | Colour | Stroke | Head |
|---|---|---|---|
| material | #1F5A8A | solid 2.4 px | filled triangle |
| energy | #C85A17 | dash 8 4, 2.2 px | barb |
| information | #1B7F6E | dotted 2.5 3.5, 1.5 px | open V |
| waste | #6E6E6E | dash-dot 10 3 2 3 | filled triangle |
| sequence (process) | #2F3B48 | solid 1.8 px | filled triangle |
| dependency (roadmap) | #6A4C93 | dash 6 3 | open V |
| inferred (any flow) | flow colour | dash 3 3, label ends in "?" | open |

The flows still differ in grayscale: no two share both dash pattern and width.

## Outputs

`/app/output/<name>.svg`, `.pdf` (vector, page size = figure size), `.png` (300 dpi),
`element_map.json` / `.csv`, `source_to_elements.json`, `source/` (`route_spec.json`,
`make_figure.py`, engine copy, fonts: re-renders an identical SVG), `edit/` (diff, change records,
topology signature) for edits, `result.json`, `verification.json`.

Revising your own figure: edit `route_spec.json` and rerun `build.py`. The new build writes
`edit/revision_diff.json` (units/connectors added, removed, changed field by field, figure fields,
SVG SHA-256 before and after), keeps the previous spec in `edit/previous/`, and appends to
`work/revisions.json`. Reverting the spec reproduces the earlier SVG byte for byte.

## Requirements

Python 3.8+ standard library: paper text (`pdf_text.py`), the vector PDF (`pdf_writer.py`) and the 300 dpi PNG
(`png_raster.py`) need no external tool. Fonts: the usual system paths, `fc-match`, a bounded scan of the font folders, then
fonts that Python packages ship (matplotlib's DejaVu Sans); with no TrueType file at all the PDF falls back to base-14
Helvetica and the PNG is reported as `PNG_TEXT_MISSING`. Optional, used when present: Chromium/Chrome, PyMuPDF, poppler
(`pdftoppm`, `pdffonts`, `pdftotext`), cairosvg, rsvg-convert, Inkscape, LibreOffice, `fc-list`.

## Failure codes (what build.py refuses or flags)

| Code | Kind | Meaning / what to do |
|---|---|---|
| `SPEC_JSON`, `SPEC_SHAPE`, `NUMBER_INVALID` | hard | spec is not valid JSON (line/col given), wrong shape, or a number like `"180mm"` |
| `NODE_ID_DUPLICATE`, `EDGE_ID_DUPLICATE`, `LABEL_DUPLICATE`, `EDGE_ENDPOINT_MISSING`, `EDGE_FLOW_INVALID` | hard | ids, same-type labels (V1/V2), endpoints, flow names |
| `SOURCE_REF_NOT_FOUND` | hard | a cited span/cell/quote does not exist; nothing is published |
| `VALUE_NOT_IN_SOURCE`, `VALUE_UNIT_MISMATCH`, `SOURCE_LABEL_NOT_IN_SPAN` | soft | a number, its unit, or the unit name not found in the cited text: check it, or mark it inferred |
| `EDGE_DANGLING`, `ARROW_MISSING`, `ARROW_DIRECTION_MISMATCH`, `EDGE_CROSSES_NODE`, `NODE_OVERLAP`, `TEXT_OUT_OF_CANVAS` | hard | read back from the drawn SVG; use the layout knobs |
| `LEGEND_MISSING`, `LEGEND_STYLE_MISMATCH`, `FLOW_ENCODING_MISMATCH`, `INSET_CALLOUT_MISMATCH` | hard | legend or flow styling differs from what is drawn |
| `STEP_ORDER_BACKWARD`, `STEP_NUMBER_NOT_DRAWN`, `LOOP_EXIT_UNSPECIFIED`, `DEPENDENCY_BACKWARD`, `PHASE_EMPTY` | soft | process / roadmap logic |
| `PDF_GLYPH_MISSING` | hard | a character no font on the machine has (the PDF would show `?`): write it another way, e.g. `°C` for `℃` |
| `CJK_FONT_MISSING`, `EXPORT_PDF_FAILED`, `EXPORT_PNG_FAILED`, `EXPORT_PNG_DPI`, `PNG_BLANK`, `PNG_TEXT_MISSING`, `PNG_IMAGES_OMITTED`, `PDF_IMAGES_OMITTED` | hard | export problems (`PNG_TEXT_MISSING`: no font outlines on the machine; `*_IMAGES_OMITTED`: an embedded raster the built-in writer cannot decode, e.g. JPEG in the PNG without PIL); the SVG is still delivered, status is not "complete", and when only such host limits remain `next` is `done` from build and finish (a new spec cannot fix them) |
| `PDF_PAGE_NOT_FIGURE_SIZE`, `PNG_NOT_REDRAWN`, `RERUN_HASH_DIFFERS`, `RERUN_NOT_RUN`, `PNG_NOT_INSPECTED` | soft | page size still wrong after a retry with the built-in writer (the PNG drawn from the old PDF is redrawn); the rerun check differed or could not run in the remaining budget; the pixels could not be read from the shipped PNG |
| `EDIT_BASE_CHANGED`, `EDIT_TOPOLOGY_CHANGED`, `EDIT_OP_NO_MATCH`, `EDIT_OP_FAILED`, `EDIT_ARROWHEAD_NOT_FOUND` | hard | in-place edit refused (base changed, untouched element moved, selector missed or ambiguous, op not applicable, a reversal with no marker or arrowhead shape to show it); the previous figure is kept |
| `EDIT_NODES_IGNORED` | soft | `nodes[]` given with `edit.mode inplace` |
| `CANVAS_LARGER_THAN_REQUESTED` | soft (hard with `figure.strict_width`) | the canvas grew past `width_mm`; the warning gives the scale and smallest text size at the requested width |
| `CONTRACT_FIELD_UNFILLED`, `CONTRACT_SCHEMA_VIOLATION`, `CONTRACT_FIELD_GUESSED` | hard / hard / soft | put real values in `contract_values` and run `finish.py` (no re-render); a guessed field also sets `next=repair_contract` |
| `BUILD_TIMEOUT`, `BUILD_CRASH` | hard | render child killed; previous figure kept, `work/last_failed_report.json` written |
| any hard failure after a complete build | hard | the revision is not published: the verified figure and its result.json stay in place |

Gaps in the material are not errors: they go to `uncertainty[]` with `type` missing / ambiguous /
conflict, and `result.json` reports them apart from runtime failures.

## Limitations

- Layout is a layered grid with orthogonal routing. Very dense figures (20+ units with many
  cross-links) stay correct but grow tall; the canvas widens beyond `width_mm` when needed and the
  change is recorded in `result.json`.
- Unit icons are generic symbols per kind, not engineering drawings of a specific instrument.
- Source binding checks that the cited span exists and contains the numbers; whether the cited
  sentence really supports the connection is the model's judgement (lexical overlap is reported).
- In-place edits change text, colour, style, arrow direction and add labels. Every selector (and each
  connector's separate arrowhead) is resolved on the supplied file before the first op, so the ops can come in
  any order. The unedited figure is kept as `edit/original_<name>.svg`; contract fields or paths named
  before/original/原图 point to it. Moving or adding geometry in a third-party SVG needs rebuild mode; a
  figure that exists only inside a PDF is redrawn, not edited.
- PDF pages without a text layer (scans) are reported, not OCR'd.
- The built-in writers decode every standard PNG (1-16 bit, palette, alpha, interlaced); JPEG passes into
  the PDF as is but needs PIL for the built-in PNG. Type3 and CFF (OpenType) font outlines are not drawn,
  so the PNG is always rasterised from the built-in writer's TrueType PDF.
- The built-in PDF writer embeds TrueType (`glyf`) fonts only; a host whose only CJK font is CFF-based gets
  `CJK_FONT_MISSING` instead of a silently substituted font.
- Edited third-party SVGs are previewed with whatever exporter is present; with only PyMuPDF the
  preview uses metric-compatible built-in fonts while the SVG keeps its original font names.
- Rare inputs still handled approximately (open items from the last code review): the built-in PNG rasteriser
  clips to a clip path's bounding box (circular insets show corners), `clip-path` set only through a CSS class
  or with `clip-rule="evenodd"` is not applied by the built-in PDF writer, a fixed-orient marker on a curved
  path is rotated by the chord rather than the tangent, `../` image links next to a renamed output copy are not
  re-linked, values below 1e-12 that differ only after the 15th decimal compare equal and a Unicode minus
  (−80) is read as positive, and per-format booleans such as `pdf_verified` / `rerun_identical` or a dictionary
  contract with a boolean `status` follow the file / payload rather than each check. Work-order leaves past the
  400th or longer than 400 characters are not citable as `workorder:<n>`.

## Version

`apparatus-route-figure` 1.0.0 (2026-12). Tested with Python 3.9.6 and 3.13.5, PyMuPDF, poppler
and Google Chrome on macOS; every script falls back to the standard library when an optional tool
is missing.
