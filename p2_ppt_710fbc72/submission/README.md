# Academic PPT Template & Layout Adaptation Skill (`ppt-710fbc72`)

A self-contained, dual-backend Agent Skill for **adapting academic slide decks and research papers into target PPTX/POTX templates** while guaranteeing true master/theme/placeholder inheritance, whole-deck batch consistency, WCAG 2.1 contrast, zero image aspect distortion, master decoration clearance, traceable evidence mapping, and rendered PDF/PNG verification.

## Directory Layout

```text
submission/
├── SKILL.md                           # Agent entry prompt & 3-command workflow
├── README.md                          # Installation, usage, I/O contract & limits
├── SUBMISSION.md                      # Challenge write-up (好任务 / 好作品 / 好效果)
├── GITHUB_URL.txt                     # Public repository pointer
├── scripts/
│   ├── prepare.py                     # Step 1: Discovery, template_contract.json, deck/paper extraction
│   ├── build.py                       # Step 2: Mode A/B/C adaptation, adaptation_report.json, evidence_map.json
│   ├── finish.py                      # Step 3: 150 dpi rendering, 7-dim fidelity audit, contract result.json
│   └── template_ooxml.py              # Shared OOXML, multi-master, WCAG, stdlib fallback, unit & schema engine
├── resources/
│   ├── typography_layout_policy.json  # Reusable typography ladder, 16:9/4:3 margins, WCAG & overflow rules
│   └── template_checklist.json        # Reusable 7-dimension audit & evidence field specification
└── examples/
    ├── README.md                      # Disclaimer for illustrative examples
    ├── adapt_plan.example.json        # Illustrative plan covering Mode A migration & Mode B paper-to-template
    └── result.example.json            # Illustrative result.json output
```

## Dependencies & Dual-Backend Compatibility

- **Required**: Python 3.9+ standard library (`zipfile`, `xml.etree.ElementTree`, `struct`, `json`, `hashlib`, `subprocess`).
- **Optional (gracefully degraded when absent)**:
  - `python-pptx` + `lxml`: primary PPTX builder; when absent (or `PPT_FORCE_STDLIB=1`), automatically falls back to the built-in pure-stdlib OOXML engine (`template_ooxml.build_pptx_stdlib`) with full native tables, images, speaker notes, and byte-identical `slideMaster`/`theme` preservation.
  - `PyMuPDF` (`fitz`): two-column PDF text reading, figure cropping, PDF text verification, and automatic 150 dpi PNG preview fallback when `pdftoppm` is unavailable; falls back to `pdftotext` for text when absent.
  - `LibreOffice` (`soffice`) + `poppler-utils` (`pdftoppm`, `pdffonts`) + `fontconfig` (`fc-list`): 150 dpi PDF/PNG rendering, font discovery, and embedded/Type 3 font audit.
  - **Zero `Pillow` dependency**: PNG, JPEG, GIF, and BMP pixel dimensions are parsed directly from binary headers in pure Python.

## Three Operating Modes (Auto-Detected)

| Mode | Inputs | Behavior |
|---|---|---|
| **Mode A (`migrate`)** | `target_template` (`.pptx/.potx`) + `source_deck` (`.pptx`) | Losslessly extracts and migrates **all 1..N slides** (titles, bullets, native tables, embedded images, charts, speaker notes) to the target master/layouts with `migration_diff.json`. |
| **Mode B (`paper_to_template`)** | `target_template` + paper (`.pdf/.md/.txt/.tex/.docx/.csv`) | Organizes research storyline (title → problem → method → result → limitation → conclusion) into target template with real page-1 authors, aspect-locked figures, styled native tables, KPI cards, and full `evidence_map.json`. |
| **Mode C (`hybrid`)** | `target_template` + `source_deck` + paper | Migrates all source slides to the target template while cross-checking quantitative claims, figures, and tables against the source paper. |

## Quick Invocation

By default, scripts read `/input`, work in `/app/work`, and write deliverables to `/app/output`. Override via environment variables (`PPT_INPUT_DIR`, `PPT_WORK_DIR`, `PPT_OUTPUT_DIR`) for local testing.

```bash
# 1. Inspect target template contract and extract inputs
python3 scripts/prepare.py

# 2. Write /app/work/adapt_plan.json (see examples/adapt_plan.example.json), then build
python3 scripts/build.py

# 3. Render 150 dpi PDF/PNG, run 7-dimension template fidelity audit & write result.json
python3 scripts/finish.py
# Optional flags:
#   --no-render   Fast structural/consistency/evidence check without LibreOffice
#   --final       Finalize result.json immediately from existing verified artifacts
```

## Key Outputs under `/app/output`

- Contract `.pptx` (default `presentation.pptx`, or custom relative path declared by `output_contract`, e.g., `exports/talk.pptx`).
- Rendered `.pdf` (default `presentation.pdf`) and 150 dpi `previews/slide_XX.png`.
- `template_contract.json`: multi-master/theme SHA-256 fingerprints, `clrMap/clrMapOvr`, dark/light canvas detection, `master_decorations`, `safe_content_box_in`, WCAG contrast matrix, and font metric resolution.
- `adaptation_report.json`: per-slide layout binding, placeholder `idx`, typography sizes, `overflow_action`, contrast, image distortion, and decoration clearance.
- `template_fidelity_audit.json` (mirrored to `verification.json`): 7-dimension audit report (`master_inheritance`, `batch_consistency`, `contrast_and_decorations`, `figure_and_table_adaptation`, `content_fidelity_and_evidence`, `export_rendering`, `notes_storyline_and_contract`).
- `evidence_map.json`: expanded `{span_id, source_file, source_page, quote}` for every slide and `backup_qa`.
- `migration_diff.json` (Mode A/C): slide-by-slide preservation report across 1..N source slides.
- `result.json`: schema-validated final status (`completed`, `partial`, `incomplete`, `blocked`, or `failed`), honestly reflecting on-disk artifacts. Optional custom contract fields in `/app/work/result_extra.json` are merged safely without overwriting protected status/artifact keys; extra diagnostics spill to `audit.json` when `additionalProperties: false`.

## Known Limitations & Failure Handling

- Complex non-standard objects in source decks (SmartArt diagrams, OMML equations, scatter/bubble/surface/combo charts, or proprietary OLE objects) are NOT vector-reconstructed; `prepare.py` explicitly records them in `degraded_objects` and `finish.py` surfaces them in audit warnings and `result.json["uncertainty"]`.
- Password-protected PDFs that reject an empty password are recorded in `blocked_sources` without halting processing of other readable sources.
- When `pdftoppm` is absent, `finish.py` automatically falls back to PyMuPDF (`fitz`) at 150 dpi for PNG previews. When `soffice` or both PNG renderers are unavailable or time out, `finish.py` never fabricates render flags or stale previews; it validates exact `render_stamp.json` hashes (`build_id` + contiguous `slide_01..slide_NN.png`) and reports honest `partial` status.
