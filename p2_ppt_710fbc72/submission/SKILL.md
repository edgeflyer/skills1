---
name: academic-ppt-template-adaptation
description: Adapt academic presentations to a target PPTX/POTX template with true slideMaster/theme/placeholder inheritance, full-deck lossless migration (Mode A), paper-to-template generation (Mode B), hybrid migrate+verify (Mode C), WCAG 2.1 contrast, zero aspect distortion, master decoration clearance, and 7-dimension PDF/OOXML audit.
---

# Academic PPT Template & Layout Adaptation Skill

Use this skill whenever an academic presentation task requires adapting an existing slide deck (`source_deck`) and/or research paper/materials (`PDF/MD/TXT/TEX/DOCX/CSV`) into a specified target template (`.pptx` or `.potx`) with verifiable master/layout inheritance, whole-deck batch consistency, traceable evidence mapping, and rendered PDF/PNG verification.

## Fixed Runtime Paths

- Inputs: `/input/case.json`, `/input/task.md`, target template `.pptx/.potx`, source deck `.pptx`, and/or paper files.
- Work dir: `/app/work` | Output dir: `/app/output` (`result.json`, contract `.pptx`, `.pdf`, `previews/slide_XX.png`, `template_contract.json`, `adaptation_report.json`, `template_fidelity_audit.json`, `evidence_map.json`, and `migration_diff.json`).

> **Text-only verification**: Do NOT visually inspect PNG files. Read structured JSON diagnostics in `/app/output/template_fidelity_audit.json`.

## 3-Step Execution Workflow

### Step 1: Discover Inputs, Extract Target Template Contract & Source Evidence

```bash
python3 /skills/weekly-skill/scripts/prepare.py
```

Read `/app/work/brief.json` (and `/app/work/evidence_pack.json` for Mode B/C, or `/app/work/source_deck_extract.json` for Mode A/C). `prepare.py` automatically:
- Detects operating mode:
  - `migrate` (**Mode A**): `target_template` + `source_deck` → losslessly extracts **all slides 1..N** (titles, bullets, native tables, embedded images into `/app/work/migrated_imgs/`, charts, speaker notes).
  - `paper_to_template` (**Mode B**): `target_template` + paper/materials → extracts two-column reading-order spans (`source_page >= 1`), real page-1 authors/affiliations/year, cropped figures with pixel aspect ratios, and tables.
  - `hybrid` (**Mode C**): `target_template` + `source_deck` + paper → migrates all slides while grounding numbers/figures/tables against the paper.
- Writes `/app/output/template_contract.json` (multi-master SHA-256 fingerprints, themes, `clrMap/clrMapOvr`, dark/light canvas detection, `master_decorations`, `safe_content_box_in`, WCAG contrast matrix, and `fc-list` font mapping).
- Writes an honest `status: "incomplete"` skeleton to `/app/output/result.json`.

### Step 2: Author `/app/work/adapt_plan.json` and Build the Adapted Deck

Write `/app/work/adapt_plan.json`, then run:

```bash
python3 /skills/weekly-skill/scripts/build.py
```

#### Rules for `adapt_plan.json`
1. **Mode A (`migrate`)**: Map **every slide 1..N** from `source_deck_extract.json` using `"source_slide_index": 1..N`. Never stop after the first 3 slides. Preserve every title, bullet point, native table (`table_id`), migrated image (`MF...`), and speaker note (`notes`). Never invent drop flags unless explicitly instructed.
2. **Mode B (`paper_to_template`)**: Cover the full academic storyline (`title`, `problem`, `method`, `result`, `limitation`, `conclusion`). For short talks (e.g., 4–5 slides), combine roles cleanly via `"covers": ["problem", "method"]`. Use real paper authors/affiliations/year on Slide 1 (`subtitle`); put audience/duration only in `eyebrow`.
3. **Mode C (`hybrid`)**: Preserve all `source_slide_index` slides AND attach paper `span_ids` / `table_refs` / `derivations` to verify figures, tables, and quantitative claims.
4. **Template & Layout Fidelity**:
   - Let `build.py` pick layouts by `role` or set `layout_index` / `master_index` from `brief.json -> template_summary.layouts_compact`.
   - Do NOT truncate titles with `...` (2-line wrap is supported).
   - Use bold lead-ins (`"Key Gain: +6.1 pp on ImageNet"`) and optional `metrics[]` KPI cards + `takeaway` strips for crisp visual hierarchy.
   - Keep `notes` distinct from slide bullets (`n-gram overlap <= 0.35`) and matched to `constraints.target_seconds` (`0.55x–1.10x`).
5. **Scientific Grounding**: Every quantitative claim on Mode B/C slides must be grounded in cited `span_ids`, `table_refs` (`"T1:r0:c2"`), or explicit `derivations` (`{"op":"ratio|diff|pct_change|sum|mean","inputs":[...],"result":"..."}`). Never mix incompatible physical units (e.g., `ms` vs `s` without conversion) or swap method attributions.

#### Compact `adapt_plan.json` Schema

```json
{
  "short_title": "Short Running Title",
  "slides": [
    {
      "role": "title",
      "source_slide_index": 1,
      "eyebrow": "Conference Oral · 180s",
      "title": "Exact Paper or Deck Title",
      "subtitle": "Real Authors\nInstitution · 2026",
      "highlights": ["Core Idea: ...", "Key Result: ..."],
      "span_ids": ["p1-s1"],
      "notes": "Spoken opening distinct from slide text."
    },
    {
      "role": "result",
      "covers": ["result"],
      "source_slide_index": 4,
      "title": "Main Quantitative Comparison",
      "metrics": [{"label": "Top-1 Acc", "value": "94.2%", "delta": "+6.1 pp"}],
      "tables": [{"table_id": "T1", "highlight_row": 2}],
      "figures": [{"id": "F2", "caption": "Fig. 2: Latency scaling across batch sizes."}],
      "bullets": ["Speedup: Latency drops from 40 ms to 20 ms (0.02 s)."],
      "takeaway": "Conclusion: Consistent gains across all benchmarks.",
      "span_ids": ["p4-s2", "p4-s5"],
      "derivations": [{"op": "ratio", "inputs": [{"value": "40 ms", "span_id": "p4-s2"}, {"value": "20 ms", "span_id": "p4-s5"}], "result": "2.0x"}],
      "notes": "Explain why the latency reduction holds under production batch sizes."
    }
  ],
  "backup_qa": [
    {"question": "How does it scale on long sequences?", "answer": "Linear memory overhead.", "span_ids": ["p6-s3"]}
  ]
}
```

### Step 3: Render, Run 7-Dimension Fidelity Audit & Finalize `result.json`

```bash
python3 /skills/weekly-skill/scripts/finish.py
```

- Fast dry check without LibreOffice during iterative plan edits: `python3 /skills/weekly-skill/scripts/finish.py --no-render`
- Instant finalization without re-rendering when on-disk PDF/PNG are already current: `python3 /skills/weekly-skill/scripts/finish.py --final`

Inspect `/app/output/template_fidelity_audit.json`. If `hard_fails` is non-empty (e.g., `TITLE_JITTER_EXCEEDED`, `SOURCE_CONTENT_LOSS`, `WCAG_CONTRAST_FAIL`, `MASTER_DECORATION_COLLISION`, `IMAGE_ASPECT_DISTORTION`, `DERIVATION_INVALID`, `ATTRIBUTION_SWAP`, `SPAN_NOT_FOUND`), revise `/app/work/adapt_plan.json`, re-run `build.py` and `finish.py` until `hard_fails` is empty and `status` is `"completed"`.

## Error Codes & Recovery

- `TEMPLATE_INVALID`: Inspect template file path; if missing, `prepare.py` auto-generates a clean fallback master template.
- `PLAN_SCHEMA` / `PLAN_SLIDE_COUNT`: Fix all listed batch errors in `adapt_plan.json` and re-run `build.py`.
- `RENDER_TIMEOUT`: LibreOffice exceeded 120s; simplify oversized media or finalize honestly with `finish.py --final` (records `partial` status without fabricating render outputs).
- `PDF_ENCRYPTED` / unreadable source: `prepare.py` records `blocked_sources` and continues with all remaining readable sources; if all sources are blocked, `result.json` reports honest `blocked` status.
