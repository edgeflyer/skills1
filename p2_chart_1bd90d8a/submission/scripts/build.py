#!/usr/bin/env python3
"""Step 2: chart_spec.json -> editable SVG + PDF + PNG, mark_map / data_to_marks,
independent checks (source re-read, SVG reverse-read, legend, units, error meaning,
entities, layout, fonts, export parameters, rerun hash), optional edit with diff,
then result.json via finish.py.

Usage: python3 build.py [--spec /app/work/chart_spec.json] [--final]
"""
from __future__ import annotations

import json
import os
import shutil
import sys
import tempfile
import time
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.dont_write_bytecode = True
import common as C  # noqa: E402
import chartlib as L  # noqa: E402
import finish  # noqa: E402

VERSION = "1.1.0"
# The parent process validates the spec, then renders in a child process ("--stage-child") into
# /app/work/staging/out with a hard timeout taken from the shared deadline; only a staged build that passes
# the delivery check replaces /app/output. A crash or timeout leaves the previous outputs in place.
CHILD = "--stage-child" in sys.argv
PROMOTE_RESERVE_S = 20.0  # kept back from the child's budget for promotion + result.json
ERR_NAMES = {"sd": "SD", "sem": "SEM", "ci95": "95% CI", "range": "range (min-max)", "given": "error values given in the source"}
HINTS = {
    "REF_SYNTAX": "use a ref printed by prepare.py, e.g. 'S1!B5:B10'",
    "SHEET_NOT_FOUND": "sheet ids are S1, S2 ... as printed by prepare.py",
    "RANGE_EMPTY": "the range has no numbers; check rows/columns against prepare.py output",
    "NON_NUMERIC_IN_RANGE": "start the range below the header row / exclude text cells",
    "TEXT_CLIPPED": "shorten the label or enlarge figure.height_mm / width",
    "ENTITY_TYPO": "spell the label exactly as in the source table or paper",
    "ENTITY_CASE_MISMATCH": "gene/protein case matters (TP53 human vs Tp53 mouse); copy the source spelling",
    "ERROR_TYPE_CONFLICT": "set panel.error to what the paper's caption states, or explain in panel.error_note",
    "SIG_SOURCE_NOT_FOUND": "cite a cell ref or an exact quote from the paper in annotations[].source",
    "CONTRACT_FIELD_UNFILLED": "add the listed keys to chart_spec.json contract_values with real content",
    "CJK_FONT_MISSING": "no CJK font installed: keep CJK text out or install a CJK font",
    "GLYPH_MISSING": "a character has no glyph in the chosen fonts; change the label or the font",
    "EDIT_TARGET_NOT_FOUND": "the edit op matched nothing; copy the exact text/colour from the original",
    "EDIT_CHANGED_DATA": "an edit moved data marks; restrict ops to text/colour/font/size",
    "LEGEND_SERIES_MISMATCH": "legend text must equal the series name",
    "LEGEND_MISSING": "several series need a legend: set panel.legend true",
    "LEGEND_COLOR_MISMATCH": "do not override series colours after legend creation; use series[].color only",
    "SERIES_SAME_COLOR": "give each series a distinct colour (drop series[].color to use the palette)",
    "LEGEND_OVER_DATA": "set figure.style_overrides.legend_loc to 'top' or 'right'",
    "TEXT_OVERLAP": "shorten category names or widen the figure (figure.width 'double' or width_mm); build already tried 30/90 degree tick rotation",
    "FONT_TOO_SMALL": "raise figure.font_size_pt to the journal minimum",
    "CVD_LOW_CONTRAST": "use the default okabe_ito palette or set distinct series[].color",
    "VALUE_MISMATCH_SVG": "a drawn mark disagrees with its source value: check axis limits/log scale/unit factor in the spec",
    "MARK_MISSING_IN_SVG": "a bound mark was not drawn (clipped by y_lim?): widen panel.y_lim",
    "CATEGORY_MISPLACED": "category order in data does not match panel.categories",
    "SOURCE_CELL_CHANGED": "an input file changed after prepare.py: rerun prepare.py then build.py",
    "AGGREGATE_MISMATCH": "recheck the agg/ error settings of the panel against the source columns",
    "ERRORBAR_MISMATCH": "recheck panel.error (sd/sem/ci95) and the error column refs",
    "ERROR_TYPE_UNDECLARED": "set panel.error (sd/sem/ci95/range/given) so the legend/caption can state it",
    "ENTITY_NOT_IN_SOURCE": "a label is not found in any source; copy it from the table/paper or explain in panel.note",
    "LABEL_UNIT_CONFLICT": "the axis label carries a unit different from y_unit; remove the unit from the label text",
    "ANNOTATION_UNSOURCED": "every annotation needs source: a cell ref or an exact quote from the paper",
    "INPLACE_UNIT_CHANGE": "in-place edits cannot rescale ticks; use edit.mode 'rebuild' with {'op':'unit','to':...,'factor':...}",
    "EDIT_OP_UNKNOWN": "edit op must be one of relabel/recolor/font/delete/set_attr/resize (inplace) or style/relabel/recolor/unit/font/size/set (rebuild)",
    "EDIT_BASE_NOT_FOUND": "edit.base must be an input file name as printed by prepare.py, or 'spec'",
    "EDIT_PATH_INVALID": "the 'set' op path must exist in chart_spec.json, e.g. panels[0].y_lim",
    "DELIVERABLE_MISSING": "rerun build.py; if it crashes, read the BUILD_CRASH line",
    "EXPORT_FONT_NOT_EMBEDDED": "use a font listed by prepare.py (fonts.latin/cjk); it will be embedded as TrueType",
    "EXPORT_SIZE": "PDF page size differs from the journal width: check figure.width / height_mm",
    "EXPORT_PNG_SIZE": "PNG pixel size differs from size x dpi: check figure.dpi",
    "EXPORT_PNG_DPI": "PNG lacks the requested dpi tag: rerun build.py",
    "BUILD_TIMEOUT": "the render did not finish before the deadline: simplify the figure (fewer panels/points) or stop with the previous outputs",
    "BUILD_CRASH": "read the detail; fix chart_spec.json if it points at the spec, else stop with the previous outputs",
    "EDITED_ORIGINAL_EXPORT_FAILED": "the edited SVG is delivered but its PDF/PNG could not be exported; report it, do not substitute the rebuilt figure",
    "EDIT_DELETES_DATA": "only annotations may be deleted in place; to drop data points change the source selection and rebuild",
    "EDIT_TARGET_PROTECTED": "add region ('xticks', 'legend') or id/selector to the relabel op; numeric tick labels cannot be edited in place",
    "XY_ROWS_NOT_ALIGNED": "give x, y and err ranges on the same physical rows (e.g. A2:A9, B2:B9, C2:C9)",
    "SUMMARY_NOT_SINGLE": "value/err/n of a summary bar must each be one cell, e.g. 'S1!C5'",
    "N_NOT_POSITIVE_INTEGER": "n must be a positive whole number; check the cited cell",
    "ERROR_NEGATIVE": "an error half-width cannot be negative; check the cell or give lo/hi bounds",
    "UNIT_CONFLICT": "cite each column separately and add 'convert' to the one in a different unit",
    "SOURCE_AMBIGUOUS": "two inputs share this file name: use the input-relative path printed by prepare.py (e.g. 'a/data.csv!B2:B6') or the S-id",
}


def hint(code: str, default: str = "") -> str:
    return HINTS.get(code, default)


def out_names(st: Dict[str, Any], spec: Dict[str, Any], brief: Dict[str, Any]) -> Dict[str, Any]:
    """Output names relative to /app/output. A contract may ask for sub-paths ('figures/figure03.svg') and for
    several files of one type ('figures/figure03.svg' and 'qc/preview.svg'): the first is the main file, the
    others are copies listed in names['extra']."""
    con = st.get("contract") or {}
    hints = con.get("file_hints") or {}
    stem = (spec.get("figure") or {}).get("name")
    if not stem:
        stem = Path(hints["svg"]).stem if hints.get("svg") else (f"figure{int(brief['target_figure']):02d}" if brief.get("target_figure") else "figure")
    stem = L.slug(stem).replace("-", "_") or "figure"
    names: Dict[str, Any] = {k: C.safe_relpath(hints.get(k) or f"{stem}.{k}") for k in ("svg", "pdf", "png")}
    names["stem"] = stem
    names["extra"] = {k: [r for r in (C.safe_relpath(x) for x in (con.get("file_list") or {}).get(k, [])) if r != names[k]]
                      for k in ("svg", "pdf", "png")}
    return names


def _relout(p: Any, out: Path) -> str:
    try:
        return Path(p).resolve().relative_to(out.resolve()).as_posix()
    except Exception:
        return Path(str(p)).name


def sheet_map_from_brief(brief: Dict[str, Any]) -> Dict[str, Any]:
    return {t["id"]: {"file": t["file"], "rel": t.get("rel"), "sha256": t.get("sha256"), "sheet": t.get("sheet")}
            for t in brief.get("tables", []) if not t.get("error")}


# --------------------------------------------------------------------------- checks
def source_reread(mm: Dict[str, Any], smap: Dict[str, Any], plan: Dict[str, Any]) -> Dict[str, Any]:
    """Fresh read of the source files; every bound cell and every aggregate is recomputed."""
    ws2 = L.workspace_from_map(smap, Path("/"))
    by_file = {}
    for sid, sh in ws2.sheets.items():
        by_file[(sh.get("rel") or Path(sh["file"]).name, sh.get("sheet"))] = sid
    fails, n_cells, n_aggr = [], 0, 0
    hash_bad = set()
    for mid, e in mm.items():
        vals = []
        for c in e.get("cells", []):
            sid = by_file.get((c.get("file"), c.get("sheet")))
            if sid is None:
                fails.append({"code": "SOURCE_FILE_GONE", "where": mid, "detail": c.get("file")})
                continue
            now = ws2.sheets[sid].get("sha256")
            if c.get("file_sha256") and now and c["file_sha256"] != now and c.get("file") not in hash_bad:
                hash_bad.add(c.get("file"))
                fails.append({"code": "SOURCE_FILE_CHANGED", "where": c.get("file"), "detail": f"sha256 {c['file_sha256'][:12]} at binding, {now[:12]} now"})
            pr = C.parse_ref(f"X!{c['cell']}")
            rec = ws2.record(sid, pr[1], pr[2])
            n_cells += 1
            if rec["raw"] != c.get("raw") or rec["value"] != c.get("value"):
                fails.append({"code": "SOURCE_CELL_CHANGED", "where": mid, "detail": f"{c['cell']}: bound {c.get('raw')} vs file {rec['raw']}"})
            vals.append(rec["value"])
        f = e.get("unit_factor", 1.0)  # per-mark factor recorded at planning (series/panel convert)
        if e["role"] in ("bar", "center", "errorbar") and e.get("derivation", "").startswith(("mean of", "median of", "sd of", "sem of", "ci95 of")) or (
                e["role"] == "errorbar" and " of the same " in (e.get("derivation") or "")):
            nums = [v for v in vals if v is not None]
            if len(nums) >= 2 and not any(k in (e.get("derivation") or "") for k in ("cell ",)):
                stt = L.stats(nums)
                center = stt["median"] if (e.get("derivation") or "").startswith("median") else stt["mean"]
                n_aggr += 1
                if e["role"] in ("bar", "center") and abs(center * f - e["value"]) > 1e-9 * max(1, abs(e["value"])):
                    fails.append({"code": "AGGREGATE_MISMATCH", "where": mid, "detail": f"recomputed {center * f} vs drawn {e['value']}"})
                if e["role"] == "errorbar" and e.get("error_type") in ("sd", "sem", "ci95"):
                    half = stt[e["error_type"]] * f
                    if abs((e["hi"] - e["lo"]) / 2 - half) > 1e-9 * max(1, half):
                        fails.append({"code": "ERRORBAR_MISMATCH", "where": mid, "detail": f"recomputed half-width {half} vs drawn {(e['hi'] - e['lo']) / 2}"})
    return {"cells_reread": n_cells, "aggregates_recomputed": n_aggr, "fails": fails}


def caption_for_panel(pid: str, brief) -> Dict[str, Any]:
    """Error-bar words and n stated for one panel: the panel's own part of the best-ranked caption ('a, ... s.e.m.,
    n = 6. b, ... s.d.') when the caption is split by panel, else the whole caption. Never merged across PDFs."""
    best, best_score = None, None
    for d in brief.get("pdfs", []):
        caps = d.get("captions") or []
        if caps and (best_score is None or caps[0].get("score", 0) > best_score):
            best, best_score = d, caps[0].get("score", 0)
    if best is None:
        return {"error_types": [], "n_values": [], "scope": None}
    whole = {"error_types": best.get("caption_error_types") or [], "n_values": best.get("caption_n_values") or []}
    seg = (best.get("caption_panels") or {}).get(str(pid).lower())
    src = best.get("rel") or Path(best["path"]).name
    if seg:
        return {"error_types": seg.get("error_types") or whole["error_types"], "n_values": seg.get("n_values") or whole["n_values"],
                "scope": f"panel {pid} of the caption in {src}" + ("" if seg.get("error_types") else " (error words from the whole caption)")}
    return {**whole, "scope": f"whole caption in {src}"}


def error_type_vs_caption(plan, brief) -> List[Dict[str, Any]]:
    out = []
    for p in plan["panels"]:
        cap_types = set(caption_for_panel(p["id"], brief)["error_types"])
        if len(cap_types) != 1:
            continue
        ct = next(iter(cap_types))
        if p["type"] in ("bar", "dot", "line") and p["error"] in ("sd", "sem", "ci95") and p["error"] != ct:
            out.append({"code": "ERROR_TYPE_CONFLICT" if not p.get("error_note") else "ERROR_TYPE_DIFFERS_NOTED", "where": p["id"],
                        "detail": f"panel draws {ERR_NAMES[p['error']]}, the paper caption states {ERR_NAMES.get(ct, ct)}", "hard": not p.get("error_note")})
    return out


def n_vs_caption(plan, brief) -> List[Dict[str, Any]]:
    out = []
    for p in plan["panels"]:
        cf = caption_for_panel(p["id"], brief)
        capn = set(cf["n_values"])
        if not capn:
            continue
        ns = sorted({m["n"] for s in p["series"] for m in s["marks"] if m.get("n")})
        miss = [n for n in ns if n not in capn]
        if miss:
            out.append({"code": "N_CAPTION_MISMATCH", "where": p["id"], "detail": f"panel {p['id']}: source n values {ns}; {cf['scope']} states n = {sorted(capn)}"})
    return out


def sig_sources(plan, ws: L.Workspace, brief, soft: Optional[List[Dict[str, Any]]] = None) -> List[Dict[str, Any]]:
    fails = []
    corpus_txt = None
    for p in plan["panels"]:
        for a in p.get("annotations", []):
            src = str(a.get("source", ""))
            if C.parse_ref(src):
                try:
                    recs = ws.range_records(src, "annotation")
                    if not recs:
                        fails.append({"code": "SIG_SOURCE_NOT_FOUND", "where": p["id"], "detail": f"cell {src} is empty"})
                    elif not _is_sig_evidence(recs, a.get("label")):
                        fails.append({"code": "SIG_SOURCE_NOT_SIGNIFICANCE", "where": p["id"],
                                      "detail": f"cell {src} = {[r['raw'] for r in recs][:3]} (header '{recs[0].get('header', '')}') is not a P value, "
                                                "star code or significance statement"})
                except L.SpecError as e:
                    fails.append({"code": "SIG_SOURCE_NOT_FOUND", "where": p["id"], "detail": e.hint})
                continue
            if corpus_txt is None:
                parts = [json.dumps(brief.get("case", {}), ensure_ascii=False)]
                tdir = C.paths()["work"] / "pdf_text"
                if tdir.is_dir():
                    parts += [f.read_text(encoding="utf-8", errors="ignore") for f in sorted(tdir.glob("*.txt"))]
                corpus_txt = _norm("\n".join(parts))
            q = _norm(src.split(":", 1)[-1] if src.lower().startswith(("pdf", "paper", "caption")) else src)
            q = q.strip("'\" ")
            if len(q) < 3 or q not in corpus_txt:
                fails.append({"code": "SIG_SOURCE_NOT_FOUND", "where": p["id"], "detail": f"quote not found in paper/case text: {src[:80]}"})
                continue
            verdict = _p_verdict(q)
            if verdict is not None and verdict != _label_wants(a.get("label")):
                fails.append({"code": "SIG_SOURCE_NOT_SIGNIFICANCE", "where": p["id"],
                              "detail": f"'{a.get('label')}' drawn, but the cited text gives {', '.join(_p_values(q)) or 'no P value'}"})
                continue
            # the quote proves the P value exists; does it also say which two groups were compared?
            ends = [m for s_ in p["series"] for m in s_["marks"] if m["id"] in (a.get("marks") or [])]
            need = []
            if len({m.get("series") for m in ends}) > 1:
                need += [m.get("series") for m in ends]
            if len({m.get("category") for m in ends}) > 1:
                need += [m.get("category") for m in ends]
            if soft is not None and need and not all(_norm(str(n)) in q for n in need if n):
                pair = " vs ".join(f"{m.get('series')}|{m.get('category')}" for m in ends)
                soft.append({"code": "SIG_COMPARISON_UNSTATED", "where": p["id"],
                             "detail": f"'{a.get('label')}' drawn between {pair}; the cited text gives the P value but not this comparison: "
                                       "confirm with the authors or remove the mark"})
    return fails


def _p_values(text: str) -> List[str]:
    import re
    return [m.group(0) for m in re.finditer(r"(?<![a-z])[pq](?:\s*[-_]?\s*(?:adj|val(?:ue)?))?\s*([<=>≤≥])\s*(\d*\.?\d+(?:\s*[x×]\s*10\s*[-−]?\d+|e[-−]?\d+)?)",
                                            text or "", re.I)]


def _p_verdict(text: str) -> Optional[bool]:
    """True when the text states a significant P (< 0.05), False when it only states non-significant ones, None when no P value."""
    import re
    sig, ns = False, False
    for m in re.finditer(r"(?<![a-z])[pq](?:\s*[-_]?\s*(?:adj|val(?:ue)?))?\s*([<=>≤≥])\s*(\d*\.?\d+)(?:\s*[x×]\s*10\s*([-−]?\d+)|e([-−]?\d+))?",
                         text or "", re.I):
        op, v = m.group(1), float(m.group(2))
        ex = m.group(3) or m.group(4)
        if ex:
            v *= 10 ** int(ex.replace("−", "-"))
        if op in ("<", "≤", "=") and v <= 0.05 and not (op == "=" and v == 0.05):
            sig = True
        else:
            ns = True
    if re.search(r"(^|\s)n\.?\s?s\.?($|\s|[,;)])|not significant|无显著", text or "", re.I):
        ns = True
    return True if sig else (False if ns else None)


def _label_wants(label: Any) -> bool:
    """A star / P label claims significance; 'ns' / 'n.s.' claims none."""
    import re
    return not re.fullmatch(r"\s*n\.?\s?s\.?\s*", str(label or ""), re.I)


def _is_sig_evidence(recs: List[Dict[str, Any]], label: Any = "*") -> bool:
    import re
    text = " ".join(str(r.get("raw", "")) for r in recs)
    head = " ".join(str(r.get("header", "")) for r in recs)
    want = _label_wants(label)
    verdict = _p_verdict(text)
    if verdict is not None:
        return verdict == want
    if re.search(r"\*", text):
        return want
    if re.search(r"signific|显著", text, re.I):
        return want and not re.search(r"not significant|无显著", text, re.I)
    nums = [r.get("value") for r in recs if r.get("kind") in ("num", "pct")]
    if nums and all(v is not None and 0 <= v <= 1 for v in nums) and \
            re.search(r"(^|[^a-z])(p|q|padj|fdr)([^a-z]|$)|p[-_ ]?val|显著", head, re.I):
        # a bare P-value cell: significant only below 0.05 (a star on p = 0.9 is rejected)
        return all(v < 0.05 for v in nums) if want else all(v >= 0.05 for v in nums)
    return False


def screen_significance(spec: Dict[str, Any], brief) -> List[Dict[str, Any]]:
    """Before drawing: a bracket cited to a sentence is kept only when that sentence names both compared groups.
    Otherwise it is removed from the spec (not drawn) and reported."""
    omitted = []
    for p in spec.get("panels") or []:
        keep = []
        for a in p.get("annotations") or []:
            src = str(a.get("source", ""))
            if a.get("type", "sig") != "sig" or C.parse_ref(src):
                keep.append(a)
                continue
            q = _norm(src.split(":", 1)[-1] if src.lower().startswith(("pdf", "paper", "caption")) else src)
            fa, ta = [x.strip() for x in str(a.get("from", "")).split("|")], [x.strip() for x in str(a.get("to", "")).split("|")]
            need = [x for x, y in zip(fa, ta) if x != y for x in (x, y)] if len(fa) == len(ta) else fa + ta
            missing = [n for n in need if n and _norm(n) not in q]
            if missing:
                omitted.append({"code": "SIG_OMITTED_COMPARISON_UNSTATED", "where": str(p.get("id", "")),
                                "detail": f"'{a.get('label')}' {a.get('from')} vs {a.get('to')} not drawn: the cited text does not name {missing}; "
                                          "confirm the compared groups with the authors"})
            else:
                keep.append(a)
        if p.get("annotations"):
            p["annotations"] = keep
    return omitted


def _norm(s: str) -> str:
    import re
    import unicodedata

    s = unicodedata.normalize("NFKC", s).replace("−", "-").replace("‐", "-")
    return re.sub(r"\s+", " ", s).lower()


def export_checks(files: Dict[str, str], size_mm, dpi: int, label_texts: List[str], reg) -> Dict[str, Any]:
    svg, pdf, png = Path(files["svg"]), Path(files["pdf"]), Path(files["png"])
    res: Dict[str, Any] = {"fails": [], "soft": []}
    raw = svg.read_text(encoding="utf-8")
    n_text = raw.count("<text")
    sv = {"text_elements": n_text, "bytes": svg.stat().st_size, "opens": L.svg_opens(svg)}
    outlined = "glyph" in raw[:200] or (n_text == 0 and label_texts)
    sv["text_as_text"] = not outlined
    if outlined:
        res["fails"].append({"code": "SVG_TEXT_OUTLINED", "detail": "labels are not <text> elements"})
    res["svg"] = sv
    fonts = L.pdf_fonts(pdf)
    not_emb = [f["name"] for f in fonts if not f.get("embedded")]
    type3 = [f["name"] for f in fonts if "Type 3" in str(f.get("type"))]
    txt, size = L.pdf_text_and_size(pdf)
    flat = _norm(txt).replace(" ", "")
    found = [t for t in label_texts if _norm(t).replace(" ", "") in flat]
    frac = len(found) / max(1, len(label_texts))
    vi = L.pdf_vector_info(pdf)
    res["pdf"] = {"fonts": fonts, "all_embedded": not not_emb and bool(fonts), "type3_fonts": type3,
                  "page_size_mm": [round(size[0], 2), round(size[1], 2)] if size else None,
                  "labels_extractable_fraction": round(frac, 3) if txt else None,
                  "vector": (vi["images"] == 0) if vi else None, "embedded_images": vi["images"] if vi else None,
                  "vector_paths": vi["drawings"] if vi else None}
    if vi is None:
        res["soft"].append({"code": "PDF_VECTOR_UNCHECKED", "detail": "no PyMuPDF/pdfimages to inspect the PDF content"})
    elif vi["images"] and not vi["drawings"]:
        res["fails"].append({"code": "PDF_NOT_VECTOR", "detail": f"the PDF page is {vi['images']} embedded image(s) without vector paths"})
    elif vi["images"]:
        res["soft"].append({"code": "PDF_HAS_RASTER_PARTS", "detail": f"{vi['images']} embedded image(s) next to {vi['drawings']} vector paths"})
    if not fonts:
        res["soft"].append({"code": "PDF_FONTS_UNCHECKED", "detail": "no pdffonts/PyMuPDF to list fonts"})
    if not_emb:
        res["fails"].append({"code": "EXPORT_FONT_NOT_EMBEDDED", "detail": not_emb})
    if type3:
        res["soft"].append({"code": "PDF_TYPE3_FONT", "detail": f"{type3} embedded as Type 3 (typical for CFF-based CJK fonts); text still selectable"})
    if not txt and not L.pdf_text_tool():
        res["soft"].append({"code": "PDF_TEXT_UNCHECKED", "detail": "no PyMuPDF/pdftotext; label text in the PDF was not checked"})
    elif frac < 0.8:
        res["fails"].append({"code": "PDF_TEXT_NOT_EXTRACTABLE", "detail": f"only {frac:.0%} of labels found as text in PDF"})
    if size and (abs(size[0] - size_mm[0]) > 0.6 or abs(size[1] - size_mm[1]) > 0.6):
        res["fails"].append({"code": "EXPORT_SIZE", "detail": f"PDF is {size[0]:.1f}x{size[1]:.1f} mm, spec {size_mm[0]}x{size_mm[1]} mm"})
    pi = L.png_info(png)
    exp_w, exp_h = round(size_mm[0] / 25.4 * dpi), round(size_mm[1] / 25.4 * dpi)
    pi.update({"expected_px": [exp_w, exp_h], "expected_dpi": dpi,
               "color_space": (f"sRGB-tagged {pi.get('bit_depth')}-bit {pi.get('color_type')}" if pi.get("srgb_chunk") else
                               f"untagged {pi.get('bit_depth')}-bit {pi.get('color_type')} (matplotlib writes sRGB values; no sRGB/iCCP chunk)")})
    if abs(pi.get("width_px", 0) - exp_w) > 2 or abs(pi.get("height_px", 0) - exp_h) > 2:
        res["fails"].append({"code": "EXPORT_PNG_SIZE", "detail": f"{pi.get('width_px')}x{pi.get('height_px')} px, expected {exp_w}x{exp_h}"})
    if not pi.get("dpi") or abs(pi["dpi"] - dpi) > 1:
        res["fails"].append({"code": "EXPORT_PNG_DPI", "detail": f"PNG dpi metadata {pi.get('dpi')}, expected {dpi}"})
    res["png"] = pi
    diff = L.raster_consistency(pdf, png)
    res["pdf_png_mean_abs_diff"] = diff
    if diff is not None and diff > 0.05:
        res["soft"].append({"code": "PDF_PNG_DIFFER", "detail": f"mean abs pixel diff {diff:.3f}"})
    return res


def rerun_hash(out: Path, names: Dict[str, Any], main_svg: Path) -> Dict[str, Any]:
    src = out / "source"
    tmp = Path(tempfile.mkdtemp(prefix="rerun_", dir=str(C.paths()["work"])))
    t = time.time()
    budget = min(180.0, C.remaining_s() - PROMOTE_RESERVE_S - 20)
    try:
        if budget < 20:
            return {"ok": None, "detail": f"skipped: {C.remaining_s():.0f} s left before the deadline", "seconds": 0.0}
        code, so, se = C.run_group([sys.executable, "-B", str(src / "make_figure.py"), str(tmp)], timeout=budget, new_group=not CHILD)
        if code is None:
            return {"ok": None, "detail": f"rerun stopped after {budget:.0f} s (deadline); run source/make_figure.py later to confirm",
                    "seconds": round(time.time() - t, 1)}
        svg2 = tmp / Path(names["svg"]).name
        if code != 0 or not svg2.exists():
            return {"ok": False, "detail": (se or so)[-400:], "seconds": round(time.time() - t, 1)}
        h1, h2 = C.sha256_file(main_svg), C.sha256_file(svg2)
        return {"ok": h1 == h2, "svg_sha256": h1, "rerun_svg_sha256": h2, "seconds": round(time.time() - t, 1),
                "command": "python3 source/make_figure.py <outdir>"}
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


MAKE_FIGURE = '''#!/usr/bin/env python3
"""Re-create {svg} / {pdf} / {png} and mark_map.json from the copied source data.
Usage: python3 make_figure.py [outdir]     (needs python3 + matplotlib; lib/ holds the plotting code)"""
import json, sys
from pathlib import Path
HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE / "lib"))
sys.dont_write_bytecode = True
import chartlib as L
spec = json.loads((HERE / "chart_spec.json").read_text(encoding="utf-8"))
smap = json.loads((HERE / "sheet_map.json").read_text(encoding="utf-8"))
style = json.loads((HERE / "style.json").read_text(encoding="utf-8"))
out = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE / "rerun"
ws = L.workspace_from_map(smap, HERE)
r = L.render_pipeline(spec, ws, style, out / "{stem}", "{version}")
for k, name in (("svg", "{svg_name}"), ("pdf", "{pdf_name}"), ("png", "{png_name}")):
    p = Path(r["reg"]["files"][k])
    if p.name != name:
        p.rename(out / name)
(out / "mark_map.json").write_text(json.dumps(r["mark_map"], ensure_ascii=False, indent=1), encoding="utf-8")
print(json.dumps({{"ok": True, "out": str(out), "marks": len(r["mark_map"])}}))
'''


def write_source_package(out: Path, spec, style, smap, names) -> Dict[str, Any]:
    src = out / "source"
    if src.exists():
        shutil.rmtree(src)
    (src / "lib").mkdir(parents=True)
    (src / "data").mkdir()
    local_map = {}
    copied = {}
    for sid, v in smap.items():
        f = Path(v["file"])
        rel = C.safe_relpath(v.get("rel") or f.name)
        if str(f) not in copied:
            dst = src / "data" / rel
            dst.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(f, dst)
            copied[str(f)] = f"data/{rel}"
        # same input-relative name and hash as the original binding, so the rerun writes identical data-src
        local_map[sid] = {"file": copied[str(f)], "rel": rel, "sha256": v.get("sha256"), "sheet": v.get("sheet")}
    for lib in ("chartlib.py", "common.py"):
        shutil.copy2(Path(__file__).resolve().parent / lib, src / "lib" / lib)
    shutil.copy2(C.SKILL_DIR / "resources" / "journal_styles.json", src / "lib" / "journal_styles.json")
    C.write_json(src / "chart_spec.json", spec)
    C.write_json(src / "style.json", style)
    C.write_json(src / "sheet_map.json", local_map)
    (src / "make_figure.py").write_text(MAKE_FIGURE.format(version=VERSION, stem=names["stem"], svg=names["svg"], pdf=names["pdf"], png=names["png"],
                                                           svg_name=Path(names["svg"]).name, pdf_name=Path(names["pdf"]).name,
                                                           png_name=Path(names["png"]).name), encoding="utf-8")
    return {"dir": str(src), "make_figure": str(src / "make_figure.py"), "data_files": list(copied.values())}


def label_texts(plan) -> List[str]:
    out = []
    for p in plan["panels"]:
        out += [p.get("title", ""), p.get("x_label", ""), p.get("y_label", "")]
        if len(p["series"]) > 1 or p.get("legend"):
            out += [s["name"] for s in p["series"]]
        out += list(p.get("categories", []))
        out += list(p.get("rows", [])) + list(p.get("cols", []))
    return [t for t in out if t and len(t) < 80]


def make_caption(plan, spec, mm) -> str:
    parts = []
    if spec.get("caption"):
        parts.append(str(spec["caption"]).strip())
    for p in plan["panels"]:
        lab = f"({p['id']})"
        if p["type"] == "heatmap":
            srcs = sorted({e.get("src", "").split("!")[0] for e in mm.values() if e["panel"] == p["id"] and e.get("src")})
            parts.append(f"{lab} Heatmap of {p.get('value_label_full') or 'values'}; colour scale {p['cmap']} from {p['vmin']:g} to {p['vmax']:g}; source {', '.join(srcs)}.")
            continue
        if p["type"] in L.CATEGORICAL:
            what = {"bar": "Bars", "dot": "Horizontal lines", "box": "Boxes"}[p["type"]]
            center = "median" if p["agg"] == "median" or p["type"] == "box" else "mean"
            desc = f"{what} show the {center}"
            if p["type"] == "box":
                desc = "Boxes show quartiles and median; whiskers extend to the most extreme value within 1.5 IQR"
            elif p["error"] in ERR_NAMES:
                desc += f"; error bars show {ERR_NAMES[p['error']]}"
            if p["show_points"] or p["type"] == "dot":
                desc += "; dots are individual values"
            ns = [f"{m['series']}/{m['category']} n = {m['n']}" + _nd_note(m) for s in p["series"] for m in s["marks"] if m.get("n")]
            if ns:
                desc += "; " + ", ".join(ns)
        else:
            desc = f"{'Points' if p['type'] == 'scatter' else 'Lines with points'} show source x-y pairs"
            if any(m.get("error") for s in p["series"] for m in s["marks"]):
                desc += f"; error bars show {ERR_NAMES.get(p['error'], p['error'])} from the source"
        if p["type"] in ("scatter", "line"):
            srcs = []
            for s_ in p["series"]:
                xs = [m["cells"][0] for m in s_["marks"]]
                ys = [m["cells"][1] for m in s_["marks"]]
                srcs.append(f"{s_['name']}: x {L.src_string(xs)}, y {L.src_string(ys)}")
        else:
            srcs = sorted({e["src"] for e in mm.values() if e["panel"] == p["id"] and e.get("src") and e["role"] in ("bar", "center", "box")})
        src_txt = "; ".join(srcs[:6]) + (" ..." if len(srcs) > 6 else "")
        sig = [a for a in p.get("annotations", []) if a["type"] == "sig"]
        sig_txt = f" Significance marks are copied from {', '.join(str(a['source'])[:60] for a in sig)} (not recomputed)." if sig else ""
        parts.append(f"{lab} {p.get('y_label') or ''}. {desc}. Source cells: {src_txt}.{sig_txt}")
    return " ".join(parts)


_NUM_WORDS = {1: "one", 2: "two", 3: "three", 4: "four", 5: "five"}


def _nd_note(m: Dict[str, Any]) -> str:
    """'n = 5, one n.d.': replicates that were missing in the source are named, not silently dropped."""
    ex = m.get("excluded_cells") or []
    if not ex:
        return ""
    raws = sorted({str(c.get("raw") or "blank").strip() or "blank" for c in ex})
    cells = ",".join(str(c.get("cell")) for c in ex)
    return f", {_NUM_WORDS.get(len(ex), str(len(ex)))} {'/'.join(raws)} (cell{'s' if len(ex) > 1 else ''} {cells}, excluded)"


def checkpoints(ch: Dict[str, Any]) -> Dict[str, Any]:
    def st(fails, soft=()):
        return "fail" if fails else ("warn" if soft else "pass")

    d = ch
    return {
        "scientific_entities": {"status": st(d["entities"]["errors"], d["entities"]["not_in_sources"]), "evidence": d["entities"]},
        "spatial_relations": {"status": st(d["layout"]["clipped"] or d["category_fails"], d["layout"]["overlaps"] or d["layout"]["legend_over_data"] or d["layout"]["column_left_edges_misaligned"]),
                              "evidence": {"clipped": d["layout"]["clipped"], "overlaps": d["layout"]["overlaps"], "legend_over_data": d["layout"]["legend_over_data"],
                                           "misaligned_columns": d["layout"]["column_left_edges_misaligned"], "category_placement_ok": f"{d['svg']['category_ok']}/{d['svg']['category_checks']}"}},
        "data_encoding": {"status": st(d["svg"]["fails"] + d["reread"]["fails"]),
                          "evidence": {"svg_reverse_read": f"{d['svg']['passed']}/{d['svg']['checked']} marks within tolerance (max abs err {d['svg']['max_abs_err']:.3g})",
                                       "source_cells_reread": d["reread"]["cells_reread"], "aggregates_recomputed": d["reread"]["aggregates_recomputed"]}},
        "legend_and_annotation": {"status": st(d["legend"]["fails"] + d["annot_hard"], d["annot_soft"]),
                                  "evidence": {"legend_entries": d["legend"]["entries"], "issues": d["annot_hard"] + d["annot_soft"]}},
        "editable_source": {"status": st(d["editable_fails"]), "evidence": {"svg_text_elements": d["export"]["svg"]["text_elements"],
                                                                           "marks_tagged": d["tag"], "rerun": d["rerun"]}},
        "export_format": {"status": st(d["export"]["fails"], d["export"]["soft"]),
                          "evidence": {"pdf": {k: v for k, v in d["export"]["pdf"].items() if k != "fonts"}, "pdf_fonts": [f"{f['name']} ({f.get('type')}, embedded={f.get('embedded')})" for f in d["export"]["pdf"]["fonts"]],
                                       "png": d["export"]["png"], "colorblind": d["cvd"]}},
    }


def build_and_check(spec, ws, style, smap, out_base: Path, brief, corpus, names, with_rerun: bool, out: Path) -> Dict[str, Any]:
    r = L.render_pipeline(spec, ws, style, out_base, VERSION)
    plan, reg, mm = r["plan"], r["reg"], r["mark_map"]
    files = {k: v for k, v in reg["files"].items()}
    # rename to contract names
    for k in ("svg", "pdf", "png"):
        target = out / names[k] if out_base.parent == out else out_base.with_suffix("." + k)
        target.parent.mkdir(parents=True, exist_ok=True)
        if Path(files[k]) != target:
            Path(files[k]).replace(target)
            files[k] = str(target)
    hard: List[Dict[str, Any]] = []
    soft: List[Dict[str, Any]] = list(r["warn"])
    svgc = L.verify_svg_against_marks(Path(files["svg"]), plan, mm)
    legc = L.legend_check(Path(files["svg"]), plan, mm)
    reread = source_reread(mm, smap, plan)
    annot_hard, annot_soft = [], []
    for e in error_type_vs_caption(plan, brief):
        (annot_hard if e.pop("hard") else annot_soft).append(e)
    annot_soft += n_vs_caption(plan, brief)
    annot_hard += sig_sources(plan, ws, brief, annot_soft)
    for p in plan["panels"]:
        if p["type"] != "heatmap" and not p.get("y_label"):
            annot_hard.append({"code": "AXIS_LABEL_MISSING", "where": p["id"], "detail": "y axis has no label"})
        if p["type"] != "heatmap" and not p.get("y_unit") and not p.get("unitless"):
            annot_soft.append({"code": "UNIT_UNKNOWN", "where": p["id"], "detail": "no unit in spec or source header; set y_unit (or 'unitless': true for ratios/counts)"})
        for uc in (p.get("unit_conversions") or []) if p.get("unit_partial") else []:
            if uc["factor"] != 1.0:
                annot_soft.append({"code": "UNIT_CONVERTED", "where": f"{p['id']} {', '.join(uc['cols'])}",
                                   "detail": f"{uc['role']} cells {', '.join(uc['cols'])} converted {uc['from']} -> {uc['to']} (x{uc['factor']:g})"
                                             + (f"; reason: {p['unit_note']}" if p.get("unit_note") else "; no unit_note given") + "; confirm with the authors if the header unit was a typo"})
    ent = L.entity_check(label_texts(plan), set(corpus))
    lay = reg["layout"]
    cvd = L.colorblind_check([s["color"] for p in plan["panels"] for s in p["series"]])
    expc = export_checks(files, reg["size_mm"], r["dpi"], label_texts(plan), reg)
    tag = r["tag"]
    editable_fails = []
    if tag["tagged"] != tag["expected"]:
        editable_fails.append({"code": "MARK_ID_MISSING", "detail": f"{tag['tagged']}/{tag['expected']} marks found in SVG"})
    rerun = {"ok": None, "detail": "skipped"}
    if with_rerun:
        rerun = rerun_hash(out, names, Path(files["svg"]))
        if rerun.get("ok") is False:
            soft.append({"code": "RERUN_HASH_DIFFERS", "detail": rerun.get("detail") or "rerun SVG hash differs"})
    hard += svgc["fails"] + legc["fails"] + reread["fails"] + annot_hard + editable_fails + expc["fails"]
    hard += [{"code": e["code"], "where": f"label text '{e['token']}'", "detail": f"figure shows '{e['token']}', sources spell it "
              f"{e.get('source_spelling') or [e.get('closest_in_source')]}"} for e in ent["errors"]]
    hard += [{"code": "TEXT_CLIPPED", "where": c["id"], "detail": c["text"]} for c in lay["clipped"]]
    for w in reg["warnings"]:
        (hard if w["code"] == "GLYPH_MISSING" else soft).append(w)
    for n in reg["font_notes"]:
        (hard if n.startswith("CJK_FONT_MISSING") else soft).append({"code": "CJK_FONT_MISSING" if n.startswith("CJK") else "FONT_SUBSTITUTED", "detail": n})
    soft += annot_soft + expc["soft"]
    if ent["not_in_sources"]:
        soft.append({"code": "ENTITY_NOT_IN_SOURCE", "detail": ent["not_in_sources"]})
    if lay["overlaps"]:
        soft.append({"code": "TEXT_OVERLAP", "detail": lay["overlaps"][:6]})
    if lay["legend_over_data"]:
        soft.append({"code": "LEGEND_OVER_DATA", "detail": lay["legend_over_data"]})
    minf = float(style.get("min_font_pt", 5))
    small = [s for s in lay["font_sizes_pt"] if s < minf - 1e-6]
    if small:
        soft.append({"code": "FONT_TOO_SMALL", "detail": f"sizes {small} pt below style minimum {minf} pt"})
    if not cvd["ok"]:
        soft.append({"code": "CVD_LOW_CONTRAST", "detail": cvd})
    for fx in reg["auto_fixes"]:
        r["changes"].append({"what": fx["what"], "before": None, "after": fx["action"], "reason": "automatic layout repair", "by": "script"})
    chk = {"svg": svgc, "legend": legc, "reread": reread, "annot_hard": annot_hard, "annot_soft": annot_soft, "entities": ent,
           "layout": lay, "cvd": cvd, "export": expc, "tag": tag, "rerun": rerun, "editable_fails": editable_fails,
           "category_fails": [f for f in svgc["fails"] if f["code"] == "CATEGORY_MISPLACED"]}
    return {"r": r, "files": files, "hard": hard, "soft": soft, "chk": chk}


def _in_panel(where: Any, pid: str) -> bool:
    import re
    w = str(where or "")
    return w == pid or bool(re.match(rf"^{re.escape(pid)}([^\w-]|$)", w)) or w.startswith(f"m-{pid}-")


def annotation_checklist(plan, hard, soft, legend, caption: str, brief, omitted) -> List[Dict[str, Any]]:
    """Per panel: axis labels, unit, magnitude, legend, error bars, significance, sample size -> pass/warn/fail/n.a. with evidence."""
    out = []
    for p in plan["panels"]:
        pid = p["id"]
        cap = caption_for_panel(pid, brief)
        cap_err = cap["error_types"]
        hc = {h.get("code") for h in hard if _in_panel(h.get("where"), pid)}
        sc = {w.get("code") for w in soft if _in_panel(w.get("where"), pid)}

        def st(f=(), w=(), na=False):
            return "fail" if hc & set(f) else ("warn" if sc & set(w) else ("n/a" if na else "pass"))
        vals = [m.get("value") for s_ in p["series"] for m in s_["marks"] if isinstance(m.get("value"), (int, float))]
        ents = [e for e in (legend or {}).get("entries", []) if e.get("panel") == pid]
        names = [s_["name"] for s_ in p["series"]]
        ns = {f"{s_['name']}|{m.get('category')}": m.get("n") for s_ in p["series"] for m in s_["marks"] if m.get("n")}
        sig = [{"label": a.get("label"), "between": a.get("marks"), "source": str(a.get("source"))[:120]} for a in p.get("annotations") or []]
        om = [o["detail"] for o in omitted if o.get("where") == pid]
        item = {
            "panel": pid, "type": p["type"],
            "axis_labels": {"status": "fail" if "AXIS_LABEL_MISSING" in hc else "pass", "y": p.get("y_label"),
                            "x": p.get("x_label") or (f"categories {p.get('categories')}" if p.get("categories") else None)},
            "unit": {"status": st(("UNIT_CONFLICT", "UNIT_MISMATCH", "UNIT_CONVERSION_WRONG", "MIXED_PERCENT_ENCODING"),
                                  ("UNIT_UNKNOWN", "UNIT_CONVERTED", "ERROR_UNIT_ASSUMED", "UNIT_CONVERSION_UNVERIFIED")) if p["type"] != "heatmap" else "n/a",
                     "y_unit": p.get("y_unit"), "x_unit": p.get("x_unit"), "conversions": p.get("unit_conversions") or []},
            "magnitude": {"status": st(("LOG_NONPOSITIVE",), ("PERCENT_MAGNITUDE",)),
                          "data_range": [round(min(vals), 6), round(max(vals), 6)] if vals else None, "scale": p.get("y_scale")},
            "legend": {"status": st(("LEGEND_SERIES_MISMATCH", "LEGEND_COLOR_MISMATCH", "LEGEND_COUNT_MISMATCH"), na=len(names) < 2 and not ents),
                       "series": names, "legend_entries": [e.get("legend_text") for e in ents], "count_match": len(ents) == len(names) or (len(names) < 2 and not ents)},
            "error_bars": {"status": st(("ERROR_TYPE_CONFLICT",), ("ERROR_TYPE_DIFFERS_NOTED", "ERROR_N1"), na=p.get("error") in (None, "none")),
                           "drawn": ERR_NAMES.get(p.get("error"), p.get("error")), "caption_states": cap_err, "caption_scope": cap["scope"]},
            "significance": {"status": "fail" if hc & {"SIG_SOURCE_NOT_FOUND", "SIG_SOURCE_NOT_SIGNIFICANCE"} else ("warn" if om else ("pass" if sig else "n/a")),
                             "drawn": sig, "omitted": om},
            "sample_size": {"status": ("warn" if any(w.get("code") == "N_CAPTION_MISMATCH" and _in_panel(w.get("where"), pid) for w in soft) else "pass") if ns else "n/a",
                            "n": ns, "paper_caption_n": cap["n_values"], "caption_scope": cap["scope"],
                            "missing_values": {f"{s_['name']}|{m.get('category')}": [f"{c.get('cell')}={c.get('raw')}" for c in m.get("excluded_cells") or []]
                                               for s_ in p["series"] for m in s_["marks"] if m.get("excluded_cells")},
                            "in_caption": bool(ns) and all(f"n={n}" in (caption or "").replace(" ", "") for n in set(ns.values()))},
        }
        order = {"fail": 3, "warn": 2, "pass": 1, "n/a": 0}
        item["status"] = max((v["status"] for v in item.values() if isinstance(v, dict) and "status" in v), key=lambda x: order[x])
        if len(names) >= 2 and ents and len(ents) != len(names):
            hard.append({"code": "LEGEND_COUNT_MISMATCH", "where": pid, "detail": f"{len(ents)} legend entries for {len(names)} series {names}"})
            item["legend"]["status"] = item["status"] = "fail"
        out.append(item)
    return out


def write_mark_map_csv(path: Path, mm: Dict[str, Any]) -> None:
    import csv
    cols = ["mark_id", "panel", "role", "series", "category", "value", "lo", "hi", "n", "unit", "unit_factor", "file", "sheet", "cells", "derivation"]
    with path.open("w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(cols)
        for mid, e in mm.items():
            w.writerow([mid, e.get("panel"), e.get("role"), e.get("series"), e.get("category"), e.get("value"), e.get("lo"), e.get("hi"), e.get("n"),
                        e.get("unit"), e.get("unit_factor"), e.get("file"), e.get("sheet"), e.get("src") or "", e.get("derivation")])


def mapping_summary(mm, files_mm) -> Dict[str, Any]:
    cells = {(c.get("file"), c.get("sheet"), c.get("cell")) for e in mm.values() for c in e.get("cells", [])}
    roles: Dict[str, int] = {}
    for e in mm.values():
        roles[e["role"]] = roles.get(e["role"], 0) + 1
    sample = {}
    for mid, e in list(mm.items())[:6]:
        sample[mid] = {k: e.get(k) for k in ("file", "sheet", "row", "column", "cell", "value", "unit", "derivation", "src") if e.get(k) is not None}
    return {"marks": len(mm), "marks_by_role": roles, "cells_bound": len(cells), "sample": sample}


# --------------------------------------------------------------------------- staging, promotion, deadline
def report_path() -> Path:
    """The child writes its report into the staging folder; only the parent writes /app/work/build_report.json."""
    if CHILD and os.environ.get("CHART_STAGE_REPORT"):
        return Path(os.environ["CHART_STAGE_REPORT"])
    return C.paths()["work"] / "build_report.json"


def _finish(final: bool, note: str = "") -> Optional[Dict[str, Any]]:
    """result.json is written by the parent only."""
    if CHILD:
        return None
    return finish.write_result(final=final, note=note)


def new_stage(P) -> Path:
    stage = P["work"] / "staging"
    shutil.rmtree(stage, ignore_errors=True)
    (stage / "out").mkdir(parents=True)
    return stage / "out"


def prev_usable(prev: Dict[str, Any]) -> bool:
    files = ((prev or {}).get("main") or {}).get("files") or {}
    return bool(prev.get("main")) and not prev.get("fatal") and bool(files.get("svg")) and Path(files["svg"]).is_file()


def delivery_check(rep: Dict[str, Any], need=("svg", "pdf", "png")) -> Tuple[bool, str]:
    """Minimal check before staged files may replace /app/output: files exist, are not empty, and open."""
    files = (rep.get("main") or {}).get("files") or {}
    for k in need:
        f = files.get(k)
        if not f or not Path(f).is_file() or Path(f).stat().st_size == 0:
            return False, f"{k} missing or empty in the staged build"
    try:
        if files.get("svg"):
            ET.parse(files["svg"])
    except Exception as e:
        return False, f"staged SVG does not parse: {e}"
    if "pdf" in need and Path(files["pdf"]).read_bytes()[:5] != b"%PDF-":
        return False, "staged PDF has no PDF header"
    if "png" in need and Path(files["png"]).read_bytes()[:8] != b"\x89PNG\r\n\x1a\n":
        return False, "staged PNG has no PNG signature"
    return True, "ok"


def _put_file(src: Path, dst: Path) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    try:
        os.replace(src, dst)
    except OSError:  # different file systems: copy next to the target, then rename (still atomic for readers)
        tmp = dst.with_name(f"_promote_{dst.name}")
        shutil.copy2(src, tmp)
        os.replace(tmp, dst)


def _put_dir(src: Path, dst: Path) -> None:
    old = dst.with_name(f"_old_{dst.name}")
    shutil.rmtree(old, ignore_errors=True)
    if dst.exists():
        os.replace(dst, old)
    try:
        os.replace(src, dst)
    except OSError:
        shutil.copytree(src, dst)
    shutil.rmtree(old, ignore_errors=True)


def promote(stage_out: Path, out: Path, rep: Dict[str, Any], prev: Dict[str, Any]) -> Dict[str, Any]:
    """Move the staged build into /app/output: per-file atomic renames, whole edit/ and source/ folders swapped,
    stale files of the previous build removed afterwards. Paths inside the report and the JSON/CSV/TXT
    side files are rewritten from the staging folder to /app/output (SVG/PDF/PNG bytes are never touched)."""
    out.mkdir(parents=True, exist_ok=True)
    s, o = str(stage_out), str(out)
    for f in stage_out.rglob("*"):
        if f.is_file() and f.suffix.lower() in (".json", ".csv", ".txt") and f.stat().st_size < 50_000_000:
            t = f.read_text(encoding="utf-8", errors="ignore")
            if s in t:
                f.write_text(t.replace(s, o), encoding="utf-8")
    rep = json.loads(json.dumps(rep, ensure_ascii=False).replace(json.dumps(s)[1:-1], json.dumps(o)[1:-1]))
    new_rel = {p.relative_to(stage_out).as_posix() for p in stage_out.rglob("*") if p.is_file()}
    for item in sorted(stage_out.iterdir()):
        if item.is_dir() and item.name in ("edit", "source"):
            _put_dir(item, out / item.name)
        elif item.is_dir():
            for f in sorted(item.rglob("*")):
                if f.is_file():
                    _put_file(f, out / f.relative_to(stage_out))
        else:
            _put_file(item, out / item.name)
    for d in ("edit", "source"):
        if (out / d).is_dir() and not any(r.startswith(d + "/") for r in new_rel):
            shutil.rmtree(out / d, ignore_errors=True)
    for rel in set(prev.get("outputs") or []) - new_rel - {"result.json", "verification.json"}:
        fp = out / rel
        try:
            if fp.is_file() and out.resolve() in fp.resolve().parents:
                fp.unlink()
        except OSError:
            pass
    shutil.rmtree(stage_out.parent, ignore_errors=True)
    return rep


def keep_previous(P, prev: Dict[str, Any], code: str, detail: str, final: bool, t0: float, exit_code: int = 3) -> None:
    """The latest build failed or ran out of time: /app/output keeps the previous build, and result.json says so."""
    usable = prev_usable(prev)
    entry = {"code": code, "detail": str(detail)[:600], "previous_figure_kept": usable, "hint": hint(code)}
    if usable:
        rep = prev
        unc = rep.setdefault("uncertainty", {"material_missing": [], "undeterminable": [], "runtime_failure": []})
        unc["runtime_failure"] = [x for x in unc.get("runtime_failure", []) if not x.get("previous_figure_kept") and
                                  x.get("code") not in ("BUILD_TIMEOUT", "BUILD_CRASH", "DELIVERY_CHECK_FAILED", "BUILD_SKIPPED_BUDGET")] + [entry]
        note = f"the latest build stopped ({code}); /app/output still holds the previous build, which this result describes"
    else:
        rep = {"version": VERSION, "fatal": False, "hard_fails": [entry], "soft_warnings": [], "outputs": [],
               "summary": f"no figure delivered: {code}", "uncertainty": {"material_missing": [], "undeterminable": [], "runtime_failure": [entry]}}
        note = f"build stopped ({code}) before any figure was delivered"
    C.write_json(P["work"] / "build_report.json", rep)
    res = finish.write_result(final=final, note=note)
    C.emit({"ok": False, "step": "build", "error_code": code, "detail": str(detail)[:300], "previous_figure_kept": usable, "status": res["status"],
            "elapsed": round(time.time() - t0, 1), "elapsed_total": C.elapsed_total(), "remaining_s": C.remaining_s(),
            "next": "stop: deliver what result.json describes" if final or C.remaining_s() < 120 else "simplify chart_spec.json and rerun build.py once"})
    sys.exit(exit_code)


def promote_and_finish(P, stage_out: Path, rep: Dict[str, Any], final: bool, t0: float, need, cli: Dict[str, Any]) -> None:
    prev = C.read_json(P["work"] / "build_report.json", {}) or {}
    ok, why = delivery_check(rep, need)
    if not ok and prev_usable(prev):
        keep_previous(P, prev, "DELIVERY_CHECK_FAILED", why, final, t0)
    if not ok and not (rep.get("main") or {}).get("files", {}).get("svg"):
        keep_previous(P, prev, "DELIVERY_CHECK_FAILED", why, final, t0)
    rep = promote(stage_out, P["output"], rep, prev)
    if not ok:
        rep.setdefault("hard_fails", []).append({"code": "DELIVERABLE_MISSING", "detail": why, "hint": hint("DELIVERABLE_MISSING")})
    C.write_json(P["work"] / "build_report.json", rep)
    res = finish.write_result(final=final)
    hard_out = [{"code": h.get("code"), "where": h.get("where") or h.get("path"), "detail": str(h.get("detail"))[:200], "hint": h.get("hint")}
                for h in res["hard_fails"]][:12]
    C.emit({"ok": True, "step": "build", "status": res["status"], "hard_fails": hard_out, **cli,
            "elapsed": round(time.time() - t0, 1), "elapsed_total": C.elapsed_total(), "final": res.get("status_detail", {}).get("final", final),
            "next": "done" if not res["hard_fails"] else ("final: stop here" if final or C.remaining_s() < 120 else
                                                          "repair: fix the listed items in chart_spec.json, rerun build.py (max 2 repairs)")})


def run_staged(P, args: List[str], final: bool, t0: float) -> None:
    """Parent: render + check in a killable child against the shared deadline, then promote or keep the previous build."""
    prev = C.read_json(P["work"] / "build_report.json", {}) or {}
    budget = C.remaining_s() - PROMOTE_RESERVE_S
    if budget < 15:
        keep_previous(P, prev, "BUILD_SKIPPED_BUDGET", f"only {C.remaining_s():.0f} s left before the {C.HARD_DEADLINE_S:.0f} s deadline", True, t0)
    stage_out = new_stage(P)
    stage_rep = stage_out.parent / "build_report.json"
    env = dict(os.environ, CHART_OUTPUT_DIR=str(stage_out), CHART_STAGE_REPORT=str(stage_rep), PYTHONDONTWRITEBYTECODE="1")
    cmd = [sys.executable, "-B", str(Path(__file__).resolve()), "--stage-child"] + [a for a in args if a != "--stage-child"]
    code, so, se = C.run_group(cmd, timeout=budget, env=env)
    child = {}
    for line in reversed((so or "").strip().splitlines()):
        try:
            child = json.loads(line)
            break
        except json.JSONDecodeError:
            continue
    rep = C.read_json(stage_rep, {}) or {}
    if code is None:
        keep_previous(P, prev, "BUILD_TIMEOUT", f"render/check process group killed after {budget:.0f} s "
                      f"(deadline {C.HARD_DEADLINE_S:.0f} s after prepare.py started)", final, t0)
    if code == 2 and child.get("error_code"):  # the spec failed while rendering: same handling as a rejected spec
        errs = child.get("all_errors") or [{"code": child["error_code"], "path": child.get("path"), "hint": child.get("hint")}]
        kept = prev_usable(prev)
        if kept:
            C.write_json(P["work"] / "last_spec_errors.json", {"errors": errs})
            finish.write_result(final=final, note="the latest chart_spec.json was rejected while rendering (see work/last_spec_errors.json); "
                                                  "result.json still describes the previous build")
        else:
            _write_failed_report(P, errs, None, rep.get("edit"))
            finish.write_result(final=final, note="spec errors - nothing rendered")
        C.emit({**child, "previous_figure_kept": kept, "elapsed": round(time.time() - t0, 1), "elapsed_total": C.elapsed_total()})
        sys.exit(2)
    if code != 0 or not rep.get("main"):
        tail = (child.get("hint") or child.get("detail") or "") or (se or so or "")[-500:]
        keep_previous(P, prev, "BUILD_CRASH", f"exit {code}: {tail}", final, t0)
    promote_and_finish(P, stage_out, rep, final, t0, ("svg", "pdf", "png"),
                       {k: child.get(k) for k in ("soft_warnings", "outputs", "marks", "reverse_read", "rerun_identical") if k in child})


def mupdf_export_cli(argv: List[str]) -> None:
    """Child process for the MuPDF export of an edited SVG (killed on timeout by the caller)."""
    svg, pdf, png, dpi = Path(argv[0]), Path(argv[1]), Path(argv[2]), int(argv[3])
    if C.fault("mupdf_hang"):
        time.sleep(3600)
    if C.fault("mupdf_fail"):
        raise RuntimeError("injected MuPDF export failure")
    C.emit({"ok": True, **L.svg_export_with_mupdf(svg, pdf, png, dpi)})


def export_edited(svg: Path, dpi: int) -> Dict[str, Any]:
    budget = min(120.0, C.remaining_s() - PROMOTE_RESERVE_S - 5)
    if budget < 5:
        raise RuntimeError(f"skipped: {C.remaining_s():.0f} s left before the deadline")
    code, so, se = C.run_group([sys.executable, "-B", str(Path(__file__).resolve()), "--mupdf-export", str(svg), str(svg.with_suffix(".pdf")),
                                str(svg.with_suffix(".png")), str(dpi)], timeout=budget, new_group=not CHILD)
    if code is None:
        raise TimeoutError(f"MuPDF export killed after {budget:.0f} s")
    line = (so or "").strip().splitlines()[-1:] or [""]
    try:
        res = json.loads(line[0])
    except json.JSONDecodeError:
        res = {}
    if code != 0 or not res.get("ok"):
        raise RuntimeError((se or so or "export failed")[-300:])
    res.pop("ok", None)
    return res


def main() -> None:
    t0 = time.time()
    args = sys.argv[1:]
    if "--mupdf-export" in args:
        mupdf_export_cli(args[args.index("--mupdf-export") + 1:])
        return
    P = C.paths()
    st = C.load_state()
    if not st.get("t0") or not (P["work"] / "brief.json").exists():
        C.fail("NOT_PREPARED", "run prepare.py first", path=str(P["work"] / "brief.json"))
    if not CHILD:
        st["build_runs"] = st.get("build_runs", 0) + 1
        C.save_state(st)
    final = "--final" in args or bool(st.get("final")) or C.elapsed_total() > C.SOFT_DEADLINE_S
    spec_path = Path(args[args.index("--spec") + 1]) if "--spec" in args else P["work"] / "chart_spec.json"
    brief = C.read_json(P["work"] / "brief.json", {})
    if not spec_path.exists():
        C.fail("SPEC_MISSING", "write the chart spec first (see SKILL.md example)", path=str(spec_path))
    try:
        spec = json.loads(spec_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as e:
        _finish(final, f"chart_spec.json invalid JSON: {e}")
        C.fail("SPEC_JSON", f"invalid JSON: {e.msg} (line {e.lineno} col {e.colno})", path=str(spec_path))
    if spec_path != P["work"] / "chart_spec.json" and not CHILD:
        C.write_json(P["work"] / "chart_spec.json", spec)
    smap = sheet_map_from_brief(brief)
    ws = L.workspace_from_map(smap, Path("/"))
    corpus = C.read_json(P["work"] / "corpus.json", []) or []
    names = out_names(st, spec, brief)
    edit = spec.get("edit") if isinstance(spec.get("edit"), dict) else None
    base_spec = {k: v for k, v in spec.items() if k not in ("edit", "contract_values")}
    target_spec = base_spec
    edit_info: Dict[str, Any] = {}
    changes: List[Dict[str, Any]] = []
    hard_extra: List[Dict[str, Any]] = []
    if edit:
        base = edit.get("base")
        bpath = None
        if base and base != "spec":
            cand = [Path(base), P["input"] / base, P["input"] / Path(base).name]
            bpath = next((c for c in cand if c.is_file()), None)
            if bpath is None:
                hard_extra.append({"code": "EDIT_BASE_NOT_FOUND", "where": "edit.base", "detail": str(base)})
        mode = edit.get("mode") or ("inplace" if bpath is not None and bpath.suffix.lower() == ".svg" else "rebuild")
        edit_info = {"mode": mode, "instructions": edit.get("instructions"), "ops": edit.get("ops") or [], "original": str(bpath) if bpath else None}
        if mode == "rebuild" and edit.get("ops"):
            target_spec, log, errs = L.apply_spec_ops(base_spec, edit["ops"])
            edit_info["spec_changes"] = log
            hard_extra += [{**e, "hint": hint(e["code"])} for e in errs]
            changes += [{"what": l["what"], "before": l["before"], "after": l["after"], "reason": f"edit op {l['op']}: {edit.get('instructions', '')[:120]}", "by": "edit"} for l in log]
        if bpath is not None and bpath.suffix.lower() in (".png", ".jpg", ".jpeg", ".tif", ".tiff", ".pdf"):
            edit_info["raster_original"] = True
    if edit_info.get("mode") == "inplace" and edit_info.get("original") and not target_spec.get("panels") and not CHILD:
        # a style/text edit of a supplied SVG needs no matplotlib: MuPDF exports it in a killable subprocess
        inplace_only(P, spec, brief, edit_info, new_stage(P), names, final, t0, hard_extra)
        return
    dep = C.plotting_ready()
    if dep:
        alt = C.python_with_matplotlib()
        C.fail("DEPENDENCY_MISSING", f"{dep} in {sys.executable}; " + (f"rerun the same command with {alt} instead of python3" if alt and alt != sys.executable
                                                                       else "install it: python3 -m pip install --user matplotlib numpy"), path=sys.executable)
    style, style_notes = L.resolve_style((target_spec.get("figure") or {}).get("style"), (target_spec.get("figure") or {}).get("style_overrides"))
    sig_omitted = screen_significance(target_spec, brief)
    changes += [{"what": f"panel {o['where']} significance mark", "before": "requested", "after": "not drawn", "reason": o["detail"], "by": "script"}
                for o in sig_omitted]
    # validate the new spec before anything is rendered: a rejected repair keeps the previous figure
    if not CHILD:
        prev = C.read_json(P["work"] / "build_report.json", {}) or {}
        try:
            L.build_plan(json.loads(json.dumps(target_spec)), ws, style)
        except (L.SpecError, L.SpecErrors) as e:
            es = e.errors if isinstance(e, L.SpecErrors) else [e]
            errs = [{"code": x.code, "path": x.path, "hint": x.hint} for x in es]
            kept = prev_usable(prev)
            if kept:
                C.write_json(P["work"] / "last_spec_errors.json", {"errors": errs, "spec": spec})
                finish.write_result(final=final, note="the latest chart_spec.json was rejected (see work/last_spec_errors.json); "
                                                      "result.json still describes the previous build")
            else:
                _write_failed_report(P, errs, spec, edit_info)
                finish.write_result(final=final, note="spec errors - nothing rendered")
            C.emit({"ok": False, "error_code": errs[0]["code"], "path": errs[0]["path"], "hint": errs[0]["hint"], "all_errors": errs[:10],
                    "previous_figure_kept": kept, "elapsed": round(time.time() - t0, 1), "elapsed_total": C.elapsed_total(),
                    "next": "fix chart_spec.json at the given paths, rerun build.py"})
            sys.exit(2)
        run_staged(P, args, final, t0)
        return
    # ------------------------------------------------------------------ child: render + checks into the staging folder
    out = P["output"]
    if C.fault("render_hang"):
        time.sleep(3600)
    if C.fault("render_crash"):
        raise RuntimeError("injected render crash")
    try:
        main_b = build_and_check(target_spec, ws, style, smap, out / names["stem"], brief, corpus, names, False, out)
    except (L.SpecError, L.SpecErrors) as e:
        es = e.errors if isinstance(e, L.SpecErrors) else [e]
        errs = [{"code": x.code, "path": x.path, "hint": x.hint} for x in es]
        _write_failed_report(P, errs, spec, edit_info)
        C.emit({"ok": False, "error_code": errs[0]["code"], "path": errs[0]["path"], "hint": errs[0]["hint"], "all_errors": errs[:10],
                "elapsed": round(time.time() - t0, 1), "elapsed_total": C.elapsed_total(), "next": "fix chart_spec.json at the given paths, rerun build.py"})
        sys.exit(2)
    r = main_b["r"]
    pkg = write_source_package(out, target_spec, style, smap, names)
    if C.remaining_s() < 150:
        rr = {"ok": None, "detail": f"skipped: {C.remaining_s():.0f} s left before the deadline; run source/make_figure.py later to confirm"}
        main_b["soft"].append({"code": "RERUN_SKIPPED_BUDGET", "detail": rr["detail"]})
    else:
        rr = rerun_hash(out, names, Path(main_b["files"]["svg"]))
        if rr.get("ok") is None:
            main_b["soft"].append({"code": "RERUN_SKIPPED_BUDGET", "detail": rr.get("detail")})
    main_b["chk"]["rerun"] = rr
    if rr.get("ok") is False:
        main_b["soft"].append({"code": "RERUN_HASH_DIFFERS", "detail": rr.get("detail") or "rerun SVG hash differs"})
    mm = r["mark_map"]
    C.write_json(out / "mark_map.json", mm)
    C.write_json(out / "data_to_marks.json", L.data_to_marks(mm))
    write_mark_map_csv(out / "mark_map.csv", mm)
    hard = main_b["hard"] + hard_extra
    soft = main_b["soft"] + [{"code": "STYLE_NOTE", "detail": n} for n in style_notes]
    changes = r["changes"] + changes
    main_files = dict(main_b["files"])
    extra_files = []
    for k, rels in (names.get("extra") or {}).items():
        for rel in rels:
            (out / rel).parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(main_files[k], out / rel)
            extra_files.append(rel)
    # ------------------------------------------------------------ edit: before figure / in-place
    if edit_info.get("mode") == "rebuild" and edit_info.get("ops"):
        if C.remaining_s() < 100:
            soft.append({"code": "EDIT_BEFORE_SKIPPED_BUDGET", "detail": f"{C.remaining_s():.0f} s left: the before-edit figure and its diff were not "
                         "rendered; the edited figure was checked against the source like any build"})
        else:
            bstyle, _ = L.resolve_style((base_spec.get("figure") or {}).get("style"), (base_spec.get("figure") or {}).get("style_overrides"))
            try:
                before = L.render_pipeline(base_spec, ws, bstyle, out / "edit" / f"{names['stem']}_before", VERSION)
                edit_info["before_files"] = before["reg"]["files"]
                edit_info["diff"] = edit_diff(before, r)
                C.write_json(out / "edit" / "edit_diff.json", edit_info["diff"])
                dd = edit_info["diff"]
                if dd["data_changed"] or dd["marks_only_before"] or dd["marks_only_after"]:
                    hard.append({"code": "EDIT_CHANGED_DATA", "hint": hint("EDIT_CHANGED_DATA"),
                                 "detail": dd["data_changed"][:5] or {"marks_only_before": dd["mark_ids_only_before"][:8], "marks_only_after": dd["mark_ids_only_after"][:8]}})
            except (L.SpecError, L.SpecErrors) as e:
                hard.append({"code": "EDIT_BASE_SPEC_INVALID", "detail": str(e)[:300]})
    elif edit_info.get("mode") == "inplace" and edit_info.get("original"):
        do_inplace(edit_info, out, names, r["dpi"], hard, soft, changes)

    caption = make_caption(r["plan"], target_spec, mm)
    (out / f"{names['stem']}_caption.txt").write_text(caption + "\n", encoding="utf-8")
    soft += sig_omitted
    checklist = annotation_checklist(r["plan"], hard, soft, main_b["chk"]["legend"], caption, brief, sig_omitted)
    sources = []
    used_files = {c.get("file") for e in mm.values() for c in e.get("cells", [])}
    for i in brief.get("inventory", []):
        nm = C.rel_input(Path(i["path"]))
        role = "source data" if nm in used_files else ("paper" if i["kind"] == "pdf" else ("base figure" if edit_info.get("original") == i["path"] else "input (not used for marks)"))
        ent = {"file": i["path"], "kind": i["kind"], "sha256": i["sha256"], "bytes": i["bytes"], "role": role}
        if role == "source data":
            ent["sheets"] = sorted({c.get("sheet") or "-" for e in mm.values() for c in e.get("cells", []) if c.get("file") == nm})
            ent["cells_used"] = len({c.get("cell") + str(c.get("sheet")) for e in mm.values() for c in e.get("cells", []) if c.get("file") == nm})
        if i["kind"] == "pdf":
            d = next((d for d in brief.get("pdfs", []) if d["path"] == i["path"]), {})
            ent["caption_pages"] = [c["page"] for c in d.get("captions", [])]
            ent["caption_used"] = (d.get("captions") or [{}])[0].get("text", "")[:300]
        sources.append(ent)
    uncertainty = {"material_missing": [], "undeterminable": [], "runtime_failure": []}
    for w in soft:
        c = w.get("code", "")
        if c in ("MISSING_VALUES_EXCLUDED", "UNIT_UNKNOWN", "PDF_FONTS_UNCHECKED", "ERROR_N1", "ERROR_VALUE_MISSING"):
            uncertainty["material_missing"].append(w)
        elif c in ("RERUN_HASH_DIFFERS", "EDITED_ORIGINAL_EXPORT_FAILED", "RERUN_SKIPPED_BUDGET", "PDF_TEXT_UNCHECKED", "PDF_VECTOR_UNCHECKED",
                   "EDIT_BEFORE_SKIPPED_BUDGET"):
            uncertainty["runtime_failure"].append(w)
        elif c not in ("STYLE_NOTE", "FONT_SUBSTITUTED"):
            uncertainty["undeterminable"].append(w)
    uncertainty["runtime_failure"] += [h for h in hard if h.get("code") == "EDITED_ORIGINAL_EXPORT_FAILED"]
    if not brief.get("pdfs"):
        uncertainty["material_missing"].append({"code": "NO_PAPER_PDF", "detail": "no PDF supplied; error-bar meaning and n could not be checked against a caption"})
    for d in brief.get("pdfs") or []:
        if d.get("error") == "PDF_ENCRYPTED":
            uncertainty["material_missing"].append({"code": "PDF_ENCRYPTED", "detail": f"{Path(d['path']).name}: encrypted, its text and captions could not be read"})
        elif d.get("warning"):
            uncertainty["material_missing"].append({"code": "PDF_LITTLE_TEXT", "detail": f"{Path(d['path']).name}: {d['pages']} pages with almost no "
                                                    "extractable text (scanned?); captions were not checked"})
    for t in brief.get("tables") or []:
        if t.get("error"):
            uncertainty["material_missing"].append({"code": str(t["error"]).split(":")[0][:40], "detail": f"{Path(str(t.get('file'))).name}: {str(t['error'])[:200]}"})
    rasters = [Path(f["path"]).name for f in (brief.get("existing_figures") or []) if f.get("kind") in ("png", "jpg", "jpeg", "tif", "tiff", "bmp", "gif")]
    editable = [f for f in (brief.get("existing_figures") or []) if f.get("kind") in ("svg", "py", "pptx")]
    if edit_info.get("raster_original") or (rasters and not editable):
        uncertainty["material_missing"].append({"code": "RASTER_ONLY_ORIGINAL", "detail": f"original figure {rasters or [Path(edit_info.get('original') or '').name]} is raster/PDF only: "
                                                "rebuilt from the source data with an editable SVG; its layers cannot be recovered and its pixels were not measured"})
        if edit_info.get("raster_original") and edit_info.get("original"):
            (out / "edit").mkdir(parents=True, exist_ok=True)
            shutil.copy2(edit_info["original"], out / "edit" / f"original_{Path(edit_info['original']).name}")
    if edit_info.get("mode") == "inplace" and edit_info.get("inplace", {}).get("data_src_attributes_kept", 0) == 0:
        uncertainty["undeterminable"].append({"code": "ORIGINAL_NOT_BOUND", "detail": "original SVG carries no source attributes; the source binding is proven on the rebuilt SVG (same data, same spec)"})
    for h in hard:
        h.setdefault("hint", hint(h.get("code", "")))
    exp = main_b["chk"]["export"]
    report = {
        "version": VERSION, "fatal": False, "hard_fails": hard, "soft_warnings": soft,
        "outputs": sorted({_relout(v, out) for v in main_files.values()} | set(extra_files) |
                          {f"{names['stem']}_caption.txt", "mark_map.json", "data_to_marks.json", "mark_map.csv", "verification.json"}),
        "summary": f"{len(r['plan']['panels'])}-panel figure '{names['stem']}' ({', '.join(p['type'] for p in r['plan']['panels'])}); "
                   f"{len(mm)} SVG marks bound to {mapping_summary(mm, None)['cells_bound']} source cells; "
                   f"reverse-read {main_b['chk']['svg']['passed']}/{main_b['chk']['svg']['checked']} ok; style {style['_name']}; "
                   f"{exp['png'].get('width_px')}x{exp['png'].get('height_px')} px @ {r['dpi']} dpi; rerun identical={rr.get('ok')}",
        "main": {"files": {**main_files, "mark_map": str(out / "mark_map.json"), "data_to_marks": str(out / "data_to_marks.json"),
                           "spec": str(out / "source" / "chart_spec.json"), "make_figure": pkg["make_figure"], "caption": str(out / f"{names['stem']}_caption.txt")},
                 "export": {"svg": {**exp["svg"], "marks_tagged": f"{r['tag']['tagged']}/{r['tag']['expected']}"}, "pdf": {k: v for k, v in exp["pdf"].items()},
                            "png": exp["png"], "pdf_png_mean_abs_diff": exp.get("pdf_png_mean_abs_diff")},
                 "mapping": mapping_summary(mm, None), "caption": caption,
                 "checks": {"svg_reverse_read": {k: v for k, v in main_b["chk"]["svg"].items() if k != "rows_sample"} | {"sample": main_b["chk"]["svg"]["rows_sample"][:6]},
                            "source_reread": main_b["chk"]["reread"], "legend": main_b["chk"]["legend"], "entities": main_b["chk"]["entities"],
                            "layout": main_b["chk"]["layout"], "colorblind": main_b["chk"]["cvd"], "rerun": rr,
                            "annotation": main_b["chk"]["annot_hard"] + main_b["chk"]["annot_soft"]},
                 "checkpoints": checkpoints(main_b["chk"]), "annotation_checklist": checklist,
                 "style": {"preset": style["_name"], "label": style.get("label"), "size_mm": r["reg"]["size_mm"], "font_stack": r["reg"]["font_stack"],
                           "font_size_pt": r["reg"]["font_size_pt"], "dpi": r["dpi"], "palette": style.get("palette"), "file": "resources/journal_styles.json"},
                 "entities": {"series": sorted({s["name"] for p in r["plan"]["panels"] for s in p["series"]}),
                              "categories": sorted({c for p in r["plan"]["panels"] for c in p.get("categories", [])}),
                              "panels": [{"panel": p["id"], "type": p["type"], "series": [s["name"] for s in p["series"]], "categories": p.get("categories", []),
                                          "y": p.get("y_label"), "x": p.get("x_label")} for p in r["plan"]["panels"]],
                              "verified_in_sources": main_b["chk"]["entities"]["verified_tokens"]}},
        "sources": sources, "changes": changes, "uncertainty": uncertainty,
        "versions": {"skill": VERSION, **{k: v for k, v in (brief.get("environment") or {}).items()}, "spec_sha256": r["provenance"]["spec_sha256"],
                     "sources_sha256": r["provenance"]["sources_sha256"]},
        "reproduce": {"command": "cd /app/output/source && python3 make_figure.py /tmp/rerun", "package": "source/ (chart_spec.json, sheet_map.json, style.json, data/, lib/)",
                      "rerun_identical_svg": rr.get("ok"), "export_parameters": {"dpi": r["dpi"], "size_mm": r["reg"]["size_mm"], "svg.fonttype": "none", "pdf.fonttype": 42,
                                                                               "transparent": r["transparent"]}},
        "edit": edit_info or None,
    }
    C.write_json(report_path(), report)
    C.emit({"ok": True, "step": "stage", "soft_warnings": [w.get("code") for w in soft][:15], "outputs": {k: names[k] for k in main_files},
            "marks": len(mm), "reverse_read": f"{main_b['chk']['svg']['passed']}/{main_b['chk']['svg']['checked']}", "rerun_identical": rr.get("ok")})


def do_inplace(edit_info, out: Path, names, dpi: int, hard, soft, changes) -> Dict[str, Any]:
    """Apply the edit ops to the supplied SVG itself (geometry untouched), export it, record every change."""
    orig = Path(edit_info["original"])
    (out / "edit").mkdir(parents=True, exist_ok=True)
    shutil.copy2(orig, out / "edit" / f"original_{orig.name}")
    ed_svg = out / "edit" / f"{names['stem']}_edited_original.svg"
    res = L.svg_inplace_edit(orig, ed_svg, edit_info["ops"])
    res["original_sha256"] = C.sha256_file(orig)
    res["edited_svg"] = str(ed_svg)
    try:
        res["exports"] = export_edited(ed_svg, dpi)  # MuPDF in a subprocess with a hard timeout
        res["exports"]["pdf_fonts"] = L.pdf_fonts(ed_svg.with_suffix(".pdf"))
        res["exports"].update({"svg": str(ed_svg), "pdf": str(ed_svg.with_suffix(".pdf")), "png": str(ed_svg.with_suffix(".png"))})
        if res["exports"].get("export_font_map"):
            soft.append({"code": "EDITED_ORIGINAL_FONT_MAPPED", "detail": "PDF/PNG of the edited original use MuPDF built-in faces "
                         f"{sorted(set(res['exports']['export_font_map'].values()))} for the SVG font lists (metric-compatible); "
                         "the edited SVG keeps the original font names"})
        not_emb = [f["name"] for f in res["exports"]["pdf_fonts"] if not f.get("embedded")]
        if not_emb:
            hard.append({"code": "EXPORT_FONT_NOT_EMBEDDED", "where": "edited original PDF", "detail": not_emb})
    except Exception as e:
        # the edited original is the deliverable: without its PDF/PNG the task is not complete, and the rebuilt
        # figure is never shown in its place
        res["exports"] = {"error": f"{type(e).__name__}: {e}"}
        hard.append({"code": "EDITED_ORIGINAL_EXPORT_FAILED", "where": "edited original", "detail": res["exports"]["error"],
                     "hint": hint("EDITED_ORIGINAL_EXPORT_FAILED")})
    raw = ed_svg.read_text(encoding="utf-8", errors="ignore")
    res["data_src_attributes_kept"] = raw.count("data-src=")
    res["text_elements"] = raw.count("<text")
    edit_info["inplace"] = res
    C.write_json(out / "edit" / "edit_diff.json", res)
    hard += [{**e, "hint": hint(e["code"])} for e in res["errors"]]
    if not res["geometry_preserved"]:
        hard.append({"code": "EDIT_CHANGED_DATA", "detail": {k: res[k] for k in ("geometry_changed", "visibility_changed", "geometry_removed_unrequested",
                                                                                "geometry_added", "tick_labels_changed", "viewbox_changed",
                                                                                "data_marks_before", "data_marks_after") if res.get(k)},
                     "hint": "in-place edits may change text, colour and fonts only; to move, hide, rescale or drop marks rebuild from the source data"})
    changes += [{"what": f"{c['element']} {c['attr']}", "before": c["before"], "after": c["after"], "reason": f"in-place edit op {c['op']}", "by": "edit"}
                for c in res["changes"][:80]]
    return res


def inplace_only(P, spec, brief, edit_info, out: Path, names, final: bool, t0: float, hard_extra) -> None:
    """Style/text edit of a supplied SVG when no source data panels are given: the edited file is the deliverable.
    Built in the staging folder; if its PDF/PNG export fails the edited SVG is still delivered and the result is incomplete."""
    hard: List[Dict[str, Any]] = list(hard_extra)
    soft: List[Dict[str, Any]] = []
    changes: List[Dict[str, Any]] = []
    dpi = int((spec.get("figure") or {}).get("dpi") or 300)
    res = do_inplace(edit_info, out, names, dpi, hard, soft, changes)
    ex = res.get("exports") or {}
    files = {}
    for k, f in (("svg", res.get("edited_svg")), ("pdf", ex.get("pdf")), ("png", ex.get("png"))):
        if f and Path(f).exists():
            (out / names[k]).parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(f, out / names[k])
            files[k] = str(out / names[k])
            for rel in (names.get("extra") or {}).get(k, []):
                (out / rel).parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(f, out / rel)
    pi = L.png_info(Path(files["png"])) if files.get("png") else {}
    if res.get("text_elements", 0) == 0:
        hard.append({"code": "SVG_TEXT_OUTLINED", "detail": "the edited SVG has no <text> elements"})
    unc = {"material_missing": [], "runtime_failure": [h for h in hard if h["code"] == "EDITED_ORIGINAL_EXPORT_FAILED"],
           "undeterminable": [{"code": "ORIGINAL_NOT_BOUND", "detail": "no source-data panels were given: the marks of the supplied SVG were kept "
                               "unchanged (geometry check) but their values were not verified against data"}] + soft}
    report = {
        "version": VERSION, "fatal": False, "hard_fails": hard, "soft_warnings": soft,
        "outputs": sorted({_relout(v, out) for v in files.values()} | {r for k in files for r in (names.get("extra") or {}).get(k, [])}
                          | {"verification.json"} | {f"edit/{p.name}" for p in (out / "edit").glob("*") if p.is_file()}),
        "summary": f"in-place edit of {Path(edit_info['original']).name}: {len(res['changes'])} changes, geometry preserved={res['geometry_preserved']}",
        "main": {"files": files, "export": {"svg": {"text_elements": res.get("text_elements")},
                                            "pdf": {"fonts": ex.get("pdf_fonts"), "font_map": ex.get("export_font_map")}, "png": pi},
                 "mapping": {"marks": 0, "cells_bound": 0, "note": "no source data referenced"}, "caption": None,
                 "checks": {"inplace_geometry": {k: res.get(k) for k in ("geometry_elements", "geometry_preserved", "geometry_changed", "visibility_changed",
                                                                         "geometry_removed_unrequested", "geometry_added", "tick_labels_changed",
                                                                         "viewbox_changed", "data_marks_before", "data_marks_after")},
                            "edit_ops": {"applied": len(res["changes"]), "errors": res["errors"]},
                            "pdf_fonts": ex.get("pdf_fonts"), "png": pi, "svg_text_elements": res.get("text_elements")},
                 "checkpoints": {"data_encoding": {"status": "n/a", "evidence": "no source data panels in the spec; geometry kept identical to the original"},
                                 "editable_source": {"status": "pass" if res.get("text_elements") else "fail",
                                                     "evidence": {"svg_text_elements": res.get("text_elements"), "geometry_preserved": res["geometry_preserved"]}},
                                 "export_format": {"status": "pass" if files.get("pdf") and files.get("png") else "fail",
                                                   "evidence": {"pdf_fonts": ex.get("pdf_fonts"), "png": pi}}},
                 "annotation_checklist": []},
        "sources": [{"file": i["path"], "kind": i["kind"], "sha256": i["sha256"], "role": "base figure" if i["path"] == edit_info.get("original") else "input"}
                    for i in brief.get("inventory", [])],
        "changes": changes, "uncertainty": unc, "versions": {"skill": VERSION, **(brief.get("environment") or {})},
        "reproduce": {"command": "re-apply edit.ops from source/chart_spec.json to the original with build.py", "original_sha256": res.get("original_sha256")},
        "edit": edit_info,
    }
    (out / "source").mkdir(parents=True, exist_ok=True)
    C.write_json(out / "source" / "chart_spec.json", spec)
    promote_and_finish(P, out, report, final, t0, ("svg",), {"mode": "inplace-only", "outputs": {k: names[k] for k in files},
                                                            "geometry_preserved": res["geometry_preserved"], "changes": len(res["changes"])})


def edit_diff(before, after) -> Dict[str, Any]:
    def key(e):
        return (e["panel"], e["role"], e.get("src"), e.get("cell"))

    bm = {key(e): (mid, e) for mid, e in before["mark_map"].items() if e.get("src")}
    am = {key(e): (mid, e) for mid, e in after["mark_map"].items() if e.get("src")}
    fb = {p["id"]: p.get("factor", 1.0) for p in before["plan"]["panels"]}
    fa = {p["id"]: p.get("factor", 1.0) for p in after["plan"]["panels"]}
    changed, same = [], 0
    for k, (mid_b, eb) in bm.items():
        if k not in am:
            continue
        mid_a, ea = am[k]
        ratio = float(ea.get("unit_factor", 1.0)) / float(eb.get("unit_factor", 1.0))
        for fld in ("value", "lo", "hi"):
            if eb.get(fld) is not None:
                exp = eb[fld] * ratio
                if abs(ea.get(fld, float("nan")) - exp) > 1e-9 * max(1.0, abs(exp)):
                    changed.append({"before_id": mid_b, "after_id": mid_a, "field": fld, "before": eb[fld], "after": ea.get(fld), "expected": exp})
        same += 1
    tb = sorted(t["text"] for t in L.read_svg(Path(before["reg"]["files"]["svg"]))["texts"])
    ta = sorted(t["text"] for t in L.read_svg(Path(after["reg"]["files"]["svg"]))["texts"])
    from collections import Counter

    cb, ca = Counter(tb), Counter(ta)
    only_b = sorted(bm[k][0] for k in set(bm) - set(am))
    only_a = sorted(am[k][0] for k in set(am) - set(bm))
    return {"baseline": "the 'before' figure is re-rendered from the pre-edit spec on the same source cells; it is not a pixel comparison with the supplied original",
            "marks_matched_by_source_cells": same, "marks_only_before": len(only_b), "marks_only_after": len(only_a),
            "mark_ids_only_before": only_b[:40], "mark_ids_only_after": only_a[:40],
            "data_changed": changed, "unit_factor_applied": {k: fa[k] / fb.get(k, 1.0) for k in fa if fa[k] != fb.get(k, 1.0)},
            "text_removed": sorted((cb - ca).elements())[:60], "text_added": sorted((ca - cb).elements())[:60],
            "style_before": {"size_mm": before["reg"]["size_mm"], "fonts": before["reg"]["font_stack"], "font_pt": before["reg"]["font_size_pt"],
                             "colors": {s["name"]: s["color"] for p in before["plan"]["panels"] for s in p["series"]}},
            "style_after": {"size_mm": after["reg"]["size_mm"], "fonts": after["reg"]["font_stack"], "font_pt": after["reg"]["font_size_pt"],
                            "colors": {s["name"]: s["color"] for p in after["plan"]["panels"] for s in p["series"]}},
            "meaning_preserved": not changed and not only_b and not only_a}


def _write_failed_report(P, errs, spec, edit_info):
    prev = C.read_json(P["work"] / "build_report.json", {}) or {}
    rep = prev if prev.get("main") and not CHILD else {}
    rep.update({"version": VERSION, "fatal": False, "hard_fails": [{"code": e["code"], "where": e["path"], "detail": e["hint"], "hint": e["hint"]} for e in errs],
                "summary": "spec could not be resolved against the source data; see hard_fails", "edit": edit_info or None})
    rep.setdefault("uncertainty", {"material_missing": [], "undeterminable": [], "runtime_failure": []})
    C.write_json(report_path(), rep)


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as e:
        import traceback

        tb = traceback.format_exc().splitlines()[-6:]
        if CHILD:  # the parent reports the crash and keeps the previous outputs
            sys.stderr.write("\n".join(tb) + "\n")
            C.fail("BUILD_CRASH", f"{type(e).__name__}: {e}", path=" | ".join(tb[-3:])[:300], exit_code=3)
        try:
            P = C.paths()
            rep = C.read_json(P["work"] / "build_report.json", {}) or {}
            rep.setdefault("uncertainty", {"material_missing": [], "undeterminable": [], "runtime_failure": []})
            rep["uncertainty"].setdefault("runtime_failure", []).append({"code": "BUILD_CRASH", "detail": f"{type(e).__name__}: {e}"})
            rep.setdefault("hard_fails", []).append({"code": "BUILD_CRASH", "detail": f"{type(e).__name__}: {e}"})
            C.write_json(P["work"] / "build_report.json", rep)
            finish.write_result(final=False, note="build.py crashed")
        except Exception:
            pass
        C.fail("BUILD_CRASH", f"{type(e).__name__}: {e}", path=" | ".join(tb[-3:])[:300], exit_code=3)
