#!/usr/bin/env python3
"""Step 3 (also called automatically by prepare.py and build.py): assemble
/app/output/result.json from the latest build report, put every output_contract key at
the root with real content, and decide the status from hard failures only.

Usage: python3 finish.py [--final]     --final: freeze the current state as the answer
"""
from __future__ import annotations

import json
import re
import sys
import time
from pathlib import Path
from typing import Any, Dict, List, Optional

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.dont_write_bytecode = True
import common as C  # noqa: E402

# key/description words -> payload builder; first matching rule wins (most specific first)
RULES = [
    ("case_id", r"^case_?id$|^id$"),
    ("status", r"^(status|state|run_status|case_status)$|状态"),
    ("record", r"(source|来源|provenance).*(change|修改|record|记录|log)|(change|修改).*(source|来源)"),
    ("deliverables", r"^(figure|figures|chart|charts|plot|plots|outputs?|deliverables?|result_files?|files)$|^图$|图表|图稿|交付物|产出"),
    ("legend", r"^legend|^chart_legend|图例"),
    ("checkpoints", r"checkpoint|six|六类|检查点"),
    ("mapping", r"mapping|mark|trace|lineage|provenance|data_map|element|binding|映射|图元|溯源|对应"),
    ("editable", r"editable|source_file|svg|layer|vector|可编辑|源文件|分层|矢量"),
    ("checks", r"check|valid|verif|qa\b|audit|inspect|lint|检查|校验|核对|核验|质检"),
    ("diff", r"diff|before_after|前后|差异"),
    ("changes", r"change|modif|\bedit(?!able)|_edit|revision|diff|history|log|修改|变更|编辑|改动|记录"),
    ("uncertainty", r"uncertain|limitation|caveat|risk|issue|warning|missing|open_question|question|不确定|限制|风险|缺失|问题"),
    ("exports", r"export|pdf|png|raster|output_file|artifact|deliverable|figure_file|file|导出|图稿|产物|交付"),
    ("sources", r"source|evidence|material|reference|citation|input|data_version|来源|证据|材料|引用|数据版本"),
    ("versions", r"version|env|software|版本|环境"),
    ("style", r"style|journal|template|preset|format_spec|样式|期刊|模板|规范"),
    ("caption", r"caption|legend_text|figure_legend|图注|图题"),
    ("entities", r"entit|relation|gene|protein|species|compound|实体|关系"),
    ("reproduce", r"script|code|reproduc|command|rerun|steps|脚本|复现|步骤|代码"),
    ("confirmation", r"confirm|manual|human|review|人工|确认|复核"),
    ("summary", r"summary|main_result|answer|result|conclusion|description|note|remark|comment|摘要|结果|说明|结论|备注"),
    ("data", r"data|dataset|table|数据|表"),
]


def classify(key: str, desc: str = "") -> Optional[str]:
    k = key.lower()
    for name, pat in RULES:
        if re.search(pat, k, re.I):
            return name
    d = (desc or "").lower()
    for name, pat in RULES:
        if name in ("case_id", "status"):
            continue
        if d and re.search(pat, d, re.I):
            return name
    return None


def _rel(p: Optional[str], out: Path) -> Optional[str]:
    if not p:
        return None
    try:
        return str(Path(p).resolve().relative_to(out.resolve()))
    except Exception:
        return str(p)


def payloads(rep: Dict[str, Any], st: Dict[str, Any], status: str, out: Path) -> Dict[str, Any]:
    main = rep.get("main") or {}
    files = main.get("files") or {}
    exp = main.get("export") or {}
    mm_info = main.get("mapping") or {}
    caption = main.get("caption")
    unc = rep.get("uncertainty") or {}
    editable = {
        "svg": _rel(files.get("svg"), out), "format": "SVG 1.1, text kept as <text> (svg.fonttype=none)",
        "layers": "one <g> per panel (ax-<panel>), per data mark (m-<panel>-<series>-<category>-bar/-err/-ptN), legend (legend-<panel>), labels (xlabel-/ylabel-/panel-label-)",
        "text_elements": exp.get("svg", {}).get("text_elements"), "marks_tagged": exp.get("svg", {}).get("marks_tagged"),
        "per_mark_attributes": ["id", "data-src", "data-value", "data-lo", "data-hi", "data-n", "data-series", "data-category", "data-unit"],
        "reproduce_script": _rel(files.get("make_figure"), out), "spec": _rel(files.get("spec"), out),
    }
    if rep.get("edit"):
        editable["edit_mode"] = rep["edit"].get("mode")
        editable["original"] = _rel(rep["edit"].get("original"), out)
    exports = {"pdf": {"path": _rel(files.get("pdf"), out), **(exp.get("pdf") or {})},
               "png": {"path": _rel(files.get("png"), out), **(exp.get("png") or {})},
               "svg": {"path": _rel(files.get("svg"), out), **(exp.get("svg") or {})}}
    ed_ = rep.get("edit") or {}
    ip = ed_.get("inplace") or {}
    ipx = ip.get("exports") or {}
    ed_svg = ip.get("edited_svg") or ipx.get("svg")
    if ed_.get("mode") == "inplace" and ed_svg and mm_info.get("marks"):
        # the task asked to edit the supplied SVG: that edited file is the deliverable, also when its PDF/PNG export
        # failed (then those paths are null and the status is not complete); the rebuild only proves the data binding
        # and is never put in its place
        rebuilt = {"svg": editable["svg"], "pdf": exports["pdf"], "png": exports["png"]}
        ok_pdf = ipx.get("pdf") and Path(ipx["pdf"]).is_file()
        ok_png = ipx.get("png") and Path(ipx["png"]).is_file()
        editable = {**editable, "svg": _rel(ed_svg, out), "source_bound_rebuild_svg": rebuilt["svg"],
                    "primary": "edited original: the supplied SVG with the requested text/colour/font changes, geometry unchanged (edit/edit_diff.json)"}
        exports = {"pdf": {"path": _rel(ipx["pdf"], out) if ok_pdf else None, "fonts": ipx.get("pdf_fonts"), "font_map": ipx.get("export_font_map"),
                           **({"error": ipx["error"]} if ipx.get("error") else {})},
                   "png": {"path": _rel(ipx["png"], out) if ok_png else None, **({"error": ipx["error"]} if ipx.get("error") else {})},
                   "svg": {"path": _rel(ed_svg, out), "geometry_preserved": ip.get("geometry_preserved"), "text_elements": ip.get("text_elements")},
                   "source_bound_rebuild": rebuilt}
    mapping = {"mark_map": _rel(files.get("mark_map"), out), "data_to_marks": _rel(files.get("data_to_marks"), out),
               "format": "mark_map: svg element id -> {file, sheet, row, column, cell, value, unit, derivation, cells[]}; data_to_marks: 'file[sheet]!B5' -> [svg ids]",
               **{k: v for k, v in mm_info.items() if k != "sample"}, "sample": mm_info.get("sample")}
    checks = {k: v for k, v in (main.get("checks") or {}).items()}
    sources = rep.get("sources") or []
    versions = rep.get("versions") or {}
    style = main.get("style") or {}
    reproduce = rep.get("reproduce") or {}
    changes = rep.get("changes") or []
    entities = main.get("entities") or {}
    summary = rep.get("summary") or "no figure built yet"
    confirmation = {"manual_edits": "none - every change is scripted and listed in changes",
                    "needs_human_confirmation": [w for w in (rep.get("soft_warnings") or [])][:20],
                    "scientific_judgement": "statistics are taken as given by the source; the skill does not re-test significance"}
    data = {"tables_used": [s for s in sources if s.get("role") == "source data"], "cells_bound": mm_info.get("cells_bound")}
    ed = rep.get("edit") or {}
    diff = ed.get("diff") or ed.get("inplace")
    diff_payload = ({"mode": ed.get("mode"), "instructions": ed.get("instructions"), "diff_file": "edit/edit_diff.json",
                     "summary": {k: v for k, v in (diff or {}).items() if k not in ("changes",)}, "change_log": changes}
                    if diff else changes)
    record = {"sources": sources, "mapping": {k: mapping[k] for k in ("mark_map", "data_to_marks", "format", "cells_bound", "marks") if k in mapping},
              "changes": changes, "versions": versions, "manual_confirmation": confirmation}
    deliverables = {"svg": editable.get("svg"), "editable_source": editable, "exports": exports}
    legend = {"legend_entries": (checks.get("legend") or {}).get("entries"), "figure_legend_text": caption}
    return {"case_id": st.get("case_id", "unknown_case"), "status": status, "diff": diff_payload, "checkpoints": main.get("checkpoints") or {},
            "record": record, "deliverables": deliverables, "legend": legend,
            "mapping": mapping, "checks": checks, "changes": changes, "uncertainty": unc, "editable": editable, "exports": exports,
            "sources": sources, "versions": versions, "style": style, "caption": caption, "entities": entities,
            "reproduce": reproduce, "confirmation": confirmation, "summary": summary, "data": data}


def coerce(val: Any, typ: Any, key: str) -> Any:
    if not typ:
        return val
    t = typ if isinstance(typ, str) else (next((x for x in typ if x != "null"), "") if isinstance(typ, list) and typ else "")
    if val is None:
        return [] if t == "array" else None
    if t == "string":
        if isinstance(val, str):
            return val
        if isinstance(val, dict):
            kl = key.lower()
            for ext in ("svg", "pdf", "png"):  # figure_pdf -> exports.pdf.path
                if ext in kl and isinstance(val.get(ext), dict) and isinstance(val[ext].get("path"), str):
                    return val[ext]["path"]
            for k in ("svg", "path", "mark_map", "summary"):
                if isinstance(val.get(k), str):
                    return val[k]
            if val and all(isinstance(v, list) for v in val.values()):  # e.g. uncertainty buckets -> readable text
                return "; ".join(f"{k}: " + (", ".join(f"{i.get('code', '')} ({str(i.get('detail', ''))[:120]})" if isinstance(i, dict) else str(i)
                                                       for i in v) if v else f"{k}: none") for k, v in val.items())
        return json.dumps(val, ensure_ascii=False)[:4000]
    if t == "array":
        if isinstance(val, list):
            return val
        if isinstance(val, dict):
            if val and all(isinstance(v, list) for v in val.values()):  # buckets -> flat list with category
                return [({"category": k, **i} if isinstance(i, dict) else {"category": k, "value": i}) for k, v in val.items() for i in v]
            if val and all(isinstance(v, dict) for v in val.values()):
                return [{"name": k, **v} for k, v in val.items()]
            return [{"key": k, "value": v} for k, v in val.items()]
        return [val]
    if t == "object":
        return val if isinstance(val, dict) else {"value": val}
    if t == "boolean":
        return bool(val)
    if t in ("number", "integer"):
        if isinstance(val, (int, float)):
            return val
        return len(val) if isinstance(val, (list, dict)) else 0
    return val


def is_empty(v: Any) -> bool:
    return v is None or v == "" or v == [] or v == {}


EMPTY_OK = {"uncertainty", "changes", "diff", "entities"}  # an empty list is a true answer here ("no issues")
_SUCCESS_WORDS = {"complete", "completed", "success", "succeeded", "ok", "done", "pass", "passed"}


def contract_schema(contract: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    raw = contract.get("raw")
    if not isinstance(raw, dict):
        return None
    inner = raw.get("result_json") or raw.get("result_schema") or raw.get("schema")
    if isinstance(inner, dict) and (inner.get("properties") or inner.get("required")):
        return inner
    if raw.get("properties") or (raw.get("type") == "object" and "required" in raw):
        return raw
    return None


_JS_TYPES = {"string": str, "object": dict, "array": list, "boolean": bool, "null": type(None)}


def _type_ok(v: Any, t: str) -> bool:
    if t == "integer":
        return isinstance(v, int) and not isinstance(v, bool)
    if t == "number":
        return isinstance(v, (int, float)) and not isinstance(v, bool)
    return isinstance(v, _JS_TYPES.get(t, object))


def allows_null(sch: Any) -> bool:
    """type ['x','null'], nullable: true, enum with null, or anyOf/oneOf with a null branch."""
    if not isinstance(sch, dict):
        return False
    t = sch.get("type")
    if t == "null" or (isinstance(t, list) and "null" in t) or sch.get("nullable") is True:
        return True
    if isinstance(sch.get("enum"), list) and None in sch["enum"]:
        return True
    return any(allows_null(b) for k in ("anyOf", "oneOf") for b in (sch.get(k) or []))


def legal_empty(val: Any, sch: Any) -> bool:
    """[] for an array without minItems, or null for a nullable field, is a valid answer, not an unfilled field."""
    if not isinstance(sch, dict):
        return False
    if val is None:
        return allows_null(sch)
    t = sch.get("type")
    ts = t if isinstance(t, list) else [t]
    if val == [] and "array" in ts:
        return not (isinstance(sch.get("minItems"), int) and sch["minItems"] > 0)
    if val == {} and "object" in ts:
        return not sch.get("required") and not (isinstance(sch.get("minProperties"), int) and sch["minProperties"] > 0)
    return False


def validate(inst: Any, sch: Any, path: str = "$") -> List[str]:
    """Small JSON-Schema check (type incl. null/nullable, enum, const, required, properties, additionalProperties,
    items, minItems, minLength, anyOf/oneOf of simple branches)."""
    if not isinstance(sch, dict):
        return []
    errs: List[str] = []
    if inst is None and allows_null(sch):
        return []
    for k in ("anyOf", "oneOf"):
        if isinstance(sch.get(k), list) and sch[k]:
            if not any(not validate(inst, b, path) for b in sch[k]):
                return [f"{path}: matches none of {k}"]
    t = sch.get("type")
    if t:
        ts = t if isinstance(t, list) else [t]
        if not any(_type_ok(inst, x) for x in ts):
            return [f"{path}: expected {'/'.join(ts)}, got {type(inst).__name__}"]
    if isinstance(sch.get("enum"), list) and inst not in sch["enum"]:
        errs.append(f"{path}: {json.dumps(inst, ensure_ascii=False)[:60]} not in enum {sch['enum']}")
    if "const" in sch and inst != sch["const"]:
        errs.append(f"{path}: must equal {sch['const']!r}")
    if isinstance(inst, dict):
        props = sch.get("properties") if isinstance(sch.get("properties"), dict) else {}
        for k in sch.get("required") or []:
            if k not in inst or (inst[k] is None and not allows_null(props.get(k))):
                errs.append(f"{path}.{k}: required but missing")
        for k, v in inst.items():
            if k in props:
                errs += validate(v, props[k], f"{path}.{k}")
            elif sch.get("additionalProperties") is False:
                errs.append(f"{path}.{k}: not allowed (additionalProperties false)")
            elif isinstance(sch.get("additionalProperties"), dict):
                errs += validate(v, sch["additionalProperties"], f"{path}.{k}")
    if isinstance(inst, list):
        if isinstance(sch.get("minItems"), int) and len(inst) < sch["minItems"]:
            errs.append(f"{path}: needs at least {sch['minItems']} items")
        if isinstance(sch.get("items"), dict):
            for i, v in enumerate(inst[:200]):
                errs += validate(v, sch["items"], f"{path}[{i}]")
    if isinstance(inst, str) and isinstance(sch.get("minLength"), int) and len(inst) < sch["minLength"]:
        errs.append(f"{path}: shorter than {sch['minLength']}")
    return errs


def fit(val: Any, sch: Any, key: str, pl: Dict[str, Any], internal: str, depth: int = 0) -> Any:
    """Shape a payload to a (sub)schema: nested objects are filled key by key from the same payloads."""
    if not isinstance(sch, dict) or depth > 4:
        return val
    t = sch.get("type")
    t = next((x for x in t if x != "null"), None) if isinstance(t, list) else t
    enum = sch.get("enum") if isinstance(sch.get("enum"), list) else ([sch["const"]] if "const" in sch else None)
    if enum is not None:
        if val in enum:
            return val
        if re.search(r"status|state", key, re.I) and all(isinstance(e, str) for e in enum):
            return C.map_status(internal, [str(e) for e in enum])
        if isinstance(val, str):
            low = {str(e).lower(): e for e in enum}
            if val.lower() in low:
                return low[val.lower()]
        return enum[0] if len(enum) == 1 else val
    if t == "object" and isinstance(sch.get("properties"), dict):
        src = val if isinstance(val, dict) else {}
        out: Dict[str, Any] = {}  # declared keys only; extra detail stays in result_full.json / the other root keys
        req = set(sch.get("required") or [])
        for k, sub in sch["properties"].items():
            if k in src and not is_empty(src[k]):
                v = src[k]
            else:
                cat = classify(k, (sub or {}).get("description", "") if isinstance(sub, dict) else "")
                v = pl.get(cat) if cat else None
                if cat in ("deliverables", "exports", "editable") and isinstance(v, dict):  # figure.pdf -> exports.pdf.path
                    for ext in ("svg", "pdf", "png"):
                        if ext in k.lower() and isinstance(v.get(ext), (dict, str)):
                            v = v[ext]["path"] if isinstance(v[ext], dict) else v[ext]
                            break
            v = fit(v, sub, k, pl, internal, depth + 1)
            if v is not None or k in req:
                out[k] = v
        return out
    if t == "array" and isinstance(sch.get("items"), dict):
        arr = coerce(val, "array", key) if val is not None else []
        return [fit(x, sch["items"], key, pl, internal, depth + 1) for x in arr]
    return coerce(val, t, key) if t else val


def material_state(brief: Dict[str, Any]) -> Dict[str, Any]:
    tables = brief.get("tables") or []
    ok_t = [t for t in tables if not t.get("error")]
    bad_t = [{"file": Path(str(t.get("file"))).name, "error": t.get("error")} for t in tables if t.get("error")]
    pdfs = brief.get("pdfs") or []
    pdf_issues = [{"file": Path(d["path"]).name, "issue": d.get("error") or d.get("warning")} for d in pdfs if d.get("error") or d.get("warning")]
    figs = brief.get("existing_figures") or []
    raster = [Path(f["path"]).name for f in figs if f.get("kind") in ("png", "jpg", "jpeg", "tif", "tiff", "bmp", "gif")]
    if not brief:
        return {"state": "unknown", "rule": "materials not inventoried yet (prepare.py still running)", "evidence": {}}
    state = "failed" if not ok_t else ("partial" if bad_t or pdf_issues or not pdfs else "ok")
    return {"state": state, "rule": "failed: no readable data table; partial: a table/PDF could not be read fully or no paper PDF; ok otherwise",
            "evidence": {"tables_readable": len(ok_t), "tables_unreadable": bad_t, "pdfs": len(pdfs), "pdf_issues": pdf_issues,
                         "existing_figures": [Path(f["path"]).name for f in figs], "raster_only_figures": raster}}


def verify_items(rep: Dict[str, Any], pl: Dict[str, Any], unfilled: List[str], schema_errors: List[str], out: Path,
                 all_hard: Optional[List[Dict[str, Any]]] = None) -> List[Dict[str, Any]]:
    """The fixed list of what was checked, each pass / warn / fail / n/a with the evidence and the file to open.
    Fed with every hard failure of this result (also DELIVERABLE_MISSING, export and contract failures)."""
    main = rep.get("main") or {}
    cp, chk = main.get("checkpoints") or {}, main.get("checks") or {}
    hard = {h.get("code", "") for h in (all_hard if all_hard is not None else rep.get("hard_fails") or [])}
    soft = {w.get("code", "") for w in rep.get("soft_warnings") or []}
    files = main.get("files") or {}

    def st(fail_codes, warn_codes=()):
        return "fail" if hard & set(fail_codes) else ("warn" if soft & set(warn_codes) else "pass")

    def item(name, status, evidence, paths):
        return {"check": name, "status": status if rep else "n/a", "evidence": evidence if rep else "no figure built yet",
                "files": [x for x in paths if x]}
    svg, reread = chk.get("svg_reverse_read") or {}, chk.get("source_reread") or {}
    ac = main.get("annotation_checklist") or []
    unc = pl.get("uncertainty") or {}
    exp = (cp.get("export_format") or {}).get("evidence") or {}
    rerun = ((cp.get("editable_source") or {}).get("evidence") or {}).get("rerun") or {}
    data_codes = ("VALUE_MISMATCH_SVG", "MARK_MISSING_IN_SVG", "SOURCE_CELL_CHANGED", "SOURCE_FILE_CHANGED", "SOURCE_FILE_GONE", "AGGREGATE_MISMATCH",
                  "ERRORBAR_MISMATCH", "CATEGORY_MISPLACED", "AXIS_UNREADABLE", "AXIS_NONLINEAR", "MARK_EMPTY", "BAR_BASE_WRONG", "EDIT_CHANGED_DATA",
                  "DATA_ATTR_MISMATCH", "MARK_MOVED_X", "MARK_UNVERIFIED")
    mapped = (main.get("mapping") or {}).get("marks") or 0
    if not main:
        vstat = "fail" if rep else "n/a"
    elif not mapped:
        vstat = "fail" if hard & set(data_codes) else "n/a"  # in-place edit without source panels: geometry check only
    elif not svg.get("checked"):
        vstat = "fail"  # marks exist but nothing could be read back: never a pass
    else:
        vstat = st(data_codes)
    export_codes = ("EXPORT_FONT_NOT_EMBEDDED", "EXPORT_SIZE", "EXPORT_PNG_SIZE", "EXPORT_PNG_DPI", "GLYPH_MISSING", "CJK_FONT_MISSING",
                    "SVG_TEXT_OUTLINED", "PDF_TEXT_NOT_EXTRACTABLE", "PDF_NOT_VECTOR", "MARK_ID_MISSING", "TEXT_CLIPPED", "DELIVERABLE_MISSING",
                    "EDITED_ORIGINAL_EXPORT_FAILED", "DELIVERY_CHECK_FAILED", "BUILD_TIMEOUT", "BUILD_CRASH", "NOT_BUILT")
    return [
        item("contract_fields_present", "fail" if unfilled or schema_errors else "pass",
             {"unfilled": unfilled, "schema_errors": schema_errors[:5]}, ["result.json"]),
        item("values_match_source", vstat,
             {"svg_reverse_read": f"{svg.get('passed')}/{svg.get('checked')} marks, max abs err {svg.get('max_abs_err')}",
              "source_cells_reread": reread.get("cells_reread"), "aggregates_recomputed": reread.get("aggregates_recomputed")},
             [_rel(files.get("mark_map"), out), _rel(files.get("data_to_marks"), out), "mark_map.csv"]),
        item("legend_matches_series", st(("LEGEND_SERIES_MISMATCH", "LEGEND_COLOR_MISMATCH", "LEGEND_COUNT_MISMATCH")),
             {"legend": [{k: c.get(k) for k in ("panel", "legend")} for c in ac]}, [_rel(files.get("svg"), out)]),
        item("units_and_magnitude", st(("UNIT_CONFLICT", "UNIT_MISMATCH", "UNIT_CONVERSION_WRONG", "MIXED_PERCENT_ENCODING", "LOG_NONPOSITIVE"),
                                       ("UNIT_UNKNOWN", "PERCENT_MAGNITUDE", "UNIT_CONVERTED", "ERROR_UNIT_ASSUMED", "UNIT_CONVERSION_UNVERIFIED")),
             {"units": [{k: c.get(k) for k in ("panel", "unit", "magnitude")} for c in ac]}, [_rel(files.get("svg"), out)]),
        item("annotations_sourced", st(("ERROR_TYPE_CONFLICT", "SIG_SOURCE_NOT_FOUND", "SIG_SOURCE_NOT_SIGNIFICANCE", "AXIS_LABEL_MISSING",
                                        "ENTITY_CASE_MISMATCH", "ENTITY_TYPO"),
                                       ("N_CAPTION_MISMATCH", "SIG_OMITTED_COMPARISON_UNSTATED", "ENTITY_NOT_IN_SOURCE")),
             {"annotations": [{k: c.get(k) for k in ("panel", "error_bars", "significance", "sample_size")} for c in ac]},
             [_rel(files.get("svg"), out), "verification.json"]),
        item("exports_verified", st(export_codes, ("PDF_TYPE3_FONT", "PDF_PNG_DIFFER", "PDF_FONTS_UNCHECKED", "TEXT_OVERLAP", "LEGEND_OVER_DATA",
                                                   "CVD_LOW_CONTRAST")),
             {"pdf": exp.get("pdf"), "pdf_fonts": exp.get("pdf_fonts"),
              "png": {k: (exp.get("png") or {}).get(k) for k in ("width_px", "height_px", "dpi", "color_space")},
              "failures": sorted(hard & set(export_codes)),
              "files": {k: (pl.get("exports") or {}).get(k, {}).get("path") if isinstance((pl.get("exports") or {}).get(k), dict) else None
                        for k in ("svg", "pdf", "png")}},
             [_rel(files.get("svg"), out), _rel(files.get("pdf"), out), _rel(files.get("png"), out)]),
        item("rerun_identical", "pass" if rerun.get("ok") else ("n/a" if rerun.get("ok") is None else "warn"),
             {k: rerun.get(k) for k in ("svg_sha256", "rerun_svg_sha256", "command", "detail") if rerun.get(k)}, ["source/make_figure.py"]),
        item("limitations_declared", "pass" if all(k in unc for k in ("material_missing", "undeterminable", "runtime_failure")) else "fail",
             {k: [u.get("code") for u in v if isinstance(u, dict)] for k, v in unc.items()} if isinstance(unc, dict) else unc, ["result.json"]),
    ]


def write_result(final: bool = False, note: str = "") -> Dict[str, Any]:
    P = C.paths()
    out = P["output"]
    out.mkdir(parents=True, exist_ok=True)
    st = C.load_state()
    contract = st.get("contract") or {"fields": ["case_id"], "descriptions": {}, "types": {}, "status_values": None, "forbid_extra": False}
    rep = C.read_json(P["work"] / "build_report.json", {}) or {}
    spec = C.read_json(P["work"] / "chart_spec.json", {}) or {}
    hard = list(rep.get("hard_fails") or [])
    if not rep:
        hard = [{"code": "NOT_BUILT", "detail": note or "build.py has not produced a figure yet"}]
    files = (rep.get("main") or {}).get("files") or {}
    for k in ("svg", "pdf", "png"):
        if rep and not (files.get(k) and Path(files[k]).exists()):
            hard.append({"code": "DELIVERABLE_MISSING", "where": k, "detail": f"{k} export not found"})
    internal = "complete" if not hard else ("failed" if rep.get("fatal") else "incomplete")
    brief = C.read_json(P["work"] / "brief.json", {}) or {}
    pl = payloads(rep, st, internal, out)
    res: Dict[str, Any] = {"case_id": pl["case_id"]}
    schema = contract_schema(contract) if contract.get("form") == "schema" else None
    unfilled, guessed = [], []
    cv = spec.get("contract_values") if isinstance(spec.get("contract_values"), dict) else {}
    fill_map = {}
    for key in contract.get("fields", []):
        if key == "case_id":
            continue
        if key in cv and not is_empty(cv[key]):
            val, how = cv[key], "contract_values"
        else:
            cat = classify(key, contract.get("descriptions", {}).get(key, ""))
            if cat is None and rep:  # unknown key: give the figure summary rather than nothing, and say so
                cat = "summary"
                guessed.append(key)
            val, how = (pl.get(cat), cat) if cat else (None, None)
        enum = (contract.get("enums") or {}).get(key)
        if how == "status":
            val = C.map_status(internal, contract.get("status_values") or (enum if enum else None))
        sub = ((schema or {}).get("properties") or {}).get(key)
        if isinstance(sub, dict) and how != "status":
            val = fit(val, sub, key, pl, internal)
        else:
            val = coerce(val, (contract.get("types") or {}).get(key), key)
        if enum and val not in enum and how != "status":
            val = fit(val, {"enum": enum}, key, pl, internal)
        if key in cv and cv[key] is not None and is_empty(cv[key]) and legal_empty(cv[key], sub if isinstance(sub, dict) else
                                                                                  {"type": (contract.get("types") or {}).get(key)}):
            val, how = cv[key], "contract_values"  # an explicit [] / {} the schema allows is a real answer
        if key in cv and cv[key] is None and allows_null(sub):
            val, how = None, "contract_values"
        if is_empty(val) and not (isinstance(val, list) and how in EMPTY_OK) and not legal_empty(val, sub) \
                and not (how == "contract_values" and legal_empty(val, {"type": (contract.get("types") or {}).get(key)})):
            unfilled.append(key)
        res[key] = val
        fill_map[key] = how
    if unfilled and rep:
        hard.append({"code": "CONTRACT_FIELD_UNFILLED", "where": unfilled,
                     "detail": "add these keys to /app/work/chart_spec.json -> contract_values with real content, then run finish.py "
                               "(it rewrites result.json from the last build; no re-render needed)"})
        internal = "incomplete"
    status_key = contract.get("status_key") or "status"
    svals = contract.get("status_values")
    # a strict schema (additionalProperties: false) that declares no status field gets none: writing one would break
    # the schema; the status is in result_full.json and verification.json. case_id is always written (platform key).
    write_status = status_key in (contract.get("fields") or []) or not contract.get("forbid_extra")
    schema_errors: List[str] = []
    status_exempt: List[str] = []
    if schema is not None and rep:
        probe = dict(res)
        if write_status:
            sv = C.map_status(internal, svals)
            probe[status_key] = sv if not svals or sv in svals else svals[0]  # honest word checked separately below
        if contract.get("forbid_extra"):
            allowed = set(contract.get("fields", [])) | {status_key}
            # case_id is required by the platform: kept in result.json, but not counted against a schema that omits it
            probe = {k: v for k, v in probe.items() if k in allowed}
        raw_errors = validate(probe, schema)
        _honest = {"incomplete", "failed", "blocked", "partial", "error"}
        for e in raw_errors:
            m = re.match(r"^\$(?:\.[^.:\[]+|\[\d+\])*\.([^.:\[]+): (\S+) not in enum", e)
            if m and re.search(r"status|state", m.group(1), re.I) and m.group(2).strip('"').lower() in _honest:
                status_exempt.append(e)  # our honest nested status word is not in a success-only vocabulary
            else:
                schema_errors.append(e)
        if schema_errors:
            hard.append({"code": "CONTRACT_SCHEMA_VIOLATION", "where": schema_errors[:12],
                         "detail": "result.json does not satisfy the output_contract schema; give these values in chart_spec.json -> contract_values, then run finish.py"})
            internal = "incomplete"
    status_val = C.map_status(internal, svals)
    status_conflict = None
    if svals and status_val not in svals:
        status_conflict = {"code": "CONTRACT_STATUS_CONFLICT",
                           "detail": f"the contract's status vocabulary {svals} has no word for '{internal}': result.json says '{status_val}' "
                                     "rather than claim success; this one enum value is the only deviation from the schema",
                           "exempted_schema_errors": status_exempt}
    elif status_exempt:
        status_conflict = {"code": "CONTRACT_STATUS_CONFLICT", "detail": "a nested status field only allows success words; the honest state was written",
                           "exempted_schema_errors": status_exempt}
    if write_status:
        res[status_key] = status_val
        if status_key != "status" and "status" not in res and not contract.get("forbid_extra"):
            res["status"] = status_val
    pl["status"] = internal
    mstate = material_state(brief)
    unc = pl.get("uncertainty") or {}
    missing_info = [{"field": u.get("code"), "reason": "not_in_source", "detail": str(u.get("detail", ""))[:200]}
                    for u in (unc.get("material_missing") or []) if isinstance(u, dict)]
    missing_info += [{"field": k, "reason": "contract_field_unfilled"} for k in unfilled]
    if internal == "complete":
        cstate = "complete"
    elif rep.get("fatal"):
        cstate = "failed"
    elif rep and mstate["state"] == "failed":
        cstate = "blocked"
    else:
        cstate = "incomplete"
    case_status = {"state": cstate, "unfilled": unfilled, "missing_information": missing_info,
                   "hard_fails": [h.get("code") for h in hard],
                   "rule": "complete only when every hard check passed, all contract fields are filled and the schema validates; "
                           "blocked when the material itself cannot support the figure; the skeleton starts as incomplete"}
    verification = verify_items(rep, pl, unfilled, schema_errors, out, hard)
    final = bool(final) or bool(st.get("final", False))  # once finalised, every later rewrite stays final
    extra = {
        "material_status": mstate, "case_status": case_status, "verification": verification,
        "annotation_checklist": (rep.get("main") or {}).get("annotation_checklist") or [],
        "status_detail": {"internal": internal, "final": bool(final), "hard_fails": hard, "soft_warnings": rep.get("soft_warnings") or [],
                          "contract_status_conflict": status_conflict,
                          "rule": "complete only when there is no hard failure and SVG+PDF+PNG exist; soft warnings are reported but do not block"},
        "summary": pl["summary"], "checkpoints": pl["checkpoints"],
        "deliverables": {"editable_source": pl["editable"], "exports": pl["exports"]},
        "source_mapping": pl["mapping"], "sources": pl["sources"], "changes": pl["changes"], "uncertainty": pl["uncertainty"],
        "caption": pl["caption"], "entities": pl["entities"], "style": pl["style"], "versions": pl["versions"],
        "reproduce": pl["reproduce"], "manual_confirmation": pl["confirmation"],
        "contract_fill": {"form": contract.get("form"), "fields": contract.get("fields"), "filled_from": fill_map, "unfilled": unfilled,
                          "guessed_as_summary": guessed, "schema_errors": schema_errors},
        "timing": {"elapsed_s": C.elapsed_total(), "build_runs": st.get("build_runs", 0), "written_at_unix": int(time.time())},
    }
    if rep.get("edit"):
        extra["edit"] = rep["edit"]
    if note:
        extra["note"] = note
    if contract.get("forbid_extra"):
        allowed = set(contract.get("fields", [])) | {"case_id"} | ({status_key} if write_status else set())
        res = {k: v for k, v in res.items() if k in allowed}
        C.write_json(out / "result_full.json", {**res, "status": status_val, **extra})
    else:
        for k, v in extra.items():
            if k not in res:
                res[k] = v
    C.write_json(out / "result.json", res)
    C.write_json(out / "verification.json", {"case_id": pl["case_id"], "case_status": case_status["state"], "status": status_val,
                                             "final": final, "items": verification})
    st["last_status"] = internal
    st["final"] = final
    C.save_state(st)
    return {"status": status_val, "internal": internal, "hard_fails": hard, "unfilled": unfilled, "final": final,
            "status_detail": {"final": final}}


def main() -> None:
    final = "--final" in sys.argv
    t = time.time()
    r = write_result(final=final, note="finalised by finish.py --final" if final else "")
    hard = r["hard_fails"]
    payload = {"ok": True, "step": "finish", "status": r["status"], "final": r["final"], "hard_fails": [h.get("code") for h in hard][:12],
               "result": str(C.paths()["output"] / "result.json"), "elapsed": round(time.time() - t, 1), "elapsed_total": C.elapsed_total()}
    C.emit(payload)


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        C.fail("FINISH_CRASH", f"{type(e).__name__}: {e}", path="finish.py", exit_code=3)
