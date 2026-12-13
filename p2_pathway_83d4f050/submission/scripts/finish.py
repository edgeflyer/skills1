#!/usr/bin/env python3
"""result.json assembly: fills every output_contract field (dict / list / JSON Schema)
with honest values, adapts to the contract vocabulary (never claims success when the
state is not complete), and writes verification.json. `finish.py --final` finishes in
seconds and never re-renders."""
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


# --------------------------------------------------------------------------- helpers
def classify(key: str, desc: str = "") -> Optional[str]:
    k = key.lower().strip()
    d = (desc or "").lower()
    if re.search(r"status|state|outcome", k):
        return "status"
    if re.search(r"content_map|source_map|element_map|mapping|element|entity|trace", k):
        return "mapping"
    if re.search(r"^sources?$|data_sources?|source_ref|references?|evidence|origin", k):
        return "sources"
    if re.search(r"editable|svg|draw|diagram|vector", k) and not re.search(r"export|render|preview|pdf|png|image", k):
        return "editable"
    if k in ("files", "file_map", "artifacts", "outputs") or re.search(r"^files?$", k):
        return "exports"
    if re.search(r"export|render|preview|pdf|png|image|figure_file", k + " " + d):
        return "exports"
    if re.search(r"content_map|mapping|element|entity|trace", d):
        return "mapping"
    if re.search(r"compliance|check|verif|audit|quality", k + " " + d):
        return "checks"
    if re.search(r"exception|error|issue|warn|limit", k + " " + d):
        return "uncertainty"
    if re.search(r"change|edit|modif|record|diff", k + " " + d):
        return "changes"
    if re.search(r"source|reference|evidence|origin", k + " " + d):
        return "sources"
    if re.search(r"legend|figure_legend|caption", k + " " + d):
        return "legend"
    if re.search(r"summary|result|answer|conclusion", k + " " + d):
        return "summary"
    if re.search(r"deliverable|artifact", k + " " + d):
        return "deliverables"
    return None


def _rel(p: Optional[str], out: Path) -> Optional[str]:
    if not p:
        return None
    try:
        return str(Path(p).resolve().relative_to(out.resolve()))
    except Exception:
        return str(p)


def _existing_rel(p: Optional[str], out: Path) -> Optional[str]:
    if not p:
        return None
    pp = Path(p)
    if not pp.is_absolute():
        cand = out / pp
        if cand.is_file():
            return _rel(str(cand), out)
    if pp.is_file():
        return _rel(str(pp), out)
    return None


def _materialize_contract_files(files: Dict[str, Any], contract: Dict[str, Any], out: Path) -> Dict[str, str]:
    """Ensure any relative subpaths requested by the contract (e.g. figures/requested.pdf)
    exist on disk under /app/output and return {ext: relpath}."""
    import os
    import shutil

    contract_paths: Dict[str, str] = {}
    existing_cp = files.get("contract_paths") if isinstance(files.get("contract_paths"), dict) else {}
    for ext, rel in existing_cp.items():
        if isinstance(rel, str) and (out / rel).is_file():
            contract_paths[ext] = rel
    file_hints = contract.get("file_hints") or {}
    file_list = contract.get("file_list") or {}
    for ext in ("svg", "pdf", "png"):
        pub_p = files.get(ext)
        if not (isinstance(pub_p, str) and Path(pub_p).is_file()):
            continue
        rels: List[str] = []
        if file_hints.get(ext):
            rels.append(str(file_hints[ext]))
        for r in file_list.get(ext) or []:
            if str(r) not in rels:
                rels.append(str(r))
        for raw_rel in rels:
            rel = C.safe_relpath(raw_rel)
            if not rel:
                continue
            dst = out / rel
            try:
                if os.path.commonpath([str(dst.resolve().parent), str(out.resolve())]) != str(out.resolve()):
                    continue
            except ValueError:
                continue
            if not dst.is_file() and str(Path(pub_p).resolve()) != str(dst.resolve()):
                dst.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(pub_p, str(dst))
            if dst.is_file() and ext not in contract_paths:
                contract_paths[ext] = rel
    return contract_paths


def payloads(rep: Dict[str, Any], st: Dict[str, Any], status: str, out: Path,
             contract: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    main = rep.get("main") or {}
    files = main.get("files") or {}
    cpaths = _materialize_contract_files(files, contract or st.get("contract") or {}, out)
    exp = (main.get("checks") or {}).get("export") or main.get("export") or {}
    mm = main.get("mapping") or {}
    unc = rep.get("uncertainty") or {}
    nodes = main.get("nodes") or {}
    edges = main.get("edges") or {}
    edits = rep.get("edit") or {}

    def _pick(ext: str, edit_key: Optional[str] = None) -> Optional[str]:
        if ext in cpaths and (out / cpaths[ext]).is_file():
            return cpaths[ext]
        if edit_key and edits.get(edit_key):
            r = _existing_rel(edits.get(edit_key), out)
            if r:
                return r
        return _existing_rel(files.get(ext), out)

    svg_rel = _pick("svg", "edited_svg" if edits.get("mode") == "inplace" else None)
    pdf_rel = _pick("pdf", "edited_pdf" if edits.get("mode") == "inplace" else None)
    png_rel = _pick("png", "edited_png" if edits.get("mode") == "inplace" else None)

    editable = {
        "svg": svg_rel, "format": "SVG 1.1, editable: labels stay real <text>, zero outlined glyphs",
        "layers": "compartments / edges / nodes / edge-overlays / legend / charts groups; deterministic ids (sha256), data-entity / data-relation / data-src attributes",
        "node_count": len(nodes), "edge_count": len(edges),
        "reproduce_script": _existing_rel(files.get("make_figure"), out), "spec": _existing_rel(files.get("spec"), out),
    }
    if edits:
        editable["edit_mode"] = edits.get("mode")
        if edits.get("original"):
            editable["original"] = _rel(edits.get("original"), out)
        if edits.get("diff_file") and (out / str(edits["diff_file"])).is_file():
            editable["before_after_diff"] = str(edits["diff_file"])
    exports = {"svg": {"path": svg_rel, **(exp.get("svg") or {})},
               "pdf": {"path": pdf_rel, **(exp.get("pdf") or {})},
               "png": {"path": png_rel, **(exp.get("png") or {})}}
    if edits.get("mode") == "inplace" and svg_rel:
        editable = {**editable, "svg": svg_rel, "primary": "edited original SVG: requested label/colour/font/style changes applied in place; "
                    "topology of everything not targeted is proven unchanged (edit/topology_signature.json)"}
        exports = {"svg": {"path": svg_rel, "geometry_preserved": edits.get("geometry_preserved")},
                   "pdf": {"path": pdf_rel, **(edits.get("edited_pdf_info") or {})},
                   "png": {"path": png_rel, **(edits.get("edited_png_info") or {})}}
    mapping = {"element_map": _existing_rel(files.get("element_map"), out), "element_map_csv": _existing_rel(files.get("element_map_csv"), out),
               "format": "svg element id -> {kind, source_ref, quoted_text, file, page, table, cell}; the reverse direction is in source_to_elements.json",
               "nodes_bound": mm.get("nodes_bound"), "edges_bound": mm.get("edges_bound"),
               "unbound": mm.get("unbound") or []}
    checks = {k: v for k, v in (main.get("checks") or {}).items()}
    sources = rep.get("sources") or []
    versions = rep.get("versions") or {}
    changes = rep.get("changes") or []
    summary = rep.get("summary") or "no figure built yet"
    confirmation = {"manual_edits": "none - every change is scripted and listed in changes",
                    "needs_human_confirmation": [w for w in (rep.get("soft_warnings") or [])][:20],
                    "scientific_judgement": "relation types and entity naming follow the source text; uncertain relations are drawn dashed with ?"}
    record = {"sources": sources, "mapping": {k: mapping[k] for k in ("element_map", "element_map_csv", "format", "nodes_bound", "edges_bound", "unbound") if k in mapping},
              "changes": changes, "versions": versions, "manual_confirmation": confirmation}
    legend = {"legend_entries": (checks.get("legend") or {}).get("entries"),
              "figure_title": main.get("title")}
    return {"case_id": st.get("case_id", "unknown_case"), "status": status, "record": record,
            "mapping": mapping, "checks": checks, "changes": changes, "uncertainty": unc,
            "editable": editable, "exports": exports, "deliverables": {"editable_source": editable, "exports": exports},
            "sources": sources, "versions": versions, "legend": legend, "summary": summary,
            "reproduce": rep.get("reproduce") or {}, "confirmation": confirmation}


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
            for ext in ("svg", "pdf", "png"):
                if ext in kl and isinstance(val.get(ext), dict) and isinstance(val[ext].get("path"), str):
                    return val[ext]["path"]
            for k in ("svg", "path", "element_map", "summary"):
                if isinstance(val.get(k), str):
                    return val[k]
            if val and all(isinstance(v, list) for v in val.values()):
                return "; ".join(f"{k}: " + (", ".join(f"{i.get('code', '')} ({str(i.get('detail', ''))[:120]})" if isinstance(i, dict) else str(i)
                                                       for i in v) if v else f"{k}: none") for k, v in val.items())
        return json.dumps(val, ensure_ascii=False)[:4000]
    if t == "array":
        if isinstance(val, list):
            return val
        if isinstance(val, dict):
            if val and all(isinstance(v, list) for v in val.values()):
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


EMPTY_OK = {"uncertainty", "changes", "exceptions", "entities"}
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


def allows_null(sch: Any) -> bool:
    if not isinstance(sch, dict):
        return False
    t = sch.get("type")
    return (isinstance(t, list) and "null" in t) or sch.get("nullable") is True


def _type_ok(v: Any, t: str) -> bool:
    return (t == "string" and isinstance(v, str)) or (t == "number" and isinstance(v, (int, float)) and not isinstance(v, bool)) \
        or (t == "integer" and isinstance(v, int) and not isinstance(v, bool)) or (t == "boolean" and isinstance(v, bool)) \
        or (t == "array" and isinstance(v, list)) or (t == "object" and isinstance(v, dict)) or (t == "null" and v is None)


def legal_empty(val: Any, sch: Any) -> bool:
    return isinstance(sch, dict) and (allows_null(sch) or (val in ([], {}) and (sch.get("type") in ("array", "object")
                                                                            or isinstance(sch.get("type"), list))))


def validate(inst: Any, sch: Any, path: str = "$") -> List[str]:
    if not isinstance(sch, dict):
        return []
    errs: List[str] = []
    if inst is None and allows_null(sch):
        return []
    if isinstance(sch.get("anyOf"), list) and sch["anyOf"]:
        if not any(not validate(inst, b, path) for b in sch["anyOf"]):
            return [f"{path}: matches none of anyOf"]
    if isinstance(sch.get("oneOf"), list) and sch["oneOf"]:
        n_match = sum(1 for b in sch["oneOf"] if not validate(inst, b, path))
        if n_match != 1:
            return [f"{path}: must match exactly 1 of oneOf (matched {n_match})"]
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
        if isinstance(sch.get("minProperties"), int) and len(inst) < sch["minProperties"]:
            errs.append(f"{path}: needs at least {sch['minProperties']} properties")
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
    if isinstance(inst, str):
        if isinstance(sch.get("minLength"), int) and len(inst) < sch["minLength"]:
            errs.append(f"{path}: shorter than {sch['minLength']}")
        if isinstance(sch.get("maxLength"), int) and len(inst) > sch["maxLength"]:
            errs.append(f"{path}: longer than {sch['maxLength']}")
        if isinstance(sch.get("pattern"), str):
            try:
                if re.search(sch["pattern"], inst) is None:
                    errs.append(f"{path}: {inst!r} does not match pattern {sch['pattern']!r}")
            except re.error:
                pass
    if isinstance(inst, (int, float)) and not isinstance(inst, bool):
        if isinstance(sch.get("minimum"), (int, float)) and inst < sch["minimum"]:
            errs.append(f"{path}: {inst} < minimum {sch['minimum']}")
        if isinstance(sch.get("maximum"), (int, float)) and inst > sch["maximum"]:
            errs.append(f"{path}: {inst} > maximum {sch['maximum']}")
    return errs


def fit(val: Any, sch: Any, key: str, pl: Dict[str, Any], internal: str, depth: int = 0) -> Any:
    if not isinstance(sch, dict) or depth > 4:
        return val
    for comb in ("oneOf", "anyOf"):
        if isinstance(sch.get(comb), list) and sch[comb]:
            for branch in sch[comb]:
                cand = fit(val, branch, key, pl, internal, depth + 1)
                if not validate(cand, sch):
                    return cand
            # fallback: try first non-null branch
            non_null = [b for b in sch[comb] if isinstance(b, dict) and b.get("type") != "null"]
            if non_null:
                return fit(val, non_null[0], key, pl, internal, depth + 1)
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
        out_d: Dict[str, Any] = {}
        req = set(sch.get("required") or [])
        for k, sub in sch["properties"].items():
            if k in src and not is_empty(src[k]):
                v = src[k]
                if isinstance(v, dict) and "path" in v and isinstance(sub, dict) and sub.get("type") in ("string", ["string", "null"]):
                    v = v["path"]  # exports-style dict -> the file path itself
            else:
                cat = classify(k, (sub or {}).get("description", "") if isinstance(sub, dict) else "")
                v = pl.get(cat) if cat else None
                if cat in ("deliverables", "exports", "editable") and isinstance(v, dict):
                    for ext in ("svg", "pdf", "png"):
                        if ext in k.lower() and isinstance(v.get(ext), (dict, str)):
                            v = v[ext]["path"] if isinstance(v[ext], dict) else v[ext]
                            break
            v = fit(v, sub, k, pl, internal, depth + 1)
            if v is not None or k in req:
                out_d[k] = v
        return out_d
    if t == "array" and isinstance(sch.get("items"), dict):
        arr = coerce(val, "array", key) if val is not None else []
        return [fit(x, sch["items"], key, pl, internal, depth + 1) for x in arr]
    return coerce(val, t, key) if t else val


def material_state(brief: Dict[str, Any]) -> Dict[str, Any]:
    pdfs = brief.get("pdfs") or []
    pdf_issues = [{"file": Path(d["path"]).name, "issue": d.get("error") or d.get("warning")} for d in pdfs if d.get("error") or d.get("warning")]
    tables = brief.get("tables") or []
    bad_t = [{"file": Path(str(t.get("file"))).name, "error": t.get("error")} for t in tables if t.get("error")]
    if not brief:
        return {"state": "unknown", "rule": "materials not inventoried yet (prepare.py still running)", "evidence": {}}
    if not pdfs and not tables:
        state = "failed"
    elif pdf_issues and all(d.get("error") == "PDF_ENCRYPTED" for d in pdfs):
        state = "failed"
    else:
        state = "partial" if (pdf_issues or bad_t) else "ok"
    return {"state": state, "rule": "ok: all materials readable; partial: a PDF/table could not be read fully; failed: no readable source material",
            "evidence": {"pdfs": len(pdfs), "pdf_issues": pdf_issues, "tables": len(tables), "tables_unreadable": bad_t}}


def verify_items(rep: Dict[str, Any], pl: Dict[str, Any], unfilled: List[str], schema_errors: List[str],
                 out: Path, all_hard: Optional[List[Dict[str, Any]]] = None) -> List[Dict[str, Any]]:
    main = rep.get("main") or {}
    chk = main.get("checks") or {}
    files = main.get("files") or {}
    hard = {h.get("code", "") for h in (all_hard if all_hard is not None else rep.get("hard_fails") or [])}
    soft = {w.get("code", "") for w in rep.get("soft_warnings") or []}

    def st(fail_codes, warn_codes=()):
        return "fail" if hard & set(fail_codes) else ("warn" if soft & set(warn_codes) else "pass")

    def item(name, status, evidence, paths):
        return {"check": name, "status": status if rep else "n/a", "evidence": evidence if rep else "no figure built yet",
                "files": [x for x in paths if x]}

    svg_r = chk.get("svg_reverse_read") or {}
    rerun = chk.get("rerun") or {}
    exp = chk.get("export") or {}
    source_codes = ("SOURCE_REF_NOT_FOUND", "SPAN_NOT_FOUND", "CELL_REF_NOT_FOUND", "ENTITY_NOT_IN_SOURCE", "EDGE_NOT_IN_SOURCE",
                    "SOURCE_FILE_CHANGED", "SOURCE_FILE_GONE")
    topology_codes = ("EDGE_TYPE_INVALID", "NODE_KIND_INVALID", "EDGE_ENDPOINT_MISSING", "COMPARTMENT_UNKNOWN",
                      "EDGE_GEOMETRY", "EDGE_ENDPOINT_OFF", "COMPARTMENT_MISPLACED")
    naming_codes = ("GENE_SPECIES_MISMATCH", "GENE_NOT_ITALIC", "ENTITY_CASE_MISMATCH", "ENTITY_TYPO")
    export_codes = ("EXPORT_PDF_FAILED", "EXPORT_PNG_FAILED", "EXPORT_PNG_DPI", "EXPORT_FONT_NOT_EMBEDDED",
                    "SVG_TEXT_OUTLINED", "CJK_FONT_MISSING", "DELIVERABLE_MISSING", "BUILD_TIMEOUT", "BUILD_CRASH", "NOT_BUILT")
    edit_codes = ("EDIT_TOPOLOGY_CHANGED", "EDIT_OP_NO_MATCH", "EDIT_BASE_NOT_FOUND")
    mm = main.get("mapping") or {}
    bound = int(mm.get("nodes_bound") or 0) + int(mm.get("edges_bound") or 0)
    total = int(mm.get("nodes_total") or 0) + int(mm.get("edges_total") or 0)
    if not main:
        vs = "fail" if rep else "n/a"
    elif not total:
        vs = "fail" if hard & set(source_codes) else "n/a"
    elif not svg_r.get("checked"):
        vs = "fail"
    else:
        vs = st(source_codes, ("SOURCE_NOT_QUOTED",))
    return [
        item("contract_fields_present", "fail" if unfilled or schema_errors else "pass",
             {"unfilled": unfilled, "schema_errors": schema_errors[:5]}, ["result.json"]),
        item("entities_edges_match_sources", vs,
             {"refs_resolved": f"{svg_r.get('nodes_ok', 0)}/{svg_r.get('nodes', 0)} nodes, {svg_r.get('edges_ok', 0)}/{svg_r.get('edges', 0)} edges "
                               f"bound to existing source spans/cells",
              "bound": f"{bound}/{total}",
              "text_hits": chk.get("evidence_consistency")},
             [_rel(files.get("element_map"), out), _rel(files.get("element_map_csv"), out)]),
        item("naming_and_semantics", st(naming_codes + topology_codes),
             {"naming": chk.get("naming"), "edge_types_used": chk.get("edge_types_used"),
              "putative_marked": chk.get("putative_marked")}, [_rel(files.get("svg"), out)]),
        item("compartments_and_direction", st(("COMPARTMENT_MISPLACED", "COMPARTMENT_MISSING", "EDGE_ENDPOINT_OFF", "EDGE_GEOMETRY", "CHART_GEOMETRY_MISMATCH"),
                                              ("TEXT_OVERLAP", "NODE_OVERLAP", "TEXT_OUT_OF_BOUNDS", "EDGE_CROSSES_NODE", "ELEMENT_OVERFLOW")),
             {"compartments": chk.get("compartments"), "compartments_declared": chk.get("compartments_declared"),
              "compartments_drawn": chk.get("compartments_drawn"),
              "layers": chk.get("layers"), "charts": chk.get("charts"),
              "canvas_overflow": chk.get("canvas_overflow"),
              "geometry_warnings": sorted(soft & {"COMPARTMENT_MISPLACED", "COMPARTMENT_MISSING", "EDGE_ENDPOINT_OFF", "EDGE_GEOMETRY",
                                                   "TEXT_OVERLAP", "NODE_OVERLAP", "TEXT_OUT_OF_BOUNDS", "EDGE_CROSSES_NODE",
                                                   "ELEMENT_OVERFLOW", "CHART_GEOMETRY_MISMATCH"})},
             [_rel(files.get("svg"), out)]),
        item("legend_matches_glyphs", st(("LEGEND_MISSING", "LEGEND_GLYPH_MISMATCH", "LEGEND_COLOR_MISMATCH")),
             {"entries": (chk.get("legend") or {}).get("entries")}, [_rel(files.get("svg"), out)]),
        item("exports_verified", st(export_codes, ("PDF_TEXT_OUTLINED", "EXPORT_TOOL_LIMITED", "EXPORT_FONT_NOT_EMBEDDED", "FONT_CHECK_SKIPPED")),
             {"pdf": exp.get("pdf"),
              "png": {k: exp.get("png", {}).get(k) for k in ("width_px", "height_px", "dpi")},
              "tools": exp.get("tools")}, [_rel(files.get("svg"), out), _rel(files.get("pdf"), out), _rel(files.get("png"), out)]),
        item("edit_source_preserving", st(edit_codes) if (rep.get("edit") or {}).get("mode") else "pass",
             {"mode": (rep.get("edit") or {}).get("mode"), "geometry_preserved": (rep.get("edit") or {}).get("geometry_preserved"),
              "change_records": (rep.get("edit") or {}).get("change_records_file"),
              "before_after_diff": (rep.get("edit") or {}).get("diff_file")},
             [_rel(files.get("svg"), out), (rep.get("edit") or {}).get("change_records_file") or (rep.get("edit") or {}).get("diff_file")]),
        item("rerun_identical", "pass" if rerun.get("ok") else ("n/a" if rerun.get("ok") is None else "warn"),
             {k: rerun.get(k) for k in ("svg_sha256", "rerun_svg_sha256", "command", "detail") if rerun.get(k)},
             ["source/make_figure.py"]),
        item("limitations_declared", "pass" if all(k in pl.get("uncertainty", {}) for k in ("material_missing", "undeterminable", "runtime_failure"))
             else ("fail" if rep else "n/a"),
             {k: [u.get("code") for u in v if isinstance(u, dict)] for k, v in (pl.get("uncertainty") or {}).items()},
             ["result.json"]),
    ]


def write_result(final: bool = False, note: str = "") -> Dict[str, Any]:
    P = C.paths()
    out = P["output"]
    out.mkdir(parents=True, exist_ok=True)
    st = C.load_state()
    # Cold finish.py --final fallback: recover real case_id & output_contract from /input/case.json when state.json is absent
    if not st.get("case_id") or not st.get("contract"):
        case_path, _ = C.find_case_and_task()
        if case_path:
            case_obj = C.read_json(case_path, {}) or {}
            if isinstance(case_obj, dict):
                st.setdefault("case_id", str(case_obj.get("case_id") or case_obj.get("id") or C.find_key(case_obj, ("case_id",)) or "unknown_case"))
                if not st.get("contract"):
                    st["contract"] = C.normalize_contract(case_obj)
    contract = st.get("contract") or {"fields": ["case_id"], "descriptions": {}, "types": {}, "status_values": None, "forbid_extra": False}
    rep = C.read_json(P["work"] / "build_report.json", {}) or {}
    if not rep:
        # If no successful build exists yet, surface the persisted child failure reason instead of generic NOT_BUILT
        rep = C.read_json(P["work"] / "last_failed_report.json", {}) or {}
    spec = C.read_json(P["work"] / "pathway_spec.json", {}) or {}
    hard = list(rep.get("hard_fails") or [])
    if not rep:
        hard = [{"code": "NOT_BUILT", "detail": note or "build.py has not produced a figure yet"}]
    files = (rep.get("main") or {}).get("files") or {}
    for k in ("svg", "pdf", "png"):
        if rep and not rep.get("fatal") and not (files.get(k) and Path(files[k]).is_file()):
            hard.append({"code": "DELIVERABLE_MISSING", "where": k, "detail": f"{k} export not found"})
    internal = "complete" if not hard else ("failed" if rep.get("fatal") else "incomplete")
    brief = C.read_json(P["work"] / "brief.json", {}) or {}
    pl = payloads(rep, st, internal, out, contract=contract)
    res: Dict[str, Any] = {"case_id": pl["case_id"]}
    schema = contract_schema(contract) if contract.get("form") == "schema" else None
    unfilled, guessed = [], []
    cv = spec.get("contract_values") if isinstance(spec.get("contract_values"), dict) else {}
    fill_map: Dict[str, Any] = {}
    req_set = set(contract.get("required_fields") or contract.get("fields") or [])
    for key in contract.get("fields", []):
        if key == "case_id":
            continue
        is_optional_schema = (schema is not None and key not in req_set)
        if key in cv and not is_empty(cv[key]):
            val, how = cv[key], "contract_values"
        else:
            cat = classify(key, contract.get("descriptions", {}).get(key, ""))
            if cat is None and is_optional_schema:
                continue  # omit unclassified optional JSON Schema properties instead of guessing
            if cat is None and rep:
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
            val, how = cv[key], "contract_values"
        if key in cv and cv[key] is None and allows_null(sub):
            val, how = None, "contract_values"
        if is_optional_schema and key not in cv:
            if is_empty(val) or (isinstance(sub, dict) and validate(val, sub)):
                continue  # optional property didn't fit schema cleanly -> omit rather than violate
        if is_empty(val) and not (isinstance(val, list) and how in EMPTY_OK) and not legal_empty(val, sub) \
                and not (how == "contract_values" and legal_empty(val, {"type": (contract.get("types") or {}).get(key)})):
            unfilled.append(key)
        res[key] = val
        fill_map[key] = how
    if unfilled and rep:
        hard.append({"code": "CONTRACT_FIELD_UNFILLED", "where": unfilled,
                     "detail": "add these keys to /app/work/pathway_spec.json -> contract_values with real content, then run finish.py "
                               "(it rewrites result.json from the last build; no re-render needed)"})
        internal = "incomplete"
    status_key = contract.get("status_key") or "status"
    svals = contract.get("status_values")
    write_status = status_key in (contract.get("fields") or []) or not contract.get("forbid_extra")
    schema_errors: List[str] = []
    status_exempt: List[str] = []
    if schema is not None and rep:
        probe = dict(res)
        if write_status:
            sv = C.map_status(internal, svals)
            probe[status_key] = sv if not svals or sv in svals else svals[0]
        if contract.get("forbid_extra"):
            allowed = set(contract.get("fields", [])) | {status_key}
            probe = {k: v for k, v in probe.items() if k in allowed}
        raw_errors = validate(probe, schema)
        _honest = {"incomplete", "failed", "blocked", "partial", "error"}
        for e in raw_errors:
            m = re.match(r"^\$(?:\.[^.:\[]+|\[\d+\])*\.([^.:\[]+): (\S+) not in enum", e)
            if m and re.search(r"status|state", m.group(1), re.I) and m.group(2).strip('"').lower() in _honest:
                status_exempt.append(e)
            else:
                schema_errors.append(e)
        if schema_errors:
            hard.append({"code": "CONTRACT_SCHEMA_VIOLATION", "where": schema_errors[:12],
                         "detail": "result.json does not satisfy the output_contract schema; give these values in pathway_spec.json -> contract_values, then run finish.py"})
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
    final = bool(final) or bool(st.get("final", False))
    extra = {
        "material_status": mstate, "case_status": case_status, "verification": verification,
        "status_detail": {"internal": internal, "final": bool(final), "hard_fails": hard, "soft_warnings": rep.get("soft_warnings") or [],
                          "contract_status_conflict": status_conflict,
                          "rule": "complete only when there is no hard failure and SVG+PDF+PNG exist; soft warnings are reported but do not block"},
        "summary": pl["summary"], "checkpoints": (rep.get("main") or {}).get("checkpoints") or {},
        "deliverables": pl["deliverables"], "source_mapping": pl["mapping"], "sources": pl["sources"],
        "changes": pl["changes"], "uncertainty": pl["uncertainty"], "legend": pl["legend"], "versions": pl["versions"],
        "reproduce": pl["reproduce"], "manual_confirmation": pl["confirmation"],
        "contract_fill": {"form": contract.get("form"), "fields": contract.get("fields"), "filled_from": fill_map,
                          "unfilled": unfilled, "guessed_as_summary": guessed, "schema_errors": schema_errors},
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
    C.write_json(out / "verification.json", {"case_id": pl["case_id"], "case_status": cstate, "status": status_val,
                                             "final": final, "items": verification})
    st["last_status"] = internal
    st["final"] = final
    C.save_state(st)
    return {"status": status_val, "internal": internal, "hard_fails": hard, "unfilled": unfilled, "final": final}


def main() -> None:
    args = sys.argv[1:]
    final = "--final" in args or C.elapsed_total() > C.SOFT_DEADLINE_S
    st = C.load_state()
    if "--final" in args:
        st["final"] = True
        C.save_state(st)
    r = write_result(final=final, note="finish.py --final: contract fields updated; nothing was re-rendered")
    hard = r.get("hard_fails") or []
    nxt = "done" if not hard else ("final" if final else "repair_contract")
    C.emit({"ok": not hard, "step": "finish", "status": r["status"], "internal": r["internal"],
            "hard_fails": hard[:10], "unfilled": r["unfilled"],
            "next": nxt, "elapsed_s": round(C.elapsed_total(), 1)})


if __name__ == "__main__":
    main()
