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
    kd = k + " " + d
    if re.search(r"status|state|outcome|状态", k):
        return "status"
    if re.search(r"uncertain|unknown|unresolved|caveat|assumption|ambigu|not_determin|undetermin|gaps?$|missing|不确定|未知|缺失|无法判断|假设", k):
        return "uncertainty"
    if re.search(r"content_map|source_map|element_map|mapping|element|entity|trace|映射|对应|图元", k):
        return "mapping"
    if re.search(r"^sources?$|data_sources?|source_ref|references?|evidence|origin|来源|出处|依据", k):
        return "sources"
    if re.search(r"reproduc|rerun|re_run|regenerat|rebuild|replay|复现|重现|重新生成|重跑", k):
        return "reproduce"
    if re.search(r"editable|svg|draw|diagram|vector|可编辑|编辑源|源文件|矢量源", k) and not re.search(r"export|render|preview|pdf|png|image|导出|预览", k):
        return "editable"
    if k in ("files", "file_map", "artifacts", "outputs") or re.search(r"^files?$", k):
        return "exports"
    if re.search(r"export|render|preview|pdf|png|image|figure_file|导出|预览|图片|位图", kd):
        return "exports"
    if re.search(r"content_map|mapping|element|entity|trace|映射|对应", d):
        return "mapping"
    if re.search(r"compliance|check|verif|audit|quality|合规|检查|核验|校验|质检", kd):
        return "checks"
    if re.search(r"exception|error|issue|warn|limit|risk|uncertain|异常|例外|错误|问题|警告|限制|风险|不确定", kd):
        return "uncertainty"
    if re.search(r"change|edit|modif|record|diff|revision|修改|变更|改动|修订", kd):
        return "changes"
    if re.search(r"source|reference|evidence|origin|来源|出处", kd):
        return "sources"
    if re.search(r"legend|figure_legend|caption|图例|图注|图题", kd):
        return "legend"
    if re.search(r"summary|result|answer|conclusion|摘要|总结|说明|结论", kd):
        return "summary"
    if re.search(r"deliverable|artifact|交付|产物", kd):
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
            if ext == "svg" and C.looks_before(Path(rel).stem):
                continue   # the unedited figure: build.py copies the supplied SVG there, never the edited one
            if not dst.is_file() and str(Path(pub_p).resolve()) != str(dst.resolve()):
                dst.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(pub_p, str(dst))
            if dst.is_file() and ext not in contract_paths:
                contract_paths[ext] = rel
    return contract_paths


def payloads(rep: Dict[str, Any], st: Dict[str, Any], status: str, out: Path,
             contract: Optional[Dict[str, Any]] = None, verification: Optional[List[Dict[str, Any]]] = None) -> Dict[str, Any]:
    main = rep.get("main") or {}
    files = main.get("files") or {}
    cpaths = _materialize_contract_files(files, contract or st.get("contract") or {}, out)
    chk = main.get("checks") or {}
    exp = chk.get("export") or {}
    mm = main.get("mapping") or {}
    unc = rep.get("uncertainty") or {}
    edits = rep.get("edit") or {}
    inplace = edits.get("mode") == "inplace"

    def _pick(ext: str) -> Optional[str]:
        if ext in cpaths and (out / cpaths[ext]).is_file():
            return cpaths[ext]
        if inplace and edits.get(f"edited_{ext}"):
            r = _existing_rel(edits.get(f"edited_{ext}"), out)
            if r:
                return r
        return _existing_rel(files.get(ext), out)

    svg_rel, pdf_rel, png_rel = _pick("svg"), _pick("pdf"), _pick("png")
    before_rel = None   # an edit's unedited figure: the contract's before-path if it named one, else edit/original_*.svg
    if cpaths.get("svg_before") and (out / cpaths["svg_before"]).is_file():
        before_rel = cpaths["svg_before"]
    elif ((main.get("files") or {}).get("contract_paths") or {}).get("svg_before"):
        cand = files["contract_paths"]["svg_before"]
        before_rel = cand if (out / cand).is_file() else None
    if before_rel is None:
        before_rel = _existing_rel(files.get("svg_original"), out)
    topo = chk.get("topology") or {}
    editable: Dict[str, Any] = {
        "svg": svg_rel,
        "format": "SVG 1.1 with real <text> (no outlined glyphs), single px coordinate system, mm size in data-width-mm/data-height-mm",
        "layers": "background / layer-phases / layer-inset-frames / layer-edges / layer-nodes / layer-top (arrowheads, numbers, labels) / layer-legend / layer-title",
        "ids": "deterministic ids; units carry data-node-id/kind/no/source, connectors data-edge-id/from/to/flow-type/role/certainty/source",
        "mode": rep.get("mode"), "units": topo.get("units_drawn"), "connectors": topo.get("connectors_drawn"),
        "reproduce_script": _existing_rel(files.get("make_figure"), out), "spec": _existing_rel(files.get("spec"), out),
        "reproduce_command": "cd source && python3 make_figure.py  (self-contained; identical SVG SHA-256)" if files.get("make_figure") else None,
    }
    if rep.get("revision"):
        editable["revision"] = rep["revision"]
    if edits:
        editable["edit_mode"] = edits.get("mode")
        if edits.get("original"):
            editable["original"] = edits.get("original")
        if edits.get("diff_file") and (out / str(edits["diff_file"])).is_file():
            editable["before_after_diff"] = str(edits["diff_file"])
    if inplace:
        editable["primary"] = ("edited copy of the supplied SVG: requested text/colour/style/arrow changes applied in place; "
                               "every untargeted element is proven unchanged (edit/topology_signature.json)")
    exports = {"svg": {"path": svg_rel},
               "pdf": {"path": pdf_rel, **{k: v for k, v in (exp.get("pdf") or {}).items() if k != "fonts"},
                       "fonts_embedded": ((exp.get("pdf") or {}).get("fonts") or {}).get("all_embedded")},
               "png": {"path": png_rel, **(exp.get("png") or {})}}
    exp_bad = sorted({h.get("code") for h in rep.get("hard_fails") or [] if isinstance(h, dict) and h.get("code") in EXPORT_HARD})
    exports["verified"] = bool(svg_rel and pdf_rel and png_rel) and not exp_bad
    if exp_bad:
        exports["failed_checks"] = exp_bad
    em_rows = C.read_json(Path(files["element_map"]), []) if files.get("element_map") and Path(str(files["element_map"])).is_file() else []
    mapping = {"element_map": _existing_rel(files.get("element_map"), out), "element_map_csv": _existing_rel(files.get("element_map_csv"), out),
               "source_to_elements": _existing_rel(files.get("source_to_elements"), out),
               "format": "svg element id -> {kind, label, flow, source_ref, quoted_text, file, page/cell}; reverse index in source_to_elements.json",
               "bound": f"{mm.get('bound', 0)}/{mm.get('elements', 0)}", "by_kind": mm.get("by_kind"),
               "inferred_unsourced": mm.get("inferred_unsourced") or [],
               "entries": [{k: r.get(k) for k in ("element_id", "kind", "label", "no", "flow", "certainty", "source_ref", "page")
                            if r.get(k) not in (None, "")} for r in em_rows[:80] if isinstance(r, dict)]}
    if inplace:
        mapping = {"before_after_diff": editable.get("before_after_diff"), "change_records": edits.get("change_records_file"),
                   "format": "each op: selector -> element(s) before/after; untouched-element signature proves nothing else moved",
                   "entries": [{k: r.get(k) for k in ("op", "selector", "before", "after") if r.get(k) is not None}
                               for r in (edits.get("change_records") or [])[:40]]}
    details = {k: v for k, v in chk.items() if k not in ("export",)}
    checks: Dict[str, Any] = {"items": verification or [], "details": details}
    if verification:
        npass = sum(1 for v in verification if v.get("status") == "pass")
        checks["summary"] = f"{npass}/{len(verification)} checks pass" + "".join("; " + 
            f"{v['check']}={v['status']}" for v in verification if v.get("status") not in ("pass", "n/a"))
    sources = rep.get("sources") or []
    versions = rep.get("versions") or {}
    changes = list(rep.get("changes") or [])
    if rep.get("revision"):
        changes.append({"what": "revision", "detail": rep["revision"].get("summary"), "file": rep["revision"].get("file"), "by": "build"})
    summary = rep.get("summary") or "no figure built yet"
    confirmation = {"manual_edits": "none - every change is scripted and listed in changes",
                    "needs_human_confirmation": [{k: w.get(k) for k in ("code", "where", "detail") if w.get(k)}
                                                 for w in (rep.get("soft_warnings") or [])][:20],
                    "scientific_judgement": "units, connections, flow types and step order follow the cited text; inferred links are dashed with '?'"}
    legend = {"legend_rows": [r.get("flow") for r in (chk.get("legend") or []) if isinstance(r, dict)],
              "legend_matches_drawn": all(r.get("match") for r in (chk.get("legend") or []) if isinstance(r, dict)) if chk.get("legend") else None,
              "figure_title": main.get("title")}
    record = {"sources": sources, "mapping": {k: mapping.get(k) for k in ("element_map", "element_map_csv", "format", "bound")},
              "changes": changes, "versions": versions, "manual_confirmation": confirmation}
    return {"case_id": st.get("case_id", "unknown_case"), "status": status, "record": record,
            "mapping": mapping, "checks": checks, "changes": changes, "uncertainty": unc,
            "editable": editable, "exports": exports, "deliverables": {"editable_source": editable, "exports": exports},
            "editable_before": before_rel,
            "sources": sources, "versions": versions, "legend": legend, "summary": summary,
            "reproduce": rep.get("reproduce") or {}, "confirmation": confirmation}


EXPORT_HARD = ("EXPORT_PDF_FAILED", "EXPORT_PNG_FAILED", "EXPORT_PNG_DPI", "SVG_TEXT_OUTLINED", "CJK_FONT_MISSING",
               "PDF_GLYPH_MISSING", "PNG_TEXT_MISSING", "PNG_IMAGES_OMITTED", "PDF_IMAGES_OMITTED", "PNG_BLANK",
               "PNG_UNIT_NOT_RENDERED")


def _truth(val: Any, key: str) -> bool:
    """A yes/no contract field from a payload: an artifact flag is true only if that file exists, a check flag only if
    nothing failed. A dict that merely exists (all paths null) is not a yes."""
    if isinstance(val, bool):
        return val
    if isinstance(val, dict):
        kl = key.lower()
        for ext in ("svg", "pdf", "png"):
            if ext in kl:
                sub = val.get(ext)
                if isinstance(sub, dict):
                    return bool(sub.get("path"))
                return bool(sub)
        arts = [val[e] for e in ("svg", "pdf", "png") if e in val]
        if arts:   # an export payload: true only when every listed artifact has a path and no export check failed
            return all((a.get("path") if isinstance(a, dict) else a) for a in arts) and val.get("verified") is not False
        st_ = val.get("status")
        if isinstance(st_, str):
            return st_.lower() in _SUCCESS_WORDS
        items = [x for v in val.values() for x in (v if isinstance(v, list) else [v]) if isinstance(x, dict)]
        if items and any("status" in x for x in items):
            return not any(str(x.get("status")).lower() in ("fail", "failed", "error") for x in items)
        if "path" in val:
            return bool(val.get("path"))
        return any(v not in (None, "", [], {}) for v in val.values())
    if isinstance(val, list):
        if val and all(isinstance(x, dict) and "status" in x for x in val):
            return not any(str(x.get("status")).lower() in ("fail", "failed", "error") for x in val)
        return bool(val)
    if isinstance(val, str):
        return val.strip().lower() in _SUCCESS_WORDS or val.strip().lower() in ("true", "yes", "是")
    return bool(val)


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
        return _truth(val, key)
    if t in ("number", "integer"):
        if isinstance(val, (int, float)):
            return val
        return len(val) if isinstance(val, (list, dict)) else 0
    return val


def is_empty(v: Any) -> bool:
    return v is None or v == "" or v == [] or v == {}


EMPTY_OK = {"uncertainty", "changes", "exceptions", "entities"}
_SUCCESS_WORDS = {"complete", "completed", "success", "succeeded", "ok", "done", "pass", "passed"}


def _inline_refs(node: Any, roots: List[Dict[str, Any]], depth: int = 0) -> Any:
    """Inline local JSON-Schema refs (#/definitions/x, #/$defs/x) so validation sees their constraints."""
    if depth > 12:
        return node
    if isinstance(node, list):
        return [_inline_refs(x, roots, depth + 1) for x in node]
    if not isinstance(node, dict):
        return node
    ref = node.get("$ref")
    if isinstance(ref, str) and ref.startswith("#/"):
        target: Any = None
        for root in roots:
            cur: Any = root
            for part in ref[2:].split("/"):
                part = part.replace("~1", "/").replace("~0", "~")
                cur = cur.get(part) if isinstance(cur, dict) else None
            if isinstance(cur, dict):
                target = cur
                break
        if target is not None:
            merged = dict(_inline_refs(target, roots, depth + 1))
            merged.update({k: _inline_refs(v, roots, depth + 1) for k, v in node.items() if k != "$ref"})
            return merged
    return {k: _inline_refs(v, roots, depth + 1) for k, v in node.items()}


def contract_schema(contract: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    raw = contract.get("raw")
    if not isinstance(raw, dict):
        return None
    raw = C.deref_root(raw)
    inner = raw.get("result_json") or raw.get("result_schema") or raw.get("schema")
    inner = C.deref_root(inner, [raw]) if isinstance(inner, dict) else inner
    if isinstance(inner, dict) and (inner.get("properties") or inner.get("required")):
        return _inline_refs(inner, [inner, raw])
    if raw.get("properties") or (raw.get("type") == "object" and "required" in raw):
        return _inline_refs(raw, [raw])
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
    if isinstance(sch.get("allOf"), list):
        for b in sch["allOf"]:
            errs_b = validate(inst, b, path)
            if errs_b:
                return errs_b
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
    edit = rep.get("edit") or {}
    inplace = edit.get("mode") == "inplace"

    def st(fail_codes: Any, warn_codes: Any = ()) -> str:
        return "fail" if hard & set(fail_codes) else ("warn" if soft & set(warn_codes) else "pass")

    def item(name: str, status: str, evidence: Any, paths: List[Optional[str]]) -> Dict[str, Any]:
        return {"check": name, "status": status if main else ("fail" if rep else "n/a"),
                "evidence": evidence if main else (rep.get("summary") or "no figure built yet"), "files": [x for x in paths if x]}

    svg = _rel(files.get("svg"), out)
    rerun = chk.get("rerun") or {}
    exp = chk.get("export") or {}
    topo = chk.get("topology") or {}
    pix = chk.get("pixels") or {}
    mm = main.get("mapping") or {}
    export_codes = ("EXPORT_PDF_FAILED", "EXPORT_PNG_FAILED", "EXPORT_PNG_DPI", "SVG_TEXT_OUTLINED", "CJK_FONT_MISSING",
                    "DELIVERABLE_MISSING", "BUILD_TIMEOUT", "BUILD_CRASH", "NOT_BUILT", "PNG_TEXT_MISSING",
                    "PNG_IMAGES_OMITTED", "PDF_IMAGES_OMITTED", "PNG_BLANK", "PNG_UNIT_NOT_RENDERED",
                    "PDF_GLYPH_MISSING", "CJK_FONT_MISSING", "PNG_TEXT_MISSING", "EXPORT_PNG_DPI")
    items = [item("contract_fields_present", "fail" if unfilled or schema_errors else "pass",
                  {"unfilled": unfilled, "schema_errors": schema_errors[:5]}, ["result.json"])]
    if inplace:
        items += [
            item("edit_source_preserving", st(("EDIT_TOPOLOGY_CHANGED", "EDIT_OP_NO_MATCH", "EDIT_BASE_NOT_FOUND", "EDIT_BASE_CHANGED",
                                               "EDIT_OP_FAILED", "EDIT_ARROWHEAD_NOT_FOUND")),
                 {"geometry_preserved": edit.get("geometry_preserved"), "ops": len(edit.get("ops") or []),
                  "change_records": edit.get("change_records_file"), "before_after_diff": edit.get("diff_file")},
                 [svg, edit.get("change_records_file"), edit.get("diff_file"), "edit/topology_signature.json"]),
        ]
    else:
        items += [
            item("elements_bound_to_sources", st(("SOURCE_REF_NOT_FOUND",), ("VALUE_NOT_IN_SOURCE", "VALUE_NOT_IN_CITED_SOURCE",
                                                                         "SOURCE_LABEL_NOT_IN_SPAN", "INFERRED_WITHOUT_SOURCE")),
                 {"bound": f"{mm.get('bound', 0)}/{mm.get('elements', 0)}", "by_kind": mm.get("by_kind"),
                  "value_warnings": sorted(soft & {"VALUE_NOT_IN_SOURCE", "VALUE_NOT_IN_CITED_SOURCE", "SOURCE_LABEL_NOT_IN_SPAN"})},
                 [_rel(files.get("element_map"), out), _rel(files.get("element_map_csv"), out), _rel(files.get("source_to_elements"), out)]),
            item("topology_and_arrow_direction", st(("TOPOLOGY_MISMATCH", "EDGE_DANGLING", "ARROW_MISSING", "ARROW_DIRECTION_MISMATCH"),
                                                    ("NODE_ISOLATED", "STEP_ORDER_BACKWARD", "DEPENDENCY_BACKWARD")),
                 {"units": f"{topo.get('units_drawn')}/{topo.get('units_declared')}", "connectors": f"{topo.get('connectors_drawn')}/{topo.get('connectors_declared')}",
                  "arrows_proven": chk.get("arrows")}, [svg]),
            item("process_logic", st(("STEP_NUMBER_DUPLICATE",), ("STEP_UNNUMBERED", "LOOP_EXIT_UNSPECIFIED", "STEP_NUMBER_NOT_DRAWN",
                                                                 "PHASE_EMPTY", "PHASE_NOT_DRAWN", "ROADMAP_NO_OUTPUT")),
                 {"mode": rep.get("mode"), "warnings": sorted(soft & {"STEP_UNNUMBERED", "LOOP_EXIT_UNSPECIFIED", "STEP_ORDER_BACKWARD",
                                                                      "PHASE_EMPTY", "DEPENDENCY_BACKWARD", "ROADMAP_NO_OUTPUT"})}, [svg]),
            item("flow_encoding_and_legend", st(("LEGEND_MISSING", "LEGEND_STYLE_MISMATCH", "FLOW_ENCODING_MISMATCH"),
                                                ("LEGEND_UNUSED", "GRAYSCALE_AMBIGUOUS")),
                 {"flows_used": chk.get("flows_used"), "legend": chk.get("legend"),
                  "grayscale_ambiguous_pairs": chk.get("grayscale_ambiguous_pairs")}, [svg]),
            item("layout_no_overlap", st(("EDGE_CROSSES_NODE", "NODE_OVERLAP", "TEXT_OUT_OF_CANVAS"),
                                         ("TEXT_OVER_NODE", "LABEL_COLLISION", "ROUTE_FALLBACK", "LAYOUT_SELF_CHECK")),
                 {"canvas_mm": chk.get("canvas_mm"), "layout": chk.get("layout")}, [svg]),
            item("inset_callouts", st(("INSET_CALLOUT_MISMATCH",)) if chk.get("insets") else "n/a",
                 {"insets": chk.get("insets")}, [svg]),
        ]
    items += [
        item("exports_verified", st(export_codes, ("PDF_TEXT_OUTLINED", "EXPORT_FONT_NOT_EMBEDDED", "PDF_PAGE_NOT_FIGURE_SIZE",
                                                   "PNG_NOT_INSPECTED", "RERUN_NOT_RUN", "RERUN_HASH_DIFFERS")),
             {"pdf": {k: (exp.get("pdf") or {}).get(k) for k in ("tool", "page_mm", "page_equals_figure", "text_extractable", "cjk_verified")},
              "png": exp.get("png")}, [svg, _rel(files.get("pdf"), out), _rel(files.get("png"), out)]),
        item("pixels_inspected", ("fail" if hard & {"PNG_BLANK", "PNG_UNIT_NOT_RENDERED"} else
                                  ("warn" if soft & {"PNG_FLOW_COLOUR_NOT_FOUND", "PNG_BORDER_INK", "PNG_TITLE_NOT_INKED",
                                                     "PNG_NOT_INSPECTED"} else
                                   ("pass" if pix.get("checked") else "n/a"))),
             {k: pix.get(k) for k in ("decoder", "raster_px", "ink_ratio", "nodes_inked", "edges_colour_ok", "title_inked", "clipped", "reason")
              if k in pix}, [_rel(files.get("png"), out)]),
    ]
    if not inplace:
        items.append(item("rerun_identical", "pass" if rerun.get("ok") and rerun.get("published_rerun_ok") is True else
                          ("n/a" if rerun.get("ok") is None else "warn"),
                          {k: rerun.get(k) for k in ("svg_sha256", "rerun_svg_sha256", "published_rerun_ok", "command", "detail") if rerun.get(k) is not None},
                          ["source/make_figure.py", "source/route_spec.json"]))
    unc = pl.get("uncertainty") or {}
    items.append(item("limitations_declared", "pass" if all(k in unc for k in ("material_missing", "undeterminable", "runtime_failure"))
                      else ("fail" if main else "n/a"),
                      {k: [u.get("code") for u in v if isinstance(u, dict)] for k, v in unc.items() if isinstance(v, list)}, ["result.json"]))
    return items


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
    spec = C.read_json(P["work"] / "route_spec.json", {}) or {}
    hard = list(rep.get("hard_fails") or [])
    if not rep:
        hard = [{"code": "NOT_BUILT", "detail": note or "build.py has not produced a figure yet"}]
    files = (rep.get("main") or {}).get("files") or {}
    have = {str(h.get("code")) for h in hard}
    for k in ("svg", "pdf", "png"):
        if rep and not rep.get("fatal") and not (files.get(k) and Path(files[k]).is_file()):
            why = {"pdf": "EXPORT_PDF_FAILED", "png": "EXPORT_PNG_FAILED"}.get(k)
            if why in have:
                continue   # already reported as the exporter failure that caused it
            hard.append({"code": "DELIVERABLE_MISSING", "where": k, "detail": f"{k} export not found"})
    internal = "complete" if not hard else ("failed" if rep.get("fatal") else "incomplete")
    brief = C.read_json(P["work"] / "brief.json", {}) or {}
    pl = payloads(rep, st, internal, out, contract=contract)
    pl = payloads(rep, st, internal, out, contract=contract, verification=verify_items(rep, pl, [], [], out, hard))
    res: Dict[str, Any] = {"case_id": pl["case_id"]}
    schema = contract_schema(contract) if contract.get("form") == "schema" else None
    if schema is not None and (contract.get("status_key") or "status") not in (schema.get("properties") or {}):
        sk = next((k for k in (schema.get("properties") or {}) if classify(k) == "status"), None)
        if sk:
            contract = dict(contract, status_key=sk)
    if schema is not None and not contract.get("status_values"):
        # a status vocabulary declared through $ref / anyOf only becomes visible after the refs are inlined
        sp = ((schema.get("properties") or {}).get(contract.get("status_key") or "status")) or {}
        vocab: List[Any] = []
        for b in [sp] + [x for k in ("anyOf", "oneOf") for x in (sp.get(k) or []) if isinstance(x, dict)]:
            if isinstance(b.get("enum"), list):
                vocab += [v for v in b["enum"] if isinstance(v, str)]
            if isinstance(b.get("const"), str):
                vocab.append(b["const"])
        if vocab:
            contract = dict(contract, status_values=list(dict.fromkeys(vocab)))
    unfilled, guessed, omitted = [], [], []
    cv = spec.get("contract_values") if isinstance(spec.get("contract_values"), dict) else {}
    pub = C.read_json(P["work"] / "published_spec.json", {}) or {}
    rejected = (P["work"] / "last_failed_report.json").is_file() or (P["work"] / "last_spec_errors.json").is_file()
    if pub and rejected:
        # the latest spec was rejected and the previous figure stays: only its own contract values describe it
        pcv = pub.get("contract_values") if isinstance(pub.get("contract_values"), dict) else {}
        cv = dict(pcv)
    elif pub and cv != pub.get("contract_values"):
        pub["contract_values"] = cv          # a contract repair (finish.py, no re-render) belongs to the published figure
        C.write_json(P["work"] / "published_spec.json", pub)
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
            if cat is None and rep:
                cat = "summary"
                guessed.append(key)
            val, how = (pl.get(cat), cat) if cat else (None, None)
            hint_ = str(contract.get("descriptions", {}).get(key, "") or "").strip()
            rel_h = C.safe_relpath(hint_) if re.search(r"\.(svg|pdf|png)$", hint_, re.I) else None
            figure_word = re.search(r"svg|figure|file|image|drawing|diagram|schematic|artwork|path|图|文件",
                                    f"{key} {hint_}", re.I)
            if pl.get("editable_before") and (contract.get("types") or {}).get(key) in (None, "string") and \
                    ((C.looks_before(key) and figure_word) or (rel_h and rel_h.lower().endswith(".svg") and C.looks_before(Path(rel_h).stem))):
                val, how = pl["editable_before"], "editable_before"   # the supplied figure, not the edited one
                if key in guessed:
                    guessed.remove(key)
            elif rel_h and (out / rel_h).is_file() and (contract.get("types") or {}).get(key) in (None, "string"):
                val, how = rel_h, "contract_path"   # the contract names the file for this field: give that path
                if key in guessed:
                    guessed.remove(key)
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
                omitted.append(key)
                continue  # optional property didn't fit schema cleanly -> omit rather than violate (reported)
        if is_empty(val) and not (isinstance(val, list) and how in EMPTY_OK) and not legal_empty(val, sub) \
                and not (how == "contract_values" and legal_empty(val, {"type": (contract.get("types") or {}).get(key)})):
            unfilled.append(key)
        res[key] = val
        fill_map[key] = how
    if unfilled and rep:
        hard.append({"code": "CONTRACT_FIELD_UNFILLED", "where": unfilled,
                     "detail": "add these keys to /app/work/route_spec.json -> contract_values with real content, then run finish.py "
                               "(it rewrites result.json from the last build; no re-render needed)"})
        internal = "incomplete"
    status_key = contract.get("status_key") or "status"
    svals = contract.get("status_values")
    write_status = status_key in (contract.get("fields") or []) or not contract.get("forbid_extra")
    ssub = ((schema or {}).get("properties") or {}).get(status_key) if schema is not None else None
    obj_status = (isinstance(ssub, dict) and (ssub.get("type") == "object" or isinstance(ssub.get("properties"), dict))) \
        or isinstance(cv.get(status_key), dict)
    bool_status = isinstance(ssub, dict) and (ssub.get("type") == "boolean" or ssub.get("type") == ["boolean"])

    def status_obj(word: Any) -> Dict[str, Any]:
        """Object-valued status ({"state": ..., "reason": ...}): the honest word goes into the state-like field
        (its own enum), required text fields get the summary; values from contract_values are kept otherwise."""
        base = dict(cv.get(status_key)) if isinstance(cv.get(status_key), dict) else {}
        props = (ssub or {}).get("properties") or {} if isinstance(ssub, dict) else {}
        keys = list(props) or list(base) or ["state"]
        sk_ = next((k for k in keys if re.search(r"status|state|outcome|result|value|code|level", k, re.I)), None) or \
            next((k for k in keys if (props.get(k) or {}).get("enum")), None) or keys[0]
        en = (props.get(sk_) or {}).get("enum")
        base[sk_] = C.map_status(internal, en if isinstance(en, list) else svals) if en or svals else word
        for k in ((ssub or {}).get("required") or []) if isinstance(ssub, dict) else []:
            if k in base:
                continue
            t = (props.get(k) or {}).get("type")
            base[k] = (internal == "complete") if t == "boolean" else ([h.get("code") for h in hard] if t == "array"
                                                                       else (0 if t in ("integer", "number") else
                                                                             str(pl.get("summary") or internal)[:400]))
        return base
    schema_errors: List[str] = []
    status_exempt: List[str] = []
    if schema is not None and rep:
        probe = dict(res)
        if write_status:
            sv = C.map_status(internal, svals)
            probe[status_key] = (internal == "complete") if bool_status else \
                (status_obj(sv) if obj_status else (sv if not svals or sv in svals else svals[0]))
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
                         "detail": "result.json does not satisfy the output_contract schema; give these values in route_spec.json -> contract_values, then run finish.py"})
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
        res[status_key] = (internal == "complete") if bool_status else (status_obj(status_val) if obj_status else status_val)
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
    if any(h == "checks" for h in fill_map.values()):
        pl = payloads(rep, st, internal, out, contract=contract, verification=verification)
        for key, how in fill_map.items():
            if how != "checks":
                continue
            sub = ((schema or {}).get("properties") or {}).get(key)
            v2 = fit(pl["checks"], sub, key, pl, internal) if isinstance(sub, dict) else coerce(pl["checks"], (contract.get("types") or {}).get(key), key)
            if not (isinstance(sub, dict) and validate(v2, sub)):
                res[key] = v2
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
                          "unfilled": unfilled, "guessed_as_summary": guessed, "omitted_optional": omitted,
                          "schema_errors": schema_errors},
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
    return {"status": status_val, "internal": internal, "hard_fails": hard, "unfilled": unfilled, "final": final,
            "guessed": guessed, "omitted": omitted}


def main() -> None:
    args = sys.argv[1:]
    final = "--final" in args or C.elapsed_total() > C.SOFT_DEADLINE_S
    st = C.load_state()
    if "--final" in args:
        st["final"] = True
        C.save_state(st)
    r = write_result(final=final, note="finish.py --final: contract fields updated; nothing was re-rendered")
    hard = r.get("hard_fails") or []
    contract_codes = {"CONTRACT_FIELD_UNFILLED", "CONTRACT_SCHEMA_VIOLATION", "CONTRACT_STATUS_CONFLICT", "CONTRACT_FIELD_GUESSED"}
    figure_hard = [h for h in hard if str(h.get("code")) not in contract_codes]
    nxt = "done" if not hard else ("final" if final else ("repair_spec" if figure_hard else "repair_contract"))
    if figure_hard and not final and C.host_limited(figure_hard):
        nxt = "repair_contract" if len(figure_hard) < len(hard) else "done"   # the machine, not the spec, is the cause
    if nxt == "done" and not final and (r.get("guessed") or r.get("omitted")):
        nxt = "repair_contract"   # result is valid, but these fields hold a generic value: give them real content
    C.emit({"ok": not hard, "step": "finish", "status": r["status"], "internal": r["internal"],
            "hard_fails": hard[:10], "unfilled": r["unfilled"], "guessed_as_summary": r.get("guessed") or [],
            "omitted_optional": r.get("omitted") or [],
            "next": nxt, "elapsed_s": round(C.elapsed_total(), 1)})


if __name__ == "__main__":
    main()
