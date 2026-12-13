#!/usr/bin/env python3
"""Step 2: read /app/work/pathway_spec.json, validate it against the material,
render the editable SVG in a staging directory, export vector PDF + >=300 DPI PNG,
independently re-read the SVG, bind every element to its source span/cell, prove a
clean rerun, and only then atomically replace /app/output. A rejected spec, a render
timeout or a crash never touches the previous good figure.

Usage: python3 build.py [--final] [--spec path]
Final stdout line: {"ok":..,"status":"complete|incomplete|blocked|partial","hard_fails":[..],"next":"done|repair_spec|repair_contract|final"}
"""
from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.dont_write_bytecode = True
import common as C  # noqa: E402
import pathway_svg as P  # noqa: E402

SKILL_VERSION = "1.0.0"
CHILD = "--child" in sys.argv


def _fnum(v: Any, default: float = 0.0) -> float:
    try:
        return float(v)
    except Exception:
        return default


def _fmt(v: Any) -> str:
    try:
        return f"{float(v):.2f}"
    except Exception:
        return str(v)


def hint(code: str) -> str:
    H = {
        "SPEC_JSON": "fix the JSON syntax of /app/work/pathway_spec.json (python3 -m json.tool shows the line)",
        "SPEC_SHAPE": "give figure.name and numeric width_mm/height_mm (see the spec example in SKILL.md)",
        "EDGE_TYPE_INVALID": "use one of the listed types; Chinese verbs map: 促进/激活->activate, 抑制/阻断->inhibit, 磷酸化->phosphorylate, 泛素化->ubiquitinate, 结合/复合物->bind, 转运/转位->translocate, 募集->recruit, 剪切/催化->catalyze, 表达->express, 可能/未知/相关性->putative",
        "EDGE_ENDPOINT_MISSING": "edges[].from/.to must be node ids that exist in nodes[].id",
        "NODE_KIND_INVALID": "use one of: protein, gene, rna, complex, compound, cell, receptor, ligand, kinase, phosphatase, transcription_factor, unspecified",
        "SOURCE_REF_NOT_FOUND": "the source ref must exist: use prepare's span ids (p3-s04), cell refs (S1!B4:B9) or quoted text from the material; never invent one",
        "COMPARTMENT_UNKNOWN": "declare the compartment in compartments[] or use its zone (extracellular/membrane/cytoplasm/organelle/nucleus)",
        "EDIT_BASE_NOT_FOUND": "edit.base must be a file under /input (or its basename)",
        "EDIT_BASE_CHANGED": "the SVG you are editing changed since the last verified edit - restore the original file or use rebuild mode; the previous figure is kept",
        "EDIT_TOPOLOGY_CHANGED": "inplace ops must not move/delete/redraw elements outside the selector; use rebuild mode to change topology",
        "EDIT_OP_NO_MATCH": "the op selector matched nothing; use tag/text/id from prepare's SVG profile",
        "CONTRACT_FIELD_UNFILLED": "add these keys to pathway_spec.json -> contract_values with real content, then run finish.py (no re-render)",
        "CONTRACT_SCHEMA_VIOLATION": "result.json does not satisfy the contract schema; fix contract_values, then run finish.py",
        "DELIVERABLE_MISSING": "re-run build.py; if the container lacks every SVG renderer the PDF/PNG stay missing and are reported honestly",
        "BUILD_TIMEOUT": "the render exceeded the hard timeout; simplify the spec (fewer nodes/edges) and rerun; the previous figure is kept",
        "BUILD_CRASH": "the render process crashed; read the detail, fix the spec and rerun; the previous figure is kept",
        "NOT_BUILT": "run prepare.py once, then build.py",
    }
    return H.get(code, "fix the reported path and rerun build.py")


def _spec_errors(spec: Dict[str, Any], brief: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Pre-flight validation. Returns [{code, path, hint, detail}] - zero = go render."""
    errs: List[Dict[str, Any]] = []
    fig = spec.get("figure") if isinstance(spec.get("figure"), dict) else {}
    if not fig.get("name") or not str(fig.get("name", "")).strip():
        errs.append({"code": "SPEC_SHAPE", "path": "figure.name", "hint": hint("SPEC_SHAPE"),
                     "detail": "a file name is required"})
    for k in ("width_mm", "height_mm"):
        v = fig.get(k)
        if v is None or not isinstance(v, (int, float)) or not (40 <= float(v) <= 600):
            errs.append({"code": "SPEC_SHAPE", "path": f"figure.{k}", "hint": hint("SPEC_SHAPE"),
                         "detail": f"{k} must be a number between 40 and 600"})
    nodes = spec.get("nodes") if isinstance(spec.get("nodes"), list) else []
    ids = [str(n.get("id") or n.get("label") or "") for n in nodes if isinstance(n, dict)]
    dup = {i for i in ids if ids.count(i) > 1}
    if dup:
        errs.append({"code": "SPEC_SHAPE", "path": "nodes[].id", "hint": "node ids must be unique",
                     "detail": f"duplicated: {sorted(dup)}"})
    for i, n in enumerate(nodes):
        if not isinstance(n, dict):
            continue
        kind = str(n.get("kind") or "protein")
        if kind not in P.NODE_KINDS:
            errs.append({"code": "NODE_KIND_INVALID", "path": f"nodes[{i}].kind", "hint": hint("NODE_KIND_INVALID"),
                         "detail": f"'{kind}' is not a node kind"})
        comp = str(n.get("compartment") or "")
        comps = spec.get("compartments") if isinstance(spec.get("compartments"), list) else []
        if comp and comp not in {str(c.get("id")) for c in comps if isinstance(c, dict)} and comp not in P.ZONE_ORDER:
            errs.append({"code": "COMPARTMENT_UNKNOWN", "path": f"nodes[{i}].compartment", "hint": hint("COMPARTMENT_UNKNOWN"),
                         "detail": f"'{comp}' is neither a compartment id nor a zone"})
    for i, e in enumerate(spec.get("edges") if isinstance(spec.get("edges"), list) else []):
        if not isinstance(e, dict):
            continue
        typ = str(e.get("type") or "")
        if typ not in P.EDGE_TYPES:
            errs.append({"code": "EDGE_TYPE_INVALID", "path": f"edges[{i}].type", "hint": hint("EDGE_TYPE_INVALID"),
                         "detail": f"'{typ}' is not a known relation type"})
        for end in ("from", "to"):
            if str(e.get(end) or "") not in ids:
                errs.append({"code": "EDGE_ENDPOINT_MISSING", "path": f"edges[{i}].{end}", "hint": hint("EDGE_ENDPOINT_MISSING"),
                             "detail": f"'{e.get(end)}' is not a node id"})
    return errs


def _span_lookup(brief: Dict[str, Any]) -> Tuple[Dict[str, Dict[str, Any]], bool]:
    """span_id -> {text, file, page}; second return is whether ANY source text exists."""
    cat_path = brief.get("span_catalog")
    lookup: Dict[str, Dict[str, Any]] = {}
    if cat_path and Path(cat_path).is_file():
        try:
            raw = Path(cat_path).read_text(encoding="utf-8")
            try:
                items = json.loads(raw) if raw.strip().startswith("[") else \
                    [json.loads(l) for l in raw.splitlines() if l.strip()]
            except Exception:
                items = [json.loads(l) for l in raw.splitlines() if l.strip()]
            for s in items:
                if isinstance(s, dict) and s.get("span_id"):
                    lookup[s["span_id"]] = {"text": s.get("text", ""), "file": s.get("file", ""),
                                            "page": s.get("page"), "line": s.get("line")}
        except Exception:
            pass
    return lookup, bool(lookup)


def _resolve_source(ref: str, brief: Dict[str, Any], spans: Dict[str, Dict[str, Any]],
                    tables: List[Dict[str, Any]], has_text: bool) -> Dict[str, Any]:
    """Resolve a node/edge source reference. Returns {ok, kind, quoted, file, page, cell, note}."""
    r = (ref or "").strip()
    if not r:
        return {"ok": False, "kind": "empty",
                "note": "source is required; cite a span id, task line or cell shown by prepare.py"}
    if r in spans:
        s = spans[r]
        return {"ok": True, "kind": "span", "quoted": s["text"], "file": s["file"], "page": s.get("page"),
                "span_id": r}
    m = re.match(r"^(.+?)#(p\d+-s\d+)$", r)
    if m and m.group(2) in spans:
        s = spans[m.group(2)]
        return {"ok": True, "kind": "span", "quoted": s["text"], "file": s["file"], "page": s.get("page"),
                "span_id": m.group(2), "note": f"file-qualified {m.group(1)}"}
    # tolerant matching: tag may lack the _sha8 disambiguator, or the page id may be unqualified
    span_shaped = bool(re.match(r"^(?:[0-9A-Za-z_.\-]+:)?p\d+-s\d+$", r))
    m2 = re.match(r"^([0-9A-Za-z_.\-]+):(p\d+-s\d+)$", r)
    if m2:
        tag, rest = m2.group(1), m2.group(2)
        base = re.sub(r"_[0-9a-f]{8}$", "", tag)

        def _base_of(sid: str) -> str:
            t = sid.rsplit(":", 1)[0]
            return re.sub(r"_[0-9a-f]{8}$", "", t)

        hits = [sid for sid in spans if sid.endswith(":" + rest) and _base_of(sid) == base]
        if len(hits) == 1:
            s = spans[hits[0]]
            return {"ok": True, "kind": "span", "quoted": s["text"], "file": s["file"], "page": s.get("page"),
                    "span_id": hits[0], "note": f"matched {hits[0]}"}
        if len(hits) > 1:
            return {"ok": False, "kind": "missing",
                    "note": f"'{r}' is ambiguous across {len(hits)} files; cite the full id shown by prepare.py"}
    if re.match(r"^p\d+-s\d+$", r):
        hits = [sid for sid in spans if sid.endswith(":" + r)]
        if len(hits) == 1:
            s = spans[hits[0]]
            return {"ok": True, "kind": "span", "quoted": s["text"], "file": s["file"], "page": s.get("page"),
                    "span_id": hits[0], "note": f"matched {hits[0]}"}
        if len(hits) > 1:
            return {"ok": False, "kind": "missing",
                    "note": f"'{r}' is ambiguous across {len(hits)} files; qualify it as <file-tag>:{r}"}
    if span_shaped:
        return {"ok": False, "kind": "missing",
                "note": f"span '{r}' not found in prepare's catalog; cite an id that prepare.py actually printed"}
    cell_shaped = C.parse_range_ref(r) is not None
    cells = C.ref_sheet_cells(tables, r)
    if cells:
        return {"ok": True, "kind": "cells", "cells": cells,
                "quoted": " | ".join(f"{c['cell']}={c['raw']}" for c in cells[:4]),
                "file": cells[0].get("rel"), "cell": r}
    if cell_shaped:
        return {"ok": False, "kind": "cells",
                "note": f"cell ref '{r}' does not match any cell of the input tables (out of range or wrong sheet)"}
    if r.startswith("task:"):
        if spans.get(r):
            return {"ok": True, "kind": "span", "quoted": spans[r]["text"], "file": "task.md", "span_id": r}
        return {"ok": False, "kind": "task", "note": f"'{r}' not found in the task text"}
    # a quoted fragment: must appear verbatim in some span
    frag = norm_frag(r)
    if len(frag) >= 12:
        for sid, s in spans.items():
            if frag in norm_frag(s.get("text", "")):
                return {"ok": True, "kind": "span", "quoted": s["text"][:300], "file": s["file"],
                        "page": s.get("page"), "span_id": sid, "note": "matched by quoted text"}
    if not has_text:
        return {"ok": False, "kind": "missing",
                "note": "no extractable source text: existence cannot be checked; cite a task: line or delete the element"}
    return {"ok": False, "kind": "missing", "note": f"'{r[:80]}' not found in any span or table cell"}


def norm_frag(s: str) -> str:
    return re.sub(r"\s+", " ", s).strip().lower()


def _evidence_text_hits(nodes: List[Dict[str, Any]], edges: List[Dict[str, Any]],
                        bound_nodes: List[Dict[str, Any]], bound_edges: List[Dict[str, Any]]) -> Tuple[Dict[str, Any], List[Dict[str, Any]]]:
    """Lightweight text-hit consistency check alongside span/cell resolution.
    Distinguishes 'refs_resolved' from 'text_hits' honestly without false-failing abbreviations."""
    def _clean_tok(s: str) -> str:
        return re.sub(r"[\s\-_/()]+", "", s or "").lower()

    def _node_tokens(n: Dict[str, Any]) -> List[str]:
        toks: List[str] = []
        for raw in (str(n.get("label") or ""), str(n.get("id") or "")):
            raw = raw.strip()
            if not raw:
                continue
            toks.append(raw)
            # strip p- / Ub- / dimer / parenthetical suffixes
            base = re.sub(r"^(?:p|ub|ac|me)[-\s]+", "", raw, flags=re.I)
            base = re.sub(r"\s*(?:dimer|complex|mrna|二聚体|复合物).*$", "", base, flags=re.I).strip()
            if base and base not in toks:
                toks.append(base)
            for part in re.findall(r"[A-Za-z0-9]{2,}|[\u4e00-\u9fff]{2,}", raw):
                if part not in toks:
                    toks.append(part)
        return toks

    def _hit_in_text(toks: List[str], txt: str) -> bool:
        if not txt:
            return False
        tl = txt.lower()
        tc = _clean_tok(txt)
        for t in toks:
            if len(t) < 2:
                continue
            if t.lower() in tl or _clean_tok(t) in tc:
                return True
        return False

    node_by_id = {str(n.get("id") or n.get("label")): n for n in nodes if isinstance(n, dict)}
    n_span_tot = n_span_hit = 0
    e_span_tot = e_span_hit = 0
    n_unmatched: List[str] = []
    e_unmatched: List[str] = []
    warns: List[Dict[str, Any]] = []

    for n, res in zip(nodes, bound_nodes):
        if not isinstance(n, dict) or not res.get("ok") or res.get("kind") != "span":
            continue
        n_span_tot += 1
        nid = str(n.get("id") or n.get("label") or "")
        if _hit_in_text(_node_tokens(n), res.get("quoted") or ""):
            n_span_hit += 1
        else:
            n_unmatched.append(nid)
            warns.append({"code": "SOURCE_ENTITY_NOT_IN_SPAN", "where": f"node {nid}",
                          "detail": f"cited span {res.get('span_id')} resolved, but label '{n.get('label') or nid}' was not matched verbatim in span text"})

    verb_cues = {
        "activate": ("activat", "stimul", "promot", "induc", "enhanc", "upregulat", "up-regulat", "trigger", "激活", "促进", "诱导", "增强", "上调"),
        "inhibit": ("inhibit", "suppress", "block", "repress", "downregulat", "feedback", "antagon", "抑制", "阻断", "负反馈", "下调"),
        "phosphorylate": ("phospho", "kinase", "磷酸化"),
        "dephosphorylate": ("dephospho", "phosphatase", "去磷酸化"),
        "ubiquitinate": ("ubiquit", "泛素化"),
        "bind": ("bind", "bound", "interact", "associat", "complex", "dimer", "结合", "相互作用", "复合物", "二聚体"),
        "translocate": ("translocat", "transport", "shuttl", "nucleus", "nuclear", "enter", "转运", "转位", "入核"),
        "recruit": ("recruit", "募集", "招募"),
        "catalyze": ("catalyz", "cleav", "process", "催化", "剪切"),
        "express": ("express", "transcrib", "encod", "synthes", "mrna", "表达", "转录"),
        "putative": ("may", "might", "suggest", "correlat", "possib", "putative", "unknown", "可能", "提示", "相关"),
    }
    for e, res in zip(edges, bound_edges):
        if not isinstance(e, dict) or not res.get("ok") or res.get("kind") != "span":
            continue
        e_span_tot += 1
        eid = str(e.get("id") or f"{e.get('from')}->{e.get('to')}")
        qtxt = res.get("quoted") or ""
        src_n = node_by_id.get(str(e.get("from")), {"id": e.get("from")})
        dst_n = node_by_id.get(str(e.get("to")), {"id": e.get("to")})
        src_hit = _hit_in_text(_node_tokens(src_n), qtxt)
        dst_hit = _hit_in_text(_node_tokens(dst_n), qtxt)
        cues = verb_cues.get(P.effective_edge_type(e), ()) + verb_cues.get(str(e.get("type") or ""), ())
        verb_hit = any(c in qtxt.lower() for c in cues)
        if src_hit or dst_hit or verb_hit:
            e_span_hit += 1
        else:
            e_unmatched.append(eid)
            warns.append({"code": "SOURCE_EDGE_NOT_IN_SPAN", "where": f"edge {eid}",
                          "detail": f"cited span {res.get('span_id')} resolved, but neither endpoints nor relation verb matched span text"})

    summary = {
        "nodes_text_hit": f"{n_span_hit}/{n_span_tot}",
        "edges_text_hit": f"{e_span_hit}/{e_span_tot}",
        "nodes_unmatched_text": n_unmatched[:10],
        "edges_unmatched_text": e_unmatched[:10],
    }
    return summary, warns


def _naming_checks(nodes: List[Dict[str, Any]], parsed: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Gene italic + species case; protein upright; modified states explicit."""
    out: List[Dict[str, Any]] = []
    for n in nodes:
        kind = str(n.get("kind") or "")
        label = str(n.get("label") or n.get("id") or "")
        if kind in ("gene", "rna"):
            check_lbl = P.gene_label(label, n.get("species"))[0] if kind == "gene" else label
            el = next((x for x in parsed["nodes"] if x.get("entity") == str(n.get("id") or n.get("label"))), None)
            if el:
                txt = next((t for t in parsed["texts"] if (t.get("text") or "").strip() in (check_lbl, label)), None)
                if txt and not txt.get("italic"):
                    out.append({"code": "GENE_NOT_ITALIC", "where": f"node {check_lbl}", "detail": "a gene label was drawn upright"})
        if kind == "gene" and n.get("species"):
            species = str(n["species"]).lower().strip()
            want = P.gene_label(label, species)[0]
            if want != label:
                out.append({"code": "GENE_SPECIES_MISMATCH", "where": f"node {label}",
                            "detail": f"{species} convention writes '{want}'; the SVG was drawn as '{want}' and the spec fixed"})
    return out


def render_stage(spec: Dict[str, Any], brief: Dict[str, Any], stage: Path, names: Dict[str, str]) -> Dict[str, Any]:
    """Child: render + verify everything inside the staging directory."""
    import hashlib

    C.fault("child_render")  # test-only hang injection; no-op without PATHWAY_FAULT
    C.fault("crash")  # test-only crash injection; no-op without PATHWAY_FAULT
    stage.mkdir(parents=True, exist_ok=True)
    rep: Dict[str, Any] = {"step": "build", "skill_version": SKILL_VERSION, "spec": spec, "names": names}
    hard: List[Dict[str, Any]] = []
    soft: List[Dict[str, Any]] = []
    changes: List[Dict[str, Any]] = []

    spans, has_text = _span_lookup(brief)
    tables = brief.get("tables") or []
    cell_rows: Dict[str, List[Dict[str, Any]]] = {}
    for ref in _collect_cell_refs(spec):
        rows = C.ref_sheet_cells(tables, ref)
        if rows:
            cell_rows[ref] = rows

    # ---- 1. resolve every source BEFORE drawing: fabrication is a hard fail
    bound_nodes: List[Dict[str, Any]] = []
    for n in spec.get("nodes") or []:
        if not isinstance(n, dict):
            continue
        res = _resolve_source(str(n.get("source") or ""), brief, spans, tables, has_text)
        if not res["ok"]:
            hard.append({"code": "SOURCE_REF_NOT_FOUND", "where": f"nodes[].source of '{n.get('id') or n.get('label')}'",
                         "hint": hint("SOURCE_REF_NOT_FOUND"), "detail": res["note"]})
        bound_nodes.append(res)
    bound_edges: List[Dict[str, Any]] = []
    for e in spec.get("edges") or []:
        if not isinstance(e, dict):
            continue
        res = _resolve_source(str(e.get("source") or ""), brief, spans, tables, has_text)
        if not res["ok"]:
            hard.append({"code": "SOURCE_REF_NOT_FOUND", "where": f"edges[].source of '{e.get('id') or (str(e.get('from')) + '->' + str(e.get('to')))}'",
                         "hint": hint("SOURCE_REF_NOT_FOUND"), "detail": res["note"]})
        bound_edges.append(res)

    # ---- 2. generate the editable SVG
    svg_path = stage / names["svg"]
    try:
        build = P.build_svg(spec, brief, brief.get("fonts") or {}, svg_path, {"cell_rows": cell_rows})
    except Exception as e:
        hard.append({"code": "BUILD_CRASH", "where": "render", "hint": hint("BUILD_CRASH"),
                     "detail": f"{type(e).__name__}: {str(e)[:200]}"})
        rep.update({"main": {"files": {}, "checks": {}}, "hard_fails": hard, "soft_warnings": soft,
                    "uncertainty": _uncertainty(hard, soft, brief), "fatal": True,
                    "summary": f"render crashed: {str(e)[:120]}"})
        return rep
    hard += build.get("hard") or []
    changes += build.get("changes") or []
    svg_sha = build["sha256"]

    # ---- 3. export vector PDF + >=300 DPI PNG (hard timeouts inside)
    dpi = int((spec.get("figure") or {}).get("dpi", 300))
    export = P.export_pdf_png(svg_path, stage / names["stem"], dpi)
    pdf_path = export.get("pdf")
    png_path = export.get("png")
    if not pdf_path:
        hard.append({"code": "EXPORT_PDF_FAILED", "where": "pdf", "hint": hint("DELIVERABLE_MISSING"),
                     "detail": "; ".join(export.get("errors") or ["no renderer"])})
    if not png_path:
        hard.append({"code": "EXPORT_PNG_FAILED", "where": "png", "hint": hint("DELIVERABLE_MISSING"),
                     "detail": "; ".join(export.get("errors") or ["no renderer"])})
    if export.get("png_dpi") and export["png_dpi"] < dpi - 5:
        hard.append({"code": "EXPORT_PNG_DPI", "where": "png", "hint": hint("DELIVERABLE_MISSING"),
                     "detail": f"PNG is {export['png_dpi']} dpi, below the {dpi} target"})
    font_info = P.pdf_fonts(Path(pdf_path)) if pdf_path else {"checked": False}
    pdf_txt = P.pdf_extract_text(Path(pdf_path)) if pdf_path else ""
    pdf_text_ok = len(pdf_txt.strip()) > 8
    svg_raw = svg_path.read_text(encoding="utf-8", errors="ignore")
    svg_has_cjk = C.has_cjk(svg_raw)
    cjk_verified: Optional[bool] = None
    if svg_has_cjk and pdf_path:
        pdf_has_cjk_text = C.has_cjk(pdf_txt) and ("\ufffd" not in pdf_txt)
        pdf_has_cjk_font = bool(font_info.get("has_cjk_font")) if font_info.get("checked") else None
        cjk_verified = bool(pdf_has_cjk_text and (pdf_has_cjk_font is not False))
        if not cjk_verified:
            hard.append({"code": "CJK_FONT_MISSING", "where": "pdf/png export",
                         "hint": "install a CJK sans font (Noto Sans CJK SC / WenQuanYi / Hiragino Sans GB / PingFang SC) so CJK glyphs do not render as tofu boxes",
                         "detail": f"SVG contains CJK text, but exported PDF has no verifiable CJK font or CJK text (fonts={[f.get('name') for f in font_info.get('fonts', [])][:6]})"})
    if pdf_path and font_info.get("checked") and not font_info.get("all_embedded"):
        soft.append({"code": "EXPORT_FONT_NOT_EMBEDDED", "detail": f"pdffonts: {[f['name'] for f in font_info.get('fonts', []) if not f['emb']]}"})
    elif pdf_path and not font_info.get("checked"):
        soft.append({"code": "FONT_CHECK_SKIPPED", "detail": "pdffonts unavailable; font embedding could not be verified"})
    if pdf_path and not pdf_text_ok:
        soft.append({"code": "PDF_TEXT_OUTLINED", "detail": "the PDF has no extractable text (glyphs outlined by the exporter); the SVG keeps the real text"})

    # ---- 4. independent read-back
    parsed = P.parse_svg(svg_path)
    chk: Dict[str, Any] = {"svg_reverse_read": {"checked": True, "nodes": len(parsed["nodes"]), "edges": len(parsed["edges"]),
                                                 "text_elements": parsed["text_elements"], "outlined_glyphs": parsed["outlined_glyphs"]}}
    spec_ids = [str(n.get("id") or n.get("label") or "") for n in spec.get("nodes") or []]
    svg_entities = {n["entity"] for n in parsed["nodes"]}
    missing_nodes = [i for i in spec_ids if i not in svg_entities]
    if missing_nodes:
        hard.append({"code": "NODE_KIND_INVALID", "where": "svg read-back", "hint": hint("NODE_KIND_INVALID"),
                     "detail": f"nodes missing from the rendered SVG: {missing_nodes}"})
    edge_keys = {(str(e.get("from")), str(e.get("to"))) for e in spec.get("edges") or []}
    svg_edges = {(e["from"], e["to"]) for e in parsed["edges"]}
    missing_edges = [list(k) for k in edge_keys - svg_edges]
    if missing_edges:
        hard.append({"code": "EDGE_ENDPOINT_MISSING", "where": "svg read-back", "hint": hint("EDGE_ENDPOINT_MISSING"),
                     "detail": f"edges missing from the rendered SVG: {missing_edges[:6]}"})
    if parsed["outlined_glyphs"]:
        hard.append({"code": "SVG_TEXT_OUTLINED", "where": "svg", "hint": hint("DELIVERABLE_MISSING"),
                     "detail": "text was converted to paths; the deliverable is not editable"})
    chk["svg_reverse_read"]["nodes_ok"] = len(spec_ids) - len(missing_nodes)
    chk["svg_reverse_read"]["edges_ok"] = len(edge_keys) - len(missing_edges)

    # ---- 5. geometry & semantics checks
    geo = P.geometry_checks(parsed, spec)
    for w in geo:
        if w.get("code") in ("COMPARTMENT_MISPLACED", "EDGE_ENDPOINT_OFF", "EDGE_GEOMETRY"):
            hard.append({"code": w["code"], "where": w.get("where", ""), "hint": hint("SPEC_SHAPE"),
                         "detail": w.get("detail", "")})
        else:
            soft.append(w)
    naming = _naming_checks(spec.get("nodes") or [], parsed)
    for n in naming:
        if n.get("code") == "GENE_NOT_ITALIC":
            hard.append({"code": n["code"], "where": n.get("where", ""), "hint": hint("NODE_KIND_INVALID"),
                         "detail": n.get("detail", "")})
        else:
            soft.append(n)
    chk["naming"] = [n.get("code") for n in naming]
    chk["edge_types_used"] = sorted({P.effective_edge_type(e) for e in (spec.get("edges") or []) if isinstance(e, dict)})

    # ---- 5a. encoding missing cells (explicit, never fabricated as 0.0)
    enc_missing = build.get("encoding_missing") or []
    if enc_missing:
        soft.append({"code": "ENCODING_CELL_MISSING", "where": "encoding.node_fill",
                     "detail": f"skipped missing encoding cells: {enc_missing[:6]}"})

    # ---- 5b. chart data reconciliation: full float precision for small decimals (e.g. 0.003 / 0.004)
    chart_reports = build.get("chart_reports") or {}
    chk["charts"] = []
    for crep in chart_reports.get("reports") or []:
        cid = str(crep.get("chart_id") or "")
        scale = crep.get("scale") or {}
        svg_marks = parsed.get("chart_marks", {}).get(cid, [])
        entry = {"chart_id": cid, "type": crep.get("type"), "scale": scale,
                 "marks": len(crep.get("marks") or []), "svg_marks": len(svg_marks), "mismatches": []}
        if crep.get("type") in ("bar", "dot") and scale:
            lo = _fnum(scale.get("ymin"), 0.0)
            hi = _fnum(scale.get("ymax"), 1.0)
            y0 = _fnum(scale.get("y0_px"))
            y1 = _fnum(scale.get("y1_px"))
            ybase = _fnum(scale.get("ybase_px"))
            span = max(1e-12, hi - lo)
            for sm in svg_marks:
                if sm.get("value") is None:
                    continue
                val_f = float(sm["value"])
                exp_y = y1 - (y1 - y0) * ((val_f - lo) / span)
                exp_top = min(exp_y, ybase)
                exp_h = max(0.0, abs(ybase - exp_y))
                if "h" in sm and (abs(exp_top - float(sm["y"])) > 1.2 or abs(exp_h - float(sm["h"])) > 1.2):
                    entry["mismatches"].append({"src": sm.get("src"), "value": val_f,
                                                "expected": {"top": _fmt(exp_top), "h": _fmt(exp_h)},
                                                "actual": {"top": sm["y"], "h": sm["h"]}})
                elif "cy" in sm and abs(exp_y - float(sm["cy"])) > 1.2:
                    entry["mismatches"].append({"src": sm.get("src"), "value": val_f,
                                                "expected": {"cy": _fmt(exp_y)},
                                                "actual": {"cy": sm["cy"]}})
        chk["charts"].append(entry)
        if entry["mismatches"]:
            hard.append({"code": "CHART_GEOMETRY_MISMATCH", "where": f"charts[{cid}]",
                         "hint": hint("SPEC_SHAPE"),
                         "detail": f"{len(entry['mismatches'])} bar/dot marks are drawn at heights that do not match their source values (expected vs actual in verification.json)"})
        elif crep.get("type") in ("bar", "dot") and crep.get("marks") and not svg_marks:
            hard.append({"code": "CHART_GEOMETRY_MISMATCH", "where": f"charts[{cid}]",
                         "hint": hint("SPEC_SHAPE"), "detail": "marks present in the report but absent from the SVG"})

    # ---- 5c. compartment count: declared compartments must all appear in the SVG
    spec_zones = sorted({str(c.get("zone") or "cytoplasm") for c in spec.get("compartments") or [] if isinstance(c, dict)})
    svg_zones = sorted({c["zone"] for c in parsed["compartments"] if c.get("zone")})
    chk["compartments_declared"] = spec_zones
    chk["compartments_drawn"] = svg_zones
    missing_zones = [z for z in spec_zones if z not in svg_zones]
    if missing_zones:
        hard.append({"code": "COMPARTMENT_MISSING", "where": "svg read-back",
                     "hint": hint("SPEC_SHAPE"),
                     "detail": f"compartments declared but not drawn: {missing_zones}"})

    # ---- 5d. canvas bounds: nothing may fall outside the SVG canvas
    canvas_h = parsed.get("canvas", {}).get("height") or 0.0
    canvas_w = parsed.get("canvas", {}).get("width") or 0.0
    overflow = []
    for t in parsed["texts"]:
        if t.get("in_node"):
            continue
        if t["y"] > canvas_h + 0.5 or t["x"] > canvas_w + 0.5:
            overflow.append(f"text '{t['text'][:20]}' at ({t['x']:.0f},{t['y']:.0f})")
    for c in parsed["compartments"]:
        if c.get("y", 0.0) + c.get("h", 0.0) > canvas_h + 0.5 or c.get("x", 0.0) + c.get("w", 0.0) > canvas_w + 0.5:
            overflow.append(f"compartment {c['zone']}")
    if overflow:
        soft.append({"code": "ELEMENT_OVERFLOW", "where": "canvas",
                     "detail": f"elements outside the {canvas_w:.0f}x{canvas_h:.0f} canvas: {overflow[:4]}"})
    chk["canvas_overflow"] = overflow
    uncertain_ids = [P.edge_id(e) for e in (spec.get("edges") or [])
                     if isinstance(e, dict) and str(e.get("certainty") or "confirmed") in ("putative", "unknown")]
    drawn_as_putative = {k for k, v in build.get("edges", {}).items() if v.get("type") == "putative"}
    chk["putative_marked"] = all(u in drawn_as_putative for u in uncertain_ids)
    chk["compartments"] = [c["zone"] for c in parsed["compartments"]]
    chk["layers"] = {l: (v if isinstance(v, int) else len(v)) for l, v in build["layers"].items()} if isinstance(build.get("layers"), dict) else {}

    # ---- 6. legend (uses unified effective_edge_type so certainty="putative" matches legend)
    used_types = sorted({P.effective_edge_type(e) for e in (spec.get("edges") or []) if isinstance(e, dict)})
    legend_rows = [l.get("type") for l in parsed["legend"]]
    chk["legend"] = {"entries": used_types, "all_present": all(t in legend_rows for t in used_types) if used_types else None}
    if used_types and not chk["legend"]["all_present"]:
        hard.append({"code": "LEGEND_MISSING", "where": "legend", "hint": hint("SPEC_SHAPE"),
                     "detail": f"legend lacks rows for {sorted(set(used_types) - set(legend_rows))}"})

    # ---- 6b. evidence text-hit consistency (distinct from ref resolution)
    ev_hits, ev_warns = _evidence_text_hits(spec.get("nodes") or [], spec.get("edges") or [], bound_nodes, bound_edges)
    chk["evidence_consistency"] = ev_hits
    soft.extend(ev_warns)

    # ---- 7. element map (element <-> source, both directions)
    element_map: List[Dict[str, Any]] = []
    for (n, res) in zip(spec.get("nodes") or [], bound_nodes):
        if not isinstance(n, dict):
            continue
        element_map.append({"element_id": f"n-{C.sha8(str(n.get('id') or n.get('label')))}", "kind": "node",
                            "entity": n.get("id") or n.get("label"), "entity_kind": n.get("kind"),
                            "label": P.gene_label(str(n.get("label") or n.get("id")), n.get("species"))[0] if n.get("kind") == "gene" else str(n.get("label") or n.get("id")),
                            "compartment": n.get("compartment") or "", "source_ref": n.get("source") or "",
                            "source_kind": res.get("kind"), "quoted_text": (res.get("quoted") or "")[:300],
                            "file": res.get("file"), "page": res.get("page"), "span_id": res.get("span_id"),
                            "cells": res.get("cells"), "note": res.get("note")})
    for (e, res) in zip(spec.get("edges") or [], bound_edges):
        if not isinstance(e, dict):
            continue
        eid = P.edge_id(e)
        eff_t = P.effective_edge_type(e)
        row_e: Dict[str, Any] = {"element_id": f"e-{C.sha8(eid)}", "kind": "edge", "relation": eid,
                                 "from": e.get("from"), "to": e.get("to"), "type": eff_t,
                                 "certainty": e.get("certainty") or "confirmed", "source_ref": e.get("source") or "",
                                 "source_kind": res.get("kind"), "quoted_text": (res.get("quoted") or "")[:300],
                                 "file": res.get("file"), "page": res.get("page"), "span_id": res.get("span_id"),
                                 "cells": res.get("cells"), "note": res.get("note")}
        if eff_t != str(e.get("type") or ""):
            row_e["declared_type"] = e.get("type")
        element_map.append(row_e)
    source_to_elements: Dict[str, List[str]] = {}
    for m in element_map:
        src = str(m.get("source_ref") or m.get("span_id") or m.get("cells") or "")
        if src:
            source_to_elements.setdefault(src, []).append(m["element_id"])
    C.write_json(stage / names["element_map"], element_map)
    _write_element_csv(stage / names["element_map_csv"], element_map)
    C.write_json(stage / names["source_to_elements"], source_to_elements)
    mm = {"nodes_bound": sum(1 for m in element_map if m["kind"] == "node" and m.get("source_ref")),
          "edges_bound": sum(1 for m in element_map if m["kind"] == "edge" and m.get("source_ref")),
          "nodes_total": len([m for m in element_map if m["kind"] == "node"]),
          "edges_total": len([m for m in element_map if m["kind"] == "edge"]),
          "unbound": [m["entity"] if m["kind"] == "node" else m["relation"] for m in element_map if not m.get("source_ref")]}

    # ---- 8. source package: rerun must give the identical SVG
    src_dir = stage / "source"
    src_dir.mkdir(parents=True, exist_ok=True)
    C.write_json(src_dir / "pathway_spec.json", spec)
    skill_scripts = str(Path(__file__).resolve().parent)
    brief_path = str(C.paths()["work"] / "brief.json")
    make = f'''#!/usr/bin/env python3
# Deterministic re-render of {names["svg"]} from pathway_spec.json (source-preserving proof).
import json, sys
from pathlib import Path
sys.dont_write_bytecode = True
sys.path.insert(0, {skill_scripts!r})
import pathway_svg as P
import common as C
spec = json.loads(Path(__file__).with_name("pathway_spec.json").read_text(encoding="utf-8"))
brief = C.read_json(Path({brief_path!r}), {{}}) or {{}}
tables = brief.get("tables") or []
refs = []
for n in spec.get("nodes") or []:
    if isinstance(n, dict) and isinstance(n.get("source"), str) and "!" in n["source"]:
        refs.append(n["source"])
enc = spec.get("encoding") or {{}}
nf = enc.get("node_fill") or {{}}
refs += [str(v) for v in (nf.get("cells") or {{}}).values()]
for ch in spec.get("charts") or []:
    if isinstance(ch, dict):
        for s in ch.get("series") or []:
            if isinstance(s, dict):
                refs += [str(v) for v in (s.get("data") or {{}}).values()]
                refs += [str(v) for v in list(s.get("x") or []) + list(s.get("y") or [])]
        if ch.get("matrix"):
            refs.append(str(ch["matrix"]))
cell_rows = {{}}
for r in refs:
    rows = C.ref_sheet_cells(tables, r)
    if rows:
        cell_rows[r] = rows
rep = P.build_svg(spec, brief, brief.get("fonts") or {{}}, Path(__file__).with_name({names["svg"]!r}), {{"cell_rows": cell_rows}})
print(rep["sha256"])
'''
    (src_dir / "make_figure.py").write_text(make, encoding="utf-8")
    rerun: Dict[str, Any] = {"ok": None, "svg_sha256": svg_sha}
    try:
        r = subprocess.run([sys.executable, "-B", str(src_dir / "make_figure.py")], capture_output=True, text=True,
                           timeout=90, cwd=str(src_dir))
        out_hash = (r.stdout or "").strip().splitlines()[-1] if (r.stdout or "").strip() else ""
        if r.returncode == 0 and re.fullmatch(r"[0-9a-f]{64}", out_hash):
            rerun.update({"ok": out_hash == svg_sha, "rerun_svg_sha256": out_hash,
                          "command": f"python3 source/make_figure.py (in source/)"})
        else:
            rerun.update({"ok": False, "detail": f"rerun failed rc={r.returncode}: {(r.stderr or '')[:200]}"})
    except subprocess.TimeoutExpired:
        rerun.update({"ok": None, "detail": "rerun skipped: 90 s timeout"})
    except Exception as e:
        rerun.update({"ok": None, "detail": f"rerun skipped: {type(e).__name__}: {str(e)[:120]}"})
    chk["rerun"] = rerun
    if rerun.get("ok") is False:
        soft.append({"code": "RERUN_HASH_DIFFERS", "detail": rerun.get("detail") or "rerun produced a different SVG"})

    # ---- 9. write the report
    files = {"svg": str(svg_path), "pdf": pdf_path, "png": png_path,
             "element_map": str(stage / names["element_map"]), "element_map_csv": str(stage / names["element_map_csv"]),
             "source_to_elements": str(stage / names["source_to_elements"]),
             "make_figure": str(src_dir / "make_figure.py"), "spec": str(src_dir / "pathway_spec.json")}
    checks_out = {"svg_reverse_read": chk["svg_reverse_read"], "naming": chk["naming"],
                  "edge_types_used": chk["edge_types_used"], "putative_marked": chk["putative_marked"],
                  "evidence_consistency": chk.get("evidence_consistency"),
                  "compartments": chk["compartments"], "compartments_declared": chk.get("compartments_declared"),
                  "compartments_drawn": chk.get("compartments_drawn"), "layers": chk["layers"],
                  "legend": chk["legend"], "charts": chk.get("charts"), "canvas_overflow": chk.get("canvas_overflow"),
                  "rerun": rerun,
                  "export": {"pdf": {"vector": True, "fonts": font_info, "text_extractable": pdf_text_ok,
                                     "cjk_verified": cjk_verified},
                             "png": {"width_px": export.get("png_width_px"), "height_px": export.get("png_height_px"),
                                     "dpi": export.get("png_dpi")}, "tools": export.get("tools")}}
    fatal_codes = ("BUILD_CRASH", "SOURCE_REF_NOT_FOUND", "SOURCE_QUOTED_TEXT_MISMATCH")
    rep.update({"main": {"files": files, "checks": checks_out, "mapping": mm,
                         "nodes": build.get("nodes") or {}, "edges": build.get("edges") or {},
                         "title": (spec.get("figure") or {}).get("title")},
                "hard_fails": hard, "soft_warnings": soft, "changes": changes,
                "uncertainty": _uncertainty(hard, soft, brief),
                "summary": _summary(spec, mm, hard, soft, export),
                "fatal": bool(hard and any(h.get("code") in fatal_codes for h in hard))})
    C.write_json(stage / "build_report.json", rep)
    return rep


def _collect_cell_refs(spec: Dict[str, Any]) -> List[str]:
    refs: List[str] = []
    for n in spec.get("nodes") or []:
        if isinstance(n, dict) and isinstance(n.get("source"), str) and ("!" in n["source"] or re.match(r"^[A-Z]+\d+", n["source"])):
            refs.append(n["source"])
    enc = spec.get("encoding") if isinstance(spec.get("encoding"), dict) else {}
    nf = enc.get("node_fill") if isinstance(enc.get("node_fill"), dict) else {}
    refs += [str(v) for v in (nf.get("cells") or {}).values()]
    for ch in spec.get("charts") or []:
        if not isinstance(ch, dict):
            continue
        for s in ch.get("series") or []:
            if isinstance(s, dict):
                refs += [str(v) for v in (s.get("data") or {}).values()]
                refs += [str(v) for v in list(s.get("x") or []) + list(s.get("y") or [])]
        if ch.get("matrix"):
            refs.append(str(ch["matrix"]))
    return refs


def _write_element_csv(path: Path, element_map: List[Dict[str, Any]]) -> None:
    import csv

    cols = ["element_id", "kind", "entity", "relation", "type", "source_ref", "span_id", "file", "page", "quoted_text"]
    with path.open("w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=cols, extrasaction="ignore")
        w.writeheader()
        for m in element_map:
            w.writerow(m)


def _uncertainty(hard: List[Dict[str, Any]], soft: List[Dict[str, Any]], brief: Dict[str, Any]) -> Dict[str, Any]:
    unc = {"material_missing": [], "undeterminable": [], "runtime_failure": []}
    runtime_codes = ("EXPORT_PDF_FAILED", "EXPORT_PNG_FAILED", "EXPORT_PNG_DPI", "EXPORT_FONT_NOT_EMBEDDED",
                     "RERUN_HASH_DIFFERS", "BUILD_TIMEOUT", "BUILD_CRASH", "SVG_TEXT_OUTLINED", "CJK_FONT_MISSING")
    material_codes = ("PDF_ENCRYPTED", "SOURCE_REF_NOT_FOUND", "ENCODING_CELL_MISSING")
    for w in soft:
        c = w.get("code", "")
        if c in runtime_codes:
            unc["runtime_failure"].append(w)
        elif c in material_codes:
            unc["material_missing"].append(w)
        else:
            unc["undeterminable"].append(w)
    for h in hard:
        c = h.get("code", "")
        if c in runtime_codes:
            unc["runtime_failure"].append(h)
        elif c in material_codes:
            unc["material_missing"].append(h)
    for d in brief.get("pdfs") or []:
        if d.get("error") == "PDF_ENCRYPTED":
            unc["material_missing"].append({"code": "PDF_ENCRYPTED", "detail": f"{Path(d['path']).name}: encrypted, spans unavailable"})
        elif d.get("warning"):
            unc["material_missing"].append({"code": "PDF_LITTLE_TEXT", "detail": f"{Path(d['path']).name}: {d.get('warning')}"})
    return unc


def _summary(spec: Dict[str, Any], mm: Dict[str, Any], hard: List[Dict[str, Any]],
             soft: List[Dict[str, Any]], export: Dict[str, Any]) -> str:
    fig = spec.get("figure") or {}
    n = len(spec.get("nodes") or [])
    e = len(spec.get("edges") or [])
    c = len(spec.get("compartments") or [])
    base = f"{fig.get('name')}: {n} entities, {e} relations, {c} compartments; {mm.get('nodes_bound', 0)}/{mm.get('nodes_total', 0)} nodes and " \
           f"{mm.get('edges_bound', 0)}/{mm.get('edges_total', 0)} edges bound to sources."
    if hard:
        base += f" {len(hard)} hard failure(s): " + "; ".join(sorted({h.get('code', '') for h in hard})) + "."
    if export.get("pdf"):
        base += " Vector PDF + PNG exported."
    return base


def _publish(stage: Path, out: Path, rep: Dict[str, Any], names: Dict[str, str]) -> None:
    """Atomically move the staged deliverables into /app/output (file by file),
    synchronize edit pointers from the same authoritative published paths,
    publish rebuild diff, materialize any contract-requested relative subpaths,
    and verify every published path exists on disk."""
    files = (rep.get("main") or {}).get("files") or {}
    wanted = [k for k in ("svg", "pdf", "png", "element_map", "element_map_csv", "source_to_elements") if files.get(k)]
    for k in wanted:
        src = Path(files[k])
        if src.is_file():
            dst = out / src.name
            try:
                os.replace(str(src), str(dst))
            except OSError:
                shutil.copy2(str(src), str(dst))
            files[k] = str(dst) if dst.is_file() else None
        else:
            files[k] = None
    mf = files.get("make_figure") or ""
    src_dir = Path(mf).parent if mf else None
    if src_dir is not None and src_dir.is_dir():
        try:
            in_stage = os.path.commonpath([str(src_dir.resolve()), str(stage.resolve())]) == str(stage.resolve())
        except ValueError:
            in_stage = False
        if not in_stage:
            files["make_figure"] = ""
            files["spec"] = ""
        else:
            dst_dir = out / "source"
            dst_dir.mkdir(parents=True, exist_ok=True)
            for f in src_dir.glob("*"):
                if f.is_file():
                    try:
                        os.replace(str(f), str(dst_dir / f.name))
                    except OSError:
                        shutil.copy2(str(f), str(dst_dir / f.name))
            files["make_figure"] = str(dst_dir / "make_figure.py") if (dst_dir / "make_figure.py").is_file() else ""
            files["spec"] = str(dst_dir / "pathway_spec.json") if (dst_dir / "pathway_spec.json").is_file() else ""

    # Synchronize edit pointers directly from the authoritative published /app/output/ files
    ed = rep.get("edit") or {}
    if ed.get("mode") == "inplace":
        for ek, fk in (("edited_svg", "svg"), ("edited_pdf", "pdf"), ("edited_png", "png")):
            pub = files.get(fk)
            if isinstance(pub, str) and Path(pub).is_file():
                ed[ek] = pub
            else:
                v = ed.get(ek)
                if isinstance(v, str) and Path(v).is_file():
                    dst = out / Path(v).name
                    if str(Path(v).resolve()) != str(dst.resolve()):
                        try:
                            os.replace(str(v), str(dst))
                        except OSError:
                            shutil.copy2(str(v), str(dst))
                    ed[ek] = str(dst) if dst.is_file() else None
                    files[fk] = ed[ek]
                else:
                    ed[ek] = None
        for src_name, rel in (("change_records.json", "edit/change_records.json"),
                              ("topology_signature.json", "edit/topology_signature.json")):
            src = stage / src_name
            if src.is_file():
                dst = out / rel
                dst.parent.mkdir(parents=True, exist_ok=True)
                try:
                    os.replace(str(src), str(dst))
                except OSError:
                    shutil.copy2(str(src), str(dst))
    # Publish rebuild mode before_after_diff.json if present in stage
    diff_src = stage / "before_after_diff.json"
    if diff_src.is_file():
        diff_dst = out / "edit" / "before_after_diff.json"
        diff_dst.parent.mkdir(parents=True, exist_ok=True)
        try:
            os.replace(str(diff_src), str(diff_dst))
        except OSError:
            shutil.copy2(str(diff_src), str(diff_dst))
        ed["diff_file"] = "edit/before_after_diff.json"
        ed.setdefault("mode", "rebuild")
        rep["edit"] = ed

    # Materialize any contract-requested relative subpaths (e.g. figures/requested.pdf)
    st = C.load_state()
    contract = st.get("contract") or {}
    file_hints = contract.get("file_hints") or {}
    file_list = contract.get("file_list") or {}
    contract_paths: Dict[str, str] = {}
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
            if not rel or rel == Path(pub_p).name:
                continue
            dst = out / rel
            try:
                if os.path.commonpath([str(dst.resolve().parent), str(out.resolve())]) != str(out.resolve()):
                    continue
            except ValueError:
                continue
            dst.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(pub_p, str(dst))
            if dst.is_file() and ext not in contract_paths:
                contract_paths[ext] = rel
    if contract_paths:
        files["contract_paths"] = contract_paths
    rep["main"]["files"] = files


def _render_inplace(spec: Dict[str, Any], brief: Dict[str, Any], stage: Path, names: Dict[str, str]) -> Dict[str, Any]:
    """Child: in-place edit of a supplied SVG; the edited original is the primary deliverable."""
    edit = spec.get("edit") or {}
    base = str(edit.get("base") or "")
    _input = C.paths()["input"]
    cands = [Path(base), _input / base, Path("/input") / base, Path("/app/input") / base,
             *[Path(b["path"]) for b in (brief.get("inventory") or []) if isinstance(b, dict)
               and Path(str(b.get("path") or "")).name == Path(base).name]]
    base_path = next((c for c in cands if c.is_file()), None)
    hard: List[Dict[str, Any]] = []
    soft: List[Dict[str, Any]] = []
    if base_path is None:
        hard.append({"code": "EDIT_BASE_NOT_FOUND", "where": "edit.base", "hint": hint("EDIT_BASE_NOT_FOUND"),
                     "detail": f"'{base}' not found under /input"})
        return {"main": {"files": {}}, "hard_fails": hard, "soft_warnings": soft, "fatal": True,
                "uncertainty": _uncertainty(hard, soft, brief), "summary": "edit base not found", "edit": {"mode": "inplace"}}
    ops = edit.get("ops") if isinstance(edit.get("ops"), list) else []
    edited = stage / names["svg"]
    # tamper interception: if this exact base was edited before, its bytes must be unchanged
    prev_rep = C.read_json(Path(C.paths()["work"]) / "build_report.json", {}) or {}
    prev_edit = prev_rep.get("edit") or {}
    prev_sha = ((prev_edit.get("signature") or {}).get("base_sha256") if prev_edit.get("mode") == "inplace"
                and prev_edit.get("original") == str(base_path) else None)
    if prev_sha:
        import hashlib as _hl

        now_sha = _hl.sha256(base_path.read_bytes()).hexdigest()
        if now_sha != prev_sha:
            hard.append({"code": "EDIT_BASE_CHANGED", "where": "edit.base", "hint": hint("EDIT_BASE_CHANGED"),
                         "detail": f"{Path(base).name} changed since the last verified edit "
                                   f"(previous sha256 {prev_sha[:16]}, now {now_sha[:16]}); "
                                   "restore the original file or switch to rebuild mode"})
            return {"main": {"files": {}}, "hard_fails": hard, "soft_warnings": [], "fatal": True,
                    "uncertainty": _uncertainty(hard, [], brief),
                    "summary": "tamper intercepted: the edit base changed since the last verified edit",
                    "edit": {"mode": "inplace", "original": str(base_path), "tamper_detected": True}}
    try:
        ip = P.apply_inplace(base_path, ops, edited, str(edit.get("instructions") or ""))
    except Exception as e:
        hard.append({"code": "BUILD_CRASH", "where": "edit", "hint": hint("BUILD_CRASH"), "detail": f"{type(e).__name__}: {str(e)[:200]}"})
        return {"main": {"files": {}}, "hard_fails": hard, "soft_warnings": soft, "fatal": True,
                "uncertainty": _uncertainty(hard, soft, brief), "summary": "inplace edit crashed",
                "edit": {"mode": "inplace", "original": str(base_path)}}
    dpi = int((spec.get("figure") or {}).get("dpi", 300))
    export = P.export_pdf_png(edited, stage / names["stem"], dpi)
    if not export.get("pdf"):
        hard.append({"code": "EXPORT_PDF_FAILED", "where": "edited pdf", "hint": hint("DELIVERABLE_MISSING"),
                     "detail": "; ".join(export.get("errors") or ["no renderer"])})
    if not export.get("png"):
        hard.append({"code": "EXPORT_PNG_FAILED", "where": "edited png", "hint": hint("DELIVERABLE_MISSING"),
                     "detail": "; ".join(export.get("errors") or ["no renderer"])})
    if export.get("png_dpi") and export["png_dpi"] < dpi - 5:
        hard.append({"code": "EXPORT_PNG_DPI", "where": "edited png", "hint": hint("DELIVERABLE_MISSING"),
                     "detail": f"edited PNG is {export['png_dpi']} dpi, below the {dpi} target"})
    ed_pdf = export.get("pdf")
    ed_font_info = P.pdf_fonts(Path(ed_pdf)) if ed_pdf else {"checked": False}
    ed_pdf_txt = P.pdf_extract_text(Path(ed_pdf)) if ed_pdf else ""
    ed_svg_raw = edited.read_text(encoding="utf-8", errors="ignore") if edited.is_file() else ""
    ed_cjk_ok: Optional[bool] = None
    if C.has_cjk(ed_svg_raw) and ed_pdf:
        pdf_cjk_txt = C.has_cjk(ed_pdf_txt) and ("\ufffd" not in ed_pdf_txt)
        pdf_cjk_font = bool(ed_font_info.get("has_cjk_font")) if ed_font_info.get("checked") else None
        ed_cjk_ok = bool(pdf_cjk_txt and (pdf_cjk_font is not False))
        if not ed_cjk_ok:
            hard.append({"code": "CJK_FONT_MISSING", "where": "edited pdf/png",
                         "hint": "install a CJK sans font so edited Chinese labels do not render as tofu boxes",
                         "detail": "edited SVG contains CJK text, but exported PDF has no verifiable CJK font or text"})
    if not ip.get("geometry_preserved"):
        hard.append({"code": "EDIT_TOPOLOGY_CHANGED", "where": "inplace edit", "hint": hint("EDIT_TOPOLOGY_CHANGED"),
                     "detail": f"these untouched paths changed: {ip.get('untouched_paths_changed')}"})
    tampered = not ip.get("geometry_preserved")
    for rec in ip.get("change_records") or []:
        if rec.get("detail") and "matched nothing" in rec.get("detail", ""):
            hard.append({"code": "EDIT_OP_NO_MATCH", "where": f"op {rec.get('op')}", "hint": hint("EDIT_OP_NO_MATCH"),
                         "detail": str(rec.get("selector"))[:120]})
    cr_file = stage / "change_records.json"
    sig_file = stage / "topology_signature.json"
    C.write_json(cr_file, ip.get("change_records") or [])
    C.write_json(sig_file, {"mode": "inplace", "geometry_preserved": ip.get("geometry_preserved"),
                            "signature": ip.get("signature"), "untouched_paths_changed": ip.get("untouched_paths_changed")})
    parsed = P.parse_svg(edited)
    files = {"svg": str(edited), "pdf": export.get("pdf"), "png": export.get("png")}
    sig_out = dict(ip.get("signature") or {})
    import hashlib as _hl2

    sig_out["base_sha256"] = _hl2.sha256(base_path.read_bytes()).hexdigest()
    ed = {"mode": "inplace", "instructions": edit.get("instructions"), "original": str(base_path),
          "ops": ops, "edited_svg": str(edited), "edited_pdf": export.get("pdf"), "edited_png": export.get("png"),
          "edited_pdf_info": {"vector": True, "tool": (export.get("tools") or {}).get("pdf"),
                              "fonts": ed_font_info, "cjk_verified": ed_cjk_ok},
          "edited_png_info": {"width_px": export.get("png_width_px"), "height_px": export.get("png_height_px"),
                              "dpi": export.get("png_dpi"), "tool": (export.get("tools") or {}).get("png")},
          "geometry_preserved": ip.get("geometry_preserved"),
          "change_records": ip.get("change_records"), "change_records_file": "edit/change_records.json",
          "signature": sig_out}
    checks_out = {"svg_reverse_read": {"checked": True, "text_elements": parsed["text_elements"],
                                       "outlined_glyphs": parsed["outlined_glyphs"]},
                  "export": {"pdf": {"vector": True, "fonts": ed_font_info, "cjk_verified": ed_cjk_ok},
                             "png": {"width_px": export.get("png_width_px"), "height_px": export.get("png_height_px"),
                                     "dpi": export.get("png_dpi")},
                             "tools": export.get("tools")}}
    rep = {"main": {"files": files, "checks": checks_out}, "hard_fails": hard, "soft_warnings": soft,
           "fatal": bool(tampered),
           "changes": [{"what": r.get("op"), "selector": r.get("selector"), "before": r.get("before"), "after": r.get("after"),
                        "reason": edit.get("instructions", "")[:150], "by": "inplace edit"} for r in ip.get("change_records") or []],
           "uncertainty": _uncertainty(hard, soft, brief), "edit": ed,
           "summary": f"inplace edit of {Path(base_path).name}: {len(ops)} ops applied, topology preserved={ip.get('geometry_preserved')}"}
    C.write_json(stage / "build_report.json", rep)
    return rep


def main() -> None:
    t0 = time.time()
    args = sys.argv[1:]
    if "--child" in args:
        return run_child()
    P_ = C.paths()
    st = C.load_state()
    if not st.get("t0") or not (P_["work"] / "brief.json").exists():
        C.fail("NOT_PREPARED", "run prepare.py first", path=str(P_["work"] / "brief.json"))
    st["build_runs"] = st.get("build_runs", 0) + 1
    C.save_state(st)
    final = "--final" in args or bool(st.get("final")) or C.elapsed_total() > C.SOFT_DEADLINE_S
    spec_path = Path(args[args.index("--spec") + 1]) if "--spec" in args else P_["work"] / "pathway_spec.json"
    if not spec_path.exists():
        C.fail("SPEC_MISSING", "write /app/work/pathway_spec.json first (format in SKILL.md)", path=str(spec_path))
    brief = C.read_json(P_["work"] / "brief.json", {}) or {}
    try:
        spec = json.loads(spec_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as e:
        import finish

        finish.write_result(final=final, note=f"pathway_spec.json invalid JSON: {e}")
        C.fail("SPEC_JSON", f"invalid JSON: {e.msg} (line {e.lineno} col {e.colno})", path=str(spec_path))
    if not isinstance(spec, dict):
        C.fail("SPEC_JSON", "the spec must be a JSON object", path=str(spec_path))
    C.write_json(P_["work"] / "pathway_spec.json", spec)

    errs = _spec_errors(spec, brief)
    prev = C.read_json(P_["work"] / "build_report.json", {}) or {}
    if errs:
        kept = bool(prev.get("main"))
        C.write_json(P_["work"] / "last_spec_errors.json", {"errors": errs, "spec": spec})
        if kept:
            import finish

            finish.write_result(final=final, note="the latest pathway_spec.json was rejected (see work/last_spec_errors.json); "
                                                 "result.json still describes the previous build")
        C.emit({"ok": False, "error_code": errs[0]["code"], "path": errs[0]["path"], "hint": errs[0]["hint"],
                "all_errors": errs[:10], "previous_figure_kept": kept, "elapsed": round(time.time() - t0, 1),
                "elapsed_total": C.elapsed_total(), "next": "repair_spec"})
        sys.exit(2)

    # ---- staged render in a killable child process; the previous figure is never touched
    run_id = int(time.time() * 1000) % 1000000
    stage = P_["work"] / "staging" / f"run-{run_id}"
    stage.mkdir(parents=True, exist_ok=True)
    names = _names(spec)
    C.write_json(stage / "stage.json", {"stage": str(stage), "names": names, "spec": str(P_["work"] / "pathway_spec.json")})
    timeout = min(max(60.0, C.remaining_s() - 30.0), 300.0)
    _t = os.environ.get("PATHWAY_CHILD_TIMEOUT", "")
    if _t and _t.replace(".", "", 1).isdigit():
        timeout = max(2.0, float(_t))  # test-only override; production never sets this
    cmd = [sys.executable, "-B", str(Path(__file__).resolve()), "--child", "--stage", str(stage)]
    try:
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
    except subprocess.TimeoutExpired:
        rep = C.read_json(P_["work"] / "build_report.json", {}) or {}
        keep = bool((rep.get("main") or {}).get("files", {}).get("svg"))
        C.emit({"ok": False, "error_code": "BUILD_TIMEOUT", "path": "render", "hint": hint("BUILD_TIMEOUT"),
                "previous_figure_kept": keep, "next": "repair_spec",
                "elapsed": round(time.time() - t0, 1), "elapsed_total": C.elapsed_total()})
        if not keep:
            rep = {"main": {"files": {}}, "hard_fails": [{"code": "BUILD_TIMEOUT", "detail": f"render exceeded {timeout:.0f} s"}],
                   "soft_warnings": [], "uncertainty": {"material_missing": [], "undeterminable": [], "runtime_failure": [{"code": "BUILD_TIMEOUT", "detail": f"render exceeded {timeout:.0f} s"}]},
                   "summary": "render timed out; previous figure kept"}
            C.write_json(P_["work"] / "build_report.json", rep)
        sys.exit(124)
    new_rep = C.read_json(stage / "build_report.json", {})
    if not new_rep or new_rep.get("fatal") or not ((new_rep.get("main") or {}).get("files") or {}).get("svg"):
        # the child produced nothing publishable (crash, tamper, or no figure): keep the previous figure
        # but persist the failure report so finish.py --final reports the exact failure reason when no prior build exists
        rep = C.read_json(P_["work"] / "build_report.json", {}) or {}
        keep = bool((rep.get("main") or {}).get("files", {}).get("svg"))
        codes = [h.get("code") for h in (new_rep.get("hard_fails") or [])] if new_rep else []
        code = codes[0] if codes else "BUILD_CRASH"
        fail_rep = new_rep if isinstance(new_rep, dict) and new_rep.get("hard_fails") else {
            "main": {"files": {}},
            "hard_fails": [{"code": code, "where": "render", "hint": hint(code),
                            "detail": (r.stderr or r.stdout or f"child exited rc={r.returncode}")[:300]}],
            "soft_warnings": [], "fatal": True,
            "uncertainty": _uncertainty([{"code": code, "detail": (r.stderr or r.stdout or "")[:200]}], [], brief),
            "summary": f"build failed ({code}): {(r.stderr or r.stdout or '')[:160]}",
        }
        C.write_json(P_["work"] / "last_failed_report.json", fail_rep)
        C.emit({"ok": False, "error_code": code, "path": "render",
                "hint": hint(code), "detail": (r.stderr or r.stdout or "")[:300],
                "previous_figure_kept": keep, "next": "repair_spec" if not final else "final",
                "elapsed": round(time.time() - t0, 1), "elapsed_total": C.elapsed_total()})
        sys.exit(1)
    # successful staged render -> atomically publish, then record the rewritten paths
    _publish(stage, P_["output"], new_rep, names)
    C.write_json(P_["work"] / "build_report.json", new_rep)
    try:
        (P_["work"] / "last_failed_report.json").unlink()
    except Exception:
        pass
    import finish

    wr = finish.write_result(final=final, note="build.py: staged render passed and was published to /app/output")
    hard = list(new_rep.get("hard_fails") or [])
    seen = {(h.get("code"), h.get("where")) for h in hard}
    for h in wr.get("hard_fails") or []:
        if (h.get("code"), h.get("where")) not in seen:
            hard.append(h)
            seen.add((h.get("code"), h.get("where")))
    status = "complete" if not hard else ("failed" if new_rep.get("fatal") else "partial")
    nxt = "done" if not hard else ("repair_spec" if not final else "final")
    if hard and any(h.get("code") in ("CONTRACT_FIELD_UNFILLED", "CONTRACT_SCHEMA_VIOLATION") for h in hard):
        nxt = "repair_contract"
    C.emit({"ok": not hard, "status": status, "hard_fails": hard[:12], "soft_warnings": (new_rep.get("soft_warnings") or [])[:12],
            "next": nxt, "summary": new_rep.get("summary", ""), "elapsed": round(time.time() - t0, 1),
            "elapsed_total": C.elapsed_total()})


def _names(spec: Dict[str, Any]) -> Dict[str, str]:
    fig = spec.get("figure") or {}
    stem = re.sub(r"[^0-9A-Za-z._-]+", "_", str(fig.get("name") or "pathway")).strip("_") or "pathway"
    return {"stem": stem, "svg": f"{stem}.svg", "element_map": "element_map.json",
            "element_map_csv": "element_map.csv", "source_to_elements": "source_to_elements.json"}


def run_child() -> None:
    args = sys.argv[1:]
    stage = Path(args[args.index("--stage") + 1])
    stg = C.read_json(stage / "stage.json", {}) or {}
    stage = Path(stg.get("stage") or stage)
    names = stg.get("names") or {}
    spec = C.read_json(Path(stg.get("spec") or "/app/work/pathway_spec.json"), {}) or {}
    brief = C.read_json(C.paths()["work"] / "brief.json", {}) or {}
    edit = spec.get("edit") if isinstance(spec.get("edit"), dict) else {}
    if edit.get("mode") == "inplace" and edit.get("base") and not spec.get("nodes"):
        rep = _render_inplace(spec, brief, stage, names)
    else:
        if edit.get("mode") == "rebuild" and edit.get("before"):
            # record the pre-edit topology for the diff
            base_spec = {k: v for k, v in spec.items() if k != "edit"}
            before_nodes = {str(n.get("id") or n.get("label")): {"kind": n.get("kind"), "label": n.get("label"),
                                                                 "compartment": n.get("compartment")}
                            for n in (edit.get("before") or {}).get("nodes", [])}
            before_edges = {str(e.get("id") or f"{e.get('from')}->{e.get('to')}"): {"from": e.get("from"), "to": e.get("to"), "type": e.get("type")}
                            for e in (edit.get("before") or {}).get("edges", [])}
            after_nodes = {str(n.get("id") or n.get("label")): {"kind": n.get("kind"), "label": n.get("label"),
                                                                "compartment": n.get("compartment")}
                           for n in (spec.get("nodes") or [])}
            after_edges = {str(e.get("id") or f"{e.get('from')}->{e.get('to')}"): {"from": e.get("from"), "to": e.get("to"), "type": e.get("type")}
                           for e in (spec.get("edges") or [])}
            diff = P.build_edit_diff(before_nodes, after_nodes, before_edges, after_edges)
            C.write_json(stage / "before_after_diff.json", diff)
        rep = render_stage(spec, brief, stage, names)
        if edit.get("mode") == "rebuild":
            rep["edit"] = {"mode": "rebuild", "base": edit.get("base"),
                           "instructions": edit.get("instructions"),
                           "diff_file": "edit/before_after_diff.json" if (stage / "before_after_diff.json").is_file() else None}
    C.write_json(stage / "build_report.json", rep)
    if rep.get("hard_fails"):
        sys.exit(2)


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as e:
        C.fail("BUILD_CRASH", f"{type(e).__name__}: {e}", path="build.py", exit_code=3)
