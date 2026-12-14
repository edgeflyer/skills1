#!/usr/bin/env python3
"""Step 2: read /app/work/route_spec.json, validate it against the material, render the
editable SVG (apparatus / process / roadmap) in a staging directory, export a vector PDF
(page = figure size) + >=300 DPI PNG, re-read the SVG independently, inspect the pixels,
bind every unit / connector / phase / inset to its source span or cell, prove a clean
rerun (identical SHA-256), and only then atomically replace /app/output. A rejected spec,
a render timeout or a crash never touches the previous good figure.

Also runs in-place edits of a supplied (third-party) SVG: edit.mode = "inplace".

Usage: python3 build.py [--final] [--spec path]
Final stdout line: {"ok":..,"status":"complete|partial|failed","hard_fails":[..],"next":"done|repair_spec|repair_contract|final"}
"""
from __future__ import annotations

import csv
import hashlib
import json
import math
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
import diagram_svg as D  # noqa: E402
import svg_io as S  # noqa: E402

SKILL_VERSION = "1.0.0"
SPEC_NAME = "route_spec.json"
UNCERTAIN = ("inferred", "uncertain", "putative", "unknown")
CERTAINTIES = ("confirmed", "stated", "explicit") + UNCERTAIN
EDIT_OPS = ("relabel", "recolor", "style", "restyle", "font", "set_font", "set_attr", "delete", "reverse_arrow",
            "flip_flow", "add_label", "add_callout")

HINTS = {
    "SPEC_JSON": "fix the JSON syntax of /app/work/route_spec.json (python3 -m json.tool shows the line)",
    "SPEC_SHAPE": "see the route_spec.json example in SKILL.md (figure.name, figure.mode, numeric width_mm, nodes[])",
    "NUMBER_INVALID": "write a plain number (180 or 180.5), not '180mm', '1,80', true or NaN",
    "NODE_ID_DUPLICATE": "every nodes[].id must be unique",
    "EDGE_ID_DUPLICATE": "edge ids must be unique and differ from node ids; drop the id to get one assigned",
    "LABEL_DUPLICATE": "two units carry the same label: distinguish same-type units (Valve V1 / Valve V2, Pump P1 / P2) as the source does",
    "EDGE_ENDPOINT_MISSING": "edges[].from/.to must be ids that exist in the same nodes[] list (inset edges: in that inset's nodes[])",
    "EDGE_FLOW_INVALID": "flow must be material | energy | information | waste | sequence | dependency (Chinese aliases: 物料/能量/信息/废液/流程/依赖)",
    "CERTAINTY_INVALID": "certainty must be confirmed or inferred (uncertain/putative also accepted)",
    "STEP_NUMBER_DUPLICATE": "process steps must carry unique numbers (no): renumber them in source order",
    "PHASE_UNKNOWN": "roadmap nodes[].phase must be one of phases[].id",
    "PHASE_MISSING": "with phases[] declared, every roadmap node needs a phase",
    "INSET_FOCUS_UNKNOWN": "insets[].focus must list ids of units drawn in the overview",
    "INSET_EMPTY": "an inset needs its own nodes[] (the magnified internal structure); delete it otherwise",
    "SOURCE_REF_NOT_FOUND": "cite a span id printed by prepare.py (paper_xxxxxxxx:p3-s04), a task:<line>, a table cell (S1!B4) or a verbatim quote (>=12 chars); never invent one",
    "EDIT_BASE_NOT_FOUND": "edit.base must be a file under /input (or its basename)",
    "EDIT_OP_INVALID": "edit.ops[].op must be one of: " + ", ".join(EDIT_OPS),
    "EDIT_BASE_CHANGED": "the SVG you are editing changed since the last verified edit - restore the original file or use rebuild mode; the previous figure is kept",
    "EDIT_TOPOLOGY_CHANGED": "inplace ops must not move/delete/redraw elements outside the selector; use rebuild mode to change topology",
    "EDIT_OP_NO_MATCH": "the selector matched nothing; copy text/index/stroke exactly from prepare's 'text'/'conn' lines",
    "EDIT_OP_FAILED": "the op matched but could not be applied (see detail); fix the op or switch to edit.mode rebuild",
    "EDGE_CROSSES_NODE": "a connector crosses a unit: try figure.direction TB<->LR, figure.wrap true/false, or give the crossing unit an explicit col/row",
    "NODE_OVERLAP": "raise figure.width_mm or set figure.wrap true; explicit col/row on two units must differ",
    "TEXT_OUT_OF_CANVAS": "shorten the label or raise figure.width_mm",
    "LEGEND_STYLE_MISMATCH": "do not override stroke/dash per edge; the legend is generated from resources/flow_styles.json",
    "INSET_CALLOUT_MISMATCH": "insets[].focus must name units of the overview; the magnifier box is drawn around them",
    "CONTRACT_FIELD_UNFILLED": "add these keys to route_spec.json -> contract_values with real content, then run finish.py (no re-render)",
    "CONTRACT_SCHEMA_VIOLATION": "result.json does not satisfy the contract schema; fix contract_values, then run finish.py",
    "DELIVERABLE_MISSING": "re-run build.py; if the container lacks every SVG renderer the PDF/PNG stay missing and are reported honestly",
    "BUILD_TIMEOUT": "the render exceeded the hard timeout; simplify the spec (fewer units/edges) and rerun; the previous figure is kept",
    "BUILD_CRASH": "the render process crashed; read the detail, fix the spec and rerun; the previous figure is kept",
    "PDF_GLYPH_MISSING": "write the character another way in the label (e.g. '°C' for '℃', 'u' is not 'µ': keep µ, it is "
                         "in every font) and rerun build.py",
    "EDIT_ARROWHEAD_NOT_FOUND": "reverse_arrow found no marker and no arrowhead shape at the connector's end, so the drawn "
                                "direction did not change: check the conn selector (stroke + index) or redraw it in rebuild mode",
    "PNG_TEXT_MISSING": "no TrueType font file exists for the PNG renderer: report it (status stays honest); do not install packages",
    "CJK_FONT_MISSING": "install a CJK sans font (Noto Sans CJK SC / WenQuanYi / PingFang SC) or switch labels to English",
    "NOT_BUILT": "run prepare.py once, then build.py",
}


def hint(code: str) -> str:
    return HINTS.get(code, "fix the reported path and rerun build.py")


def _err(code: str, path: str, detail: str) -> Dict[str, Any]:
    return {"code": code, "path": path, "hint": hint(code), "detail": detail}


# --------------------------------------------------------------------------- strict numbers
_NUM_RE = re.compile(r"^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$")


def strict_num(v: Any) -> Optional[float]:
    """Plain finite numbers only: bool, '180mm', '1,8', NaN and inf are rejected."""
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v) if math.isfinite(float(v)) else None
    if isinstance(v, str) and _NUM_RE.match(v.strip()):
        f = float(v.strip())
        return f if math.isfinite(f) else None
    return None


# --------------------------------------------------------------------------- normalisation
def _mode(spec: Dict[str, Any]) -> str:
    m = str((spec.get("figure") or {}).get("mode") or "apparatus").strip().lower()
    return {"apparatus_diagram": "apparatus", "setup": "apparatus", "device": "apparatus", "装置": "apparatus",
            "flow": "process", "flowchart": "process", "workflow": "process", "流程": "process",
            "route": "roadmap", "technical_route": "roadmap", "技术路线": "roadmap"}.get(m, m)


def normalize_spec(spec: Dict[str, Any]) -> Tuple[Dict[str, Any], List[Dict[str, Any]]]:
    """Deterministic, recorded clean-ups: numeric strings -> numbers, mode aliases,
    process steps numbered in flow order when the model left them unnumbered."""
    spec = json.loads(json.dumps(spec))
    changes: List[Dict[str, Any]] = []
    if not isinstance(spec.get("figure"), dict):
        spec["figure"] = {}
    fig = spec["figure"]
    for k in ("width_mm", "height_mm", "dpi"):
        if isinstance(fig.get(k), str) and strict_num(fig[k]) is not None:
            changes.append({"what": f"figure.{k}", "detail": f"'{fig[k]}' read as number", "by": "normalize"})
            fig[k] = strict_num(fig[k])
    m = _mode(spec)
    if m != str(fig.get("mode") or ""):
        fig["mode"] = m
    inplace = isinstance(spec.get("edit"), dict) and spec["edit"].get("mode") == "inplace"
    if fig.get("width_mm") in (None, "") and not inplace:
        fig["width_mm"] = 180
        changes.append({"what": "figure.width_mm", "detail": "not given: 180 mm (full page width) used", "by": "normalize"})
    if not str(fig.get("name") or "").strip():
        stem = re.sub(r"[^0-9a-z]+", "_", str(fig.get("title") or "").lower()).strip("_")[:40] or f"{m}_figure"
        fig["name"] = stem
        changes.append({"what": "figure.name", "detail": f"not given: '{stem}' used", "by": "normalize"})
    nodes = [n for n in spec.get("nodes") or [] if isinstance(n, dict)]
    for n in nodes:
        if n.get("id") is None and n.get("label"):
            n["id"] = str(n["label"])
        n["id"] = str(n.get("id")) if n.get("id") is not None else n.get("id")
        if isinstance(n.get("no"), (int, float)) and not isinstance(n.get("no"), bool):
            n["no"] = str(int(n["no"])) if float(n["no"]).is_integer() else str(n["no"])
    # parallel connectors between the same two units (a feed and a signal A->B) need their own identity
    seen_keys: Dict[str, int] = {}
    groups = [spec.get("edges") or []] + [(ins.get("edges") or []) for ins in spec.get("insets") or [] if isinstance(ins, dict)]
    for grp in groups:
        for e in grp:
            if not isinstance(e, dict):
                continue
            if e.get("id") is not None:
                seen_keys[str(e["id"])] = seen_keys.get(str(e["id"]), 0) + 1
    for grp in groups:
        for e in grp:
            if not isinstance(e, dict) or e.get("id") is not None:
                continue
            k = f"{e.get('from')}->{e.get('to')}"
            seen_keys[k] = seen_keys.get(k, 0) + 1
            if seen_keys[k] > 1:
                nn = seen_keys[k]
                while f"{k}#{nn}" in seen_keys:      # never reuse an id that the spec gives explicitly
                    nn += 1
                e["id"] = f"{k}#{nn}"
                seen_keys[e["id"]] = 1
                changes.append({"what": f"edge {k}", "detail": f"parallel connector given id '{e['id']}'", "by": "normalize"})
    if m == "process":
        unnumbered = ("start", "end", "data", "output", "input", "waste", "product", "collector")
        need = [n for n in nodes if not str(n.get("no") or "").strip() and str(n.get("kind") or "step") not in unnumbered]
        if need and not any(str(n.get("no") or "").strip() for n in nodes):
            order = _flow_order(nodes, spec.get("edges") or [])
            k = 0
            for v in order:
                n = next(x for x in nodes if x.get("id") == v)
                if str(n.get("kind") or "step") in unnumbered:
                    continue
                k += 1
                n["no"] = str(k)
                n["no_generated"] = True     # the legend must not claim these numbers come from the source
            changes.append({"what": "step numbers", "detail": f"{k} process steps numbered 1..{k} in flow order (loops excluded)",
                            "by": "normalize"})
    return spec, changes


def _flow_order(nodes: List[Dict[str, Any]], edges: List[Any]) -> List[str]:
    ids = [str(n.get("id")) for n in nodes]
    succ: Dict[str, List[str]] = {i: [] for i in ids}
    indeg = {i: 0 for i in ids}
    for e in edges:
        if not isinstance(e, dict) or D.is_loop(e):
            continue
        a, b = str(e.get("from")), str(e.get("to"))
        if a in succ and b in indeg and a != b:
            succ[a].append(b)
            indeg[b] += 1
    order: List[str] = []
    ready = [i for i in ids if indeg[i] == 0]
    while ready:
        v = ready.pop(0)
        order.append(v)
        for w in succ[v]:
            indeg[w] -= 1
            if indeg[w] == 0:
                ready.append(w)
    order += [i for i in ids if i not in order]  # residual cycle: keep declaration order
    return order


# --------------------------------------------------------------------------- validation
def _spec_errors(spec: Dict[str, Any]) -> List[Dict[str, Any]]:
    errs: List[Dict[str, Any]] = []
    fig = spec.get("figure") if isinstance(spec.get("figure"), dict) else {}
    edit = spec.get("edit") if isinstance(spec.get("edit"), dict) else {}
    if not str(fig.get("name") or "").strip():
        errs.append(_err("SPEC_SHAPE", "figure.name", "a file name stem is required"))
    w = strict_num(fig.get("width_mm"))
    if fig.get("width_mm") is not None and w is None:
        errs.append(_err("NUMBER_INVALID", "figure.width_mm", f"{fig.get('width_mm')!r} is not a plain number"))
    elif fig.get("width_mm") is None and edit.get("mode") != "inplace":
        errs.append(_err("SPEC_SHAPE", "figure.width_mm", "width_mm is required (e.g. 180 single page width)"))
    elif w is not None and not (40 <= w <= 600):
        errs.append(_err("SPEC_SHAPE", "figure.width_mm", "width_mm must be between 40 and 600"))
    if fig.get("height_mm") not in (None, 0):
        h = strict_num(fig.get("height_mm"))
        if h is None:
            errs.append(_err("NUMBER_INVALID", "figure.height_mm", f"{fig.get('height_mm')!r} is not a plain number"))
        elif h and not (40 <= h <= 900):
            errs.append(_err("SPEC_SHAPE", "figure.height_mm", "height_mm must be 0 (auto) or between 40 and 900"))
    if fig.get("dpi") is not None and (strict_num(fig.get("dpi")) is None or not (150 <= float(strict_num(fig.get("dpi")) or 0) <= 1200)):
        errs.append(_err("NUMBER_INVALID", "figure.dpi", "dpi must be a number between 150 and 1200 (default 300)"))
    mode = _mode(spec)
    if mode not in D.MODES:
        errs.append(_err("SPEC_SHAPE", "figure.mode", f"'{mode}' is not one of {list(D.MODES)}"))
    if str(fig.get("direction") or "LR").upper() not in ("LR", "TB", "TD", "VERTICAL", "HORIZONTAL"):
        errs.append(_err("SPEC_SHAPE", "figure.direction", "direction is LR or TB"))
    if edit.get("mode") == "inplace":
        if not str(edit.get("base") or "").strip():
            errs.append(_err("EDIT_BASE_NOT_FOUND", "edit.base", "inplace edits need the supplied SVG file name"))
        ops = edit.get("ops")
        if not isinstance(ops, list) or not ops:
            errs.append(_err("EDIT_OP_INVALID", "edit.ops", "inplace edits need a non-empty ops[] list"))
        else:
            for i, op in enumerate(ops):
                if not isinstance(op, dict) or str(op.get("op") or "") not in EDIT_OPS:
                    errs.append(_err("EDIT_OP_INVALID", f"edit.ops[{i}].op", f"{(op or {}).get('op') if isinstance(op, dict) else op!r}"))
        if not spec.get("nodes"):
            return errs
    nodes = spec.get("nodes")
    if not isinstance(nodes, list) or not [n for n in nodes if isinstance(n, dict)]:
        errs.append(_err("SPEC_SHAPE", "nodes", "nodes[] must be a non-empty list of objects"))
        return errs
    errs += _graph_errors(nodes, spec.get("edges") or [], mode, "")
    if mode == "roadmap":
        ph_ids = [str(p.get("id")) for p in spec.get("phases") or [] if isinstance(p, dict) and p.get("id") is not None]
        for i, n in enumerate(nodes):
            if not isinstance(n, dict):
                continue
            ph = str(n.get("phase") or "")
            if ph_ids and not ph:
                errs.append(_err("PHASE_MISSING", f"nodes[{i}].phase", f"node '{n.get('id')}' has no phase"))
            elif ph_ids and ph not in ph_ids:
                errs.append(_err("PHASE_UNKNOWN", f"nodes[{i}].phase", f"'{ph}' not in {ph_ids}"))
    if mode == "process":
        nos: Dict[str, str] = {}
        for i, n in enumerate(nodes):
            if isinstance(n, dict) and str(n.get("no") or "").strip():
                k = str(n["no"]).strip()
                if k in nos:
                    errs.append(_err("STEP_NUMBER_DUPLICATE", f"nodes[{i}].no", f"step {k} used by '{nos[k]}' and '{n.get('id')}'"))
                nos[k] = str(n.get("id"))
    main_ids = {str(n.get("id")) for n in nodes if isinstance(n, dict)}
    for j, ins in enumerate(spec.get("insets") or []):
        if not isinstance(ins, dict):
            continue
        foc = [str(f) for f in ins.get("focus") or []]
        if not foc or any(f not in main_ids for f in foc):
            errs.append(_err("INSET_FOCUS_UNKNOWN", f"insets[{j}].focus", f"{foc} vs overview ids"))
        if not [n for n in ins.get("nodes") or [] if isinstance(n, dict)]:
            errs.append(_err("INSET_EMPTY", f"insets[{j}].nodes", "inset without internal units"))
        else:
            errs += _graph_errors(ins.get("nodes") or [], ins.get("edges") or [], "apparatus", f"insets[{j}].")
    return errs


def _graph_errors(nodes: List[Any], edges: List[Any], mode: str, pre: str) -> List[Dict[str, Any]]:
    errs: List[Dict[str, Any]] = []
    ids: List[str] = []
    labels: Dict[str, str] = {}
    for i, n in enumerate(nodes):
        if not isinstance(n, dict):
            errs.append(_err("SPEC_SHAPE", f"{pre}nodes[{i}]", "must be an object"))
            continue
        nid = str(n.get("id") if n.get("id") is not None else "").strip()
        if not nid:
            errs.append(_err("SPEC_SHAPE", f"{pre}nodes[{i}].id", "id is required"))
            continue
        if nid in ids:
            errs.append(_err("NODE_ID_DUPLICATE", f"{pre}nodes[{i}].id", f"'{nid}' repeated"))
        ids.append(nid)
        lab = re.sub(r"\s+", " ", str(n.get("label") or nid)).strip().lower()
        if mode in ("apparatus", "process") and lab in labels and labels[lab] != nid:
            errs.append(_err("LABEL_DUPLICATE", f"{pre}nodes[{i}].label", f"'{n.get('label')}' also used by '{labels[lab]}'"))
        labels.setdefault(lab, nid)
        cert = str(n.get("certainty") or "confirmed").lower()
        if cert not in CERTAINTIES:
            errs.append(_err("CERTAINTY_INVALID", f"{pre}nodes[{i}].certainty", f"'{cert}'"))
    edge_ids: Dict[str, int] = {}
    for i, e in enumerate(edges):
        if not isinstance(e, dict):
            errs.append(_err("SPEC_SHAPE", f"{pre}edges[{i}]", "must be an object"))
            continue
        if e.get("id") is not None:
            eid = str(e["id"])
            if eid in edge_ids or eid in ids:
                errs.append(_err("EDGE_ID_DUPLICATE", f"{pre}edges[{i}].id",
                                 f"'{eid}' is already used by " + (f"edges[{edge_ids[eid]}]" if eid in edge_ids else "a node")))
            edge_ids.setdefault(eid, i)
        for end in ("from", "to"):
            if str(e.get(end)) not in ids:
                errs.append(_err("EDGE_ENDPOINT_MISSING", f"{pre}edges[{i}].{end}", f"'{e.get(end)}' is not a node id"))
        raw = e.get("flow") if e.get("flow") is not None else e.get("type")
        if not D.flow_known(raw):
            errs.append(_err("EDGE_FLOW_INVALID", f"{pre}edges[{i}].flow", f"'{raw}'"))
        cert = str(e.get("certainty") or "confirmed").lower()
        if cert not in CERTAINTIES:
            errs.append(_err("CERTAINTY_INVALID", f"{pre}edges[{i}].certainty", f"'{cert}'"))
    return errs


# --------------------------------------------------------------------------- source binding
def _span_lookup(brief: Dict[str, Any]) -> Tuple[Dict[str, Dict[str, Any]], bool]:
    cat_path = brief.get("span_catalog")
    lookup: Dict[str, Dict[str, Any]] = {}
    if cat_path and Path(cat_path).is_file():
        raw = Path(cat_path).read_text(encoding="utf-8")
        items: List[Any] = []
        try:
            items = json.loads(raw) if raw.strip().startswith("[") else [json.loads(l) for l in raw.splitlines() if l.strip()]
        except Exception:
            items = []
        for s in items:
            if isinstance(s, dict) and s.get("span_id"):
                lookup[s["span_id"]] = {"text": s.get("text", ""), "file": s.get("file", "task.md" if str(s["span_id"]).startswith("task:") else ""),
                                        "page": s.get("page"), "line": s.get("line")}
    return lookup, bool(lookup)


def norm_frag(s: str) -> str:
    return re.sub(r"\s+", " ", str(s or "")).strip().lower()


def _resolve_one(ref: str, spans: Dict[str, Dict[str, Any]], tables: List[Dict[str, Any]], has_text: bool) -> Dict[str, Any]:
    r = (ref or "").strip()
    if not r:
        return {"ok": False, "kind": "empty", "note": "empty reference"}

    def span(sid: str, note: str = "") -> Dict[str, Any]:
        s = spans[sid]
        out = {"ok": True, "kind": "span", "quoted": s["text"], "file": s["file"], "page": s.get("page"), "span_id": sid}
        if note:
            out["note"] = note
        return out
    if r in spans:
        return span(r)
    m = re.match(r"^(.+?)#(p\d+-s\d+)$", r)
    if m and m.group(2) in spans:
        return span(m.group(2), f"file-qualified {m.group(1)}")
    m2 = re.match(r"^([0-9A-Za-z_.\-]+):(p\d+-s\d+)$", r)
    if m2 and re.search(r"_[0-9a-f]{8}$", m2.group(1)):
        return {"ok": False, "kind": "missing", "note": f"'{r}' is not in prepare's catalog (file tag "
                                                        f"'{m2.group(1)}' does not exist); copy the id prepare printed"}
    if m2:
        base = re.sub(r"_[0-9a-f]{8}$", "", m2.group(1))
        hits = [sid for sid in spans if sid.endswith(":" + m2.group(2))
                and re.sub(r"_[0-9a-f]{8}$", "", sid.rsplit(":", 1)[0]) == base]
        if len(hits) == 1:
            return span(hits[0], f"matched {hits[0]}")
        if len(hits) > 1:
            return {"ok": False, "kind": "missing", "note": f"'{r}' is ambiguous across {len(hits)} files; cite the full id"}
    if re.match(r"^p\d+-s\d+$", r):
        hits = [sid for sid in spans if sid.endswith(":" + r)]
        if len(hits) == 1:
            return span(hits[0], f"matched {hits[0]}")
        if len(hits) > 1:
            return {"ok": False, "kind": "missing", "note": f"'{r}' is ambiguous across {len(hits)} files; qualify it as <file-tag>:{r}"}
    if re.match(r"^(?:[0-9A-Za-z_.\-]+:)?p\d+-s\d+$", r):
        return {"ok": False, "kind": "missing", "note": f"span '{r}' is not in prepare's catalog; cite an id prepare.py printed"}
    if r.startswith("task:"):
        if r in spans:
            return span(r)
        return {"ok": False, "kind": "task", "note": f"'{r}' is not a non-empty line of task.md"}
    cells = C.ref_sheet_cells(tables, r)
    if cells:
        return {"ok": True, "kind": "cells", "cells": cells, "cell": r, "file": cells[0].get("rel"),
                "quoted": " | ".join(f"{c['cell']}={c['raw']}" for c in cells[:6]),
                "quoted_full": " | ".join(f"{c['cell']}={c['raw']}" for c in cells)}   # every cited cell is checked
    if C.parse_range_ref(r) is not None:
        return {"ok": False, "kind": "cells", "note": f"cell ref '{r}' matches no cell of the input tables"}
    frag = norm_frag(r.strip("\"'“”"))
    if len(frag) >= 12:
        for sid, s in spans.items():
            if frag in norm_frag(s.get("text", "")):
                return span(sid, "matched by quoted text")
    if not has_text:
        return {"ok": False, "kind": "missing", "note": "no extractable source text; cite a task:<line> or drop the element"}
    return {"ok": False, "kind": "missing", "note": f"'{r[:80]}' not found in any span, task line or table cell"}


def resolve_sources(v: Any, certainty: str, spans: Dict[str, Dict[str, Any]], tables: List[Dict[str, Any]],
                    has_text: bool) -> Dict[str, Any]:
    refs = D._src_list(v)
    if not refs:
        if certainty in UNCERTAIN:
            return {"ok": True, "kind": "inferred_no_source", "refs": [], "quoted": "", "note": "inferred element without a direct source"}
        return {"ok": False, "kind": "empty", "refs": [], "note": "source is required (span id, task:<line>, cell ref or verbatim quote)"}
    res = [_resolve_one(r, spans, tables, has_text) for r in refs]
    bad = [f"{r}: {x.get('note')}" for r, x in zip(refs, res) if not x.get("ok")]
    first = next((x for x in res if x.get("ok")), {})
    return {"ok": not bad, "kind": first.get("kind") or "missing", "refs": refs, "resolved": res,
            "quoted": " … ".join(x.get("quoted", "")[:400] for x in res if x.get("ok")),
            "quoted_full": " … ".join(x.get("quoted_full") or x.get("quoted", "") for x in res if x.get("ok")),
            "file": first.get("file"), "page": first.get("page"), "span_id": first.get("span_id"),
            "cells": first.get("cells"), "note": "; ".join(bad) if bad else first.get("note")}


_STOP = set("the a an of and or to in on for with by from at as into via is are was were be this that these those using use used "
            "unit device system step stage phase line flow stream section module part inlet outlet".split())
_NUM_TOKEN = re.compile(r"(?<![A-Za-z0-9.\-_/])[-+]?\d+(?:[.,]\d+)?(?![A-Za-z]*\d)")


def _tokens(label: str) -> List[str]:
    out = []
    for w in re.findall(r"[A-Za-z][A-Za-z\-]{2,}", label or ""):
        wl = w.lower()
        if wl not in _STOP:
            out.append(wl[:5] if len(wl) > 5 else wl)
    for run in re.findall(r"[一-鿿]{2,}", label or ""):
        out += [run[i:i + 2] for i in range(len(run) - 1)]
    return out


_SCI = re.compile(r"(\d+(?:[.,]\d+)?)\s*(?:[eE]([-+]?\d+)\b|[×xX*·]\s*10\s*\^?\s*([-+\u2212]?\d+)|[×xX*·]\s*10([\u207b\u207a]?[\u2070\u00b9\u00b2\u00b3\u2074-\u2079]+))")
_SUP = str.maketrans("\u207b\u207a\u2070\u00b9\u00b2\u00b3\u2074\u2075\u2076\u2077\u2078\u2079", "-+0123456789")


def _sci(text: str) -> str:
    """1e-6 / 1.5E-3 / 2×10^-6 / 2×10⁻⁶ written out as plain decimals, so 1e-6 M and 1e-3 M differ."""
    def rep(m: Any) -> str:
        try:
            exp = m.group(2) or (m.group(3) or "").replace("\u2212", "-") or (m.group(4) or "").translate(_SUP)
            v = float(m.group(1).replace(",", ".")) * (10.0 ** int(exp))
        except (ValueError, OverflowError):
            return m.group(0)
        out = f"{v:.15f}".rstrip("0").rstrip(".")
        return out if out not in ("", "0") else m.group(0)
    return _SCI.sub(rep, text or "")


def _same_num(a: float, b: float) -> bool:
    """Equal up to rounding, relative to the size of the numbers: 1e-10 M and 1e-12 M differ."""
    return a == b or abs(a - b) <= 1e-9 * max(abs(a), abs(b))


def _numbers(text: str) -> List[float]:
    vals = []
    text = _sci(text)
    for m in _NUM_TOKEN.finditer(text or ""):
        tok = m.group(0).replace(",", ".")
        try:
            vals.append(float(tok))
        except ValueError:
            pass
    return vals


def _text_checks(kind: str, ident: str, label: str, extra: str, bound: Dict[str, Any],
                 spans: Dict[str, Dict[str, Any]], alt: str = "") -> List[Dict[str, Any]]:
    """Soft lexical + numeric consistency between what is drawn and what is cited."""
    warns: List[Dict[str, Any]] = []
    if not bound.get("ok") or bound.get("kind") == "inferred_no_source":
        return warns
    quoted = bound.get("quoted_full") or bound.get("quoted") or ""   # the whole cited text, not the display excerpt
    ql = quoted.lower()
    quoted_n, label_n, extra_n = _sci(quoted), _sci(label), _sci(extra)
    toks = _tokens(label)
    alt_hit = bool(alt) and (any(t in ql for t in _tokens(alt)) or
                             any(re.search(r"(?<![A-Za-z0-9])" + re.escape(tag) + r"(?![A-Za-z0-9])", quoted)
                                 for tag in re.findall(r"\b[A-Z]{1,4}-?\d{1,3}[a-z]?\b", alt)))
    acr_hit = any(re.search(r"(?<![A-Za-z])" + re.escape(a) + r"(?![a-z])", quoted) for a in re.findall(r"\b[A-Z][A-Z0-9]{1,5}\b", label))
    if toks and bound.get("kind") == "span" and not alt_hit and not acr_hit and not any(t in ql for t in toks):
        warns.append({"code": "SOURCE_LABEL_NOT_IN_SPAN", "where": f"{kind} {ident}",
                      "detail": f"none of the words of '{label[:60]}' occur in the cited text; check the citation"})
    have = _numbers(quoted)
    have_all = _numbers(re.sub(r"[.,]", " ", quoted_n)) + have
    # a value must also keep its unit: '5 W' is not supported by a span that only says '5 mL/min'
    def _units(t: str) -> List[Tuple[float, str]]:
        out_u = []
        for m_ in re.finditer(r"(?<![A-Za-z0-9.])([-+]?\d+(?:[.,]\d+)?)\s?([A-Za-z\u00b0\u00b5\u03bc%][A-Za-z\u00b0\u00b5\u03bc%]*"
                              r"(?:\s?/\s?[A-Za-z\u00b0\u00b5\u03bc%]+)*)", t or ""):
            try:
                out_u.append((float(m_.group(1).replace(",", ".")), re.sub(r"\s", "", m_.group(2).lower()).replace("\u03bc", "\u00b5")))
            except ValueError:
                pass
        return out_u
    q_units = _units(quoted_n)
    for v_, u_ in _units(label_n + " " + extra_n):
        same_v = [uu for vv, uu in q_units if _same_num(vv, v_)]
        if same_v and u_ not in same_v and not any(uu.startswith(u_) or u_.startswith(uu) for uu in same_v):
            warns.append({"code": "VALUE_UNIT_MISMATCH", "where": f"{kind} {ident}",
                          "detail": f"'{v_:g} {u_}' is drawn but the cited text gives {v_:g} with unit(s) {sorted(set(same_v))}"})
    for tok in _NUM_TOKEN.findall(label_n + " " + extra_n):
        try:
            v = float(tok.replace(",", "."))
        except ValueError:
            continue
        if any(_same_num(v, h) for h in have):
            continue
        parts = [x for x in re.split(r"[.,]", tok.lstrip("+-")) if x]
        if len(parts) == 2 and re.fullmatch(r"(19|20)\d\d", parts[0]) and 1 <= int(parts[1]) <= 12 \
                and all(any(_same_num(float(x), h) for h in have_all) for x in parts):
            continue  # a date written with a dot (2026.01 <- 2026年1月); 5.2 is never 5 + 2
        elsewhere = next((sid for sid, s in spans.items() if any(_same_num(v, h) for h in _numbers(s.get("text", "")))), None)
        if elsewhere:
            warns.append({"code": "VALUE_NOT_IN_CITED_SOURCE", "where": f"{kind} {ident}",
                          "detail": f"value {v:g} is not in the cited text but occurs in {elsewhere}; cite that span too"})
        else:
            warns.append({"code": "VALUE_NOT_IN_SOURCE", "where": f"{kind} {ident}",
                          "detail": f"value {v:g} occurs nowhere in the material: remove it or mark it as an assumption"})
    return warns


# --------------------------------------------------------------------------- render + verify (child)
def _export_hard(export: Dict[str, Any], dpi: int, where: str) -> List[Dict[str, Any]]:
    """Hard export failures, read from the final export report (after any PDF retry / PNG redraw)."""
    out: List[Dict[str, Any]] = []
    if export.get("png") and export.get("png_dpi") and export["png_dpi"] < dpi - 5:
        out.append({"code": "EXPORT_PNG_DPI", "where": f"{where}png", "hint": hint("DELIVERABLE_MISSING"),
                    "detail": f"PNG is {export['png_dpi']} dpi, below {dpi} (canvas too large for full resolution)"})
    if export.get("pdf") and export.get("pdf_images_omitted"):
        out.append({"code": "PDF_IMAGES_OMITTED", "where": f"{where}pdf", "hint": hint("PNG_TEXT_MISSING"),
                    "detail": f"{export['pdf_images_omitted']} embedded raster image(s) could not be decoded into the PDF "
                              "(unsupported format, missing file); the SVG keeps them"})
    lost = "".join(sorted({c for c in str(export.get("pdf_missing_glyphs") or "") if not c.isspace() and not C.has_cjk(c)}))
    if export.get("pdf") and lost:
        out.append({"code": "PDF_GLYPH_MISSING", "where": f"{where}pdf", "hint": hint("PDF_GLYPH_MISSING"),
                    "detail": f"no font on this machine has {lost!r}: the PDF and PNG show '?' there"})
    if export.get("png") and export.get("png_images_omitted"):
        out.append({"code": "PNG_IMAGES_OMITTED", "where": f"{where}png", "hint": hint("PNG_TEXT_MISSING"),
                    "detail": f"{export['png_images_omitted']} embedded raster image(s) could not be drawn into the PNG"})
    if export.get("png") and export.get("png_text_not_drawn"):
        out.append({"code": "PNG_TEXT_MISSING", "where": f"{where}png", "hint": hint("PNG_TEXT_MISSING"),
                    "detail": f"{export['png_text_not_drawn']} character(s) could not be drawn into the PNG (no font "
                              "outlines on this machine); the SVG and PDF are complete"})
    return out


def _cjk_pdf_check(svg_path: Path, pdf_path: Optional[str], export: Dict[str, Any]) -> Tuple[Optional[bool], str]:
    """Visible CJK text of the SVG must survive in the PDF (>= 95 % of its distinct characters, no
    replacement glyphs). A renderer that drops it is replaced by the built-in writer once."""
    import unicodedata as _ud
    svg_n = {_ud.normalize("NFKC", c) for c in "".join(S.svg_texts(svg_path, visible_only=True)) if C.has_cjk(c)}
    if not svg_n or not pdf_path:
        return None, ""

    def judge() -> Tuple[bool, str]:
        txt = S.pdf_extract_text(Path(pdf_path))
        fi = S.pdf_fonts(Path(pdf_path))
        has_font = bool(fi.get("has_cjk_font")) if fi.get("checked") else None
        pdf_n = {_ud.normalize("NFKC", c) for c in txt if C.has_cjk(c)}
        cover = len(svg_n & pdf_n) / len(svg_n)
        miss = [c for c in (export.get("pdf_missing_glyphs") or "") if C.has_cjk(c)]
        ok = bool(pdf_n and cover >= 0.95 and "\ufffd" not in txt and has_font is not False and not miss)
        return ok, (f"{round(cover * 100)} % of the {len(svg_n)} distinct CJK characters found in the PDF text, glyphs "
                    f"missing: {''.join(miss)[:20] or 'none'} (fonts={[f.get('name') for f in fi.get('fonts', [])][:6]})")
    ok, detail = judge()
    if not ok and "pdf_writer" not in str((export.get("tools") or {}).get("pdf")):
        try:
            import pdf_writer
            tmp = Path(str(pdf_path) + ".retry.pdf")
            info = pdf_writer.write_pdf(svg_path, tmp)
            if tmp.is_file() and not [c for c in (info.get("missing_glyphs") or "") if C.has_cjk(c)]:
                first = (export.get("tools") or {}).get("pdf")
                os.replace(str(tmp), str(pdf_path))
                export.setdefault("tools", {})["pdf"] = f"built-in stdlib pdf_writer (retry: {first} lost CJK text)"
                export["pdf_missing_glyphs"] = info.get("missing_glyphs") or ""
                export.pop("pdf_images_omitted", None)
                if info.get("images_skipped"):
                    export["pdf_images_omitted"] = info["images_skipped"]
                ok, detail = judge()
                if ok and export.get("png"):   # the PNG came from the same toolchain: redraw it from the repaired PDF
                    try:
                        S.redraw_png(Path(pdf_path), Path(export["png"]), int(export.get("png_dpi_requested") or 300), export,
                                     "redrawn from the repaired PDF")
                    except Exception as e:
                        ok, detail = False, detail + f"; the PNG could not be redrawn from the repaired PDF ({type(e).__name__})"
                    if export.get("png_text_not_drawn"):
                        ok, detail = False, detail + "; the redrawn PNG still lacks glyphs"
        except Exception as e:
            detail += f"; built-in writer retry failed: {type(e).__name__}"
    return ok, detail


def render_stage(spec: Dict[str, Any], brief: Dict[str, Any], stage: Path, names: Dict[str, str],
                 norm_changes: List[Dict[str, Any]]) -> Dict[str, Any]:
    C.fault("child_render")
    C.fault("crash")
    stage.mkdir(parents=True, exist_ok=True)
    mode = _mode(spec)
    rep: Dict[str, Any] = {"step": "build", "skill_version": SKILL_VERSION, "mode": mode, "names": names}
    hard: List[Dict[str, Any]] = []
    soft: List[Dict[str, Any]] = []
    changes: List[Dict[str, Any]] = list(norm_changes)
    spans, has_text = _span_lookup(brief)
    tables = brief.get("tables") or []

    # ---- 1. every drawn element must resolve to the material BEFORE drawing
    bound: Dict[str, Dict[str, Any]] = {}
    elements: List[Tuple[str, str, Dict[str, Any], str]] = []  # (kind, key, raw, prefix)
    for n in spec.get("nodes") or []:
        if isinstance(n, dict):
            elements.append(("node", str(n.get("id")), n, ""))
    for e in spec.get("edges") or []:
        if isinstance(e, dict):
            elements.append(("edge", D.edge_key(e), e, ""))
    for p in spec.get("phases") or []:
        if isinstance(p, dict):
            elements.append(("phase", str(p.get("id")), p, ""))
    for j, ins in enumerate(spec.get("insets") or []):
        if not isinstance(ins, dict):
            continue
        letter = str(ins.get("letter") or "ABCDEFGH"[j])
        if ins.get("source"):
            elements.append(("inset", letter, ins, ""))
        else:   # the callout itself is bound through its parts (inset nodes + the units it magnifies)
            srcs: List[Any] = []
            by_id = {str(n.get("id")): n for n in spec.get("nodes") or [] if isinstance(n, dict)}
            parts = [n for n in ins.get("nodes") or [] if isinstance(n, dict)] + \
                [by_id[str(f)] for f in (ins.get("focus") or []) if str(f) in by_id]
            for n in parts:
                v = n.get("source")
                for x in (v if isinstance(v, list) else [v]):
                    if x and x not in srcs:
                        srcs.append(x)
            elements.append(("inset", letter, {**ins, "source": srcs} if srcs else {**ins, "certainty": "inferred"}, ""))
            changes.append({"what": f"inset {letter}", "detail": "no inset-level source: bound through its parts' sources"
                            if srcs else "no source anywhere: marked inferred", "by": "build"})
        for n in ins.get("nodes") or []:
            if isinstance(n, dict):
                elements.append(("node", str(n.get("id")), n, f"inset{letter}:"))
        for e in ins.get("edges") or []:
            if isinstance(e, dict):
                elements.append(("edge", D.edge_key(e), e, f"inset{letter}:"))
    for kind, key, raw, pre in elements:
        cert = str(raw.get("certainty") or "confirmed").lower()
        b = resolve_sources(raw.get("source"), cert, spans, tables, has_text)
        bound[f"{kind}:{pre}{key}"] = b
        if not b["ok"]:
            hard.append({"code": "SOURCE_REF_NOT_FOUND", "where": f"{kind} {pre}{key}", "hint": hint("SOURCE_REF_NOT_FOUND"),
                         "detail": b.get("note")})
        elif b["kind"] == "inferred_no_source":
            soft.append({"code": "INFERRED_WITHOUT_SOURCE", "where": f"{kind} {pre}{key}",
                         "detail": "drawn dashed with '?' and listed under uncertainty"})
        label = str(raw.get("label") or (raw.get("id") if kind != "edge" else "") or "")
        extra = " ".join(str(x) for x in (raw.get("params") if isinstance(raw.get("params"), list) else [raw.get("params") or ""]))
        if kind == "phase":
            extra = f"{raw.get('period') or ''} {raw.get('goal') or ''}"
        if kind == "edge":
            extra = str(raw.get("exit_condition") or raw.get("condition") or "")
            if extra == "source_unspecified":
                extra = ""
        alt = ""
        if kind == "edge":
            ns = {str(n.get("id")): n for n in (spec.get("nodes") or []) + [x for i in spec.get("insets") or [] if isinstance(i, dict)
                                                                         for x in i.get("nodes") or []] if isinstance(n, dict)}
            for end in ("from", "to"):
                n_ = ns.get(str(raw.get(end))) or {}
                alt += f" {raw.get(end)} {n_.get('label') or ''}"
        elif kind == "node":
            alt = str(raw.get("id") or "")
        soft += _text_checks(kind, pre + key, label, extra, b, spans, alt)

    # ---- 2. editable SVG
    svg_path = stage / names["svg"]
    try:
        build = D.build_svg(spec, brief, brief.get("fonts") or {}, svg_path)
    except Exception as e:
        hard.append({"code": "BUILD_CRASH", "where": "render", "hint": hint("BUILD_CRASH"), "detail": f"{type(e).__name__}: {str(e)[:200]}"})
        rep.update({"main": {"files": {}, "checks": {}}, "hard_fails": hard, "soft_warnings": soft, "fatal": True,
                    "uncertainty": _uncertainty(spec, hard, soft, brief), "summary": f"render crashed: {str(e)[:120]}"})
        return rep
    changes += build.get("changes") or []
    svg_sha = build["sha256"]

    # ---- 3. exports: vector PDF (page = canvas) + PNG at >= dpi
    dpi = int(strict_num((spec.get("figure") or {}).get("dpi")) or 300)
    if os.environ.get("ROUTE_FAULT", "").strip() == "noexport":   # test-only: simulate a machine without any exporter
        export = {"pdf": None, "png": None, "errors": ["injected: no exporter available (ROUTE_FAULT=noexport)"]}
    else:
        export = S.export_pdf_png(svg_path, stage / names["stem"], dpi, str((spec.get("figure") or {}).get("title") or ""))
    pdf_path, png_path = export.get("pdf"), export.get("png")
    if not pdf_path:
        hard.append({"code": "EXPORT_PDF_FAILED", "where": "pdf", "hint": hint("DELIVERABLE_MISSING"),
                     "detail": "; ".join(export.get("errors") or ["no renderer"])})
    if not png_path:
        hard.append({"code": "EXPORT_PNG_FAILED", "where": "png", "hint": hint("DELIVERABLE_MISSING"),
                     "detail": "; ".join(export.get("errors") or ["no renderer"])})
    export["png_dpi_requested"] = dpi
    page_mm = export.get("pdf_page_mm")
    canvas_mm = build.get("canvas_mm")
    page_ok = None
    if page_mm and canvas_mm:
        page_ok = abs(page_mm[0] - canvas_mm[0]) <= 1.5 and abs(page_mm[1] - canvas_mm[1]) <= 1.5
        if not page_ok and pdf_path and "pdf_writer" not in str((export.get("tools") or {}).get("pdf")):
            try:   # an external converter put the figure on a wrong-size page: the built-in writer uses the canvas
                import pdf_writer
                tmp = Path(str(pdf_path) + ".page.pdf")
                info = pdf_writer.write_pdf(svg_path, tmp)
                pm2 = S.pdf_page_mm(tmp)
                if pm2 and abs(pm2[0] - canvas_mm[0]) <= 1.5 and abs(pm2[1] - canvas_mm[1]) <= 1.5 \
                        and not info.get("images_skipped") and not [c for c in (info.get("missing_glyphs") or "") if C.has_cjk(c)]:
                    first = (export.get("tools") or {}).get("pdf")
                    os.replace(str(tmp), str(pdf_path))
                    export["tools"]["pdf"] = f"built-in stdlib pdf_writer (retry: {first} gave a {page_mm} mm page)"
                    export["pdf_page_mm"], page_mm, page_ok = pm2, pm2, True
                    export["pdf_missing_glyphs"] = info.get("missing_glyphs") or ""
                    ptool = str((export.get("tools") or {}).get("png") or "")
                    if export.get("png") and re.search(r"pdftoppm|pymupdf|fitz|png_raster", ptool):
                        try:   # that PNG was drawn from the replaced PDF: redraw it from the corrected one
                            S.redraw_png(Path(pdf_path), Path(export["png"]), dpi, export, "redrawn from the corrected-size PDF")
                        except Exception as e:
                            soft.append({"code": "PNG_NOT_REDRAWN", "detail": f"PNG kept from the first exporter: {type(e).__name__}"})
                else:
                    tmp.unlink()
            except Exception:
                pass
        if not page_ok:
            soft.append({"code": "PDF_PAGE_NOT_FIGURE_SIZE", "detail": f"PDF page {page_mm} mm vs figure {canvas_mm} mm ({(export.get('tools') or {}).get('pdf')})"})

    font_info = S.pdf_fonts(Path(pdf_path)) if pdf_path else {"checked": False}
    pdf_txt = S.pdf_extract_text(Path(pdf_path)) if pdf_path else ""
    pdf_text_ok = len(pdf_txt.strip()) > 8
    cjk_verified: Optional[bool] = None
    if C.has_cjk("".join(S.svg_texts(svg_path, visible_only=True))):
        if pdf_path:
            cjk_verified, cdetail = _cjk_pdf_check(svg_path, pdf_path, export)
            if cjk_verified is False:
                hard.append({"code": "CJK_FONT_MISSING", "where": "pdf/png export", "hint": hint("CJK_FONT_MISSING"),
                             "detail": "CJK text in the SVG but the PDF does not carry it: " + cdetail})
            font_info = S.pdf_fonts(Path(pdf_path))
            pdf_txt = S.pdf_extract_text(Path(pdf_path))
            pdf_text_ok = len(pdf_txt.strip()) > 8
        if not (brief.get("fonts") or {}).get("cjk_sans"):
            soft.append({"code": "CJK_FONT_NOT_PROBED", "detail": "fc-list found no CJK sans font; glyph fallback depends on the renderer"})
    hard += _export_hard(export, dpi, "")
    if pdf_path and font_info.get("checked") and not font_info.get("all_embedded"):
        soft.append({"code": "EXPORT_FONT_NOT_EMBEDDED", "detail": f"pdffonts: {[f['name'] for f in font_info.get('fonts', []) if not f.get('emb')]}"})
    if pdf_path and not pdf_text_ok:
        soft.append({"code": "PDF_TEXT_OUTLINED", "detail": "the PDF has no extractable text; the SVG keeps real <text>"})
    req_w = strict_num((spec.get("figure") or {}).get("width_mm")) or 180
    if canvas_mm and canvas_mm[0] > float(req_w) + 1.0:
        sizes = [float(x) for x in re.findall(r'font-size="([0-9.]+)"', svg_path.read_text(encoding="utf-8"))] or [9.0]
        sc_ = float(req_w) / canvas_mm[0]
        eff = round(min(sizes) * 0.75 * sc_, 1)        # px -> pt at the requested width
        item = {"code": "CANVAS_LARGER_THAN_REQUESTED", "where": "figure.width_mm",
                "detail": f"figure is {canvas_mm[0]:.0f} x {canvas_mm[1]:.0f} mm, requested width {float(req_w):.0f} mm: "
                          f"placed at that width it scales by {sc_:.2f} and the smallest text becomes {eff} pt",
                "hint": "if the width is a hard requirement set figure.strict_width true (folds the chain instead of "
                        "widening) and shorten labels / params; otherwise keep it and say so"}
        if (spec.get("figure") or {}).get("strict_width"):
            item["hint"] = "strict width cannot be met: shorten labels and params, use figure.direction TB, or split the figure"
            hard.append(item)
        else:
            soft.append(item)
    # ---- 4. independent read-back of the written SVG
    parsed = D.parse_svg(svg_path)
    rb = D.readback_checks(parsed)
    hard_rb = {"EDGE_DANGLING", "ARROW_MISSING", "ARROW_DIRECTION_MISMATCH", "EDGE_CROSSES_NODE", "NODE_OVERLAP",
               "TEXT_OUT_OF_CANVAS", "LEGEND_MISSING", "LEGEND_STYLE_MISMATCH", "INSET_CALLOUT_MISMATCH"}
    for iss in rb["issues"]:
        if iss["code"] in hard_rb:
            hard.append({"code": iss["code"], "where": iss.get("where", ""), "hint": hint(iss["code"]), "detail": iss.get("detail", "")})
        else:
            soft.append(iss)
    if rb.get("grayscale_ambiguous_pairs"):
        soft.append({"code": "GRAYSCALE_AMBIGUOUS", "detail": f"flow styles identical without colour: {rb['grayscale_ambiguous_pairs']}"})
    svg_nodes = {n["id"]: n for n in parsed["nodes"]}
    svg_edges = {e["id"]: e for e in parsed["edges"]}
    topo: Dict[str, Any] = {"units_declared": 0, "units_drawn": 0, "connectors_declared": 0, "connectors_drawn": 0,
                            "flow_type_mismatch": [], "inferred_not_dashed": [], "missing": []}
    groups: List[Tuple[str, List[Any], List[Any], str]] = [("", spec.get("nodes") or [], spec.get("edges") or [], mode)]
    for j, ins in enumerate(spec.get("insets") or []):
        if isinstance(ins, dict):
            groups.append((f"inset{ins.get('letter') or 'ABCDEFGH'[j]}:", ins.get("nodes") or [], ins.get("edges") or [], "apparatus"))
    for pre, ns, es, gm in groups:
        for n in ns:
            if not isinstance(n, dict):
                continue
            topo["units_declared"] += 1
            if pre + str(n.get("id")) in svg_nodes:
                topo["units_drawn"] += 1
            else:
                topo["missing"].append(pre + str(n.get("id")))
        for e in es:
            if not isinstance(e, dict):
                continue
            topo["connectors_declared"] += 1
            k = pre + D.edge_key(e)
            se = svg_edges.get(k)
            if se is None or se.get("from") != pre + str(e.get("from")) or se.get("to") != pre + str(e.get("to")):
                topo["missing"].append(k)
                continue
            topo["connectors_drawn"] += 1
            if se.get("flow") != D.edge_flow(e, gm):
                topo["flow_type_mismatch"].append(k)
            if str(e.get("certainty") or "").lower() in UNCERTAIN and not se.get("dash"):
                topo["inferred_not_dashed"].append(k)
    if topo["missing"]:
        hard.append({"code": "TOPOLOGY_MISMATCH", "where": "svg read-back", "hint": hint("SPEC_SHAPE"),
                     "detail": f"declared but not drawn (or wrong endpoints): {topo['missing'][:8]}"})
    if topo["flow_type_mismatch"] or topo["inferred_not_dashed"]:
        hard.append({"code": "FLOW_ENCODING_MISMATCH", "where": "svg read-back", "hint": hint("LEGEND_STYLE_MISMATCH"),
                     "detail": f"flow type differs: {topo['flow_type_mismatch'][:6]}; inferred but solid: {topo['inferred_not_dashed'][:6]}"})
    if parsed["outlined_glyphs"]:
        hard.append({"code": "SVG_TEXT_OUTLINED", "where": "svg", "hint": hint("DELIVERABLE_MISSING"), "detail": "text became paths"})
    if build.get("self_check", {}).get("remaining"):
        soft.append({"code": "LAYOUT_SELF_CHECK", "detail": "; ".join(build["self_check"]["remaining"][:5])})
    if build.get("route_fallbacks"):
        soft.append({"code": "ROUTE_FALLBACK", "detail": f"router used L-shaped fallbacks for {build['route_fallbacks'][:5]}"})
    if build.get("labels_unresolved"):
        soft.append({"code": "LABEL_COLLISION", "detail": f"connector labels without a free slot: {build['labels_unresolved'][:5]}"})
    insets_spec = [str(i.get("letter") or "ABCDEFGH"[j]) for j, i in enumerate(spec.get("insets") or []) if isinstance(i, dict)]
    insets_drawn = sorted({i["letter"] for i in parsed["insets"]})
    mags = sorted({m["letter"] for m in parsed["magnifiers"]})
    if insets_spec and (sorted(insets_spec) != insets_drawn or sorted(insets_spec) != mags):
        hard.append({"code": "INSET_CALLOUT_MISMATCH", "where": "insets", "hint": hint("INSET_CALLOUT_MISMATCH"),
                     "detail": f"declared {insets_spec}, inset frames {insets_drawn}, magnifiers {mags}"})

    # ---- 5. scientific / engineering semantics (soft unless stated)
    soft += _semantic_checks(spec, mode, parsed)

    # ---- 6. pixels of the exported raster
    pix: Dict[str, Any] = {"checked": False}
    if png_path:
        nodes_px = [{"id": k, "x0": v["box"][0], "y0": v["box"][1], "x1": v["box"][0] + v["box"][2], "y1": v["box"][1] + v["box"][3]}
                    for k, v in (build.get("nodes") or {}).items()]
        try:
            pix = S.inspect_pixels(Path(png_path), Path(pdf_path) if pdf_path else None, tuple(build["canvas_px"]),
                                   nodes_px, build.get("edge_samples") or [], build.get("title_box"))
        except Exception as e:
            pix = {"checked": False, "reason": f"{type(e).__name__}: {str(e)[:120]}"}
        if not pix.get("checked"):
            soft.append({"code": "PNG_NOT_INSPECTED", "detail": f"the PNG pixels could not be inspected: {pix.get('reason') or 'decoder'}"})
        elif "preview of the PDF" in str(pix.get("decoder")):
            soft.append({"code": "PNG_NOT_INSPECTED", "detail": "the pixel checks ran on a PDF preview: the shipped PNG was too "
                                                                 "large for the standard-library decoder"})
        if pix.get("checked"):
            if pix.get("blank"):
                hard.append({"code": "PNG_BLANK", "where": "png", "hint": hint("DELIVERABLE_MISSING"), "detail": f"ink ratio {pix.get('ink_ratio')}"})
            if pix.get("nodes_not_inked"):
                hard.append({"code": "PNG_UNIT_NOT_RENDERED", "where": "png", "hint": hint("DELIVERABLE_MISSING"),
                             "detail": f"unit outlines without ink: {pix['nodes_not_inked'][:6]}"})
            if pix.get("edges_colour_missing"):
                soft.append({"code": "PNG_FLOW_COLOUR_NOT_FOUND", "detail": f"connectors whose declared colour was not found in pixels: {pix['edges_colour_missing'][:6]}"})
            if pix.get("clipped"):
                soft.append({"code": "PNG_BORDER_INK", "detail": f"{pix.get('border_ink_samples')} inked samples on the outer border"})
            if pix.get("title_inked") is False:
                soft.append({"code": "PNG_TITLE_NOT_INKED", "detail": "title row has no ink in the raster"})

    # ---- 7. element map (both directions)
    element_map: List[Dict[str, Any]] = []
    for kind, key, raw, pre in elements:
        b = bound.get(f"{kind}:{pre}{key}") or {}
        full = pre + key
        svg_id = (build.get("nodes", {}).get(full) or {}).get("svg_id") if kind == "node" else \
            (build.get("edges", {}).get(full) or {}).get("svg_id") if kind == "edge" else \
            (D.sid("phase", key) if kind == "phase" else f"inset-{key}")
        row = {"element_id": svg_id, "kind": kind, "key": full, "label": str(raw.get("label") or raw.get("title") or ""),
               "no": str(raw.get("no") or ""), "node_kind": raw.get("kind") if kind == "node" else None,
               "flow": D.edge_flow(raw, "apparatus" if pre else mode) if kind == "edge" else None,
               "from": raw.get("from") if kind == "edge" else None, "to": raw.get("to") if kind == "edge" else None,
               "role": raw.get("role") if kind == "edge" else None,
               "certainty": str(raw.get("certainty") or "confirmed"),
               "source_ref": ";".join(b.get("refs") or []), "source_kind": b.get("kind"),
               "quoted_text": (b.get("quoted") or "")[:400], "file": b.get("file"), "page": b.get("page"),
               "span_id": b.get("span_id"), "cells": b.get("cells"), "note": b.get("note")}
        element_map.append({k: v for k, v in row.items() if v not in (None, "")})
    source_to_elements: Dict[str, List[str]] = {}
    for m in element_map:
        for r in (m.get("source_ref") or "").split(";"):
            if r:
                source_to_elements.setdefault(r, []).append(m["element_id"])
    C.write_json(stage / names["element_map"], element_map)
    _write_element_csv(stage / names["element_map_csv"], element_map)
    C.write_json(stage / names["source_to_elements"], source_to_elements)
    mm = {"elements": len(element_map), "bound": sum(1 for m in element_map if m.get("source_ref")),
          "inferred_unsourced": [m["key"] for m in element_map if m.get("source_kind") == "inferred_no_source"],
          "by_kind": {k: sum(1 for m in element_map if m["kind"] == k) for k in ("node", "edge", "phase", "inset")}}

    # ---- 8. self-contained source package; rerun must give the identical SVG
    src_dir = stage / "source"
    src_dir.mkdir(parents=True, exist_ok=True)
    C.write_json(src_dir / SPEC_NAME, spec)
    C.write_json(src_dir / "render_fonts.json", brief.get("fonts") or {})
    here = Path(__file__).resolve().parent
    for f in ("diagram_svg.py", "common.py"):
        shutil.copy2(str(here / f), str(src_dir / f))
    styles = here.parent / "resources" / "flow_styles.json"
    if styles.is_file():
        shutil.copy2(str(styles), str(src_dir / "flow_styles.json"))
    make = f'''#!/usr/bin/env python3
# Deterministic re-render of {names["svg"]} from {SPEC_NAME}. Self-contained: needs only this folder.
# Edit {SPEC_NAME} (labels, flows, units) and run:  python3 make_figure.py
import json, sys
from pathlib import Path
sys.dont_write_bytecode = True
HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import diagram_svg as D
spec = json.loads((HERE / "{SPEC_NAME}").read_text(encoding="utf-8"))
fonts = json.loads((HERE / "render_fonts.json").read_text(encoding="utf-8"))
out = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE / "{names["svg"]}"
rep = D.build_svg(spec, {{}}, fonts, out)
print(rep["sha256"])
'''
    (src_dir / "make_figure.py").write_text(make, encoding="utf-8")
    rerun: Dict[str, Any] = {"ok": None, "svg_sha256": svg_sha}
    try:
        rr_t = min(90.0, max(15.0, C.remaining_s() - 45.0))
        r = subprocess.run([sys.executable, "-B", str(src_dir / "make_figure.py"), str(stage / "rerun_check.svg")],
                           capture_output=True, text=True, timeout=rr_t, cwd=str(src_dir))
        out_hash = (r.stdout or "").strip().splitlines()[-1] if (r.stdout or "").strip() else ""
        file_hash = hashlib.sha256((stage / "rerun_check.svg").read_bytes()).hexdigest() if (stage / "rerun_check.svg").is_file() else ""
        pub_hash = hashlib.sha256(svg_path.read_bytes()).hexdigest()
        if r.returncode == 0 and re.fullmatch(r"[0-9a-f]{64}", out_hash):
            rerun.update({"ok": out_hash == svg_sha == file_hash == pub_hash, "rerun_svg_sha256": file_hash,
                          "command": "cd source && python3 make_figure.py"})
        else:
            rerun.update({"ok": False, "detail": f"rerun failed rc={r.returncode}: {(r.stderr or '')[-200:]}"})
    except subprocess.TimeoutExpired:
        rerun.update({"ok": None, "detail": "rerun skipped: 90 s timeout"})
    except Exception as e:
        rerun.update({"ok": None, "detail": f"rerun skipped: {type(e).__name__}: {str(e)[:120]}"})
    finally:
        try:
            (stage / "rerun_check.svg").unlink()
        except Exception:
            pass
    if rerun.get("ok") is False:
        soft.append({"code": "RERUN_HASH_DIFFERS", "detail": rerun.get("detail") or "rerun produced a different SVG"})
    elif rerun.get("ok") is None:
        soft.append({"code": "RERUN_NOT_RUN", "detail": rerun.get("detail") or "the rerun check did not run"})

    # ---- 9. report
    files = {"svg": str(svg_path), "pdf": pdf_path, "png": png_path,
             "element_map": str(stage / names["element_map"]), "element_map_csv": str(stage / names["element_map_csv"]),
             "source_to_elements": str(stage / names["source_to_elements"]),
             "make_figure": str(src_dir / "make_figure.py"), "spec": str(src_dir / SPEC_NAME)}
    checks = {
        "svg_reverse_read": {"checked": True, "units": len(parsed["nodes"]), "connectors": len(parsed["edges"]),
                             "arrowheads": len(parsed["heads"]), "text_elements": parsed["text_elements"],
                             "outlined_glyphs": parsed["outlined_glyphs"], "layers": parsed["layers"]},
        "topology": topo,
        "arrows": {"proven": rb["arrows_ok"], "connectors": rb["edges"], "dangling": rb["dangling"]},
        "legend": rb["legend_rows"], "grayscale_ambiguous_pairs": rb.get("grayscale_ambiguous_pairs"),
        "insets": build.get("insets"), "canvas_mm": canvas_mm, "requested_mm": build.get("requested_mm"),
        "layout": {"self_check": build.get("self_check"), "route_fallbacks": build.get("route_fallbacks"),
                   "labels_unresolved": build.get("labels_unresolved")},
        "flows_used": sorted({D.edge_flow(e, mode) for e in spec.get("edges") or [] if isinstance(e, dict)}),
        "pixels": pix, "rerun": rerun,
        "export": {"pdf": {"vector": bool(pdf_path) or None, "tool": (export.get("tools") or {}).get("pdf"), "page_mm": page_mm,
                           "page_equals_figure": page_ok, "fonts": font_info, "text_extractable": pdf_text_ok,
                           "cjk_verified": cjk_verified},
                   "png": {"width_px": export.get("png_width_px"), "height_px": export.get("png_height_px"),
                           "dpi": export.get("png_dpi"), "tool": (export.get("tools") or {}).get("png")}},
    }
    fatal_codes = ("BUILD_CRASH", "SOURCE_REF_NOT_FOUND")
    srcs: Dict[str, Dict[str, Any]] = {}
    for kind, key, raw, pre in elements:
        b = bound.get(f"{kind}:{pre}{key}") or {}
        for ref, res in zip(b.get("refs") or [], b.get("resolved") or []):
            if not res.get("ok"):
                continue
            s_ = srcs.setdefault(ref, {"ref": ref, "kind": res.get("kind"), "file": res.get("file"), "page": res.get("page"),
                                       "span_id": res.get("span_id"), "cell": res.get("cell"),
                                       "quoted": (res.get("quoted") or "")[:240], "elements": []})
            s_["elements"].append(pre + key)
    rep["sources"] = list(srcs.values())
    rep["versions"] = {"skill": SKILL_VERSION, "python": sys.version.split()[0], "svg_sha256": svg_sha,
                       "spec_sha256": hashlib.sha256(json.dumps(spec, sort_keys=True, ensure_ascii=False).encode("utf-8")).hexdigest(),
                       "exporters": export.get("tools"), "inputs": [{"file": C.rel_input(Path(i["path"])), "sha256": i.get("sha256")}
                                                                    for i in brief.get("inventory") or [] if isinstance(i, dict)][:20]}
    rep["reproduce"] = {"command": "cd source && python3 make_figure.py", "spec": f"source/{SPEC_NAME}",
                        "script": "source/make_figure.py", "rerun_identical": rerun.get("ok")}
    rep.update({"main": {"files": files, "checks": checks, "mapping": mm, "title": (spec.get("figure") or {}).get("title"),
                         "nodes": build.get("nodes"), "edges": build.get("edges")},
                "hard_fails": hard, "soft_warnings": soft, "changes": changes,
                "uncertainty": _uncertainty(spec, hard, soft, brief),
                "summary": _summary(spec, mode, mm, hard, export, checks),
                "fatal": any(h.get("code") in fatal_codes for h in hard)})
    C.write_json(stage / "build_report.json", rep)
    return rep


def _semantic_checks(spec: Dict[str, Any], mode: str, parsed: Dict[str, Any]) -> List[Dict[str, Any]]:
    out: List[Dict[str, Any]] = []
    nodes = [n for n in spec.get("nodes") or [] if isinstance(n, dict)]
    edges = [e for e in spec.get("edges") or [] if isinstance(e, dict)]
    ids = {str(n.get("id")) for n in nodes}
    deg = {i: 0 for i in ids}
    for e in edges:
        for end in ("from", "to"):
            if str(e.get(end)) in deg:
                deg[str(e.get(end))] += 1
    iso = [i for i, d in deg.items() if d == 0]
    if iso and mode in ("apparatus", "process") and len(nodes) > 1:
        out.append({"code": "NODE_ISOLATED", "where": ",".join(iso[:6]), "detail": "unit/step with no connector: link it or explain why it stands alone"})
    for e in edges:
        if D.is_loop(e) and str(e.get("role") or "loop").lower() in ("loop", "repeat"):
            cond = str(e.get("exit_condition") or e.get("condition") or "").strip()
            if not cond or cond == "source_unspecified":
                out.append({"code": "LOOP_EXIT_UNSPECIFIED", "where": D.edge_key(e),
                            "detail": "loop drawn with 'exit condition: not stated in source' and listed under uncertainty"})
    if mode == "process":
        no = {str(n.get("id")): str(n.get("no") or "") for n in nodes}
        un = [str(n.get("id")) for n in nodes if not no[str(n.get("id"))] and str(n.get("kind") or "step") in ("step", "decision")]
        if un:
            out.append({"code": "STEP_UNNUMBERED", "where": ",".join(un[:6]), "detail": "steps without a number"})
        for e in edges:
            if D.is_loop(e):
                continue
            a, b = no.get(str(e.get("from"))), no.get(str(e.get("to")))
            fa, fb = strict_num(a), strict_num(b)
            if fa is not None and fb is not None and fb < fa:
                out.append({"code": "STEP_ORDER_BACKWARD", "where": D.edge_key(e),
                            "detail": f"step {a} -> {b} goes backwards without role 'loop'; mark it as a loop/return or renumber"})
        svg2id = {n.get("svg_id"): n.get("id") for n in parsed.get("nodes") or []}
        badges = {svg2id.get(b["for"], b["for"]) for b in parsed.get("badges") or []}
        miss = [i for i, v in no.items() if v and i not in badges]
        if miss:
            out.append({"code": "STEP_NUMBER_NOT_DRAWN", "where": ",".join(miss[:6]), "detail": "step numbers missing from the SVG"})
    if mode == "roadmap":
        phases = [str(p.get("id")) for p in spec.get("phases") or [] if isinstance(p, dict)]
        used = {str(n.get("phase") or "") for n in nodes}
        empty = [p for p in phases if p not in used]
        if empty:
            out.append({"code": "PHASE_EMPTY", "where": ",".join(empty), "detail": "declared phase has no node"})
        order = {p: k for k, p in enumerate(phases)}
        ph = {str(n.get("id")): str(n.get("phase") or "") for n in nodes}
        for e in edges:
            pa, pb = order.get(ph.get(str(e.get("from")), "")), order.get(ph.get(str(e.get("to")), ""))
            if pa is not None and pb is not None and pb < pa and not D.is_loop(e):
                out.append({"code": "DEPENDENCY_BACKWARD", "where": D.edge_key(e),
                            "detail": "dependency points to an earlier phase; mark role 'feedback' if intended"})
        drawn = {p["id"] for p in parsed.get("phases") or []}
        if phases and not set(phases) <= drawn:
            out.append({"code": "PHASE_NOT_DRAWN", "where": ",".join(sorted(set(phases) - drawn)), "detail": "phase band missing"})
        kinds = {str(n.get("kind") or "") for n in nodes}
        if not kinds & {"output", "milestone", "deliverable", "goal"}:
            out.append({"code": "ROADMAP_NO_OUTPUT", "detail": "no output / milestone / goal node: a route usually ends in deliverables"})
    if mode == "apparatus":
        known = set(D.NODE_KINDS)
        unk = [str(n.get("id")) for n in nodes if str(n.get("kind") or "component") not in known]
        if unk:
            out.append({"code": "NODE_KIND_UNKNOWN", "where": ",".join(unk[:6]), "detail": "drawn as generic component"})
        flows = {D.edge_flow(e, mode) for e in edges}
        if "material" not in flows and edges:
            out.append({"code": "NO_MATERIAL_FLOW", "detail": "an apparatus figure without any material flow: check flow types"})
    return out


def _write_element_csv(path: Path, element_map: List[Dict[str, Any]]) -> None:
    cols = ["element_id", "kind", "key", "label", "no", "flow", "from", "to", "certainty", "source_ref", "span_id",
            "file", "page", "quoted_text"]
    with path.open("w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=cols, extrasaction="ignore")
        w.writeheader()
        for m in element_map:
            w.writerow(m)


def _uncertainty(spec: Dict[str, Any], hard: List[Dict[str, Any]], soft: List[Dict[str, Any]],
                 brief: Dict[str, Any]) -> Dict[str, Any]:
    unc: Dict[str, List[Any]] = {"material_missing": [], "undeterminable": [], "inferred": [], "runtime_failure": []}
    runtime = ("EXPORT_PDF_FAILED", "EXPORT_PNG_FAILED", "EXPORT_PNG_DPI", "EXPORT_FONT_NOT_EMBEDDED", "RERUN_HASH_DIFFERS",
               "BUILD_TIMEOUT", "BUILD_CRASH", "SVG_TEXT_OUTLINED", "CJK_FONT_MISSING", "PNG_BLANK", "PNG_TEXT_MISSING",
               "PNG_IMAGES_OMITTED", "PDF_IMAGES_OMITTED")
    material = ("SOURCE_REF_NOT_FOUND", "VALUE_NOT_IN_SOURCE", "LOOP_EXIT_UNSPECIFIED")
    inferred = ("INFERRED_WITHOUT_SOURCE",)
    for w in list(hard) + list(soft):
        c = w.get("code", "")
        item = {"code": c, "where": w.get("where", ""), "detail": w.get("detail", "")}
        if c in runtime:
            unc["runtime_failure"].append(item)
        elif c in material:
            unc["material_missing"].append(item)
        elif c in inferred:
            unc["inferred"].append(item)
    for grp in [spec.get("edges") or []] + [i.get("edges") or [] for i in spec.get("insets") or [] if isinstance(i, dict)]:
        for e in grp:
            if isinstance(e, dict) and str(e.get("certainty") or "").lower() in UNCERTAIN:
                unc["inferred"].append({"code": "INFERRED_CONNECTOR", "where": D.edge_key(e),
                                        "detail": str(e.get("note") or "drawn dashed with '?': not stated explicitly in the source")})
    for n in spec.get("nodes") or []:
        if isinstance(n, dict) and str(n.get("certainty") or "").lower() in UNCERTAIN:
            unc["inferred"].append({"code": "INFERRED_UNIT", "where": str(n.get("id")),
                                    "detail": str(n.get("note") or "drawn dashed: existence inferred")})
    for u in spec.get("uncertainty") or []:
        if isinstance(u, dict):
            typ = str(u.get("type") or u.get("kind") or "").strip().lower()
            code = {"missing": "SOURCE_SILENT", "ambiguous": "SOURCE_AMBIGUOUS", "conflict": "SOURCE_CONFLICT"}.get(typ, "MODEL_NOTE")
            entry = {"code": str(u.get("code") or code), "where": str(u.get("item") or u.get("where") or ""),
                     "detail": str(u.get("reason") or u.get("detail") or "")}
            if u.get("source"):
                entry["source"] = u.get("source")
            unc["material_missing" if typ == "missing" else "undeterminable"].append(entry)
        elif str(u).strip():
            unc["undeterminable"].append({"code": "MODEL_NOTE", "detail": str(u)})
    for d in brief.get("pdfs") or []:
        if d.get("error") == "PDF_ENCRYPTED":
            unc["material_missing"].append({"code": "PDF_ENCRYPTED", "detail": f"{Path(d['path']).name}: encrypted, spans unavailable"})
        elif d.get("warning"):
            unc["material_missing"].append({"code": "PDF_LITTLE_TEXT", "detail": f"{Path(d['path']).name}: {d.get('warning')}"})
    return unc


def _summary(spec: Dict[str, Any], mode: str, mm: Dict[str, Any], hard: List[Dict[str, Any]],
             export: Dict[str, Any], checks: Dict[str, Any]) -> str:
    fig = spec.get("figure") or {}
    t = checks.get("topology") or {}
    s = (f"{fig.get('name')} ({mode}): {t.get('units_drawn')}/{t.get('units_declared')} units, "
         f"{t.get('connectors_drawn')}/{t.get('connectors_declared')} connectors, "
         f"{len(spec.get('phases') or [])} phases, {len(spec.get('insets') or [])} insets; "
         f"{mm.get('bound')}/{mm.get('elements')} elements bound to sources; arrows proven "
         f"{(checks.get('arrows') or {}).get('proven')}/{(checks.get('arrows') or {}).get('connectors')}.")
    if hard:
        s += f" {len(hard)} hard failure(s): " + "; ".join(sorted({h.get('code', '') for h in hard})) + "."
    if export.get("pdf"):
        s += f" Vector PDF {checks['export']['pdf'].get('page_mm')} mm + PNG {export.get('png_width_px')}x{export.get('png_height_px')} px."
    return s


# --------------------------------------------------------------------------- in-place edit of a supplied SVG
def _find_base(edit: Dict[str, Any], brief: Dict[str, Any]) -> Optional[Path]:
    base = str(edit.get("base") or "")
    if not base:
        return None
    inp = C.paths()["input"]
    cands = [inp / base, Path("/input") / base, Path("/app/input") / base, Path(base)]
    cands += [Path(b["path"]) for b in (brief.get("inventory") or []) if isinstance(b, dict)
              and Path(str(b.get("path") or "")).name == Path(base).name]
    for c in cands:
        try:
            if c.is_file() and c.suffix.lower() == ".svg":
                return c
        except OSError:
            continue
    return None


def _svg_assets(base: Path) -> List[str]:
    """Relative files an SVG references (raster backgrounds, linked SVGs): they travel with the edit."""
    try:
        txt = base.read_text(encoding="utf-8", errors="ignore")
    except OSError:
        return []
    refs = re.findall(r"""(?:xlink:href|\bhref)\s*=\s*["']([^"'#][^"']*)["']""", txt)
    refs += re.findall(r"""url\(\s*["']?([^"')#][^"')]*)""", txt)
    out = []
    for r in refs:
        r = r.strip()
        if not r or re.match(r"^[A-Za-z][A-Za-z0-9+.-]*:", r):   # data:, http:, file: ...
            continue
        rp = Path(r)
        if rp.is_absolute():
            continue
        src = base.parent / rp
        if ".." in rp.parts:   # '../images/x.png' is fine while it stays inside the folder the SVG came from
            try:
                root_ = C.paths()["input"].resolve()
                if os.path.commonpath([str(src.resolve()), str(root_)]) != str(root_):
                    continue
            except ValueError:
                continue
        if src.is_file():
            out.append(r)
    return sorted(set(out))


def _render_inplace(spec: Dict[str, Any], brief: Dict[str, Any], stage: Path, names: Dict[str, str]) -> Dict[str, Any]:
    edit = spec.get("edit") or {}
    hard: List[Dict[str, Any]] = []
    soft: List[Dict[str, Any]] = []
    base_path = _find_base(edit, brief)
    if base_path is None:
        hard.append({"code": "EDIT_BASE_NOT_FOUND", "where": "edit.base", "hint": hint("EDIT_BASE_NOT_FOUND"),
                     "detail": f"'{edit.get('base')}' is not an SVG under /input"})
        return {"main": {"files": {}}, "hard_fails": hard, "soft_warnings": soft, "fatal": True, "edit": {"mode": "inplace"},
                "uncertainty": _uncertainty(spec, hard, soft, brief), "summary": "edit base not found"}
    base_sha = hashlib.sha256(base_path.read_bytes()).hexdigest()
    prev = C.read_json(C.paths()["work"] / "build_report.json", {}) or {}
    pe = prev.get("edit") or {}
    if pe.get("mode") == "inplace" and pe.get("original") == str(base_path):
        was = (pe.get("signature") or {}).get("base_sha256")
        if was and was != base_sha:
            hard.append({"code": "EDIT_BASE_CHANGED", "where": "edit.base", "hint": hint("EDIT_BASE_CHANGED"),
                         "detail": f"{base_path.name} changed since the last verified edit (sha256 {was[:16]} -> {base_sha[:16]})"})
            return {"main": {"files": {}}, "hard_fails": hard, "soft_warnings": [], "fatal": True,
                    "uncertainty": _uncertainty(spec, hard, [], brief), "summary": "tamper intercepted: edit base changed",
                    "edit": {"mode": "inplace", "original": str(base_path), "tamper_detected": True}}
    ops = [o for o in edit.get("ops") or [] if isinstance(o, dict)]
    edited = stage / names["svg"]
    try:
        ip = S.apply_inplace(base_path, ops, edited, str(edit.get("instructions") or ""))
    except Exception as e:
        hard.append({"code": "BUILD_CRASH", "where": "edit", "hint": hint("BUILD_CRASH"), "detail": f"{type(e).__name__}: {str(e)[:200]}"})
        return {"main": {"files": {}}, "hard_fails": hard, "soft_warnings": soft, "fatal": True,
                "uncertainty": _uncertainty(spec, hard, soft, brief), "summary": "inplace edit crashed",
                "edit": {"mode": "inplace", "original": str(base_path)}}
    assets = _svg_assets(base_path)
    for a in assets:   # keep linked rasters / sub-figures next to the edited SVG (renderers and readers need them)
        dst = stage / a
        try:
            if os.path.commonpath([str(dst.resolve()), str(stage.resolve())]) != str(stage.resolve()):
                continue   # '../x.png' from the edited copy would land outside the output: listed, not copied
        except ValueError:
            continue
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(str(base_path.parent / a), str(dst))
    dpi = int(strict_num((spec.get("figure") or {}).get("dpi")) or 300)
    if os.environ.get("ROUTE_FAULT", "").strip() == "noexport":   # test-only: a machine without any exporter
        export = {"pdf": None, "png": None, "errors": ["injected: no exporter available (ROUTE_FAULT=noexport)"]}
    else:
        export = S.export_pdf_png(edited, stage / names["stem"], dpi)
    for k, code in (("pdf", "EXPORT_PDF_FAILED"), ("png", "EXPORT_PNG_FAILED")):
        if not export.get(k):
            hard.append({"code": code, "where": f"edited {k}", "hint": hint("DELIVERABLE_MISSING"),
                         "detail": "; ".join(export.get("errors") or ["no renderer"])})
    ed_pdf = export.get("pdf")
    export["png_dpi_requested"] = int(((spec.get("figure") or {}).get("dpi")) or 300)
    fonts = S.pdf_fonts(Path(ed_pdf)) if ed_pdf else {"checked": False}
    pdf_txt = S.pdf_extract_text(Path(ed_pdf)) if ed_pdf else ""
    cjk_ok: Optional[bool] = None
    if ed_pdf:
        cjk_ok, cdetail = _cjk_pdf_check(edited, ed_pdf, export)
        if cjk_ok is False:
            hard.append({"code": "CJK_FONT_MISSING", "where": "edited pdf", "hint": hint("CJK_FONT_MISSING"),
                         "detail": "CJK text in the edited SVG but the PDF does not carry it: " + cdetail})
        fonts = S.pdf_fonts(Path(ed_pdf))
    hard += _export_hard(export, int(export["png_dpi_requested"]), "edited ")
    if not ip.get("geometry_preserved"):
        hard.append({"code": "EDIT_TOPOLOGY_CHANGED", "where": "inplace edit", "hint": hint("EDIT_TOPOLOGY_CHANGED"),
                     "detail": f"untouched elements changed: {str(ip.get('untouched_paths_changed'))[:200]}"})
    for rec in ip.get("change_records") or []:
        if "matched nothing" in str(rec.get("detail") or ""):
            hard.append({"code": "EDIT_OP_NO_MATCH", "where": f"op {rec.get('op')}", "hint": hint("EDIT_OP_NO_MATCH"),
                         "detail": json.dumps(rec.get("selector"), ensure_ascii=False)[:160]})
        elif rec.get("failed"):
            hard.append({"code": "EDIT_OP_FAILED", "where": f"op {rec.get('op')}", "hint": hint("EDIT_OP_FAILED"),
                         "detail": str(rec.get("detail"))[:200]})
        elif rec.get("warning"):
            hard.append({"code": "EDIT_ARROWHEAD_NOT_FOUND", "where": f"op {rec.get('op')}", "hint": hint("EDIT_ARROWHEAD_NOT_FOUND"),
                         "detail": str(rec.get("detail"))[:200]})
    pix: Dict[str, Any] = {"checked": False}
    if export.get("png"):
        try:
            pix = S.inspect_pixels(Path(export["png"]), Path(ed_pdf) if ed_pdf else None, S.svg_canvas_px(edited), [], [], None)
        except Exception as e:
            pix = {"checked": False, "reason": str(e)[:120]}
        if pix.get("blank"):
            hard.append({"code": "PNG_BLANK", "where": "edited png", "hint": hint("DELIVERABLE_MISSING"), "detail": "blank raster"})
        if not pix.get("checked") or "preview of the PDF" in str(pix.get("decoder")):
            soft.append({"code": "PNG_NOT_INSPECTED", "detail": "the shipped edited PNG itself could not be inspected: "
                                                                 + str(pix.get("reason") or pix.get("decoder") or "decoder")})
    before_prof = S.parse_any_svg(base_path)
    after_prof = S.parse_any_svg(edited)
    diff = {"mode": "inplace", "original": base_path.name, "original_sha256": base_sha,
            "edited": edited.name, "edited_sha256": hashlib.sha256(edited.read_bytes()).hexdigest(),
            "instructions": edit.get("instructions"),
            "ops": [{k: v for k, v in (("op", r.get("op")), ("selector", r.get("selector")), ("element", r.get("tag")),
                                       ("before", r.get("before")), ("after", r.get("after")), ("detail", r.get("detail"))) if v is not None}
                    for r in ip.get("change_records") or []],
            "texts_before": len(before_prof["texts"]), "texts_after": len(after_prof["texts"]),
            "connectors_before": len(before_prof["connectors"]), "connectors_after": len(after_prof["connectors"]),
            "text_changes": _text_diff(before_prof["texts"], after_prof["texts"]),
            "geometry_preserved": ip.get("geometry_preserved"), "untouched_paths_changed": ip.get("untouched_paths_changed")}
    C.write_json(stage / "before_after_diff.json", diff)
    C.write_json(stage / "change_records.json", ip.get("change_records") or [])
    sig = dict(ip.get("signature") or {})
    sig["base_sha256"] = base_sha
    C.write_json(stage / "topology_signature.json", {"mode": "inplace", "geometry_preserved": ip.get("geometry_preserved"),
                                                     "signature": sig, "untouched_paths_changed": ip.get("untouched_paths_changed")})
    files = {"svg": str(edited), "pdf": ed_pdf, "png": export.get("png")}
    ed = {"mode": "inplace", "instructions": edit.get("instructions"), "original": str(base_path), "ops": ops,
          "edited_svg": str(edited), "edited_pdf": ed_pdf, "edited_png": export.get("png"),
          "geometry_preserved": ip.get("geometry_preserved"), "change_records": ip.get("change_records"),
          "change_records_file": "edit/change_records.json", "diff_file": "edit/before_after_diff.json", "signature": sig,
          "assets": assets}
    checks = {"svg_reverse_read": {"checked": True, "texts": len(after_prof["texts"]), "connectors": len(after_prof["connectors"])},
              "pixels": pix,
              "export": {"pdf": {"vector": bool(ed_pdf) or None, "tool": (export.get("tools") or {}).get("pdf"), "page_mm": export.get("pdf_page_mm"),
                                 "fonts": fonts, "cjk_verified": cjk_ok},
                         "png": {"width_px": export.get("png_width_px"), "height_px": export.get("png_height_px"),
                                 "dpi": export.get("png_dpi"), "tool": (export.get("tools") or {}).get("png")}}}
    rep = {"step": "build", "skill_version": SKILL_VERSION, "mode": "inplace", "names": names,
           "main": {"files": files, "checks": checks, "title": base_path.name}, "hard_fails": hard, "soft_warnings": soft,
           "fatal": (not ip.get("geometry_preserved")) or any(h.get("code") in ("EDIT_OP_NO_MATCH", "EDIT_OP_FAILED") for h in hard),
           "changes": [{"what": r.get("op"), "selector": r.get("selector"), "before": r.get("before"), "after": r.get("after"),
                        "reason": str(edit.get("instructions") or "")[:150], "by": "inplace edit"} for r in ip.get("change_records") or []],
           "uncertainty": _uncertainty(spec, hard, soft, brief), "edit": ed,
           "summary": f"inplace edit of {base_path.name}: {len(ops)} op(s), topology preserved={ip.get('geometry_preserved')}"}
    C.write_json(stage / "build_report.json", rep)
    return rep


def _text_diff(a: List[Dict[str, Any]], b: List[Dict[str, Any]]) -> Dict[str, Any]:
    from collections import Counter
    ca, cb = Counter(t["text"] for t in a), Counter(t["text"] for t in b)
    return {"removed": sorted((ca - cb).elements())[:40], "added": sorted((cb - ca).elements())[:40],
            "unchanged": sum((ca & cb).values())}


def _rebuild_diff(spec: Dict[str, Any], brief: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    """Rebuild edits: before = edit.before or the topology read back from the base SVG."""
    edit = spec.get("edit") if isinstance(spec.get("edit"), dict) else {}
    if edit.get("mode") != "rebuild":
        return None
    bn: Dict[str, Any] = {}
    be: Dict[str, Any] = {}
    if isinstance(edit.get("before"), dict):
        for n in edit["before"].get("nodes") or []:
            if isinstance(n, dict):
                bn[str(n.get("id"))] = {"label": n.get("label"), "kind": n.get("kind")}
        for e in edit["before"].get("edges") or []:
            if isinstance(e, dict):
                be[D.edge_key(e)] = {"from": e.get("from"), "to": e.get("to"), "flow": D.edge_flow(e, _mode(spec))}
    else:
        base = _find_base(edit, brief)
        if base is not None:
            try:
                p = D.parse_svg(base)
                for n in p["nodes"]:
                    bn[n["id"]] = {"label": n.get("label"), "kind": n.get("kind")}
                for e in p["edges"]:
                    be[e["id"]] = {"from": e.get("from"), "to": e.get("to"), "flow": e.get("flow")}
            except Exception:
                pass
    an = {str(n.get("id")): {"label": n.get("label"), "kind": n.get("kind")} for n in spec.get("nodes") or [] if isinstance(n, dict)}
    ae = {D.edge_key(e): {"from": e.get("from"), "to": e.get("to"), "flow": D.edge_flow(e, _mode(spec))}
          for e in spec.get("edges") or [] if isinstance(e, dict)}
    third_party: Optional[Dict[str, Any]] = None
    if not bn and not isinstance(edit.get("before"), dict):
        base = _find_base(edit, brief)
        if base is not None:
            third_party = _third_party_compare(base, spec)
    if third_party is not None:
        diff = third_party
    else:
        diff = S.build_edit_diff(bn, an, be, ae)
    diff.update({"mode": "rebuild", "base": edit.get("base"), "instructions": edit.get("instructions"),
                 "before_source": "edit.before" if isinstance(edit.get("before"), dict) else
                 ("base SVG read-back" if bn else ("third-party SVG text/connector read-back" if third_party else "none"))})
    return diff


def _norm_label(t: Any) -> str:
    return re.sub(r"[^0-9a-z\u4e00-\u9fff]+", "", str(t or "").lower())


def _third_party_compare(base: Path, spec: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    """Base drawn by another tool (no data-node-id): match its visible text to the new unit labels.
    A unit is 'kept' when a base text equals its label or is contained in it ('Syringe pump' -> 'Syringe pump P1')."""
    try:
        prof = S.parse_any_svg(base)
    except Exception:
        return None
    texts = [str(t.get("text") or "") for t in prof.get("texts") or [] if str(t.get("text") or "").strip()]
    used: set = set()
    kept, added = [], []
    for n in spec.get("nodes") or []:
        if not isinstance(n, dict):
            continue
        lab = _norm_label(n.get("label"))
        hit = None
        for i, t in enumerate(texts):
            nt = _norm_label(t)
            if i not in used and nt and lab and (nt == lab or (len(nt) >= 4 and nt in lab) or (len(lab) >= 4 and lab in nt)):
                hit = i
                break
        if hit is None:
            added.append({"id": n.get("id"), "label": n.get("label")})
        else:
            used.add(hit)
            kept.append({"id": n.get("id"), "label": n.get("label"), "base_text": texts[hit],
                         "relabelled": _norm_label(texts[hit]) != lab})
    title = _norm_label((spec.get("figure") or {}).get("title"))
    unmatched = [t for i, t in enumerate(texts) if i not in used and _norm_label(t) != title]
    n_conn = len(prof.get("connectors") or [])
    n_edges = len([e for e in spec.get("edges") or [] if isinstance(e, dict)])
    return {"units": {"kept": kept, "added": added,
                      "base_texts_not_carried_over": unmatched[:40]},
            "connectors": {"base": n_conn, "new": n_edges, "delta": n_edges - n_conn,
                           "note": "the base has no connector ids; counts are compared, endpoints are proven on the new figure"}}


# --------------------------------------------------------------------------- publish (parent)
def _mv(src: Path, dst: Path) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    try:
        os.replace(str(src), str(dst))
    except OSError:
        shutil.copy2(str(src), str(dst))


_NODE_FIELDS = ("label", "kind", "no", "params", "source", "certainty", "phase", "lane")
_EDGE_FIELDS = ("from", "to", "flow", "label", "role", "exit_condition", "source", "certainty", "from_port", "to_port")


def _spec_index(spec: Dict[str, Any]) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    nodes: Dict[str, Any] = {}
    edges: Dict[str, Any] = {}
    groups = [("", spec)] + [(f"inset{i.get('letter') or k}:", i) for k, i in enumerate(spec.get("insets") or []) if isinstance(i, dict)]
    for pre, g in groups:
        for n in g.get("nodes") or []:
            if isinstance(n, dict):
                nodes[pre + str(n.get("id"))] = {k: n.get(k) for k in _NODE_FIELDS if n.get(k) not in (None, "", [])}
        for e in g.get("edges") or []:
            if isinstance(e, dict):
                edges[pre + D.edge_key(e)] = {k: e.get(k) for k in _EDGE_FIELDS if e.get(k) not in (None, "", [])}
    for ph in spec.get("phases") or []:
        if isinstance(ph, dict):
            nodes["phase:" + str(ph.get("id"))] = {k: ph.get(k) for k in ("label", "period", "goal", "source") if ph.get(k)}
    return nodes, edges


def _revision_record(prev: Dict[str, Any], rep: Dict[str, Any], out: Path, stage: Path) -> Optional[Dict[str, Any]]:
    """A later build replacing an earlier published figure: record exactly what changed in the spec
    (the figure is regenerated from it), with both SVG hashes, so a revision can be reviewed and undone."""
    old_p, new_p = out / "source" / SPEC_NAME, stage / "source" / SPEC_NAME
    if (rep.get("edit") or {}).get("mode") == "inplace" or not (old_p.is_file() and new_p.is_file()):
        return None
    old, new = C.read_json(old_p, {}) or {}, C.read_json(new_p, {}) or {}
    if not old or old == new:
        return None
    bn, be = _spec_index(old)
    an, ae = _spec_index(new)
    diff = S.build_edit_diff(bn, an, be, ae)

    def fields(b: Dict[str, Any], a: Dict[str, Any]) -> Dict[str, Any]:
        return {k: [b.get(k), a.get(k)] for k in sorted(set(b) | set(a)) if b.get(k) != a.get(k)}

    fo, fn = old.get("figure") or {}, new.get("figure") or {}
    revs = [r for r in (C.read_json(C.paths()["work"] / "revisions.json", []) or []) if isinstance(r, dict)]
    rec = {"revision": len(revs) + 1, "time": time.strftime("%Y-%m-%dT%H:%M:%S"),
           "before_svg_sha256": ((prev.get("versions") or {}).get("svg_sha256")),
           "after_svg_sha256": ((rep.get("versions") or {}).get("svg_sha256")),
           "figure": fields(fo, fn), **diff,
           "node_changes": {k: fields(bn[k], an[k]) for k in diff["nodes"]["changed"]},
           "edge_changes": {k: fields(be[k], ae[k]) for k in diff["edges"]["changed"]},
           "rule": "the figure is regenerated from the edited route_spec.json; this list is the complete difference "
                   "between the previous and the new spec (the previous spec is kept as edit/previous/route_spec.json)"}
    n = sum(len(diff[g][k]) for g in ("nodes", "edges") for k in ("added", "removed", "changed")) + len(rec["figure"])
    rec["summary"] = (f"revision {rec['revision']}: {len(diff['nodes']['added'])} unit(s) added, {len(diff['nodes']['removed'])} removed, "
                      f"{len(diff['nodes']['changed'])} changed; {len(diff['edges']['added'])} connector(s) added, "
                      f"{len(diff['edges']['removed'])} removed, {len(diff['edges']['changed'])} changed"
                      + (f"; figure fields changed: {sorted(rec['figure'])}" if rec["figure"] else ""))
    rec["n_changes"] = n
    C.write_json(stage / "revision_diff.json", rec)
    revs.append({k: rec[k] for k in ("revision", "time", "before_svg_sha256", "after_svg_sha256", "summary")})
    C.write_json(C.paths()["work"] / "revisions.json", revs)
    return rec


def _published_rerun(rep: Dict[str, Any]) -> bool:
    """The published SVG must equal what the published source re-renders. Runs after result.json is written, so a
    cut-off here never leaves new files next to an old result."""
    files = (rep.get("main") or {}).get("files") or {}
    mf = files.get("make_figure")
    if not (mf and Path(mf).is_file() and files.get("svg")):
        return False
    chk = rep["main"].setdefault("checks", {}).setdefault("rerun", {})
    tmp = C.paths()["work"] / "pub_check.svg"
    try:
        r = subprocess.run([sys.executable, "-B", str(mf), str(tmp)], capture_output=True, text=True,
                           timeout=min(90.0, max(10.0, C.remaining_s() - 15.0)), cwd=str(Path(mf).parent))
        h = (r.stdout or "").strip().splitlines()[-1] if (r.stdout or "").strip() else ""
        pub = hashlib.sha256(Path(files["svg"]).read_bytes()).hexdigest()
        chk["published_rerun_ok"] = bool(h) and h == pub
        chk["published_svg_sha256"] = pub
    except Exception as e:
        chk["published_rerun_ok"] = None
        chk["published_detail"] = f"{type(e).__name__}: {str(e)[:100]}"
    finally:
        try:
            tmp.unlink()
        except FileNotFoundError:
            pass
    if isinstance(rep.get("reproduce"), dict):   # result.json and verification.json tell the same story
        rep["reproduce"]["rerun_identical"] = bool(chk.get("ok")) and chk.get("published_rerun_ok") is True
    return True


def _publish(stage: Path, out: Path, rep: Dict[str, Any]) -> None:
    files = (rep.get("main") or {}).get("files") or {}
    out.mkdir(parents=True, exist_ok=True)
    prev = C.read_json(C.paths()["work"] / "build_report.json", {}) or {}
    rev = _revision_record(prev, rep, out, stage)
    if rev:
        prev_dir = out / "edit" / "previous"
        prev_dir.mkdir(parents=True, exist_ok=True)
        shutil.copy2(str(out / "source" / SPEC_NAME), str(prev_dir / SPEC_NAME))
        _mv(stage / "revision_diff.json", out / "edit" / "revision_diff.json")
        rep["revision"] = {"file": "edit/revision_diff.json", "summary": rev["summary"], "revision": rev["revision"],
                           "previous_spec": f"edit/previous/{SPEC_NAME}"}
    # a renamed figure must not leave the old deliverables looking current
    new_names = {Path(str(v)).name for k, v in files.items() if k in ("svg", "pdf", "png") and v}
    for k in ("svg", "pdf", "png"):
        old_f = ((prev.get("main") or {}).get("files") or {}).get(k)
        if old_f and Path(str(old_f)).is_file() and Path(str(old_f)).parent == out and Path(str(old_f)).name not in new_names:
            (out / "edit" / "previous").mkdir(parents=True, exist_ok=True)
            _mv(Path(str(old_f)), out / "edit" / "previous" / Path(str(old_f)).name)
    for k in ("svg", "pdf", "png", "element_map", "element_map_csv", "source_to_elements"):
        v = files.get(k)
        if v and Path(v).is_file():
            dst = out / Path(v).name
            _mv(Path(v), dst)
            files[k] = str(dst)
        else:
            files[k] = None
    if files.get("make_figure") and (stage / "source").is_dir():
        dst_dir = out / "source"
        if dst_dir.is_dir():
            shutil.rmtree(str(dst_dir), ignore_errors=True)
        dst_dir.mkdir(parents=True, exist_ok=True)
        for f in (stage / "source").iterdir():
            if f.is_file():
                _mv(f, dst_dir / f.name)
        files["make_figure"] = str(dst_dir / "make_figure.py")
        files["spec"] = str(dst_dir / SPEC_NAME)
    else:
        files["make_figure"] = None
        files["spec"] = None
    ed = rep.get("edit") or {}
    for a in ed.get("assets") or []:
        src = stage / a
        if src.is_file():
            (out / a).parent.mkdir(parents=True, exist_ok=True)
            _mv(src, out / a)
    for name in ("before_after_diff.json", "change_records.json", "topology_signature.json"):
        src = stage / name
        if src.is_file():
            _mv(src, out / "edit" / name)
    if (out / "edit" / "before_after_diff.json").is_file() and ed:
        ed["diff_file"] = "edit/before_after_diff.json"
    if ed.get("mode") == "inplace":
        ed["edited_svg"], ed["edited_pdf"], ed["edited_png"] = files.get("svg"), files.get("pdf"), files.get("png")
    # contract-requested relative copies (e.g. figures/route.pdf)
    contract = (C.load_state().get("contract") or {})
    hints = contract.get("file_hints") or {}
    lists = contract.get("file_list") or {}
    cpaths: Dict[str, str] = {}
    orig_svg: Optional[Path] = None      # an edit's supplied figure, for contract paths that ask for the "before" file
    if ed.get("original"):
        orig_svg = Path(str(ed["original"]))
    elif ed.get("base"):
        orig_svg = C.paths()["input"] / str(ed["base"])
    if orig_svg is not None and orig_svg.is_file():   # the unedited figure, next to the edit records
        (out / "edit").mkdir(parents=True, exist_ok=True)
        keep = out / "edit" / ("original_" + orig_svg.name)
        shutil.copy2(str(orig_svg), str(keep))
        files["svg_original"] = str(keep)
        for a in _svg_assets(orig_svg):   # relative image links of the original keep working next to the copy
            src_a, dst_a = orig_svg.parent / a, out / "edit" / a
            try:
                if os.path.commonpath([str(dst_a.resolve()), str((out / "edit").resolve())]) == str((out / "edit").resolve()) \
                        and src_a.is_file():
                    dst_a.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(str(src_a), str(dst_a))
            except ValueError:
                pass
    for ext in ("svg", "pdf", "png"):
        pub = files.get(ext)
        if not (isinstance(pub, str) and Path(pub).is_file()):
            continue
        rels = ([str(hints[ext])] if hints.get(ext) else []) + [str(r) for r in lists.get(ext) or []]
        for raw in rels:
            rel = C.safe_relpath(raw)
            if not rel or rel == Path(pub).name:
                continue
            dst = out / rel
            try:
                if os.path.commonpath([str(dst.resolve().parent), str(out.resolve())]) != str(out.resolve()):
                    continue
            except ValueError:
                continue
            if ext == "svg" and files.get("svg_original") and C.looks_before(Path(rel).stem):
                dst.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(str(files["svg_original"]), str(dst))
                cpaths.setdefault("svg_before", rel)
                for a in _svg_assets(orig_svg) if orig_svg is not None else []:   # its linked images travel with it
                    src_a, dst_a = orig_svg.parent / a, dst.parent / a
                    try:
                        inside = os.path.commonpath([str(dst_a.resolve()), str(out.resolve())]) == str(out.resolve())
                    except ValueError:
                        inside = False
                    if inside and src_a.is_file() and src_a.resolve() != dst_a.resolve():
                        dst_a.parent.mkdir(parents=True, exist_ok=True)
                        shutil.copy2(str(src_a), str(dst_a))
                continue
            dst.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(pub, str(dst))
            cpaths.setdefault(ext, rel)
            if ext == "svg":   # linked rasters must sit next to every copy of the SVG
                for a in ed.get("assets") or []:
                    src_a, dst_a = out / a, dst.parent / a
                    if src_a.is_file() and src_a.resolve() != dst_a.resolve():
                        dst_a.parent.mkdir(parents=True, exist_ok=True)
                        shutil.copy2(str(src_a), str(dst_a))
    if cpaths:
        files["contract_paths"] = cpaths
    rep["main"]["files"] = files


def _names(spec: Dict[str, Any]) -> Dict[str, str]:
    fig = spec.get("figure") or {}
    default = "edited_figure" if (spec.get("edit") or {}).get("mode") == "inplace" else "figure"
    stem = re.sub(r"[^0-9A-Za-z._-]+", "_", str(fig.get("name") or default)).strip("_.") or default
    return {"stem": stem, "svg": f"{stem}.svg", "element_map": "element_map.json", "element_map_csv": "element_map.csv",
            "source_to_elements": "source_to_elements.json"}


def run_child() -> None:
    args = sys.argv[1:]
    stage = Path(args[args.index("--stage") + 1])
    stg = C.read_json(stage / "stage.json", {}) or {}
    names = stg.get("names") or {}
    spec = C.read_json(Path(stg["spec"]), {}) or {}
    brief = C.read_json(C.paths()["work"] / "brief.json", {}) or {}
    edit = spec.get("edit") if isinstance(spec.get("edit"), dict) else {}
    if edit.get("mode") == "inplace":
        rep = _render_inplace(spec, brief, stage, names)
        if spec.get("nodes") or spec.get("edges"):
            rep.setdefault("soft_warnings", []).append(
                {"code": "EDIT_NODES_IGNORED", "where": "nodes/edges",
                 "detail": "edit.mode inplace changes the supplied SVG through ops[] only; nodes/edges are ignored "
                           "(use edit.mode rebuild to redraw from them)"})
    else:
        diff = _rebuild_diff(spec, brief)
        if diff is not None:
            C.write_json(stage / "before_after_diff.json", diff)
        rep = render_stage(spec, brief, stage, names, stg.get("changes") or [])
        if diff is not None:
            rep["edit"] = {"mode": "rebuild", "base": edit.get("base"), "instructions": edit.get("instructions"),
                           "diff_file": "edit/before_after_diff.json", "added": diff.get("added"), "removed": diff.get("removed")}
    C.write_json(stage / "build_report.json", rep)
    sys.exit(2 if rep.get("hard_fails") else 0)


# --------------------------------------------------------------------------- main
def main() -> None:
    t0 = time.time()
    args = sys.argv[1:]
    if "--child" in args:
        return run_child()
    PP = C.paths()
    st = C.load_state()
    if not st.get("t0") or not (PP["work"] / "brief.json").exists():
        C.fail("NOT_PREPARED", "run prepare.py first", path=str(PP["work"] / "brief.json"))
    st["build_runs"] = st.get("build_runs", 0) + 1
    C.save_state(st)
    final = "--final" in args or bool(st.get("final")) or C.elapsed_total() > C.SOFT_DEADLINE_S
    spec_path = Path(args[args.index("--spec") + 1]) if "--spec" in args else PP["work"] / SPEC_NAME
    if not spec_path.exists():
        C.fail("SPEC_MISSING", f"write /app/work/{SPEC_NAME} first (format in SKILL.md)", path=str(spec_path))
    brief = C.read_json(PP["work"] / "brief.json", {}) or {}
    import finish

    try:
        raw_spec = json.loads(spec_path.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as e:
        finish.write_result(final=final, note=f"{SPEC_NAME} invalid JSON: {e}")
        C.fail("SPEC_JSON", f"invalid JSON: {e.msg} (line {e.lineno} col {e.colno})", path=str(spec_path))
    if not isinstance(raw_spec, dict):
        C.fail("SPEC_JSON", "the spec must be a JSON object", path=str(spec_path))
    if spec_path.resolve() != (PP["work"] / SPEC_NAME).resolve():
        C.write_json(PP["work"] / SPEC_NAME, raw_spec)
    spec, norm_changes = normalize_spec(raw_spec)
    errs = _spec_errors(spec)
    prev = C.read_json(PP["work"] / "build_report.json", {}) or {}
    if errs:
        kept = bool((prev.get("main") or {}).get("files", {}).get("svg"))
        C.write_json(PP["work"] / "last_spec_errors.json", {"errors": errs})
        finish.write_result(final=final, note=f"the latest {SPEC_NAME} was rejected (work/last_spec_errors.json)"
                            + ("; result.json still describes the previous build" if kept else ""))
        C.emit({"ok": False, "error_code": errs[0]["code"], "path": errs[0]["path"], "hint": errs[0]["hint"],
                "all_errors": errs[:12], "previous_figure_kept": kept, "elapsed": round(time.time() - t0, 1),
                "elapsed_total": C.elapsed_total(), "next": "repair_spec" if not final else "final"})
        sys.exit(2)
    C.write_json(PP["work"] / "route_spec.normalized.json", spec)

    run_id = f"{int(time.time() * 1000) % 100000000}"
    stage = PP["work"] / "staging" / f"run-{run_id}"
    stage.mkdir(parents=True, exist_ok=True)
    names = _names(spec)
    C.write_json(stage / "stage.json", {"names": names, "spec": str(PP["work"] / "route_spec.normalized.json"),
                                        "changes": norm_changes})
    timeout = min(max(60.0, C.remaining_s() - 30.0), 300.0)
    _t = os.environ.get("ROUTE_CHILD_TIMEOUT", "")
    if strict_num(_t):
        timeout = max(2.0, float(strict_num(_t) or 2.0))  # test-only override
    cmd = [sys.executable, "-B", str(Path(__file__).resolve()), "--child", "--stage", str(stage)]
    try:
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
    except subprocess.TimeoutExpired:
        keep = bool((prev.get("main") or {}).get("files", {}).get("svg"))
        fail_rep = {"main": {"files": {}}, "fatal": True, "soft_warnings": [],
                    "hard_fails": [{"code": "BUILD_TIMEOUT", "where": "render", "hint": hint("BUILD_TIMEOUT"),
                                    "detail": f"render exceeded {timeout:.0f} s"}],
                    "uncertainty": {"runtime_failure": [{"code": "BUILD_TIMEOUT", "detail": f"render exceeded {timeout:.0f} s"}]},
                    "summary": "render timed out" + ("; previous figure kept" if keep else "")}
        C.write_json(PP["work"] / "last_failed_report.json", fail_rep)
        finish.write_result(final=final, note="build.py: render timed out")
        C.emit({"ok": False, "error_code": "BUILD_TIMEOUT", "path": "render", "hint": hint("BUILD_TIMEOUT"),
                "previous_figure_kept": keep, "next": "repair_spec" if not final else "final",
                "elapsed": round(time.time() - t0, 1), "elapsed_total": C.elapsed_total()})
        sys.exit(124)
    new_rep = C.read_json(stage / "build_report.json", {}) or {}
    if not new_rep or new_rep.get("fatal") or not ((new_rep.get("main") or {}).get("files") or {}).get("svg"):
        keep = bool((prev.get("main") or {}).get("files", {}).get("svg"))
        codes = [h.get("code") for h in new_rep.get("hard_fails") or []]
        code = codes[0] if codes else "BUILD_CRASH"
        detail = (r.stderr or r.stdout or f"child exited rc={r.returncode}")[-300:]
        fail_rep = new_rep if new_rep.get("hard_fails") else {
            "main": {"files": {}}, "fatal": True, "soft_warnings": [],
            "hard_fails": [{"code": code, "where": "render", "hint": hint(code), "detail": detail}],
            "uncertainty": {"runtime_failure": [{"code": code, "detail": detail[:200]}]},
            "summary": f"build failed ({code})"}
        C.write_json(PP["work"] / "last_failed_report.json", fail_rep)
        finish.write_result(final=final, note=f"build.py: staged render rejected ({code}); "
                            + ("previous figure kept" if keep else "nothing published"))
        C.emit({"ok": False, "error_code": code, "path": "render", "hint": hint(code),
                "hard_fails": (new_rep.get("hard_fails") or [])[:10], "detail": detail if not codes else "",
                "previous_figure_kept": keep, "next": "repair_spec" if not final else "final",
                "elapsed": round(time.time() - t0, 1), "elapsed_total": C.elapsed_total()})
        sys.exit(1)
    prev_ok = bool(((prev.get("main") or {}).get("files") or {}).get("svg")) and not prev.get("hard_fails") \
        and not prev.get("fatal")
    if new_rep.get("hard_fails") and prev_ok:
        # never replace a verified figure with one that fails a check: keep it, report the revision's failures
        C.write_json(PP["work"] / "last_failed_report.json", new_rep)
        shutil.rmtree(str(stage), ignore_errors=True)
        finish.write_result(final=final, note="build.py: revision failed a check; the previous verified figure is kept")
        C.emit({"ok": False, "status": "partial", "hard_fails": (new_rep.get("hard_fails") or [])[:10],
                "previous_figure_kept": True, "next": "repair_spec" if not final else "final",
                "summary": "revision not published: " + str(new_rep.get("summary", "")),
                "elapsed": round(time.time() - t0, 1), "elapsed_total": C.elapsed_total()})
        sys.exit(1)
    _publish(stage, PP["output"], new_rep)
    C.write_json(PP["work"] / "build_report.json", new_rep)
    C.write_json(PP["work"] / "published_spec.json", raw_spec)   # the spec behind the figure now in /app/output
    for stale in ("last_failed_report.json", "last_spec_errors.json"):
        try:
            (PP["work"] / stale).unlink()
        except FileNotFoundError:
            pass
    shutil.rmtree(str(stage), ignore_errors=True)
    wr = finish.write_result(final=final, note="build.py: staged render verified and published to /app/output")
    if _published_rerun(new_rep):
        C.write_json(PP["work"] / "build_report.json", new_rep)
        wr = finish.write_result(final=final, note="build.py: staged render verified and published to /app/output")
    hard = list(new_rep.get("hard_fails") or [])
    def _hk(h: Dict[str, Any]) -> Tuple[Any, str]:   # `where` may be a list (contract fields)
        return h.get("code"), json.dumps(h.get("where"), sort_keys=True, default=str)
    seen = {_hk(h) for h in hard}
    for h in wr.get("hard_fails") or []:
        if _hk(h) not in seen:
            hard.append(h)
            seen.add(_hk(h))
    status = "complete" if not hard else "partial"
    contract_codes = {"CONTRACT_FIELD_UNFILLED", "CONTRACT_SCHEMA_VIOLATION", "CONTRACT_STATUS_CONFLICT", "CONTRACT_FIELD_GUESSED"}
    figure_hard = [h for h in hard if str(h.get("code")) not in contract_codes]
    nxt = "done" if not hard else ("repair_spec" if not final else "final")
    if hard and not final:
        if not figure_hard:
            nxt = "repair_contract"
        elif C.host_limited(figure_hard):   # the host lacks a renderer / font: a new spec cannot fix it
            nxt = "repair_contract" if len(figure_hard) < len(hard) else "done"
    soft = list(new_rep.get("soft_warnings") or [])
    if (wr.get("guessed") or wr.get("omitted")) and nxt == "done" and not final:
        nxt = "repair_contract"
    if wr.get("guessed") or wr.get("omitted"):
        soft.insert(0, {"code": "CONTRACT_FIELD_GUESSED", "where": (wr.get("guessed") or []) + (wr.get("omitted") or []),
                        "detail": "no automatic value for these contract fields (filled with the figure summary / optional ones "
                                  "omitted): put the real content in route_spec.json contract_values and run finish.py"})
    C.emit({"ok": not hard, "status": status, "hard_fails": hard[:12],
            "soft_warnings": [{k: w.get(k) for k in ("code", "where", "detail") if w.get(k)} for w in soft[:14]],
            "next": nxt, "summary": new_rep.get("summary", ""), "result": str(PP["output"] / "result.json"),
            "elapsed": round(time.time() - t0, 1), "elapsed_total": C.elapsed_total()})


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as e:
        C.fail("BUILD_CRASH", f"{type(e).__name__}: {e}", path="build.py", exit_code=3)
