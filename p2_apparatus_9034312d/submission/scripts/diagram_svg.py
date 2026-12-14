#!/usr/bin/env python3
"""Engineering-diagram engine for experimental apparatus, numbered process flows and
phased technical roadmaps.

One structured intermediate representation (nodes / ports / edges / phases / insets)
-> one pixel coordinate system -> layered grid layout -> port-level orthogonal A*
routing (no edge crosses a non-endpoint node; loops use an outer channel, or a direct route when no channel is clean) ->
layered editable SVG with real <text> -> independent read-back + geometry checks.

Pure standard library; deterministic (same spec -> byte-identical SVG).
"""
from __future__ import annotations

import hashlib
import heapq
import json
import math
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).resolve().parent))
import common as C  # noqa: E402

MM = 96.0 / 25.4  # the only unit conversion: mm -> px, done once at the entry
MODES = ("apparatus", "process", "roadmap")
FLOW_TYPES = ("material", "energy", "information", "waste", "sequence", "dependency")
LOOP_ROLES = ("loop", "recycle", "return", "feedback", "repeat")

_DEFAULT_FLOWS = {
    "material": {"stroke": "#1F5A8A", "width": 2.4, "dash": "", "head": "triangle",
                 "en": "Material flow", "zh": "物料流"},
    "energy": {"stroke": "#C85A17", "width": 2.2, "dash": "8 4", "head": "barb",
               "en": "Energy (heat / power / light)", "zh": "能量流（热/电/光）"},
    "information": {"stroke": "#1B7F6E", "width": 1.5, "dash": "2.5 3.5", "head": "open",
                    "en": "Information / control signal", "zh": "信息/控制信号"},
    "waste": {"stroke": "#6E6E6E", "width": 1.8, "dash": "10 3 2 3", "head": "triangle",
              "en": "Waste / exhaust outlet", "zh": "废料/尾气出口"},
    "sequence": {"stroke": "#2F3B48", "width": 1.8, "dash": "", "head": "triangle",
                 "en": "Step order", "zh": "步骤顺序"},
    "dependency": {"stroke": "#6A4C93", "width": 1.6, "dash": "6 3", "head": "open",
                   "en": "Depends on (input -> output)", "zh": "依赖关系（前序产出→后续输入）"},
}


def _load_styles() -> Dict[str, Any]:
    here = Path(__file__).resolve().parent
    p = here / "flow_styles.json"  # a self-contained source/ package keeps its own copy
    if not p.is_file():
        p = here.parent / "resources" / "flow_styles.json"
    try:
        d = json.loads(p.read_text(encoding="utf-8"))
        flows = {k: {**_DEFAULT_FLOWS.get(k, {}), **v} for k, v in (d.get("flows") or {}).items()}
        for k, v in _DEFAULT_FLOWS.items():
            flows.setdefault(k, v)
        d["flows"] = flows
        return d
    except Exception:
        return {"flows": dict(_DEFAULT_FLOWS), "categories": {}, "node_kinds": {}}


STYLES = _load_styles()
FLOWS: Dict[str, Dict[str, Any]] = STYLES["flows"]

# kind -> (category, icon)
_DEFAULT_KINDS: Dict[str, Tuple[str, Optional[str]]] = {
    "source": ("material", "bottle"), "reagent": ("material", "bottle"), "gas_supply": ("material", "cylinder"),
    "vessel": ("material", "beaker"), "tank": ("material", "beaker"), "reservoir": ("material", "beaker"),
    "pump": ("material", "pump"), "valve": ("material", "valve"), "mixer": ("material", "mixer"),
    "reactor": ("material", "reactor"), "column": ("material", "column"), "separator": ("material", "column"),
    "filter": ("material", "filter"), "sample": ("material", "tube"), "instrument": ("material", "dial"),
    "component": ("material", None), "chip": ("material", "chip"), "electrode": ("energy", "electrode"),
    "heater": ("energy", "heater"), "cooler": ("energy", "cooler"), "light_source": ("energy", "light"),
    "power_supply": ("energy", "power"), "energy": ("energy", "power"),
    "sensor": ("information", "gauge"), "detector": ("information", "screen"), "analyzer": ("information", "screen"),
    "controller": ("information", "monitor"), "computer": ("information", "monitor"),
    "collector": ("output", "tube"), "product": ("output", "tube"), "waste": ("waste", "drain"),
    "start": ("terminal", None), "end": ("terminal", None), "step": ("step", None), "decision": ("decision", None),
    "data": ("data", None), "output": ("output", None),
    "goal": ("goal", None), "input": ("input", None), "method": ("method", None), "task": ("method", None),
    "milestone": ("milestone", None), "deliverable": ("output", None), "unspecified": ("material", None),
}
NODE_KINDS: Dict[str, Tuple[str, Optional[str]]] = dict(_DEFAULT_KINDS)
for _k, _v in (STYLES.get("node_kinds") or {}).items():
    if isinstance(_v, dict):
        NODE_KINDS[_k] = (str(_v.get("category") or "material"), _v.get("icon"))

_DEFAULT_CATS = {
    "material": ("#EAF2FA", "#1F5A8A"), "energy": ("#FCEFE6", "#B4501A"), "information": ("#E6F4F1", "#1B7F6E"),
    "output": ("#EEF0F3", "#3F4A57"), "waste": ("#F4F4F4", "#6E6E6E"), "terminal": ("#E9EDF2", "#2F3B48"),
    "step": ("#FFFFFF", "#2F3B48"), "decision": ("#FFF6DD", "#8A6100"), "data": ("#F4F1FA", "#5B4B8A"),
    "goal": ("#F3ECFB", "#6A4C93"), "input": ("#EEF3FF", "#3B5BA9"), "method": ("#FFFFFF", "#2F3B48"),
    "milestone": ("#FFF4D6", "#A86B0C"),
}
CATS: Dict[str, Tuple[str, str]] = dict(_DEFAULT_CATS)
for _k, _v in (STYLES.get("categories") or {}).items():
    if isinstance(_v, dict) and _v.get("fill") and _v.get("stroke"):
        CATS[_k] = (str(_v["fill"]), str(_v["stroke"]))
CAT_NAMES = {
    "material": ("Material-handling unit", "物料处理单元"), "energy": ("Energy / heating / light unit", "能量/加热/光源单元"),
    "information": ("Sensing / control unit", "检测/控制单元"), "output": ("Product / output", "产物/输出"),
    "waste": ("Waste outlet", "废料出口"), "input": ("Input", "输入"), "method": ("Method / task", "方法/任务"),
    "milestone": ("Milestone / deliverable gate", "里程碑/交付节点"), "goal": ("Goal", "目标"),
    "decision": ("Decision / exit check", "判断/终止条件"), "terminal": ("Start / end", "开始/结束"),
    "step": ("Process step", "工艺步骤"), "data": ("Data / record", "数据/记录"),
}
LANE_OF_KIND = {"goal": "goal", "input": "input", "data": "input", "method": "method", "task": "method", "step": "method",
                "output": "output", "deliverable": "output", "milestone": "output", "decision": "method"}
LANE_NAMES = {"goal": ("Goal", "目标"), "input": ("Input", "输入"), "method": ("Method / task", "方法/任务"),
              "output": ("Output / milestone", "产出/里程碑")}

FS = 11.0          # node label font size (px)
FS_SUB = 9.2       # parameter line font size
FS_EDGE = 9.0      # edge label font size
LH = FS * 1.3
LH_SUB = FS_SUB * 1.3
STUB = 14.0        # straight stub leaving / entering a port
OBS_M = 9.0        # obstacle margin around nodes for routing
ARROW = 9.0
LABEL_W = 92.0     # connector labels wrap at this width (px)


class SpecError(Exception):
    pass


# --------------------------------------------------------------------------- small helpers
def f2(x: float) -> float:
    v = round(float(x), 2)
    return 0.0 if v == 0 else v


def esc(s: Any) -> str:
    return (str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace('"', "&quot;").replace("'", "&#39;"))


def sid(prefix: str, raw: str) -> str:
    slug = re.sub(r"[^A-Za-z0-9_-]+", "_", str(raw)).strip("_")[:28] or "x"
    return f"{prefix}-{slug}-{hashlib.sha256(str(raw).encode('utf-8')).hexdigest()[:4]}"


def _is_wide(ch: str) -> bool:
    o = ord(ch)
    return (0x2E80 <= o <= 0x9FFF) or (0xF900 <= o <= 0xFAFF) or (0xFF00 <= o <= 0xFFEF) or (0x3000 <= o <= 0x303F)


def text_w(text: str, fs: float = FS, bold: bool = False) -> float:
    w = 0.0
    for ch in str(text or ""):
        if _is_wide(ch):
            w += 1.0 * fs
        elif ch in "WM@%&":
            w += 0.86 * fs
        elif ch.isupper() or ch.isdigit():
            w += 0.64 * fs if ch.isupper() else 0.56 * fs
        elif ch in "il1I.,:;!'|`()[] ":
            w += 0.3 * fs
        else:
            w += 0.54 * fs
    return w * (1.07 if bold else 1.0)


def wrap(text: str, max_w: float, fs: float = FS, bold: bool = False, max_lines: int = 6) -> List[str]:
    """Measured greedy wrap: CJK breaks between characters, Latin at spaces / hyphens /
    slashes. Never truncates characters."""
    out: List[str] = []
    for para in str(text or "").replace("\\n", "\n").split("\n"):
        toks = re.findall(r"\(?[<>\u2265\u2264~\u00b1]?\d+(?:[.,]\d+)?\s?(?:[A-Za-z\u00b5\u03bc\u03a9\u00b0%\u2030]+[A-Za-z0-9\u00b5\u03bc\u00b0%/\u00b7\u207b\u00b9\u00b2\u00b3]*\)?[,;.]?|%)"
                          r"|[\u2e80-\u9fff\uf900-\ufaff\uff00-\uffef\u3000-\u303f]|[^\s\u2e80-\u9fff\uf900-\ufaff\uff00-\uffef\u3000-\u303f/-]+[/-]?|[/-]|\s+", para)
        line = ""
        for t in toks:
            cand = line + t
            if line and text_w(cand.rstrip(), fs, bold) > max_w and not t.isspace():
                out.append(line.rstrip())
                line = t.lstrip()
            else:
                line = cand
        if line.strip() or not out:
            out.append(line.strip())
    if len(out) > max_lines:  # never drop text: merge the tail into the last allowed line
        out = out[:max_lines - 1] + [" ".join(out[max_lines - 1:])]
    return [l for l in out if l != ""] or [""]


def has_cjk(s: str) -> bool:
    return C.has_cjk(str(s or ""))


def _src_list(v: Any) -> List[str]:
    if isinstance(v, list):
        return [str(x).strip() for x in v if str(x).strip()]
    if v is None:
        return []
    s = str(v).strip()
    return [s] if s else []


FLOW_ALIAS = {"mass": "material", "fluid": "material", "liquid": "material", "gas": "material", "sample": "material",
              "reagent": "material", "物料": "material", "物质": "material", "物质流": "material", "物料流": "material",
              "heat": "energy", "power": "energy", "electric": "energy", "electricity": "energy", "light": "energy",
              "irradiation": "energy", "能量": "energy", "能量流": "energy", "signal": "information", "control": "information",
              "data": "information", "info": "information", "信息": "information", "信息流": "information", "信号": "information",
              "exhaust": "waste", "effluent": "waste", "废料": "waste", "废液": "waste", "废气": "waste", "排放": "waste",
              "step": "sequence", "order": "sequence", "next": "sequence", "process": "sequence", "流程": "sequence",
              "depends": "dependency", "depends_on": "dependency", "依赖": "dependency", "支撑": "dependency"}


def flow_known(raw: Any) -> bool:
    fl = str(raw or "").strip().lower()
    return (not fl) or fl in FLOW_TYPES or fl in FLOW_ALIAS


def edge_flow(e: Dict[str, Any], mode: str) -> str:
    fl = str(e.get("flow") or e.get("type") or "").strip().lower()
    fl = FLOW_ALIAS.get(fl, fl)
    if fl in FLOW_TYPES:
        return fl
    return {"apparatus": "material", "process": "sequence", "roadmap": "dependency"}.get(mode, "sequence")


def is_loop(e: Dict[str, Any]) -> bool:
    return str(e.get("role") or e.get("kind") or "").strip().lower() in LOOP_ROLES or bool(e.get("loop"))


def edge_key(e: Dict[str, Any]) -> str:
    return str(e.get("id") or f"{e.get('from')}->{e.get('to')}")


# --------------------------------------------------------------------------- node measurement
def _lang_zh(spec: Dict[str, Any]) -> bool:
    lang = str((spec.get("figure") or {}).get("lang") or "").lower()
    if lang:
        return lang.startswith("zh")
    blob = " ".join([str((spec.get("figure") or {}).get("title") or "")] +
                    [str(n.get("label") or "") for n in spec.get("nodes") or [] if isinstance(n, dict)])
    return has_cjk(blob)


def measure_node(n: Dict[str, Any], mode: str) -> Dict[str, Any]:
    kind = str(n.get("kind") or {"apparatus": "component", "process": "step", "roadmap": "method"}[mode]).lower()
    cat, icon = NODE_KINDS.get(kind, ("material" if mode == "apparatus" else "step", None))
    if mode != "apparatus":
        icon = None
    label = str(n.get("label") or n.get("id"))
    maxw = float(n.get("max_width") or {"apparatus": 112, "process": 168, "roadmap": 150}[mode])
    if kind == "decision":
        maxw = min(maxw, 104)
    lines = wrap(label, maxw, FS, bold=(kind in ("milestone", "goal")))
    params = n.get("params")
    if isinstance(params, list):
        params = " · ".join(str(p) for p in params if str(p).strip())
    sub = wrap(str(params), maxw + 10, FS_SUB, max_lines=4) if params else []
    tw = max([text_w(l, FS, kind in ("milestone", "goal")) for l in lines] + [text_w(l, FS_SUB) for l in sub] + [20])
    th = len(lines) * LH + (len(sub) * LH_SUB + 2 if sub else 0)
    icon_w = 24.0 if icon else 0.0
    pad_x, pad_y = 10.0, 7.0
    if kind == "milestone":
        icon_w = 18.0
    w = max(74.0, tw + 2 * pad_x + icon_w)
    h = max(34.0, th + 2 * pad_y)
    if kind == "decision":
        w = 2.0 * (tw / 2 + 8) * 2 * 0.5 + tw * 0.9 + 24
        h = 2.0 * (th + 10)
    elif kind == "data":
        w += 18
    elif kind in ("start", "end"):
        w += 12
    return {"id": str(n.get("id")), "label": label, "lines": lines, "sub": sub, "kind": kind, "cat": cat,
            "icon": icon, "no": str(n.get("no") or "").strip(), "w": f2(w), "h": f2(h), "icon_w": icon_w,
            "src": _src_list(n.get("source")), "certainty": str(n.get("certainty") or "confirmed"),
            "raw": n, "ports": {}}


# --------------------------------------------------------------------------- grid assignment
def _cycle_free_edges(ids: List[str], edges: List[Tuple[str, str, int]]) -> set:
    """Indices of edges kept after DFS back-edge removal (deterministic)."""
    adj: Dict[str, List[Tuple[str, int]]] = {i: [] for i in ids}
    for a, b, k in edges:
        if a in adj and b in adj and a != b:
            adj[a].append((b, k))
    state: Dict[str, int] = {}
    keep = set()
    for root in ids:
        if root in state:
            continue
        stack = [(root, iter(adj[root]))]
        state[root] = 1
        while stack:
            v, it = stack[-1]
            nxt = next(it, None)
            if nxt is None:
                state[v] = 2
                stack.pop()
                continue
            w, k = nxt
            if state.get(w) == 1:
                continue  # back edge -> dropped from layering
            keep.add(k)
            if w not in state:
                state[w] = 1
                stack.append((w, iter(adj[w])))
    return keep


def _layers(ids: List[str], edges: List[Tuple[str, str]], side_nodes: set) -> Tuple[Dict[str, int], Dict[str, int]]:
    """Longest-path layering + source compaction + barycentric ordering + median row alignment.
    Returns (layer, slot)."""
    idx = [(a, b, k) for k, (a, b) in enumerate(edges)]
    keep = _cycle_free_edges(ids, idx)
    fwd = [(a, b) for (a, b, k) in idx if k in keep and a != b]
    preds: Dict[str, List[str]] = {i: [] for i in ids}
    succs: Dict[str, List[str]] = {i: [] for i in ids}
    for a, b in fwd:
        preds[b].append(a)
        succs[a].append(b)
    layer: Dict[str, int] = {}
    order = list(ids)
    # Kahn topological order (ties by input order)
    indeg = {i: 0 for i in ids}
    for a, b in fwd:
        indeg[b] += 1
    ready = [i for i in ids if indeg[i] == 0]
    topo: List[str] = []
    while ready:
        v = ready.pop(0)
        topo.append(v)
        for w in succs[v]:
            indeg[w] -= 1
            if indeg[w] == 0:
                ready.append(w)
                ready.sort(key=order.index)
    for v in ids:
        if v not in topo:
            topo.append(v)
    for v in topo:
        layer[v] = max([layer[p] + 1 for p in preds[v] if p in layer] + [0])
    # side nodes (waste / outputs hanging off one step) sit beside their source
    for v in topo:
        if v in side_nodes and len(preds[v]) == 1 and not succs[v]:
            layer[v] = layer[preds[v][0]]
    # compaction: every unit with successors sits right before its earliest successor (sources and
    # feed chains are pulled next to the unit they feed instead of starting at the far left)
    for v in reversed(topo):
        if succs[v] and v not in side_nodes:
            want = min(layer[s] for s in succs[v]) - 1
            if want > layer[v] and all(layer[p] < want for p in preds[v]):
                layer[v] = want
    # barycentric ordering inside layers
    nl = max(layer.values()) + 1 if layer else 1
    by: Dict[int, List[str]] = {L: [v for v in ids if layer[v] == L] for L in range(nl)}
    pos = {v: i for L in by for i, v in enumerate(by[L])}
    for it in range(8):
        rng = range(1, nl) if it % 2 == 0 else range(nl - 2, -1, -1)
        for L in rng:
            def bary(v: str) -> float:
                nb = preds[v] if it % 2 == 0 else succs[v]
                nb = [u for u in nb if u in pos and layer[u] != layer[v]]
                return sum(pos[u] for u in nb) / len(nb) if nb else pos[v]
            by[L].sort(key=lambda v: (v in side_nodes, bary(v), ids.index(v)))
            for i, v in enumerate(by[L]):
                pos[v] = i
    # median alignment: chains share a slot (straight connectors)
    slot = {v: pos[v] for v in ids}
    for sweep in range(3):
        for L in (range(nl) if sweep != 1 else range(nl - 1, -1, -1)):
            prev = -10 ** 6
            for v in by[L]:
                nb = [u for u in (preds[v] + succs[v]) if layer.get(u) != L]
                if nb:
                    vals = sorted(slot[u] for u in nb)
                    want = vals[(len(vals) - 1) // 2]
                else:
                    want = slot[v]
                if v in side_nodes and preds[v]:
                    want = max(want, slot[preds[v][0]] + 1)
                slot[v] = max(want, prev + 1)
                prev = slot[v]
    lo = min(slot.values()) if slot else 0
    return layer, {v: s - lo for v, s in slot.items()}


def assign_grid(mode: str, direction: str, M: Dict[str, Dict[str, Any]], edges: List[Dict[str, Any]],
                spec: Dict[str, Any]) -> Dict[str, Any]:
    ids = list(M.keys())
    meta: Dict[str, Any] = {"lanes": [], "phases": []}
    if mode == "roadmap":
        phases = [p for p in spec.get("phases") or [] if isinstance(p, dict)]
        ph_ids = [str(p.get("id")) for p in phases]
        for v in ids:
            ph = str(M[v]["raw"].get("phase") or "")
            if ph and ph not in ph_ids:
                ph_ids.append(ph)
                phases.append({"id": ph, "label": ph})
        if not ph_ids:
            ph_ids = ["P1"]
            phases = [{"id": "P1", "label": "Phase 1"}]
        lanes_spec = [l for l in spec.get("lanes") or [] if isinstance(l, dict)]
        lane_ids = [str(l.get("id")) for l in lanes_spec]
        used = []
        for v in ids:
            ln = str(M[v]["raw"].get("lane") or LANE_OF_KIND.get(M[v]["kind"], "method"))
            M[v]["lane"] = ln
            if ln not in used:
                used.append(ln)
        if not lane_ids:
            lane_ids = [l for l in ("goal", "input", "method", "output") if l in used] + \
                       [l for l in used if l not in ("goal", "input", "method", "output")]
        else:
            lane_ids += [l for l in used if l not in lane_ids]
        cells: Dict[Tuple[int, int], List[str]] = {}
        for v in ids:
            ph = str(M[v]["raw"].get("phase") or ph_ids[0])
            c, r = ph_ids.index(ph), lane_ids.index(M[v]["lane"])
            cells.setdefault((c, r), []).append(v)
        for (c, r), vs in cells.items():
            for k, v in enumerate(vs):
                M[v].update({"col": c, "row": r, "stack": k})
        meta.update({"phases": phases, "phase_ids": ph_ids,
                     "lanes": [next((l for l in lanes_spec if str(l.get("id")) == lid), {"id": lid}) for lid in lane_ids],
                     "lane_ids": lane_ids, "ncols": len(ph_ids), "nrows": len(lane_ids)})
        return meta

    # apparatus / process: layered layout on the forward (non-loop) edges
    if mode == "apparatus":
        main_flows = ("material", "waste", "sequence")
        main = [v for v in ids if any((str(e.get("from")) == v or str(e.get("to")) == v) and edge_flow(e, mode) in main_flows
                                      for e in edges)]
        if not main:
            main = list(ids)
        aux = [v for v in ids if v not in main]
    else:
        main, aux = list(ids), []
    lay_edges = [(str(e.get("from")), str(e.get("to"))) for e in edges
                 if not is_loop(e) and str(e.get("from")) in main and str(e.get("to")) in main
                 and (mode != "apparatus" or edge_flow(e, mode) in ("material", "waste", "sequence"))]
    side = {v for v in main if M[v]["kind"] in ("waste",) or M[v]["raw"].get("side")}
    layer, slot = _layers(main, lay_edges, side)
    for v in ids:
        M[v].update({"band": 0, "bdir": 1, "stack": 0})
    for v in main:
        if direction == "LR":
            M[v].update({"col": layer[v], "row": slot[v]})
        else:
            M[v].update({"row": layer[v], "col": slot[v]})
    explicit = any(isinstance(M[v]["raw"].get("col"), int) or isinstance(M[v]["raw"].get("row"), int) for v in ids)
    wrap_opt = (spec.get("figure") or {}).get("wrap")
    fold = {"bands": 1, "m": 10 ** 6, "span": 0}
    if not explicit and wrap_opt is not False:
        fold = _snake({v: M[v] for v in main}, direction, spec, force=bool(wrap_opt), aux_rows=bool(aux))
    if aux:
        _place_aux(M, main, aux, edges, direction, fold)
    for v in ids:  # explicit overrides win
        raw = M[v]["raw"]
        if isinstance(raw.get("col"), int):
            M[v]["col"] = raw["col"]
        if isinstance(raw.get("row"), int):
            M[v]["row"] = raw["row"]
    seen: Dict[Tuple[int, int], str] = {}
    for v in ids:  # resolve explicit-override collisions deterministically
        key = (M[v]["col"], M[v]["row"])
        while key in seen:
            key = (key[0], key[1] + 1) if direction == "LR" else (key[0] + 1, key[1])
        M[v]["col"], M[v]["row"] = key
        seen[key] = v
    for ax in ("col", "row"):  # compact: no empty grid lines
        used_vals = sorted({M[v][ax] for v in ids})
        remap = {u: i for i, u in enumerate(used_vals)}
        for v in ids:
            M[v][ax] = remap[M[v][ax]]
    meta.update({"ncols": max(M[v]["col"] for v in ids) + 1, "nrows": max(M[v]["row"] for v in ids) + 1,
                 "bands": fold["bands"]})
    return meta


def _snake(M: Dict[str, Dict[str, Any]], direction: str, spec: Dict[str, Any], force: bool, aux_rows: bool) -> Dict[str, Any]:
    """Boustrophedon fold: a long chain is folded into bands (LR -> stacked row bands, TB ->
    side-by-side column bands) so the figure fits a journal / slide width instead of a strip.
    Each band keeps one spare grid line on both sides for energy / control units."""
    none = {"bands": 1, "m": 10 ** 6, "span": 0}
    if not M:
        return none
    fig = spec.get("figure") or {}
    axis = "col" if direction == "LR" else "row"
    other = "row" if axis == "col" else "col"
    vals = sorted({n[axis] for n in M.values()})
    n_axis = vals[-1] - vals[0] + 1
    if n_axis < 5:
        return none
    sizes: Dict[int, float] = {}
    for n in M.values():
        sizes[n[axis]] = max(sizes.get(n[axis], 0.0), n["w"] if axis == "col" else n["h"])
    gap = 56.0 if axis == "col" else 44.0
    est = sum(sizes.values()) + gap * (n_axis - 1) + 60
    limit = float(fig.get("width_mm") or 180) * MM * 1.12 if axis == "col" else float(fig.get("height_mm") or 230) * MM * 1.05
    # widen up to ~1.6x the requested width before folding: a folded chain doubles back and its
    # loops and feeds get long; the widening is recorded as a change
    widen = 1.0 if fig.get("strict_width") else 1.6
    if est <= limit * (widen if axis == "col" else 1.0) and not force:
        return none
    k = max(2, int(math.ceil(est / max(limit, 300.0))))
    m = max(3, int(math.ceil(n_axis / k)))
    k = int(math.ceil(n_axis / m))
    if k < 2:
        return none
    lo_o = min(n[other] for n in M.values())
    span = max(n[other] for n in M.values()) - lo_o + 1
    stride = span + (2 if aux_rows else 0)
    for n in M.values():
        c = n[axis] - vals[0]
        b = c // m
        loc = c % m
        n["band"], n["bdir"] = b, (1 if b % 2 == 0 else -1)
        n[axis] = loc if b % 2 == 0 else (m - 1 - loc)
        n[other] = (n[other] - lo_o) + b * stride + (1 if aux_rows else 0)
    return {"bands": k, "m": m, "span": span, "stride": stride, "axis": axis, "other": other, "aux_rows": aux_rows}


def _place_aux(M: Dict[str, Dict[str, Any]], main: List[str], aux: List[str], edges: List[Dict[str, Any]],
               direction: str, fold: Dict[str, Any]) -> None:
    """Energy units go on the grid line above their band, sensing/control units below it,
    at the mean position of their partners, never in the column where the chain turns."""
    axis = "col" if direction == "LR" else "row"
    other = "row" if axis == "col" else "col"
    taken: set = {(M[v]["col"], M[v]["row"]) for v in main}
    k, m = fold.get("bands", 1), fold.get("m", 10 ** 6)
    for v in aux:
        nbrs = [str(e.get("to")) if str(e.get("from")) == v else str(e.get("from")) for e in edges
                if v in (str(e.get("from")), str(e.get("to")))]
        nb = [u for u in nbrs if u in main]
        bands = [M[u]["band"] for u in nb] or [0]
        band = max(set(bands), key=lambda b_: (bands.count(b_), -b_))
        nb_b = [u for u in nb if M[u]["band"] == band] or nb
        pos = [M[u][axis] for u in nb_b] or [0]
        want = int(math.floor(sum(pos) / len(pos) + 0.5))
        band_lines = [M[u][other] for u in main if M[u]["band"] == band] or [0]
        top = M[v]["cat"] == "energy"
        if M[v]["raw"].get("band") in ("top", "bottom"):
            top = M[v]["raw"]["band"] == "top"
        line = (min(band_lines) - 1) if top else (max(band_lines) + 1)
        forbid = set()
        if k > 1:
            if not top and band < k - 1:
                forbid.add(m - 1 if band % 2 == 0 else 0)
            if top and band > 0:
                forbid.add(m - 1 if (band - 1) % 2 == 0 else 0)
        for d in (0, 1, -1, 2, -2, 3, -3, 4, -4, 5, -5, 6, -6, 7, -7):
            c = want + d
            if c in forbid:
                continue
            cell = (c, line) if axis == "col" else (line, c)
            if cell not in taken:
                M[v][axis], M[v][other] = c, line
                M[v]["band"], M[v]["bdir"] = band, (1 if band % 2 == 0 else -1)
                taken.add(cell)
                break


# --------------------------------------------------------------------------- coordinates
def place(M: Dict[str, Dict[str, Any]], meta: Dict[str, Any], mode: str, direction: str, edges: List[Dict[str, Any]],
          gx: float, gy: float, ox: float, oy: float) -> Dict[str, Any]:
    ncols, nrows = meta["ncols"], meta["nrows"]
    col_w = [0.0] * ncols
    row_h = [0.0] * nrows
    stacks: Dict[Tuple[int, int], List[str]] = {}
    for v, n in M.items():
        stacks.setdefault((n["col"], n["row"]), []).append(v)
    # units stacked in one cell sit 14 px apart, unless a connector joins the two: then leave room for a
    # straight drop with an arrowhead (and its label) instead of a detour around the cell
    linked: Dict[Tuple[str, str], float] = {}
    for e in edges:
        a_, b_ = str(e.get("from")), str(e.get("to"))
        if a_ in M and b_ in M:
            nl = len(wrap(str(e.get("label") or ""), LABEL_W, FS_EDGE)) if e.get("label") else 0
            need = 2 * STUB + ARROW + (nl * FS_EDGE * 1.3 + 6 if nl else 0)
            for k_ in ((a_, b_), (b_, a_)):
                linked[k_] = max(linked.get(k_, 0.0), need)

    def _gaps(vs: List[str]) -> List[float]:
        return [max(14.0, linked.get((vs[i], vs[i + 1]), 0.0)) for i in range(len(vs) - 1)]
    for (c, r), vs in stacks.items():
        vs.sort(key=lambda v: M[v]["stack"])
        col_w[c] = max(col_w[c], max(M[v]["w"] for v in vs))
        row_h[r] = max(row_h[r], sum(M[v]["h"] for v in vs) + sum(_gaps(vs)))
    # per-gap widths: room for edge labels between neighbouring columns / rows
    gap_c = [gx] * max(0, ncols - 1)
    gap_r = [gy] * max(0, nrows - 1)
    for e in edges:
        lab = str(e.get("label") or "")
        if not lab or str(e.get("from")) not in M or str(e.get("to")) not in M:
            continue
        a, b = M[str(e.get("from"))], M[str(e.get("to"))]
        lw = min(LABEL_W + 4, max(text_w(l, FS_EDGE) for l in wrap(lab, LABEL_W, FS_EDGE))) + 26
        nlines = len(wrap(lab, LABEL_W, FS_EDGE))
        if a["col"] != b["col"]:
            c0 = min(a["col"], b["col"])
            if 0 <= c0 < len(gap_c):
                gap_c[c0] = max(gap_c[c0], lw if a["row"] == b["row"] else gap_c[c0])
        if a["row"] != b["row"] and a["col"] == b["col"]:
            r0 = min(a["row"], b["row"])
            if 0 <= r0 < len(gap_r):
                gap_r[r0] = max(gap_r[r0], nlines * FS_EDGE * 1.3 + 2 * STUB + 14)
    xs = [ox]
    for c in range(1, ncols):
        xs.append(xs[-1] + col_w[c - 1] + gap_c[c - 1])
    ys = [oy]
    for r in range(1, nrows):
        ys.append(ys[-1] + row_h[r - 1] + gap_r[r - 1])
    for (c, r), vs in stacks.items():
        gs = _gaps(vs)
        tot = sum(M[v]["h"] for v in vs) + sum(gs)
        y = ys[r] + (row_h[r] - tot) / 2.0
        for i, v in enumerate(vs):
            n = M[v]
            n["x"] = f2(xs[c] + (col_w[c] - n["w"]) / 2.0)
            n["y"] = f2(y)
            n["cx"] = f2(n["x"] + n["w"] / 2.0)
            n["cy"] = f2(n["y"] + n["h"] / 2.0)
            y += n["h"] + (gs[i] if i < len(gs) else 0.0)
    return {"col_x": xs, "col_w": col_w, "row_y": ys, "row_h": row_h,
            "x1": xs[-1] + col_w[-1] if ncols else ox, "y1": ys[-1] + row_h[-1] if nrows else oy}


# --------------------------------------------------------------------------- ports
_SIDE_VEC = {"right": (1.0, 0.0), "left": (-1.0, 0.0), "top": (0.0, -1.0), "bottom": (0.0, 1.0)}
_PORT_SIDE_WORDS = [
    (r"inlet|^in$|input|feed|进口|入口|进料|进样|进液|进气", "in"),
    (r"outlet|^out$|output|discharge|出口|出料|出液|排出", "out"),
    (r"power|heat|light|electr|电源|加热|光|电极", "top"),
    (r"exhaust|vent|gas out|尾气|排气", "top"),
    (r"sensor|signal|probe|data|信号|传感|探头|数据", "bottom"),
    (r"drain|waste|排液|废液|排污", "bottom"),
]


def port_side_default(name: str, direction: str) -> Optional[str]:
    for pat, side in _PORT_SIDE_WORDS:
        if re.search(pat, str(name or ""), re.I):
            if side == "in":
                return "left" if direction == "LR" else "top"
            if side == "out":
                return "right" if direction == "LR" else "bottom"
            return side
    return None


def node_port_side(n: Dict[str, Any], port: str, direction: str) -> Optional[str]:
    lit = str(port or "").strip().lower()
    if lit in _SIDE_VEC:                 # the documented literal sides need no ports[] declaration
        return lit
    if lit == "jacket":
        return "bottom"
    for p in n["raw"].get("ports") or []:
        if isinstance(p, dict) and str(p.get("id")) == str(port):
            s = str(p.get("side") or "").lower()
            if s in _SIDE_VEC:
                return s
            return port_side_default(str(p.get("label") or p.get("id")), direction)
    return port_side_default(port, direction) if port else None


def choose_sides(e: Dict[str, Any], a: Dict[str, Any], b: Dict[str, Any], direction: str, mode: str) -> Tuple[str, str]:
    fp = node_port_side(a, str(e.get("from_port") or ""), direction) if e.get("from_port") else None
    tp = node_port_side(b, str(e.get("to_port") or ""), direction) if e.get("to_port") else None
    flow = edge_flow(e, mode)
    dc, dr = b["col"] - a["col"], b["row"] - a["row"]
    if a.get("band", 0) == b.get("band", 0) and a.get("bdir", 1) == -1:
        # reversed band of a snake layout: mirror the flow axis, choose, mirror the sides back
        if direction == "LR":
            flip = {"left": "right", "right": "left", "top": "top", "bottom": "bottom"}
            s0, s1 = choose_sides(e, {**a, "col": -a["col"], "bdir": 1}, {**b, "col": -b["col"], "bdir": 1}, direction, mode)
        else:
            flip = {"top": "bottom", "bottom": "top", "left": "left", "right": "right"}
            s0, s1 = choose_sides(e, {**a, "row": -a["row"], "bdir": 1}, {**b, "row": -b["row"], "bdir": 1}, direction, mode)
        return (fp or flip[s0]), (tp or flip[s1])
    if a.get("band", 0) != b.get("band", 0) and not fp and not tp:
        if direction == "LR":
            return ("bottom", "top") if b["row"] > a["row"] else ("top", "bottom")
        return ("right", "left") if b["col"] > a["col"] else ("left", "right")
    if direction == "LR":
        if dc > 0 and (dr == 0 or flow not in ("energy", "information") or mode == "roadmap"):
            s = ("right", "left")
        elif dc == 0 or (dr != 0 and flow in ("energy", "information")):
            s = ("bottom", "top") if dr > 0 or (dr == 0 and b["cy"] >= a["cy"]) else ("top", "bottom")
            if dr == 0 and dc != 0:
                s = ("right", "left") if dc > 0 else ("left", "right")
        else:  # backward
            s = ("bottom", "bottom") if dr >= 0 else ("top", "top")
    else:
        if dr > 0 and (dc == 0 or flow not in ("energy", "information")):
            s = ("bottom", "top")
        elif dr == 0:
            s = ("right", "left") if dc > 0 else ("left", "right")
        elif flow in ("energy", "information") and dr != 0:
            s = ("right", "left") if dc > 0 else (("left", "right") if dc < 0 else (("bottom", "top") if dr > 0 else ("top", "bottom")))
        else:
            s = ("right", "right")
    return fp or s[0], tp or s[1]


def side_point(n: Dict[str, Any], side: str, frac: float) -> Tuple[float, float]:
    x0, y0, w, h = n["x"], n["y"], n["w"], n["h"]
    if n["kind"] == "decision":  # diamond vertices
        return {"top": (x0 + w / 2, y0), "bottom": (x0 + w / 2, y0 + h), "left": (x0, y0 + h / 2),
                "right": (x0 + w, y0 + h / 2)}[side]
    if side in ("top", "bottom"):
        return (f2(x0 + w * frac), f2(y0 if side == "top" else y0 + h))
    return (f2(x0 if side == "left" else x0 + w), f2(y0 + h * frac))


def assign_ports(M: Dict[str, Dict[str, Any]], plan: List[Dict[str, Any]]) -> None:
    """Distribute connector endpoints evenly along each node side, ordered by the
    position of the far end, so endpoints never pile up on one point."""
    groups: Dict[Tuple[str, str], List[Tuple[float, int, str]]] = {}
    for i, p in enumerate(plan):
        if p.get("self_loop"):
            continue
        for end, nid, side, other in (("s", p["from"], p["sside"], p["to"]), ("t", p["to"], p["tside"], p["from"])):
            o = M[other]
            key_v = o["cx"] if side in ("top", "bottom") else o["cy"]
            groups.setdefault((nid, side), []).append((key_v, i, end))
    for (nid, side), items in groups.items():
        items.sort(key=lambda t: (t[0], t[1], t[2]))
        k = len(items)
        n = M[nid]
        horiz = side in ("top", "bottom")
        lo = (n["x"] if horiz else n["y"])
        length = (n["w"] if horiz else n["h"])
        a_lo, a_hi = lo + 0.2 * length, lo + 0.8 * length
        if n["kind"] == "decision" or length < 12:
            for (_, i, end) in items:
                plan[i]["sp" if end == "s" else "tp"] = side_point(n, side, 0.5)
            continue
        if k == 1:
            want = [items[0][0] if a_lo <= items[0][0] <= a_hi else lo + 0.5 * length]
        else:
            want = [min(a_hi, max(a_lo, t[0])) for t in items]
            even = [a_lo + (a_hi - a_lo) * j / (k - 1) for j in range(k)]
            gap_min = min(12.0, (a_hi - a_lo) / max(1, k - 1))
            for j in range(1, k):
                if want[j] - want[j - 1] < gap_min:
                    want = even
                    break
        for (_, i, end), w_ in zip(items, want):
            plan[i]["sp" if end == "s" else "tp"] = side_point(n, side, (w_ - lo) / length)


# --------------------------------------------------------------------------- orthogonal A* router
def _simplify(pts: List[Tuple[float, float]]) -> List[Tuple[float, float]]:
    out: List[Tuple[float, float]] = []
    for p in pts:
        p = (f2(p[0]), f2(p[1]))
        if out and abs(out[-1][0] - p[0]) < 0.01 and abs(out[-1][1] - p[1]) < 0.01:
            continue
        out.append(p)
    changed = True
    while changed and len(out) > 2:
        changed = False
        for i in range(1, len(out) - 1):
            a, b, c = out[i - 1], out[i], out[i + 1]
            if (abs(a[0] - b[0]) < 0.01 and abs(b[0] - c[0]) < 0.01) or (abs(a[1] - b[1]) < 0.01 and abs(b[1] - c[1]) < 0.01):
                del out[i]
                changed = True
                break
    return out


class Router:
    def __init__(self, boxes: Dict[str, Tuple[float, float, float, float]], bounds: Tuple[float, float, float, float]) -> None:
        self.boxes = boxes
        self.bounds = bounds
        self.used_h: Dict[float, List[Tuple[float, float]]] = {}
        self.used_v: Dict[float, List[Tuple[float, float]]] = {}
        self.fallbacks: List[str] = []

    def register(self, pts: List[Tuple[float, float]]) -> None:
        for a, b in zip(pts, pts[1:]):
            if abs(a[1] - b[1]) < 0.01:
                self.used_h.setdefault(round(a[1], 1), []).append((min(a[0], b[0]), max(a[0], b[0])))
            elif abs(a[0] - b[0]) < 0.01:
                self.used_v.setdefault(round(a[0], 1), []).append((min(a[1], b[1]), max(a[1], b[1])))

    def _overlap_cost(self, horiz: bool, key: float, lo: float, hi: float) -> float:
        lst = (self.used_h if horiz else self.used_v).get(round(key, 1)) or []
        c = 0.0
        for (a, b) in lst:
            ov = min(hi, b) - max(lo, a)
            if ov > 1.0:
                c += 90.0 + 3.0 * ov
        return c

    def route(self, sp: Tuple[float, float], sside: str, tp: Tuple[float, float], tside: str,
              skip: Tuple[str, ...], tag: str) -> List[Tuple[float, float]]:
        sd, td = _SIDE_VEC[sside], _SIDE_VEC[tside]
        s1 = (f2(sp[0] + sd[0] * STUB), f2(sp[1] + sd[1] * STUB))
        e1 = (f2(tp[0] + td[0] * STUB), f2(tp[1] + td[1] * STUB))
        obs = []
        for k, (x0, y0, x1, y1) in self.boxes.items():
            m = OBS_M if k not in skip else 2.0
            obs.append((x0 - m, y0 - m, x1 + m, y1 + m))
        bx0, by0, bx1, by1 = self.bounds
        xs = {s1[0], e1[0], bx0, bx1}
        ys = {s1[1], e1[1], by0, by1}
        for (x0, y0, x1, y1) in obs:
            xs.update((f2(x0), f2(x1)))
            ys.update((f2(y0), f2(y1)))

        def with_mid(vals: set, lo: float, hi: float) -> List[float]:
            v = sorted(x for x in vals if lo - 0.01 <= x <= hi + 0.01)
            out = set(v)
            for a, b in zip(v, v[1:]):
                g = b - a
                if g >= 14:
                    out.add(f2((a + b) / 2))
                if g >= 42:
                    out.add(f2((a + b) / 2 - 9))
                    out.add(f2((a + b) / 2 + 9))
            return sorted(out)

        X = with_mid(xs, bx0, bx1)
        Y = with_mid(ys, by0, by1)
        xi = {x: i for i, x in enumerate(X)}
        yi = {y: i for i, y in enumerate(Y)}

        def inside(x: float, y: float) -> bool:
            for (x0, y0, x1, y1) in obs:
                if x0 + 0.01 < x < x1 - 0.01 and y0 + 0.01 < y < y1 - 0.01:
                    return True
            return False

        def seg_free(xa: float, ya: float, xb: float, yb: float) -> bool:
            lo_x, hi_x = min(xa, xb), max(xa, xb)
            lo_y, hi_y = min(ya, yb), max(ya, yb)
            for (x0, y0, x1, y1) in obs:
                if lo_x < x1 - 0.01 and hi_x > x0 + 0.01 and lo_y < y1 - 0.01 and hi_y > y0 + 0.01:
                    return False
            return True

        if s1[0] not in xi or s1[1] not in yi or e1[0] not in xi or e1[1] not in yi or inside(*s1) or inside(*e1):
            return self._fallback(sp, s1, e1, tp, sside, tag)
        dirs = [(1, 0), (-1, 0), (0, 1), (0, -1)]
        start = (xi[s1[0]], yi[s1[1]], dirs.index((int(sd[0]), int(sd[1]))))
        goal = (xi[e1[0]], yi[e1[1]])
        want_last = dirs.index((int(-td[0]), int(-td[1])))
        BEND = 26.0

        def h(i: int, j: int) -> float:
            return abs(X[i] - X[goal[0]]) + abs(Y[j] - Y[goal[1]])

        openq: List[Tuple[float, float, Tuple[int, int, int]]] = [(h(start[0], start[1]), 0.0, start)]
        best: Dict[Tuple[int, int, int], float] = {start: 0.0}
        parent: Dict[Tuple[int, int, int], Tuple[int, int, int]] = {}
        expanded = 0
        end_state = None
        while openq and expanded < 40000:
            f, g, st = heapq.heappop(openq)
            if g > best.get(st, 1e18) + 1e-9:
                continue
            expanded += 1
            i, j, d = st
            if (i, j) == goal:
                if d == want_last or expanded > 30000:
                    end_state = st
                    break
            for nd, (di, dj) in enumerate(dirs):
                if (di, dj) == (-dirs[d][0], -dirs[d][1]):
                    continue
                ni, nj = i + di, j + dj
                if not (0 <= ni < len(X) and 0 <= nj < len(Y)):
                    continue
                x0, y0, x1, y1 = X[i], Y[j], X[ni], Y[nj]
                if inside(x1, y1) and (ni, nj) != goal:
                    continue
                if not seg_free(x0, y0, x1, y1):
                    continue
                step = abs(x1 - x0) + abs(y1 - y0)
                cost = step + (BEND if nd != d else 0.0)
                cost += self._overlap_cost(dj == 0, y0 if dj == 0 else x0, min(x0, x1) if dj == 0 else min(y0, y1),
                                           max(x0, x1) if dj == 0 else max(y0, y1))
                if (ni, nj) == goal and nd != want_last:
                    cost += 2 * BEND
                ns = (ni, nj, nd)
                ng = g + cost
                if ng < best.get(ns, 1e18) - 1e-9:
                    best[ns] = ng
                    parent[ns] = st
                    heapq.heappush(openq, (ng + h(ni, nj), ng, ns))
        if end_state is None:
            cands = [s for s in best if (s[0], s[1]) == goal]
            if not cands:
                return self._fallback(sp, s1, e1, tp, sside, tag)
            end_state = min(cands, key=lambda s: best[s] + (0 if s[2] == want_last else 2 * BEND))
        path = []
        st = end_state
        while st in parent:
            path.append((X[st[0]], Y[st[1]]))
            st = parent[st]
        path.append((X[st[0]], Y[st[1]]))
        path.reverse()
        return _simplify([sp] + path + [tp])

    def _fallback(self, sp: Tuple[float, float], s1: Tuple[float, float], e1: Tuple[float, float],
                  tp: Tuple[float, float], sside: str, tag: str) -> List[Tuple[float, float]]:
        self.fallbacks.append(tag)
        mid = (e1[0], s1[1]) if sside in ("left", "right") else (s1[0], e1[1])
        return _simplify([sp, s1, mid, e1, tp])


# --------------------------------------------------------------------------- arrowheads & icons
def arrow_head(tip: Tuple[float, float], ang: float, kind: str, size: float = ARROW) -> Tuple[str, bool]:
    """Returns (path d, filled?). triangle = material/sequence/waste, barb = energy,
    open chevron = information/dependency."""
    ca, sa = math.cos(ang), math.sin(ang)

    def pt(back: float, side: float) -> Tuple[float, float]:
        return (f2(tip[0] - back * ca - side * sa), f2(tip[1] - back * sa + side * ca))
    if kind == "barb":
        a, b, c = pt(size * 1.15, size * 0.5), pt(size * 0.62, 0.0), pt(size * 1.15, -size * 0.5)
        return f"M {f2(tip[0])} {f2(tip[1])} L {a[0]} {a[1]} L {b[0]} {b[1]} L {c[0]} {c[1]} Z", True
    if kind == "open":
        a, c = pt(size, size * 0.52), pt(size, -size * 0.52)
        return f"M {a[0]} {a[1]} L {f2(tip[0])} {f2(tip[1])} L {c[0]} {c[1]}", False
    a, c = pt(size, size * 0.46), pt(size, -size * 0.46)
    return f"M {f2(tip[0])} {f2(tip[1])} L {a[0]} {a[1]} L {c[0]} {c[1]} Z", True


def icon_svg(icon: str, x: float, y: float, col: str) -> str:
    """16x16 line icons drawn with the unit's category colour (editable paths)."""
    s = f'fill="none" stroke="{col}" stroke-width="1.3" stroke-linecap="round" stroke-linejoin="round"'
    s22 = s.replace('stroke-width="1.3"', 'stroke-width="2.2"')
    X = lambda v: f2(x + v)  # noqa: E731
    Y = lambda v: f2(y + v)  # noqa: E731
    d = {
        "pump": f'<circle cx="{X(8)}" cy="{Y(8)}" r="7" {s}/><path d="M {X(5)} {Y(4.5)} L {X(12)} {Y(8)} L {X(5)} {Y(11.5)} Z" {s}/>',
        "valve": f'<path d="M {X(1)} {Y(3)} L {X(15)} {Y(13)} L {X(15)} {Y(3)} L {X(1)} {Y(13)} Z" {s}/>',
        "beaker": f'<path d="M {X(3)} {Y(1)} L {X(3)} {Y(14)} Q {X(3)} {Y(15)} {X(4)} {Y(15)} L {X(12)} {Y(15)} Q {X(13)} {Y(15)} {X(13)} {Y(14)} L {X(13)} {Y(1)} M {X(3)} {Y(8)} L {X(13)} {Y(8)}" {s}/>',
        "reactor": f'<rect x="{X(2)}" y="{Y(3)}" width="12" height="12" rx="3" {s}/><path d="M {X(8)} {Y(0)} L {X(8)} {Y(11)} M {X(5)} {Y(11)} L {X(11)} {Y(11)}" {s}/>',
        "column": f'<rect x="{X(5)}" y="{Y(0)}" width="6" height="16" rx="1.5" {s}/><path d="M {X(8)} {Y(4)} L {X(8)} {Y(4.1)} M {X(8)} {Y(8)} L {X(8)} {Y(8.1)} M {X(8)} {Y(12)} L {X(8)} {Y(12.1)}" {s22}/>',
        "filter": f'<path d="M {X(1)} {Y(2)} L {X(15)} {Y(2)} L {X(9.5)} {Y(9)} L {X(9.5)} {Y(15)} L {X(6.5)} {Y(15)} L {X(6.5)} {Y(9)} Z" {s}/>',
        "heater": f'<path d="M {X(1)} {Y(12)} L {X(3.5)} {Y(4)} L {X(6)} {Y(12)} L {X(8.5)} {Y(4)} L {X(11)} {Y(12)} L {X(13.5)} {Y(4)} L {X(15)} {Y(8)}" {s}/>',
        "cooler": f'<path d="M {X(8)} {Y(1)} L {X(8)} {Y(15)} M {X(2)} {Y(4.5)} L {X(14)} {Y(11.5)} M {X(2)} {Y(11.5)} L {X(14)} {Y(4.5)}" {s}/>',
        "light": f'<circle cx="{X(8)}" cy="{Y(8)}" r="3.6" {s}/><path d="M {X(8)} {Y(0.5)} L {X(8)} {Y(2.5)} M {X(8)} {Y(13.5)} L {X(8)} {Y(15.5)} M {X(0.5)} {Y(8)} L {X(2.5)} {Y(8)} M {X(13.5)} {Y(8)} L {X(15.5)} {Y(8)} M {X(2.7)} {Y(2.7)} L {X(4.1)} {Y(4.1)} M {X(11.9)} {Y(11.9)} L {X(13.3)} {Y(13.3)} M {X(2.7)} {Y(13.3)} L {X(4.1)} {Y(11.9)} M {X(11.9)} {Y(4.1)} L {X(13.3)} {Y(2.7)}" {s}/>',
        "power": f'<path d="M {X(9.5)} {Y(0.5)} L {X(3)} {Y(9)} L {X(8)} {Y(9)} L {X(6.5)} {Y(15.5)} L {X(13)} {Y(6.5)} L {X(8)} {Y(6.5)} Z" {s}/>',
        "electrode": f'<path d="M {X(4)} {Y(1)} L {X(4)} {Y(15)} M {X(12)} {Y(1)} L {X(12)} {Y(15)} M {X(1)} {Y(4)} L {X(4)} {Y(4)} M {X(12)} {Y(4)} L {X(15)} {Y(4)}" {s}/>',
        "gauge": f'<circle cx="{X(8)}" cy="{Y(9)}" r="6.5" {s}/><path d="M {X(8)} {Y(9)} L {X(11.5)} {Y(5)}" {s}/>',
        "screen": f'<rect x="{X(0.5)}" y="{Y(2)}" width="15" height="11" rx="1.5" {s}/><path d="M {X(2.5)} {Y(11)} L {X(5)} {Y(10)} L {X(7)} {Y(4.5)} L {X(9)} {Y(10)} L {X(13.5)} {Y(11)}" {s}/>',
        "monitor": f'<rect x="{X(0.5)}" y="{Y(1)}" width="15" height="10" rx="1.5" {s}/><path d="M {X(8)} {Y(11)} L {X(8)} {Y(14)} M {X(4.5)} {Y(15)} L {X(11.5)} {Y(15)}" {s}/>',
        "tube": f'<path d="M {X(5)} {Y(0.5)} L {X(5)} {Y(12)} Q {X(5)} {Y(15.5)} {X(8)} {Y(15.5)} Q {X(11)} {Y(15.5)} {X(11)} {Y(12)} L {X(11)} {Y(0.5)} M {X(5)} {Y(8)} L {X(11)} {Y(8)}" {s}/>',
        "bottle": f'<path d="M {X(6)} {Y(0.5)} L {X(10)} {Y(0.5)} L {X(10)} {Y(4)} L {X(13)} {Y(6.5)} L {X(13)} {Y(15.5)} L {X(3)} {Y(15.5)} L {X(3)} {Y(6.5)} L {X(6)} {Y(4)} Z" {s}/>',
        "cylinder": f'<rect x="{X(4)}" y="{Y(1.5)}" width="8" height="14" rx="4" {s}/><path d="M {X(6.5)} {Y(0)} L {X(9.5)} {Y(0)}" {s}/>',
        "mixer": f'<circle cx="{X(8)}" cy="{Y(8)}" r="7" {s}/><path d="M {X(3.5)} {Y(3.5)} L {X(12.5)} {Y(12.5)} M {X(12.5)} {Y(3.5)} L {X(3.5)} {Y(12.5)}" {s}/>',
        "drain": f'<path d="M {X(2)} {Y(2)} L {X(14)} {Y(2)} L {X(8)} {Y(10)} Z M {X(4)} {Y(12.5)} L {X(12)} {Y(12.5)} M {X(6)} {Y(15)} L {X(10)} {Y(15)}" {s}/>',
        "dial": f'<rect x="{X(1)}" y="{Y(2)}" width="14" height="12" rx="2" {s}/><circle cx="{X(8)}" cy="{Y(8)}" r="3" {s}/>',
        "chip": f'<rect x="{X(1)}" y="{Y(3)}" width="14" height="10" rx="1.5" {s}/><path d="M {X(3)} {Y(8)} L {X(6)} {Y(8)} Q {X(8)} {Y(5)} {X(10)} {Y(8)} L {X(13)} {Y(8)}" {s}/>',
    }.get(icon, "")
    return d


# --------------------------------------------------------------------------- layout of one diagram
def layout_diagram(spec: Dict[str, Any], mode: str, direction: str, scale_gap: float = 1.0,
                   origin: Tuple[float, float] = (0.0, 0.0)) -> Dict[str, Any]:
    nodes = [n for n in spec.get("nodes") or [] if isinstance(n, dict)]
    edges = [e for e in spec.get("edges") or [] if isinstance(e, dict)]
    M: Dict[str, Dict[str, Any]] = {}
    for n in nodes:
        m = measure_node(n, mode)
        M[m["id"]] = m
    edges = [e for e in edges if str(e.get("from")) in M and str(e.get("to")) in M]
    if not M:
        return {"M": {}, "plan": [], "bbox": (origin[0], origin[1], origin[0] + 10, origin[1] + 10), "meta": {}, "grid": {}}
    meta = assign_grid(mode, direction, M, edges, spec)
    gx = {"apparatus": 54.0, "process": 46.0 if direction == "TB" else 54.0, "roadmap": 54.0}[mode] * scale_gap
    gy = {"apparatus": 54.0, "process": 44.0 if direction == "TB" else 50.0, "roadmap": 34.0}[mode] * scale_gap
    lane_w = 0.0
    if mode == "roadmap":
        zh = _lang_zh(spec)
        lane_labels = []
        for l in meta["lanes"]:
            lid = str(l.get("id"))
            lab = str(l.get("label") or (LANE_NAMES.get(lid, (lid, lid))[1 if zh else 0]))
            l["_label"] = lab
            lane_labels.append(lab)
        lane_w = max([text_w(w_, 10.0, True) for lab in lane_labels for w_ in wrap(lab, 84, 10.0, True)] + [40]) + 22
    head_h = 0.0
    if mode == "roadmap":
        zh = _lang_zh(spec)
        hh = []
        for p in meta["phases"]:
            lab = str(p.get("label") or p.get("id"))
            p["_lines"] = wrap(lab, 150, 11.0, True, 3)
            goal = str(p.get("goal") or "")
            p["_goal"] = wrap(((("目标：" if zh else "Goal: ") + goal) if goal else ""), 150, 9.2, False, 4) if goal else []
            per = str(p.get("period") or "")
            p["_period"] = per
            hh.append(len(p["_lines"]) * 14.5 + (len(p["_goal"]) * 12.0 + 4 if p["_goal"] else 0) + (13 if per else 0) + 16)
        head_h = max(hh + [30.0]) + 14
    ox, oy = origin[0] + lane_w, origin[1] + head_h
    grid = place(M, meta, mode, direction, edges, gx, gy, ox, oy)
    if mode == "roadmap":  # phase columns must be wide enough for their headers
        for c, p in enumerate(meta["phases"]):
            need = max([text_w(l, 11.0, True) for l in p.get("_lines", [])] + [text_w(l, 9.2) for l in p.get("_goal", [])] + [60]) + 20
            if grid["col_w"][c] < need:
                for v in M.values():
                    if v["col"] == c:
                        v["x"] = f2(v["x"] + (need - grid["col_w"][c]) / 2)
                        v["cx"] = f2(v["x"] + v["w"] / 2)
                    elif v["col"] > c:
                        v["x"] = f2(v["x"] + need - grid["col_w"][c])
                        v["cx"] = f2(v["x"] + v["w"] / 2)
                for k in range(c + 1, len(grid["col_x"])):
                    grid["col_x"][k] += need - grid["col_w"][c]
                grid["col_w"][c] = need
        grid["x1"] = grid["col_x"][-1] + grid["col_w"][-1]
    # ---- connector plan
    plan: List[Dict[str, Any]] = []
    for k, e in enumerate(edges):
        a, b = M[str(e["from"])], M[str(e["to"])]
        p = {"k": k, "e": e, "from": a["id"], "to": b["id"], "flow": edge_flow(e, mode), "loop": is_loop(e),
             "self_loop": a["id"] == b["id"]}
        if p["self_loop"]:
            plan.append(p)
            continue
        if p["loop"]:
            want = str(e.get("loop_side") or "")
            pair = ("top", "bottom") if direction == "LR" else ("left", "right")
            if want in pair:
                side = want
            else:   # the shorter detour of the two channels (ties: bottom / right)
                bx_ = {v: (n["x"], n["y"], n["x"] + n["w"], n["y"] + n["h"]) for v, n in M.items()}

                def _blocked_leg(n: Dict[str, Any], t: float, sd: str) -> bool:
                    # another unit sits between this unit's side and the channel (over its middle 60 %)
                    for v, (x0, y0, x1, y1) in bx_.items():
                        if v == n["id"]:
                            continue
                        if sd in ("top", "bottom"):
                            m0, m1 = n["x"] + 0.2 * n["w"], n["x"] + 0.8 * n["w"]
                            lo_, hi_ = (t, n["y"]) if sd == "top" else (n["y"] + n["h"], t)
                            if x0 < m1 and x1 > m0 and y1 > lo_ and y0 < hi_:
                                return True
                        else:
                            m0, m1 = n["y"] + 0.2 * n["h"], n["y"] + 0.8 * n["h"]
                            lo_, hi_ = (t, n["x"]) if sd == "left" else (n["x"] + n["w"], t)
                            if y0 < m1 and y1 > m0 and x1 > lo_ and x0 < hi_:
                                return True
                    return False

                def _cost(sd: str) -> float:
                    t = _free_track(sd, a, b, bx_, [])
                    c = abs(t - a["cy"]) + abs(t - b["cy"]) if sd in ("top", "bottom") else abs(t - a["cx"]) + abs(t - b["cx"])
                    return c + 600 * (_blocked_leg(a, t, sd) + _blocked_leg(b, t, sd))
                side = pair[0] if _cost(pair[0]) < _cost(pair[1]) - 1 else pair[1]
            p["sside"], p["tside"] = side, side
            vec = _SIDE_VEC[side]
            p["track_side"] = side
            p["sside"] = (node_port_side(a, str(e.get("from_port")), direction) if e.get("from_port") else None) \
                or _free_side(M, a, side, vec)
            p["tside"] = (node_port_side(b, str(e.get("to_port")), direction) if e.get("to_port") else None) \
                or _free_side(M, b, side, vec)
        else:
            p["sside"], p["tside"] = choose_sides(e, a, b, direction, mode)
            if not e.get("from_port"):
                p["sside"] = _free_side(M, a, p["sside"], (b["cx"] - a["cx"], b["cy"] - a["cy"]))
            if not e.get("to_port"):
                p["tside"] = _free_side(M, b, p["tside"], (a["cx"] - b["cx"], a["cy"] - b["cy"]))
        plan.append(p)
    assign_ports(M, plan)
    boxes = {v: (n["x"], n["y"], n["x"] + n["w"], n["y"] + n["h"]) for v, n in M.items()}
    xmin = min(b[0] for b in boxes.values())
    ymin = min(b[1] for b in boxes.values())
    xmax = max(b[2] for b in boxes.values())
    ymax = max(b[3] for b in boxes.values())
    nl_all = sum(1 for p in plan if p["loop"]) + 1
    R = Router(boxes, (xmin - 46 - 15 * nl_all, ymin - 46 - 15 * nl_all, xmax + 46 + 15 * nl_all, ymax + 46 + 15 * nl_all))
    # route: straight & short first, loops last (outer channel)
    order = sorted([p for p in plan if not p["loop"] and not p["self_loop"]],
                   key=lambda p: (abs(M[p["from"]]["col"] - M[p["to"]]["col"]) + abs(M[p["from"]]["row"] - M[p["to"]]["row"]), p["k"]))
    for p in order:
        p["pts"] = R.route(p["sp"], p["sside"], p["tp"], p["tside"], (p["from"], p["to"]), edge_key(p["e"]))
        R.register(p["pts"])
    nloop = 0
    used_tracks: Dict[str, List[Tuple[float, float, float]]] = {}
    def _route_loop(p: Dict[str, Any], side: str, ss: str, ts: str, sp: Tuple[float, float], tp: Tuple[float, float],
                    ut: List[Tuple[float, float, float]]) -> Tuple[bool, List[Tuple[float, float]], float]:
        a, b = M[p["from"]], M[p["to"]]
        nfb = len(R.fallbacks)
        if side == "direct":      # no outer channel: an ordinary orthogonal route between the two ports
            pts = _simplify(R.route(sp, ss, tp, ts, (p["from"], p["to"]), edge_key(p["e"])))
            crosses = any(_seg_hits_box(pts[i], pts[i + 1], bx) for v, bx in boxes.items() if v not in (p["from"], p["to"])
                          for i in range(len(pts) - 1))
            clean = len(R.fallbacks) == nfb and not crosses
            del R.fallbacks[nfb:]
            return clean, pts, float("nan")
        track = _free_track(side, a, b, boxes, ut)
        if side in ("bottom", "top"):
            q1, q2 = (sp[0], track), (tp[0], track)
            back = "bottom" if side == "top" else "top"
            leg1 = R.route(sp, ss, q1, back, (p["from"],), edge_key(p["e"]) + "#1") \
                if (ss != side or _blocked_vertical(sp, q1, boxes, p["from"])) else [sp, q1]
            leg2 = R.route(q2, back, tp, ts, (p["to"],), edge_key(p["e"]) + "#2") \
                if (ts != side or _blocked_vertical(q2, tp, boxes, p["to"])) else [q2, tp]
        else:
            q1, q2 = (track, sp[1]), (track, tp[1])
            back = "left" if side == "right" else "right"
            leg1 = R.route(sp, ss, q1, back, (p["from"],), edge_key(p["e"]) + "#1") \
                if (ss != side or _blocked_horizontal(sp, q1, boxes, p["from"])) else [sp, q1]
            leg2 = R.route(q2, back, tp, ts, (p["to"],), edge_key(p["e"]) + "#2") \
                if (ts != side or _blocked_horizontal(q2, tp, boxes, p["to"])) else [q2, tp]
        pts = _simplify(leg1 + leg2)
        crosses = any(_seg_hits_box(pts[i], pts[i + 1], bx) for v, bx in boxes.items() if v not in (p["from"], p["to"])
                      for i in range(len(pts) - 1))
        clean = len(R.fallbacks) == nfb and not crosses
        del R.fallbacks[nfb:]
        return clean, pts, track

    def _port(n: Dict[str, Any], side: str) -> Tuple[float, float]:
        taken = [q["sp"] for q in plan if q.get("sp") and q["from"] == n["id"] and q.get("sside") == side] + \
                [q["tp"] for q in plan if q.get("tp") and q["to"] == n["id"] and q.get("tside") == side]
        fr = max((0.5, 0.3, 0.7, 0.2, 0.8), key=lambda f: min([abs(f - (((t[0] - n["x"]) / n["w"]) if side in ("top", "bottom")
                                                                       else ((t[1] - n["y"]) / n["h"]))) for t in taken] or [1.0]))
        return side_point(n, side, fr)

    for p in [p for p in plan if p["loop"] and not p["self_loop"]]:
        a, b = M[p["from"]], M[p["to"]]
        side = p.get("track_side") or p["sside"]
        ut = used_tracks.setdefault(side, [])
        clean, pts, track = _route_loop(p, side, p["sside"], p["tside"], p["sp"], p["tp"], ut)
        if not clean:
            # the first choice runs into a unit or needs a fallback: try other port sides / channels and keep the
            # shortest clean one (length + 40 px per bend)
            sides = ["bottom", "top", "right", "left"]
            fixed = bool(p["e"].get("loop_side"))
            best = None
            for sd in ([side] if fixed else sides + ["direct"]):
                for ts in ([p["tside"]] if p["e"].get("to_port") else sides):        # explicit ports stay put
                    for ss in ([p["sside"]] if p["e"].get("from_port") else sides):
                        if (sd, ts, ss) == (side, p["tside"], p["sside"]):
                            continue
                        sp2 = p["sp"] if ss == p["sside"] else _port(a, ss)
                        tp2 = p["tp"] if ts == p["tside"] else _port(b, ts)
                        ok2, pts2, tr2 = _route_loop(p, sd, ss, ts, sp2, tp2, used_tracks.setdefault(sd, []))
                        if ok2:
                            cost = sum(abs(pts2[i + 1][0] - pts2[i][0]) + abs(pts2[i + 1][1] - pts2[i][1])
                                       for i in range(len(pts2) - 1)) + 40 * max(0, len(pts2) - 2) + (60 if sd == "direct" else 0)
                            if best is None or cost < best[0]:
                                best = (cost, sd, ss, ts, sp2, tp2, pts2, tr2)
            if best:
                _, side, ss, ts, sp2, tp2, pts, track = best
                clean = True
                p["sside"], p["tside"], p["sp"], p["tp"] = ss, ts, sp2, tp2
            else:
                R.fallbacks.append(edge_key(p["e"]))
        ut = used_tracks.setdefault(side, [])
        if side == "direct":
            pass
        elif side in ("bottom", "top"):
            ut.append((track, min(a["x"], b["x"]) - 4, max(a["x"] + a["w"], b["x"] + b["w"]) + 4))
        else:
            ut.append((track, min(a["y"], b["y"]) - 4, max(a["y"] + a["h"], b["y"] + b["h"]) + 4))
        p["pts"] = pts
        p["track_side"] = side
        if side != "direct":
            p["outer_track"] = f2(track)
        R.register(p["pts"])
        nloop += 1
    for p in [p for p in plan if p["self_loop"]]:
        n = M[p["from"]]
        e = p["e"]
        ss = (node_port_side(n, str(e.get("from_port") or ""), direction) if e.get("from_port") else None) or "top"
        ts = (node_port_side(n, str(e.get("to_port") or ""), direction) if e.get("to_port") else None) or \
            ("right" if ss != "right" else "bottom")
        p["pts"] = _self_loop_pts(n, ss, ts)
        p["sside"], p["tside"] = ss, ts
        R.register(p["pts"])
    allx = [x for p in plan for (x, _) in p.get("pts", [])] + [xmin, xmax]
    ally = [y for p in plan for (_, y) in p.get("pts", [])] + [ymin, ymax]
    x1b, y1b = max(allx), max(ally)
    if mode == "roadmap":
        x1b = max(x1b, grid["x1"] + 16)
        y1b = max(y1b, ymax + 14)
    bbox = (min(allx + [origin[0]]), min(ally + [origin[1]]), x1b, y1b)
    return {"M": M, "plan": plan, "bbox": bbox, "meta": meta, "grid": grid, "lane_w": lane_w, "head_h": head_h,
            "fallbacks": R.fallbacks, "direction": direction, "mode": mode, "boxes": boxes}


def _self_loop_pts(n: Dict[str, Any], ss: str, ts: str) -> List[Tuple[float, float]]:
    """A connector from a unit back to itself, leaving on side `ss` and entering on side `ts`: out along a stub,
    around the unit on a clearance ring (the shorter way), back in. Same side: a U on that side."""
    x0, y0, w, h = n["x"], n["y"], n["w"], n["h"]
    x1, y1 = x0 + w, y0 + h
    rx0, ry0, rx1, ry1 = x0 - 22, y0 - 16, x1 + 22, y1 + 16

    def port(side: str, frac: float) -> Tuple[Tuple[float, float], Tuple[float, float]]:
        if side == "top":
            x = x0 + frac * w
            return (x, y0), (x, ry0)
        if side == "bottom":
            x = x0 + frac * w
            return (x, y1), (x, ry1)
        if side == "left":
            y = y0 + frac * h
            return (x0, y), (rx0, y)
        y = y0 + frac * h
        return (x1, y), (rx1, y)
    if ss == ts:
        fs, ft = 0.3, 0.7
    else:   # ends close to the corner the two sides share (the old default: top near the right end -> right middle)
        fs = {"top": (w - 14) / w if w > 28 else 0.7, "bottom": 0.7, "left": 0.7, "right": 0.7}[ss]
        ft = 0.5
    sp, so = port(ss, fs)
    tp, to = port(ts, ft)
    if ss == ts:
        return [tuple(map(f2, q)) for q in (sp, so, to, tp)]
    corners = [(rx0, ry0), (rx1, ry0), (rx1, ry1), (rx0, ry1)]          # clockwise, starting top-left
    edge_of = {"top": 0, "right": 1, "bottom": 2, "left": 3}            # ring edge k runs corners[k] -> corners[k+1]
    per = 2 * (rx1 - rx0) + 2 * (ry1 - ry0)

    def pos(side: str, q: Tuple[float, float]) -> float:
        k = edge_of[side]
        a = corners[k]
        base = [0, rx1 - rx0, (rx1 - rx0) + (ry1 - ry0), 2 * (rx1 - rx0) + (ry1 - ry0)][k]
        return base + abs(q[0] - a[0]) + abs(q[1] - a[1])
    ps, pt = pos(ss, so), pos(ts, to)
    cw = (pt - ps) % per
    path = [sp, so]
    if cw <= per - cw:   # clockwise: corners after the start edge up to the end edge
        k = edge_of[ss]
        while k != edge_of[ts]:
            k = (k + 1) % 4
            path.append(corners[k])
    else:
        k = edge_of[ss]
        while k != edge_of[ts]:
            path.append(corners[k])
            k = (k - 1) % 4
    path += [to, tp]
    return [tuple(map(f2, q)) for q in path]


def _free_side(M: Dict[str, Dict[str, Any]], n: Dict[str, Any], side: str, toward: Tuple[float, float]) -> str:
    """Keep the preferred side unless its stub would start inside a neighbouring unit (stacked
    cells, tight rows); then take the free side that points most towards the other end."""
    def blocked(sd: str) -> bool:
        x, y = side_point(n, sd, 0.5)
        vx, vy = _SIDE_VEC[sd]
        for k in (STUB * 0.5, STUB + 2):
            qx, qy = x + vx * k, y + vy * k
            for v, o in M.items():
                if v == n["id"]:
                    continue
                if o["x"] - OBS_M + 2 < qx < o["x"] + o["w"] + OBS_M - 2 and o["y"] - OBS_M + 2 < qy < o["y"] + o["h"] + OBS_M - 2:
                    return True
        return False
    if not blocked(side):
        return side
    alts = sorted([sd for sd in _SIDE_VEC if sd != side], key=lambda sd: -(_SIDE_VEC[sd][0] * toward[0] + _SIDE_VEC[sd][1] * toward[1]))
    for sd in alts:
        if not blocked(sd):
            return sd
    return side


def _free_track(side: str, a: Dict[str, Any], b: Dict[str, Any], boxes: Dict[str, Tuple[float, float, float, float]],
                used: List[Tuple[float, float, float]]) -> float:
    """Nearest loop channel beyond both endpoints on `side` whose straight run between the two units
    crosses no unit and keeps 14 px from earlier loop channels that overlap it."""
    horiz = side in ("top", "bottom")
    if horiz:
        lo, hi = min(a["x"], b["x"]) - 4, max(a["x"] + a["w"], b["x"] + b["w"]) + 4
        start = (max(a["y"] + a["h"], b["y"] + b["h"]) + 26) if side == "bottom" else (min(a["y"], b["y"]) - 26)
        edges_ = [(bx[0], bx[2], bx[1], bx[3]) for bx in boxes.values()]
    else:
        lo, hi = min(a["y"], b["y"]) - 4, max(a["y"] + a["h"], b["y"] + b["h"]) + 4
        start = (max(a["x"] + a["w"], b["x"] + b["w"]) + 26) if side == "right" else (min(a["x"], b["x"]) - 26)
        edges_ = [(bx[1], bx[3], bx[0], bx[2]) for bx in boxes.values()]
    far = side in ("bottom", "right")
    cands = {start} | {(e[3] + 26 if far else e[2] - 26) for e in edges_}
    cands = sorted((c for c in cands if (c >= start if far else c <= start)), reverse=not far)
    for c in cands:
        for _ in range(8):
            if any(e[0] - 6 <= hi and e[1] + 6 >= lo and e[2] - 10 <= c <= e[3] + 10 for e in edges_):
                break
            clash = [u for u in used if u[1] <= hi and u[2] >= lo and abs(u[0] - c) < 14]
            if not clash:
                return c
            c = (max(u[0] for u in clash) + 15) if far else (min(u[0] for u in clash) - 15)
    allv = [e[3] for e in edges_] if far else [e[2] for e in edges_]
    return (max(allv) + 26 + 15 * len(used)) if far else (min(allv) - 26 - 15 * len(used))


def _blocked_vertical(p: Tuple[float, float], q: Tuple[float, float], boxes: Dict[str, Tuple[float, float, float, float]],
                      own: str) -> bool:
    x = p[0]
    lo, hi = min(p[1], q[1]), max(p[1], q[1])
    for k, (x0, y0, x1, y1) in boxes.items():
        if k == own:
            continue
        if x0 - 6 < x < x1 + 6 and lo < y1 + 6 and hi > y0 - 6:
            return True
    return False


def _blocked_horizontal(p: Tuple[float, float], q: Tuple[float, float], boxes: Dict[str, Tuple[float, float, float, float]],
                        own: str) -> bool:
    y = p[1]
    lo, hi = min(p[0], q[0]), max(p[0], q[0])
    for k, (x0, y0, x1, y1) in boxes.items():
        if k == own:
            continue
        if y0 - 6 < y < y1 + 6 and lo < x1 + 6 and hi > x0 - 6:
            return True
    return False


def _shift(L: Dict[str, Any], dx: float, dy: float) -> None:
    for n in L["M"].values():
        n["x"], n["y"], n["cx"], n["cy"] = f2(n["x"] + dx), f2(n["y"] + dy), f2(n["cx"] + dx), f2(n["cy"] + dy)
    for p in L["plan"]:
        p["pts"] = [(f2(x + dx), f2(y + dy)) for (x, y) in p.get("pts", [])]
        if "outer_track" in p:
            p["outer_track"] = f2(p["outer_track"] + (dy if p["sside"] in ("top", "bottom") else dx))
    b = L["bbox"]
    L["bbox"] = (b[0] + dx, b[1] + dy, b[2] + dx, b[3] + dy)
    g = L.get("grid") or {}
    if g:
        g["col_x"] = [x + dx for x in g["col_x"]]
        g["row_y"] = [y + dy for y in g["row_y"]]
        g["x1"] += dx
        g["y1"] += dy
    L["boxes"] = {v: (n["x"], n["y"], n["x"] + n["w"], n["y"] + n["h"]) for v, n in L["M"].items()}


# --------------------------------------------------------------------------- labels
def _seg_hits_box(a: Tuple[float, float], b: Tuple[float, float], box: Tuple[float, float, float, float]) -> bool:
    x0, y0, x1, y1 = box
    lo_x, hi_x = min(a[0], b[0]), max(a[0], b[0])
    lo_y, hi_y = min(a[1], b[1]), max(a[1], b[1])
    return lo_x < x1 and hi_x > x0 and lo_y < y1 and hi_y > y0


def _box_overlap(a: Tuple[float, float, float, float], b: Tuple[float, float, float, float], pad: float = 0.0) -> bool:
    return a[0] < b[2] + pad and b[0] < a[2] + pad and a[1] < b[3] + pad and b[1] < a[3] + pad


def place_label(pts: List[Tuple[float, float]], lines: List[str], fs: float, avoid: List[Tuple[float, float, float, float]],
                placed: List[Tuple[float, float, float, float]], prefer: Optional[int] = None) -> Tuple[Tuple[float, float, float, float], bool]:
    w = max(text_w(l, fs) for l in lines) + 10
    h = len(lines) * fs * 1.25 + 5
    segs = []
    for i in range(len(pts) - 1):
        a, b = pts[i], pts[i + 1]
        L = abs(a[0] - b[0]) + abs(a[1] - b[1])
        inner = 0 < i < len(pts) - 2 or len(pts) <= 3
        segs.append((-(L + (400 if prefer == i else 0) + (60 if inner else 0)), i, a, b))
    segs.sort()
    best = None
    for _, i, a, b in segs:
        horiz = abs(b[1] - a[1]) < 0.5
        for off in (0.0, 1.0, -1.0):
            for t in (0.5, 0.35, 0.65, 0.22, 0.78):
                cx = a[0] + (b[0] - a[0]) * t
                cy = a[1] + (b[1] - a[1]) * t
                if off:
                    if horiz:
                        cy += off * (h / 2 + 4)
                    else:
                        cx += off * (w / 2 + 4)
                box = (f2(cx - w / 2), f2(cy - h / 2), f2(cx + w / 2), f2(cy + h / 2))
                bad = sum(1 for o in avoid if _box_overlap(box, o, 2.0)) * 3 + sum(1 for o in placed if _box_overlap(box, o, 2.0))
                if bad == 0:
                    return box, True
                if best is None or bad < best[0]:
                    best = (bad, box)
    return (best[1] if best else (0, 0, w, h)), False


# --------------------------------------------------------------------------- full figure
def _flow_style(flow: str, certainty: str) -> Dict[str, Any]:
    st = dict(FLOWS.get(flow) or FLOWS["sequence"])
    if certainty in ("inferred", "putative", "unknown", "uncertain"):
        st["dash"] = "3 3"
        st["width"] = max(1.2, float(st["width"]) - 0.6)
        st["head"] = "open"
    return st


def build_figure(spec: Dict[str, Any], fonts: Dict[str, Any], scale_gap: float = 1.0) -> Dict[str, Any]:
    fig = spec.get("figure") if isinstance(spec.get("figure"), dict) else {}
    mode = str(fig.get("mode") or "apparatus").lower()
    if mode not in MODES:
        mode = "apparatus"
    direction = str(fig.get("direction") or ("TB" if mode == "process" else "LR")).upper()
    direction = "TB" if direction in ("TB", "TD", "VERTICAL") else "LR"
    zh = _lang_zh(spec)
    sans = str(fonts.get("sans_stack") or "Arial, Helvetica, DejaVu Sans, sans-serif")
    cjk = str(fonts.get("cjk_stack") or "Noto Sans CJK SC, PingFang SC, Microsoft YaHei, WenQuanYi Micro Hei, sans-serif")

    def ff(t: str) -> str:
        return cjk if has_cjk(t) else sans

    margin = 22.0
    title = str(fig.get("title") or "")
    subtitle = str(fig.get("subtitle") or "")
    req_w = float(fig.get("width_mm") or 180) * MM
    req_h = float(fig.get("height_mm") or 0) * MM
    title_lines = wrap(title, max(300.0, req_w - 2 * margin), 15.0, True, 3) if title else []
    sub_lines = wrap(subtitle, max(300.0, req_w - 2 * margin), 10.0, False, 3) if subtitle else []
    top = margin + (len(title_lines) * 19.0 + 6 if title_lines else 0) + (len(sub_lines) * 13.0 + 4 if sub_lines else 0) + 18

    L = layout_diagram(spec, mode, direction, scale_gap, origin=(margin + 12, top + 6))
    # ---- insets (局部放大): each inset is laid out as its own sub-diagram and placed beside the overview
    insets_out = []
    letters = "ABCDEFGH"
    main_bbox = L["bbox"]
    for ii, ins in enumerate([i for i in spec.get("insets") or [] if isinstance(i, dict)][:6]):
        letter = str(ins.get("letter") or letters[ii])
        sub = {"nodes": ins.get("nodes") or [], "edges": ins.get("edges") or [], "figure": {"lang": "zh" if zh else "en"}}
        SL = layout_diagram(sub, "apparatus", str(ins.get("direction") or "LR").upper() if str(ins.get("direction") or "LR").upper() in ("LR", "TB") else "LR", 0.85)
        focus = [str(f) for f in (ins.get("focus") or []) if str(f) in L["M"]]
        flabels = [((L["M"][f]["no"] + " ") if L["M"][f]["no"] else "") + L["M"][f]["label"] for f in focus]
        ttl = str(ins.get("title") or ((("局部放大：" if zh else "Detail: ") + "、".join(flabels)) if flabels else ("局部放大" if zh else "Detail")))
        insets_out.append({"letter": letter, "L": SL, "focus": focus, "title": ttl, "raw": ins,
                           "title_lines": wrap(letter + "  " + ttl, 260, 10.5, True, 3)})
    # place insets in the free space nearest their magnified unit (inside / beside the overview),
    # never on a unit, a connector or another inset; growth of the canvas is penalised
    obst_boxes = [(b[0] - 14, b[1] - 14, b[2] + 14, b[3] + 14) for b in L["boxes"].values()]
    obst_segs = [(p_, q_) for pl in L["plan"] for p_, q_ in zip(pl["pts"], pl["pts"][1:])]
    target_w = max(req_w - 2 * margin - 24, main_bbox[2] - main_bbox[0])
    for io in insets_out:
        SL = io["L"]
        th = len(io["title_lines"]) * 14.0 + 10
        bw = max((SL["bbox"][2] - SL["bbox"][0]) + 28, max(text_w(t, 10.5, True) for t in io["title_lines"]) + 24)
        bh = (SL["bbox"][3] - SL["bbox"][1]) + 28 + th
        fb = [L["boxes"][f] for f in io["focus"]] or [main_bbox]
        fcx = (min(b[0] for b in fb) + max(b[2] for b in fb)) / 2
        fcy = (min(b[1] for b in fb) + max(b[3] for b in fb)) / 2
        mag = (min(b[0] for b in fb) - 22, min(b[1] for b in fb) - 22, max(b[2] for b in fb) + 22, max(b[3] for b in fb) + 22)
        ux0, uy0, ux1, uy1 = main_bbox
        best = None
        xs_c = [ux0 + 16.0 * k for k in range(int(max(0.0, max(ux1, ux0 + target_w) - bw - ux0) / 16.0) + 1)] + [ux1 + 44]
        ys_c = [uy0 + 16.0 * k for k in range(int(max(0.0, uy1 - uy0) / 16.0) + 1)] + [uy1 + 40]
        for fx in xs_c:
            for fy in ys_c:
                fr = (fx, fy, fx + bw, fy + bh)
                pad = (fx - 10, fy - 10, fx + bw + 10, fy + bh + 10)
                if any(_box_overlap(pad, o) for o in obst_boxes) or _box_overlap(pad, mag):
                    continue
                if any(_seg_hits_box(p_, q_, pad) for p_, q_ in obst_segs):
                    continue
                nw = max(ux1, fr[2]) - min(ux0, fr[0])
                nh = max(uy1, fr[3]) - min(uy0, fr[1])
                cost = 3.0 * max(0.0, nw - target_w) + 1.6 * max(0.0, nh - (uy1 - uy0)) + \
                    0.45 * math.hypot(fx + bw / 2 - fcx, fy + bh / 2 - fcy)
                if best is None or cost < best[0]:
                    best = (cost, fx, fy)
        if best is None:
            fx, fy = ux0, uy1 + 50
        else:
            fx, fy = best[1], best[2]
        _shift(SL, fx + 14 - SL["bbox"][0], fy + th + 14 - SL["bbox"][1])
        io["frame"] = (f2(fx), f2(fy), f2(fx + bw), f2(fy + bh))
        obst_boxes.append((fx - 8, fy - 8, fx + bw + 8, fy + bh + 8))
        main_bbox = (min(ux0, fx), min(uy0, fy), max(ux1, fx + bw), max(uy1, fy + bh))
    # ---- labels (edges) after everything is positioned
    all_boxes = list(L["boxes"].values()) + [b for io in insets_out for b in io["L"]["boxes"].values()]
    placed: List[Tuple[float, float, float, float]] = []
    labels = []
    for LL, tagp in [(L, "")] + [(io["L"], f"inset{io['letter']}:") for io in insets_out]:
        for p in LL["plan"]:
            e = p["e"]
            lab = str(e.get("label") or "").strip()
            cond = str(e.get("exit_condition") or e.get("condition") or "").strip()
            lines: List[str] = []
            if lab:
                lines += wrap(lab, LABEL_W, FS_EDGE, False, 3)
            # iterative loops (loop / repeat) must state how they end; continuous recycle / return / feedback lines
            # only show an exit condition when the spec gives one (an explicit "source_unspecified" is drawn as such)
            fb_only = str(e.get("role") or "").lower() not in ("loop", "repeat") and not cond
            if p["loop"] and not fb_only:
                if cond and cond != "source_unspecified":
                    lines += wrap(("直至：" if zh else "until: ") + cond, 128, FS_EDGE, False, 3)
                else:
                    lines += wrap("终止条件：原文未说明" if zh else "exit condition: not stated in source", 128, FS_EDGE, False, 2)
            if str(e.get("certainty") or "") in ("inferred", "putative", "unknown", "uncertain"):
                lines = [(lines[0] + " ?") if lines else "?"] + lines[1:]
            if not lines:
                continue
            prefer = None
            if p["loop"] and len(p["pts"]) >= 4:
                lens = [abs(a[0] - b[0]) + abs(a[1] - b[1]) for a, b in zip(p["pts"], p["pts"][1:])]
                prefer = lens.index(max(lens))
            avoid = all_boxes + ([io["frame"] for io in insets_out] if not tagp else
                                 [io["frame"] for io in insets_out if f"inset{io['letter']}:" != tagp])
            box, ok = place_label(p["pts"], lines, FS_EDGE, avoid, placed, prefer)
            placed.append(box)
            labels.append({"edge": tagp + edge_key(e), "box": box, "lines": lines, "ok": ok, "plan": p})
    # ---- extents, canvas, centering
    ext = [L["bbox"]] + [io["frame"] for io in insets_out] + [lb["box"] for lb in labels]
    cx0 = min(b[0] for b in ext)
    cx1 = max(b[2] for b in ext)
    cy1 = max(b[3] for b in ext)
    content_w = cx1 - cx0
    # legend
    legend = _legend_rows(spec, L, insets_out, mode, zh)
    W = max(req_w, content_w + 2 * margin + 24, 300.0)
    leg_rows, leg_h = _legend_layout(legend, W - 2 * margin)
    notes = _footnote(spec, zh)
    note_lines = wrap(notes, W - 2 * margin, 8.6, False, 4) if notes else []
    H_content = cy1 + 26
    H = H_content + leg_h + (len(note_lines) * 11.5 + 8 if note_lines else 0) + margin
    if req_h and H < req_h:
        H = req_h
    # center horizontally
    dx = f2((W - content_w) / 2.0 - cx0)
    if abs(dx) > 0.01:
        _shift(L, dx, 0)
        for io in insets_out:
            _shift(io["L"], dx, 0)
            fr = io["frame"]
            io["frame"] = (f2(fr[0] + dx), fr[1], f2(fr[2] + dx), fr[3])
        for lb in labels:
            b = lb["box"]
            lb["box"] = (f2(b[0] + dx), b[1], f2(b[2] + dx), b[3])
    return {"spec": spec, "mode": mode, "direction": direction, "zh": zh, "L": L, "insets": insets_out, "labels": labels,
            "W": f2(W), "H": f2(H), "margin": margin, "title_lines": title_lines, "sub_lines": sub_lines,
            "legend": legend, "leg_rows": leg_rows, "leg_y": f2(H_content), "note_lines": note_lines,
            "ff": ff, "fonts": {"sans": sans, "cjk": cjk}, "requested_w": req_w, "requested_h": req_h}


def _legend_rows(spec: Dict[str, Any], L: Dict[str, Any], insets: List[Dict[str, Any]], mode: str, zh: bool) -> List[Dict[str, Any]]:
    plans = list(L["plan"]) + [p for io in insets for p in io["L"]["plan"]]
    rows: List[Dict[str, Any]] = []
    used = []
    unc = ("inferred", "putative", "unknown", "uncertain")
    for p in plans:   # a flow whose only connectors are inferred is explained by the inferred row
        if p["flow"] not in used and str(p["e"].get("certainty") or "") not in unc:
            used.append(p["flow"])
    for fl in FLOW_TYPES:
        if fl in used:
            st = FLOWS[fl]
            lab = str(((spec.get("legend") or {}).get("labels") or {}).get(fl) or (st.get("zh") if zh else st.get("en")))
            rows.append({"type": "flow", "flow": fl, "label": lab, "style": st})
    if any(str(p["e"].get("certainty") or "") in ("inferred", "putative", "unknown", "uncertain") for p in plans):
        rows.append({"type": "inferred", "label": "推测连接（原文未明确，标 ?）" if zh else "Inferred link (not explicit in source, marked ?)",
                     "style": _flow_style("sequence", "inferred")})
    if any(p["loop"] for p in plans):
        outer = all(p.get("track_side") != "direct" for p in plans if p["loop"] and not p.get("self_loop"))
        rows.append({"type": "loop", "label": ("回流/循环（外侧通道，标注终止条件）" if outer else "回流/循环（标注终止条件）") if zh
                     else ("Return / loop path (outer channel, exit condition labelled)" if outer else "Return / loop path (exit condition labelled)")})
    allM = list(L["M"].values()) + [n for io in insets for n in io["L"]["M"].values()]
    if any(n["no"] for n in allM):
        generated = any(n["no"] and (n.get("raw") or {}).get("no_generated") for n in allM)
        rows.append({"type": "badge", "label": ("步骤按流程顺序编号（原文未编号）" if generated else "编号与原文一致") if zh
                     else ("Steps numbered in flow order (not numbered in the source)" if generated else "Numbers follow the source text")})
    if mode in ("apparatus", "roadmap"):
        cats = []
        for n in allM:
            if n["cat"] not in cats:
                cats.append(n["cat"])
        if len(cats) >= 2:
            for c in cats:
                nm = CAT_NAMES.get(c, (c, c))
                rows.append({"type": "category", "cat": c, "label": nm[1] if zh else nm[0]})
    if insets:
        rows.append({"type": "inset", "label": "局部放大框（字母对应放大图）" if zh else "Magnified region (letter = detail panel)"})
    return rows


def _legend_layout(rows: List[Dict[str, Any]], avail: float) -> Tuple[List[List[Dict[str, Any]]], float]:
    if not rows:
        return [], 0.0
    lines: List[List[Dict[str, Any]]] = [[]]
    x = 0.0
    for r in rows:
        w = 40 + text_w(r["label"], 9.4) + 22
        r["w"] = w
        if lines[-1] and x + w > avail:
            lines.append([])
            x = 0.0
        lines[-1].append(r)
        x += w
    return lines, 22 + 18.0 * len(lines) + 8


def _footnote(spec: Dict[str, Any], zh: bool) -> str:
    fig = spec.get("figure") or {}
    srcs = str(fig.get("source_note") or "").strip()
    n_unc = len([u for u in spec.get("uncertainty") or [] if u])
    n_inf = len([e for e in spec.get("edges") or [] if isinstance(e, dict) and str(e.get("certainty") or "") in ("inferred", "putative", "unknown", "uncertain")])
    parts = []
    if srcs:
        parts.append(("来源：" if zh else "Source: ") + srcs)
    if n_unc or n_inf:
        parts.append((f"未明确/推测项 {n_unc + n_inf} 处，见 result.json 的 uncertainty" if zh else
                      f"{n_unc + n_inf} unresolved / inferred item(s) listed in result.json uncertainty"))
    return "；".join(parts) if zh else "; ".join(parts)


# --------------------------------------------------------------------------- SVG writer
def _node_shape(n: Dict[str, Any], fill: str, stroke: str) -> str:
    x, y, w, h = n["x"], n["y"], n["w"], n["h"]
    k = n["kind"]
    dash = ' stroke-dasharray="5 3"' if n["cat"] == "waste" or n["certainty"] in ("inferred", "uncertain") else ""
    sw = 2.0 if k in ("milestone", "goal") else 1.4
    if k == "decision":
        pts = f"{f2(x + w / 2)},{f2(y)} {f2(x + w)},{f2(y + h / 2)} {f2(x + w / 2)},{f2(y + h)} {f2(x)},{f2(y + h / 2)}"
        return f'<polygon class="node-shape" points="{pts}" fill="{fill}" stroke="{stroke}" stroke-width="{sw}"{dash}/>'
    if k == "data":
        pts = f"{f2(x + 9)},{f2(y)} {f2(x + w)},{f2(y)} {f2(x + w - 9)},{f2(y + h)} {f2(x)},{f2(y + h)}"
        return f'<polygon class="node-shape" points="{pts}" fill="{fill}" stroke="{stroke}" stroke-width="{sw}"{dash}/>'
    rx = h / 2 if k in ("start", "end") else (3 if k in ("output", "deliverable") else 6)
    return (f'<rect class="node-shape" x="{f2(x)}" y="{f2(y)}" width="{f2(w)}" height="{f2(h)}" rx="{f2(rx)}" '
            f'fill="{fill}" stroke="{stroke}" stroke-width="{sw}"{dash}/>')


def render_svg(F: Dict[str, Any]) -> Tuple[str, Dict[str, Any]]:
    W, H, ff = F["W"], F["H"], F["ff"]
    L = F["L"]
    zh = F["zh"]
    out: List[str] = []
    info: Dict[str, Any] = {"nodes": {}, "edges": {}, "layers": {}, "edge_samples": []}
    out.append(f'<svg xmlns="http://www.w3.org/2000/svg" width="{f2(W)}" height="{f2(H)}" viewBox="0 0 {f2(W)} {f2(H)}" '
               f'data-width-mm="{f2(W / MM)}" data-height-mm="{f2(H / MM)}" data-mode="{F["mode"]}" data-direction="{F["direction"]}" '
               f'data-generator="source-bound-apparatus-route">\n')
    out.append(f'<title>{esc(" ".join(F["title_lines"]) or "diagram")}</title>\n')
    out.append(f'<rect id="background" x="0" y="0" width="{f2(W)}" height="{f2(H)}" fill="#FFFFFF"/>\n')
    # ---- layer 1: phases / lanes
    out.append('<g id="layer-phases">\n')
    nph = 0
    if F["mode"] == "roadmap" and L.get("meta"):
        meta, grid = L["meta"], L["grid"]
        ytop = grid["row_y"][0] - L["head_h"] if L["M"] else 0
        ybot = max(n["y"] + n["h"] for n in L["M"].values()) + 12 if L["M"] else 0
        for c, p in enumerate(meta["phases"]):
            x0 = grid["col_x"][c] - 14
            x1 = grid["col_x"][c] + grid["col_w"][c] + 14
            fill = "#F7F9FC" if c % 2 == 0 else "#FFFFFF"
            pid = sid("phase", str(p.get("id")))
            srcs = ";".join(_src_list(p.get("source")))
            out.append(f'<g id="{pid}" data-phase-id="{esc(p.get("id"))}" data-source="{esc(srcs)}">\n')
            out.append(f'  <rect x="{f2(x0)}" y="{f2(ytop)}" width="{f2(x1 - x0)}" height="{f2(ybot - ytop)}" fill="{fill}" stroke="#D5DCE5" stroke-width="1" rx="8"/>\n')
            hy = ytop + 8
            out.append(f'  <rect x="{f2(x0 + 6)}" y="{f2(hy)}" width="{f2(x1 - x0 - 12)}" height="{f2(L["head_h"] - 22)}" fill="#E8EEF6" stroke="#9FB0C6" stroke-width="1" rx="6"/>\n')
            ty = hy + 16
            for ln in p.get("_lines", []):
                out.append(f'  <text x="{f2((x0 + x1) / 2)}" y="{f2(ty)}" text-anchor="middle" font-size="11" font-weight="bold" fill="#1E2A38" font-family="{esc(ff(ln))}">{esc(ln)}</text>\n')
                ty += 14.5
            if p.get("_period"):
                out.append(f'  <text x="{f2((x0 + x1) / 2)}" y="{f2(ty)}" text-anchor="middle" font-size="9" fill="#4A5563" font-family="{esc(ff(p["_period"]))}">{esc(p["_period"])}</text>\n')
                ty += 13
            for ln in p.get("_goal", []):
                out.append(f'  <text x="{f2((x0 + x1) / 2)}" y="{f2(ty + 2)}" text-anchor="middle" font-size="9.2" fill="#4A3B6B" font-family="{esc(ff(ln))}">{esc(ln)}</text>\n')
                ty += 12
            out.append('</g>\n')
            nph += 1
        # phase progression arrow on top of the header band
        if len(meta["phases"]) > 1:
            ya = ytop - 8
            xa0 = grid["col_x"][0] - 14
            xa1 = grid["col_x"][-1] + grid["col_w"][-1] + 14
            out.append(f'<path id="phase-progression" d="M {f2(xa0)} {f2(ya)} L {f2(xa1 - 10)} {f2(ya)}" stroke="#9FB0C6" stroke-width="3" fill="none"/>\n')
            out.append(f'<path d="M {f2(xa1)} {f2(ya)} L {f2(xa1 - 12)} {f2(ya - 6)} L {f2(xa1 - 12)} {f2(ya + 6)} Z" fill="#9FB0C6"/>\n')
        for r, ln in enumerate(meta["lanes"]):
            y0 = grid["row_y"][r] - 8
            y1 = grid["row_y"][r] + grid["row_h"][r] + 8
            lab = ln.get("_label") or ln.get("id")
            lines = wrap(lab, 84, 10.0, True, 3)
            lx = grid["col_x"][0] - 14 - 8
            out.append(f'<g id="{sid("lane", str(ln.get("id")))}" data-lane-id="{esc(ln.get("id"))}">\n')
            out.append(f'  <path d="M {f2(lx + 4)} {f2(y0)} L {f2(lx + 4)} {f2(y1)}" stroke="#B8C3D1" stroke-width="1.2"/>\n')
            ty = (y0 + y1) / 2 - (len(lines) - 1) * 6.5 + 3.5
            for t in lines:
                out.append(f'  <text x="{f2(lx - 2)}" y="{f2(ty)}" text-anchor="end" font-size="10" font-weight="bold" fill="#3F4A57" font-family="{esc(ff(t))}">{esc(t)}</text>\n')
                ty += 13
            out.append('</g>\n')
    out.append('</g>\n')
    info["layers"]["phases"] = nph
    # ---- layer 2: inset frames, magnifiers, leader lines
    out.append('<g id="layer-inset-frames">\n')
    for io in F["insets"]:
        fx0, fy0, fx1, fy1 = io["frame"]
        if io["focus"]:
            bx = [L["boxes"][f] for f in io["focus"]]
            m0 = (min(b[0] for b in bx) - 8, min(b[1] for b in bx) - 8, max(b[2] for b in bx) + 8, max(b[3] for b in bx) + 8)
            out.append(f'<g id="magnifier-{io["letter"]}" data-magnifier-for="{io["letter"]}" data-focus="{esc(",".join(io["focus"]))}">\n')
            out.append(f'  <rect x="{f2(m0[0])}" y="{f2(m0[1])}" width="{f2(m0[2] - m0[0])}" height="{f2(m0[3] - m0[1])}" fill="none" stroke="#3F4A57" stroke-width="1.2" stroke-dasharray="5 3" rx="6"/>\n')
            out.append('</g>\n')
            # leader lines between the magnifier box and the inset frame
            if fx0 > m0[2]:
                pairs = [((m0[2], m0[1]), (fx0, fy0)), ((m0[2], m0[3]), (fx0, fy1))]
            else:
                pairs = [((m0[0], m0[3]), (fx0, fy0)), ((m0[2], m0[3]), (fx1, fy0))]
            others = [b for k_, b in L["boxes"].items() if k_ not in io["focus"]]
            if not any(_seg_hits_box(a, b, ob) for (a, b) in pairs for ob in others):
                for (a, b) in pairs:
                    out.append(f'<path class="leader" d="M {f2(a[0])} {f2(a[1])} L {f2(b[0])} {f2(b[1])}" stroke="#A3ADBA" stroke-width="0.8" stroke-dasharray="3 3" fill="none"/>\n')
            out.append(f'<g class="magnifier-tag" data-tag-for="{io["letter"]}"><rect x="{f2(m0[2] - 9)}" y="{f2(m0[1] - 9)}" width="18" height="18" rx="9" fill="#3F4A57"/>'
                       f'<text x="{f2(m0[2])}" y="{f2(m0[1] + 4)}" text-anchor="middle" font-size="10" font-weight="bold" fill="#FFFFFF" font-family="Arial, sans-serif">{io["letter"]}</text></g>\n')
            io["magnifier"] = m0
        out.append(f'<g id="inset-{io["letter"]}" data-inset="{io["letter"]}" data-focus="{esc(",".join(io["focus"]))}" data-source="{esc(";".join(_src_list(io["raw"].get("source"))))}">\n')
        out.append(f'  <rect x="{f2(fx0)}" y="{f2(fy0)}" width="{f2(fx1 - fx0)}" height="{f2(fy1 - fy0)}" fill="#FCFCFD" stroke="#3F4A57" stroke-width="1.2" rx="8"/>\n')
        ty = fy0 + 17
        for t in io["title_lines"]:
            out.append(f'  <text x="{f2(fx0 + 12)}" y="{f2(ty)}" font-size="10.5" font-weight="bold" fill="#1E2A38" font-family="{esc(ff(t))}">{esc(t)}</text>\n')
            ty += 14
        out.append('</g>\n')
    out.append('</g>\n')
    # ---- edges (all diagrams)
    groups = [("", L)] + [(f"inset{io['letter']}:", io["L"]) for io in F["insets"]]
    out.append('<g id="layer-edges">\n')
    heads: List[str] = []
    for tagp, LL in groups:
        for p in LL["plan"]:
            e = p["e"]
            ek = tagp + edge_key(e)
            cert = str(e.get("certainty") or "confirmed")
            st = _flow_style(p["flow"], cert)
            pts = list(p["pts"])
            if len(pts) < 2:
                continue
            # shorten the final segment so the line ends under the arrowhead, not through its tip
            (ax, ay), (bx, by) = pts[-2], pts[-1]
            ang = math.atan2(by - ay, bx - ax)
            seg_len = math.hypot(bx - ax, by - ay)
            cut = min(ARROW * 0.75, max(0.0, seg_len - 1.0)) if st["head"] != "open" else 1.0
            pts_draw = pts[:-1] + [(f2(bx - cut * math.cos(ang)), f2(by - cut * math.sin(ang)))]
            bidir = bool(e.get("bidirectional"))
            if bidir:
                (cx_, cy_), (dx_, dy_) = pts[1], pts[0]
                ang0 = math.atan2(dy_ - cy_, dx_ - cx_)
                pts_draw = [(f2(dx_ - cut * math.cos(ang0)), f2(dy_ - cut * math.sin(ang0)))] + pts_draw[1:]
            d = "M " + " L ".join(f"{f2(x)} {f2(y)}" for x, y in pts_draw)
            eid = sid("edge", ek)
            srcs = ";".join(_src_list(e.get("source")))
            dash = f' stroke-dasharray="{st["dash"]}"' if st["dash"] else ""
            role = "loop" if p["loop"] else ("self-loop" if p["self_loop"] else "normal")
            cond = str(e.get("exit_condition") or e.get("condition") or "")
            out.append(f'<path id="{eid}" class="edge" d="{d}" fill="none" stroke="{st["stroke"]}" stroke-width="{st["width"]}"{dash} '
                       f'stroke-linejoin="round" data-edge-id="{esc(ek)}" data-from="{esc(tagp + p["from"])}" data-to="{esc(tagp + p["to"])}" '
                       f'data-flow-type="{p["flow"]}" data-role="{role}" data-certainty="{esc(cert)}" data-source="{esc(srcs)}"'
                       + (f' data-exit-condition="{esc(cond)}"' if p["loop"] else "")
                       + (f' data-from-port="{esc(e.get("from_port"))}"' if e.get("from_port") else "")
                       + (f' data-to-port="{esc(e.get("to_port"))}"' if e.get("to_port") else "")
                       + (' data-bidirectional="true"' if bidir else "") + '/>\n')
            hd, filled = arrow_head(pts[-1], ang, st["head"])
            fillc = st["stroke"] if filled else "none"
            if cert in ("inferred", "putative", "unknown", "uncertain") and filled:
                fillc = "#FFFFFF"
            heads.append(f'<path class="arrowhead" d="{hd}" fill="{fillc}" stroke="{st["stroke"]}" stroke-width="1.3" '
                         f'stroke-linejoin="round" data-arrow-for="{eid}" data-head="{st["head"]}"/>\n')
            if bidir:
                hd0, _ = arrow_head(pts[0], math.atan2(pts[0][1] - pts[1][1], pts[0][0] - pts[1][0]), st["head"])
                heads.append(f'<path class="arrowhead" d="{hd0}" fill="{fillc}" stroke="{st["stroke"]}" stroke-width="1.3" '
                             f'data-arrow-for="{eid}" data-head="{st["head"]}" data-end="start"/>\n')
            info["edges"][ek] = {"svg_id": eid, "from": tagp + p["from"], "to": tagp + p["to"], "flow": p["flow"], "role": role,
                                 "points": pts, "stroke": st["stroke"], "dash": st["dash"], "width": st["width"]}
            # pixel-inspection probes: points along the longest drawn segment, away from heads
            lab_boxes = [lb["box"] for lb in F["labels"]]
            cand: List[Tuple[float, float]] = []
            for (sx0, sy0), (sx1, sy1) in zip(pts_draw, pts_draw[1:]):
                ln = abs(sx1 - sx0) + abs(sy1 - sy0)
                for k in range(1, int(ln // 5)):
                    q = (sx0 + (sx1 - sx0) * k * 5 / ln, sy0 + (sy1 - sy0) * k * 5 / ln)
                    if math.hypot(q[0] - pts_draw[0][0], q[1] - pts_draw[0][1]) < 8 or math.hypot(q[0] - pts[-1][0], q[1] - pts[-1][1]) < 14:
                        continue
                    if any(b[0] - 3 <= q[0] <= b[2] + 3 and b[1] - 3 <= q[1] <= b[3] + 3 for b in lab_boxes):
                        continue
                    cand.append((f2(q[0]), f2(q[1])))
            if cand:
                step_ = max(1, len(cand) // 12)
                info["edge_samples"].append({"id": eid, "flow": p["flow"], "stroke": st["stroke"], "samples": cand[::step_][:12]})
    out.append('</g>\n')
    # ---- nodes
    out.append('<g id="layer-nodes">\n')
    badges: List[str] = []
    ports_svg: List[str] = []
    for tagp, LL in groups:
        for v, n in LL["M"].items():
            fill, stroke = CATS.get(n["cat"], CATS["material"])
            nid = sid("node", tagp + v)
            srcs = ";".join(n["src"])
            out.append(f'<g id="{nid}" class="node" data-node-id="{esc(tagp + v)}" data-kind="{esc(n["kind"])}" data-category="{esc(n["cat"])}" '
                       f'data-no="{esc(n["no"])}" data-source="{esc(srcs)}" data-certainty="{esc(n["certainty"])}"'
                       + (f' data-phase="{esc(n["raw"].get("phase"))}"' if n["raw"].get("phase") else "")
                       + (f' data-lane="{esc(n.get("lane"))}"' if n.get("lane") else "") + '>\n')
            out.append("  " + _node_shape(n, fill, stroke) + "\n")
            if n["icon"]:
                out.append("  <g class=\"icon\">" + icon_svg(n["icon"], n["x"] + 7, n["y"] + (n["h"] - 16) / 2, stroke) + "</g>\n")
            if n["kind"] == "milestone":
                mx, my = n["x"] + 11, n["cy"]
                out.append(f'  <path class="icon" d="M {f2(mx)} {f2(my - 6)} L {f2(mx + 6)} {f2(my)} L {f2(mx)} {f2(my + 6)} L {f2(mx - 6)} {f2(my)} Z" fill="{stroke}"/>\n')
            tx = n["x"] + n["icon_w"] + (n["w"] - n["icon_w"]) / 2
            block = len(n["lines"]) * LH + (len(n["sub"]) * LH_SUB + 2 if n["sub"] else 0)
            ty = n["cy"] - block / 2 + FS * 0.95
            bold = ' font-weight="bold"' if n["kind"] in ("milestone", "goal", "start", "end") else ""
            label_text = n["lines"]
            if len(label_text) == 1:
                out.append(f'  <text class="node-label" x="{f2(tx)}" y="{f2(ty)}" text-anchor="middle" font-size="{FS}"{bold} fill="#14202E" font-family="{esc(ff(n["label"]))}">{esc(label_text[0])}</text>\n')
            else:
                out.append(f'  <text class="node-label" x="{f2(tx)}" y="{f2(ty)}" text-anchor="middle" font-size="{FS}"{bold} fill="#14202E" font-family="{esc(ff(n["label"]))}">')
                for i, l in enumerate(label_text):
                    out.append(f'<tspan x="{f2(tx)}" dy="{0 if i == 0 else f2(LH)}">{esc(l)}</tspan>')
                out.append('</text>\n')
            ty += len(label_text) * LH + 2
            for l in n["sub"]:
                out.append(f'  <text class="node-param" x="{f2(tx)}" y="{f2(ty - 1)}" text-anchor="middle" font-size="{FS_SUB}" fill="#3F4A57" font-family="{esc(ff(l))}">{esc(l)}</text>\n')
                ty += LH_SUB
            out.append('</g>\n')
            info["nodes"][tagp + v] = {"svg_id": nid, "box": [n["x"], n["y"], n["w"], n["h"]], "kind": n["kind"], "no": n["no"]}
            if n["no"]:
                bw = max(17.0, text_w(n["no"], 8.6, True) + 9)
                bx, by = n["x"] - 5, n["y"] - 8
                if n["kind"] == "decision":   # diamond: sit on the upper-left edge, not in the empty bbox corner
                    bx, by = n["x"] + n["w"] / 4 - bw / 2, n["y"] + n["h"] / 4 - 7.5
                badges.append(f'<g class="badge" data-badge-for="{nid}"><rect x="{f2(bx)}" y="{f2(by)}" width="{f2(bw)}" height="15" rx="7.5" fill="{stroke}" stroke="#FFFFFF" stroke-width="1.2"/>'
                              f'<text x="{f2(bx + bw / 2)}" y="{f2(by + 11)}" text-anchor="middle" font-size="8.6" font-weight="bold" fill="#FFFFFF" font-family="{esc(ff(n["no"]))}">{esc(n["no"])}</text></g>\n')
            for pdef in n["raw"].get("ports") or []:
                if not isinstance(pdef, dict) or not pdef.get("label"):
                    continue
                pid = str(pdef.get("id"))
                pt = None
                for p in LL["plan"]:
                    if p["from"] == v and str(p["e"].get("from_port") or "") == pid:
                        pt, side = p["pts"][0], p["sside"]
                        break
                    if p["to"] == v and str(p["e"].get("to_port") or "") == pid:
                        pt, side = p["pts"][-1], p["tside"]
                        break
                if pt is None:
                    side = node_port_side(n, pid, LL["direction"]) or "right"
                    pt = side_point(n, side, 0.5)
                lab = str(pdef["label"])
                if side == "left":
                    lx, ly, anc = pt[0] + 5, pt[1] - 4, "start"
                elif side == "right":
                    lx, ly, anc = pt[0] - 5, pt[1] - 4, "end"
                elif side == "top":
                    lx, ly, anc = pt[0] + 4, pt[1] + 10, "start"
                else:
                    lx, ly, anc = pt[0] + 4, pt[1] - 4, "start"
                ports_svg.append(f'<g class="port" data-port-of="{nid}" data-port-id="{esc(pid)}"><rect x="{f2(pt[0] - 3)}" y="{f2(pt[1] - 3)}" width="6" height="6" fill="#FFFFFF" stroke="{stroke}" stroke-width="1.2"/>'
                                 f'<text x="{f2(lx)}" y="{f2(ly)}" text-anchor="{anc}" font-size="7.8" fill="{stroke}" font-family="{esc(ff(lab))}">{esc(lab)}</text></g>\n')
    out.append('</g>\n')
    # ---- top layer: arrowheads, port markers, badges, edge labels (never hidden by node fills)
    out.append('<g id="layer-top">\n')
    out.extend(heads)
    out.extend(ports_svg)
    out.extend(badges)
    for lb in F["labels"]:
        x0, y0, x1, y1 = lb["box"]
        p = lb["plan"]
        st = _flow_style(p["flow"], str(p["e"].get("certainty") or "confirmed"))
        eid = sid("edge", lb["edge"])
        out.append(f'<g class="edge-label" data-label-for="{eid}"><rect x="{f2(x0)}" y="{f2(y0)}" width="{f2(x1 - x0)}" height="{f2(y1 - y0)}" rx="4" fill="#FFFFFF" fill-opacity="0.94" stroke="{st["stroke"]}" stroke-width="0.6"/>')
        ty = y0 + FS_EDGE + 1.5
        for t in lb["lines"]:
            out.append(f'<text x="{f2((x0 + x1) / 2)}" y="{f2(ty)}" text-anchor="middle" font-size="{FS_EDGE}" fill="#1E2A38" font-family="{esc(ff(t))}">{esc(t)}</text>')
            ty += FS_EDGE * 1.25
        out.append('</g>\n')
    out.append('</g>\n')
    info["layers"].update({"edges": sum(len(LL["plan"]) for _, LL in groups), "nodes": sum(len(LL["M"]) for _, LL in groups),
                           "arrowheads": len(heads), "badges": len(badges), "edge_labels": len(F["labels"]), "ports": len(ports_svg),
                           "insets": len(F["insets"])})
    # ---- legend
    out.append('<g id="layer-legend">\n')
    if F["leg_rows"]:
        m = F["margin"]
        y = F["leg_y"]
        out.append(f'<path d="M {f2(m)} {f2(y)} L {f2(W - m)} {f2(y)}" stroke="#D5DCE5" stroke-width="1"/>\n')
        out.append(f'<text x="{f2(m)}" y="{f2(y + 15)}" font-size="9.6" font-weight="bold" fill="#1E2A38" font-family="{esc(ff("图例" if zh else "Legend"))}">{"图例" if zh else "Legend"}</text>\n')
        yy = y + 32
        for line in F["leg_rows"]:
            x = m
            for r in line:
                out.append(_legend_entry(r, x, yy, ff))
                x += r["w"]
            yy += 18
    out.append('</g>\n')
    # ---- title & footnote
    out.append('<g id="layer-title">\n')
    ty = F["margin"] + 14
    for t in F["title_lines"]:
        out.append(f'<text id="figure-title" x="{f2(W / 2)}" y="{f2(ty)}" text-anchor="middle" font-size="15" font-weight="bold" fill="#0F1B2A" font-family="{esc(ff(t))}">{esc(t)}</text>\n')
        ty += 19
    for t in F["sub_lines"]:
        out.append(f'<text x="{f2(W / 2)}" y="{f2(ty)}" text-anchor="middle" font-size="10" fill="#4A5563" font-family="{esc(ff(t))}">{esc(t)}</text>\n')
        ty += 13
    info["title_box"] = {"x0": f2(W / 2 - max([text_w(t, 15, True) for t in F["title_lines"]] + [0]) / 2),
                         "x1": f2(W / 2 + max([text_w(t, 15, True) for t in F["title_lines"]] + [0]) / 2),
                         "y": f2(F["margin"] + 9)} if F["title_lines"] else None
    if F["note_lines"]:
        ny = H - F["margin"] - (len(F["note_lines"]) - 1) * 11.5 + 2
        for t in F["note_lines"]:
            out.append(f'<text class="footnote" x="{f2(F["margin"])}" y="{f2(ny)}" font-size="8.6" fill="#5B6573" font-family="{esc(ff(t))}">{esc(t)}</text>\n')
            ny += 11.5
    out.append('</g>\n</svg>\n')
    return "".join(out), info


def _legend_entry(r: Dict[str, Any], x: float, y: float, ff: Any) -> str:
    t = r["type"]
    lab = r["label"]
    txt = f'<text x="{f2(x + 40)}" y="{f2(y + 3.5)}" font-size="9.4" fill="#1E2A38" font-family="{esc(ff(lab))}">{esc(lab)}</text>'
    if t in ("flow", "inferred"):
        st = r["style"]
        dash = f' stroke-dasharray="{st["dash"]}"' if st["dash"] else ""
        hd, filled = arrow_head((x + 34, y), 0.0, st["head"], 7.5)
        fillc = st["stroke"] if filled else "none"
        if t == "inferred" and filled:
            fillc = "#FFFFFF"
        flow = r.get("flow") or "inferred"
        return (f'<g class="legend-row" data-legend-flow="{flow}"><path d="M {f2(x)} {f2(y)} L {f2(x + 29)} {f2(y)}" fill="none" stroke="{st["stroke"]}" '
                f'stroke-width="{st["width"]}"{dash} data-legend-sample="line"/><path d="{hd}" fill="{fillc}" stroke="{st["stroke"]}" stroke-width="1.2" data-legend-sample="head" data-head="{st["head"]}"/>{txt}</g>\n')
    if t == "loop":
        return (f'<g class="legend-row" data-legend-item="loop"><path d="M {f2(x + 30)} {f2(y - 5)} L {f2(x + 30)} {f2(y + 4)} L {f2(x + 4)} {f2(y + 4)} L {f2(x + 4)} {f2(y - 3)}" '
                f'fill="none" stroke="#2F3B48" stroke-width="1.4"/><path d="M {f2(x + 4)} {f2(y - 7)} L {f2(x + 0.5)} {f2(y - 1)} L {f2(x + 7.5)} {f2(y - 1)} Z" fill="#2F3B48"/>{txt}</g>\n')
    if t == "badge":
        return (f'<g class="legend-row" data-legend-item="badge"><rect x="{f2(x + 6)}" y="{f2(y - 7)}" width="20" height="14" rx="7" fill="#2F3B48"/>'
                f'<text x="{f2(x + 16)}" y="{f2(y + 3.5)}" text-anchor="middle" font-size="8" font-weight="bold" fill="#FFFFFF" font-family="Arial, sans-serif">1</text>{txt}</g>\n')
    if t == "category":
        fill, stroke = CATS.get(r["cat"], CATS["material"])
        return (f'<g class="legend-row" data-legend-category="{r["cat"]}"><rect x="{f2(x + 4)}" y="{f2(y - 7)}" width="26" height="14" rx="3" fill="{fill}" stroke="{stroke}" stroke-width="1.3"/>{txt}</g>\n')
    if t == "inset":
        return (f'<g class="legend-row" data-legend-item="inset"><rect x="{f2(x + 4)}" y="{f2(y - 7)}" width="26" height="14" rx="3" fill="none" stroke="#3F4A57" stroke-width="1.2" stroke-dasharray="5 3"/>{txt}</g>\n')
    return ""


# --------------------------------------------------------------------------- self check & entry point
def _self_check(F: Dict[str, Any]) -> List[str]:
    probs = []
    boxes = list(F["L"]["boxes"].items()) + [(f"{io['letter']}:{k}", b) for io in F["insets"] for k, b in io["L"]["boxes"].items()]
    for i in range(len(boxes)):
        for j in range(i + 1, len(boxes)):
            if _box_overlap(boxes[i][1], boxes[j][1], -0.5):
                probs.append(f"overlap {boxes[i][0]} / {boxes[j][0]}")
    W, H = F["W"], F["H"]
    for k, b in boxes:
        if b[0] < 2 or b[1] < 2 or b[2] > W - 2 or b[3] > H - 2:
            probs.append(f"out of canvas {k}")
    for lb in F["labels"]:
        if not lb["ok"]:
            probs.append(f"label collision {lb['edge']}")
    for io in F["insets"]:
        fr = io["frame"]
        if any(_box_overlap(fr, b, 4) for b in F["L"]["boxes"].values()):
            probs.append(f"inset {io['letter']} overlaps overview")
    return probs


def build_svg(spec: Dict[str, Any], brief: Dict[str, Any], fonts: Dict[str, Any], out_path: Path,
              extras: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    """Lay out + write the SVG. If the first layout has a collision / overflow, widen all
    gaps once (x1.35) and re-layout; the chosen attempt is reported."""
    attempts = []
    F = build_figure(spec, fonts, 1.0)
    probs = _self_check(F)
    attempts.append({"scale_gap": 1.0, "problems": probs[:8]})
    if probs:
        F2 = build_figure(spec, fonts, 1.35)
        p2 = _self_check(F2)
        attempts.append({"scale_gap": 1.35, "problems": p2[:8]})
        if len(p2) < len(probs):
            F, probs = F2, p2
    svg, info = render_svg(F)
    out_path.write_text(svg, encoding="utf-8")
    changes = []
    if len(attempts) > 1:
        changes.append({"what": "layout", "detail": f"first layout had {len(attempts[0]['problems'])} collision(s); gaps widened x1.35",
                        "by": "auto layout"})
    if F["W"] > F["requested_w"] + 1:
        changes.append({"what": "canvas", "detail": f"canvas widened from {F['requested_w'] / MM:.0f} mm to {F['W'] / MM:.0f} mm so nothing overlaps or is clipped",
                        "by": "auto layout"})
    fallbacks = list(F["L"].get("fallbacks") or []) + [x for io in F["insets"] for x in io["L"].get("fallbacks") or []]
    return {"sha256": hashlib.sha256(svg.encode("utf-8")).hexdigest(), "mode": F["mode"], "direction": F["direction"],
            "canvas_px": [F["W"], F["H"]], "canvas_mm": [f2(F["W"] / MM), f2(F["H"] / MM)],
            "requested_mm": [f2(F["requested_w"] / MM), f2(F["requested_h"] / MM) if F["requested_h"] else None],
            "nodes": info["nodes"], "edges": info["edges"], "layers": info["layers"], "edge_samples": info["edge_samples"],
            "title_box": info.get("title_box"), "self_check": {"attempts": attempts, "remaining": probs[:10]},
            "route_fallbacks": fallbacks, "changes": changes, "legend_rows": [r.get("flow") or r.get("cat") or r["type"] for r in F["legend"]],
            "insets": [{"letter": io["letter"], "focus": io["focus"], "frame": io["frame"], "magnifier": io.get("magnifier"),
                        "title": io["title"]} for io in F["insets"]],
            "labels_unresolved": [lb["edge"] for lb in F["labels"] if not lb["ok"]], "zh": F["zh"]}


# --------------------------------------------------------------------------- independent read-back
def _sample_path(d: str) -> List[Tuple[float, float]]:
    toks = re.findall(r"[MLHVZmlhvz]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?", d or "")
    pts: List[Tuple[float, float]] = []
    i, cmd, cur = 0, "", (0.0, 0.0)
    while i < len(toks):
        t = toks[i]
        if t.isalpha():
            cmd = t
            i += 1
            if cmd in "Zz" and pts:
                pts.append(pts[0])
            continue
        if cmd in ("M", "L") and i + 1 < len(toks):
            cur = (float(toks[i]), float(toks[i + 1]))
            pts.append(cur)
            i += 2
        elif cmd == "H":
            cur = (float(t), cur[1])
            pts.append(cur)
            i += 1
        elif cmd == "V":
            cur = (cur[0], float(t))
            pts.append(cur)
            i += 1
        else:
            i += 1
    return pts


def parse_svg(path: Path) -> Dict[str, Any]:
    """Read the written SVG back with a plain XML parser (no layout state is reused)."""
    import xml.etree.ElementTree as ET

    root = ET.parse(str(path)).getroot()
    parent = {c: p for p in root.iter() for c in p}
    nodes, edges, heads, texts, legend, insets, mags, badges, phases = [], [], [], [], [], [], [], [], []

    def tag(el: Any) -> str:
        return el.tag.rsplit("}", 1)[-1]

    def fl(v: Any, d: float = 0.0) -> float:
        try:
            return float(v)
        except Exception:
            return d
    for el in root.iter():
        t, a = tag(el), el.attrib
        if t == "g" and a.get("data-node-id"):
            n = {"svg_id": a.get("id"), "id": a["data-node-id"], "kind": a.get("data-kind"), "no": a.get("data-no") or "",
                 "source": a.get("data-source") or "", "category": a.get("data-category"), "phase": a.get("data-phase")}
            shape = next((c for c in el if "node-shape" in (c.get("class") or "")), None)
            if shape is not None:
                if tag(shape) == "rect":
                    n.update({"x": fl(shape.get("x")), "y": fl(shape.get("y")), "w": fl(shape.get("width")), "h": fl(shape.get("height"))})
                else:
                    nums = [float(v) for v in re.findall(r"[-+]?\d*\.?\d+", shape.get("points", ""))]
                    xs_, ys_ = nums[0::2], nums[1::2]
                    n.update({"x": min(xs_), "y": min(ys_), "w": max(xs_) - min(xs_), "h": max(ys_) - min(ys_)})
                n["fill"], n["stroke"] = shape.get("fill"), shape.get("stroke")
            n["label"] = " ".join("".join(c.itertext()).strip() for c in el if tag(c) == "text" and "node-label" in (c.get("class") or ""))
            nodes.append(n)
        elif t == "path" and a.get("data-edge-id"):
            edges.append({"svg_id": a.get("id"), "id": a["data-edge-id"], "from": a.get("data-from"), "to": a.get("data-to"),
                          "flow": a.get("data-flow-type"), "role": a.get("data-role"), "certainty": a.get("data-certainty"),
                          "source": a.get("data-source") or "", "pts": _sample_path(a.get("d", "")), "stroke": a.get("stroke"),
                          "dash": a.get("stroke-dasharray") or "", "width": fl(a.get("stroke-width")),
                          "exit_condition": a.get("data-exit-condition"), "bidirectional": a.get("data-bidirectional") == "true"})
        elif t == "path" and a.get("data-arrow-for"):
            pts = _sample_path(a.get("d", ""))
            heads.append({"for": a["data-arrow-for"], "pts": pts, "head": a.get("data-head"), "end": a.get("data-end") or "target",
                          "fill": a.get("fill"), "stroke": a.get("stroke")})
        elif t == "text":
            anc, in_node, in_legend, in_label, in_badge = parent.get(el), False, False, False, False
            while anc is not None:
                aa = anc.attrib
                if aa.get("data-node-id"):
                    in_node = True
                if aa.get("id") == "layer-legend":
                    in_legend = True
                if "edge-label" in (aa.get("class") or ""):
                    in_label = True
                if "badge" in (aa.get("class") or "") or "port" in (aa.get("class") or ""):
                    in_badge = True
                anc = parent.get(anc)
            if tag(parent.get(el)) == "text":
                continue
            texts.append({"text": "".join(el.itertext()).strip(), "x": fl(a.get("x")), "y": fl(a.get("y")),
                          "size": fl(a.get("font-size"), 11), "anchor": a.get("text-anchor") or "start",
                          "bold": a.get("font-weight") == "bold", "in_node": in_node, "in_legend": in_legend,
                          "in_label": in_label, "in_badge": in_badge, "id": a.get("id"),
                          "lines": max(1, len([c for c in el if tag(c) == "tspan"]))})
        elif t == "g" and a.get("data-legend-flow"):
            line = next((c for c in el if c.get("data-legend-sample") == "line"), None)
            head = next((c for c in el if c.get("data-legend-sample") == "head"), None)
            legend.append({"flow": a["data-legend-flow"], "stroke": line.get("stroke") if line is not None else None,
                           "dash": (line.get("stroke-dasharray") or "") if line is not None else "",
                           "width": fl(line.get("stroke-width")) if line is not None else 0.0,
                           "head": head.get("data-head") if head is not None else None,
                           "label": "".join("".join(c.itertext()) for c in el if tag(c) == "text").strip()})
        elif t == "g" and a.get("data-inset"):
            r = next((c for c in el if tag(c) == "rect"), None)
            insets.append({"letter": a["data-inset"], "focus": [f for f in (a.get("data-focus") or "").split(",") if f],
                           "title": " ".join("".join(c.itertext()).strip() for c in el if tag(c) == "text"),
                           "box": (fl(r.get("x")), fl(r.get("y")), fl(r.get("x")) + fl(r.get("width")), fl(r.get("y")) + fl(r.get("height"))) if r is not None else None})
        elif t == "g" and a.get("data-magnifier-for"):
            r = next((c for c in el if tag(c) == "rect"), None)
            mags.append({"letter": a["data-magnifier-for"], "focus": [f for f in (a.get("data-focus") or "").split(",") if f],
                         "box": (fl(r.get("x")), fl(r.get("y")), fl(r.get("x")) + fl(r.get("width")), fl(r.get("y")) + fl(r.get("height"))) if r is not None else None})
        elif t == "g" and "badge" in (a.get("class") or "") and a.get("data-badge-for"):
            badges.append({"for": a["data-badge-for"], "text": "".join(el.itertext()).strip()})
        elif t == "g" and a.get("data-phase-id"):
            phases.append({"id": a["data-phase-id"], "source": a.get("data-source") or ""})
    outlined = len(texts) == 0 and any(len(el.get("d") or "") > 2000 for el in root.iter() if tag(el) == "path")
    return {"nodes": nodes, "edges": edges, "heads": heads, "texts": texts, "legend": legend, "insets": insets,
            "magnifiers": mags, "badges": badges, "phases": phases, "text_elements": len(texts), "outlined_glyphs": outlined,
            "canvas": {"width": fl(root.get("width")), "height": fl(root.get("height"))},
            "layers": [el.get("id") for el in root if tag(el) == "g"]}


def text_bbox(t: Dict[str, Any]) -> Tuple[float, float, float, float]:
    sz = float(t.get("size") or 11)
    w = text_w(t.get("text") or "", sz, bool(t.get("bold")))
    nlines = int(t.get("lines") or 1)
    if nlines > 1:
        w = w / nlines * 1.25
    x, y = float(t["x"]), float(t["y"])
    anc = t.get("anchor") or "start"
    x0 = x - w / 2 if anc == "middle" else (x - w if anc == "end" else x)
    return (x0, y - sz * 0.92, x0 + w, y + sz * 0.28 + (nlines - 1) * sz * 1.3)


def _dist_to_box(pt: Tuple[float, float], b: Tuple[float, float, float, float]) -> float:
    dx = max(b[0] - pt[0], 0.0, pt[0] - b[2])
    dy = max(b[1] - pt[1], 0.0, pt[1] - b[3])
    return math.hypot(dx, dy)


def readback_checks(parsed: Dict[str, Any]) -> Dict[str, Any]:
    """Topology + geometry checks on the parsed SVG only: arrow direction & dangling ends,
    node overlaps, text overflow, connectors crossing unrelated units, legend = glyphs."""
    nodes = {n["id"]: n for n in parsed["nodes"] if "x" in n}
    box = {k: (n["x"], n["y"], n["x"] + n["w"], n["y"] + n["h"]) for k, n in nodes.items()}
    W = parsed["canvas"]["width"]
    H = parsed["canvas"]["height"]
    issues: List[Dict[str, Any]] = []
    heads_by: Dict[str, List[Dict[str, Any]]] = {}
    for hd in parsed["heads"]:
        heads_by.setdefault(hd["for"], []).append(hd)
    arrow_ok = dangling = 0
    for e in parsed["edges"]:
        pts = e["pts"]
        if len(pts) < 2 or e["from"] not in box or e["to"] not in box:
            issues.append({"code": "EDGE_DANGLING", "where": e["id"], "detail": "connector has no drawable path or an unknown endpoint"})
            dangling += 1
            continue
        d_start = _dist_to_box(pts[0], box[e["from"]])
        if e.get("bidirectional"):
            d_start = max(0.0, d_start - ARROW)
        hs = [h for h in heads_by.get(e["svg_id"], []) if h["end"] == "target"]
        if not hs:
            issues.append({"code": "ARROW_MISSING", "where": e["id"], "detail": "connector has no arrowhead at its target end"})
            continue
        tip = hs[0]["pts"][1] if hs[0]["head"] == "open" and len(hs[0]["pts"]) >= 3 else hs[0]["pts"][0]
        d_tip_target = _dist_to_box(tip, box[e["to"]])
        d_tip_source = _dist_to_box(tip, box[e["from"]])
        d_end = math.hypot(pts[-1][0] - tip[0], pts[-1][1] - tip[1])
        if d_start > 3.0 or d_end > ARROW + 3.0:
            issues.append({"code": "EDGE_DANGLING", "where": e["id"],
                           "detail": f"path starts {d_start:.1f}px from {e['from']} / ends {d_end:.1f}px from its arrow tip"})
            dangling += 1
        elif d_tip_target > 3.0 or (d_tip_source < d_tip_target and e["from"] != e["to"]):
            issues.append({"code": "ARROW_DIRECTION_MISMATCH", "where": e["id"],
                           "detail": f"arrow tip is {d_tip_target:.1f}px from target {e['to']} (source {d_tip_source:.1f}px): direction not proven"})
        else:
            arrow_ok += 1
        for k, b in box.items():
            if k in (e["from"], e["to"]):
                continue
            inner = (b[0] + 2, b[1] + 2, b[2] - 2, b[3] - 2)
            if any(_seg_hits_box(p, q, inner) for p, q in zip(pts, pts[1:])):
                issues.append({"code": "EDGE_CROSSES_NODE", "where": e["id"], "detail": f"connector crosses unrelated unit '{k}'"})
                break
    ks = list(box)
    for i in range(len(ks)):
        for j in range(i + 1, len(ks)):
            if _box_overlap(box[ks[i]], box[ks[j]], -0.5):
                issues.append({"code": "NODE_OVERLAP", "where": f"{ks[i]} / {ks[j]}", "detail": "two units overlap"})
    for t in parsed["texts"]:
        if not t["text"]:
            continue
        tb = text_bbox(t)
        if tb[0] < -1 or tb[1] < -1 or tb[2] > W + 1 or tb[3] > H + 1:
            issues.append({"code": "TEXT_OUT_OF_CANVAS", "where": t["text"][:30], "detail": f"text box {tuple(round(v) for v in tb)} exceeds {W:.0f}x{H:.0f}"})
        if not t["in_node"] and not t["in_badge"] and not t["in_legend"]:
            for k, b in box.items():
                if _box_overlap(tb, b, -1.5):
                    issues.append({"code": "TEXT_OVER_NODE", "where": t["text"][:30], "detail": f"label overlaps unit '{k}'"})
                    break
    # legend must show exactly the glyph used for every flow type
    used: Dict[str, Dict[str, Any]] = {}
    for e in parsed["edges"]:
        key = e["flow"] if e.get("certainty") not in ("inferred", "putative", "unknown", "uncertain") else None
        if key and key not in used:
            used[key] = e
    leg = {l["flow"]: l for l in parsed["legend"]}
    legend_rows = []
    for fl_, e in used.items():
        l = leg.get(fl_)
        if l is None:
            issues.append({"code": "LEGEND_MISSING", "where": fl_, "detail": f"flow type '{fl_}' is drawn but has no legend row"})
            continue
        same = (str(l["stroke"]).lower() == str(e["stroke"]).lower() and l["dash"].strip() == e["dash"].strip()
                and abs(l["width"] - e["width"]) < 0.25)
        legend_rows.append({"flow": fl_, "legend": {"stroke": l["stroke"], "dash": l["dash"], "width": l["width"], "head": l["head"]},
                            "drawn": {"stroke": e["stroke"], "dash": e["dash"], "width": e["width"]}, "match": same})
        if not same:
            issues.append({"code": "LEGEND_STYLE_MISMATCH", "where": fl_, "detail": "legend sample differs from the drawn connector style"})
    for l in parsed["legend"]:
        if l["flow"] not in used and l["flow"] != "inferred":
            issues.append({"code": "LEGEND_UNUSED", "where": l["flow"], "detail": "legend row for a flow type that is not drawn"})
    # insets: callout box must contain every focus unit; inset title names them
    for mg in parsed["magnifiers"]:
        for f in mg["focus"]:
            b = box.get(f)
            if b is None or mg["box"] is None or not (mg["box"][0] <= b[0] and mg["box"][1] <= b[1] and mg["box"][2] >= b[2] and mg["box"][3] >= b[3]):
                issues.append({"code": "INSET_CALLOUT_MISMATCH", "where": mg["letter"], "detail": f"magnifier {mg['letter']} does not enclose unit '{f}'"})
    # grayscale safety: every pair of used flow styles differs in dash pattern or width
    styles = [(k, v["dash"], v["width"]) for k, v in used.items()]
    gray_pairs = []
    for i in range(len(styles)):
        for j in range(i + 1, len(styles)):
            a, b = styles[i], styles[j]
            if a[1] == b[1] and abs(a[2] - b[2]) < 0.5:
                gray_pairs.append(f"{a[0]}/{b[0]}")
    return {"issues": issues, "arrows_ok": arrow_ok, "edges": len(parsed["edges"]), "dangling": dangling,
            "legend_rows": legend_rows, "grayscale_ambiguous_pairs": gray_pairs}
