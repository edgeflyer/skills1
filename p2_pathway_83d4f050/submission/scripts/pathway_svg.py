#!/usr/bin/env python3
"""Pathway diagram model: SBGN-style glyphs, compartment layout, deterministic
editable SVG, independent read-back geometry checks, vector PDF + >=300 DPI PNG
export chain (every external process under a hard timeout), and source-preserving
in-place edits of supplied SVGs with a topology-invariance signature.

Pure standard library for SVG generation; export tools are probed at runtime.
"""
from __future__ import annotations

import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

sys.path.insert(0, str(Path(__file__).resolve().parent))
import common as C  # noqa: E402

sys.setrecursionlimit(4000)

MM = 96.0 / 25.4  # px per mm

# Okabe-Ito colourblind-safe palette (+ greys)
OKABE = {
    "blue": "#0072B2", "orange": "#E69F00", "green": "#009E73", "red": "#D55E00",
    "purple": "#CC79A7", "yellow": "#F0E442", "cyan": "#56B4E9", "vermillion": "#D55E00",
    "black": "#000000", "grey": "#999999", "lightgrey": "#D3D3D3",
}
COMPARTMENT_FILL = {
    "extracellular": "#F2F6FA", "membrane": "#FDF3E3", "cytoplasm": "#F7F9F4",
    "organelle": "#F4F0F8", "nucleus": "#EDF2F7", "default": "#FBFBFB",
}
COMPARTMENT_STROKE = {"membrane": "#B07B3F", "nucleus": "#6B7F9E", "default": "#9AA7B5"}
ZONE_ORDER = ["extracellular", "membrane", "cytoplasm", "organelle", "nucleus"]

NODE_KINDS = ("protein", "gene", "rna", "complex", "compound", "cell", "receptor", "ligand",
              "kinase", "phosphatase", "transcription_factor", "unspecified")

# each edge type -> glyph and legend meaning (kept tight and deterministic)
EDGE_TYPES = {
    "activate":     {"glyph": "filled arrow",       "line": "solid",  "meaning": "activation / stimulation / up-regulation"},
    "inhibit":      {"glyph": "flat T-bar",         "line": "solid",  "meaning": "inhibition / repression / blocking"},
    "phosphorylate": {"glyph": "filled circle (P)", "line": "solid",  "meaning": "phosphorylation (kinase -> target)"},
    "dephosphorylate": {"glyph": "filled circle (P-removed)", "line": "solid", "meaning": "dephosphorylation"},
    "ubiquitinate": {"glyph": "filled circle (Ub)", "line": "solid",  "meaning": "ubiquitination (E3 ligase -> target)"},
    "bind":         {"glyph": "plain line, no arrowhead", "line": "solid", "meaning": "physical binding / complex formation"},
    "translocate":  {"glyph": "dashed arrow",       "line": "dashed", "meaning": "translocation / transport between compartments"},
    "recruit":      {"glyph": "open arrow",         "line": "solid",  "meaning": "recruitment"},
    "catalyze":     {"glyph": "open circle",        "line": "solid",  "meaning": "catalysis / processing"},
    "express":      {"glyph": "open circle",        "line": "solid",  "meaning": "gene expression / transcription"},
    "putative":     {"glyph": "dashed line + ?",    "line": "dashed", "meaning": "putative or unknown interaction"},
}
MODIFIED_BADGES = {"phosphorylated": ("P", "filled circle"), "ubiquitinated": ("Ub", "filled circle"),
                   "acetylated": ("Ac", "filled circle"), "methylated": ("Me", "filled circle")}

# human genes are all-caps; mouse/rat/xenopus/zebrafish only first letter caps
GENE_CASE = {"human": "upper", "homo sapiens": "upper", "mouse": "first", "mus musculus": "first",
             "rat": "first", "rattus norvegicus": "first", "zebrafish": "lower", "danio rerio": "lower",
             "xenopus": "first", "fly": "first", "drosophila": "first"}


class SpecError(Exception):
    def __init__(self, code: str, path: str, hint: str):
        self.code, self.path, self.hint = code, path, hint
        super().__init__(f"{code} at {path}: {hint}")


def f2(x: float) -> float:
    return round(float(x), 2)


def gene_label(raw: str, species: Optional[str]) -> Tuple[str, List[str]]:
    """Return (display label, notes) applying species case conventions to genes."""
    notes: List[str] = []
    name = (raw or "").strip()
    if not name or not species:
        return name, notes
    sp = species.strip().lower()
    rule = GENE_CASE.get(sp, GENE_CASE.get(sp.split()[0], "first"))
    normalized = name
    if rule == "upper":
        normalized = name.upper()
    elif rule == "first":
        m = re.match(r"^([A-Za-z][A-Za-z0-9.()'/-]*)(.*)$", name)
        normalized = (m.group(1)[0].upper() + m.group(1)[1:].lower() + m.group(2)) if m else name
    elif rule == "lower":
        normalized = name.lower()
    if normalized != name:
        notes.append(f"gene '{name}' written as '{normalized}' ({species} convention); drawn italic")
    else:
        notes.append(f"gene '{name}' kept as written ({species} convention); drawn italic")
    return normalized, notes


# --------------------------------------------------------------------------- geometry
def _node_zone(n: Dict[str, Any], lay: Dict[str, Any]) -> str:
    """The zone (band) a node's compartment belongs to, used for read-back checks."""
    comp = str(n.get("compartment") or "")
    for b in lay.get("bands") or []:
        if comp in [m.get("id") for m in b.get("members", [])]:
            return b["zone"]
    if comp in ZONE_ORDER:
        return comp
    return str(n.get("zone") or "cytoplasm")


def rect_port(rect: Dict[str, float], target: Tuple[float, float]) -> Tuple[float, float]:
    """Point on the rectangle boundary towards `target` (centre ray)."""
    cx, cy = rect["cx"], rect["cy"]
    hw, hh = rect["hw"], rect["hh"]
    dx, dy = target[0] - cx, target[1] - cy
    if abs(dx) < 1e-6 and abs(dy) < 1e-6:
        return cx, cy + hh
    # t where the ray exits the box
    t = min((hw / abs(dx)) if dx else 1e9, (hh / abs(dy)) if dy else 1e9)
    return f2(cx + dx * t), f2(cy + dy * t)


def arrow_points(tip: Tuple[float, float], angle: float, size: float = 8.0) -> str:
    """Filled triangle with its point at `tip`, pointing along `angle` (radians)."""
    back = (tip[0] - size * math.cos(angle), tip[1] - size * math.sin(angle))
    perp = (size * 0.42 * math.sin(angle), -size * 0.42 * math.cos(angle))
    p1 = (f2(back[0] + perp[0]), f2(back[1] + perp[1]))
    p2 = (f2(back[0] - perp[0]), f2(back[1] - perp[1]))
    return f"M {f2(tip[0])} {f2(tip[1])} L {p1[0]} {p1[1]} L {p2[0]} {p2[1]} Z"


def tbar_points(port: Tuple[float, float], angle: float, half: float = 7.0) -> str:
    """Flat inhibition bar centred on the port, perpendicular to the line."""
    perp = (half * math.sin(angle), -half * math.cos(angle))
    a = (f2(port[0] + perp[0]), f2(port[1] + perp[1]))
    b = (f2(port[0] - perp[0]), f2(port[1] - perp[1]))
    return f"M {a[0]} {a[1]} L {b[0]} {b[1]}"


def esc(s: Any) -> str:
    return (str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace('"', "&quot;").replace("'", "&#39;"))


def norm_label(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


# --------------------------------------------------------------------------- layout
def build_layout(spec: Dict[str, Any]) -> Dict[str, Any]:
    """Deterministic layered layout: compartment bands + longest-path ranks.

    Returns {width_mm, height_mm, compartments:[{id, x0,y0,x1,y1, zone}],
             nodes:{id:{cx,cy,hw,hh,w,h}}}
    """
    fig = spec.get("figure") or {}
    width_mm = float(fig.get("width_mm", 180))
    height_mm = float(fig.get("height_mm", 130))
    comps_in = spec.get("compartments") or []
    nodes_in = spec.get("nodes") or []
    edges_in = spec.get("edges") or []
    legend_on = (spec.get("legend") or {}).get("show", True) if isinstance(spec.get("legend"), dict) else True
    legend_w = 56.0 if legend_on else 0.0

    if not comps_in:
        comps_in = [{"id": "cell", "label": "Cell", "zone": "default"}]
    # keep declared order but group into bands by zone
    bands: List[Dict[str, Any]] = []
    seen = set()
    for c in comps_in:
        zone = str(c.get("zone") or "cytoplasm")
        if zone not in seen:
            seen.add(zone)
            bands.append({"zone": zone, "label": c.get("label") or zone,
                          "members": [c], "double": bool(c.get("double_membrane"))})
        else:
            bands[-1]["members"].append(c)
    # order bands by canonical zone order; unknown zones keep their relative order at the end
    def zone_rank(z: str) -> int:
        return ZONE_ORDER.index(z) if z in ZONE_ORDER else 99
    bands.sort(key=lambda b: (zone_rank(b["zone"]), b["zone"]))

    n_bands = len(bands)
    margins = 6.0  # mm
    if n_bands == 1:
        tops = [margins]
        heights = [height_mm - 2 * margins]
    else:
        avail = height_mm - 2 * margins - (n_bands - 1) * 3.0
        weights = []
        for b in bands:
            if b["zone"] == "membrane":
                weights.append(0.10)
            elif b["zone"] in ("extracellular",):
                weights.append(0.22)
            else:
                weights.append(0.68 / max(1, n_bands - 2))
        heights = [avail * w for w in weights]
        # a membrane band must still hold its transmembrane boxes plus the label
        for k, b in enumerate(bands):
            if b["zone"] == "membrane" and heights[k] < 22.0:
                diff = 22.0 - heights[k]
                heights[k] = 22.0
                others = [j for j in range(len(heights)) if j != k and heights[j] > 12.0]
                if others:
                    per = diff / len(others)
                    for j in others:
                        heights[j] = max(10.0, heights[j] - per)
        tops = []
        y = margins
        for h in heights:
            tops.append(y)
            y += h + 3.0
    band_geom = []
    for b, top, h in zip(bands, tops, heights):
        band_geom.append({"zone": b["zone"], "label": b["label"], "double": b["double"],
                          "x0": margins, "y0": f2(top), "x1": f2(width_mm - margins - legend_w),
                          "y1": f2(top + h), "members": b["members"]})

    # longest-path ranks over directed edges; feedback (back) edges are excluded
    # so cyclic pathways keep their forward direction and loops route backwards
    ids = [str(n.get("id") or n.get("label") or f"n{i}") for i, n in enumerate(nodes_in)]
    ranks: Dict[str, int] = {i: 0 for i in ids}
    adj: Dict[str, List[str]] = {i: [] for i in ids}
    directed: List[Tuple[str, str]] = []
    for e in edges_in:
        if e.get("type") in ("bind",) and e.get("certainty") != "putative":
            continue  # binding is undirected
        a, b = str(e.get("from")), str(e.get("to"))
        if a in adj and b in adj:
            adj[a].append(b)
            directed.append((a, b))
    back_edges: List[Tuple[str, str]] = []
    visited: set = set()
    instack: set = set()

    def dfs(u: str) -> None:
        visited.add(u)
        instack.add(u)
        for v in adj.get(u, []):
            if v in instack:
                back_edges.append((u, v))
            elif v not in visited:
                dfs(v)
        instack.remove(u)

    for i in ids:
        if i not in visited:
            dfs(i)
    back_set = set(back_edges)
    max_rank = max(1, len(ids) - 1)
    for _ in range(len(ids) + 4):
        changed = False
        for a, b in directed:
            if (a, b) in back_set:
                continue
            if min(ranks[a] + 1, max_rank) > ranks[b]:
                ranks[b] = min(ranks[a] + 1, max_rank)
                changed = True
        if not changed:
            break
    layers: Dict[int, List[str]] = {}
    for i, r in ranks.items():
        layers.setdefault(r, []).append(i)
    max_layer = max(layers) if layers else 0
    col_w = (width_mm - 2 * margins - 14.0) / max(1, max_layer)

    # assign nodes to bands: explicit compartment id, else by zone, else cytoplasm
    def node_band(n: Dict[str, Any]) -> int:
        comp = str(n.get("compartment") or "")
        for bi, b in enumerate(band_geom):
            if comp and comp in [m.get("id") for m in b["members"]]:
                return bi
            if not comp and b["zone"] == (n.get("zone") or "cytoplasm"):
                return bi
        for bi, b in enumerate(band_geom):
            if b["zone"] == "cytoplasm":
                return bi
        return 0

    pos: Dict[str, Dict[str, float]] = {}
    band_cols: Dict[int, List[str]] = {}
    for i, n in enumerate(nodes_in):
        bi = node_band(n)
        band_cols.setdefault(bi, []).append(ids[i])
    for bi, col_ids in band_cols.items():
        b = band_geom[bi]
        ncol = max(1, max((ranks.get(i, 0) for i in col_ids), default=0) + 1)
        n_in = len(col_ids)
        # group nodes sharing a column; spread them horizontally around the column centre
        col_groups: Dict[int, List[str]] = {}
        for nid in col_ids:
            col_groups.setdefault(ranks.get(nid, 0), []).append(nid)
        col_w = (b["x1"] - b["x0"] - 20.0) / max(1, ncol)
        for layer, members in col_groups.items():
            m = len(members)
            for k, nid in enumerate(members):
                x = b["x0"] + 10.0 + (layer + 0.5) * col_w + (k - (m - 1) / 2.0) * 24.0
                y = b["y0"] + (b["y1"] - b["y0"]) * ((0.5 if n_in == 1 else (col_ids.index(nid) + 0.5) / n_in) if n_in else 0.5)
                lbl = str(next((n.get("label") or n.get("id") or nid for n in nodes_in if
                                str(n.get("id") or n.get("label")) == nid), nid))
                # box width follows the label so adjacent columns do not collide
                hw = max(8.0, min(26.0, 2.0 + len(lbl) * 11 * 0.62 / (2 * MM)))
                # clamp inside the content area so node boxes never spill into the legend strip
                x = min(max(x, b["x0"] + hw + 1.5), b["x1"] - hw - 1.5)
                pos[nid] = {"cx": f2(x), "cy": f2(y), "hw": f2(hw), "hh": 6.0, "w": f2(hw * 2), "h": 12.0}
    # explicit overrides
    for i, n in enumerate(nodes_in):
        if n.get("x") is not None and n.get("y") is not None:
            p = pos[ids[i]]
            p["cx"], p["cy"] = f2(float(n["x"])), f2(float(n["y"]))
        if n.get("w"):
            p["hw"] = float(n["w"]) / 2.0
        if n.get("h"):
            p["hh"] = float(n["h"]) / 2.0
    # make room for chart panels below the last band: extend the canvas height
    charts = spec.get("charts") or []
    chart_need = sum(float(c.get("height_mm", 40)) + 5.0 for c in charts if isinstance(c, dict)) if charts else 0.0
    bottom = band_geom[-1]["y1"] if band_geom else margins
    if chart_need and bottom + chart_need + 4.0 > height_mm:
        height_mm = bottom + chart_need + 6.0
    return {"width_mm": width_mm, "height_mm": height_mm, "bands": band_geom,
            "nodes": pos, "layers": layers, "ranks": ranks}


# --------------------------------------------------------------------------- SVG building
def _svg_open(width_mm: float, height_mm: float, extra: str = "") -> str:
    w = f2(width_mm * MM)
    h = f2(height_mm * MM)
    return (f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}" '
            f'viewBox="0 0 {w} {h}" data-width-mm="{width_mm}" data-height-mm="{height_mm}"{extra}>\n')


def _rect_attrs(x: float, y: float, w: float, h: float, **kw: Any) -> str:
    parts = [f'x="{f2(x)}" y="{f2(y)}" width="{f2(w)}" height="{f2(h)}"']
    for k, v in kw.items():
        parts.append(f'{k}="{esc(v)}"')
    return " ".join(parts)


def build_svg(spec: Dict[str, Any], brief: Dict[str, Any], font: Dict[str, str],
              out_path: Path, extras: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    """Render the spec into a deterministic editable SVG. Returns a report dict."""
    import hashlib

    extras = extras or {}
    fig = spec.get("figure") or {}
    lay = build_layout(spec)
    W, H = lay["width_mm"], lay["height_mm"]
    font_sans = font.get("sans", "DejaVu Sans")
    font_cjk = font.get("cjk_sans") or font_sans
    has_cjk = any(C.has_cjk(str(n.get("label") or n.get("id") or "")) for n in spec.get("nodes") or []) \
        or any(C.has_cjk(c.get("label") or "") for c in spec.get("compartments") or []) \
        or C.has_cjk(str(fig.get("title") or ""))

    node_defs = {str(n.get("id") or n.get("label")): n for n in spec.get("nodes") or []}
    edge_defs = [e for e in (spec.get("edges") or []) if str(e.get("from")) in lay["nodes"] and str(e.get("to")) in lay["nodes"]]
    changes: List[Dict[str, Any]] = []
    hard: List[Dict[str, Any]] = []

    L: List[str] = [_svg_open(W, H, ' xmlns:xlink="http://www.w3.org/1999/xlink"')]
    L.append('<defs>\n</defs>\n')

    # ---------------------------------------------------------------- compartments
    L.append('<g id="compartments">\n')
    for b in lay["bands"]:
        x0, y0 = b["x0"] * MM, b["y0"] * MM
        w = (b["x1"] - b["x0"]) * MM
        h = (b["y1"] - b["y0"]) * MM
        fill = COMPARTMENT_FILL.get(b["zone"], COMPARTMENT_FILL["default"])
        stroke = COMPARTMENT_STROKE.get(b["zone"], COMPARTMENT_STROKE["default"])
        dash = ' stroke-dasharray="8 5"' if b["double"] else ""
        attrs = _rect_attrs(x0, y0, w, h, fill=fill, stroke=stroke, stroke_width=1.4, rx=8, opacity=0.55)
        L.append(f'<g id="comp-{C.sha8(b["zone"])}" data-compartment="{esc(b["zone"])}">\n')
        L.append(f'  <rect id="comp-{C.sha8(b["zone"])}-rect" {attrs}{dash}/>\n')
        if b["double"]:  # double lipid bilayer: inner line
            attrs2 = _rect_attrs(x0 + 4, y0 + 4, w - 8, h - 8, fill="none", stroke=stroke, stroke_width=0.8)
            L.append(f'  <rect id="comp-{C.sha8(b["zone"])}-inner" {attrs2}{dash}/>\n')
        for m in b["members"]:
            lbl = norm_label(str(m.get("label") or b["zone"]))
            L.append(f'  <text id="comp-{C.sha8(b["zone"])}-label" x="{f2(x0 + 6)}" y="{f2(y0 + 9)}" '
                     f'font-family="{esc(font_cjk if C.has_cjk(lbl) else font_sans)}" font-size="10" '
                     f'fill="#555F6B" font-style="italic">{esc(lbl)}</text>\n')
        L.append('</g>\n')
    L.append('</g>\n')

    # ---------------------------------------------------------------- edges
    L.append('<g id="edges">\n')
    edge_map: Dict[str, Dict[str, Any]] = {}
    for e in edge_defs:
        eid = str(e.get("id") or f"e{len(edge_map) + 1}")
        typ = str(e.get("type") or "activate")
        if typ not in EDGE_TYPES:
            hard.append({"code": "EDGE_TYPE_INVALID", "where": f"edges[{edge_defs.index(e)}].type",
                         "hint": f"'{typ}' is not a known type; use one of {sorted(EDGE_TYPES)}"})
            continue
        certain = str(e.get("certainty") or "confirmed")
        src, dst = str(e.get("from")), str(e.get("to"))
        a, b = lay["nodes"][src], lay["nodes"][dst]
        x1, y1 = a["cx"] * MM, a["cy"] * MM
        x2, y2 = b["cx"] * MM, b["cy"] * MM
        ang = math.atan2(y2 - y1, x2 - x1)
        port = rect_port({"cx": b["cx"] * MM, "cy": b["cy"] * MM, "hw": b["hw"] * MM, "hh": b["hh"] * MM},
                         (x1, y1))
        dashed = (EDGE_TYPES[typ]["line"] == "dashed") or (certain in ("putative", "unknown"))
        if certain in ("putative", "unknown") and typ not in ("putative",):
            typ = "putative"  # an uncertain relation is never drawn as a definite arrow
            changes.append({"what": f"edge {eid}", "before": str(e.get('type')), "after": "putative",
                            "reason": "source states the relation as putative/unknown; drawn dashed with ?"})
        dash = ' stroke-dasharray="7 5"' if dashed else ""
        colour = e.get("color") or OKABE["black"]
        width = float(e.get("width") or 1.6)
        path = f'M {f2(x1)} {f2(y1)} L {f2(x2)} {f2(y2)}'
        L.append(f'  <path id="e-{C.sha8(eid)}" data-relation="{esc(eid)}" data-type="{esc(typ)}" data-from="{esc(src)}" '
                 f'data-to="{esc(dst)}" data-src="{esc(e.get("source") or "")}" data-certainty="{esc(certain)}" '
                 f'd="{path}" fill="none" stroke="{esc(colour)}" stroke-width="{f2(width)}"{dash}/>\n')
        glyph = ""
        if typ == "activate":
            glyph = arrow_points(port, ang)
        elif typ == "inhibit":
            glyph = tbar_points(port, ang)
            L.append(f'  <path id="e-{C.sha8(eid)}-bar" d="{glyph}" stroke="{esc(colour)}" stroke-width="{f2(width + 1.0)}" '
                     f'fill="none"/>\n')
            glyph = ""
        elif typ in ("phosphorylate", "dephosphorylate", "ubiquitinate", "acetylated", "methylated"):
            circ = port
            L.append(f'  <circle id="e-{C.sha8(eid)}-mod" cx="{f2(circ[0])}" cy="{f2(circ[1])}" r="3.6" fill="{esc(colour)}"/>\n')
            tag = {"phosphorylate": "P", "dephosphorylate": "P", "ubiquitinate": "Ub",
                   "acetylated": "Ac", "methylated": "Me"}.get(typ, "")
            if tag:
                L.append(f'  <text id="e-{C.sha8(eid)}-tag" x="{f2(circ[0] + 5)}" y="{f2(circ[1] - 5)}" font-size="8" '
                         f'font-style="italic" fill="{esc(colour)}" font-family="{esc(font_sans)}">{esc(tag)}</text>\n')
        elif typ == "bind":
            if certain == "directed":
                L.append(f'  <circle id="e-{C.sha8(eid)}-b" cx="{f2(port[0])}" cy="{f2(port[1])}" r="3.0" fill="none" '
                         f'stroke="{esc(colour)}" stroke-width="1.2"/>\n')
        elif typ == "translocate":
            glyph = arrow_points(port, ang)
        elif typ == "recruit":
            # open arrowhead: two stroked segments
            back = (port[0] - 8 * math.cos(ang), port[1] - 8 * math.sin(ang))
            p1 = (back[0] + 3.4 * math.sin(ang), back[1] - 3.4 * math.cos(ang))
            p2 = (back[0] - 3.4 * math.sin(ang), back[1] + 3.4 * math.cos(ang))
            L.append(f'  <path id="e-{C.sha8(eid)}-head" d="M {f2(p1[0])} {f2(p1[1])} L {f2(port[0])} {f2(port[1])} '
                     f'L {f2(p2[0])} {f2(p2[1])}" fill="none" stroke="{esc(colour)}" stroke-width="{f2(width)}"/>\n')
        elif typ in ("catalyze", "express"):
            L.append(f'  <circle id="e-{C.sha8(eid)}-cat" cx="{f2(port[0])}" cy="{f2(port[1])}" r="3.4" fill="none" '
                     f'stroke="{esc(colour)}" stroke-width="1.2"/>\n')
        elif typ == "putative":
            mid = (f2((x1 + x2) / 2), f2((y1 + y2) / 2))
            L.append(f'  <text id="e-{C.sha8(eid)}-q" x="{f2(mid[0] + 4)}" y="{f2(mid[1] - 4)}" font-size="11" '
                     f'font-weight="bold" fill="{esc(colour)}" font-family="{esc(font_sans)}">?</text>\n')
            if certain == "directed" or str(e.get("direction") or "") == "directed":
                glyph = arrow_points(port, ang)
        if glyph:
            L.append(f'  <path id="e-{C.sha8(eid)}-head" d="{glyph}" fill="{esc(colour)}"/>\n')
        if e.get("effect"):
            mid = ((x1 + x2) / 2, (y1 + y2) / 2)
            L.append(f'  <text id="e-{C.sha8(eid)}-fx" x="{f2(mid[0] + 4)}" y="{f2(mid[1] - 4)}" font-size="8.5" '
                     f'fill="#444" font-family="{esc(font_cjk if C.has_cjk(str(e["effect"])) else font_sans)}">{esc(e["effect"])}</text>\n')
        edge_map[eid] = {"id": f"e-{C.sha8(eid)}", "from": src, "to": dst, "type": typ, "certainty": certain,
                         "source": e.get("source") or ""}
    L.append('</g>\n')

    # ---------------------------------------------------------------- nodes
    L.append('<g id="nodes">\n')
    node_map: Dict[str, Dict[str, Any]] = {}
    for i, n in enumerate(spec.get("nodes") or []):
        nid = str(n.get("id") or n.get("label") or f"n{i}")
        kind = str(n.get("kind") or "protein")
        if kind not in NODE_KINDS:
            hard.append({"code": "NODE_KIND_INVALID", "where": f"nodes[{i}].kind",
                         "hint": f"'{kind}' is not a known kind; use one of {sorted(NODE_KINDS)}"})
            kind = "protein"
        p = lay["nodes"].get(nid) or {"cx": 60.0, "cy": 30.0, "hw": 11.0, "hh": 7.5}
        x = p["cx"] * MM
        y = p["cy"] * MM
        hw = p.get("hw", 11.0) * MM
        hh = p.get("hh", 7.5) * MM
        label = norm_label(str(n.get("label") or nid))
        notes: List[str] = []
        italic = kind in ("gene", "rna")
        if kind == "gene":
            label, notes = gene_label(label, n.get("species"))
            italic = True
        elif kind == "rna":
            italic = True
        for note in notes:
            changes.append({"what": f"node {nid} label", "before": str(n.get("label")), "after": label, "reason": note})
        fill = n.get("fill") or "#FFFFFF"
        stroke = n.get("stroke") or ("#5A6B7B" if kind == "protein" else "#333333")
        shape = "ellipse" if kind in ("compound", "cell") else "rect"
        zone = _node_zone(n, lay)
        data = (f'data-entity="{esc(nid)}" data-kind="{esc(kind)}" data-compartment="{esc(zone)}" '
                f'data-src="{esc(n.get("source") or "")}"')
        font_style = 'font-style="italic"' if italic else ""
        if kind == "complex":
            L.append(f'  <g id="n-{C.sha8(nid)}" {data}>\n'
                     f'    <rect x="{f2(x - hw - 3)}" y="{f2(y - hh - 3)}" width="{f2(2 * hw + 6)}" height="{f2(2 * hh + 6)}" rx="10" fill="none" stroke="{esc(stroke)}" stroke-width="1.0" stroke-dasharray="3 2"/>\n'
                     f'    <rect x="{f2(x - hw)}" y="{f2(y - hh)}" width="{f2(2 * hw)}" height="{f2(2 * hh)}" rx="8" fill="{esc(fill)}" stroke="{esc(stroke)}" stroke-width="1.5"/>\n'
                     f'    <text x="{f2(x)}" y="{f2(y + 3.4)}" text-anchor="middle" font-size="11" {font_style} font-family="{esc(font_cjk if C.has_cjk(label) else font_sans)}" fill="#111">{esc(label)}</text>\n'
                     f'  </g>\n')
        elif shape == "ellipse":
            L.append(f'  <g id="n-{C.sha8(nid)}" {data}>\n'
                     f'    <ellipse cx="{f2(x)}" cy="{f2(y)}" rx="{f2(hw)}" ry="{f2(hh)}" fill="{esc(fill)}" stroke="{esc(stroke)}" stroke-width="1.5"/>\n'
                     f'    <text x="{f2(x)}" y="{f2(y + 3.4)}" text-anchor="middle" font-size="11" {font_style} font-family="{esc(font_cjk if C.has_cjk(label) else font_sans)}" fill="#111">{esc(label)}</text>\n'
                     f'  </g>\n')
        else:
            dash = ' stroke-dasharray="4 3"' if n.get("uncertain") else ""
            L.append(f'  <g id="n-{C.sha8(nid)}" {data}>\n'
                     f'    <rect x="{f2(x - hw)}" y="{f2(y - hh)}" width="{f2(2 * hw)}" height="{f2(2 * hh)}" rx="7" fill="{esc(fill)}" stroke="{esc(stroke)}" stroke-width="1.5"{dash}/>\n'
                     f'    <text x="{f2(x)}" y="{f2(y + 3.4)}" text-anchor="middle" font-size="11" {font_style} font-family="{esc(font_cjk if C.has_cjk(label) else font_sans)}" fill="#111">{esc(label)}</text>\n'
                     f'  </g>\n')
        if n.get("modified") and str(n["modified"]) in MODIFIED_BADGES:
            tag, _ = MODIFIED_BADGES[str(n["modified"])]
            L.append(f'  <g id="n-{C.sha8(nid)}-mod"><circle cx="{f2(x + hw - 2)}" cy="{f2(y - hh + 2)}" r="4.5" fill="{OKABE["blue"]}"/>'
                     f'<text x="{f2(x + hw - 2)}" y="{f2(y - hh + 3.6)}" text-anchor="middle" font-size="6.5" fill="#fff" font-weight="bold">{esc(tag)}</text></g>\n')
        node_map[nid] = {"id": f"n-{C.sha8(nid)}", "label": label, "kind": kind, "italic": italic,
                         "compartment": n.get("compartment") or "", "source": n.get("source") or "",
                         "cx": x / MM, "cy": y / MM, "hw": hw / MM, "hh": hh / MM}
    L.append('</g>\n')

    # ---------------------------------------------------------------- encoding (colour scale by data)
    encoding = spec.get("encoding") or {}
    scale_legend: List[Dict[str, Any]] = []
    if isinstance(encoding, dict) and encoding.get("node_fill"):
        enc = encoding["node_fill"]
        cells = enc.get("cells") or {}
        values = []
        for nid, ref in cells.items():
            rows = extras.get("cell_rows", {}).get(str(ref), [])
            raw = rows[0].get("raw") if rows else None
            try:
                v = float(re.sub(r"[^\d.\-]", "", str(raw)))
                values.append((nid, v))
            except Exception:
                values.append((nid, None))
        vals = [v for _, v in values if v is not None]
        lo_auto, hi_auto = ((min(vals), max(vals)) if vals else (0.0, 1.0))
        lo_auto, hi_auto = min(lo_auto, 0.0), max(hi_auto, 0.0)  # zero stays in range
        scale = enc.get("scale") if isinstance(enc.get("scale"), dict) else {"name": enc.get("scale") or "blues"}
        stops = scale.get("colors") if isinstance(scale.get("colors"), list) and scale.get("colors") else None
        if not stops:
            stops = ["#F7FBFF", "#9ECAE1", "#2171B5"] if (scale.get("name") or "blues") == "blues" else ["#FEE0D2", "#FC9272", "#DE2D26"]
        lo = float(enc.get("lo") if enc.get("lo") is not None else (scale.get("vmin") if scale.get("vmin") is not None else lo_auto))
        hi = float(enc.get("hi") if enc.get("hi") is not None else (scale.get("vmax") if scale.get("vmax") is not None else hi_auto))
        missing_c = str(scale.get("missing") or "#FFFFFF")
        for nid, v in values:
            if nid not in node_map:
                continue
            if v is None:
                col = missing_c
            else:
                t = 0.5 if hi == lo else max(0.0, min(1.0, (v - lo) / (hi - lo)))
                col = stops[int(min(len(stops) - 1, max(0, t * (len(stops) - 1))))]
            L.append(f'<rect id="enc-{C.sha8(nid)}" data-entity="{esc(nid)}" data-src="{esc(str(cells.get(nid)))}" data-value="{f2(v if v is not None else 0)}" '
                     f'x="{f2(node_map[nid]["cx"] * MM - node_map[nid]["hw"] * MM + 1.5)}" y="{f2(node_map[nid]["cy"] * MM - node_map[nid]["hh"] * MM + 1.5)}" '
                     f'width="{f2(node_map[nid]["hw"] * 2 * MM - 3)}" height="3.2" fill="{col}" opacity="0.9"/>\n')
        label = str(scale.get("label") or enc.get("label") or "expression level")
        scale_legend.append({"kind": "encoding", "label": label, "low": f2(lo), "high": f2(hi),
                             "colors": stops, "source": "; ".join(sorted(str(c) for c in cells.values()))})

    # ---------------------------------------------------------------- charts first: their height sets the canvas
    legend = spec.get("legend") if isinstance(spec.get("legend"), dict) else {}
    charts = spec.get("charts") or []
    chart_reports = {"svg_lines": [], "reports": [], "max_y": None}
    if charts:
        chart_reports = build_charts(charts, extras or {}, font_cjk, font_sans,
                                     auto_y=(lay["bands"][-1]["y1"] + 5.0) if lay.get("bands") else None,
                                     max_x=W - (56.0 if legend.get("show", True) else 0.0) - 6.0)

    # ---------------------------------------------------------------- legend
    lw_mm = 56.0
    lx = (W - lw_mm) * MM - 2
    used_types = sorted({e["type"] for e in edge_map.values()})
    rows = len(used_types) + len(scale_legend) * 2
    lh_mm = (6 + rows) * 4.6 + 4
    # grow the canvas so legend and stacked charts always fit inside it
    H_final = H
    if chart_reports.get("max_y"):
        H_final = max(H_final, chart_reports["max_y"] + 4)
    if legend.get("show", True):
        H_final = max(H_final, lh_mm + 10)
    if H_final > H:
        L[0] = _svg_open(W, H_final, ' xmlns:xlink="http://www.w3.org/1999/xlink"')
    if legend.get("show", True):
        L.append('<g id="legend">\n')
        ly = (H_final - lh_mm) * MM - 4
        L.append(f'  <rect id="legend-box" x="{f2(lx)}" y="{f2(ly)}" width="{(lw_mm * MM)}" height="{(lh_mm * MM)}" fill="#FFFFFF" stroke="#CCCCCC" stroke-width="1" rx="6"/>\n')
        L.append(f'  <text id="legend-title" x="{f2(lx + 5)}" y="{f2(ly + 5 * MM)}" font-size="9.5" font-weight="bold" fill="#333">Legend</text>\n')
        row = 0
        for typ in used_types:
            e = EDGE_TYPES[typ]
            yy = ly + (6 + row) * 4.6 * MM
            dash_attr = ' stroke-dasharray="5 4"' if e["line"] == "dashed" else ""
            L.append(f'  <line id="le-{C.sha8("edge-" + typ)}" data-legend-for="{esc(typ)}" x1="{f2(lx + 5)}" y1="{f2(yy)}" x2="{f2(lx + 19)}" y2="{f2(yy)}" '
                     f'stroke="#333" stroke-width="1.4"{dash_attr}/>\n')
            if e["glyph"].startswith("filled arrow"):
                L.append(f'  <path d="{arrow_points((lx + 19, yy), 0, 6)}" fill="#333"/>\n')
            elif e["glyph"].startswith("flat T"):
                L.append(f'  <path d="{tbar_points((lx + 12, yy), 0, 5)}" stroke="#333" stroke-width="2"/>\n')
            elif "circle" in e["glyph"] and "?" not in e["glyph"]:
                L.append(f'  <circle cx="{f2(lx + 12)}" cy="{f2(yy)}" r="3" fill="#333"/>\n')
            elif "?" in e["glyph"]:
                L.append(f'  <text x="{f2(lx + 9)}" y="{f2(yy + 3)}" font-size="9" font-weight="bold">?</text>\n')
            meaning = e["meaning"][:26]
            L.append(f'  <text id="le-{C.sha8("edge-" + typ)}-t" x="{f2(lx + 24)}" y="{f2(yy + 3)}" font-size="7.5" fill="#333">{esc(meaning)}</text>\n')
            row += 1
        for s in scale_legend:
            yy = ly + (6 + row) * 4.6 * MM
            L.append(f'  <text x="{f2(lx + 5)}" y="{f2(yy + 3)}" font-size="8" fill="#333">{esc(s["label"])}: {s["low"]} -> {s["high"]}</text>\n')
            for k, c in enumerate(s["colors"]):
                L.append(f'  <rect x="{f2(lx + 5 + k * 13)}" y="{f2(yy + 5)}" width="11" height="5" fill="{c}"/>\n')
            row += 2
        L.append('</g>\n')

    # ---------------------------------------------------------------- charts (rendered lines, already computed above)
    if charts:
        L.append('<g id="charts">\n')
        L.extend(chart_reports["svg_lines"])
        L.append('</g>\n')

    if fig.get("title"):
        L.append(f'<text id="figure-title" x="{f2(W / 2)}" y="{f2(5.5 * MM)}" text-anchor="middle" font-size="12" '
                 f'font-weight="bold" fill="#111" font-family="{esc(font_cjk if C.has_cjk(str(fig["title"])) else font_sans)}">{esc(fig["title"])}</text>\n')

    L.append('</svg>\n')
    svg = "\n".join(L)
    out_path.write_text(svg, encoding="utf-8")
    return {"svg": str(out_path), "sha256": hashlib.sha256(svg.encode("utf-8")).hexdigest(),
            "nodes": node_map, "edges": edge_map, "changes": changes, "hard": hard,
            "width_mm": W, "height_mm": H_final, "scale_legend": scale_legend,
            "chart_reports": chart_reports}


# --------------------------------------------------------------------------- charts
def _num(raw: Any) -> Optional[float]:
    """Strict numeric parse: float() first, then tolerant cleanup; never strips 'e'."""
    if raw is None:
        return None
    if isinstance(raw, bool):
        return None
    if isinstance(raw, (int, float)):
        return float(raw)
    s = str(raw).strip().replace(",", "")
    try:
        return float(s)
    except Exception:
        pass
    m = re.match(r"^[^0-9\-+.]*([-+]?\d*\.?\d+(?:[eE][-+]?\d+)?)", s)
    return float(m.group(1)) if m else None


def _series_values(s: Dict[str, Any], extras: Dict[str, Any]) -> Dict[str, Optional[float]]:
    """Resolve a series' data dict: {cat -> float} from cell refs or numeric literals."""
    out: Dict[str, Optional[float]] = {}
    for cat, v in (s.get("data") or {}).items():
        if isinstance(v, str) and "!" in str(v):
            rows = extras.get("cell_rows", {}).get(str(v))
            out[cat] = _num(rows[0].get("raw")) if rows else None
        else:
            out[cat] = _num(v)
    return out


def _auto_range(vals: List[float]) -> Tuple[float, float]:
    vals = [v for v in vals if v is not None]
    lo, hi = min(vals + [0.0]), max(vals + [0.0])
    if lo == hi:
        pad = max(1.0, abs(lo) * 0.1)
        return lo - pad, hi + pad
    pad = (hi - lo) * 0.08
    return lo - pad, hi + pad


def build_charts(charts: List[Dict[str, Any]], extras: Dict[str, Any], font_cjk: str, font_sans: str,
                 auto_y: Optional[float] = None, max_x: Optional[float] = None) -> Dict[str, Any]:
    """Publication charts (bar/dot/line/heatmap) with per-mark source cells and a geometry report.

    The value axis always fits the resolved data (auto-range incl. 0); explicit ymin/ymax are
    treated as limits and the range is widened when data falls outside. Marks are drawn at their
    TRUE heights - never clamped. The report gives every mark's geometry for read-back checks."""
    lines: List[str] = []
    reports: List[Dict[str, Any]] = []
    max_y: Optional[float] = None
    for ci, ch in enumerate(charts):
        cid = str(ch.get("id") or f"chart{ci + 1}")
        typ = str(ch.get("type") or "bar")
        px = float(ch.get("x_mm", 10))
        if auto_y is not None:
            # charts always stack below the lowest compartment band, whatever the spec said
            py = max(float(ch.get("y_mm", 0.0) or 0.0), float(auto_y))
        else:
            py = float(ch.get("y_mm", 10))
        pw = float(ch.get("width_mm", 90))
        if max_x and px + pw > max_x:
            pw = max(40.0, max_x - px)
        ph = float(ch.get("height_mm", 40))
        max_y = max(max_y or 0.0, py + ph)
        lines.append(f'<g id="chart-{C.sha8(cid)}" data-chart="{esc(cid)}">\n')
        lines.append(f'  <rect x="{f2(px * MM)}" y="{f2(py * MM)}" width="{f2(pw * MM)}" height="{f2(ph * MM)}" fill="#FFFFFF" stroke="#AAA" stroke-width="1"/>\n')
        marks: Dict[str, Any] = {}
        rep: Dict[str, Any] = {"chart_id": cid, "type": typ, "marks": []}
        if typ in ("bar", "dot"):
            series = [s for s in (ch.get("series") or []) if isinstance(s, dict)]
            svals = [_series_values(s, extras) for s in series]
            cats: List[str] = []
            for sd in svals:
                for k in sd:
                    if k not in cats:
                        cats.append(k)
            if not series or not cats:
                lines.append(f'  <text x="{f2(px * MM + 8)}" y="{f2(py * MM + 14)}" font-size="8.5" fill="#B33">no data resolved for {esc(cid)}</text>\n')
                rep["marks"] = []
                lines.append('</g>\n')
                reports.append(rep)
                continue
            n_s = len(series)
            x0, x1 = px * MM + 8, (px + pw) * MM - 6
            y0, y1 = py * MM + 8 + 10, (py + ph) * MM - 10  # +10 reserves the series-legend row
            all_vals = [v for sd in svals for v in sd.values() if v is not None]
            lo, hi = _auto_range(all_vals)
            explicit_ymin = _num(ch.get("ymin")) if ch.get("ymin") is not None else None
            explicit_ymax = _num(ch.get("ymax")) if ch.get("ymax") is not None else None
            # explicit limits are a stated range; if the data is wider, extend and say so (never clamp)
            if explicit_ymin is not None:
                lo = explicit_ymin
            if explicit_ymax is not None:
                hi = explicit_ymax
            if all_vals:
                dmin, dmax = min(all_vals), max(all_vals)
                if dmin < lo or dmax > hi:
                    lo, hi = min(lo, dmin), max(hi, dmax)
                    rep["range_extended"] = True
            yspan = max(1e-9, hi - lo)
            ybase = y1 - (y1 - y0) * (0.0 - lo) / yspan
            ybase = min(max(ybase, y0), y1)
            rep["scale"] = {"ymin": f2(lo), "ymax": f2(hi), "ybase_px": f2(ybase), "y0_px": f2(y0), "y1_px": f2(y1)}
            # series legend row (colour + name) - fixes missing WT/KO grouping labels
            lx_c = px * MM + 8
            for si, s in enumerate(series):
                name = str(s.get("name") or f"series{si + 1}")
                lines.append(f'  <rect x="{f2(lx_c + si * 34)}" y="{f2(py * MM + 7)}" width="8" height="8" fill="{esc(s.get("color") or OKABE["blue"])}" stroke="#333" stroke-width="0.5"/>\n')
                lines.append(f'  <text x="{f2(lx_c + si * 34 + 11)}" y="{f2(py * MM + 13)}" font-size="7.5" fill="#333" data-series-label="{esc(name)}">{esc(name)}</text>\n')
            lines.append(f'    <line x1="{f2(x0)}" y1="{f2(ybase)}" x2="{f2(x1)}" y2="{f2(ybase)}" stroke="#999" stroke-width="0.8" data-axis="y0"/>\n')
            for si, sd in enumerate(svals):
                s = series[si]
                for k, val in sd.items():
                    if val is None:
                        continue
                    cat_w = (x1 - x0) / max(1, len(cats))
                    kk = cats.index(k) if k in cats else 0
                    cxx = x0 + kk * cat_w + (si + 0.5) * cat_w / n_s
                    yv = y1 - (y1 - y0) * ((val - lo) / yspan)
                    if typ == "bar":
                        bw = cat_w / n_s * 0.7
                        top = min(yv, ybase)
                        hpx = max(0.0, abs(ybase - yv))
                        lines.append(f'    <rect id="m-{C.sha8(cid + str(k) + str(si))}" data-src="{esc(str(s.get("data", {}).get(k)))}" data-value="{f2(val)}" data-series="{esc(s.get("name") or si)}" '
                                     f'x="{f2(cxx - bw / 2)}" y="{f2(top)}" width="{f2(bw)}" height="{f2(hpx)}" fill="{esc(s.get("color") or OKABE["blue"])}" stroke="#333" stroke-width="0.6"/>\n')
                        rep["marks"].append({"src": s.get("data", {}).get(k), "cat": k, "series": s.get("name"),
                                             "value": val, "x": f2(cxx - bw / 2), "y": f2(top), "w": f2(bw), "h": f2(hpx)})
                    else:
                        lines.append(f'    <circle id="m-{C.sha8(cid + str(k) + str(si))}" data-src="{esc(str(s.get("data", {}).get(k)))}" data-value="{f2(val)}" data-series="{esc(s.get("name") or si)}" '
                                     f'cx="{f2(cxx)}" cy="{f2(yv)}" r="2.6" fill="{esc(s.get("color") or OKABE["blue"])}" stroke="#333" stroke-width="0.6"/>\n')
                        rep["marks"].append({"src": s.get("data", {}).get(k), "cat": k, "series": s.get("name"),
                                             "value": val, "cx": f2(cxx), "cy": f2(yv)})
            if ch.get("x_label"):
                lines.append(f'    <text x="{f2((x0 + x1) / 2)}" y="{f2(y1 + 10)}" text-anchor="middle" font-size="8.5" fill="#333" '
                             f'font-family="{esc(font_cjk if C.has_cjk(str(ch["x_label"])) else font_sans)}">{esc(ch["x_label"])}</text>\n')
            if ch.get("y_label"):
                lines.append(f'    <text x="{f2(x0 - 6)}" y="{f2((y0 + y1) / 2)}" text-anchor="middle" font-size="8.5" fill="#333" '
                             f'transform="rotate(-90 {f2(x0 - 6)} {f2((y0 + y1) / 2)})" font-family="{esc(font_cjk if C.has_cjk(str(ch["y_label"])) else font_sans)}">{esc(ch["y_label"])}</text>\n')
            for k, cat in enumerate(cats):
                cat_w = (x1 - x0) / max(1, len(cats))
                lines.append(f'    <text x="{f2(x0 + (k + 0.5) * cat_w)}" y="{f2(y1 + 19)}" text-anchor="middle" font-size="8" fill="#444">{esc(cat)}</text>\n')
        elif typ == "heatmap":
            matrix = ch.get("matrix")
            rows = extras.get("cell_rows", {}).get(str(matrix)) if matrix else None
            if rows:
                n = len(rows)
                ncols = int(ch.get("ncols") or math.ceil(n ** 0.5))
                nrows = math.ceil(n / max(1, ncols))
                vals = [_num(r.get("raw")) for r in rows]
                nums = [v for v in vals if v is not None]
                lo, hi = (min(nums), max(nums)) if nums else (0.0, 1.0)
                stops = ["#F7FBFF", "#9ECAE1", "#2171B5"]
                cw = pw * MM / max(1, ncols)
                chh = ph * MM / max(1, nrows)
                for i, r in enumerate(rows):
                    v = _num(r.get("raw"))
                    t = 0 if v is None or hi == lo else min(1.0, max(0.0, (v - lo) / (hi - lo)))
                    col = stops[int(min(2, t * 2))]
                    src = f"{matrix}!{r['cell']}"
                    lines.append(f'    <rect id="m-{C.sha8(cid + r["cell"])}" data-src="{esc(src)}" data-value="{f2(v) if v is not None else ""}" '
                                 f'x="{f2(px * MM + (i % ncols) * cw)}" y="{f2(py * MM + (i // ncols) * chh)}" width="{f2(cw)}" height="{f2(chh)}" fill="{col}" stroke="#FFF" stroke-width="0.8"/>\n')
                    rep["marks"].append({"src": src, "cell": r["cell"], "value": v})
                rep["scale"] = {"lo": f2(lo), "hi": f2(hi), "colors": stops}
            else:
                lines.append(f'  <text x="{f2(px * MM + 8)}" y="{f2(py * MM + 14)}" font-size="8.5" fill="#B33">matrix {esc(str(matrix))} not resolved</text>\n')
        elif typ == "line":
            series = [s for s in (ch.get("series") or []) if isinstance(s, dict)]
            x0, x1 = px * MM + 8, (px + pw) * MM - 6
            y0, y1 = py * MM + 8 + 10, (py + ph) * MM - 10
            pts_all: List[Tuple[Optional[float], Optional[float]]] = []
            for s in series:
                for xr, yr in zip(s.get("x") or [], s.get("y") or []):
                    xrows = extras.get("cell_rows", {}).get(str(xr)) if isinstance(xr, str) and "!" in str(xr) else None
                    yrows = extras.get("cell_rows", {}).get(str(yr)) if isinstance(yr, str) and "!" in str(yr) else None
                    xv = _num(xrows[0].get("raw")) if xrows else (xr if isinstance(xr, (int, float)) else None)
                    yv = _num(yrows[0].get("raw")) if yrows else (yr if isinstance(yr, (int, float)) else None)
                    pts_all.append((xv, yv))
            xs = [p[0] for p in pts_all if p[0] is not None]
            ys = [p[1] for p in pts_all if p[1] is not None]
            xlo, xhi = _auto_range(xs) if xs else (0.0, 1.0)
            ylo, yhi = _auto_range(ys) if ys else (0.0, 1.0)
            for si, s in enumerate(series):
                pts = []
                for xr, yr in zip(s.get("x") or [], s.get("y") or []):
                    xrows = extras.get("cell_rows", {}).get(str(xr)) if isinstance(xr, str) and "!" in str(xr) else None
                    yrows = extras.get("cell_rows", {}).get(str(yr)) if isinstance(yr, str) and "!" in str(yr) else None
                    xv = _num(xrows[0].get("raw")) if xrows else (xr if isinstance(xr, (int, float)) else None)
                    yv = _num(yrows[0].get("raw")) if yrows else (yr if isinstance(yr, (int, float)) else None)
                    if xv is None or yv is None:
                        continue
                    pts.append((x0 + (xv - xlo) / max(1e-9, xhi - xlo) * (x1 - x0),
                                y1 - (yv - ylo) / max(1e-9, yhi - ylo) * (y1 - y0)))
                d = " ".join(f"{'M' if i == 0 else 'L'} {f2(p[0])} {f2(p[1])}" for i, p in enumerate(pts))
                if pts:
                    lines.append(f'    <path id="m-{C.sha8(cid + "-line" + str(si))}" data-series="{esc(s.get("name") or si)}" d="{d}" fill="none" stroke="{esc(s.get("color") or OKABE["green"])}" stroke-width="1.4"/>\n')
                for i, (xr, yr) in enumerate(zip(s.get("x") or [], s.get("y") or [])):
                    if i < len(pts):
                        lines.append(f'    <circle id="m-{C.sha8(cid + str(yr))}" data-src="{esc(str(yr))}" cx="{f2(pts[i][0])}" cy="{f2(pts[i][1])}" r="2" fill="{esc(s.get("color") or OKABE["green"])}"/>\n')
            rep["scale"] = {"xmin": f2(xlo), "xmax": f2(xhi), "ymin": f2(ylo), "ymax": f2(yhi)}
        lines.append('</g>\n')
        reports.append(rep)
    return {"svg_lines": lines, "reports": reports, "max_y": max_y}

# --------------------------------------------------------------------------- read-back & geometry checks
def parse_svg(path: Path) -> Dict[str, Any]:
    """Independent read-back of the final SVG (stdlib xml)."""
    import xml.etree.ElementTree as ET

    root = ET.parse(str(path)).getroot()
    nodes, edges, texts, comps, legend, charts, chart_marks = [], [], [], [], [], [], {}
    parent_map = {c: p for p in root.iter() for c in p}
    for el in root.iter():
        tag = el.tag.rsplit("}", 1)[-1]
        att = el.attrib
        if tag == "g" and att.get("data-entity"):
            nodes.append({"id": att.get("id"), "entity": att["data-entity"], "kind": att.get("data-kind"),
                          "compartment": att.get("data-compartment"), "src": att.get("data-src"),
                          "shape": [c.tag.rsplit("}", 1)[-1] for c in el][:1]})
            for c in el:
                ct = c.tag.rsplit("}", 1)[-1]
                if ct == "rect":
                    nodes[-1].update({"x": float(c.get("x")), "y": float(c.get("y")),
                                      "w": float(c.get("width")), "h": float(c.get("height"))})
                elif ct == "ellipse":
                    nodes[-1].update({"cx": float(c.get("cx")), "cy": float(c.get("cy")),
                                      "rx": float(c.get("rx")), "ry": float(c.get("ry")),
                                      "x": float(c.get("cx")) - float(c.get("rx")), "y": float(c.get("cy")) - float(c.get("ry")),
                                      "w": 2 * float(c.get("rx")), "h": 2 * float(c.get("ry"))})
                elif ct == "text":
                    nodes[-1]["label"] = (c.text or "").strip()
        elif tag == "path" and att.get("data-relation"):
            edges.append({"id": att.get("id"), "from": att.get("data-from"), "to": att.get("data-to"),
                          "type": att.get("data-type"), "src": att.get("data-src"), "d": att.get("d")})
        elif tag == "text":
            in_node = False
            anc = parent_map.get(el)
            while anc is not None:
                if anc.attrib.get("data-entity") or str(anc.attrib.get("id") or "").startswith("n-"):
                    in_node = True
                    break
                anc = parent_map.get(anc)
            texts.append({"id": att.get("id"), "x": _f(att.get("x")), "y": _f(att.get("y")),
                          "size": _f(att.get("font-size"), 11), "text": (el.text or "").strip(),
                          "italic": att.get("font-style") == "italic", "in_node": in_node})
        elif tag == "g" and att.get("data-compartment") and not att.get("data-entity"):
            comp = {"id": att.get("id"), "zone": att["data-compartment"]}
            for c in el:
                if c.tag.rsplit("}", 1)[-1] == "rect" and "inner" not in str(c.get("id") or ""):
                    comp.update({"x": float(c.get("x")), "y": float(c.get("y")),
                                 "w": float(c.get("width")), "h": float(c.get("height"))})
            comps.append(comp)
        elif tag == "line" and att.get("data-legend-for"):
            legend.append({"type": att["data-legend-for"], "x1": _f(att.get("x1")), "y1": _f(att.get("y1"))})
        elif tag == "g" and att.get("data-chart"):
            cid = att["data-chart"]
            charts.append(cid)
            marks = []
            for c in el.iter():
                ct = c.tag.rsplit("}", 1)[-1]
                ca = c.attrib
                if ct == "rect" and ca.get("data-value") is not None and ca.get("data-series") is not None:
                    marks.append({"src": ca.get("data-src"), "series": ca.get("data-series"),
                                  "value": _f(ca.get("data-value")), "x": _f(ca.get("x")),
                                  "y": _f(ca.get("y")), "w": _f(ca.get("width")), "h": _f(ca.get("height"))})
                elif ct == "circle" and ca.get("data-value") is not None and ca.get("data-series") is not None:
                    marks.append({"src": ca.get("data-src"), "series": ca.get("data-series"),
                                  "value": _f(ca.get("data-value")), "cx": _f(ca.get("cx")), "cy": _f(ca.get("cy"))})
            chart_marks[cid] = marks
    outlined = bool(root.find(".//{*}path") is None) is False and len(texts) == 0 and _defs_have_glyph_paths(path)
    return {"nodes": nodes, "edges": edges, "texts": texts, "compartments": comps,
            "legend": legend, "charts": charts, "chart_marks": chart_marks,
            "text_elements": len(texts), "outlined_glyphs": outlined,
            "canvas": {"width": _f(root.get("width")), "height": _f(root.get("height"))}}


def _f(v: Optional[str], default: float = 0.0) -> float:
    try:
        return float(v)
    except Exception:
        return default


def _defs_have_glyph_paths(path: Path) -> bool:
    import xml.etree.ElementTree as ET

    root = ET.parse(str(path)).getroot()
    for el in root.iter():
        if el.tag.rsplit("}", 1)[-1] == "path":
            d = el.get("d") or ""
            if len(d) > 2000:
                return True
    return False


def text_bbox(t: Dict[str, Any]) -> Dict[str, float]:
    n = max(1, len(t.get("text") or ""))
    w = n * float(t.get("size", 11)) * 0.62
    h = float(t.get("size", 11)) * 1.15
    x, y = float(t.get("x", 0)), float(t.get("y", 0))
    if t.get("anchor") == "middle":
        x0, x1 = x - w / 2, x + w / 2
    else:
        x0, x1 = x, x + w
    return {"x0": x0, "y0": y - h + 2, "x1": x1, "y1": y + 2}


def overlaps(a: Dict[str, float], b: Dict[str, float]) -> bool:
    return a["x0"] < b["x1"] and b["x0"] < a["x1"] and a["y0"] < b["y1"] and b["y0"] < a["y1"]


def geometry_checks(parsed: Dict[str, Any], spec: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Label overlap, compartment containment, edge endpoint fidelity. Returns warnings."""
    warns: List[Dict[str, Any]] = []
    nodes = parsed["nodes"]
    boxes = []
    for n in nodes:
        if "x" in n:
            boxes.append({"id": n.get("id"), "entity": n.get("entity"),
                          "x0": n["x"], "y0": n["y"], "x1": n["x"] + n.get("w", 0), "y1": n["y"] + n.get("h", 0)})
    for t in parsed["texts"]:
        if t.get("in_node"):
            continue  # node labels sit inside their own rect by design
        if (t.get("id") or "").startswith("e-"):
            continue  # P/Ub/?/effect tags ride their own edge; endpoint fidelity is checked separately
        tb = text_bbox(t)
        for b in boxes:
            if overlaps(tb, b):
                warns.append({"code": "TEXT_OVERLAP", "where": f"text {t.get('id') or t.get('text', '')[:20]}",
                              "detail": f"'{t.get('text')[:30]}' overlaps node {b.get('entity')}"})
    # compartment containment
    for n in nodes:
        zone = n.get("compartment")
        if not zone:
            continue
        c = next((c for c in parsed["compartments"] if c["zone"] == zone), None)
        if c and "x" in n:
            cx = n["x"] + n.get("w", 0) / 2
            cy = n["y"] + n.get("h", 0) / 2
            if not (c["x"] - 2 <= cx <= c["x"] + c["w"] + 2 and c["y"] - 2 <= cy <= c["y"] + c["h"] + 2):
                warns.append({"code": "COMPARTMENT_MISPLACED", "where": f"node {n.get('entity')}",
                              "detail": f"node centre ({cx:.0f},{cy:.0f}) outside compartment '{zone}'"})
    # edge endpoints: the last point of every edge path must touch the target node box
    for e in parsed["edges"]:
        d = e.get("d") or ""
        pts = re.findall(r"([-\d.]+) ([-\d.]+)", d)
        if len(pts) < 2:
            warns.append({"code": "EDGE_GEOMETRY", "where": f"edge {e.get('id')}", "detail": "path has fewer than 2 points"})
            continue
        ex, ey = float(pts[-1][0]), float(pts[-1][1])
        tgt = next((b for b in boxes if b["entity"] == e.get("to")), None)
        if tgt:
            dist = max(0.0, tgt["x0"] - ex, ex - tgt["x1"], tgt["y0"] - ey, ey - tgt["y1"])
            if dist > 6.0:
                warns.append({"code": "EDGE_ENDPOINT_OFF", "where": f"edge {e.get('id')} -> {e.get('to')}",
                              "detail": f"endpoint ({ex:.0f},{ey:.0f}) is {dist:.0f}px outside the target box"})
    return warns


# --------------------------------------------------------------------------- export chain
def probe_exporters() -> Dict[str, Any]:
    info: Dict[str, Any] = {}
    try:
        import cairosvg  # noqa: F401

        info["cairosvg"] = "python module present"
    except Exception:
        info["cairosvg"] = None
    for tool in ("rsvg-convert", "inkscape", "pdftoppm", "pdftotext", "pdffonts", "soffice"):
        info[tool] = bool(C.which(tool))
    try:
        import fitz  # noqa: F401

        info["fitz"] = "python module present"
    except Exception:
        info["fitz"] = None
    info["chromium"] = _chromium_bin() is not None
    return info


def _chromium_bin() -> Optional[str]:
    cands = [C.which("chromium"), C.which("chromium-browser"), C.which("google-chrome"),
             "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
             "/usr/bin/chromium", "/snap/bin/chromium"]
    for c in cands:
        if c and Path(c).exists():
            return c
    try:
        import playwright  # noqa: F401
    except Exception:
        return None
    for p in (Path.home() / ".cache/ms-playwright", Path("/root/.cache/ms-playwright"), Path("/ms-playwright")):
        if p.is_dir():
            for d in sorted(p.glob("chromium-*"), reverse=True):
                for cand in d.glob("**/chrome"):
                    return str(cand)
    return None


def _run_tool(cmd: List[str], timeout: float = 60.0, env: Optional[Dict[str, str]] = None) -> Tuple[int, str, str]:
    return C.run(cmd, timeout, env=env)


def export_pdf_png(svg_path: Path, stem: Path, dpi: int = 300, title: str = "") -> Dict[str, Any]:
    """Real vector PDF and >=300 DPI PNG through whatever renderer the container has.
    Every external renderer runs as a subprocess with a hard timeout."""
    pdf_out = stem.with_suffix(".pdf")
    png_out = stem.with_suffix(".png")
    rep: Dict[str, Any] = {"pdf": None, "png": None, "tools": {}, "errors": []}
    for p in (pdf_out, png_out):  # never report a stale file from an earlier run
        try:
            p.unlink()
        except Exception:
            pass

    # --- vector PDF: chromium (real text) > fitz > cairosvg > rsvg > inkscape > soffice
    chrom = _chromium_bin()
    if chrom:
        prof = tempfile.mkdtemp(prefix="pwchrom-")
        env = dict(os.environ)
        env["HOME"] = prof  # keep crashpad / singleton state inside the temp profile dir
        code, _, err = _run_tool([chrom, "--headless=new", "--disable-gpu", "--no-sandbox", "--no-pdf-header-footer",
                                  "--disable-crash-reporter",
                                  f"--user-data-dir={prof}", f"--print-to-pdf={pdf_out}", f"file://{svg_path}"],
                                 timeout=60.0, env=env)
        try:
            shutil.rmtree(prof, ignore_errors=True)
        except Exception:
            pass
        if code == 0 and pdf_out.exists() and pdf_out.stat().st_size > 400:
            rep["pdf"] = str(pdf_out)
            rep["tools"]["pdf"] = f"chromium-headless ({Path(chrom).name})"
        else:
            rep["errors"].append(f"chromium pdf failed rc={code}: {err[:120]}")
            if pdf_out.exists():
                pdf_out.unlink()
    if rep["pdf"] is None:
        try:
            import fitz

            doc = fitz.open(str(svg_path))
            if doc.page_count >= 1:
                doc.save(str(pdf_out))
                doc.close()
                if pdf_out.exists() and pdf_out.stat().st_size > 400:
                    rep["pdf"] = str(pdf_out)
                    rep["tools"]["pdf"] = "pymupdf"
        except Exception as e:
            rep["errors"].append(f"fitz pdf failed: {str(e)[:120]}")
    if rep["pdf"] is None:
        try:
            import cairosvg

            cairosvg.svg2pdf(url=str(svg_path), write_to=str(pdf_out))
            if pdf_out.exists() and pdf_out.stat().st_size > 400:
                rep["pdf"] = str(pdf_out)
                rep["tools"]["pdf"] = "cairosvg"
        except Exception as e:
            rep["errors"].append(f"cairosvg pdf failed: {str(e)[:120]}")
    if rep["pdf"] is None and C.which("rsvg-convert"):
        code, _, err = _run_tool([C.which("rsvg-convert"), "-f", "pdf", "-o", str(pdf_out), str(svg_path)])
        if code == 0 and pdf_out.exists() and pdf_out.stat().st_size > 400:
            rep["pdf"] = str(pdf_out)
            rep["tools"]["pdf"] = "rsvg-convert"
        else:
            rep["errors"].append(f"rsvg-convert pdf failed rc={code}: {err[:120]}")
    if rep["pdf"] is None and C.which("inkscape"):
        code, _, err = _run_tool([C.which("inkscape"), str(svg_path), "--export-type=pdf", f"--export-filename={pdf_out}"])
        if code != 0:
            code, _, err = _run_tool([C.which("inkscape"), "--export-pdf=" + str(pdf_out), str(svg_path)])
        if code == 0 and pdf_out.exists() and pdf_out.stat().st_size > 400:
            rep["pdf"] = str(pdf_out)
            rep["tools"]["pdf"] = "inkscape"
        else:
            rep["errors"].append(f"inkscape pdf failed rc={code}: {err[:120]}")
    if rep["pdf"] is None and C.which("soffice"):
        soffice_bin = C.which("soffice") or "soffice"
        tmp = stem.parent
        prof = tempfile.mkdtemp(prefix="pwlo-")
        env = dict(os.environ)
        env["HOME"] = prof
        code, _, err = _run_tool([soffice_bin, f"-env:UserInstallation=file://{prof}", "--headless", "--convert-to", "pdf",
                                  "--outdir", str(tmp), str(svg_path)], env=env)
        try:
            shutil.rmtree(prof, ignore_errors=True)
        except Exception:
            pass
        made = tmp / (stem.name + ".pdf")
        if code == 0 and made.exists():
            if str(made) != str(pdf_out):
                shutil.move(str(made), str(pdf_out))
            rep["pdf"] = str(pdf_out)
            rep["tools"]["pdf"] = "soffice"
        else:
            rep["errors"].append(f"soffice pdf failed rc={code}: {err[:120]}")

    # --- PNG at >= dpi: prefer rendering the PDF (same pixels as the vector), then direct SVG
    png_dpi = None
    if rep["pdf"] and C.which("pdftoppm"):
        code, _, err = _run_tool([C.which("pdftoppm"), "-r", str(dpi), "-png", "-singlefile", str(pdf_out), str(stem)])
        made = stem.with_name(stem.name + ".png")
        if code == 0 and made.exists():
            if str(made) != str(png_out):
                shutil.move(str(made), str(png_out))
            rep["png"] = str(png_out)
            rep["tools"]["png"] = f"pdftoppm -r {dpi}"
    if rep["png"] is None:
        try:
            import cairosvg

            cairosvg.svg2png(url=str(svg_path), write_to=str(png_out), dpi=dpi)
            if png_out.exists():
                rep["png"] = str(png_out)
                rep["tools"]["png"] = f"cairosvg dpi={dpi}"
        except Exception as e:
            rep["errors"].append(f"cairosvg png failed: {str(e)[:120]}")
    if rep["png"] is None and C.which("rsvg-convert"):
        zoom = f"{dpi / 96:.3f}"
        code, _, err = _run_tool([C.which("rsvg-convert"), "-z", zoom, "-o", str(png_out), str(svg_path)])
        if code == 0 and png_out.exists():
            rep["png"] = str(png_out)
            rep["tools"]["png"] = f"rsvg-convert zoom={zoom}"
        else:
            rep["errors"].append(f"rsvg-convert png failed rc={code}: {err[:120]}")
    if rep["png"] is None and C.which("inkscape"):
        code, _, err = _run_tool([C.which("inkscape"), str(svg_path), f"--export-dpi={dpi}", "--export-type=png", f"--export-filename={png_out}"])
        if code == 0 and png_out.exists():
            rep["png"] = str(png_out)
            rep["tools"]["png"] = f"inkscape dpi={dpi}"
        else:
            rep["errors"].append(f"inkscape png failed rc={code}: {err[:120]}")
    if rep["png"] is None and chrom:
        prof = tempfile.mkdtemp(prefix="pwchrom-")
        env = dict(os.environ)
        env["HOME"] = prof
        try:
            w = int(svg_width_mm(svg_path) * MM * dpi / 96)
            h = int(svg_height_mm(svg_path) * MM * dpi / 96)
            _run_tool([chrom, "--headless=new", "--disable-gpu", "--no-sandbox", "--disable-crash-reporter",
                       f"--user-data-dir={prof}", f"--window-size={w},{h}", "--force-device-scale-factor=1",
                       f"--screenshot={png_out}", f"file://{svg_path}"], env=env)
            if png_out.exists():
                rep["png"] = str(png_out)
                rep["tools"]["png"] = "chromium screenshot"
        except Exception as e:
            rep["errors"].append(f"chromium png failed: {str(e)[:120]}")
        try:
            shutil.rmtree(prof, ignore_errors=True)
        except Exception:
            pass
    if rep["png"] is None:
        try:
            _pil_rasterize(svg_path, png_out, dpi)
            if png_out.exists():
                rep["png"] = str(png_out)
                rep["tools"]["png"] = f"PIL rasterizer fallback dpi={dpi}"
        except Exception as e:
            rep["errors"].append(f"PIL fallback failed: {str(e)[:120]}")
    if rep["png"]:
        _set_png_dpi(Path(rep["png"]), dpi)
        png_dpi = png_dpi_or(Path(rep["png"]), dpi)
        rep["png_dpi"] = png_dpi
    rep["errors"] = rep["errors"][:6]
    return rep


def _find_font_file() -> Optional[str]:
    cands = ["/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
             "/usr/share/fonts/dejavu/DejaVuSans.ttf",
             "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
             "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
             "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
             "/System/Library/Fonts/PingFang.ttc",
             "/System/Library/Fonts/STHeiti Medium.ttc",
             "/System/Library/Fonts/Supplemental/Arial Unicode.ttf",
             "/System/Library/Fonts/Helvetica.ttc",
             "/System/Library/Fonts/Supplemental/Arial.ttf",
             "/Library/Fonts/Arial.ttf"]
    for c in cands:
        if Path(c).is_file():
            return c
    if C.which("fc-match"):
        code, out, _ = C.run(["fc-match", "-f", "%{file}", "sans-serif"], timeout=20)
        if code == 0 and out.strip() and Path(out.strip()).is_file():
            return out.strip()
    return None


def _pil_rasterize(svg_path: Path, png_out: Path, dpi: int = 300) -> None:
    """Last-resort PNG renderer for the skill's own SVG subset (rect/ellipse/line/
    polyline-paths/circle/text, dash patterns). Uses PIL if present."""
    import xml.etree.ElementTree as ET

    try:
        from PIL import Image, ImageDraw, ImageFont
    except Exception as e:
        raise RuntimeError(f"PIL unavailable: {e}") from e
    root = ET.parse(str(svg_path)).getroot()
    w_px = float(root.get("width") or 700)
    h_px = float(root.get("height") or 500)
    scale = dpi / 96.0
    W, H = int(w_px * scale), int(h_px * scale)
    img = Image.new("RGB", (W, H), "#FFFFFF")
    draw = ImageDraw.Draw(img)
    font_file = _find_font_file()
    fonts: Dict[int, Any] = {}

    def F(size: float) -> Any:
        if not font_file:
            return ImageFont.load_default()
        key = int(size * scale)
        if key not in fonts:
            fonts[key] = ImageFont.truetype(font_file, key)
        return fonts[key]

    def col(c: Optional[str], default: str = "#000000") -> str:
        return c or default

    def dash_gaps(el_attrs: Dict[str, str], width: float) -> Optional[Tuple[int, int]]:
        m = re.match(r"([\d.]+)[,\s]+([\d.]+)", el_attrs.get("stroke-dasharray", ""))
        if m:
            return int(float(m.group(1)) * scale), int(float(m.group(2)) * scale)
        return None

    def draw_dashed(dr: Any, pts: List[Tuple[float, float]], fillc: str, width: float, gaps: Tuple[int, int]) -> None:
        on, off = gaps
        dists = []
        total = 0.0
        for i in range(1, len(pts)):
            d = math.hypot(pts[i][0] - pts[i - 1][0], pts[i][1] - pts[i - 1][1])
            dists.append(d)
            total += d
        t = 0.0
        idx = 0
        pen_on = True
        seg = 0.0
        while t < total and idx < len(dists):
            step = dists[idx]
            while t < total and seg < step:
                if pen_on:
                    frac = min(on, step - seg) / step if step else 0
                    a, b = pts[idx], pts[idx + 1]
                    seg_start = seg / step if step else 0
                    seg_end = min(1.0, (seg + min(on, step - seg)) / step) if step else 1
                    dr.line([(a[0] + (b[0] - a[0]) * seg_start, a[1] + (b[1] - a[1]) * seg_start),
                             (a[0] + (b[0] - a[0]) * seg_end, a[1] + (b[1] - a[1]) * seg_end)],
                            fill=fillc, width=max(1, int(width)))
                    seg += on
                else:
                    seg += off
                if seg >= step:
                    t += step
                    idx += 1
                    seg = 0
                    break
                pen_on = not pen_on
            pen_on = not pen_on

    def parse_path(d: str) -> Tuple[List[Tuple[float, float]], bool]:
        pts: List[Tuple[float, float]] = []
        closed = False
        cur = (0.0, 0.0)
        for tok in re.findall(r"[MLZmlz]|[-+\d.eE]+", d or ""):
            if tok in ("M", "m"):
                pass
            elif tok in ("L", "l"):
                pass
            elif tok in ("Z", "z"):
                closed = True
            else:
                v = float(tok)
                if len(pts) == 0:
                    cur = (v * scale, v * scale)
                    pts.append(cur)
                else:
                    cur = (v * scale, v * scale)
                    pts.append(cur)
        # rebuild pairs
        nums = [float(t) for t in re.findall(r"[-+\d.eE]+", d or "")]
        pairs = [(nums[i] * scale, nums[i + 1] * scale) for i in range(0, len(nums) - 1, 2)]
        if pairs and d and (d.strip().endswith("Z") or d.strip().endswith("z")):
            closed = True
        return pairs, closed

    for el in root.iter():
        tag = el.tag.rsplit("}", 1)[-1]
        a = el.attrib
        try:
            if tag == "rect":
                x, y = float(a["x"]) * scale, float(a["y"]) * scale
                w, h = float(a["width"]) * scale, float(a["height"]) * scale
                fill = a.get("fill", "none")
                outline = a.get("stroke")
                wid = int(float(a.get("stroke-width", 1)) * scale) if a.get("stroke") else 1
                box = [x, y, x + w, y + h]
                if fill and fill != "none":
                    fill_color = col(fill)
                    if "opacity" in a:
                        fill_color = _with_opacity(fill_color, float(a["opacity"]))
                    draw.rectangle(box, fill=fill_color, outline=outline or fill_color if outline else None,
                                   width=wid if outline else 0)
                if outline:
                    gaps = dash_gaps(a, wid)
                    if gaps:
                        pts = [(x, y), (x + w, y), (x + w, y + h), (x, y + h), (x, y)]
                        draw_dashed(draw, pts, col(outline), wid, gaps)
                    else:
                        draw.rectangle(box, outline=col(outline), width=wid)
            elif tag == "ellipse":
                cx, cy = float(a["cx"]) * scale, float(a["cy"]) * scale
                rx, ry = float(a["rx"]) * scale, float(a["ry"]) * scale
                fill = a.get("fill", "none")
                outline = a.get("stroke")
                wid = int(float(a.get("stroke-width", 1)) * scale) if a.get("stroke") else 1
                if fill and fill != "none":
                    draw.ellipse([cx - rx, cy - ry, cx + rx, cy + ry], fill=col(fill), outline=col(outline) if outline else None,
                                 width=wid if outline else 0)
                elif outline:
                    draw.ellipse([cx - rx, cy - ry, cx + rx, cy + ry], outline=col(outline), width=wid)
            elif tag == "circle":
                cx, cy = float(a["cx"]) * scale, float(a["cy"]) * scale
                r = float(a["r"]) * scale
                fill = a.get("fill", "none")
                outline = a.get("stroke")
                wid = int(float(a.get("stroke-width", 1)) * scale) if a.get("stroke") else 1
                if fill and fill != "none":
                    draw.ellipse([cx - r, cy - r, cx + r, cy + r], fill=col(fill), outline=col(outline) if outline else None,
                                 width=wid if outline else 0)
                elif outline:
                    draw.ellipse([cx - r, cy - r, cx + r, cy + r], outline=col(outline), width=wid)
            elif tag == "line":
                x1, y1 = float(a["x1"]) * scale, float(a["y1"]) * scale
                x2, y2 = float(a["x2"]) * scale, float(a["y2"]) * scale
                wid = int(float(a.get("stroke-width", 1)) * scale)
                gaps = dash_gaps(a, wid)
                if gaps:
                    draw_dashed(draw, [(x1, y1), (x2, y2)], col(a.get("stroke")), wid, gaps)
                else:
                    draw.line([(x1, y1), (x2, y2)], fill=col(a.get("stroke")), width=max(1, wid))
            elif tag == "path":
                pairs, closed = parse_path(a.get("d", ""))
                if len(pairs) >= 2:
                    fill = a.get("fill", "none")
                    stroke = a.get("stroke")
                    wid = int(float(a.get("stroke-width", 1)) * scale) if a.get("stroke") else 1
                    if closed and fill != "none":
                        draw.polygon(pairs, fill=col(fill), outline=col(stroke) if stroke else None)
                    elif stroke:
                        gaps = dash_gaps(a, wid)
                        if gaps:
                            draw_dashed(draw, pairs, col(stroke), wid, gaps)
                        else:
                            draw.line(pairs, fill=col(stroke), width=max(1, wid), joint="curve")
            elif tag == "text":
                x, y = float(a.get("x", 0)) * scale, float(a.get("y", 0)) * scale
                size = float(a.get("font-size", 10)) * scale
                anchor = a.get("text-anchor", "start")
                txt = el.text or ""
                if not txt.strip():
                    continue
                font = F(size)
                try:
                    w, h = draw.textbbox((0, 0), txt, font=font)[2:]
                except Exception:
                    w = len(txt) * size * 0.6
                    h = size
                if anchor == "middle":
                    x -= w / 2
                draw.text((x, y - h * 0.8), txt, fill=col(a.get("fill"), "#111111"), font=font)
        except Exception:
            continue
    img.save(str(png_out), "PNG", dpi=(dpi, dpi))
    _set_png_dpi(png_out, dpi)


def _with_opacity(hex_color: str, opacity: float) -> str:
    """Blend a #rrggbb colour towards white by 1-opacity."""
    try:
        r = int(hex_color[1:3], 16)
        g = int(hex_color[3:5], 16)
        b = int(hex_color[5:7], 16)
        r = int(round(r * opacity + 255 * (1 - opacity)))
        g = int(round(g * opacity + 255 * (1 - opacity)))
        b = int(round(b * opacity + 255 * (1 - opacity)))
        return f"#{r:02x}{g:02x}{b:02x}"
    except Exception:
        return hex_color


def _set_png_dpi(path: Path, dpi: int) -> None:
    """Inject a pHYs chunk when the exporter wrote none (pure stdlib)."""
    try:
        data = path.read_bytes()
        if data[:8] != b"\x89PNG\r\n\x1a\n" or b"pHYs" in data:
            return
        ppm = int(round(dpi / 0.0254))
        import struct
        import zlib

        chunk = (b"pHYs" + struct.pack(">IIB", ppm, ppm, 1))
        chunk = struct.pack(">I", len(chunk) - 4) + chunk + struct.pack(">I", zlib.crc32(chunk) & 0xFFFFFFFF)
        path.write_bytes(data[:8] + chunk + data[8:])
    except Exception:
        pass


def svg_width_mm(path: Path) -> float:
    try:
        import xml.etree.ElementTree as ET

        root = ET.parse(str(path)).getroot()
        return float(root.get("data-width-mm") or 180)
    except Exception:
        return 180.0


def svg_height_mm(path: Path) -> float:
    try:
        import xml.etree.ElementTree as ET

        root = ET.parse(str(path)).getroot()
        return float(root.get("data-height-mm") or 130)
    except Exception:
        return 130.0


def png_dpi_or(path: Path, expected: int) -> Optional[int]:
    """Read pHYs chunk (pure stdlib) or PIL; returns dots per inch."""
    try:
        data = path.read_bytes()
        if data[:8] != b"\x89PNG\r\n\x1a\n":
            return None
        pos = 8
        while pos + 8 <= len(data):
            ln = int.from_bytes(data[pos:pos + 4], "big")
            typ = data[pos + 4:pos + 8].decode("latin1")
            if typ == "pHYs":
                px = int.from_bytes(data[pos + 8:pos + 12], "big")
                unit = data[pos + 12]
                if px <= 0:
                    return None
                if unit == 1:
                    return round(px / 39.37)
                # unit 0 = "aspect ratio only", but poppler/PDL writers that emit it mean px per metre
                if unit == 0 and px > 1000:
                    return round(px / 39.37)
                return None
            pos += 12 + ln
        return None
    except Exception:
        try:
            from PIL import Image

            return Image.open(path).info.get("dpi", (None,))[0]
        except Exception:
            return None


def pdf_fonts(path: Path) -> Dict[str, Any]:
    b = C.which("pdffonts")
    if not b:
        return {"checked": False}
    code, out, _ = _run_tool([b, str(path)], timeout=30)
    if code != 0:
        return {"checked": False, "error": (out or "")[:120]}
    lines = [l.split() for l in out.splitlines()[2:] if l.strip()]
    fonts = [{"name": l[0], "type": l[1], "emb": l[3] == "yes"} for l in lines if len(l) >= 4]
    return {"checked": True, "fonts": fonts, "all_embedded": all(f["emb"] for f in fonts) if fonts else None}


def pdf_has_text(path: Path) -> bool:
    b = C.which("pdftotext")
    if not b:
        return False
    code, out, _ = _run_tool([b, str(path), "-"], timeout=30)
    return code == 0 and len((out or "").strip()) > 8


# --------------------------------------------------------------------------- in-place edits
def _el_path(el: Any) -> str:
    import xml.etree.ElementTree as ET

    path = []
    p = el
    while p is not None:
        path.append(p.tag.rsplit("}", 1)[-1])
        p = ET.ElementTree(p).getroot() if False else None
    return "/".join(path)


def element_signatures(path: Path) -> Dict[str, str]:
    """Deterministic topology signature: for every element a hash of
    (tag, parent chain, geometry/visible attrs, text content)."""
    import hashlib
    import xml.etree.ElementTree as ET

    root = ET.parse(str(path)).getroot()
    sig: Dict[str, str] = {}
    ATTRS = {"x", "y", "cx", "cy", "r", "rx", "ry", "d", "points", "width", "height",
             "transform", "display", "visibility", "opacity"}

    def walk(el: Any, chain: str, idx: int) -> None:
        tag = el.tag.rsplit("}", 1)[-1]
        path = f"{chain}/{tag}[{idx}]"
        parts = [path, el.text or ""]
        for k in sorted(el.attrib):
            if k in ATTRS:
                parts.append(f"{k}={el.attrib[k]}")
        sig[path] = hashlib.sha256("\u0000".join(parts).encode("utf-8")).hexdigest()[:16]
        for i, c in enumerate(el):
            walk(c, path, i)

    for i, c in enumerate(root):
        walk(c, f"/{root.tag.rsplit('}', 1)[-1]}", i)
    return sig


def apply_inplace(svg_path: Path, ops: List[Dict[str, Any]], out_path: Path, instructions: str = "") -> Dict[str, Any]:
    """Apply relabel / recolor / font / style / delete / set_attr ops to a supplied SVG
    (also SVG files without ids). Proves that nothing outside the requested edits changed
    via before/after topology signatures. Returns change records + geometry_preserved."""
    import hashlib
    import xml.etree.ElementTree as ET

    before_sig = element_signatures(svg_path)
    ET.register_namespace("", "http://www.w3.org/2000/svg")
    tree = ET.parse(str(svg_path))
    root = tree.getroot()
    records: List[Dict[str, Any]] = []
    touched: List[str] = []

    def match(el: Any, sel: Dict[str, Any]) -> bool:
        tag = el.tag.rsplit("}", 1)[-1]
        if sel.get("tag") and sel["tag"] != tag:
            return False
        if sel.get("id") and el.get("id") != sel["id"]:
            return False
        if sel.get("text") is not None:
            want = str(sel["text"])
            actual = (el.text or "").strip()
            mode = str(sel.get("text_match") or "exact")
            if mode == "contains":
                if want not in (el.text or ""):
                    return False
            elif actual != want.strip():
                return False
        if sel.get("stroke") is not None and el.get("stroke") != str(sel["stroke"]):
            return False
        if sel.get("fill") is not None and el.get("fill") != str(sel["fill"]):
            return False
        if sel.get("font_size") is not None and el.get("font-size") != str(sel["font_size"]):
            return False
        for k, v in (sel.get("attrs") or {}).items():
            if el.get(k) != v:
                return False
        return True

    allowed_sel_keys = {"tag", "id", "text", "text_match", "stroke", "fill", "font_size", "attrs"}

    for op in ops:
        name = str(op.get("op") or "")
        sel = op.get("selector") if isinstance(op.get("selector"), dict) else {"tag": op.get("selector") or op.get("tag")}
        unknown = set(sel.keys()) - allowed_sel_keys
        if unknown:
            records.append({"op": name, "selector": sel, "before": None, "after": None,
                            "detail": f"unknown selector keys {sorted(unknown)} ignored; allowed: {sorted(allowed_sel_keys)}"})
        n_hit = 0
        for el in root.iter():
            if not match(el, sel):
                continue
            n_hit += 1
            before = {k: v for k, v in el.attrib.items() if k in ("fill", "stroke", "stroke-width", "font-family", "font-size", "d", "x", "y", "width", "height", "transform")}
            if name == "relabel":
                el.text = str(op.get("text") or "")
            elif name == "recolor":
                if op.get("fill"):
                    el.set("fill", str(op["fill"]))
                if op.get("stroke"):
                    el.set("stroke", str(op["stroke"]))
            elif name == "font":
                if op.get("family"):
                    el.set("font-family", str(op["family"]))
                if op.get("size"):
                    el.set("font-size", str(op["size"]))
                if op.get("italic") is not None:
                    el.set("font-style", "italic" if op["italic"] else "normal")
            elif name == "style":
                for k, v in (op.get("props") or {}).items():
                    el.set(k, str(v))
            elif name == "set_attr":
                for k, v in (op.get("attrs") or {}).items():
                    el.set(k, str(v))
            elif name == "delete":
                parent = root
                for p in root.iter():
                    if el in list(p):
                        parent = p
                        break
                parent.remove(el)
            else:
                continue
            after = {k: v for k, v in el.attrib.items() if k in before}
            records.append({"op": name, "selector": sel, "before": before, "after": after,
                            "tag": el.tag.rsplit("}", 1)[-1], "id": el.get("id"),
                            "allowed_change": name in ("relabel", "recolor", "font", "style", "set_attr", "delete")})
            touched.append(el)
        if n_hit == 0:
            records.append({"op": name, "selector": sel, "before": None, "after": None,
                            "detail": "selector matched nothing - no element was changed"})
    out_path.write_text(ET.tostring(root, encoding="unicode"), encoding="utf-8")
    after_sig = element_signatures(out_path)
    # ids/attrs we ourselves changed count as touched: compare only paths with identical signature content
    changed_paths = [p for p in before_sig if p not in after_sig or before_sig[p] != after_sig[p]]
    untouched_changed = [p for p in changed_paths if not any(p == _find_path(t, root) for t in touched)]
    geometry_preserved = not untouched_changed
    return {"mode": "inplace", "instructions": instructions, "ops_applied": len(records),
            "change_records": records, "geometry_preserved": geometry_preserved,
            "untouched_paths_changed": untouched_changed[:10],
            "signature": {"before_elements": len(before_sig), "after_elements": len(after_sig),
                          "sha256_before": hashlib.sha256(svg_path.read_bytes()).hexdigest()[:16],
                          "sha256_after": hashlib.sha256(out_path.read_bytes()).hexdigest()[:16]}}


def _find_path(el: Any, root: Any) -> Optional[str]:
    # path reconstruction for touched elements (best effort, matches element_signatures' walk order)
    import xml.etree.ElementTree as ET

    def walk(node: Any, chain: str, idx: int):
        tag = node.tag.rsplit("}", 1)[-1]
        path = f"{chain}/{tag}[{idx}]"
        if node is el:
            return path
        for i, c in enumerate(node):
            r = walk(c, path, i)
            if r:
                return r
        return None

    for i, c in enumerate(root):
        r = walk(c, f"/{root.tag.rsplit('}', 1)[-1]}", i)
        if r:
            return r
    return None


def build_edit_diff(before_nodes: Dict[str, Any], after_nodes: Dict[str, Any], before_edges: Dict[str, Any],
                    after_edges: Dict[str, Any]) -> Dict[str, Any]:
    """Node/edge-level before/after diff for rebuild mode."""
    bn = set(before_nodes)
    an = set(after_nodes)
    be = set(before_edges)
    ae = set(after_edges)
    return {"nodes": {"added": sorted(an - bn), "removed": sorted(bn - an),
                      "changed": sorted(n for n in (bn & an) if before_nodes[n] != after_nodes[n])},
            "edges": {"added": sorted(ae - be), "removed": sorted(be - ae),
                      "changed": sorted(e for e in (be & ae) if before_edges[e] != after_edges[e])}}
