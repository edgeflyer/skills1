#!/usr/bin/env python3
"""Pathway diagram engine: SBGN-style glyphs, zero-overlap compartment layout,
obstacle-avoiding edge routing, deterministic editable SVG, independent read-back
geometry checks, vector PDF + >=300 DPI PNG export chain (every external process
under a hard timeout), and source-preserving in-place edits of supplied SVGs
with a structural topology-invariance signature.

Pure standard library for SVG generation; export tools are probed at runtime.
"""
from __future__ import annotations

from collections import Counter
import hashlib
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

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).resolve().parent))
import common as C  # noqa: E402

sys.setrecursionlimit(4000)

MM = 96.0 / 25.4  # px per mm

# Okabe-Ito colourblind-safe palette (+ greys)
OKABE = {
    "blue": "#0072B2", "orange": "#E69F00", "green": "#009E73", "red": "#D55E00",
    "purple": "#CC79A7", "yellow": "#F0E442", "cyan": "#56B4E9", "vermillion": "#D55E00",
    "crimson": "#B83227", "slate": "#1F2D3D", "muted": "#5B6770",
    "black": "#000000", "grey": "#999999", "lightgrey": "#D3D3D3",
}
COMPARTMENT_FILL = {
    "extracellular": "#F2F7FB", "membrane": "#FCF4E6", "cytoplasm": "#F7FAF7",
    "organelle": "#F5F1FA", "nucleus": "#EDF2F9", "default": "#FBFBFB",
}
COMPARTMENT_STROKE = {
    "extracellular": "#B0C9DC", "membrane": "#C28D4B", "cytoplasm": "#B8C7BC",
    "organelle": "#B3A1C9", "nucleus": "#6B84A6", "default": "#9AA7B5",
}
ZONE_ORDER = ["extracellular", "membrane", "cytoplasm", "organelle", "nucleus"]

NODE_KINDS = ("protein", "gene", "rna", "complex", "compound", "cell", "receptor", "ligand",
              "kinase", "phosphatase", "transcription_factor", "unspecified")

# Kind-specific default visual styling (soft, grayscale-safe, overridable by spec)
NODE_KIND_STYLE = {
    "ligand":               {"fill": "#EBF5FB", "stroke": "#0072B2"},
    "receptor":             {"fill": "#EBF7F4", "stroke": "#00876C"},
    "kinase":               {"fill": "#EFF4FA", "stroke": "#2B5B84"},
    "phosphatase":          {"fill": "#EFF4FA", "stroke": "#2B5B84"},
    "transcription_factor": {"fill": "#F4F0FA", "stroke": "#6B4C9A"},
    "protein":              {"fill": "#FFFFFF", "stroke": "#3F5468"},
    "gene":                 {"fill": "#FFFFFF", "stroke": "#2C3E50"},
    "rna":                  {"fill": "#FFFDF5", "stroke": "#8A6D1B"},
    "complex":              {"fill": "#F5F9FC", "stroke": "#2B4C6F"},
    "compound":             {"fill": "#FBF8F3", "stroke": "#6E5A44"},
    "cell":                 {"fill": "#EFF8F3", "stroke": "#2E7D62"},
    "unspecified":          {"fill": "#FAFAFA", "stroke": "#666666"},
}

# Each edge type -> glyph, line style, concise full legend label (never truncated)
EDGE_TYPES = {
    "activate":        {"glyph": "filled arrow",  "line": "solid",  "meaning": "Activation / stimulation"},
    "inhibit":         {"glyph": "flat T-bar",    "line": "solid",  "meaning": "Inhibition / repression"},
    "phosphorylate":   {"glyph": "circle P",      "line": "solid",  "meaning": "Phosphorylation (P)"},
    "dephosphorylate": {"glyph": "circle -P",     "line": "solid",  "meaning": "Dephosphorylation"},
    "ubiquitinate":    {"glyph": "circle Ub",     "line": "solid",  "meaning": "Ubiquitination (Ub)"},
    "bind":            {"glyph": "plain line",    "line": "solid",  "meaning": "Binding / complex"},
    "translocate":     {"glyph": "dashed arrow",  "line": "dashed", "meaning": "Translocation / transport"},
    "recruit":         {"glyph": "open arrow",    "line": "solid",  "meaning": "Recruitment"},
    "catalyze":        {"glyph": "open circle",   "line": "solid",  "meaning": "Catalysis / processing"},
    "express":         {"glyph": "open circle",   "line": "solid",  "meaning": "Expression / transcription"},
    "putative":        {"glyph": "dashed ?",      "line": "dashed", "meaning": "Putative / uncertain (?)"},
}
MODIFIED_BADGES = {
    "phosphorylated": ("P", "filled circle"),
    "ubiquitinated":  ("Ub", "filled circle"),
    "acetylated":     ("Ac", "filled circle"),
    "methylated":     ("Me", "filled circle"),
}

# Species gene case conventions (unknown species keeps source spelling intact)
GENE_CASE = {
    "human": "upper", "homo sapiens": "upper",
    "mouse": "first", "mus musculus": "first",
    "rat": "first", "rattus norvegicus": "first",
    "zebrafish": "lower", "danio rerio": "lower",
    "xenopus": "first", "fly": "first", "drosophila": "first",
    "yeast": "upper", "saccharomyces": "upper", "saccharomyces cerevisiae": "upper",
    "s. cerevisiae": "upper", "budding yeast": "upper",
    "fission yeast": "lower", "schizosaccharomyces": "lower", "schizosaccharomyces pombe": "lower",
}


class SpecError(Exception):
    def __init__(self, code: str, path: str, hint: str):
        self.code, self.path, self.hint = code, path, hint
        super().__init__(f"{code} at {path}: {hint}")


def f2(x: float) -> float:
    return round(float(x), 2)


def fnum_str(x: float) -> str:
    """Full-precision clean float representation (preserves 0.003, 1000.0, -0.8, 1e-05)."""
    v = float(x)
    if v == 0.0:
        return "0.0"
    r = round(v, 12)
    return str(r)


def _fmt_tick(v: float) -> str:
    """Concise human-readable axis/bar number without turning small decimals into 0.0."""
    if abs(v) < 1e-12:
        return "0"
    av = abs(v)
    if av >= 10000 or (av > 0 and av < 1e-3):
        return f"{v:.2g}"
    if abs(v - round(v)) < 1e-9:
        return str(int(round(v)))
    s = f"{v:.4f}".rstrip("0").rstrip(".")
    return s


def effective_edge_type(e: Dict[str, Any]) -> str:
    """Unified effective edge type: putative/unknown certainty always maps to 'putative'."""
    typ = str(e.get("type") or "activate")
    certain = str(e.get("certainty") or "confirmed").strip().lower()
    if certain in ("putative", "unknown"):
        return "putative"
    return typ


def edge_id(e: Dict[str, Any]) -> str:
    """Unified deterministic edge identifier across SVG, element_map, and verification."""
    return str(e.get("id") or f"{e.get('from')}->{e.get('to')}")


def _parse_hex_rgb(h: str) -> Optional[Tuple[int, int, int]]:
    s = (h or "").strip().lstrip("#")
    if len(s) == 3:
        s = "".join(ch * 2 for ch in s)
    if len(s) != 6:
        return None
    try:
        return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)
    except ValueError:
        return None


def _interp_hex(stops: List[str], t: float) -> str:
    """Linearly interpolate RGB hex across `stops` for t in [0, 1], matching <linearGradient>."""
    if not stops:
        return "#FFFFFF"
    if len(stops) == 1:
        return stops[0]
    t = max(0.0, min(1.0, float(t)))
    pos = t * (len(stops) - 1)
    i0 = min(len(stops) - 2, max(0, int(math.floor(pos))))
    frac = pos - i0
    c0 = _parse_hex_rgb(stops[i0])
    c1 = _parse_hex_rgb(stops[i0 + 1])
    if c0 is None or c1 is None:
        return stops[min(len(stops) - 1, int(round(pos)))]
    r = int(round(c0[0] + (c1[0] - c0[0]) * frac))
    g = int(round(c0[1] + (c1[1] - c0[1]) * frac))
    b = int(round(c0[2] + (c1[2] - c0[2]) * frac))
    return f"#{r:02X}{g:02X}{b:02X}"


def gene_label(raw: str, species: Optional[str]) -> Tuple[str, List[str]]:
    """Return (display label, notes) applying species case conventions to genes."""
    notes: List[str] = []
    name = (raw or "").strip()
    if not name or not species:
        return name, notes
    sp = species.strip().lower()
    rule = GENE_CASE.get(sp) or GENE_CASE.get(sp.split()[0])
    if rule is None:
        notes.append(f"gene '{name}' kept as written (species '{species}' has no built-in case override); drawn italic")
        return name, notes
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


def _is_wide_char(ch: str) -> bool:
    o = ord(ch)
    return (0x2E80 <= o <= 0x9FFF) or (0xF900 <= o <= 0xFAFF) or (0xFF00 <= o <= 0xFFEF) or (0x3000 <= o <= 0x303F)


def _text_width_px(text: str, font_size: float = 11.0) -> float:
    """Accurate character-class width estimate (handles CJK full-width & Latin)."""
    w = 0.0
    for ch in str(text or ""):
        if _is_wide_char(ch):
            w += 1.04 * font_size
        elif ch in "WM@#%&":
            w += 0.82 * font_size
        elif ch.isupper():
            w += 0.67 * font_size
        elif ch in "il1I.,:;!'|` ":
            w += 0.34 * font_size
        else:
            w += 0.56 * font_size
    return max(font_size * 0.6, w)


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
        return f2(cx), f2(cy + hh)
    t = min((hw / abs(dx)) if abs(dx) > 1e-9 else 1e9, (hh / abs(dy)) if abs(dy) > 1e-9 else 1e9)
    return f2(cx + dx * t), f2(cy + dy * t)


def _side_port(box: Dict[str, float], side: str, offset: float = 0.0) -> Tuple[float, float]:
    cx, cy, hw, hh = box["cx"], box["cy"], box["hw"], box["hh"]
    if side == "top":
        ox = max(-hw * 0.7, min(hw * 0.7, offset))
        return f2(cx + ox), f2(cy - hh)
    if side == "bottom":
        ox = max(-hw * 0.7, min(hw * 0.7, offset))
        return f2(cx + ox), f2(cy + hh)
    if side == "left":
        oy = max(-hh * 0.65, min(hh * 0.65, offset))
        return f2(cx - hw), f2(cy + oy)
    oy = max(-hh * 0.65, min(hh * 0.65, offset))
    return f2(cx + hw), f2(cy + oy)


def arrow_points(tip: Tuple[float, float], angle: float, size: float = 8.5) -> str:
    """Filled triangle with its point at `tip`, pointing along `angle` (radians)."""
    back = (tip[0] - size * math.cos(angle), tip[1] - size * math.sin(angle))
    perp = (size * 0.42 * math.sin(angle), -size * 0.42 * math.cos(angle))
    p1 = (f2(back[0] + perp[0]), f2(back[1] + perp[1]))
    p2 = (f2(back[0] - perp[0]), f2(back[1] - perp[1]))
    return f"M {f2(tip[0])} {f2(tip[1])} L {p1[0]} {p1[1]} L {p2[0]} {p2[1]} Z"


def tbar_points(port: Tuple[float, float], angle: float, half: float = 7.5) -> str:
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


def _seg_intersects_aabb(p1: Tuple[float, float], p2: Tuple[float, float],
                         x0: float, y0: float, x1: float, y1: float) -> bool:
    """Exact Liang-Barsky segment vs axis-aligned bounding box intersection."""
    dx = p2[0] - p1[0]
    dy = p2[1] - p1[1]
    t0, t1 = 0.0, 1.0
    for p, q in ((-dx, p1[0] - x0), (dx, x1 - p1[0]), (-dy, p1[1] - y0), (dy, y1 - p1[1])):
        if abs(p) < 1e-9:
            if q < 0:
                return False
        else:
            r = q / p
            if p < 0:
                if r > t1:
                    return False
                if r > t0:
                    t0 = r
            else:
                if r < t0:
                    return False
                if r < t1:
                    t1 = r
    return t0 <= t1


def _polyline_hits_boxes(pts: List[Tuple[float, float]], boxes: List[Dict[str, float]], pad: float = 3.0) -> int:
    hits = 0
    for b in boxes:
        bx0, by0, bx1, by1 = b["x0"] - pad, b["y0"] - pad, b["x1"] + pad, b["y1"] + pad
        for i in range(len(pts) - 1):
            if _seg_intersects_aabb(pts[i], pts[i + 1], bx0, by0, bx1, by1):
                hits += 1
                break
    return hits


def _rounded_polyline_d(pts: List[Tuple[float, float]], radius: float = 8.0) -> str:
    """Convert a polyline into an SVG path string with smooth Q rounded corners."""
    if not pts:
        return ""
    # collapse duplicate consecutive points
    clean: List[Tuple[float, float]] = [pts[0]]
    for p in pts[1:]:
        if math.hypot(p[0] - clean[-1][0], p[1] - clean[-1][1]) > 0.5:
            clean.append(p)
    if len(clean) == 1:
        return f"M {f2(clean[0][0])} {f2(clean[0][1])}"
    if len(clean) == 2:
        return f"M {f2(clean[0][0])} {f2(clean[0][1])} L {f2(clean[1][0])} {f2(clean[1][1])}"
    parts = [f"M {f2(clean[0][0])} {f2(clean[0][1])}"]
    for i in range(1, len(clean) - 1):
        p0, p1, p2 = clean[i - 1], clean[i], clean[i + 1]
        d1 = math.hypot(p1[0] - p0[0], p1[1] - p0[1])
        d2 = math.hypot(p2[0] - p1[0], p2[1] - p1[1])
        r = min(radius, d1 * 0.42, d2 * 0.42)
        if r < 1.0:
            parts.append(f"L {f2(p1[0])} {f2(p1[1])}")
            continue
        q1 = (p1[0] - (p1[0] - p0[0]) / d1 * r, p1[1] - (p1[1] - p0[1]) / d1 * r)
        q2 = (p1[0] + (p2[0] - p1[0]) / d2 * r, p1[1] + (p2[1] - p1[1]) / d2 * r)
        parts.append(f"L {f2(q1[0])} {f2(q1[1])} Q {f2(p1[0])} {f2(p1[1])} {f2(q2[0])} {f2(q2[1])}")
    parts.append(f"L {f2(clean[-1][0])} {f2(clean[-1][1])}")
    return " ".join(parts)


# --------------------------------------------------------------------------- layout
def _legend_width_mm(spec: Dict[str, Any]) -> float:
    legend = spec.get("legend") if isinstance(spec.get("legend"), dict) else {}
    if not legend.get("show", True):
        return 0.0
    used_types = sorted({effective_edge_type(e) for e in (spec.get("edges") or []) if isinstance(e, dict)})
    max_lbl_px = _text_width_px("Legend", 10.5)
    for t in used_types:
        if t in EDGE_TYPES:
            max_lbl_px = max(max_lbl_px, _text_width_px(EDGE_TYPES[t]["meaning"], 8.5))
    enc = spec.get("encoding") if isinstance(spec.get("encoding"), dict) else {}
    if enc.get("node_fill"):
        nf = enc["node_fill"]
        sc = nf.get("scale") if isinstance(nf.get("scale"), dict) else {}
        lbl = str(sc.get("label") or nf.get("label") or "Expression")
        max_lbl_px = max(max_lbl_px, _text_width_px(lbl, 8.5) + 12.0)
    # icon strip (36px) + gap (8px) + label + right padding (14px)
    need_px = 36.0 + 8.0 + max_lbl_px + 16.0
    return max(54.0, min(86.0, round(need_px / MM, 1)))


def _display_node_label(n: Dict[str, Any], nid: str) -> str:
    label = norm_label(str(n.get("label") or nid))
    if str(n.get("kind") or "") == "gene":
        label, _ = gene_label(label, n.get("species"))
    return label


def build_layout(spec: Dict[str, Any]) -> Dict[str, Any]:
    """Deterministic zero-overlap layered layout: compartment bands + topological ranks
    + adaptive multi-row packing + dedicated title & routing channel margins.
    """
    fig = spec.get("figure") or {}
    width_mm = float(fig.get("width_mm", 190))
    height_mm = float(fig.get("height_mm", 150))
    has_title = bool(str(fig.get("title") or "").strip())
    comps_in = spec.get("compartments") or []
    nodes_in = [n for n in (spec.get("nodes") or []) if isinstance(n, dict)]
    edges_in = [e for e in (spec.get("edges") or []) if isinstance(e, dict)]
    legend_w = _legend_width_mm(spec)

    if not comps_in:
        comps_in = [{"id": "cell", "label": "Cell", "zone": "default"}]

    # Group compartments by zone properly (fixing non-contiguous zone declarations)
    bands: List[Dict[str, Any]] = []
    band_by_zone: Dict[str, Dict[str, Any]] = {}
    for c in comps_in:
        if not isinstance(c, dict):
            continue
        zone = str(c.get("zone") or "cytoplasm")
        if zone not in band_by_zone:
            b = {"zone": zone, "label": str(c.get("label") or zone),
                 "members": [c], "double": bool(c.get("double_membrane") or zone == "nucleus")}
            band_by_zone[zone] = b
            bands.append(b)
        else:
            band_by_zone[zone]["members"].append(c)
            if c.get("double_membrane"):
                band_by_zone[zone]["double"] = True

    def zone_rank(z: str) -> int:
        return ZONE_ORDER.index(z) if z in ZONE_ORDER else 99

    bands.sort(key=lambda b: (zone_rank(b["zone"]), b["zone"]))

    # Longest-path ranks over directed edges; back-edges detected via DFS
    ids = [str(n.get("id") or n.get("label") or f"n{i}") for i, n in enumerate(nodes_in)]
    id_to_node = {ids[i]: nodes_in[i] for i in range(len(nodes_in))}
    ranks: Dict[str, int] = {i: 0 for i in ids}
    adj: Dict[str, List[str]] = {i: [] for i in ids}
    undir: Dict[str, List[str]] = {i: [] for i in ids}
    directed: List[Tuple[str, str]] = []
    for e in edges_in:
        a, b = str(e.get("from")), str(e.get("to"))
        if a in adj and b in adj:
            undir[a].append(b)
            undir[b].append(a)
            if a == b:
                continue
            if e.get("type") == "bind" and str(e.get("certainty") or "confirmed") != "putative":
                continue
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

    # Precompute dynamic node box dimensions (mm)
    node_dims: Dict[str, Tuple[float, float]] = {}
    for nid in ids:
        n = id_to_node[nid]
        lbl = _display_node_label(n, nid)
        kind = str(n.get("kind") or "protein")
        tw_px = _text_width_px(lbl, 11.0)
        pad_px = 24.0 + (6.0 if kind == "complex" else 0.0) + (6.0 if n.get("modified") else 0.0)
        w_mm = max(21.0, min(58.0, (tw_px + pad_px) / MM))
        h_mm = 11.4 if kind != "complex" else 12.6
        if n.get("w"):
            w_mm = float(n["w"])
        if n.get("h"):
            h_mm = float(n["h"])
        node_dims[nid] = (f2(w_mm), f2(h_mm))

    # Map each node to its band index
    def node_band(n: Dict[str, Any]) -> int:
        comp = str(n.get("compartment") or "")
        for bi, b in enumerate(bands):
            if comp and comp in [str(m.get("id") or "") for m in b["members"]]:
                return bi
        for bi, b in enumerate(bands):
            if comp and b["zone"] == comp:
                return bi
            if not comp and b["zone"] == str(n.get("zone") or "cytoplasm"):
                return bi
        for bi, b in enumerate(bands):
            if b["zone"] == "cytoplasm":
                return bi
        return 0

    band_nodes: Dict[int, List[str]] = {bi: [] for bi in range(len(bands))}
    for i, n in enumerate(nodes_in):
        band_nodes[node_band(n)].append(ids[i])

    # Margins & width check (ensure title and widest band rows fit comfortably)
    margin_x = 6.0
    gap_legend = 4.5 if legend_w > 0 else 0.0
    left_ch = 9.0
    right_ch = 15.0  # dedicated right corridor for feedback & cross-layer edges
    hgap_mm = 9.5
    vgap_mm = 10.5
    band_top_pad = 8.5   # clears compartment header label cleanly
    band_bot_pad = 6.0
    band_gap_mm = 3.5

    # Ensure title width fits inside canvas width
    if has_title:
        title_px = _text_width_px(str(fig["title"]), 13.0) + 20.0
        width_mm = max(width_mm, round(title_px / MM, 1))

    # Ensure widest single node fits inside content area
    max_node_w = max((d[0] for d in node_dims.values()), default=24.0)
    min_content_w = max(92.0, max_node_w + left_ch + right_ch + 12.0)
    if width_mm - 2 * margin_x - legend_w - gap_legend < min_content_w:
        width_mm = round(min_content_w + 2 * margin_x + legend_w + gap_legend, 1)

    content_x0 = margin_x
    content_x1 = f2(width_mm - margin_x - legend_w - gap_legend)
    usable_w = max(60.0, (content_x1 - content_x0) - left_ch - right_ch)

    # Pack each band's nodes into balanced horizontal rows (guaranteed 0 overlap)
    def pack_rows(nids: List[str]) -> List[List[str]]:
        if not nids:
            return []
        ordered = sorted(nids, key=lambda nid: (ranks.get(nid, 0), ids.index(nid)))
        # Greedy packing first to find minimum number of rows needed
        rows: List[List[str]] = []
        cur: List[str] = []
        cur_w = 0.0
        for nid in ordered:
            nw = node_dims[nid][0]
            add_w = nw if not cur else (hgap_mm + nw)
            if cur and (cur_w + add_w > usable_w or len(cur) >= 5):
                rows.append(cur)
                cur = [nid]
                cur_w = nw
            else:
                cur.append(nid)
                cur_w += add_w
        if cur:
            rows.append(cur)
        # Rebalance if >= 2 rows and last row is tiny (e.g. 4+1 -> 3+2) when widths allow
        if len(rows) >= 2 and len(rows[-1]) == 1 and len(rows[-2]) >= 3:
            cand = rows[-2][-1]
            new_last_w = node_dims[cand][0] + hgap_mm + node_dims[rows[-1][0]][0]
            if new_last_w <= usable_w:
                rows[-1].insert(0, rows[-2].pop())
        return rows

    band_rows: Dict[int, List[List[str]]] = {bi: pack_rows(band_nodes[bi]) for bi in range(len(bands))}

    # Compute required height for each band
    req_heights: List[float] = []
    for bi, b in enumerate(bands):
        rows = band_rows[bi]
        if not rows:
            req = 18.0 if b["zone"] != "membrane" else 20.0
        else:
            row_hs = [max(node_dims[nid][1] for nid in row) for row in rows]
            req = band_top_pad + sum(row_hs) + (len(rows) - 1) * vgap_mm + band_bot_pad
            if b["zone"] == "membrane":
                req = max(req, 23.0)
            else:
                req = max(req, 26.0)
        req_heights.append(f2(req))

    top_pad = 15.0 if has_title else 6.0
    bot_margin = 6.0
    total_bands_h = sum(req_heights) + max(0, len(bands) - 1) * band_gap_mm
    min_canvas_h = top_pad + total_bands_h + bot_margin

    # Distribute surplus height gently across bands if spec height_mm is larger
    if height_mm > min_canvas_h:
        surplus = height_mm - min_canvas_h
        # Don't bloat bands absurdly if charts will go below; cap extra band height
        charts_present = bool(spec.get("charts"))
        if charts_present:
            chart_est = sum(float(c.get("height_mm", 44)) + 8.0 for c in (spec.get("charts") or []) if isinstance(c, dict))
            surplus = max(0.0, min(surplus, max(0.0, height_mm - min_canvas_h - chart_est)))
        else:
            surplus = min(surplus, 35.0)
        flex = [bi for bi, b in enumerate(bands) if b["zone"] != "membrane"] or list(range(len(bands)))
        if flex and surplus > 0:
            add_each = surplus / len(flex)
            for bi in flex:
                req_heights[bi] = f2(req_heights[bi] + add_each)
    else:
        height_mm = f2(min_canvas_h)

    band_geom: List[Dict[str, Any]] = []
    y_cur = top_pad
    for bi, (b, bh) in enumerate(zip(bands, req_heights)):
        band_geom.append({
            "zone": b["zone"], "label": b["label"], "double": b["double"],
            "x0": f2(content_x0), "y0": f2(y_cur), "x1": f2(content_x1), "y1": f2(y_cur + bh),
            "members": b["members"],
        })
        y_cur += bh + band_gap_mm

    # Assign exact (cx, cy) inside each band row
    pos: Dict[str, Dict[str, float]] = {}
    row_x_min = content_x0 + left_ch
    row_x_max = content_x1 - right_ch
    row_mid_x = (row_x_min + row_x_max) / 2.0

    for bi, b in enumerate(band_geom):
        rows = band_rows[bi]
        if not rows:
            continue
        row_hs = [max(node_dims[nid][1] for nid in row) for row in rows]
        inner_h = (b["y1"] - b["y0"]) - band_top_pad - band_bot_pad
        used_h = sum(row_hs) + (len(rows) - 1) * vgap_mm
        extra_v = max(0.0, inner_h - used_h)
        ry = b["y0"] + band_top_pad + extra_v * 0.5
        for ri, row in enumerate(rows):
            rh = row_hs[ri]
            cy = ry + rh / 2.0
            total_row_w = sum(node_dims[nid][0] for nid in row) + max(0, len(row) - 1) * hgap_mm
            # Spread comfortably across usable width if few nodes, or center neatly
            if len(row) == 1:
                # Try gentle alignment with already-placed upstream neighbors
                nid = row[0]
                nw, nh = node_dims[nid]
                nb_xs = [pos[nb]["cx"] for nb in undir.get(nid, []) if nb in pos]
                cx = sum(nb_xs) / len(nb_xs) if nb_xs else row_mid_x
                cx = max(row_x_min + nw / 2.0, min(row_x_max - nw / 2.0, cx))
                pos[nid] = {"cx": f2(cx), "cy": f2(cy), "hw": f2(nw / 2.0), "hh": f2(nh / 2.0), "w": f2(nw), "h": f2(nh)}
            else:
                avail_extra = max(0.0, (row_x_max - row_x_min) - total_row_w)
                # Use up to 16mm extra gap between items for airy spacing, then center
                gap = hgap_mm + min(14.0, avail_extra / max(1, len(row)))
                span_w = sum(node_dims[nid][0] for nid in row) + (len(row) - 1) * gap
                x_cursor = row_mid_x - span_w / 2.0
                for nid in row:
                    nw, nh = node_dims[nid]
                    cx = x_cursor + nw / 2.0
                    pos[nid] = {"cx": f2(cx), "cy": f2(cy), "hw": f2(nw / 2.0), "hh": f2(nh / 2.0), "w": f2(nw), "h": f2(nh)}
                    x_cursor += nw + gap
            ry += rh + vgap_mm

    # Explicit overrides from spec
    for i, n in enumerate(nodes_in):
        p = pos[ids[i]]
        if n.get("x") is not None and n.get("y") is not None:
            p["cx"], p["cy"] = f2(float(n["x"])), f2(float(n["y"]))
        if n.get("w"):
            p["hw"] = f2(float(n["w"]) / 2.0)
            p["w"] = f2(float(n["w"]))
        if n.get("h"):
            p["hh"] = f2(float(n["h"]) / 2.0)
            p["h"] = f2(float(n["h"]))

    # Reserve room for charts below the last band
    charts = [c for c in (spec.get("charts") or []) if isinstance(c, dict)]
    chart_need = sum(max(38.0, float(c.get("height_mm", 44))) + 8.0 for c in charts) if charts else 0.0
    bottom = band_geom[-1]["y1"] if band_geom else top_pad
    if chart_need and bottom + chart_need + 6.0 > height_mm:
        height_mm = f2(bottom + chart_need + 8.0)

    return {
        "width_mm": f2(width_mm), "height_mm": f2(height_mm),
        "bands": band_geom, "nodes": pos, "layers": layers, "ranks": ranks,
        "back_edges": list(back_set), "legend_w_mm": legend_w, "top_pad_mm": top_pad,
    }


# --------------------------------------------------------------------------- SVG building
def _svg_open(width_mm: float, height_mm: float, extra: str = "") -> str:
    w = f2(width_mm * MM)
    h = f2(height_mm * MM)
    return (f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}" '
            f'viewBox="0 0 {w} {h}" data-width-mm="{width_mm}" data-height-mm="{height_mm}"{extra}>\n')


def _rect_attrs(x: float, y: float, w: float, h: float, **kw: Any) -> str:
    parts = [f'x="{f2(x)}" y="{f2(y)}" width="{f2(w)}" height="{f2(h)}"']
    for k, v in kw.items():
        parts.append(f'{k.replace("_", "-")}="{esc(v)}"')
    return " ".join(parts)


def _route_edge(src: str, dst: str, a_px: Dict[str, float], b_px: Dict[str, float],
                all_boxes: Dict[str, Dict[str, float]], is_back: bool,
                pair_offset: float, content_x0_px: float, content_x1_px: float,
                right_lane_idx: List[int], left_lane_idx: List[int],
                label_boxes: Optional[List[Dict[str, float]]] = None) -> Tuple[List[Tuple[float, float]], str, float, Tuple[float, float]]:
    """Compute an unobstructed path for edge src -> dst (0 pass-throughs across unrelated nodes).
    Returns (polyline_pts_for_sampling, svg_d, end_angle_rad, dst_port).
    """
    # 1. Self-loop
    if src == dst:
        sx, sy = f2(a_px["cx"] + a_px["hw"]), f2(a_px["cy"] - a_px["hh"] * 0.45)
        ex, ey = f2(a_px["cx"] + a_px["hw"]), f2(a_px["cy"] + a_px["hh"] * 0.45)
        loop_x = f2(a_px["cx"] + a_px["hw"] + 24.0)
        c1 = (loop_x, f2(a_px["cy"] - a_px["hh"] - 10.0))
        c2 = (loop_x, f2(a_px["cy"] + a_px["hh"] + 10.0))
        d = f"M {sx} {sy} C {c1[0]} {c1[1]} {c2[0]} {c2[1]} {ex} {ey}"
        pts = [(sx, sy), (loop_x, a_px["cy"] - a_px["hh"] * 0.5), (loop_x, a_px["cy"] + a_px["hh"] * 0.5), (ex, ey)]
        return pts, d, math.pi, (ex, ey)

    obstacles = [bx for nid, bx in all_boxes.items() if nid not in (src, dst)]
    lbl_obs = label_boxes or []
    dx = b_px["cx"] - a_px["cx"]
    dy = b_px["cy"] - a_px["cy"]
    dist = max(1e-6, math.hypot(dx, dy))
    nx, ny = -dy / dist, dx / dist

    if abs(pair_offset) > 0.1:
        p_start = rect_port(a_px, (b_px["cx"] + nx * pair_offset, b_px["cy"] + ny * pair_offset))
        p_end = rect_port(b_px, (a_px["cx"] + nx * pair_offset, a_px["cy"] + ny * pair_offset))
        if abs(dx) > abs(dy):
            p_start = (p_start[0], f2(max(a_px["y0"] + 4, min(a_px["y1"] - 4, a_px["cy"] + pair_offset))))
            p_end = (p_end[0], f2(max(b_px["y0"] + 4, min(b_px["y1"] - 4, b_px["cy"] + pair_offset))))
        else:
            p_start = (f2(max(a_px["x0"] + 4, min(a_px["x1"] - 4, a_px["cx"] + pair_offset))), p_start[1])
            p_end = (f2(max(b_px["x0"] + 4, min(b_px["x1"] - 4, b_px["cx"] + pair_offset))), p_end[1])
    else:
        p_start = rect_port(a_px, (b_px["cx"], b_px["cy"]))
        p_end = rect_port(b_px, (a_px["cx"], a_px["cy"]))

    going_up = b_px["cy"] < a_px["cy"] - 18.0
    direct_hits = _polyline_hits_boxes([p_start, p_end], obstacles, pad=4.0)

    if not is_back and not going_up and direct_hits == 0:
        ang = math.atan2(p_end[1] - p_start[1], p_end[0] - p_start[0])
        return [p_start, p_end], _rounded_polyline_d([p_start, p_end]), ang, p_end

    # Build obstacle-avoiding orthogonal rounded-corner candidates
    candidates: List[Tuple[int, int, float, List[Tuple[float, float]], str]] = []

    def _add_cand(pts: List[Tuple[float, float]], kind: str) -> None:
        hits = _polyline_hits_boxes(pts, obstacles, pad=3.5)
        lbl_hits = _polyline_hits_boxes(pts, lbl_obs, pad=1.0)
        length = sum(math.hypot(pts[i + 1][0] - pts[i][0], pts[i + 1][1] - pts[i][1]) for i in range(len(pts) - 1))
        candidates.append((hits, lbl_hits, length, pts, kind))

    max_obs_x = max([bx["x1"] for bx in all_boxes.values()] + [a_px["x1"], b_px["x1"]])
    r_lane = min(content_x1_px - 8.0, max_obs_x + 14.0 + right_lane_idx[0] * 11.0)
    if r_lane < max(a_px["x1"], b_px["x1"]) + 10.0:
        r_lane = max(a_px["x1"], b_px["x1"]) + 14.0 + right_lane_idx[0] * 10.0

    min_obs_x = min([bx["x0"] for bx in all_boxes.values()] + [a_px["x0"], b_px["x0"]])
    l_lane = max(content_x0_px + 6.0, min_obs_x - 14.0 - left_lane_idx[0] * 11.0)
    if l_lane > min(a_px["x0"], b_px["x0"]) - 10.0:
        l_lane = min(a_px["x0"], b_px["x0"]) - 14.0 - left_lane_idx[0] * 10.0

    # Candidate 1: Right-side corridor (direct side entry + top/bottom entry for left-column targets!)
    ps_r = _side_port(a_px, "right", pair_offset * 0.5)
    pe_r = _side_port(b_px, "right", pair_offset * 0.5)
    _add_cand([ps_r, (f2(r_lane), ps_r[1]), (f2(r_lane), pe_r[1]), pe_r], "right")
    pe_top = _side_port(b_px, "top", pair_offset * 0.5)
    pe_bot = _side_port(b_px, "bottom", pair_offset * 0.5)
    _add_cand([ps_r, (f2(r_lane), ps_r[1]), (f2(r_lane), f2(b_px["y0"] - 12.0)), (pe_top[0], f2(b_px["y0"] - 12.0)), pe_top], "right")
    _add_cand([ps_r, (f2(r_lane), ps_r[1]), (f2(r_lane), f2(b_px["y1"] + 12.0)), (pe_bot[0], f2(b_px["y1"] + 12.0)), pe_bot], "right")

    # Candidate 2: Left-side corridor (direct side entry + top/bottom entry)
    ps_l = _side_port(a_px, "left", pair_offset * 0.5)
    pe_l = _side_port(b_px, "left", pair_offset * 0.5)
    _add_cand([ps_l, (f2(l_lane), ps_l[1]), (f2(l_lane), pe_l[1]), pe_l], "left")
    _add_cand([ps_l, (f2(l_lane), ps_l[1]), (f2(l_lane), f2(b_px["y0"] - 12.0)), (pe_top[0], f2(b_px["y0"] - 12.0)), pe_top], "left")
    _add_cand([ps_l, (f2(l_lane), ps_l[1]), (f2(l_lane), f2(b_px["y1"] + 12.0)), (pe_bot[0], f2(b_px["y1"] + 12.0)), pe_bot], "left")

    # Candidate 3: Vertical-horizontal-vertical dogleg (great for adjacent rows, e.g. SOCS3 -> JAK1!)
    if abs(dy) > 18.0:
        ps_v = _side_port(a_px, "bottom" if dy > 0 else "top", pair_offset * 0.5)
        pe_v = _side_port(b_px, "top" if dy > 0 else "bottom", pair_offset * 0.5)
        mid_y = f2((ps_v[1] + pe_v[1]) / 2.0)
        _add_cand([ps_v, (ps_v[0], mid_y), (pe_v[0], mid_y), pe_v], "vhv")
        # Also try routing through clear gaps beside blocking nodes
        blocking = [bx for bx in obstacles if _seg_intersects_aabb(p_start, p_end, bx["x0"] - 4, bx["y0"] - 4, bx["x1"] + 4, bx["y1"] + 4)]
        for bx in blocking[:3]:
            for side_x in (bx["x1"] + 14.0, bx["x0"] - 14.0):
                if content_x0_px + 6.0 <= side_x <= content_x1_px - 6.0:
                    y_step1 = f2(ps_v[1] + (10.0 if dy > 0 else -10.0))
                    y_step2 = f2(pe_v[1] - (10.0 if dy > 0 else -10.0))
                    _add_cand([ps_v, (ps_v[0], y_step1), (f2(side_x), y_step1), (f2(side_x), y_step2), (pe_v[0], y_step2), pe_v], "around")

    # Candidate 4: Same-row arc over/under blocking nodes
    if abs(dy) <= 20.0 and (direct_hits > 0 or is_back):
        min_y = min(a_px["y0"], b_px["y0"]) - 14.0
        max_y = max(a_px["y1"], b_px["y1"]) + 14.0
        ps_t, pe_t = _side_port(a_px, "top"), _side_port(b_px, "top")
        ps_b, pe_b = _side_port(a_px, "bottom"), _side_port(b_px, "bottom")
        _add_cand([ps_t, (ps_t[0], f2(min_y)), (pe_t[0], f2(min_y)), pe_t], "over")
        _add_cand([ps_b, (ps_b[0], f2(max_y)), (pe_b[0], f2(max_y)), pe_b], "under")

    # Rank strictly by: (0 node hits first, 0 label hits next, shortest crisp path)
    candidates.sort(key=lambda c: (c[0], c[1], c[2]))

    _, _, _, best_pts, best_kind = candidates[0]
    if best_kind == "right":
        right_lane_idx[0] += 1
    elif best_kind == "left":
        left_lane_idx[0] += 1
    ang = math.atan2(best_pts[-1][1] - best_pts[-2][1], best_pts[-1][0] - best_pts[-2][0])
    return best_pts, _rounded_polyline_d(best_pts, radius=8.5), ang, best_pts[-1]


def _pick_label_pos(pts: List[Tuple[float, float]], text: str, font_size: float,
                    all_boxes: List[Dict[str, float]], canvas_w: float, canvas_h: float) -> Tuple[float, float]:
    """Place an edge label along the longest unobstructed segment without hitting nodes or edges."""
    if len(pts) < 2:
        return (0.0, 0.0)
    # Rank segments by length descending
    segs = []
    for i in range(len(pts) - 1):
        d = math.hypot(pts[i + 1][0] - pts[i][0], pts[i + 1][1] - pts[i][1])
        segs.append((d, pts[i], pts[i + 1]))
    segs.sort(key=lambda s: -s[0])
    tw = _text_width_px(text, font_size)
    th = font_size * 1.15

    best_pos = ((segs[0][1][0] + segs[0][2][0]) / 2.0, (segs[0][1][1] + segs[0][2][1]) / 2.0 - 6.0)
    best_score = 1e9
    for seg_len, p1, p2 in segs[:3]:
        if seg_len < 4.0:
            continue
        dx, dy = p2[0] - p1[0], p2[1] - p1[1]
        nx, ny = -dy / seg_len, dx / seg_len
        for frac in (0.5, 0.38, 0.62):
            mx = p1[0] + dx * frac
            my = p1[1] + dy * frac
            for off in (10.0, -10.0, 16.0, -16.0, 22.0, -22.0):
                cx = mx + nx * off
                cy = my + ny * off + font_size * 0.32
                tb = {"x0": cx - tw / 2.0 - 2.0, "y0": cy - th, "x1": cx + tw / 2.0 + 2.0, "y1": cy + 2.0}
                oob = 0
                if tb["x0"] < 3.0 or tb["x1"] > canvas_w - 3.0 or tb["y0"] < 3.0 or tb["y1"] > canvas_h - 3.0:
                    oob = 10
                ov = sum(1 for bx in all_boxes if overlaps(tb, bx))
                score = oob * 100 + ov * 50 + abs(off) * 0.5 + abs(frac - 0.5) * 5.0
                if score < best_score:
                    best_score = score
                    best_pos = (f2(cx), f2(cy))
                if ov == 0 and oob == 0:
                    return (f2(cx), f2(cy))
    return best_pos


def build_svg(spec: Dict[str, Any], brief: Dict[str, Any], font: Dict[str, Any],
              out_path: Path, extras: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    """Render the spec into a deterministic publication-grade editable SVG."""
    extras = extras or {}
    fig = spec.get("figure") or {}
    lay = build_layout(spec)
    W, H = lay["width_mm"], lay["height_mm"]
    font_sans = str(font.get("sans_stack") or font.get("sans") or "DejaVu Sans, Arial, Helvetica, sans-serif")
    font_cjk = str(font.get("cjk_stack") or font.get("cjk_sans") or font_sans)

    def _ff(txt: str) -> str:
        return font_cjk if C.has_cjk(str(txt or "")) else font_sans

    node_defs = {str(n.get("id") or n.get("label")): n for n in (spec.get("nodes") or []) if isinstance(n, dict)}
    edge_defs = [e for e in (spec.get("edges") or []) if isinstance(e, dict)
                 and str(e.get("from")) in lay["nodes"] and str(e.get("to")) in lay["nodes"]]
    changes: List[Dict[str, Any]] = []
    hard: List[Dict[str, Any]] = []

    # Prepare pixel bounding boxes of all nodes for routing & label placement
    node_boxes_px: Dict[str, Dict[str, float]] = {}
    for nid, p in lay["nodes"].items():
        cx, cy = p["cx"] * MM, p["cy"] * MM
        hw, hh = p["hw"] * MM, p["hh"] * MM
        node_boxes_px[nid] = {"cx": cx, "cy": cy, "hw": hw, "hh": hh,
                              "x0": cx - hw, "y0": cy - hh, "x1": cx + hw, "y1": cy + hh}
    all_box_list = list(node_boxes_px.values())

    # Pre-resolve encoding (strict _num; skip missing cells explicitly)
    encoding = spec.get("encoding") or {}
    scale_legend: List[Dict[str, Any]] = []
    enc_strips: List[Dict[str, Any]] = []
    encoding_missing: List[Dict[str, Any]] = []
    defs_lines: List[str] = []

    if isinstance(encoding, dict) and encoding.get("node_fill"):
        enc = encoding["node_fill"]
        cells = enc.get("cells") or {}
        values: List[Tuple[str, str, Optional[float]]] = []
        for nid, ref in cells.items():
            rows = extras.get("cell_rows", {}).get(str(ref), [])
            raw = rows[0].get("raw") if rows else None
            v = _num(raw)
            values.append((nid, str(ref), v))
        vals = [v for _, _, v in values if v is not None]
        lo_auto, hi_auto = ((min(vals), max(vals)) if vals else (0.0, 1.0))
        lo_auto, hi_auto = min(lo_auto, 0.0), max(hi_auto, 0.0)
        scale = enc.get("scale") if isinstance(enc.get("scale"), dict) else {"name": enc.get("scale") or "blues"}
        stops = scale.get("colors") if isinstance(scale.get("colors"), list) and scale.get("colors") else None
        if not stops:
            stops = ["#F7FBFF", "#9ECAE1", "#2171B5"] if (scale.get("name") or "blues") == "blues" else ["#FEE0D2", "#FC9272", "#DE2D26"]
        lo = float(enc.get("lo") if enc.get("lo") is not None else (scale.get("vmin") if scale.get("vmin") is not None else lo_auto))
        hi = float(enc.get("hi") if enc.get("hi") is not None else (scale.get("vmax") if scale.get("vmax") is not None else hi_auto))
        for nid, ref, v in values:
            if nid not in lay["nodes"]:
                continue
            if v is None:
                encoding_missing.append({"entity": nid, "cell": ref, "status": "missing"})
                continue  # skip drawing encoding mark for missing cells (never fabricate 0.0)
            t = 0.5 if hi == lo else max(0.0, min(1.0, (v - lo) / (hi - lo)))
            col = _interp_hex(stops, t)
            enc_strips.append({"nid": nid, "ref": ref, "val": v, "color": col})
        label = str(scale.get("label") or enc.get("label") or "Expression")
        grad_id = f"grad-enc-{len(scale_legend) + 1}"
        defs_lines.append(f'  <linearGradient id="{grad_id}" x1="0%" y1="0%" x2="100%" y2="0%">')
        for si, sc in enumerate(stops):
            pct = 0 if len(stops) == 1 else round(100.0 * si / (len(stops) - 1), 1)
            defs_lines.append(f'    <stop offset="{pct}%" stop-color="{esc(sc)}"/>')
        defs_lines.append('  </linearGradient>')
        scale_legend.append({"kind": "encoding", "label": label, "low": lo, "high": hi,
                             "colors": stops, "grad_id": grad_id, "missing": encoding_missing,
                             "source": "; ".join(sorted(str(c) for c in cells.values()))})

    # Compute legend geometry & charts first so final canvas height/width is exact before drawing
    legend = spec.get("legend") if isinstance(spec.get("legend"), dict) else {}
    show_legend = bool(legend.get("show", True))
    lw_mm = lay.get("legend_w_mm", 56.0) if show_legend else 0.0

    # Determine effective edge types (consistent across edges & legend)
    used_types = sorted({effective_edge_type(e) for e in edge_defs if str(e.get("type") or "activate") in EDGE_TYPES})
    legend_header_px = 24.0
    legend_row_px = 19.0
    enc_block_px = 42.0
    lh_px = legend_header_px + len(used_types) * legend_row_px + len(scale_legend) * enc_block_px + 12.0
    lh_mm = max(24.0, lh_px / MM)

    charts = [c for c in (spec.get("charts") or []) if isinstance(c, dict)]
    chart_reports = {"svg_lines": [], "reports": [], "max_y": None}
    if charts:
        chart_max_x = (W - lw_mm - 10.5) if show_legend else (W - 6.0)
        chart_reports = build_charts(charts, extras, font_cjk, font_sans,
                                     auto_y=(lay["bands"][-1]["y1"] + 6.0) if lay.get("bands") else 14.0,
                                     max_x=chart_max_x)

    H_final = H
    if chart_reports.get("max_y"):
        H_final = max(H_final, f2(chart_reports["max_y"] + 6.0))
    if show_legend:
        legend_top_mm = lay["bands"][0]["y0"] if lay.get("bands") else lay.get("top_pad_mm", 8.0)
        H_final = max(H_final, f2(legend_top_mm + lh_mm + 6.0))

    canvas_w_px = W * MM
    canvas_h_px = H_final * MM

    L: List[str] = [_svg_open(W, H_final, ' xmlns:xlink="http://www.w3.org/1999/xlink"')]
    page_css = f'  <style>@page {{ size: {f2(W)}mm {f2(H_final)}mm; margin: 0; }} html, body {{ margin: 0; padding: 0; }}</style>'
    L.append('<defs>\n' + page_css + "\n" + ("\n".join(defs_lines) + "\n" if defs_lines else "") + '</defs>\n')
    # Subtle white canvas backdrop for clean PNG/PDF printing
    L.append(f'<rect id="canvas-bg" x="0" y="0" width="{f2(canvas_w_px)}" height="{f2(canvas_h_px)}" fill="#FFFFFF"/>\n')

    # ---------------------------------------------------------------- 1. compartments
    L.append('<g id="compartments">\n')
    comp_label_boxes: List[Dict[str, float]] = []
    for b in lay["bands"]:
        x0, y0 = b["x0"] * MM, b["y0"] * MM
        w = (b["x1"] - b["x0"]) * MM
        h = (b["y1"] - b["y0"]) * MM
        fill = COMPARTMENT_FILL.get(b["zone"], COMPARTMENT_FILL["default"])
        stroke = COMPARTMENT_STROKE.get(b["zone"], COMPARTMENT_STROKE["default"])
        dash = ' stroke-dasharray="9 4"' if b["double"] else ""
        attrs = _rect_attrs(x0, y0, w, h, fill=fill, stroke=stroke, stroke_width=1.4, rx=10)
        L.append(f'<g id="comp-{C.sha8(b["zone"])}" data-compartment="{esc(b["zone"])}">\n')
        L.append(f'  <rect id="comp-{C.sha8(b["zone"])}-rect" {attrs}{dash}/>\n')
        if b["zone"] == "membrane":
            # Subtle lipid-bilayer double rails along top and bottom of membrane band
            L.append(f'  <line x1="{f2(x0 + 8)}" y1="{f2(y0 + 3.5)}" x2="{f2(x0 + w - 8)}" y2="{f2(y0 + 3.5)}" stroke="{stroke}" stroke-width="0.9" stroke-dasharray="3 3" opacity="0.75"/>\n')
            L.append(f'  <line x1="{f2(x0 + 8)}" y1="{f2(y0 + h - 3.5)}" x2="{f2(x0 + w - 8)}" y2="{f2(y0 + h - 3.5)}" stroke="{stroke}" stroke-width="0.9" stroke-dasharray="3 3" opacity="0.75"/>\n')
        elif b["double"]:  # nuclear double envelope
            attrs2 = _rect_attrs(x0 + 4, y0 + 4, w - 8, h - 8, fill="none", stroke=stroke, stroke_width=0.9, rx=7)
            L.append(f'  <rect id="comp-{C.sha8(b["zone"])}-inner" {attrs2}{dash}/>\n')
        elif b["zone"] == "organelle":
            attrs2 = _rect_attrs(x0 + 3.5, y0 + 3.5, w - 7, h - 7, fill="none", stroke=stroke, stroke_width=0.7, rx=8, opacity=0.55)
            L.append(f'  <rect id="comp-{C.sha8(b["zone"])}-inner" {attrs2}/>\n')
        # Deduplicated clean header label for the band (never stacked)
        mlbls = list(dict.fromkeys(norm_label(str(m.get("label") or b["zone"])) for m in b["members"]))
        band_lbl = " / ".join(mlbls)
        lbl_x, lbl_y = x0 + 10.0, y0 + 14.5
        comp_label_boxes.append({"x0": lbl_x - 2, "y0": lbl_y - 12, "x1": lbl_x + _text_width_px(band_lbl, 10.5) + 4, "y1": lbl_y + 3})
        L.append(f'  <text id="comp-{C.sha8(b["zone"])}-label" x="{f2(lbl_x)}" y="{f2(lbl_y)}" '
                 f'font-family="{esc(_ff(band_lbl))}" font-size="10.5" font-weight="600" '
                 f'fill="#3C4E63" font-style="italic">{esc(band_lbl)}</text>\n')
        L.append('</g>\n')
    L.append('</g>\n')

    # ---------------------------------------------------------------- 2. edges (shafts) & prepare overlays
    # Count parallel/bidirectional edges sharing unordered pair {src, dst}
    pair_edges: Dict[Tuple[str, str], List[int]] = {}
    for idx, e in enumerate(edge_defs):
        s, t = str(e.get("from")), str(e.get("to"))
        if s != t:
            key = (s, t) if s < t else (t, s)
            pair_edges.setdefault(key, []).append(idx)

    back_set = set(lay.get("back_edges") or [])
    content_x0_px = (lay["bands"][0]["x0"] * MM) if lay.get("bands") else 22.0
    content_x1_px = (lay["bands"][0]["x1"] * MM) if lay.get("bands") else (canvas_w_px - lw_mm * MM - 20.0)
    right_lane_idx = [0]
    left_lane_idx = [0]

    L.append('<g id="edges">\n')
    overlay_lines: List[str] = []
    edge_map: Dict[str, Dict[str, Any]] = {}

    for idx, e in enumerate(edge_defs):
        eid = edge_id(e)
        raw_typ = str(e.get("type") or "activate")
        if raw_typ not in EDGE_TYPES:
            hard.append({"code": "EDGE_TYPE_INVALID", "where": f"edges[{idx}].type",
                         "hint": f"'{raw_typ}' is not a known type; use one of {sorted(EDGE_TYPES)}"})
            continue
        certain = str(e.get("certainty") or "confirmed")
        typ = effective_edge_type(e)
        if typ != raw_typ:
            changes.append({"what": f"edge {eid}", "before": raw_typ, "after": typ,
                            "reason": "source states the relation as putative/unknown; drawn dashed with ?"})
        src, dst = str(e.get("from")), str(e.get("to"))
        a_px, b_px = node_boxes_px[src], node_boxes_px[dst]

        pair_offset = 0.0
        if src != dst:
            key = (src, dst) if src < dst else (dst, src)
            grp = pair_edges.get(key, [idx])
            if len(grp) > 1:
                pos_in_grp = grp.index(idx)
                pair_offset = (pos_in_grp - (len(grp) - 1) / 2.0) * 12.0

        is_back = (src, dst) in back_set
        pts, path_d, ang, port = _route_edge(
            src, dst, a_px, b_px, node_boxes_px, is_back, pair_offset,
            content_x0_px, content_x1_px, right_lane_idx, left_lane_idx,
            label_boxes=comp_label_boxes
        )

        dashed = (EDGE_TYPES[typ]["line"] == "dashed") or (certain.lower() in ("putative", "unknown"))
        dash = ' stroke-dasharray="5 4"' if dashed else ""
        default_col = OKABE["crimson"] if typ == "inhibit" else (OKABE["muted"] if typ == "putative" else OKABE["slate"])
        colour = str(e.get("color") or default_col)
        width = float(e.get("width") or 1.7)

        L.append(f'  <path id="e-{C.sha8(eid)}" data-relation="{esc(eid)}" data-type="{esc(typ)}" data-from="{esc(src)}" '
                 f'data-to="{esc(dst)}" data-src="{esc(e.get("source") or "")}" data-certainty="{esc(certain)}" '
                 f'd="{path_d}" fill="none" stroke="{esc(colour)}" stroke-width="{f2(width)}" stroke-linecap="round" stroke-linejoin="round"{dash}/>\n')

        # Build endpoint glyphs & labels in overlay layer (rendered AFTER nodes so never occluded!)
        if typ in ("activate", "translocate"):
            overlay_lines.append(f'  <path id="e-{C.sha8(eid)}-head" d="{arrow_points(port, ang, 8.5)}" fill="{esc(colour)}"/>\n')
        elif typ == "inhibit":
            bar_pt = (port[0] - 2.0 * math.cos(ang), port[1] - 2.0 * math.sin(ang))
            overlay_lines.append(f'  <path id="e-{C.sha8(eid)}-bar" d="{tbar_points(bar_pt, ang, 7.5)}" stroke="{esc(colour)}" stroke-width="{f2(width + 1.1)}" stroke-linecap="round" fill="none"/>\n')
        elif typ in ("phosphorylate", "dephosphorylate", "ubiquitinate"):
            c_pt = (port[0] - 4.0 * math.cos(ang), port[1] - 4.0 * math.sin(ang))
            overlay_lines.append(f'  <circle id="e-{C.sha8(eid)}-mod" cx="{f2(c_pt[0])}" cy="{f2(c_pt[1])}" r="4.0" fill="{esc(colour)}" stroke="#FFFFFF" stroke-width="0.8"/>\n')
            tag = {"phosphorylate": "P", "dephosphorylate": "-P", "ubiquitinate": "Ub"}.get(typ, "")
            if tag:
                # Place tag slightly back along the shaft + perpendicular so it stays outside target box
                tx = c_pt[0] - 11.0 * math.cos(ang) + 9.0 * math.sin(ang)
                ty = c_pt[1] - 11.0 * math.sin(ang) - 9.0 * math.cos(ang) + 3.0
                # If that hits any box, flip perpendicular side
                tw_t = _text_width_px(tag, 8.5)
                tb1 = {"x0": tx - tw_t / 2 - 1, "y0": ty - 9, "x1": tx + tw_t / 2 + 1, "y1": ty + 2}
                if any(overlaps(tb1, bx) for bx in all_box_list):
                    tx = c_pt[0] - 11.0 * math.cos(ang) - 9.0 * math.sin(ang)
                    ty = c_pt[1] - 11.0 * math.sin(ang) + 9.0 * math.cos(ang) + 3.0
                overlay_lines.append(f'  <rect x="{f2(tx - tw_t / 2 - 2.5)}" y="{f2(ty - 8.5)}" width="{f2(tw_t + 5.0)}" height="11" rx="2.5" fill="#FFFFFF" fill-opacity="0.9"/>\n')
                overlay_lines.append(f'  <text id="e-{C.sha8(eid)}-tag" x="{f2(tx)}" y="{f2(ty)}" text-anchor="middle" font-size="8.5" '
                                     f'font-weight="bold" font-style="italic" fill="{esc(colour)}" font-family="{esc(font_sans)}">{esc(tag)}</text>\n')
        elif typ == "bind":
            if certain == "directed":
                overlay_lines.append(f'  <circle id="e-{C.sha8(eid)}-b" cx="{f2(port[0])}" cy="{f2(port[1])}" r="3.2" fill="#FFFFFF" stroke="{esc(colour)}" stroke-width="1.3"/>\n')
        elif typ == "recruit":
            back = (port[0] - 8.5 * math.cos(ang), port[1] - 8.5 * math.sin(ang))
            p1 = (back[0] + 3.8 * math.sin(ang), back[1] - 3.8 * math.cos(ang))
            p2 = (back[0] - 3.8 * math.sin(ang), back[1] + 3.8 * math.cos(ang))
            overlay_lines.append(f'  <path id="e-{C.sha8(eid)}-head" d="M {f2(p1[0])} {f2(p1[1])} L {f2(port[0])} {f2(port[1])} '
                                 f'L {f2(p2[0])} {f2(p2[1])}" fill="none" stroke="{esc(colour)}" stroke-width="{f2(width)}" stroke-linecap="round" stroke-linejoin="round"/>\n')
        elif typ in ("catalyze", "express"):
            c_pt = (port[0] - 4.0 * math.cos(ang), port[1] - 4.0 * math.sin(ang))
            overlay_lines.append(f'  <circle id="e-{C.sha8(eid)}-cat" cx="{f2(c_pt[0])}" cy="{f2(c_pt[1])}" r="3.8" fill="#FFFFFF" stroke="{esc(colour)}" stroke-width="1.5"/>\n')
        elif typ == "putative":
            qx, qy = _pick_label_pos(pts, "?", 11.0, all_box_list, canvas_w_px, canvas_h_px)
            overlay_lines.append(f'  <rect x="{f2(qx - 6.0)}" y="{f2(qy - 10.5)}" width="12" height="13" rx="3" fill="#FFFFFF" fill-opacity="0.9"/>\n')
            overlay_lines.append(f'  <text id="e-{C.sha8(eid)}-q" x="{f2(qx)}" y="{f2(qy)}" text-anchor="middle" font-size="11" '
                                 f'font-weight="bold" fill="{esc(colour)}" font-family="{esc(font_sans)}">?</text>\n')
            if certain == "directed" or str(e.get("direction") or "") == "directed":
                overlay_lines.append(f'  <path id="e-{C.sha8(eid)}-head" d="{arrow_points(port, ang, 8.0)}" fill="{esc(colour)}"/>\n')

        if e.get("effect"):
            eff_txt = norm_label(str(e["effect"]))
            fx, fy = _pick_label_pos(pts, eff_txt, 8.5, all_box_list, canvas_w_px, canvas_h_px)
            eff_col = colour if typ == "inhibit" else "#1E293B"
            ew = _text_width_px(eff_txt, 8.5)
            overlay_lines.append(f'  <rect x="{f2(fx - ew / 2 - 3.5)}" y="{f2(fy - 9.0)}" width="{f2(ew + 7.0)}" height="12" rx="3" fill="#FFFFFF" fill-opacity="0.92"/>\n')
            overlay_lines.append(f'  <text id="e-{C.sha8(eid)}-fx" x="{f2(fx)}" y="{f2(fy)}" text-anchor="middle" font-size="8.5" '
                                 f'font-weight="600" fill="{esc(eff_col)}" font-family="{esc(_ff(eff_txt))}">{esc(eff_txt)}</text>\n')

        edge_map[eid] = {"id": f"e-{C.sha8(eid)}", "from": src, "to": dst, "type": typ,
                         "original_type": raw_typ, "certainty": certain, "source": e.get("source") or ""}
    L.append('</g>\n')

    # ---------------------------------------------------------------- 3. nodes
    L.append('<g id="nodes">\n')
    node_map: Dict[str, Dict[str, Any]] = {}
    for i, n in enumerate(spec.get("nodes") or []):
        if not isinstance(n, dict):
            continue
        nid = str(n.get("id") or n.get("label") or f"n{i}")
        kind = str(n.get("kind") or "protein")
        if kind not in NODE_KINDS:
            hard.append({"code": "NODE_KIND_INVALID", "where": f"nodes[{i}].kind",
                         "hint": f"'{kind}' is not a known kind; use one of {sorted(NODE_KINDS)}"})
            kind = "protein"
        p = lay["nodes"].get(nid) or {"cx": 60.0, "cy": 30.0, "hw": 11.0, "hh": 6.0}
        x, y = p["cx"] * MM, p["cy"] * MM
        hw, hh = p["hw"] * MM, p["hh"] * MM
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
        kst = NODE_KIND_STYLE.get(kind, NODE_KIND_STYLE["protein"])
        fill = str(n.get("fill") or kst["fill"])
        stroke = str(n.get("stroke") or kst["stroke"])
        shape = "ellipse" if kind in ("compound", "cell") else "rect"
        zone = _node_zone(n, lay)
        data = (f'data-entity="{esc(nid)}" data-kind="{esc(kind)}" data-compartment="{esc(zone)}" '
                f'data-src="{esc(n.get("source") or "")}"')
        font_style = 'font-style="italic"' if italic else ""
        font_weight = 'font-weight="600"' if not italic else 'font-weight="500"'
        rx_val = min(14.0, hh) if kind == "ligand" else (4.0 if kind == "gene" else 8.0)

        if kind == "complex":
            L.append(f'  <g id="n-{C.sha8(nid)}" {data}>\n'
                     f'    <rect x="{f2(x - hw - 3.5)}" y="{f2(y - hh - 3.5)}" width="{f2(2 * hw + 7)}" height="{f2(2 * hh + 7)}" rx="11" fill="none" stroke="{esc(stroke)}" stroke-width="1.1" stroke-dasharray="3 2"/>\n'
                     f'    <rect x="{f2(x - hw)}" y="{f2(y - hh)}" width="{f2(2 * hw)}" height="{f2(2 * hh)}" rx="8" fill="{esc(fill)}" stroke="{esc(stroke)}" stroke-width="1.6"/>\n'
                     f'    <text x="{f2(x)}" y="{f2(y + 3.8)}" text-anchor="middle" font-size="11" {font_weight} {font_style} font-family="{esc(_ff(label))}" fill="#142230">{esc(label)}</text>\n'
                     f'  </g>\n')
        elif shape == "ellipse":
            L.append(f'  <g id="n-{C.sha8(nid)}" {data}>\n'
                     f'    <ellipse cx="{f2(x)}" cy="{f2(y)}" rx="{f2(hw)}" ry="{f2(hh)}" fill="{esc(fill)}" stroke="{esc(stroke)}" stroke-width="1.6"/>\n'
                     f'    <text x="{f2(x)}" y="{f2(y + 3.8)}" text-anchor="middle" font-size="11" {font_weight} {font_style} font-family="{esc(_ff(label))}" fill="#142230">{esc(label)}</text>\n'
                     f'  </g>\n')
        else:
            dash = ' stroke-dasharray="4 3"' if (n.get("uncertain") or kind == "unspecified") else ""
            L.append(f'  <g id="n-{C.sha8(nid)}" {data}>\n'
                     f'    <rect x="{f2(x - hw)}" y="{f2(y - hh)}" width="{f2(2 * hw)}" height="{f2(2 * hh)}" rx="{f2(rx_val)}" fill="{esc(fill)}" stroke="{esc(stroke)}" stroke-width="1.6"{dash}/>\n'
                     f'    <text x="{f2(x)}" y="{f2(y + 3.8)}" text-anchor="middle" font-size="11" {font_weight} {font_style} font-family="{esc(_ff(label))}" fill="#142230">{esc(label)}</text>\n'
                     f'  </g>\n')

        # PTM badge placed in top overlay layer cleanly offset at top-right corner
        if n.get("modified") and str(n["modified"]) in MODIFIED_BADGES:
            tag, _ = MODIFIED_BADGES[str(n["modified"])]
            bx, by = f2(x + hw - 2.0), f2(y - hh - 1.0)
            overlay_lines.append(
                f'  <g id="n-{C.sha8(nid)}-mod">'
                f'<circle cx="{bx}" cy="{by}" r="7.0" fill="#F2C94C" stroke="#8A6100" stroke-width="1.1"/>'
                f'<text x="{bx}" y="{f2(by + 2.8)}" text-anchor="middle" font-size="7.5" fill="#1F2937" '
                f'font-weight="bold" font-family="{esc(font_sans)}">{esc(tag)}</text></g>\n'
            )

        node_map[nid] = {"id": f"n-{C.sha8(nid)}", "label": label, "kind": kind, "italic": italic,
                         "compartment": n.get("compartment") or "", "source": n.get("source") or "",
                         "cx": x / MM, "cy": y / MM, "hw": hw / MM, "hh": hh / MM}

    # Encoding colour strips on nodes (valid numeric values only; missing cells skipped explicitly)
    for es in enc_strips:
        nid = es["nid"]
        if nid not in node_map:
            continue
        nx0 = node_map[nid]["cx"] * MM - node_map[nid]["hw"] * MM + 3.0
        ny0 = node_map[nid]["cy"] * MM - node_map[nid]["hh"] * MM + 2.0
        nw = max(4.0, node_map[nid]["hw"] * 2 * MM - 6.0)
        L.append(f'  <rect id="enc-{C.sha8(nid)}" data-entity="{esc(nid)}" data-src="{esc(es["ref"])}" '
                 f'data-value="{fnum_str(es["val"])}" x="{f2(nx0)}" y="{f2(ny0)}" width="{f2(nw)}" height="4.0" '
                 f'rx="2" fill="{esc(es["color"])}" opacity="0.95"/>\n')
    L.append('</g>\n')

    # ---------------------------------------------------------------- 4. edge overlays & PTM badges (top layer!)
    L.append('<g id="edge-overlays">\n')
    L.extend(overlay_lines)
    L.append('</g>\n')

    # ---------------------------------------------------------------- 5. legend
    if show_legend:
        lx = f2((W - lw_mm - 6.0) * MM)
        ly = f2((lay["bands"][0]["y0"] if lay.get("bands") else lay.get("top_pad_mm", 8.0)) * MM)
        lw_px = f2(lw_mm * MM)
        L.append('<g id="legend">\n')
        L.append(f'  <rect id="legend-box" x="{lx}" y="{ly}" width="{lw_px}" height="{f2(lh_px)}" fill="#FFFFFF" stroke="#CBD5E1" stroke-width="1.1" rx="8"/>\n')
        L.append(f'  <text id="legend-title" x="{f2(lx + 10)}" y="{f2(ly + 16)}" font-size="10.5" font-weight="bold" fill="#1E293B" font-family="{esc(font_sans)}">Legend</text>\n')
        L.append(f'  <line x1="{f2(lx + 10)}" y1="{f2(ly + 21)}" x2="{f2(lx + lw_px - 10)}" y2="{f2(ly + 21)}" stroke="#E2E8F0" stroke-width="0.9"/>\n')
        yy = ly + legend_header_px + 10.0
        x_a, x_b = lx + 10.0, lx + 34.0
        for typ in used_types:
            e_info = EDGE_TYPES[typ]
            dash_attr = ' stroke-dasharray="5 4"' if e_info["line"] == "dashed" else ""
            col = OKABE["crimson"] if typ == "inhibit" else (OKABE["muted"] if typ == "putative" else OKABE["slate"])
            L.append(f'  <line id="le-{C.sha8("edge-" + typ)}" data-legend-for="{esc(typ)}" x1="{f2(x_a)}" y1="{f2(yy)}" x2="{f2(x_b)}" y2="{f2(yy)}" '
                     f'stroke="{col}" stroke-width="1.6"{dash_attr}/>\n')
            if typ in ("activate", "translocate"):
                L.append(f'  <path d="{arrow_points((x_b + 1.0, yy), 0, 6.5)}" fill="{col}"/>\n')
            elif typ == "inhibit":
                L.append(f'  <path d="{tbar_points((x_b, yy), 0, 5.5)}" stroke="{col}" stroke-width="2.2" stroke-linecap="round" fill="none"/>\n')
            elif typ in ("phosphorylate", "dephosphorylate", "ubiquitinate"):
                tag = {"phosphorylate": "P", "dephosphorylate": "-P", "ubiquitinate": "Ub"}[typ]
                L.append(f'  <circle cx="{f2(x_b - 2)}" cy="{f2(yy)}" r="3.4" fill="{col}"/>\n')
                L.append(f'  <text x="{f2(x_b - 2)}" y="{f2(yy - 5)}" text-anchor="middle" font-size="6.8" font-weight="bold" font-style="italic" fill="{col}" font-family="{esc(font_sans)}">{tag}</text>\n')
            elif typ == "recruit":
                L.append(f'  <path d="M {f2(x_b - 6)} {f2(yy - 3.2)} L {f2(x_b)} {f2(yy)} L {f2(x_b - 6)} {f2(yy + 3.2)}" fill="none" stroke="{col}" stroke-width="1.5"/>\n')
            elif typ in ("catalyze", "express"):
                L.append(f'  <circle cx="{f2(x_b - 2)}" cy="{f2(yy)}" r="3.3" fill="#FFFFFF" stroke="{col}" stroke-width="1.4"/>\n')
            elif typ == "putative":
                L.append(f'  <text x="{f2((x_a + x_b) / 2)}" y="{f2(yy - 3)}" text-anchor="middle" font-size="9" font-weight="bold" fill="{col}" font-family="{esc(font_sans)}">?</text>\n')
            meaning = e_info["meaning"]
            L.append(f'  <text id="le-{C.sha8("edge-" + typ)}-t" x="{f2(x_b + 8)}" y="{f2(yy + 3.0)}" font-size="8.5" fill="#1E293B" font-family="{esc(_ff(meaning))}">{esc(meaning)}</text>\n')
            yy += legend_row_px
        for s in scale_legend:
            yy += 4.0
            lbl = str(s["label"])
            L.append(f'  <text x="{f2(x_a)}" y="{f2(yy + 2)}" font-size="8.5" font-weight="600" fill="#1E293B" font-family="{esc(_ff(lbl))}">{esc(lbl)}</text>\n')
            bar_w = min(130.0, lw_px - 22.0)
            L.append(f'  <rect x="{f2(x_a)}" y="{f2(yy + 6)}" width="{f2(bar_w)}" height="9" rx="2" fill="url(#{s["grad_id"]})" stroke="#94A3B8" stroke-width="0.7"/>\n')
            L.append(f'  <text x="{f2(x_a)}" y="{f2(yy + 25)}" text-anchor="start" font-size="7.8" fill="#475569" font-family="{esc(font_sans)}">{esc(_fmt_tick(s["low"]))}</text>\n')
            if s["low"] < 0 < s["high"]:
                zero_x = x_a + bar_w * (0.0 - s["low"]) / (s["high"] - s["low"])
                L.append(f'  <text x="{f2(zero_x)}" y="{f2(yy + 25)}" text-anchor="middle" font-size="7.8" fill="#475569" font-family="{esc(font_sans)}">0</text>\n')
            L.append(f'  <text x="{f2(x_a + bar_w)}" y="{f2(yy + 25)}" text-anchor="end" font-size="7.8" fill="#475569" font-family="{esc(font_sans)}">{esc(_fmt_tick(s["high"]))}</text>\n')
            yy += enc_block_px
        L.append('</g>\n')

    # ---------------------------------------------------------------- 6. charts
    if charts:
        L.append('<g id="charts">\n')
        L.extend(chart_reports["svg_lines"])
        L.append('</g>\n')

    # ---------------------------------------------------------------- 7. title (pixel-centered in safe zone!)
    if fig.get("title"):
        t_txt = norm_label(str(fig["title"]))
        t_size = 13.5
        if _text_width_px(t_txt, t_size) > canvas_w_px - 24.0:
            t_size = max(10.0, t_size * (canvas_w_px - 24.0) / max(1.0, _text_width_px(t_txt, t_size)))
        L.append(f'<text id="figure-title" x="{f2(W * MM / 2.0)}" y="{f2(9.5 * MM)}" text-anchor="middle" font-size="{f2(t_size)}" '
                 f'font-weight="bold" fill="#0F172A" font-family="{esc(_ff(t_txt))}">{esc(t_txt)}</text>\n')

    L.append('</svg>\n')
    svg = "\n".join(L)
    out_path.write_text(svg, encoding="utf-8")
    return {
        "svg": str(out_path), "sha256": hashlib.sha256(svg.encode("utf-8")).hexdigest(),
        "nodes": node_map, "edges": edge_map, "changes": changes, "hard": hard,
        "width_mm": W, "height_mm": H_final, "scale_legend": scale_legend,
        "encoding_missing": encoding_missing, "chart_reports": chart_reports,
        "layers": {"compartments": len(lay["bands"]), "edges": len(edge_map),
                   "nodes": len(node_map), "legend": len(used_types), "charts": len(charts)},
    }


# --------------------------------------------------------------------------- charts
def _num(raw: Any) -> Optional[float]:
    """Strict numeric parse: float() first, then tolerant cleanup; preserves scientific notation."""
    if raw is None or isinstance(raw, bool):
        return None
    if isinstance(raw, (int, float)):
        v = float(raw)
        return None if (math.isnan(v) or math.isinf(v)) else v
    s = str(raw).strip().replace(",", "")
    if not s or s.lower() in ("na", "n/a", "nan", "null", "none", "-", "--"):
        return None
    try:
        v = float(s)
        return None if (math.isnan(v) or math.isinf(v)) else v
    except Exception:
        pass
    m = re.match(r"^[^0-9\-+.]*([-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?)", s)
    if not m:
        return None
    try:
        v = float(m.group(1))
        return None if (math.isnan(v) or math.isinf(v)) else v
    except Exception:
        return None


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
        pad = max(1.0, abs(lo) * 0.15)
        return lo - pad, hi + pad
    pad = (hi - lo) * 0.14
    return (lo - pad if lo < 0 else 0.0), (hi + pad if hi > 0 else 0.0)


def _nice_ticks(lo: float, hi: float, target_n: int = 5) -> List[float]:
    span = hi - lo
    if span <= 0:
        return [lo]
    raw_step = span / max(2, target_n - 1)
    mag = 10.0 ** math.floor(math.log10(raw_step))
    norm = raw_step / mag
    if norm <= 1.2:
        step = 1.0 * mag
    elif norm <= 2.2:
        step = 2.0 * mag
    elif norm <= 5.5:
        step = 5.0 * mag
    else:
        step = 10.0 * mag
    start = math.ceil(lo / step - 1e-9) * step
    ticks = []
    v = start
    guard = 0
    while v <= hi + step * 1e-6 and guard < 20:
        ticks.append(0.0 if abs(v) < step * 1e-9 else round(v, 12))
        v += step
        guard += 1
    if not ticks:
        ticks = [lo, hi]
    return ticks


def build_charts(charts: List[Dict[str, Any]], extras: Dict[str, Any], font_cjk: str, font_sans: str,
                 auto_y: Optional[float] = None, max_x: Optional[float] = None) -> Dict[str, Any]:
    """Publication charts (bar/dot/line/heatmap) with Y-axis ticks, 0 baseline, value labels,
    per-mark source cells, full float precision, and a geometry report."""
    lines: List[str] = []
    reports: List[Dict[str, Any]] = []
    max_y: Optional[float] = None

    def _ff(txt: str) -> str:
        return font_cjk if C.has_cjk(str(txt or "")) else font_sans

    cur_auto_y = auto_y
    for ci, ch in enumerate(charts):
        cid = str(ch.get("id") or f"chart{ci + 1}")
        typ = str(ch.get("type") or "bar")
        px = float(ch.get("x_mm", 6.0))
        if cur_auto_y is not None:
            py = max(float(ch.get("y_mm", 0.0) or 0.0), float(cur_auto_y))
        else:
            py = float(ch.get("y_mm", 10.0))
        pw = max(62.0, float(ch.get("width_mm", 96.0)))
        if max_x and px + pw > max_x:
            pw = max(56.0, max_x - px)
        ph = max(42.0, float(ch.get("height_mm", 44.0)))
        cur_auto_y = py + ph + 6.0
        max_y = max(max_y or 0.0, py + ph)

        bx, by = px * MM, py * MM
        bw_px, bh_px = pw * MM, ph * MM
        lines.append(f'<g id="chart-{C.sha8(cid)}" data-chart="{esc(cid)}">\n')
        lines.append(f'  <rect x="{f2(bx)}" y="{f2(by)}" width="{f2(bw_px)}" height="{f2(bh_px)}" fill="#FFFFFF" stroke="#CBD5E1" stroke-width="1" rx="6"/>\n')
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
                lines.append(f'  <text x="{f2(bx + 10)}" y="{f2(by + 18)}" font-size="8.5" fill="#B33" font-family="{esc(font_sans)}">no data resolved for {esc(cid)}</text>\n')
                lines.append('</g>\n')
                reports.append(rep)
                continue

            n_s = len(series)
            has_ylabel = bool(str(ch.get("y_label") or "").strip())
            left_pad = 48.0 if has_ylabel else 36.0
            right_pad = 12.0
            top_pad = 24.0
            bot_pad = 30.0 if ch.get("x_label") else 20.0
            x0, x1 = bx + left_pad, bx + bw_px - right_pad
            y0, y1 = by + top_pad, by + bh_px - bot_pad

            all_vals = [v for sd in svals for v in sd.values() if v is not None]
            lo, hi = _auto_range(all_vals)
            explicit_ymin = _num(ch.get("ymin")) if ch.get("ymin") is not None else None
            explicit_ymax = _num(ch.get("ymax")) if ch.get("ymax") is not None else None
            if explicit_ymin is not None:
                lo = explicit_ymin
            if explicit_ymax is not None:
                hi = explicit_ymax
            if all_vals:
                dmin, dmax = min(all_vals), max(all_vals)
                if dmin < lo or dmax > hi:
                    lo, hi = min(lo, dmin), max(hi, dmax)
                    rep["range_extended"] = True
                # Add a small padding above max / below min so bar value labels stay inside plot area
                if hi > lo:
                    if explicit_ymax is None and dmax > 0 and hi < dmax + (hi - lo) * 0.12:
                        hi = dmax + (hi - lo) * 0.15
                    if explicit_ymin is None and dmin < 0 and lo > dmin - (hi - lo) * 0.12:
                        lo = dmin - (hi - lo) * 0.15
            yspan = max(1e-12, hi - lo)
            ybase = y1 - (y1 - y0) * (0.0 - lo) / yspan
            ybase = min(max(ybase, y0), y1)
            # Store FULL float precision in scale so small decimals (0.003 / 0.004) reconcile cleanly
            rep["scale"] = {"ymin": float(lo), "ymax": float(hi),
                            "ybase_px": round(ybase, 4), "y0_px": round(y0, 4), "y1_px": round(y1, 4)}

            # Series legend row (adaptive spacing so names never collide)
            lx_c = x0
            for si, s in enumerate(series):
                name = str(s.get("name") or f"series{si + 1}")
                col = str(s.get("color") or OKABE["blue"])
                lines.append(f'  <rect x="{f2(lx_c)}" y="{f2(by + 7)}" width="8.5" height="8.5" rx="1.5" fill="{esc(col)}" stroke="#334155" stroke-width="0.5"/>\n')
                lines.append(f'  <text x="{f2(lx_c + 11.5)}" y="{f2(by + 14)}" font-size="8" font-weight="600" fill="#1E293B" font-family="{esc(_ff(name))}" data-series-label="{esc(name)}">{esc(name)}</text>\n')
                lx_c += 22.0 + _text_width_px(name, 8.0)

            # Y-axis spine, ticks & gridlines
            lines.append(f'  <line x1="{f2(x0)}" y1="{f2(y0)}" x2="{f2(x0)}" y2="{f2(y1)}" stroke="#475569" stroke-width="0.9" data-axis="y"/>\n')
            for tv in _nice_ticks(lo, hi, target_n=5):
                if tv < lo - yspan * 1e-6 or tv > hi + yspan * 1e-6:
                    continue
                yt = y1 - (y1 - y0) * ((tv - lo) / yspan)
                lines.append(f'  <line x1="{f2(x0 - 3.5)}" y1="{f2(yt)}" x2="{f2(x0)}" y2="{f2(yt)}" stroke="#475569" stroke-width="0.8"/>\n')
                if abs(tv) > 1e-12:
                    lines.append(f'  <line x1="{f2(x0)}" y1="{f2(yt)}" x2="{f2(x1)}" y2="{f2(yt)}" stroke="#E2E8F0" stroke-width="0.6" stroke-dasharray="2 2"/>\n')
                lines.append(f'  <text x="{f2(x0 - 5.5)}" y="{f2(yt + 2.8)}" text-anchor="end" font-size="7.5" fill="#475569" font-family="{esc(font_sans)}">{esc(_fmt_tick(tv))}</text>\n')

            # Zero baseline
            lines.append(f'  <line x1="{f2(x0)}" y1="{f2(ybase)}" x2="{f2(x1)}" y2="{f2(ybase)}" stroke="#1E293B" stroke-width="1.0" data-axis="y0"/>\n')

            # Bars / dots + crisp numeric value labels
            cat_w = (x1 - x0) / max(1, len(cats))
            for si, sd in enumerate(svals):
                s = series[si]
                col = str(s.get("color") or OKABE["blue"])
                for k, val in sd.items():
                    if val is None:
                        continue
                    kk = cats.index(k) if k in cats else 0
                    cxx = x0 + kk * cat_w + (si + 0.5) * cat_w / n_s
                    yv = y1 - (y1 - y0) * ((val - lo) / yspan)
                    v_str = fnum_str(val)
                    v_lbl = _fmt_tick(val)
                    if typ == "bar":
                        bar_w = min(28.0, cat_w / n_s * 0.72)
                        top = min(yv, ybase)
                        hpx = max(0.0, abs(ybase - yv))
                        lines.append(
                            f'  <rect id="m-{C.sha8(cid + str(k) + str(si))}" data-src="{esc(str(s.get("data", {}).get(k)))}" '
                            f'data-value="{esc(v_str)}" data-series="{esc(s.get("name") or si)}" '
                            f'x="{f2(cxx - bar_w / 2)}" y="{f2(top)}" width="{f2(bar_w)}" height="{f2(hpx)}" '
                            f'fill="{esc(col)}" stroke="#1E293B" stroke-width="0.5"/>\n'
                        )
                        # Place numeric label inside tall bar (white) or just outside short bar (dark)
                        if hpx >= 14.0:
                            ly_v = (top + 10.5) if val >= 0 else (top + hpx - 3.5)
                            lines.append(f'  <text x="{f2(cxx)}" y="{f2(ly_v)}" text-anchor="middle" font-size="7.5" font-weight="600" fill="#FFFFFF" font-family="{esc(font_sans)}">{esc(v_lbl)}</text>\n')
                        else:
                            ly_v = (top - 2.5) if val >= 0 else (top + hpx + 8.0)
                            ly_v = max(y0 + 7.0, min(y1 - 1.0, ly_v))
                            lines.append(f'  <text x="{f2(cxx)}" y="{f2(ly_v)}" text-anchor="middle" font-size="7.2" font-weight="600" fill="#1E293B" font-family="{esc(font_sans)}">{esc(v_lbl)}</text>\n')
                        rep["marks"].append({"src": s.get("data", {}).get(k), "cat": k, "series": s.get("name"),
                                             "value": float(val), "x": f2(cxx - bar_w / 2), "y": f2(top), "w": f2(bar_w), "h": f2(hpx)})
                    else:
                        lines.append(
                            f'  <circle id="m-{C.sha8(cid + str(k) + str(si))}" data-src="{esc(str(s.get("data", {}).get(k)))}" '
                            f'data-value="{esc(v_str)}" data-series="{esc(s.get("name") or si)}" '
                            f'cx="{f2(cxx)}" cy="{f2(yv)}" r="3.2" fill="{esc(col)}" stroke="#1E293B" stroke-width="0.6"/>\n'
                        )
                        ly_v = max(y0 + 7.0, yv - 5.5)
                        lines.append(f'  <text x="{f2(cxx)}" y="{f2(ly_v)}" text-anchor="middle" font-size="7.2" fill="#1E293B" font-family="{esc(font_sans)}">{esc(v_lbl)}</text>\n')
                        rep["marks"].append({"src": s.get("data", {}).get(k), "cat": k, "series": s.get("name"),
                                             "value": float(val), "cx": f2(cxx), "cy": f2(yv)})

            # Category ticks & axis labels (well spaced, never colliding with border)
            for k, cat in enumerate(cats):
                lines.append(f'  <text x="{f2(x0 + (k + 0.5) * cat_w)}" y="{f2(y1 + 12)}" text-anchor="middle" font-size="8.2" font-weight="600" fill="#1E293B" font-family="{esc(_ff(cat))}">{esc(cat)}</text>\n')
            if ch.get("x_label"):
                xl = str(ch["x_label"])
                lines.append(f'  <text x="{f2((x0 + x1) / 2)}" y="{f2(y1 + 24)}" text-anchor="middle" font-size="8.2" fill="#475569" font-family="{esc(_ff(xl))}">{esc(xl)}</text>\n')
            if has_ylabel:
                yl = str(ch["y_label"])
                yx = bx + 11.5
                yy_mid = (y0 + y1) / 2.0
                lines.append(f'  <text x="{f2(yx)}" y="{f2(yy_mid)}" text-anchor="middle" font-size="8.2" fill="#334155" '
                             f'transform="rotate(-90 {f2(yx)} {f2(yy_mid)})" font-family="{esc(_ff(yl))}">{esc(yl)}</text>\n')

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
                pad_l, pad_t, pad_r, pad_b = 10.0, 16.0, 10.0, 12.0
                grid_w = max(20.0, bw_px - pad_l - pad_r)
                grid_h = max(20.0, bh_px - pad_t - pad_b)
                cw = grid_w / max(1, ncols)
                chh = grid_h / max(1, nrows)
                sheet_prefix = str(matrix).split("!", 1)[0] if (matrix and "!" in str(matrix)) else ""
                for i, r in enumerate(rows):
                    v = _num(r.get("raw"))
                    tbl = r.get("table") or sheet_prefix
                    src = f"{tbl}!{r['cell']}" if tbl else str(r["cell"])
                    rx_c = bx + pad_l + (i % ncols) * cw
                    ry_c = by + pad_t + (i // ncols) * chh
                    if v is None:
                        lines.append(f'  <rect id="m-{C.sha8(cid + r["cell"])}" data-src="{esc(src)}" data-missing="true" '
                                     f'x="{f2(rx_c)}" y="{f2(ry_c)}" width="{f2(cw)}" height="{f2(chh)}" fill="#E2E8F0" stroke="#FFF" stroke-width="0.8"/>\n')
                        rep["marks"].append({"src": src, "cell": r["cell"], "value": None, "missing": True})
                        continue
                    t = 0.0 if hi == lo else min(1.0, max(0.0, (v - lo) / (hi - lo)))
                    col = _interp_hex(stops, t)
                    lines.append(f'  <rect id="m-{C.sha8(cid + r["cell"])}" data-src="{esc(src)}" data-value="{esc(fnum_str(v))}" '
                                 f'x="{f2(rx_c)}" y="{f2(ry_c)}" width="{f2(cw)}" height="{f2(chh)}" fill="{col}" stroke="#FFF" stroke-width="0.8"/>\n')
                    if cw >= 20 and chh >= 12:
                        tcol = "#FFFFFF" if t > 0.65 else "#1E293B"
                        lines.append(f'  <text x="{f2(rx_c + cw / 2)}" y="{f2(ry_c + chh / 2 + 2.8)}" text-anchor="middle" font-size="7.5" fill="{tcol}" font-family="{esc(font_sans)}">{esc(_fmt_tick(v))}</text>\n')
                    rep["marks"].append({"src": src, "cell": r["cell"], "value": float(v)})
                rep["scale"] = {"lo": float(lo), "hi": float(hi), "colors": stops}
            else:
                lines.append(f'  <text x="{f2(bx + 10)}" y="{f2(by + 18)}" font-size="8.5" fill="#B33" font-family="{esc(font_sans)}">matrix {esc(str(matrix))} not resolved</text>\n')

        elif typ == "line":
            series = [s for s in (ch.get("series") or []) if isinstance(s, dict)]
            has_ylabel = bool(str(ch.get("y_label") or "").strip())
            left_pad = 48.0 if has_ylabel else 36.0
            x0, x1 = bx + left_pad, bx + bw_px - 12.0
            y0, y1 = by + 24.0, by + bh_px - (28.0 if ch.get("x_label") else 20.0)
            resolved_series: List[List[Tuple[Optional[float], Optional[float], str]]] = []
            xs_all: List[float] = []
            ys_all: List[float] = []
            for s in series:
                s_pts: List[Tuple[Optional[float], Optional[float], str]] = []
                for xr, yr in zip(s.get("x") or [], s.get("y") or []):
                    if isinstance(xr, str) and "!" in xr:
                        xrows = extras.get("cell_rows", {}).get(xr)
                        xv = _num(xrows[0].get("raw")) if xrows else None
                    else:
                        xv = _num(xr)
                    if isinstance(yr, str) and "!" in yr:
                        yrows = extras.get("cell_rows", {}).get(yr)
                        yv = _num(yrows[0].get("raw")) if yrows else None
                    else:
                        yv = _num(yr)
                    s_pts.append((xv, yv, str(yr)))
                    if xv is not None and yv is not None:
                        xs_all.append(xv)
                        ys_all.append(yv)
                resolved_series.append(s_pts)
            xlo, xhi = (min(xs_all), max(xs_all)) if xs_all else (0.0, 1.0)
            if xlo == xhi:
                xlo, xhi = xlo - 1.0, xhi + 1.0
            ylo, yhi = _auto_range(ys_all) if ys_all else (0.0, 1.0)
            # Axes & ticks
            lines.append(f'  <line x1="{f2(x0)}" y1="{f2(y0)}" x2="{f2(x0)}" y2="{f2(y1)}" stroke="#475569" stroke-width="0.9"/>\n')
            lines.append(f'  <line x1="{f2(x0)}" y1="{f2(y1)}" x2="{f2(x1)}" y2="{f2(y1)}" stroke="#475569" stroke-width="0.9"/>\n')
            for tv in _nice_ticks(ylo, yhi, 4):
                if ylo - 1e-9 <= tv <= yhi + 1e-9:
                    yt = y1 - (y1 - y0) * ((tv - ylo) / max(1e-12, yhi - ylo))
                    lines.append(f'  <text x="{f2(x0 - 5)}" y="{f2(yt + 2.8)}" text-anchor="end" font-size="7.5" fill="#475569" font-family="{esc(font_sans)}">{esc(_fmt_tick(tv))}</text>\n')
            for tv in _nice_ticks(xlo, xhi, 4):
                if xlo - 1e-9 <= tv <= xhi + 1e-9:
                    xt = x0 + (x1 - x0) * ((tv - xlo) / max(1e-12, xhi - xlo))
                    lines.append(f'  <text x="{f2(xt)}" y="{f2(y1 + 11)}" text-anchor="middle" font-size="7.5" fill="#475569" font-family="{esc(font_sans)}">{esc(_fmt_tick(tv))}</text>\n')
            # Series legend
            lx_c = x0
            for si, s in enumerate(series):
                name = str(s.get("name") or f"series{si + 1}")
                col = str(s.get("color") or OKABE["green"])
                lines.append(f'  <line x1="{f2(lx_c)}" y1="{f2(by + 11)}" x2="{f2(lx_c + 12)}" y2="{f2(by + 11)}" stroke="{esc(col)}" stroke-width="1.8"/>\n')
                lines.append(f'  <text x="{f2(lx_c + 15)}" y="{f2(by + 14)}" font-size="8" font-weight="600" fill="#1E293B" font-family="{esc(_ff(name))}">{esc(name)}</text>\n')
                lx_c += 26.0 + _text_width_px(name, 8.0)

            for si, (s, s_pts) in enumerate(zip(series, resolved_series)):
                col = str(s.get("color") or OKABE["green"])
                valid_pts: List[Tuple[float, float, str, float]] = []
                # Split path segments across missing values so missing middle points are never bridged falsely or mis-bound!
                seg_cmds: List[str] = []
                in_seg = False
                for xv, yv, yr_ref in s_pts:
                    if xv is None or yv is None:
                        in_seg = False
                        continue
                    px_x = x0 + (xv - xlo) / max(1e-12, xhi - xlo) * (x1 - x0)
                    px_y = y1 - (yv - ylo) / max(1e-12, yhi - ylo) * (y1 - y0)
                    valid_pts.append((px_x, px_y, yr_ref, yv))
                    seg_cmds.append(f"{'L' if in_seg else 'M'} {f2(px_x)} {f2(px_y)}")
                    in_seg = True
                if seg_cmds:
                    lines.append(f'  <path id="m-{C.sha8(cid + "-line" + str(si))}" data-series="{esc(s.get("name") or si)}" d="{" ".join(seg_cmds)}" fill="none" stroke="{esc(col)}" stroke-width="1.6"/>\n')
                for pi, (px_x, px_y, yr_ref, yv) in enumerate(valid_pts):
                    lines.append(
                        f'  <circle id="m-{C.sha8(cid + "-" + str(si) + "-" + str(pi) + "-" + yr_ref)}" '
                        f'data-src="{esc(yr_ref)}" data-value="{esc(fnum_str(yv))}" data-series="{esc(s.get("name") or si)}" '
                        f'cx="{f2(px_x)}" cy="{f2(px_y)}" r="2.8" fill="{esc(col)}" stroke="#FFFFFF" stroke-width="0.6"/>\n'
                    )
                    rep["marks"].append({"src": yr_ref, "series": s.get("name"), "value": float(yv), "cx": f2(px_x), "cy": f2(px_y)})
            rep["scale"] = {"xmin": float(xlo), "xmax": float(xhi), "ymin": float(ylo), "ymax": float(yhi),
                            "y0_px": round(y0, 4), "y1_px": round(y1, 4)}
            if ch.get("x_label"):
                xl = str(ch["x_label"])
                lines.append(f'  <text x="{f2((x0 + x1) / 2)}" y="{f2(y1 + 22)}" text-anchor="middle" font-size="8.2" fill="#475569" font-family="{esc(_ff(xl))}">{esc(xl)}</text>\n')
            if has_ylabel:
                yl = str(ch["y_label"])
                yx, yy_mid = bx + 11.5, (y0 + y1) / 2.0
                lines.append(f'  <text x="{f2(yx)}" y="{f2(yy_mid)}" text-anchor="middle" font-size="8.2" fill="#334155" '
                             f'transform="rotate(-90 {f2(yx)} {f2(yy_mid)})" font-family="{esc(_ff(yl))}">{esc(yl)}</text>\n')

        lines.append('</g>\n')
        reports.append(rep)
    return {"svg_lines": lines, "reports": reports, "max_y": max_y}


# --------------------------------------------------------------------------- read-back & geometry checks
def _full_el_text(el: Any) -> str:
    return "".join(el.itertext())


def _sample_svg_path_points(d: str) -> List[Tuple[float, float]]:
    """Parse M/L/Q/C path commands into dense polyline points for accurate intersection/endpoint checks."""
    tokens = re.findall(r"[MLQCZmlqcz]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?", d or "")
    pts: List[Tuple[float, float]] = []
    i = 0
    cmd = ""
    cur = (0.0, 0.0)
    while i < len(tokens):
        if tokens[i].isalpha():
            cmd = tokens[i]
            i += 1
            if cmd in ("Z", "z") and pts:
                pts.append(pts[0])
            continue
        if cmd in ("M", "L") and i + 1 < len(tokens):
            cur = (float(tokens[i]), float(tokens[i + 1]))
            pts.append(cur)
            i += 2
            if cmd == "M":
                cmd = "L"
        elif cmd == "Q" and i + 3 < len(tokens):
            x1, y1, x2, y2 = float(tokens[i]), float(tokens[i + 1]), float(tokens[i + 2]), float(tokens[i + 3])
            p0 = cur
            for s in (0.25, 0.5, 0.75, 1.0):
                mt = 1.0 - s
                pts.append((mt * mt * p0[0] + 2 * mt * s * x1 + s * s * x2,
                            mt * mt * p0[1] + 2 * mt * s * y1 + s * s * y2))
            cur = (x2, y2)
            i += 4
        elif cmd == "C" and i + 5 < len(tokens):
            x1, y1, x2, y2, x3, y3 = [float(tokens[i + k]) for k in range(6)]
            p0 = cur
            for s in (0.2, 0.4, 0.6, 0.8, 1.0):
                mt = 1.0 - s
                pts.append((mt**3 * p0[0] + 3 * mt**2 * s * x1 + 3 * mt * s**2 * x2 + s**3 * x3,
                            mt**3 * p0[1] + 3 * mt**2 * s * y1 + 3 * mt * s**2 * y2 + s**3 * y3))
            cur = (x3, y3)
            i += 6
        else:
            i += 1
    return pts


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
                    nodes[-1]["label"] = _full_el_text(c).strip()
        elif tag == "path" and att.get("data-relation"):
            edges.append({"id": att.get("id"), "from": att.get("data-from"), "to": att.get("data-to"),
                          "type": att.get("data-type"), "src": att.get("data-src"), "d": att.get("d")})
        elif tag == "text":
            in_node = False
            in_chart = False
            in_mod = False
            anc = parent_map.get(el)
            while anc is not None:
                aid = str(anc.attrib.get("id") or "")
                if anc.attrib.get("data-entity"):
                    in_node = True
                if aid.endswith("-mod"):
                    in_mod = True
                if anc.attrib.get("data-chart") or aid == "charts":
                    in_chart = True
                anc = parent_map.get(anc)
            texts.append({
                "id": att.get("id"), "x": _f(att.get("x")), "y": _f(att.get("y")),
                "size": _f(att.get("font-size"), 11), "anchor": att.get("text-anchor") or "start",
                "transform": att.get("transform") or "", "text": _full_el_text(el).strip(),
                "italic": att.get("font-style") == "italic",
                "in_node": in_node, "in_chart": in_chart, "in_mod": in_mod,
            })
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
    outlined = bool(root.find(".//{*}path") is not None) and len(texts) == 0 and _defs_have_glyph_paths(path)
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
    txt = str(t.get("text") or "")
    sz = float(t.get("size", 11))
    w = _text_width_px(txt, sz)
    h = sz * 1.12
    x, y = float(t.get("x", 0)), float(t.get("y", 0))
    if "rotate(-90" in str(t.get("transform") or ""):
        return {"x0": x - h / 2.0, "y0": y - w / 2.0, "x1": x + h / 2.0, "y1": y + w / 2.0}
    anc = str(t.get("anchor") or "start")
    if anc == "middle":
        x0, x1 = x - w / 2.0, x + w / 2.0
    elif anc == "end":
        x0, x1 = x - w, x
    else:
        x0, x1 = x, x + w
    return {"x0": x0, "y0": y - h + 2.0, "x1": x1, "y1": y + 2.0}


def overlaps(a: Dict[str, float], b: Dict[str, float]) -> bool:
    return a["x0"] < b["x1"] and b["x0"] < a["x1"] and a["y0"] < b["y1"] and b["y0"] < a["y1"]


def geometry_checks(parsed: Dict[str, Any], spec: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Strict, honest read-back geometry checks (zero blindfold exemptions):
    1. Pairwise node-node collisions
    2. Canvas bounds for all text elements (title, legend, edge labels, chart labels) & compartments
    3. Text-node overlap for all non-in-node texts (including edge labels)
    4. Edge pass-through across non-endpoint node interiors
    5. Compartment containment & edge endpoint fidelity
    """
    warns: List[Dict[str, Any]] = []
    nodes = parsed["nodes"]
    canvas_w = float((parsed.get("canvas") or {}).get("width") or 0.0)
    canvas_h = float((parsed.get("canvas") or {}).get("height") or 0.0)

    boxes = []
    for n in nodes:
        if "x" in n:
            boxes.append({"id": n.get("id"), "entity": n.get("entity"),
                          "x0": n["x"], "y0": n["y"], "x1": n["x"] + n.get("w", 0), "y1": n["y"] + n.get("h", 0)})

    # 1. Node-node collisions
    for i in range(len(boxes)):
        for j in range(i + 1, len(boxes)):
            if overlaps(boxes[i], boxes[j]):
                warns.append({"code": "NODE_OVERLAP",
                              "where": f"{boxes[i]['entity']} vs {boxes[j]['entity']}",
                              "detail": f"node '{boxes[i]['entity']}' overlaps node '{boxes[j]['entity']}'"})

    # 2. All text elements: canvas bounds & non-node text vs node boxes
    for t in parsed["texts"]:
        if not t.get("text"):
            continue
        tb = text_bbox(t)
        if canvas_w > 0 and canvas_h > 0:
            if tb["x0"] < -1.0 or tb["x1"] > canvas_w + 1.0 or tb["y0"] < -1.0 or tb["y1"] > canvas_h + 1.0:
                warns.append({"code": "TEXT_OUT_OF_BOUNDS",
                              "where": f"text {t.get('id') or t.get('text', '')[:20]}",
                              "detail": f"'{t.get('text')[:30]}' bbox ({tb['x0']:.0f},{tb['y0']:.0f})-({tb['x1']:.0f},{tb['y1']:.0f}) exceeds canvas {canvas_w:.0f}x{canvas_h:.0f}"})
        if t.get("in_node") or t.get("in_mod"):
            continue
        for b in boxes:
            if overlaps(tb, b):
                warns.append({"code": "TEXT_OVERLAP",
                              "where": f"text {t.get('id') or t.get('text', '')[:20]}",
                              "detail": f"'{t.get('text')[:30]}' overlaps node {b.get('entity')}"})

    # 3. Compartment containment
    for n in nodes:
        zone = n.get("compartment")
        if not zone:
            continue
        c = next((c for c in parsed["compartments"] if c["zone"] == zone), None)
        if c and "x" in n:
            cx = n["x"] + n.get("w", 0) / 2.0
            cy = n["y"] + n.get("h", 0) / 2.0
            if not (c["x"] - 2 <= cx <= c["x"] + c["w"] + 2 and c["y"] - 2 <= cy <= c["y"] + c["h"] + 2):
                warns.append({"code": "COMPARTMENT_MISPLACED", "where": f"node {n.get('entity')}",
                              "detail": f"node centre ({cx:.0f},{cy:.0f}) outside compartment '{zone}'"})

    # 4. Edge endpoints & edge-through-node pass-through detection
    for e in parsed["edges"]:
        d = e.get("d") or ""
        pts = _sample_svg_path_points(d)
        if len(pts) < 2:
            warns.append({"code": "EDGE_GEOMETRY", "where": f"edge {e.get('id')}", "detail": "path has fewer than 2 points"})
            continue
        if len(pts) == 2 and math.hypot(pts[1][0] - pts[0][0], pts[1][1] - pts[0][1]) < 1.0:
            warns.append({"code": "EDGE_GEOMETRY", "where": f"edge {e.get('id')}", "detail": "zero-length edge path"})
            continue
        ex, ey = pts[-1]
        tgt = next((b for b in boxes if b["entity"] == e.get("to")), None)
        if tgt:
            dist = max(0.0, tgt["x0"] - ex, ex - tgt["x1"], tgt["y0"] - ey, ey - tgt["y1"])
            if dist > 6.0:
                warns.append({"code": "EDGE_ENDPOINT_OFF", "where": f"edge {e.get('id')} -> {e.get('to')}",
                              "detail": f"endpoint ({ex:.0f},{ey:.0f}) is {dist:.0f}px outside the target box"})
        # Check pass-through across any non-endpoint node interior
        for b in boxes:
            if b["entity"] in (e.get("from"), e.get("to")):
                continue
            ix0, iy0, ix1, iy1 = b["x0"] + 2.0, b["y0"] + 2.0, b["x1"] - 2.0, b["y1"] - 2.0
            if ix0 >= ix1 or iy0 >= iy1:
                continue
            for si in range(len(pts) - 1):
                if _seg_intersects_aabb(pts[si], pts[si + 1], ix0, iy0, ix1, iy1):
                    warns.append({"code": "EDGE_CROSSES_NODE",
                                  "where": f"edge {e.get('from')}->{e.get('to')}",
                                  "detail": f"edge passes through unrelated node '{b['entity']}'"})
                    break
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
    for p in (pdf_out, png_out):
        try:
            p.unlink()
        except Exception:
            pass

    # --- vector PDF: chromium (real text + CoreText/fontconfig CJK) > fitz > cairosvg > rsvg > inkscape > soffice
    chrom = _chromium_bin()
    if chrom:
        prof = tempfile.mkdtemp(prefix="pwchrom-")
        env = dict(os.environ)
        env["HOME"] = prof
        code, _, err = _run_tool([chrom, "--headless=new", "--disable-gpu", "--no-sandbox", "--no-pdf-header-footer",
                                  "--disable-crash-reporter", "--use-mock-keychain", "--password-store=basic",
                                  "--no-first-run", "--disable-sync",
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

    # --- PNG at >= dpi: prefer rendering the PDF (exact match with vector), then direct SVG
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
                       "--use-mock-keychain", "--password-store=basic", "--no-first-run", "--disable-sync",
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
        pw_px, ph_px = png_size(Path(rep["png"]))
        rep["png_width_px"] = pw_px
        rep["png_height_px"] = ph_px
    rep["errors"] = rep["errors"][:6]
    return rep


def _find_font_file(need_cjk: bool = False) -> Optional[str]:
    cjk_cands = [
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc",
        "/System/Library/Fonts/Hiragino Sans GB.ttc",
        "/System/Library/Fonts/PingFang.ttc",
        "/System/Library/Fonts/STHeiti Medium.ttc",
    ]
    latin_cands = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
        "/System/Library/Fonts/Helvetica.ttc",
        "/System/Library/Fonts/Supplemental/Arial.ttf",
        "/Library/Fonts/Arial.ttf",
    ]
    cands = (cjk_cands + latin_cands) if need_cjk else (latin_cands + cjk_cands)
    for c in cands:
        if Path(c).is_file():
            return c
    if C.which("fc-match"):
        q = ":lang=zh" if need_cjk else "sans-serif"
        code, out, _ = C.run(["fc-match", "-f", "%{file}", q], timeout=20)
        if code == 0 and out.strip() and Path(out.strip()).is_file():
            return out.strip()
    return None


def _pil_rasterize(svg_path: Path, png_out: Path, dpi: int = 300) -> None:
    """Last-resort PNG renderer for the skill's own SVG subset."""
    import xml.etree.ElementTree as ET

    try:
        from PIL import Image, ImageDraw, ImageFont
    except Exception as e:
        raise RuntimeError(f"PIL unavailable: {e}") from e
    raw_svg = svg_path.read_text(encoding="utf-8", errors="ignore")
    root = ET.fromstring(raw_svg)
    w_px = float(root.get("width") or 700)
    h_px = float(root.get("height") or 500)
    scale = dpi / 96.0
    W, H = int(w_px * scale), int(h_px * scale)
    img = Image.new("RGB", (W, H), "#FFFFFF")
    draw = ImageDraw.Draw(img)
    font_file = _find_font_file(need_cjk=C.has_cjk(raw_svg))
    fonts: Dict[int, Any] = {}

    def F(size: float) -> Any:
        if not font_file:
            return ImageFont.load_default()
        key = max(6, int(size * scale))
        if key not in fonts:
            fonts[key] = ImageFont.truetype(font_file, key)
        return fonts[key]

    def col(c: Optional[str], default: str = "#000000") -> str:
        if not c or c.startswith("url("):
            return default
        return c

    def dash_gaps(el_attrs: Dict[str, str]) -> Optional[Tuple[int, int]]:
        m = re.match(r"([\d.]+)[,\s]+([\d.]+)", el_attrs.get("stroke-dasharray", ""))
        if m:
            return max(1, int(float(m.group(1)) * scale)), max(1, int(float(m.group(2)) * scale))
        return None

    def draw_dashed(dr: Any, pts: List[Tuple[float, float]], fillc: str, width: float, gaps: Tuple[int, int]) -> None:
        on, off = gaps
        for i in range(len(pts) - 1):
            a, b = pts[i], pts[i + 1]
            dist = math.hypot(b[0] - a[0], b[1] - a[1])
            if dist < 1e-3:
                continue
            pos = 0.0
            pen_on = True
            while pos < dist:
                step = on if pen_on else off
                nxt = min(dist, pos + step)
                if pen_on:
                    t0, t1 = pos / dist, nxt / dist
                    dr.line([(a[0] + (b[0] - a[0]) * t0, a[1] + (b[1] - a[1]) * t0),
                             (a[0] + (b[0] - a[0]) * t1, a[1] + (b[1] - a[1]) * t1)],
                            fill=fillc, width=max(1, int(width)))
                pos = nxt
                pen_on = not pen_on

    for el in root.iter():
        tag = el.tag.rsplit("}", 1)[-1]
        a = el.attrib
        try:
            if tag == "rect":
                x, y = float(a["x"]) * scale, float(a["y"]) * scale
                w, h = float(a["width"]) * scale, float(a["height"]) * scale
                fill = a.get("fill", "none")
                outline = a.get("stroke")
                wid = max(1, int(float(a.get("stroke-width", 1)) * scale)) if outline else 0
                box = [x, y, x + w, y + h]
                if fill and fill != "none":
                    fc = col(fill, "#CBD5E1")
                    if "opacity" in a:
                        fc = _with_opacity(fc, float(a["opacity"]))
                    draw.rectangle(box, fill=fc)
                if outline:
                    gaps = dash_gaps(a)
                    if gaps:
                        draw_dashed(draw, [(x, y), (x + w, y), (x + w, y + h), (x, y + h), (x, y)], col(outline), wid, gaps)
                    else:
                        draw.rectangle(box, outline=col(outline), width=wid)
            elif tag == "ellipse":
                cx, cy = float(a["cx"]) * scale, float(a["cy"]) * scale
                rx, ry = float(a["rx"]) * scale, float(a["ry"]) * scale
                fill = a.get("fill", "none")
                outline = a.get("stroke")
                wid = max(1, int(float(a.get("stroke-width", 1)) * scale)) if outline else 0
                draw.ellipse([cx - rx, cy - ry, cx + rx, cy + ry],
                             fill=col(fill) if fill and fill != "none" else None,
                             outline=col(outline) if outline else None, width=wid)
            elif tag == "circle":
                cx, cy = float(a["cx"]) * scale, float(a["cy"]) * scale
                r = float(a["r"]) * scale
                fill = a.get("fill", "none")
                outline = a.get("stroke")
                wid = max(1, int(float(a.get("stroke-width", 1)) * scale)) if outline else 0
                draw.ellipse([cx - r, cy - r, cx + r, cy + r],
                             fill=col(fill) if fill and fill != "none" else None,
                             outline=col(outline) if outline else None, width=wid)
            elif tag == "line":
                x1, y1 = float(a["x1"]) * scale, float(a["y1"]) * scale
                x2, y2 = float(a["x2"]) * scale, float(a["y2"]) * scale
                wid = max(1, int(float(a.get("stroke-width", 1)) * scale))
                gaps = dash_gaps(a)
                if gaps:
                    draw_dashed(draw, [(x1, y1), (x2, y2)], col(a.get("stroke")), wid, gaps)
                else:
                    draw.line([(x1, y1), (x2, y2)], fill=col(a.get("stroke")), width=wid)
            elif tag == "path":
                raw_pts = _sample_svg_path_points(a.get("d", ""))
                pairs = [(p[0] * scale, p[1] * scale) for p in raw_pts]
                closed = (a.get("d", "").strip().endswith(("Z", "z")))
                if len(pairs) >= 2:
                    fill = a.get("fill", "none")
                    stroke = a.get("stroke")
                    wid = max(1, int(float(a.get("stroke-width", 1)) * scale)) if stroke else 1
                    if closed and fill != "none":
                        draw.polygon(pairs, fill=col(fill), outline=col(stroke) if stroke else None)
                    elif stroke:
                        gaps = dash_gaps(a)
                        if gaps:
                            draw_dashed(draw, pairs, col(stroke), wid, gaps)
                        else:
                            draw.line(pairs, fill=col(stroke), width=wid, joint="curve")
            elif tag == "text":
                x, y = float(a.get("x", 0)) * scale, float(a.get("y", 0)) * scale
                size = float(a.get("font-size", 10)) * scale
                anchor = a.get("text-anchor", "start")
                txt = _full_el_text(el)
                if not txt.strip():
                    continue
                font = F(size)
                try:
                    w, h = draw.textbbox((0, 0), txt, font=font)[2:]
                except Exception:
                    w, h = len(txt) * size * 0.6, size
                if anchor == "middle":
                    x -= w / 2.0
                elif anchor == "end":
                    x -= w
                draw.text((x, y - h * 0.8), txt, fill=col(a.get("fill"), "#111111"), font=font)
        except Exception:
            continue
    img.save(str(png_out), "PNG", dpi=(dpi, dpi))
    _set_png_dpi(png_out, dpi)


def _with_opacity(hex_color: str, opacity: float) -> str:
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


def png_size(path: Path) -> Tuple[Optional[int], Optional[int]]:
    """Read (width_px, height_px) from PNG IHDR chunk (pure stdlib)."""
    try:
        data = path.read_bytes()
        if len(data) >= 24 and data[:8] == b"\x89PNG\r\n\x1a\n" and data[12:16] == b"IHDR":
            w = int.from_bytes(data[16:20], "big")
            h = int.from_bytes(data[20:24], "big")
            return w, h
    except Exception:
        pass
    return None, None


def png_dpi_or(path: Path, expected: int) -> Optional[int]:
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
                if unit == 1 or (unit == 0 and px > 1000):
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
    fonts = []
    for line in out.splitlines()[2:]:
        if not line.strip():
            continue
        # pdffonts columns: name (may have spaces?), type, encoding, emb, sub, uni, object ID
        m = re.match(r"^(.*?)\s+(Type \d[A-Za-z0-9]*|CID TrueType|CID Type \d[A-Za-z0-9]*|TrueType)\s+(\S+)\s+(yes|no)\s+(yes|no)", line.strip())
        if m:
            fonts.append({"name": m.group(1).strip(), "type": m.group(2).strip(),
                          "encoding": m.group(3).strip(), "emb": m.group(4) == "yes"})
        else:
            parts = line.split()
            if len(parts) >= 4:
                fonts.append({"name": parts[0], "type": parts[1], "emb": parts[3] == "yes"})
    cjk_font_re = re.compile(r"noto.*cjk|noto.*sc|pingfang|hiragino|sourcehan|wqy|wenquanyi|heiti|songti|stsong|fangsong|yahei|simsun|simhei|simkai|kaiti|ar\s*pl|uming|ukai|droidsansfallback|kaku|cjk|han|gb", re.I)
    has_cjk_font = any(
        cjk_font_re.search(f.get("name", "")) and not f.get("name", "").split("+")[-1].startswith(".")
        for f in fonts
    )
    return {"checked": True, "fonts": fonts,
            "all_embedded": all(f["emb"] for f in fonts) if fonts else None,
            "has_cjk_font": has_cjk_font}


def pdf_extract_text(path: Path) -> str:
    b = C.which("pdftotext")
    if b:
        code, out, _ = _run_tool([b, str(path), "-"], timeout=30)
        if code == 0 and out:
            return out
    try:
        import fitz

        doc = fitz.open(str(path))
        txt = "\n".join(doc[i].get_text("text") for i in range(len(doc)))
        doc.close()
        return txt
    except Exception:
        return ""


def pdf_has_text(path: Path) -> bool:
    return len(pdf_extract_text(path).strip()) > 8


# --------------------------------------------------------------------------- in-place edits
_TOPO_ATTRS = {
    "x", "y", "x1", "y1", "x2", "y2", "cx", "cy", "r", "rx", "ry", "d", "points",
    "width", "height", "transform", "display", "visibility", "opacity",
    "marker-start", "marker-mid", "marker-end", "clip-path",
}
_STRUCTURAL_TAGS = {"line", "path", "polyline", "polygon", "rect", "ellipse", "circle", "marker"}


def _parse_inline_style(style_str: str) -> Dict[str, str]:
    out: Dict[str, str] = {}
    for part in (style_str or "").split(";"):
        if ":" in part:
            k, v = part.split(":", 1)
            k, v = k.strip().lower(), v.strip()
            if k:
                out[k] = v
    return out


def _serialize_inline_style(st: Dict[str, str]) -> str:
    return "; ".join(f"{k}: {v}" for k, v in st.items() if v is not None and v != "")


def _get_visual_prop(el: Any, prop: str) -> Optional[str]:
    st = _parse_inline_style(el.get("style") or "")
    if prop.lower() in st:
        return st[prop.lower()]
    return el.get(prop)


def _set_visual_prop(el: Any, prop: str, val: str) -> None:
    st = _parse_inline_style(el.get("style") or "")
    if st and (prop.lower() in st or "style" in el.attrib):
        st[prop.lower()] = val
        el.set("style", _serialize_inline_style(st))
    # Also update XML attribute if present or if no inline style
    if prop in el.attrib or not st:
        el.set(prop, val)


def _element_content_sig(el: Any, parent_chain: str) -> str:
    """Content/structural hash for an element (independent of sibling index so valid
    deletions of deprecated labels never trigger false shifts on remaining siblings)."""
    tag = el.tag.rsplit("}", 1)[-1]
    parts = [parent_chain, tag, el.get("id") or ""]
    if tag == "text":
        parts.append(_full_el_text(el).strip())
    elif tag != "tspan":
        parts.append((el.text or "").strip())
    for k in sorted(_TOPO_ATTRS):
        if k in el.attrib:
            parts.append(f"{k}={el.attrib[k]}")
    st = _parse_inline_style(el.get("style") or "")
    for k in sorted(_TOPO_ATTRS):
        if k in st:
            parts.append(f"style:{k}={st[k]}")
    return hashlib.sha256("\u0000".join(parts).encode("utf-8")).hexdigest()[:16]


def element_signatures(path: Path) -> Dict[str, str]:
    """Deterministic topology signature map: path -> hash (includes x1/y1/x2/y2,
    marker-end, transform, inline style topology props, and full tspan text)."""
    import xml.etree.ElementTree as ET

    root = ET.parse(str(path)).getroot()
    sig: Dict[str, str] = {}

    def walk(el: Any, chain: str, idx: int) -> None:
        tag = el.tag.rsplit("}", 1)[-1]
        p = f"{chain}/{tag}[{idx}]"
        sig[p] = _element_content_sig(el, chain)
        for i, c in enumerate(el):
            walk(c, p, i)

    for i, c in enumerate(root):
        walk(c, f"/{root.tag.rsplit('}', 1)[-1]}", i)
    return sig


def _collect_structural_multiset(root: Any, exclude_ids: set) -> Counter:
    """Multiset of (parent_tag_chain, tag, content_sig) for all non-excluded elements."""
    cnt: Counter = Counter()

    def walk(el: Any, tag_chain: str) -> None:
        tag = el.tag.rsplit("}", 1)[-1]
        if id(el) not in exclude_ids:
            cnt[(tag_chain, tag, _element_content_sig(el, tag_chain))] += 1
        # If an element is a touched <text>, its child <tspan>s are also part of that relabel
        sub_chain = f"{tag_chain}/{tag}"
        for c in el:
            if tag == "text" and id(el) in exclude_ids and c.tag.rsplit("}", 1)[-1] == "tspan":
                continue
            walk(c, sub_chain)

    rtag = f"/{root.tag.rsplit('}', 1)[-1]}"
    for c in root:
        walk(c, rtag)
    return cnt


def apply_inplace(svg_path: Path, ops: List[Dict[str, Any]], out_path: Path, instructions: str = "") -> Dict[str, Any]:
    """Apply relabel / recolor / font / style / delete / set_attr ops to a supplied SVG
    (including third-party SVGs without IDs, with <tspan> split text, and with inline CSS style).
    Proves that nothing outside the requested non-structural edits changed via a structural
    topology signature, and explicitly intercepts <g transform>, marker-end, and edge tampering.
    """
    import xml.etree.ElementTree as ET

    ET.register_namespace("", "http://www.w3.org/2000/svg")
    tree = ET.parse(str(svg_path))
    root = tree.getroot()
    before_sig = element_signatures(svg_path)

    # Snapshot every element's pre-edit structural signature by Python object id
    parent_map = {c: p for p in root.iter() for c in p}
    records: List[Dict[str, Any]] = []
    touched_ids: set = set()
    topo_violations: List[str] = []

    def _norm_color(c: Optional[str]) -> str:
        return (c or "").strip().lower()

    def match(el: Any, sel: Dict[str, Any]) -> bool:
        tag = el.tag.rsplit("}", 1)[-1]
        if sel.get("tag") and sel["tag"] != tag:
            return False
        if sel.get("id") and el.get("id") != sel["id"]:
            return False
        if sel.get("text") is not None:
            # Without explicit tag, text selectors match leaf text elements only (never <svg> or <g> containers!)
            if not sel.get("tag") and tag not in ("text", "title", "desc"):
                return False
            if tag == "tspan" and sel.get("tag") != "tspan":
                return False
            want = str(sel["text"])
            full = _full_el_text(el)
            actual = full.strip()
            mode = str(sel.get("text_match") or "exact")
            if mode == "contains":
                if want not in full:
                    return False
            elif actual != want.strip():
                return False
        if sel.get("stroke") is not None:
            if _norm_color(_get_visual_prop(el, "stroke")) != _norm_color(str(sel["stroke"])):
                return False
        if sel.get("fill") is not None:
            if _norm_color(_get_visual_prop(el, "fill")) != _norm_color(str(sel["fill"])):
                return False
        if sel.get("font_size") is not None:
            fs = (_get_visual_prop(el, "font-size") or "").replace("px", "").strip()
            if fs != str(sel["font_size"]).replace("px", "").strip():
                return False
        for k, v in (sel.get("attrs") or {}).items():
            actual_v = _get_visual_prop(el, k) if k in ("fill", "stroke", "font-size", "font-family", "stroke-width") else el.get(k)
            if actual_v != str(v):
                return False
        return True

    allowed_sel_keys = {"tag", "id", "text", "text_match", "stroke", "fill", "font_size", "attrs"}

    # Snapshot pre-edit multiset keys per element so we can exclude legitimately touched elements cleanly
    before_elems_info: Dict[int, Tuple[str, str, str]] = {}

    def _snap(el: Any, tag_chain: str) -> None:
        tag = el.tag.rsplit("}", 1)[-1]
        before_elems_info[id(el)] = (tag_chain, tag, _element_content_sig(el, tag_chain))
        for c in el:
            _snap(c, f"{tag_chain}/{tag}")

    rtag = f"/{root.tag.rsplit('}', 1)[-1]}"
    for c in root:
        _snap(c, rtag)

    for op in ops:
        name = str(op.get("op") or "")
        sel = op.get("selector") if isinstance(op.get("selector"), dict) else {"tag": op.get("selector") or op.get("tag")}
        unknown = set(sel.keys()) - allowed_sel_keys
        if unknown:
            records.append({"op": name, "selector": sel, "before": None, "after": None,
                            "detail": f"unknown selector keys {sorted(unknown)} ignored; allowed: {sorted(allowed_sel_keys)}"})
        n_hit = 0
        # Snapshot list so deletes don't break iteration
        for el in list(root.iter()):
            if not match(el, sel):
                continue
            n_hit += 1
            tag = el.tag.rsplit("}", 1)[-1]
            before = {k: v for k, v in el.attrib.items()
                      if k in ("fill", "stroke", "stroke-width", "style", "font-family", "font-size",
                               "d", "x", "y", "width", "height", "transform", "marker-end", "marker-start")}
            if tag == "text":
                before["text"] = _full_el_text(el).strip()

            if name == "relabel":
                new_txt = str(op.get("text") or "")
                tspans = [c for c in list(el) if c.tag.rsplit("}", 1)[-1] == "tspan"]
                if tspans:
                    # Keep first tspan (preserves x/y/dx/dy/styling) and remove split remainder tspans
                    el.text = None
                    tspans[0].text = new_txt
                    tspans[0].tail = None
                    for extra_ts in tspans[1:]:
                        for sub in extra_ts.iter():
                            touched_ids.add(id(sub))
                        el.remove(extra_ts)
                else:
                    el.text = new_txt
            elif name == "recolor":
                if op.get("fill"):
                    _set_visual_prop(el, "fill", str(op["fill"]))
                if op.get("stroke"):
                    _set_visual_prop(el, "stroke", str(op["stroke"]))
            elif name == "font":
                if op.get("family"):
                    _set_visual_prop(el, "font-family", str(op["family"]))
                if op.get("size"):
                    _set_visual_prop(el, "font-size", str(op["size"]))
                if op.get("italic") is not None:
                    _set_visual_prop(el, "font-style", "italic" if op["italic"] else "normal")
            elif name == "style":
                for k, v in (op.get("props") or {}).items():
                    kl = k.lower()
                    if kl in _TOPO_ATTRS:
                        topo_violations.append(f"op style attempted to mutate topology attr '{k}' on <{tag}>")
                    _set_visual_prop(el, k, str(v))
            elif name == "set_attr":
                for k, v in (op.get("attrs") or {}).items():
                    kl = k.lower()
                    if kl in _TOPO_ATTRS:
                        topo_violations.append(f"op set_attr attempted to mutate topology attr '{k}' on <{tag}>")
                    elif kl == "style":
                        old_st = _parse_inline_style(el.get("style") or "")
                        new_st = _parse_inline_style(str(v))
                        for tk in _TOPO_ATTRS:
                            if old_st.get(tk) != new_st.get(tk):
                                topo_violations.append(f"op set_attr mutated topology style '{tk}' on <{tag}>")
                    if v is None or v == "":
                        el.attrib.pop(k, None)
                    else:
                        el.set(k, str(v))
            elif name == "delete":
                if tag in _STRUCTURAL_TAGS or (tag == "g" and any(c.tag.rsplit("}", 1)[-1] in _STRUCTURAL_TAGS for c in el.iter())):
                    topo_violations.append(f"op delete targeted structural <{tag}> element (use rebuild mode)")
                parent = parent_map.get(el)
                if parent is not None and el in list(parent):
                    parent.remove(el)
                    for sub in el.iter():
                        touched_ids.add(id(sub))
            else:
                continue

            if name == "delete":
                after = None
            else:
                after = {k: el.attrib.get(k) for k in before if k != "text"}
                if tag == "text":
                    after["text"] = _full_el_text(el).strip()
            records.append({"op": name, "selector": sel, "before": before, "after": after,
                            "tag": tag, "id": el.get("id"),
                            "allowed_change": name in ("relabel", "recolor", "font", "style", "set_attr", "delete")})
            touched_ids.add(id(el))
            if tag == "text":
                for sub in el.iter():
                    touched_ids.add(id(sub))
        if n_hit == 0:
            records.append({"op": name, "selector": sel, "before": None, "after": None,
                            "detail": "selector matched nothing - no element was changed"})

    out_path.write_text(ET.tostring(root, encoding="unicode"), encoding="utf-8")
    after_sig = element_signatures(out_path)

    # Compare structural multiset of ALL untouched elements before vs after
    before_untouched: Counter = Counter()
    for eid_obj, sig_tuple in before_elems_info.items():
        if eid_obj not in touched_ids:
            before_untouched[sig_tuple] += 1
    after_untouched = _collect_structural_multiset(root, touched_ids)

    diff_removed = list((before_untouched - after_untouched).elements())
    diff_added = list((after_untouched - before_untouched).elements())
    untouched_changed: List[str] = list(topo_violations)
    for chain, tag, h in diff_removed[:10]:
        untouched_changed.append(f"removed/changed {chain}/{tag}#{h[:8]}")
    for chain, tag, h in diff_added[:10]:
        untouched_changed.append(f"unexpected {chain}/{tag}#{h[:8]}")

    geometry_preserved = (len(untouched_changed) == 0)
    return {
        "mode": "inplace", "instructions": instructions, "ops_applied": len(records),
        "change_records": records, "geometry_preserved": geometry_preserved,
        "untouched_paths_changed": untouched_changed[:10],
        "signature": {
            "before_elements": len(before_sig), "after_elements": len(after_sig),
            "sha256_before": hashlib.sha256(svg_path.read_bytes()).hexdigest()[:16],
            "sha256_after": hashlib.sha256(out_path.read_bytes()).hexdigest()[:16],
        },
    }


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
