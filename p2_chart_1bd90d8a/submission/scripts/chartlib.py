"""Chart engine: chart_spec.json -> resolved plan (every mark bound to source cells)
-> matplotlib figure -> SVG (editable text, one id + data-src per mark) / PDF / PNG
-> independent checks that re-read the source and reverse-read the exported SVG.

Also used, unchanged, by the self-contained make_figure.py that build.py copies into
/app/output/source/ so anyone can re-run the figure from the copied data.
"""
from __future__ import annotations

import copy
import json
import math
import re
import struct
import warnings
import xml.etree.ElementTree as ET
import zlib
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import common as C

SVG_NS = "http://www.w3.org/2000/svg"
XLINK = "http://www.w3.org/1999/xlink"
ET.register_namespace("", SVG_NS)
ET.register_namespace("xlink", XLINK)

PANEL_TYPES = {"bar", "dot", "box", "scatter", "line", "heatmap"}
CATEGORICAL = {"bar", "dot", "box"}
ERROR_TYPES = {"sd", "sem", "ci95", "range", "none", "given"}
T95 = [12.706, 4.303, 3.182, 2.776, 2.571, 2.447, 2.365, 2.306, 2.262, 2.228, 2.201, 2.179, 2.160, 2.145, 2.131, 2.120,
       2.110, 2.101, 2.093, 2.086, 2.080, 2.074, 2.069, 2.064, 2.060, 2.056, 2.052, 2.048, 2.045, 2.042]


class SpecError(Exception):
    def __init__(self, code: str, path: str, hint: str):
        super().__init__(f"{code} at {path}: {hint}")
        self.code, self.path, self.hint = code, path, hint


class SpecErrors(Exception):
    def __init__(self, errors):
        super().__init__("; ".join(str(e) for e in errors))
        self.errors = errors


# =========================================================================== styles
def load_styles() -> Dict[str, Any]:
    p = C.SKILL_DIR / "resources" / "journal_styles.json"
    if not p.exists():
        p = Path(__file__).resolve().parent / "journal_styles.json"
    return C.read_json(p, {}) or {}


def resolve_style(name: Optional[str], overrides: Optional[Dict[str, Any]] = None) -> Tuple[Dict[str, Any], List[str]]:
    styles = load_styles()
    notes = []
    base = copy.deepcopy(styles.get("default", {}))
    key = (name or "default").strip().lower().replace(" ", "_").replace("-", "_")
    alias = {"nature_communications": "nature", "ncomms": "nature", "nat_commun": "nature", "cell_reports": "cell",
             "plos_one": "plos", "chinese": "cn_journal", "zh": "cn_journal", "中文": "cn_journal", "slides": "presentation",
             "ppt": "presentation", "jacs": "acs", "lancet": "elsevier"}
    key = alias.get(key, key)
    if key not in styles or key.startswith("_"):
        if key != "default":
            notes.append(f"style '{name}' not in resources/journal_styles.json; used 'default'")
        key = "default"
    for k, v in (styles.get(key) or {}).items():
        base[k] = copy.deepcopy(v)
    for k, v in (overrides or {}).items():
        if v is not None:
            base[k] = v
    base["_name"] = key
    pal = base.get("palette", "okabe_ito")
    base["_colors"] = pal if isinstance(pal, list) else styles.get("_palettes", {}).get(pal, styles.get("_palettes", {}).get("okabe_ito"))
    return base, notes


# =========================================================================== data access
def slug(s: Any) -> str:
    """ASCII id part. Names with non-ASCII characters (e.g. Chinese) get a hash that is the same in every process
    (hash() is salted per process and would change the SVG ids, and its sha256, on each rerun)."""
    import hashlib

    t = re.sub(r"[^0-9A-Za-z]+", "-", str(s)).strip("-").lower()
    if not t or re.search(r"[^\x00-\x7f]", str(s)):
        h = hashlib.sha256(str(s).encode("utf-8")).hexdigest()[:8]
        t = f"{t[:15]}-{h}" if t else f"x{h}"
    return t[:24]


def _norm_header(s: str) -> str:
    s = C.unicodedata.normalize("NFKC", str(s or "")).lower()
    return re.sub(r"\s+", " ", s).strip()


class Workspace:
    def __init__(self, sheets: List[Dict[str, Any]]):
        self.sheets = {s["id"]: s for s in sheets}
        self.blocks = {s["id"]: C.detect_blocks(s, max_blocks=64) for s in sheets}
        # table names a spec may use besides S1: the input-relative path ('a/data.csv'), 'path[Sheet]', and the
        # bare file name when it is unique. Two files with the same name in different folders never share a key.
        self.alias: Dict[str, str] = {}
        by_rel: Dict[str, List[str]] = {}
        for sid, sh in self.sheets.items():
            rel = sh.get("rel") or Path(sh["file"]).name
            by_rel.setdefault(rel, []).append(sid)
            if sh.get("sheet"):
                self.alias[f"{rel}[{sh['sheet']}]"] = sid
        by_name: Dict[str, set] = {}
        for rel, sids in by_rel.items():
            if len(sids) == 1:
                self.alias[rel] = sids[0]
            by_name.setdefault(Path(rel).name, set()).add(rel)
        self.ambiguous = {n for n, rels in by_name.items() if len(rels) > 1}
        for n, rels in by_name.items():
            rel = next(iter(rels))
            if len(rels) == 1 and n != rel and len(by_rel[rel]) == 1:
                self.alias[n] = by_rel[rel][0]

    def sid(self, name: str, path: str) -> str:
        name = str(name).strip()
        if name in self.sheets:
            return name
        if name in self.alias:
            return self.alias[name]
        if name in self.ambiguous:
            raise SpecError("SOURCE_AMBIGUOUS", path, f"'{name}' exists in several folders; use the input-relative path "
                            f"({sorted(r for r in self.alias if r.endswith('/' + name))}) or the sheet id")
        raise SpecError("SHEET_NOT_FOUND", path, f"table '{name}' unknown; valid ids: {sorted(self.sheets)} or paths {sorted(self.alias)[:12]}")

    def header_for(self, sid: str, r: int, c: int) -> str:
        col = C.idx_to_col(c)
        for b in self.blocks.get(sid, []):
            pr = C.parse_ref(b["range"])
            if pr and pr[1] <= r <= pr[3] and pr[2] <= c <= pr[4]:
                for ci in b["columns"]:
                    if ci["col"] == col:
                        return ci.get("header", "")
        return ""

    def record(self, sid: str, r: int, c: int) -> Dict[str, Any]:
        sh = self.sheets[sid]
        cell = sh["cells"].get((r, c), {"raw": "", "num": None, "kind": "empty"})
        f = Path(sh["file"])
        rec = {"sheet_id": sid, "file": sh.get("rel") or f.name, "file_sha256": sh.get("sha256"), "path": str(f), "sheet": sh.get("sheet"),
               "cell": f"{C.idx_to_col(c)}{r}",
               "row": r, "column": C.idx_to_col(c), "header": self.header_for(sid, r, c), "raw": cell.get("raw", ""),
               "value": cell.get("num"), "kind": cell.get("kind")}
        if cell.get("formula"):
            rec["formula"] = cell["formula"]
        if r in (sh.get("hidden_rows") or []):
            rec["hidden_row"] = True
        return rec

    def range_records(self, ref: str, path: str, keep_empty: bool = False) -> List[Dict[str, Any]]:
        pr = C.parse_ref(ref)
        if not pr:
            raise SpecError("REF_SYNTAX", path, f"'{ref}' is not like 'S1!B5:B10' (sheet id from brief.json or input-relative path, "
                            "A1 range, rows start at 1)")
        sid, r0, c0, r1, c1 = pr
        sid = self.sid(sid, path)
        recs = []
        for r in range(r0, r1 + 1):
            for c in range(c0, c1 + 1):
                rec = self.record(sid, r, c)
                if keep_empty or rec["kind"] != "empty":
                    recs.append(rec)
        return recs

    def tidy_records(self, spec: Dict[str, Any], path: str, keep_empty: bool = False) -> List[Dict[str, Any]]:
        sid = self.sid(str(spec.get("table", "")).rsplit("!", 1)[0] if "!" in str(spec.get("table", "")) else str(spec.get("table", "")), path)
        want = _norm_header(spec.get("col", ""))
        where = spec.get("where") or {}
        for b in self.blocks[sid]:
            cols = {_norm_header(ci["header"]): ci["col"] for ci in b["columns"]}
            cols.update({_norm_header(re.sub(r"\s*[\(\[（].*$", "", ci["header"])): ci["col"] for ci in b["columns"]})
            if want not in cols or any(_norm_header(k) not in cols for k in where):
                continue
            vc = C.col_to_idx(cols[want])
            out = []
            for r in range(b["first_data_row"], b["last_row"] + 1):
                ok = True
                for k, v in where.items():
                    cell = self.sheets[sid]["cells"].get((r, C.col_to_idx(cols[_norm_header(k)])))
                    if cell is None:
                        ok = False
                        break
                    if cell.get("num") is not None and isinstance(v, (int, float)):
                        ok = abs(cell["num"] - float(v)) < 1e-12
                    else:
                        ok = _norm_header(cell.get("raw")) == _norm_header(v)
                    if not ok:
                        break
                if ok:
                    rec = self.record(sid, r, vc)
                    if keep_empty or rec["kind"] != "empty":
                        out.append(rec)
            if not out:
                raise SpecError("WHERE_NO_ROWS", path, f"no rows in {sid} match where={where}")
            return out
        heads = [ci["header"] for b in self.blocks[sid] for ci in b["columns"]][:30]
        raise SpecError("COLUMN_NOT_FOUND", path, f"column '{spec.get('col')}' or where-keys {list(where)} not found in {sid}; headers: {heads}")

    def records(self, ref: Any, path: str, keep_empty: bool = False) -> List[Dict[str, Any]]:
        if isinstance(ref, str):
            return self.range_records(ref, path, keep_empty)
        if isinstance(ref, dict) and ("col" in ref and "table" in ref):
            return self.tidy_records(ref, path, keep_empty)
        if isinstance(ref, dict) and "cells" in ref:
            return self.records(ref["cells"], path + ".cells", keep_empty)
        raise SpecError("REF_SYNTAX", path, "use 'S1!B5:B10' or {'table':'S1','col':'header','where':{...}}")


def numeric(recs: List[Dict[str, Any]], path: str, allow_missing: bool = True) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    """Split records into numeric ones and excluded (missing) ones; text in a numeric range is an error."""
    good, excluded = [], []
    for rec in recs:
        k = rec["kind"]
        if k in ("num", "pct"):
            good.append(rec)
        elif k == "missing":
            excluded.append({**rec, "reason": "missing marker (NA/n.d./NaN), not plotted"})
        elif k == "formula_nocache":
            raise SpecError("FORMULA_NO_CACHE", path, f"{rec['cell']} is a formula without cached value; open/recalculate the workbook or cite the input cells")
        elif k == "date":
            raise SpecError("DATE_IN_NUMERIC", path, f"{rec['cell']} is date-formatted ({rec['raw']}); not a measurement")
        else:
            raise SpecError("NON_NUMERIC_IN_RANGE", path, f"{rec['cell']}='{rec['raw'][:30]}' is text; narrow the range (header rows excluded)")
    if not good:
        raise SpecError("RANGE_EMPTY", path, "no numeric cells in this reference")
    _check_pct_mix(good, path)
    return good, excluded


def _check_pct_mix(recs: List[Dict[str, Any]], path: str) -> None:
    pct = [r["cell"] for r in recs if r.get("kind") == "pct"]
    plain = [r["cell"] for r in recs if r.get("kind") == "num"]
    if pct and plain:
        raise SpecError("MIXED_PERCENT_ENCODING", path, f"{pct[:4]} are written as percent, {plain[:4]} as plain numbers: "
                        "0.5 could mean 0.5% or 50%. Cite one encoding only and report the other cells in uncertainty")


def stats(vals: List[float]) -> Dict[str, float]:
    n = len(vals)
    mean = sum(vals) / n
    sd = math.sqrt(sum((v - mean) ** 2 for v in vals) / (n - 1)) if n > 1 else 0.0
    sem = sd / math.sqrt(n) if n > 1 else 0.0
    t = T95[n - 2] if 2 <= n <= 31 else (1.96 if n > 31 else 0.0)
    s = sorted(vals)
    med = s[n // 2] if n % 2 else (s[n // 2 - 1] + s[n // 2]) / 2
    return {"n": n, "mean": mean, "sd": sd, "sem": sem, "ci95": t * sem, "median": med, "min": s[0], "max": s[-1]}


def percentile(sorted_vals: List[float], q: float) -> float:
    if len(sorted_vals) == 1:
        return sorted_vals[0]
    pos = (len(sorted_vals) - 1) * q
    lo = int(math.floor(pos))
    hi = min(lo + 1, len(sorted_vals) - 1)
    return sorted_vals[lo] + (sorted_vals[hi] - sorted_vals[lo]) * (pos - lo)


def cell_brief(rec: Dict[str, Any]) -> Dict[str, Any]:
    keys = ("file", "file_sha256", "sheet", "cell", "row", "column", "header", "raw", "value")
    return {k: rec.get(k) for k in keys if rec.get(k) is not None}


# =========================================================================== spec -> plan
def _label_with_unit(label: str, unit: Optional[str], fmt: str, path: str) -> str:
    label = (label or "").strip()
    if not unit:
        return label
    m = re.search(r"[\(\[（]\s*([^()\[\]（）]+)\s*[\)\]）]\s*$", label)
    if m:
        inside = C.normalize_unit(m.group(1))
        if inside.replace(" ", "") == C.normalize_unit(unit).replace(" ", ""):
            return label
        if C.looks_like_unit(inside) or C.unit_factor(inside, unit) is not None:
            raise SpecError("LABEL_UNIT_CONFLICT", path, f"label says '{inside}' but unit is '{unit}'; drop the unit from the label text")
    if fmt == "slash":
        return f"{label}/{unit}" if "/" not in unit else f"{label}/({unit})"
    return f"{label} ({unit})" if label else unit


def _source_unit(recs: List[Dict[str, Any]], path: str = "") -> Optional[str]:
    by_unit: Dict[str, set] = {}
    for r in recs:
        u = C.parse_unit(r.get("header", ""))
        if u:
            by_unit.setdefault(C.normalize_unit(u), set()).add(f"{r.get('sheet_id', '')}!{r.get('column', '')}")
    if len(by_unit) > 1:
        detail = "; ".join(f"{u}: {', '.join(sorted(c))}" for u, c in by_unit.items())
        raise SpecError("UNIT_CONFLICT", path or "range", f"one reference spans columns with different units ({detail}); "
                        "cite each column separately and add 'convert' to the one that needs it")
    units = {C.parse_unit(r.get("header", "")) for r in recs}
    units.discard(None)
    if len(units) == 1:
        return units.pop()
    if any(r.get("kind") == "pct" for r in recs):
        return "%"
    return None


def _as_list(v) -> List[Dict[str, Any]]:
    items = [v] if isinstance(v, dict) else (v if isinstance(v, list) else [])
    return [x for x in items if isinstance(x, dict) and x]


def _unit_fac(panel: Dict[str, Any], recs: List[Dict[str, Any]], role: str, where: str,
              inherit: Optional[Tuple[float, Optional[str]]] = None) -> float:
    """Factor for one group of source cells (one column). A convert entry applies when its 'from' equals the
    column's header unit, or when it has no 'from'. An error column without its own unit takes the factor of the
    values it belongs to (SD/SEM/CI share the measurement's unit). Every group is logged for the unit check."""
    good = [r for r in recs if r.get("kind") in ("num", "pct")]
    u = _source_unit(good, where)
    cols = sorted({f"{r.get('sheet_id', '')}!{r.get('column', '')}" for r in good})
    if role == "error" and u is None and inherit is not None:
        f, vu = inherit
        panel["_unit_log"].append({"raw": vu, "factor": f, "converted": f != 1.0, "inherited": True, "to": None,
                                   "where": where, "role": role, "cols": cols})
        if f != 1.0:
            panel.setdefault("_inherit_notes", []).append(f"{', '.join(cols)}: no unit in header, scaled x {f:g} like its values")
        return f
    for cv in panel["_convs"]:
        frm = cv.get("from")
        if frm is None or (u and C.normalize_unit(str(frm)) == C.normalize_unit(u)):
            f = float(cv.get("factor", 1.0))
            panel["_unit_log"].append({"raw": u or (str(frm) if frm else None), "factor": f, "converted": True, "to": cv.get("to"),
                                       "where": where, "role": role, "cols": cols, "path": cv.get("_path")})
            return f
    panel["_unit_log"].append({"raw": u, "factor": 1.0, "converted": False, "where": where, "role": role, "cols": cols})
    return 1.0


def _check_units(panel: Dict[str, Any], pp: str, pid: str, warn, changes) -> None:
    log = panel.pop("_unit_log")
    panel.pop("_convs", None)
    panel.pop("_x_unit_auto", None)
    notes = panel.pop("_inherit_notes", None)
    if notes:
        warn.append({"code": "ERROR_UNIT_ASSUMED", "where": pid, "detail": "; ".join(sorted(set(notes)))})
    conv = [e for e in log if e["converted"]]
    raw_units: Dict[str, List[str]] = {}
    for e in log:
        if not e["converted"] and e["raw"]:
            raw_units.setdefault(e["raw"], []).extend(e["cols"])
    target = panel["y_unit"] or next((e["to"] for e in conv if e.get("to")), None)
    if not target and len(raw_units) == 1:
        target = next(iter(raw_units))
    eff = {C.normalize_unit(u) for u in raw_units}
    if conv and target:
        eff.add(C.normalize_unit(target))
    if len(eff) > 1:
        tgt = target or max(raw_units, key=lambda u: len(raw_units[u]))
        others = {u: c for u, c in raw_units.items() if C.normalize_unit(u) != C.normalize_unit(tgt)}
        sugg = []
        for u in others:
            fx = C.unit_factor(u, tgt)
            sugg.append(f'{{"from": "{u}", "factor": {fx:g}}}' if fx is not None else f'{{"from": "{u}", "factor": ?}}')
        detail = "; ".join(f"{u}: {', '.join(sorted(set(c)))}" for u, c in raw_units.items())
        raise SpecError("UNIT_CONFLICT", pp, f"source columns carry different units ({detail}) for one axis"
                        + (f"; if the header is right add to the affected series \"convert\": {', '.join(sugg)}" if sugg else "")
                        + "; if the header is a typo say so in panel.unit_note and convert; otherwise split the panel")
    src_unit = next(iter(raw_units)) if len(raw_units) == 1 else None
    if not panel["y_unit"] and (target or src_unit):
        panel["y_unit"] = target or src_unit
        changes.append({"what": f"panel {pid} y unit", "before": None, "after": panel["y_unit"], "reason": "taken from source column header", "by": "script"})
    if src_unit and panel["y_unit"] and C.normalize_unit(src_unit) != C.normalize_unit(panel["y_unit"]):
        exp = C.unit_factor(src_unit, panel["y_unit"])
        raise SpecError("UNIT_MISMATCH", pp + ".y_unit", f"source unit is '{src_unit}' ({', '.join(sorted(set(raw_units[src_unit])))}), spec says '{panel['y_unit']}'" +
                        (f"; add \"convert\": {{\"from\": \"{src_unit}\", \"factor\": {exp:g}}}" if exp else "; use the source unit"))
    seen = set()
    for e in conv:
        key = (e["raw"], e["factor"], tuple(e["cols"]))
        if key in seen:
            continue
        seen.add(key)
        to = panel["y_unit"]
        if e["raw"] and to:
            exp = C.unit_factor(e["raw"], to)
            if exp is not None and abs(exp - e["factor"]) > 1e-9 * max(1, abs(exp)):
                raise SpecError("UNIT_CONVERSION_WRONG", e.get("path") or pp + ".convert", f"{e['raw']} -> {to} needs factor {exp:g}, not {e['factor']:g}")
            if exp is None:
                warn.append({"code": "UNIT_CONVERSION_UNVERIFIED", "where": pid, "detail": f"factor {e['factor']:g} for {e['raw']}->{to} not in unit table"})
        changes.append({"what": f"panel {pid} unit conversion {', '.join(e['cols'])} ({e['role']})", "before": e["raw"], "after": to,
                        "reason": f"values x {e['factor']:g}" + (f"; {panel['unit_note']}" if panel.get("unit_note") else ""), "by": "spec"})
    panel["unit_conversions"] = [{"cols": e["cols"], "from": e["raw"], "to": panel["y_unit"], "factor": e["factor"], "role": e["role"]} for e in conv]
    panel["unit_partial"] = bool(conv and raw_units)  # some columns converted, others kept: a judgement about the headers


def build_plan(spec: Dict[str, Any], ws: Workspace, style: Dict[str, Any]) -> Tuple[Dict[str, Any], List[Dict[str, Any]], List[Dict[str, Any]]]:
    """Resolve every spec reference to source cells.  Returns (plan, soft_warnings, changes).
    Raises SpecError for problems the model must fix."""
    warn: List[Dict[str, Any]] = []
    changes: List[Dict[str, Any]] = []
    panels_in = spec.get("panels")
    if not isinstance(panels_in, list) or not panels_in:
        raise SpecError("SPEC_SCHEMA", "panels", "spec needs a non-empty 'panels' list")
    colors = list(style["_colors"])
    used_ids: set = set()
    plan_panels = []

    def uid(base: str) -> str:
        b, k = base, 2
        while b in used_ids:
            b = f"{base}-{k}"
            k += 1
        used_ids.add(b)
        return b

    errors: List[SpecError] = []
    for pi, p in enumerate(panels_in):
        try:
            panel = _plan_panel(pi, p, ws, style, colors, uid, warn, changes)
            plan_panels.append(panel)
        except SpecError as e:
            errors.append(e)
        except SpecErrors as es:
            errors.extend(es.errors)
    if errors:
        raise SpecErrors(errors)
    ids = [p["id"] for p in plan_panels]
    if len(set(ids)) != len(ids):
        raise SpecError("DUPLICATE_PANEL_ID", "panels", f"panel ids must be unique: {ids}")
    return {"panels": plan_panels}, warn, changes


def _plan_panel(pi, p, ws, style, colors, uid, warn, changes):
    if True:
        pp = f"panels[{pi}]"
        ptype = str(p.get("type", "bar")).lower()
        if ptype not in PANEL_TYPES:
            raise SpecError("UNKNOWN_TYPE", pp + ".type", f"'{ptype}' not in {sorted(PANEL_TYPES)}")
        pid = slug(p.get("id") or chr(97 + pi))
        conv = p.get("convert") or {}
        pconvs = [{**c, "_path": f"{pp}.convert"} for c in _as_list(conv)]
        factor = float(pconvs[0].get("factor", 1.0)) if pconvs else 1.0
        err_type = str(p.get("error", "sem" if ptype in ("bar", "dot", "line") else "none")).lower()
        if err_type not in ERROR_TYPES:
            raise SpecError("UNKNOWN_ERROR_TYPE", pp + ".error", f"'{err_type}' not in {sorted(ERROR_TYPES)}")
        agg = str(p.get("agg", "median" if ptype == "box" else "mean")).lower()
        panel: Dict[str, Any] = {
            "id": pid, "type": ptype, "title": p.get("title") or "", "x_label": p.get("x_label") or "",
            "y_label_raw": p.get("y_label") or "", "x_unit": p.get("x_unit"), "y_unit": p.get("y_unit"),
            "y_scale": str(p.get("y_scale", "linear")).lower(), "x_scale": str(p.get("x_scale", "linear")).lower(),
            "y_lim": p.get("y_lim"), "error": err_type, "agg": agg, "factor": factor,
            "show_points": bool(p.get("show_points", ptype in ("dot",) or False)), "stacked": bool(p.get("stacked", False)),
            "legend": p.get("legend"), "n_label": bool(p.get("n_label", False)), "series": [], "categories": [],
            "annotations": [], "source_units": set(), "error_note": p.get("error_note"),
            "unit_note": p.get("unit_note"), "_unit_log": [], "_convs": pconvs,
        }
        if ptype == "heatmap":
            panel.pop("_unit_log"), panel.pop("_convs")
            _plan_heatmap(p, pp, panel, ws, uid, style, warn)
            return panel
        series_in = p.get("series")
        if not isinstance(series_in, list) or not series_in:
            raise SpecError("SPEC_SCHEMA", pp + ".series", "need a non-empty 'series' list")
        cats_order = [str(c) for c in (p.get("categories") or [])]
        perr: List[SpecError] = []
        for si, s in enumerate(series_in):
            sp = f"{pp}.series[{si}]"
            name = str(s.get("name", f"Series {si + 1}"))
            color = s.get("color") or colors[si % len(colors)]
            ser = {"name": name, "color": color, "marks": [], "slug": slug(name)}
            panel["_convs"] = [{**c, "_path": f"{sp}.convert"} for c in _as_list(s.get("convert"))] + pconvs
            if ptype in CATEGORICAL:
                data = s.get("data")
                if not isinstance(data, dict) or not data:
                    raise SpecError("SPEC_SCHEMA", sp + ".data", "categorical panels need data: {category: ref}")
                for cat, ref in data.items():
                    cat = str(cat)
                    if cat not in cats_order:
                        cats_order.append(cat)
                    try:
                        ser["marks"].append(_plan_cat_mark(ref, f"{sp}.data[{cat!r}]", pid, name, cat, panel, ws, uid, warn))
                    except SpecError as e:
                        perr.append(e)
            else:
                try:
                    ser["marks"].extend(_plan_xy_marks(s, sp, pid, name, panel, ws, uid, warn))
                except SpecError as e:
                    perr.append(e)
            panel["series"].append(ser)
        if perr:
            raise SpecErrors(perr)
        panel["categories"] = cats_order
        # units ------------------------------------------------------------------------------
        panel.pop("source_units", None)
        _check_units(panel, pp, pid, warn, changes)
        if panel["y_unit"] == "%" and _all_values(panel) and max(abs(v) for v in _all_values(panel)) <= 1.0:
            warn.append({"code": "PERCENT_MAGNITUDE", "where": pid, "detail": "axis unit is % but all values are within [-1, 1]; check fraction vs percent"})
        if panel["y_scale"] == "log":
            bad = [v for v in _all_values(panel) if v <= 0]
            if bad:
                raise SpecError("LOG_NONPOSITIVE", pp + ".y_scale", f"{len(bad)} values <= 0 cannot be drawn on a log axis (would be silently dropped)")
        for ai, a in enumerate(p.get("annotations") or []):
            panel["annotations"].append(_plan_annotation(a, f"{pp}.annotations[{ai}]", panel, ws))
        panel["y_label"] = _label_with_unit(panel["y_label_raw"], panel["y_unit"], style.get("unit_format", "paren"), pp + ".y_label")
        if panel["x_unit"]:
            panel["x_label"] = _label_with_unit(panel["x_label"], panel["x_unit"], style.get("unit_format", "paren"), pp + ".x_label")
        return panel


def _all_values(panel: Dict[str, Any]) -> List[float]:
    out = []
    for s in panel["series"]:
        for m in s["marks"]:
            if m.get("value") is not None:
                out.append(m["value"])
            out.extend(pt["value"] for pt in m.get("points", []))
            if m.get("error"):
                out.extend(v for v in (m["error"].get("lo"), m["error"].get("hi")) if v is not None)
    return out


def _plan_cat_mark(ref, path, pid, sname, cat, panel, ws: Workspace, uid, warn) -> Dict[str, Any]:
    base = uid(f"m-{pid}-{slug(sname)}-{slug(cat)}")
    mark: Dict[str, Any] = {"id": base, "series": sname, "category": cat, "points": [], "error": None}
    if isinstance(ref, dict) and panel["type"] == "box" and any(k in ref for k in ("q1", "median", "q3")):
        return _plan_summary_box(ref, path, panel, ws, mark)
    if isinstance(ref, dict) and panel["type"] == "box" and "value" in ref:
        raise SpecError("SUMMARY_BOX_INCOMPLETE", path, "a box from summary cells needs q1, median, q3, whisker_lo, whisker_hi "
                        "(one cell each); or give the raw replicate range instead of a summary")
    if isinstance(ref, dict) and "value" in ref:  # summary values given in the table
        vrec = _single_cell(ws, ref["value"], path + ".value")
        f = _unit_fac(panel, vrec, "value", path + ".value")
        mark.update({"value": vrec[0]["value"] * f, "source_value": vrec[0]["value"], "cells": [cell_brief(vrec[0])], "factor": f,
                     "derivation": "value read directly from cell" + (f" x {f:g} (unit conversion)" if f != 1.0 else ""), "n": None})
        if ref.get("n"):
            nrec = _single_cell(ws, ref["n"], path + ".n")
            nv = nrec[0]["value"]
            if nv is None or nv < 1 or abs(nv - round(nv)) > 1e-9:
                raise SpecError("N_NOT_POSITIVE_INTEGER", path + ".n", f"n cell {nrec[0]['cell']} = '{nrec[0]['raw']}' is not a positive whole number")
            mark["n"] = int(round(nv))
            mark["n_cells"] = [cell_brief(nrec[0])]
        et = panel["error"]
        if ref.get("err") is not None:
            if et in ("none",):
                raise SpecError("ERROR_TYPE_UNDECLARED", path, "error cell given but panel.error is 'none'; set sd/sem/ci95/given")
            erec = _single_cell(ws, ref["err"], path + ".err")
            if erec[0]["value"] < 0:
                raise SpecError("ERROR_NEGATIVE", path + ".err", f"error cell {erec[0]['cell']} = {erec[0]['raw']}: an SD/SEM/CI half-width "
                                "cannot be negative; check the cell (a sign error, or a lower bound given as 'lo')")
            fe = _unit_fac(panel, erec, "error", path + ".err", inherit=(f, _source_unit(vrec)))
            e = erec[0]["value"] * fe
            mark["error"] = {"type": et, "half": e, "lo": mark["value"] - e, "hi": mark["value"] + e, "cells": [cell_brief(erec[0])], "factor": fe,
                             "derivation": f"value ± cell {erec[0]['cell']} ({et})"}
        elif ref.get("lo") is not None and ref.get("hi") is not None:
            lrec = _single_cell(ws, ref["lo"], path + ".lo")
            hrec = _single_cell(ws, ref["hi"], path + ".hi")
            inh = (f, _source_unit(vrec))
            lo, hi = lrec[0]["value"] * _unit_fac(panel, lrec, "error", path + ".lo", inh), hrec[0]["value"] * _unit_fac(panel, hrec, "error", path + ".hi", inh)
            if lo > hi:
                raise SpecError("ERROR_BOUNDS_SWAPPED", path, f"lo {lo} > hi {hi}; swap the cells")
            if not (lo <= mark["value"] <= hi):
                warn.append({"code": "VALUE_OUTSIDE_BOUNDS", "where": base, "detail": f"value {mark['value']} not within [{lo}, {hi}]"})
            mark["error"] = {"type": et if et != "none" else "given", "lo": lo, "hi": hi, "half": None,
                             "cells": [cell_brief(lrec[0]), cell_brief(hrec[0])], "derivation": "absolute bounds from cells"}
        return mark
    recs = ws.records(ref, path)
    good, excluded = numeric(recs, path)
    f = _unit_fac(panel, good, "value", path)
    vals = [r["value"] for r in good]
    st = stats(vals)
    if excluded:
        warn.append({"code": "MISSING_VALUES_EXCLUDED", "where": base, "detail": [f"{e['cell']}={e['raw']}" for e in excluded]})
    agg = panel["agg"]
    center = st["median"] if agg == "median" else st["mean"]
    mark.update({"value": center * f, "source_value": center, "n": st["n"], "cells": [cell_brief(r) for r in good],
                 "excluded_cells": [cell_brief(e) for e in excluded], "factor": f,
                 "derivation": f"{agg} of {st['n']} cells" + (f" x {f:g} (unit conversion)" if f != 1.0 else ""), "stats_source_units": st})
    mark["points"] = [{"value": r["value"] * f, "cell": cell_brief(r)} for r in good]
    et = panel["error"]
    if et in ("sd", "sem", "ci95") and st["n"] > 1:
        e = st[et] * f
        mark["error"] = {"type": et, "half": e, "lo": center * f - e, "hi": center * f + e,
                         "derivation": f"{et} of the same {st['n']} cells" + (" (t-based, n-1 df)" if et == "ci95" else " (n-1 denominator)" if et == "sd" else "")}
    elif et == "range":
        mark["error"] = {"type": "range", "lo": st["min"] * f, "hi": st["max"] * f, "half": None, "derivation": "min-max of cells"}
    elif et in ("sd", "sem", "ci95") and st["n"] <= 1:
        warn.append({"code": "ERROR_N1", "where": base, "detail": "only one value; no error bar drawn"})
    if panel["type"] == "box":
        s = sorted(vals)
        q1, q2, q3 = percentile(s, .25), percentile(s, .5), percentile(s, .75)
        iqr = q3 - q1
        lo_w = min(v for v in s if v >= q1 - 1.5 * iqr)
        hi_w = max(v for v in s if v <= q3 + 1.5 * iqr)
        mark["box"] = {k: v * f for k, v in {"q1": q1, "median": q2, "q3": q3, "whisker_lo": lo_w, "whisker_hi": hi_w}.items()}
        mark["box"]["outliers"] = [v * f for v in s if v < lo_w or v > hi_w]
        mark["value"] = q2 * f
        mark["derivation"] = f"Tukey box of {st['n']} cells: quartiles (linear interpolation), whiskers to last point within 1.5 IQR"
        mark["error"] = None
    return mark


def _single_cell(ws: Workspace, ref: Any, path: str) -> List[Dict[str, Any]]:
    """A summary value (mean, error, n, quartile) is one cell, never a range that happens to hold one number."""
    pr = C.parse_ref(str(ref))
    if not pr:
        raise SpecError("REF_SYNTAX", path, f"'{ref}' is not a cell reference like 'S1!C5' (rows start at 1)")
    if pr[1] != pr[3] or pr[2] != pr[4]:
        raise SpecError("SUMMARY_NOT_SINGLE", path, f"'{ref}' is a range; a summary value must reference exactly one cell")
    recs, _ = numeric(ws.records(str(ref), path), path, allow_missing=False)
    if len(recs) != 1:
        raise SpecError("SUMMARY_NOT_SINGLE", path, f"'{ref}' must hold exactly one numeric value")
    return recs


def _plan_summary_box(ref, path, panel, ws: Workspace, mark) -> Dict[str, Any]:
    keys = {"q1": ("q1",), "median": ("median",), "q3": ("q3",), "whisker_lo": ("whisker_lo", "min", "lo"), "whisker_hi": ("whisker_hi", "max", "hi")}
    box, cells, f = {}, [], None
    for k, names in keys.items():
        name = next((n for n in names if ref.get(n) is not None), None)
        if name is None:
            raise SpecError("SUMMARY_BOX_INCOMPLETE", path, f"summary box needs {k} (one cell); given keys {sorted(ref)}")
        rec = _single_cell(ws, ref[name], f"{path}.{name}")
        fk = _unit_fac(panel, rec, "value", f"{path}.{name}")
        f = fk if f is None else f
        if fk != f:
            raise SpecError("UNIT_CONFLICT", path, "the five box statistics come from columns with different units")
        box[k] = rec[0]["value"] * fk
        cells.append(cell_brief(rec[0]) | {"role": k})
    order = [box["whisker_lo"], box["q1"], box["median"], box["q3"], box["whisker_hi"]]
    if any(b < a for a, b in zip(order, order[1:])):
        raise SpecError("SUMMARY_BOX_ORDER", path, f"need whisker_lo <= q1 <= median <= q3 <= whisker_hi, got {order}")
    box["outliers"] = []
    mark.update({"value": box["median"], "source_value": box["median"] / (f or 1.0), "box": box, "cells": cells, "factor": f, "n": None,
                 "error": None, "points": [], "derivation": "box statistics read directly from five cells" + (f" x {f:g}" if f != 1.0 else "")})
    if ref.get("n"):
        nrec = _single_cell(ws, ref["n"], path + ".n")
        nv = nrec[0]["value"]
        if nv < 1 or abs(nv - round(nv)) > 1e-9:
            raise SpecError("N_NOT_POSITIVE_INTEGER", path + ".n", f"n cell {nrec[0]['cell']} = '{nrec[0]['raw']}' is not a positive whole number")
        mark["n"], mark["n_cells"] = int(round(nv)), [cell_brief(nrec[0])]
    return mark


def _check_pairing(a_recs, b_recs, what: str, sp: str, pid: str, sname: str, warn) -> None:
    """Two ranges of one table pair cell k with cell k. Column ranges must be on the same physical rows, row
    ranges in the same physical columns; x=A2:A4 with y=B3:B5 would silently pair row 2 with row 3."""
    same_sheet = [(a, b) for a, b in zip(a_recs, b_recs) if a["sheet_id"] == b["sheet_id"]]
    if len(same_sheet) < len(a_recs):
        warn.append({"code": "XY_DIFFERENT_TABLES", "where": f"{pid}/{sname}",
                     "detail": f"{what} come from different tables; points are paired by position - check both ranges cover the same samples"})
    vertical = len({r["column"] for r in b_recs}) == 1 and len(b_recs) > 1
    horizontal = len({r["row"] for r in b_recs}) == 1 and len(b_recs) > 1
    for a, b in same_sheet:
        bad = (a["row"] != b["row"]) if vertical else (a["column"] != b["column"]) if horizontal else (a["row"] != b["row"] and a["column"] != b["column"])
        if bad:
            raise SpecError("XY_ROWS_NOT_ALIGNED", sp, f"{what}: {a['cell']} is paired with {b['cell']} - "
                            f"{'rows' if vertical or not horizontal else 'columns'} differ. Give ranges on the same "
                            f"{'rows' if vertical or not horizontal else 'columns'} (e.g. A2:A4 with B2:B4)")


def _plan_xy_marks(s, sp, pid, sname, panel, ws: Workspace, uid, warn) -> List[Dict[str, Any]]:
    if isinstance(s.get("table"), str) and s.get("x_col") and s.get("y_col"):
        xr = ws.tidy_records({"table": s["table"], "col": s["x_col"], "where": s.get("where")}, sp + ".x_col", keep_empty=True)
        yr = ws.tidy_records({"table": s["table"], "col": s["y_col"], "where": s.get("where")}, sp + ".y_col", keep_empty=True)
    else:
        if "x" not in s or "y" not in s:
            raise SpecError("SPEC_SCHEMA", sp, "scatter/line series need x and y references")
        # blanks are kept as placeholders so x, y and err stay paired by source row, never by position after dropping blanks
        xr, yr = ws.records(s["x"], sp + ".x", keep_empty=True), ws.records(s["y"], sp + ".y", keep_empty=True)
    if len(xr) != len(yr):
        raise SpecError("LENGTH_MISMATCH", sp, f"x covers {len(xr)} cells, y covers {len(yr)}: give ranges of the same shape (same rows)")
    er = None
    if s.get("err"):
        er = ws.records(s["err"], sp + ".err", keep_empty=True)
        if len(er) != len(yr):
            raise SpecError("LENGTH_MISMATCH", sp + ".err", f"err covers {len(er)} cells, y covers {len(yr)}: give ranges of the same shape")
    _check_pairing(xr, yr, "x and y", sp, pid, sname, warn)
    if er is not None:
        _check_pairing(er, yr, "err and y", sp + ".err", pid, sname, warn)
    ynum = [r for r in yr if r["kind"] in ("num", "pct")]
    _check_pct_mix(ynum, sp + ".y")
    f = _unit_fac(panel, ynum, "value", sp + ".y")
    fe = _unit_fac(panel, er, "error", sp + ".err", inherit=(f, _source_unit(ynum, sp + ".y"))) if er is not None else f
    xu = _source_unit([r for r in xr if r["kind"] in ("num", "pct")], sp + ".x")
    if xu and panel.get("x_unit") and C.normalize_unit(xu) != C.normalize_unit(panel["x_unit"]):
        raise SpecError("UNIT_CONFLICT", sp + ".x", f"x cells are in '{xu}' but the panel x axis is '{panel['x_unit']}'"
                        + (" (set by an earlier series)" if panel.get("_x_unit_auto") else "") + ": put series with different x units in separate panels, or convert the source first")
    if not panel.get("x_unit") and xu:
        panel["x_unit"], panel["_x_unit_auto"] = xu, True
    marks, dropped, no_err = [], [], []
    for k, (a, b) in enumerate(zip(xr, yr)):
        if a["kind"] == "empty" and b["kind"] == "empty":
            continue
        if a["kind"] not in ("num", "pct") or b["kind"] not in ("num", "pct"):
            if all(r["kind"] in ("missing", "empty", "num", "pct") for r in (a, b)):
                dropped.append(f"{a['cell']}={a['raw'] or 'blank'}/{b['cell']}={b['raw'] or 'blank'}")
                continue
            raise SpecError("NON_NUMERIC_IN_RANGE", sp, f"pair {a['cell']}='{a['raw']}', {b['cell']}='{b['raw']}' is not numeric")
        m = {"id": uid(f"m-{pid}-{slug(sname)}-pt{k + 1}"), "series": sname, "category": None, "x": a["value"],
             "value": b["value"] * f, "source_value": b["value"], "cells": [cell_brief(a), cell_brief(b)], "factor": f,
             "cell_roles": ["x", "y"], "derivation": "x,y read directly from cells" + (f"; y x {f:g} (unit conversion)" if f != 1.0 else ""), "error": None, "n": None}
        if er is not None and er[k]["kind"] not in ("num", "pct"):
            no_err.append(f"{er[k]['cell']}={er[k]['raw'] or 'blank'}")
        if er is not None and er[k]["kind"] in ("num", "pct"):
            if er[k]["value"] < 0:
                raise SpecError("ERROR_NEGATIVE", sp + ".err", f"error cell {er[k]['cell']} = {er[k]['raw']} is negative; an error half-width cannot be")
            e = er[k]["value"] * fe
            m["error"] = {"type": panel["error"] if panel["error"] != "none" else "given", "half": e, "lo": m["value"] - e, "factor": fe,
                          "hi": m["value"] + e, "cells": [cell_brief(er[k])], "derivation": f"value ± cell {er[k]['cell']}" + (f" x {fe:g}" if fe != 1.0 else "")}
        marks.append(m)
    if dropped:
        warn.append({"code": "MISSING_VALUES_EXCLUDED", "where": f"{pid}/{sname}", "detail": dropped})
    if no_err:
        warn.append({"code": "ERROR_VALUE_MISSING", "where": f"{pid}/{sname}", "detail": f"no error bar for these rows: {no_err}"})
    if not marks:
        raise SpecError("RANGE_EMPTY", sp, "no numeric x/y pairs")
    if panel["type"] == "line":
        xs = [m["x"] for m in marks]
        if any(b < a for a, b in zip(xs, xs[1:])):
            warn.append({"code": "LINE_X_NOT_SORTED", "where": f"{pid}/{sname}", "detail": "x values are not increasing; line follows source row order"})
    if panel["x_scale"] == "log" and any(m["x"] <= 0 for m in marks):
        raise SpecError("LOG_NONPOSITIVE", sp + ".x", "x <= 0 on a log axis")
    return marks


def _plan_heatmap(p, pp, panel, ws: Workspace, uid, style, warn) -> None:
    if not p.get("matrix"):
        raise SpecError("SPEC_SCHEMA", pp + ".matrix", "heatmap needs 'matrix': 'S1!B2:F9'")
    pr = C.parse_ref(p["matrix"])
    if not pr:
        raise SpecError("REF_SYNTAX", pp + ".matrix", "use 'S1!B2:F9'")
    sid, r0, c0, r1, c1 = pr
    if sid not in ws.sheets:
        raise SpecError("SHEET_NOT_FOUND", pp + ".matrix", f"unknown sheet {sid}")

    def labels(key, n):
        v = p.get(key)
        if isinstance(v, str):
            recs = ws.records(v, f"{pp}.{key}")
            if len(recs) != n:
                raise SpecError("LENGTH_MISMATCH", f"{pp}.{key}", f"{len(recs)} labels for {n} rows/cols")
            return [r["raw"] for r in recs], [cell_brief(r) for r in recs]
        if isinstance(v, list) and len(v) == n:
            return [str(x) for x in v], None
        return [str(i + 1) for i in range(n)], None

    rows, rcells = labels("row_labels", r1 - r0 + 1)
    cols, ccells = labels("col_labels", c1 - c0 + 1)
    cells = []
    f = panel["factor"]
    for i, r in enumerate(range(r0, r1 + 1)):
        for j, c in enumerate(range(c0, c1 + 1)):
            rec = ws.record(sid, r, c)
            v = rec["value"] * f if rec["kind"] in ("num", "pct") else None
            if v is None and rec["kind"] not in ("empty", "missing"):
                raise SpecError("NON_NUMERIC_IN_RANGE", pp + ".matrix", f"{rec['cell']}='{rec['raw']}' is text")
            cells.append({"id": uid(f"m-{pid_safe(panel['id'])}-r{i + 1}c{j + 1}"), "row": rows[i], "col": cols[j], "value": v,
                          "source_value": rec["value"], "cells": [cell_brief(rec)], "derivation": "cell value", "i": i, "j": j})
    vals = [c["value"] for c in cells if c["value"] is not None]
    if not vals:
        raise SpecError("RANGE_EMPTY", pp + ".matrix", "no numeric cells")
    missing = [c["cells"][0]["cell"] for c in cells if c["value"] is None]
    if missing:
        warn.append({"code": "MISSING_VALUES_EXCLUDED", "where": panel["id"], "detail": missing[:20]})
    vmin, vmax = p.get("vmin"), p.get("vmax")
    diverging = bool(p.get("diverging", min(vals) < 0 < max(vals)))
    if vmin is None or vmax is None:
        if diverging:
            m = max(abs(min(vals)), abs(max(vals)))
            vmin, vmax = -m, m
        else:
            vmin, vmax = min(vals), max(vals)
    panel.update({"rows": rows, "cols": cols, "row_cells": rcells, "col_cells": ccells, "cells": cells, "vmin": float(vmin),
                  "vmax": float(vmax), "cmap": p.get("cmap") or (style.get("cmap_diverging") if diverging else style.get("cmap")),
                  "value_label": p.get("value_label") or "", "annotate": bool(p.get("annotate", len(cells) <= 64)),
                  "series": [], "categories": []})
    panel["source_units"] = set()
    u = panel["y_unit"] or _source_unit([c["cells"][0] | {"kind": "num"} for c in cells[:1]])
    panel["value_label_full"] = _label_with_unit(panel["value_label"], u, style.get("unit_format", "paren"), pp + ".value_label") if u else panel["value_label"]
    panel["y_label"] = ""


def pid_safe(s: str) -> str:
    return slug(s)


def _plan_annotation(a, path, panel, ws: Workspace) -> Dict[str, Any]:
    typ = str(a.get("type", "sig")).lower()
    src = a.get("source")
    if not src:
        raise SpecError("ANNOTATION_UNSOURCED", path, "every significance mark / annotation needs 'source': a cell ref or a verbatim quote from the paper")
    out = {"type": typ, "label": str(a.get("label", "")), "source": src}
    if typ == "sig":
        ends = []
        for key in ("from", "to"):
            ref = str(a.get(key, ""))
            sname, _, cat = ref.partition("|") if "|" in ref else ("", "", ref)
            found = None
            for s in panel["series"]:
                for m in s["marks"]:
                    if m.get("category") == cat and (not sname or s["name"] == sname):
                        found = m
            if not found:
                raise SpecError("ANNOTATION_TARGET", f"{path}.{key}", f"'{ref}' not found; use 'Series|Category'")
            ends.append(found["id"])
        out["marks"] = ends
    return out


# =========================================================================== figure geometry
def figure_size(spec_fig: Dict[str, Any], style: Dict[str, Any], n_panels: int) -> Tuple[float, float, int, int]:
    w = spec_fig.get("width_mm") or spec_fig.get("width")
    widths = style.get("width_mm", {})
    if isinstance(w, str):
        w = widths.get(w, widths.get("double", 175))
    if not w:
        w = widths.get("single", 85) if n_panels == 1 else widths.get("double", 175)
    layout = spec_fig.get("layout")
    if isinstance(layout, list) and len(layout) == 2:
        rows, cols = int(layout[0]), int(layout[1])
    else:
        cols = min(n_panels, 2 if float(w) < 120 else 3)
        rows = math.ceil(n_panels / cols)
    if rows * cols < n_panels:
        rows = math.ceil(n_panels / cols)
    h = spec_fig.get("height_mm") or min(rows * style.get("panel_height_mm", 55), style.get("max_height_mm", 230))
    return float(w), float(h), rows, cols


# =========================================================================== render
def font_stack(style: Dict[str, Any], fonts: Dict[str, Any], need_cjk: bool, override: Optional[str]) -> Tuple[List[str], List[str]]:
    notes = []
    avail = set()
    try:
        from matplotlib import font_manager as fm

        avail = {f.name for f in fm.fontManager.ttflist}
    except Exception:
        pass
    prefs = ([override] if override else []) + list(style.get("font_prefs") or [])
    latin = next((f for f in prefs if f in avail), None)
    if override and latin != override:
        notes.append(f"font '{override}' not installed; using '{latin}'")
    if not latin:
        latin = "DejaVu Sans"
        notes.append("none of the preferred Latin fonts installed; using DejaVu Sans")
    elif prefs and latin != prefs[0]:
        notes.append(f"preferred font '{prefs[0]}' not installed; substituted '{latin}' (metric-compatible where possible)")
    stack = [latin]
    if need_cjk:
        cjk = next((f for f in (style.get("cjk_prefs") or []) + C.CJK_SANS if f in avail), None)
        if cjk:
            stack.append(cjk)
        else:
            notes.append("CJK_FONT_MISSING: no CJK font visible to matplotlib")
    return stack, notes


def _texts_of_plan(plan, spec) -> List[str]:
    out = [spec.get("figure", {}).get("title") or ""]
    for p in plan["panels"]:
        out += [p.get("title", ""), p.get("x_label", ""), p.get("y_label", ""), p.get("value_label_full", "")]
        out += [s["name"] for s in p["series"]] + list(p.get("categories", []))
        out += list(p.get("rows", [])) + list(p.get("cols", []))
        out += [a.get("label", "") for a in p.get("annotations", [])]
    return [t for t in out if t]


def render(plan: Dict[str, Any], spec: Dict[str, Any], style: Dict[str, Any], fonts: Dict[str, Any], out_base: Path,
           dpi: int, transparent: bool) -> Dict[str, Any]:
    """Draw and save SVG/PDF/PNG.  Returns registry with marks, texts, layout issues, warnings."""
    import matplotlib

    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib import ticker
    from matplotlib.lines import Line2D
    from matplotlib.patches import Patch, Rectangle

    fig_spec = spec.get("figure", {}) or {}
    texts = _texts_of_plan(plan, spec)
    need_cjk = any(C.has_cjk(t) for t in texts)
    stack, font_notes = font_stack(style, fonts, need_cjk, fig_spec.get("font"))
    fs = float(fig_spec.get("font_size_pt") or style.get("font_size_pt", 7))
    lw = float(style.get("line_width_pt", 0.75))
    alw = float(style.get("axis_line_width_pt", 0.6))
    ms = float(style.get("marker_size_pt", 3))
    spines = style.get("spines", ["left", "bottom"])
    rc = {
        "svg.fonttype": "none", "pdf.fonttype": 42, "ps.fonttype": 42, "svg.hashsalt": "source-bound-chart",
        "font.family": stack, "font.size": fs, "axes.labelsize": fs, "axes.titlesize": fs, "xtick.labelsize": fs,
        "ytick.labelsize": fs, "legend.fontsize": fs, "axes.linewidth": alw, "lines.linewidth": lw,
        "xtick.major.width": alw, "ytick.major.width": alw, "xtick.major.size": style.get("tick_length_pt", 2.5),
        "ytick.major.size": style.get("tick_length_pt", 2.5), "xtick.direction": style.get("tick_direction", "out"),
        "ytick.direction": style.get("tick_direction", "out"), "axes.spines.top": "top" in spines,
        "axes.spines.right": "right" in spines, "legend.frameon": False, "axes.unicode_minus": True,
        "path.simplify": False, "axes.formatter.useoffset": False, "figure.dpi": 100, "mathtext.default": "regular",
        "axes.titleweight": "normal", "savefig.transparent": transparent,
    }
    # gene / species names set in italics wherever they appear in labels (figure.italic_terms): mathtext with the
    # figure's own font, so SVG keeps <text>/<tspan> with font-style italic and the PDF embeds the italic face
    _ITALIC[:] = sorted({str(t) for t in (fig_spec.get("italic_terms") or []) if re.fullmatch(r"[A-Za-z0-9]+", str(t))}, key=len, reverse=True)
    if _ITALIC:
        rc.update({"mathtext.fontset": "custom", "mathtext.it": f"{stack[0]}:italic", "mathtext.rm": stack[0], "mathtext.default": "regular"})
    w_mm, h_mm, rows, cols = figure_size(fig_spec, style, len(plan["panels"]))
    reg: Dict[str, Any] = {"marks": {}, "texts": [], "font_stack": stack, "font_notes": font_notes, "size_mm": [w_mm, h_mm],
                           "grid": [rows, cols], "auto_fixes": [], "warnings": [], "font_size_pt": fs, "panels": {}}
    with plt.rc_context(rc), warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        attempt_rot = 0
        for attempt in range(3):
            fig = plt.figure(figsize=(w_mm / 25.4, h_mm / 25.4), layout="constrained")
            try:
                fig.get_layout_engine().set(w_pad=1.5 / 72, h_pad=1.5 / 72, wspace=0.04, hspace=0.06)
            except Exception:
                pass
            gs = fig.add_gridspec(rows, cols)
            reg["marks"] = {}
            axes = {}
            for i, panel in enumerate(plan["panels"]):
                ax = fig.add_subplot(gs[i // cols, i % cols])
                ax.set_gid(f"ax-{panel['id']}")
                axes[panel["id"]] = ax
                _draw_panel(ax, fig, panel, style, reg, lw, ms, attempt_rot, Line2D, Patch, Rectangle, ticker)
            fig.canvas.draw()
            overl = _xtick_overlaps(fig, axes)
            if overl and attempt < 2:
                attempt_rot = 30 if attempt == 0 else 90
                reg["auto_fixes"].append({"what": "x tick labels overlapped", "action": f"rotate {attempt_rot} deg", "panels": overl})
                plt.close(fig)
                continue
            break
        _place_panel_labels(fig, axes, plan, style, reg)
        try:
            fig.set_layout_engine("none")
        except Exception:
            pass
        fig.canvas.draw()
        reg["layout"] = _layout_audit(fig, axes, plan)
        out_base.parent.mkdir(parents=True, exist_ok=True)
        svg, pdf, png = out_base.with_suffix(".svg"), out_base.with_suffix(".pdf"), out_base.with_suffix(".png")
        fig.savefig(svg, format="svg", metadata={"Date": None, "Creator": "source-bound chart skill"})
        fig.savefig(pdf, format="pdf", metadata={"CreationDate": None, "ModDate": None, "Creator": "source-bound chart skill"})
        fig.savefig(png, format="png", dpi=dpi, metadata={"Software": "source-bound chart skill"})
        plt.close(fig)
    for w in caught:
        msg = str(w.message)
        if "Glyph" in msg and "missing" in msg:
            reg["warnings"].append({"code": "GLYPH_MISSING", "detail": msg[:200]})
        elif "font family" in msg.lower() and "not found" in msg.lower():
            reg["warnings"].append({"code": "FONT_NOT_FOUND", "detail": msg[:200]})
    reg["files"] = {"svg": str(svg), "pdf": str(pdf), "png": str(png)}
    reg["dpi"] = dpi
    return reg


def _fmt_axis(ax, which, scale, ticker):
    axis = ax.yaxis if which == "y" else ax.xaxis
    if scale == "log":
        (ax.set_yscale if which == "y" else ax.set_xscale)("log")
        axis.set_major_formatter(ticker.FuncFormatter(lambda v, _: f"{v:g}"))
        axis.set_minor_formatter(ticker.NullFormatter())
    else:
        f = ticker.ScalarFormatter(useOffset=False)
        f.set_scientific(False)
        axis.set_major_formatter(f)


_ITALIC: List[str] = []


def _it(s: Any) -> Any:
    """Wrap italic terms of figure.italic_terms as mathtext; other text unchanged (a lone '$' is escaped)."""
    if not _ITALIC or not isinstance(s, str) or not s:
        return s
    pat = re.compile(r"(?<![A-Za-z0-9])(" + "|".join(re.escape(t) for t in _ITALIC) + r")(?![A-Za-z0-9])")
    if not pat.search(s):
        return s
    return pat.sub(lambda m: "$\\mathit{" + m.group(1) + "}$", s.replace("$", "\\$"))


def _draw_panel(ax, fig, panel, style, reg, lw, ms, rot, Line2D, Patch, Rectangle, ticker):
    ptype = panel["type"]
    marks = reg["marks"]
    info = {"type": ptype, "legend": False}
    reg["panels"][panel["id"]] = info
    if ptype == "heatmap":
        _draw_heatmap(ax, fig, panel, style, reg, Rectangle)
        return
    cats = panel["categories"]
    nS = len(panel["series"])
    if ptype in CATEGORICAL:
        group_w = 0.8
        bw = group_w / (1 if panel["stacked"] else max(nS, 1))
        stack_pos = {c: 0.0 for c in cats}  # positive segments stack upwards from 0, negative ones downwards
        stack_neg = {c: 0.0 for c in cats}
        for si, s in enumerate(panel["series"]):
            for m in s["marks"]:
                ci = cats.index(m["category"])
                x = ci if panel["stacked"] else ci + (si - (nS - 1) / 2) * bw
                m["_x"] = x
                if ptype == "bar":
                    neg = m["value"] < 0
                    base = (stack_neg if neg else stack_pos)[m["category"]] if panel["stacked"] else 0.0
                    bars = ax.bar([x], [m["value"]], width=bw * 0.86, bottom=base, color=s["color"],
                                  edgecolor=("black" if style.get("bar_edge") == "black" else "none"), linewidth=lw * 0.8, zorder=2)
                    bars[0].set_gid(m["id"] + "-bar")
                    marks[m["id"] + "-bar"] = {"mark": m, "role": "bar", "base": base, "panel": panel["id"], "series": s["name"], "color": s["color"]}
                    if panel["stacked"]:
                        (stack_neg if neg else stack_pos)[m["category"]] = base + m["value"]
                    top_shift = base
                elif ptype == "dot":
                    hw = bw * 0.32
                    ln, = ax.plot([x - hw, x + hw], [m["value"], m["value"]], color=s["color"], lw=lw * 1.6, zorder=4, solid_capstyle="butt")
                    ln.set_gid(m["id"] + "-center")
                    marks[m["id"] + "-center"] = {"mark": m, "role": "center", "panel": panel["id"], "series": s["name"], "color": s["color"]}
                    top_shift = 0.0
                else:  # box
                    b = m["box"]
                    bx = Rectangle((x - bw * 0.35, b["q1"]), bw * 0.7, b["q3"] - b["q1"], facecolor=s["color"], alpha=1.0,
                                   edgecolor="black", linewidth=lw * 0.8, zorder=2)
                    ax.add_patch(bx)
                    bx.set_gid(m["id"] + "-box")
                    marks[m["id"] + "-box"] = {"mark": m, "role": "box", "panel": panel["id"], "series": s["name"], "color": s["color"]}
                    md, = ax.plot([x - bw * 0.35, x + bw * 0.35], [b["median"]] * 2, color="black", lw=lw * 1.4, zorder=3, solid_capstyle="butt")
                    md.set_gid(m["id"] + "-median")
                    marks[m["id"] + "-median"] = {"mark": m, "role": "median", "panel": panel["id"], "series": s["name"]}
                    cw = bw * 0.18
                    wk, = ax.plot([x, x, float("nan"), x, x, float("nan"), x - cw, x + cw, float("nan"), x - cw, x + cw],
                                  [b["whisker_lo"], b["q1"], float("nan"), b["q3"], b["whisker_hi"], float("nan"),
                                   b["whisker_lo"], b["whisker_lo"], float("nan"), b["whisker_hi"], b["whisker_hi"]],
                                  color="black", lw=lw * 0.8, zorder=2)
                    wk.set_gid(m["id"] + "-whisker")
                    marks[m["id"] + "-whisker"] = {"mark": m, "role": "whisker", "panel": panel["id"], "series": s["name"]}
                    top_shift = 0.0
                e = m.get("error")
                if e and ptype != "box":
                    cw = bw * float(style.get("errorbar_cap_frac", 0.25))
                    lo, hi = e["lo"] + top_shift, e["hi"] + top_shift
                    eb, = ax.plot([x - cw, x + cw, float("nan"), x, x, float("nan"), x - cw, x + cw],
                                  [lo, lo, float("nan"), lo, hi, float("nan"), hi, hi], color="black", lw=lw, zorder=5,
                                  solid_capstyle="butt")
                    eb.set_gid(m["id"] + "-err")
                    marks[m["id"] + "-err"] = {"mark": m, "role": "errorbar", "panel": panel["id"], "series": s["name"], "shift": top_shift}
                if (panel["show_points"] or ptype == "dot") and m.get("points"):
                    pts = m["points"]
                    n = len(pts)
                    spread = bw * (0.5 if ptype != "dot" else 0.55)
                    for k, pt in enumerate(pts):
                        dx = 0.0 if n == 1 else (k / (n - 1) - 0.5) * spread
                        face = "white" if ptype == "bar" else s["color"]
                        pl, = ax.plot([x + dx], [pt["value"]], linestyle="none", marker="o", markersize=ms * (0.8 if ptype == "bar" else 1.0),
                                      markerfacecolor=face, markeredgecolor="#222222" if ptype == "bar" else "black",
                                      markeredgewidth=lw * 0.5, zorder=6, clip_on=False)
                        pid = f"{m['id']}-pt{k + 1}"
                        pl.set_gid(pid)
                        parent_w = bw * (0.86 if ptype == "bar" else 0.64 if ptype == "dot" else 0.7)
                        marks[pid] = {"mark": m, "role": "point", "point": pt, "panel": panel["id"], "series": s["name"], "color": face,
                                      "x_offset_frac": round(dx / parent_w, 9)}
                if ptype == "box":
                    for k, v in enumerate(m["box"]["outliers"]):
                        pl, = ax.plot([x], [v], linestyle="none", marker="o", markersize=ms * 0.8, markerfacecolor="none",
                                      markeredgecolor="black", markeredgewidth=lw * 0.6, zorder=6)
                        oid = f"{m['id']}-out{k + 1}"
                        pl.set_gid(oid)
                        marks[oid] = {"mark": m, "role": "outlier", "value": v, "panel": panel["id"], "series": s["name"]}
        ax.set_xticks(range(len(cats)))
        ax.set_xticklabels([_it(_wrap(c, 14) if len(cats) > 3 else c) for c in cats], rotation=rot, ha="right" if rot and rot < 90 else "center")
        ax.set_xlim(-0.6, len(cats) - 0.4)
        ax.tick_params(axis="x", length=0 if ptype != "box" else 0)
        if panel["y_scale"] != "log" and ptype == "bar":
            lows = _all_values(panel) + [0.0] + ([v for v in stack_neg.values()] if panel["stacked"] else [])
            ax.set_ylim(bottom=min(lows))
            if panel["stacked"]:
                ax.set_ylim(top=max([ax.get_ylim()[1]] + [v for v in stack_pos.values()]))
        if panel["n_label"]:
            for s in panel["series"]:
                for m in s["marks"]:
                    if m.get("n"):
                        t = ax.text(m["_x"], 0.0, f"n={m['n']}", transform=ax.get_xaxis_transform(), ha="center", va="bottom",
                                    fontsize=max(style.get("min_font_pt", 5), reg["font_size_pt"] - 1))
                        t.set_gid(f"{m['id']}-nlabel")
    else:  # scatter / line
        for si, s in enumerate(panel["series"]):
            xs = [m["x"] for m in s["marks"]]
            ys = [m["value"] for m in s["marks"]]
            if ptype == "line":
                ln, = ax.plot(xs, ys, color=s["color"], lw=lw * 1.3, zorder=3)
                ln.set_gid(f"m-{panel['id']}-{s['slug']}-line")
                marks[f"m-{panel['id']}-{s['slug']}-line"] = {"mark": None, "role": "line", "series": s["name"], "panel": panel["id"],
                                                               "points": [(m["x"], m["value"]) for m in s["marks"]], "color": s["color"],
                                                               "cells": [c for m in s["marks"] for c in m.get("cells", [])],
                                                               "point_ids": [m["id"] for m in s["marks"]]}
            for m in s["marks"]:
                e = m.get("error")
                if e:
                    cw = 0.012 * (max(xs) - min(xs) if len(xs) > 1 and max(xs) > min(xs) else 1.0)
                    eb, = ax.plot([m["x"] - cw, m["x"] + cw, float("nan"), m["x"], m["x"], float("nan"), m["x"] - cw, m["x"] + cw],
                                  [e["lo"], e["lo"], float("nan"), e["lo"], e["hi"], float("nan"), e["hi"], e["hi"]],
                                  color=s["color"], lw=lw, zorder=4)
                    eb.set_gid(m["id"] + "-err")
                    marks[m["id"] + "-err"] = {"mark": m, "role": "errorbar", "panel": panel["id"], "series": s["name"], "shift": 0.0}
                pl, = ax.plot([m["x"]], [m["value"]], linestyle="none", marker="o", markersize=ms, markerfacecolor=s["color"],
                              markeredgecolor="white" if ptype == "scatter" else s["color"], markeredgewidth=lw * 0.4, zorder=5)
                pl.set_gid(m["id"])
                marks[m["id"]] = {"mark": m, "role": "xy", "panel": panel["id"], "series": s["name"], "color": s["color"]}
        _fmt_axis(ax, "x", panel["x_scale"], ticker)
        xs_all = sorted({m["x"] for s in panel["series"] for m in s["marks"]})
        if ptype == "line" and panel["x_scale"] != "log" and 2 <= len(xs_all) <= 8:
            ax.set_xticks(xs_all)  # ticks at the measured x values (sampling times), as in most papers
    _fmt_axis(ax, "y", panel["y_scale"], ticker)
    if panel.get("y_lim"):
        ax.set_ylim(*panel["y_lim"])
    ax.set_xlabel(_it(panel.get("x_label") or ""))
    ax.set_ylabel(_it(panel.get("y_label") or ""))
    ax.xaxis.label.set_gid(f"xlabel-{panel['id']}")
    ax.yaxis.label.set_gid(f"ylabel-{panel['id']}")
    if panel.get("title"):
        ax.set_title(_it(panel["title"]))
        ax.title.set_gid(f"title-{panel['id']}")
    # significance brackets ----------------------------------------------------------
    if panel["annotations"]:
        ymax = max(_all_values(panel))
        ylo, yhi = ax.get_ylim()
        step = (yhi - ylo) * 0.07
        level = 0
        by_id = {m["id"]: m for s in panel["series"] for m in s["marks"]}
        for k, a in enumerate(panel["annotations"]):
            if a["type"] != "sig":
                continue
            m1, m2 = by_id[a["marks"][0]], by_id[a["marks"][1]]
            top = max(_mark_top(m1), _mark_top(m2), ymax) + step * (1 + level)
            level += 1
            br, = ax.plot([m1["_x"], m1["_x"], m2["_x"], m2["_x"]], [top - step * 0.3, top, top, top - step * 0.3], color="black", lw=lw * 0.8)
            br.set_gid(f"sig-{panel['id']}-{k + 1}")
            t = ax.text((m1["_x"] + m2["_x"]) / 2, top, a["label"], ha="center", va="bottom")
            t.set_gid(f"sig-{panel['id']}-{k + 1}-label")
            reg["marks"][f"sig-{panel['id']}-{k + 1}"] = {"mark": None, "role": "significance", "panel": panel["id"], "annotation": a}
        ax.set_ylim(top=max(ax.get_ylim()[1], top + step * 1.2))
    # legend --------------------------------------------------------------------------
    show_legend = panel["legend"] if panel["legend"] is not None else nS > 1
    if show_legend:
        handles = []
        for s in panel["series"]:
            if ptype in ("bar", "box"):
                handles.append(Patch(facecolor=s["color"], edgecolor="none", label=_it(s["name"])))
            elif ptype == "line":
                handles.append(Line2D([0], [0], color=s["color"], lw=lw * 1.3, marker="o", markersize=ms, label=_it(s["name"])))
            else:
                handles.append(Line2D([0], [0], color=s["color"], linestyle="none", marker="o", markersize=ms, label=_it(s["name"])))
        loc = style.get("legend_loc", "top")
        kw = dict(frameon=False, handlelength=1.0, handletextpad=0.4, columnspacing=0.9, borderaxespad=0.2)
        if loc == "top":
            leg = ax.legend(handles=handles, loc="lower center", bbox_to_anchor=(0.5, 1.0), ncol=min(len(handles), 4), **kw)
        elif loc == "right":
            leg = ax.legend(handles=handles, loc="upper left", bbox_to_anchor=(1.0, 1.0), **kw)
        else:
            leg = ax.legend(handles=handles, loc="best", **kw)
        leg.set_gid(f"legend-{panel['id']}")
        for k, (h, t) in enumerate(zip(leg.legend_handles, leg.get_texts())):
            h.set_gid(f"legend-{panel['id']}-h{k + 1}")
            t.set_gid(f"legend-{panel['id']}-t{k + 1}")
        info["legend"] = True


def _mark_top(m):
    vals = [m["value"]] + [p["value"] for p in m.get("points", [])]
    if m.get("error"):
        vals.append(m["error"]["hi"])
    if m.get("box"):
        vals.append(m["box"]["whisker_hi"])
    return max(vals)


def _wrap(s: str, width: int) -> str:
    if len(s) <= width or " " not in s:
        return s
    words, lines, cur = s.split(), [], ""
    for w in words:
        if cur and len(cur) + 1 + len(w) > width:
            lines.append(cur)
            cur = w
        else:
            cur = f"{cur} {w}".strip()
    lines.append(cur)
    return "\n".join(lines)


def _draw_heatmap(ax, fig, panel, style, reg, Rectangle):
    import matplotlib as mpl

    cmap = mpl.colormaps.get_cmap(panel["cmap"])
    norm = mpl.colors.Normalize(vmin=panel["vmin"], vmax=panel["vmax"])
    nr, nc = len(panel["rows"]), len(panel["cols"])
    for c in panel["cells"]:
        i, j = c["i"], c["j"]
        if c["value"] is None:
            r = Rectangle((j - 0.5, i - 0.5), 1, 1, facecolor="#EEEEEE", edgecolor="white", hatch="///", linewidth=0.3)
        else:
            r = Rectangle((j - 0.5, i - 0.5), 1, 1, facecolor=cmap(norm(c["value"])), edgecolor="white", linewidth=0.3)
        ax.add_patch(r)
        r.set_gid(c["id"])
        reg["marks"][c["id"]] = {"mark": c, "role": "cell", "panel": panel["id"], "series": None}
        if panel["annotate"] and c["value"] is not None:
            rgb = cmap(norm(c["value"]))[:3]
            lum = 0.2126 * rgb[0] + 0.7152 * rgb[1] + 0.0722 * rgb[2]
            t = ax.text(j, i, f"{c['value']:.3g}", ha="center", va="center", color="black" if lum > 0.5 else "white",
                        fontsize=max(style.get("min_font_pt", 5), reg["font_size_pt"] - 1))
            t.set_gid(c["id"] + "-label")
    ax.set_xlim(-0.5, nc - 0.5)
    ax.set_ylim(nr - 0.5, -0.5)
    ax.set_xticks(range(nc))
    ax.set_xticklabels(panel["cols"], rotation=90 if max(len(x) for x in panel["cols"]) > 4 else 0)
    ax.set_yticks(range(nr))
    ax.set_yticklabels(panel["rows"])
    ax.tick_params(length=0)
    for sp in ax.spines.values():
        sp.set_visible(False)
    sm = mpl.cm.ScalarMappable(norm=norm, cmap=cmap)
    cb = fig.colorbar(sm, ax=ax, fraction=0.06, pad=0.03)
    cb.ax.set_gid(f"cbar-{panel['id']}")
    cb.set_label(panel.get("value_label_full") or "")
    cb.outline.set_linewidth(0.4)
    if panel.get("title"):
        ax.set_title(panel["title"])
    ax.set_xlabel(panel.get("x_label") or "")
    reg["panels"][panel["id"]].update({"cmap": panel["cmap"], "vmin": panel["vmin"], "vmax": panel["vmax"]})


def _place_panel_labels(fig, axes, plan, style, reg):
    if len(plan["panels"]) < 2 and not (plan.get("force_labels")):
        return
    pl = style.get("panel_label", {})
    r = fig.canvas.get_renderer()
    W, H = fig.bbox.width, fig.bbox.height
    row_top: Dict[int, float] = {}
    for panel in plan["panels"]:
        ax = axes[panel["id"]]
        row = ax.get_subplotspec().rowspan.start
        row_top[row] = max(row_top.get(row, 0.0), ax.get_tightbbox(r).y1)
    for i, panel in enumerate(plan["panels"]):
        ax = axes[panel["id"]]
        tb = ax.get_tightbbox(r)
        tb = type(tb).from_extents(tb.x0, tb.y0, tb.x1, row_top[ax.get_subplotspec().rowspan.start])
        lab = panel["id"]
        lab = lab.upper() if pl.get("case") == "upper" else lab.lower()
        if pl.get("paren"):
            lab = f"({lab})"
        x = max(tb.x0, 1.0) / W
        y = min(tb.y1, H - 1.0) / H
        t = fig.text(x, y, lab, ha="left", va="top", fontsize=pl.get("size_pt", 8), fontweight=pl.get("weight", "bold"))
        t.set_gid(f"panel-label-{panel['id']}")


def _xtick_overlaps(fig, axes) -> List[str]:
    r = fig.canvas.get_renderer()
    bad = []
    for pid, ax in axes.items():
        boxes = [t.get_window_extent(r) for t in ax.get_xticklabels() if t.get_text()]
        for a, b in zip(boxes, boxes[1:]):
            if a.x1 > b.x0 + 0.5 and a.y0 < b.y1 and b.y0 < a.y1:
                bad.append(pid)
                break
    return bad


def _layout_audit(fig, axes, plan) -> Dict[str, Any]:
    """Text overlap / clipping / legend-over-data / panel alignment, from real renderer extents."""
    r = fig.canvas.get_renderer()
    W, H = fig.bbox.width, fig.bbox.height
    hidden = set()
    for a in fig.axes:
        for axis, lim in ((a.xaxis, a.get_xlim()), (a.yaxis, a.get_ylim())):
            lo, hi = min(lim), max(lim)
            for tk in axis.get_major_ticks() + axis.get_minor_ticks():
                loc = tk.get_loc()
                if loc is None or not (lo - 1e-9 * max(1, abs(lo)) <= loc <= hi + 1e-9 * max(1, abs(hi))):
                    hidden.add(id(tk.label1))
                    hidden.add(id(tk.label2))
    items = []
    for t in fig.findobj(match=lambda a: a.__class__.__name__ in ("Text", "Annotation")):
        try:
            if id(t) in hidden or not t.get_visible() or not t.get_text().strip():
                continue
            bb = t.get_window_extent(r)
        except Exception:
            continue
        if bb.width <= 0 or bb.height <= 0:
            continue
        items.append((t.get_gid() or f"text:{t.get_text()[:20]}", t.get_text(), bb, t.get_fontsize()))
    clipped = [{"text": txt[:40], "id": gid} for gid, txt, bb, _ in items if bb.x0 < -0.5 or bb.y0 < -0.5 or bb.x1 > W + 0.5 or bb.y1 > H + 0.5]
    overlaps = []
    for i in range(len(items)):
        for j in range(i + 1, len(items)):
            a, b = items[i][2], items[j][2]
            ix = min(a.x1, b.x1) - max(a.x0, b.x0)
            iy = min(a.y1, b.y1) - max(a.y0, b.y0)
            if ix > 0.5 and iy > 0.5 and ix * iy > 0.08 * min(a.width * a.height, b.width * b.height):
                overlaps.append({"a": items[i][1][:30], "b": items[j][1][:30], "ids": [items[i][0], items[j][0]]})
    legend_over = []
    for pid, ax in axes.items():
        leg = ax.get_legend()
        if not leg:
            continue
        lb = leg.get_window_extent(r)
        for art in ax.patches + ax.lines:
            gid = art.get_gid() or ""
            if not gid.startswith("m-"):
                continue
            ab = art.get_window_extent(r)
            if min(lb.x1, ab.x1) - max(lb.x0, ab.x0) > 1 and min(lb.y1, ab.y1) - max(lb.y0, ab.y0) > 1:
                legend_over.append({"panel": pid, "mark": gid})
                break
    lefts = {}
    for pid, ax in axes.items():
        ss = ax.get_subplotspec()
        lefts.setdefault(ss.colspan.start, []).append(round(ax.get_position().x0 * W, 1))
    misaligned = {str(k): v for k, v in lefts.items() if len(v) > 1 and max(v) - min(v) > 1.0}
    sizes = sorted({round(s, 2) for _, _, _, s in items})
    return {"text_items": len(items), "clipped": clipped, "overlaps": overlaps[:20], "legend_over_data": legend_over,
            "column_left_edges_misaligned": misaligned, "font_sizes_pt": sizes}


# =========================================================================== mark map
def make_mark_map(reg: Dict[str, Any], plan: Dict[str, Any], units: Dict[str, Optional[str]]) -> Dict[str, Any]:
    """svg element id -> {panel, role, series, category, value, unit, file, sheet, row, column, cell, src, cells, derivation}"""
    mm: Dict[str, Any] = {}
    for mid, r in reg["marks"].items():
        m = r.get("mark") or {}
        role = r["role"]
        e: Dict[str, Any] = {"panel": r["panel"], "role": role, "series": r.get("series"), "category": m.get("category"),
                             "unit": units.get(r["panel"])}
        cells: List[Dict[str, Any]] = []
        if role in ("bar", "center"):
            e.update(value=m["value"], n=m.get("n"), derivation=m.get("derivation"), base=r.get("base", 0.0))
            cells = m.get("cells", [])
        elif role == "errorbar":
            er = m["error"]
            e.update(lo=er["lo"], hi=er["hi"], half=er.get("half"), error_type=er.get("type"), shift=r.get("shift", 0.0),
                     n=m.get("n"), derivation=er.get("derivation"), value=m.get("value"), x=m.get("x"))
            cells = (m.get("cells", []) if not er.get("cells") else (m.get("cells", []) + er["cells"]))
        elif role == "point":
            e.update(value=r["point"]["value"], derivation="single replicate cell", x_offset_frac=r.get("x_offset_frac"))
            cells = [r["point"]["cell"]]
        elif role == "box":
            b = m["box"]
            e.update(q1=b["q1"], q3=b["q3"], value=b["median"], n=m.get("n"), derivation=m.get("derivation"))
            cells = m.get("cells", [])
        elif role == "median":
            e.update(value=m["box"]["median"], derivation="median of cells")
            cells = m.get("cells", [])
        elif role == "whisker":
            e.update(lo=m["box"]["whisker_lo"], hi=m["box"]["whisker_hi"], derivation="Tukey whiskers (1.5 IQR)")
            cells = m.get("cells", [])
        elif role == "outlier":
            e.update(value=r["value"], derivation="point beyond 1.5 IQR")
            cells = [c for c in m.get("cells", []) if abs((c.get("value") or 0) * 1.0 - r["value"]) < 1e-12] or m.get("cells", [])
        elif role == "xy":
            e.update(value=m["value"], x=m["x"], derivation=m.get("derivation"))
            cells = m.get("cells", [])
        elif role == "cell":
            e.update(value=m.get("value"), row_label=m.get("row"), col_label=m.get("col"), derivation="heatmap cell colour = value")
            cells = m.get("cells", [])
        elif role == "line":
            e.update(points=r.get("points"), point_ids=r.get("point_ids"), derivation="polyline through the series points in source row order")
            cells = r.get("cells", [])
        elif role == "significance":
            a = r["annotation"]
            e.update(label=a.get("label"), source=a.get("source"), marks=a.get("marks"), derivation="copied from cited source; not recomputed")
        fac = (m.get("error") or {}).get("factor", m.get("factor", 1.0)) if role == "errorbar" else m.get("factor", 1.0)
        if fac not in (None, 1.0) and role not in ("line", "significance"):
            e["unit_factor"] = fac
        if cells:
            c0 = cells[0]
            e.update(file=c0.get("file"), sheet=c0.get("sheet"), row=c0.get("row"), column=c0.get("column"), cell=c0.get("cell"))
            if len(cells) > 1:
                e["rows"] = sorted({c["row"] for c in cells})
            e["cells"] = cells
            e["src"] = src_string(cells)
        mm[mid] = {k: v for k, v in e.items() if v is not None}
    return mm


def data_to_marks(mark_map: Dict[str, Any]) -> Dict[str, List[str]]:
    rev: Dict[str, List[str]] = {}
    for mid, e in mark_map.items():
        for c in e.get("cells", []):
            key = f"{c.get('file')}" + (f"[{c['sheet']}]" if c.get("sheet") else "") + f"!{c.get('cell')}"
            rev.setdefault(key, []).append(mid)
    return dict(sorted(rev.items()))


# =========================================================================== SVG post-processing
def _fmt(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, float):
        return f"{v:.10g}"
    return str(v)


def src_string(cells: List[Dict[str, Any]]) -> str:
    """Compact 'file[sheet]!B5:B10' or list of cells."""
    if not cells:
        return ""
    groups: Dict[str, List[Dict[str, Any]]] = {}
    for c in cells:
        key = c.get("file", "") + (f"[{c['sheet']}]" if c.get("sheet") else "")
        groups.setdefault(key, []).append(c)
    parts = []
    for key, cs in groups.items():
        cols = {c["column"] for c in cs}
        rows = sorted(c["row"] for c in cs)
        if len(cols) == 1 and rows == list(range(rows[0], rows[-1] + 1)) and len(rows) > 1:
            col = cols.pop()
            parts.append(f"{key}!{col}{rows[0]}:{col}{rows[-1]}")
        else:
            parts.append(f"{key}!" + ",".join(c["cell"] for c in cs))
    return ";".join(parts)


def tag_svg(svg_path: Path, mark_map: Dict[str, Any], provenance: Dict[str, Any]) -> Dict[str, int]:
    tree = ET.parse(svg_path)
    root = tree.getroot()
    found = 0
    by_id = {el.get("id"): el for el in root.iter() if el.get("id")}
    for mid, entry in mark_map.items():
        el = by_id.get(mid)
        if el is None:
            continue
        found += 1
        el.set("data-role", entry.get("role", ""))
        el.set("data-src", entry.get("src", ""))
        for k in ("value", "lo", "hi", "n", "series", "category", "unit", "error_type"):
            if entry.get(k) not in (None, ""):
                el.set(f"data-{k.replace('_', '-')}", _fmt(entry[k]))
    desc = ET.Element(f"{{{SVG_NS}}}desc", {"id": "chart-provenance"})
    desc.text = json.dumps(provenance, ensure_ascii=False, sort_keys=True)
    root.insert(0, desc)
    tree.write(svg_path, encoding="utf-8", xml_declaration=True)
    return {"tagged": found, "expected": len(mark_map)}


# =========================================================================== SVG reading
_NUM = re.compile(r"[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?")


def _mat_mul(a, b):
    return (a[0] * b[0] + a[2] * b[1], a[1] * b[0] + a[3] * b[1], a[0] * b[2] + a[2] * b[3], a[1] * b[2] + a[3] * b[3],
            a[0] * b[4] + a[2] * b[5] + a[4], a[1] * b[4] + a[3] * b[5] + a[5])


def _parse_transform(s: Optional[str]):
    m = (1, 0, 0, 1, 0, 0)
    if not s:
        return m
    for name, args in re.findall(r"(\w+)\s*\(([^)]*)\)", s):
        v = [float(x) for x in _NUM.findall(args)]
        if name == "translate":
            t = (1, 0, 0, 1, v[0], v[1] if len(v) > 1 else 0)
        elif name == "translateX":
            t = (1, 0, 0, 1, v[0], 0)
        elif name == "translateY":
            t = (1, 0, 0, 1, 0, v[0])
        elif name == "scale":
            t = (v[0], 0, 0, v[1] if len(v) > 1 else v[0], 0, 0)
        elif name == "matrix" and len(v) == 6:
            t = tuple(v)
        elif name == "rotate":
            a = math.radians(v[0])
            cx, cy = (v[1], v[2]) if len(v) == 3 else (0, 0)
            t = _mat_mul(_mat_mul((1, 0, 0, 1, cx, cy), (math.cos(a), math.sin(a), -math.sin(a), math.cos(a), 0, 0)), (1, 0, 0, 1, -cx, -cy))
        else:
            continue
        m = _mat_mul(m, t)
    return m


def _apply(m, x, y):
    return m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]


def path_points(d: str) -> List[Tuple[float, float]]:
    """End points of an SVG path (absolute), enough for bboxes of rects/lines."""
    toks = re.findall(r"[MmLlHhVvCcSsQqTtAaZz]|" + _NUM.pattern, d or "")
    pts, x, y, sx, sy, cmd, i = [], 0.0, 0.0, 0.0, 0.0, None, 0
    nargs = {"M": 2, "L": 2, "H": 1, "V": 1, "C": 6, "S": 4, "Q": 4, "T": 2, "A": 7, "Z": 0}
    while i < len(toks):
        t = toks[i]
        if re.fullmatch(r"[A-Za-z]", t):
            cmd = t
            i += 1
            if cmd in "Zz":
                x, y = sx, sy
                pts.append((x, y))
                continue
        if cmd is None:
            break
        n = nargs[cmd.upper()]
        args = [float(a) for a in toks[i:i + n]]
        if len(args) < n:
            break
        i += n
        rel = cmd.islower()
        C_ = cmd.upper()
        if C_ == "H":
            x = x + args[0] if rel else args[0]
        elif C_ == "V":
            y = y + args[0] if rel else args[0]
        else:
            nx, ny = args[-2], args[-1]
            x, y = (x + nx, y + ny) if rel else (nx, ny)
        if C_ == "M":
            sx, sy = x, y
            cmd = "l" if rel else "L"
        pts.append((x, y))
    return pts


def read_svg(svg_path: Path) -> Dict[str, Any]:
    """Absolute geometry per id'd group: points from paths/uses/rects, colours, text."""
    root = ET.parse(svg_path).getroot()
    groups: Dict[str, Dict[str, Any]] = {}
    texts: List[Dict[str, Any]] = []
    ticks: Dict[str, List[Dict[str, Any]]] = {}

    def style_of(el):
        st = {}
        for part in (el.get("style") or "").split(";"):
            if ":" in part:
                k, v = part.split(":", 1)
                st[k.strip()] = v.strip()
        for k in ("fill", "stroke"):
            if el.get(k):
                st[k] = el.get(k)
        for k in ("fill", "stroke"):
            if st.get(k, "").strip().lower() in ("none", "transparent", ""):
                st.pop(k, None)
        return st

    attrs: Dict[str, Dict[str, str]] = {}

    def walk(el, m, chain):
        tag = el.tag.split("}")[-1]
        m = _mat_mul(m, _parse_transform(el.get("transform")))
        m = _mat_mul(m, _parse_transform(_style_dict(el.get("style")).get("transform")))
        eid = el.get("id")
        if eid:
            da = {k: v for k, v in el.attrib.items() if k.startswith("data-")}
            if da:
                attrs[eid] = da
        new_chain = chain + ([eid] if eid and tag == "g" else [])
        geo = None
        if tag == "path" and el.get("d") and not _in_defs(chain):
            geo = [_apply(m, *p) for p in path_points(el.get("d"))]
        elif tag == "use":
            x, y = float(el.get("x", 0)), float(el.get("y", 0))
            geo = [_apply(m, x, y)]
        elif tag == "rect" and not _in_defs(chain):
            x, y, w, h = (float(el.get(k, 0)) for k in ("x", "y", "width", "height"))
            geo = [_apply(m, x, y), _apply(m, x + w, y + h)]
        elif tag in ("line",):
            geo = [_apply(m, float(el.get("x1", 0)), float(el.get("y1", 0))), _apply(m, float(el.get("x2", 0)), float(el.get("y2", 0)))]
        elif tag in ("circle", "ellipse"):
            geo = [_apply(m, float(el.get("cx", 0)), float(el.get("cy", 0)))]
        elif tag == "text":
            content = "".join(el.itertext())
            x, y = float(_NUM.findall(el.get("x", "0"))[0]) if el.get("x") else 0.0, float(_NUM.findall(el.get("y", "0"))[0]) if el.get("y") else 0.0
            ax_, ay_ = _apply(m, x, y)
            texts.append({"text": content, "x": ax_, "y": ay_, "groups": new_chain, "style": el.get("style", "")})
        if geo is not None:
            st = style_of(el)
            for gid in new_chain:
                g = groups.setdefault(gid, {"points": [], "uses": [], "fills": [], "strokes": [], "paths": []})
                if tag == "use":
                    g["uses"].extend(geo)
                else:
                    g["points"].extend(geo)
                    g["paths"].append(geo)
                if st.get("fill"):
                    g["fills"].append(st["fill"].lower())
                if st.get("stroke"):
                    g["strokes"].append(st["stroke"].lower())
        if tag == "text":
            for gid in new_chain:
                groups.setdefault(gid, {"points": [], "uses": [], "fills": [], "strokes": [], "paths": []}).setdefault("text", []).append("".join(el.itertext()))
        for ch in el:
            walk(ch, m, new_chain + (["__defs__"] if tag == "defs" else []))

    walk(root, (1, 0, 0, 1, 0, 0), [])
    # tick tables per axes
    for gid, g in groups.items():
        mt = re.fullmatch(r"([xy])tick_\d+", gid)
        if not mt:
            continue
    for t in texts:
        tick = next((g for g in t["groups"] if re.fullmatch(r"[xy]tick_\d+", g)), None)
        ax = next((g for g in t["groups"] if g.startswith(("ax-", "cbar-", "axes_"))), None)
        if tick and ax:
            g = groups.get(tick, {})
            pos = (g.get("uses") or [None])[0]
            ticks.setdefault(f"{ax}/{tick[0]}", []).append({"label": t["text"], "pos": pos, "text_xy": (t["x"], t["y"])})
    vb = [float(x) for x in _NUM.findall(root.get("viewBox", ""))]
    return {"groups": groups, "texts": texts, "ticks": ticks, "viewBox": vb, "width": root.get("width"), "height": root.get("height"), "attrs": attrs}


def _in_defs(chain):
    return "__defs__" in chain


def fit_axis(tick_list: List[Dict[str, Any]], axis: str, log: bool) -> Optional[Dict[str, float]]:
    pairs = []
    for t in tick_list:
        v, kind = C.parse_number(t["label"])
        if v is None or t["pos"] is None:
            continue
        if log:
            if v <= 0:
                continue
            v = math.log10(v)
        p = t["pos"][1] if axis == "y" else t["pos"][0]
        pairs.append((p, v))
    if len(pairs) < 2:
        return None
    n = len(pairs)
    mp = sum(p for p, _ in pairs) / n
    mv = sum(v for _, v in pairs) / n
    spp = sum((p - mp) ** 2 for p, _ in pairs)
    if spp == 0:
        return None
    a = sum((p - mp) * (v - mv) for p, v in pairs) / spp
    b = mv - a * mp
    resid = max(abs(a * p + b - v) for p, v in pairs)
    span = max(v for _, v in pairs) - min(v for _, v in pairs)
    return {"a": a, "b": b, "resid": resid, "span": span or 1.0, "log": log, "n_ticks": n}


def axis_value(fit: Dict[str, float], p: float) -> float:
    v = fit["a"] * p + fit["b"]
    return 10 ** v if fit["log"] else v


def hex_color(s: str) -> Optional[str]:
    if not s:
        return None
    s = s.strip().lower()
    if s in ("none", "transparent"):
        return None
    if re.fullmatch(r"#[0-9a-f]{6}", s):
        return s
    if re.fullmatch(r"#[0-9a-f]{3}", s):
        return "#" + "".join(ch * 2 for ch in s[1:])
    try:
        import matplotlib.colors as mc

        return mc.to_hex(s).lower()
    except Exception:
        return None


# =========================================================================== verification
def _check_line(mid: str, e: Dict[str, Any], g: Dict[str, Any], fit: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Every source point must lie on the drawn polyline (read back through both axis fits)."""
    fx, fy = fit.get("x"), fit.get("y")
    pts = g.get("points") or []
    if not fx or not fy or len(pts) < 2:
        return []
    sx = 10 ** fx["span"] if fx["log"] else fx["span"]
    sy = 10 ** fy["span"] if fy["log"] else fy["span"]
    poly = [(axis_value(fx, x) / sx, axis_value(fy, y) / sy) for x, y in pts]
    out = []
    for i, (x, y) in enumerate(e.get("points") or []):
        px, py = x / sx, y / sy
        best = float("inf")
        for (ax_, ay_), (bx, by) in zip(poly, poly[1:]):
            dx, dy = bx - ax_, by - ay_
            t = 0.0 if dx == dy == 0 else max(0.0, min(1.0, ((px - ax_) * dx + (py - ay_) * dy) / (dx * dx + dy * dy)))
            best = min(best, math.hypot(px - (ax_ + t * dx), py - (ay_ + t * dy)))
        out.append({"id": f"{mid}:v{i + 1}", "role": "line", "svg": round(best, 6), "expected": 0.0, "abs_err": best, "ok": best <= 2e-3,
                    "note": "distance of the source point from the drawn polyline, as a fraction of the axis span"})
    return out


_EXPECTED_ROWS = {"bar": 1, "errorbar": 2, "point": 1, "center": 1, "median": 1, "box": 2, "whisker": 2, "cell": 1}


def _expected_rows(e: Dict[str, Any], panel: Dict[str, Any]) -> int:
    """How many read-back comparisons a mark must yield. Fixed before reading, so a deleted tick label or an
    unreadable axis lowers 'passed', never the denominator."""
    role = e["role"]
    if role == "line":
        return len(e.get("points") or [])
    if role == "xy":
        return 2
    if role == "cell" and e.get("value") is None:
        return 1
    return _EXPECTED_ROWS.get(role, 0)


def _cmp_fit(mid, role, got, exp, fit, extra=None):
    """Compare on the axis' own scale: linear axes within 0.2 % of the tick span, log axes within 0.2 % of the
    span in decades (a fixed absolute tolerance on a log axis would hide errors on small values)."""
    if fit["log"]:
        if exp is None or got is None or exp <= 0 or got <= 0:
            r = {"id": mid, "role": role, "svg": got, "expected": exp, "abs_err": float("inf"), "ok": False, "space": "log10"}
        else:
            err = abs(math.log10(got) - math.log10(exp))
            r = {"id": mid, "role": role, "svg": got, "expected": exp, "abs_err": abs(got - exp), "log_err": err,
                 "ok": err <= max(1e-9, 2e-3 * fit["span"]), "space": "log10"}
        if extra:
            r.update(extra)
        return r
    return _cmp(mid, role, got, exp, max(1e-9, 2e-3 * fit["span"]), extra)


def _unread(mid, role, n, why):
    return [{"id": f"{mid}:{k}" if n > 1 else mid, "role": role, "svg": None, "expected": None, "abs_err": float("inf"), "ok": False,
             "note": why} for k in range(n)]


def _xs(g):
    pts = g.get("uses") or g.get("points") or []
    return [p[0] for p in pts]


def verify_svg_against_marks(svg_path: Path, plan: Dict[str, Any], mark_map: Dict[str, Any]) -> Dict[str, Any]:
    """Reverse-read every data mark from the exported SVG using the tick labels drawn in the
    same SVG, and compare with the source-derived value in mark_map. Also checks horizontal placement
    (x of scatter points and error bars, dots and error bars inside their bar's slot) and that the
    per-mark data-* attributes still say what mark_map says."""
    sv = read_svg(svg_path)
    groups = sv["groups"]
    rows, fails = [], []
    fits: Dict[str, Any] = {}
    expected = 0
    for panel in plan["panels"]:
        pid = panel["id"]
        if panel["type"] == "heatmap":
            continue
        fy = fit_axis(sv["ticks"].get(f"ax-{pid}/y", []), "y", panel["y_scale"] == "log")
        fx = fit_axis(sv["ticks"].get(f"ax-{pid}/x", []), "x", panel["x_scale"] == "log") if panel["type"] in ("scatter", "line") else None
        fits[pid] = {"y": fy, "x": fx}
        if fy is None:
            fails.append({"code": "AXIS_UNREADABLE", "where": pid, "detail": "fewer than 2 numeric y tick labels in SVG"})
        elif fy["resid"] > 1e-3 * fy["span"]:
            fails.append({"code": "AXIS_NONLINEAR", "where": pid, "detail": f"tick labels do not fit a {'log' if fy['log'] else 'linear'} scale (resid {fy['resid']:.3g})"})
        if panel["type"] in ("scatter", "line") and fx is None:
            fails.append({"code": "AXIS_UNREADABLE", "where": f"{pid}/x", "detail": "fewer than 2 numeric x tick labels in SVG"})
    attrs = sv.get("attrs") or {}
    for mid, e in mark_map.items():
        pid = e["panel"]
        role = e["role"]
        panel = next(p for p in plan["panels"] if p["id"] == pid)
        n_exp = _expected_rows(e, panel)
        expected += n_exp
        # the data-* attributes written next to the mark must still match the bound values
        da = attrs.get(mid) or {}
        for k in ("n", "value", "lo", "hi"):
            if e.get(k) is None or f"data-{k}" not in da:
                continue
            try:
                same = abs(float(da[f"data-{k}"]) - float(e[k])) <= 1e-9 * max(1.0, abs(float(e[k])))
            except ValueError:
                same = False
            if not same:
                fails.append({"code": "DATA_ATTR_MISMATCH", "where": mid, "detail": f"data-{k}={da[f'data-{k}']} in the SVG, mark_map has {_fmt(e[k])}"})
        if e.get("src") and "data-src" in da and da["data-src"] != e["src"]:
            fails.append({"code": "DATA_ATTR_MISMATCH", "where": mid, "detail": f"data-src={da['data-src']!r} in the SVG, mark_map has {e['src']!r}"})
        g = groups.get(mid)
        if g is None:
            fails.append({"code": "MARK_MISSING_IN_SVG", "where": mid, "detail": "id not found in SVG"})
            rows.extend(_unread(mid, role, n_exp, "mark missing"))
            continue
        if role in ("significance", "outlier"):
            continue
        if role == "line":
            got = _check_line(mid, e, g, fits.get(pid) or {})
            rows.extend(got or _unread(mid, role, n_exp, "axis unreadable"))
            continue
        if role == "cell":
            rows.append(_check_heat_cell(mid, e, g, panel))
            continue
        fy = (fits.get(pid) or {}).get("y")
        if fy is None:
            rows.extend(_unread(mid, role, n_exp, "y axis unreadable"))
            continue
        pts = g["uses"] or g["points"]
        if not pts:
            fails.append({"code": "MARK_EMPTY", "where": mid, "detail": "no geometry"})
            rows.extend(_unread(mid, role, n_exp, "no geometry"))
            continue
        ys = [p[1] for p in pts]
        if role == "bar":
            va, vb = axis_value(fy, min(ys)), axis_value(fy, max(ys))
            base = e.get("base", 0.0)
            far = va if abs(vb - base) <= abs(va - base) else vb
            near = vb if far is va else va
            got = far - near
            rows.append(_cmp(mid, role, got, e["value"], max(1e-9, 2e-3 * (10 ** fy["span"] if fy["log"] else fy["span"])),
                             extra={"base_read": near, "base_expected": base}) if fy["log"] else
                        _cmp_fit(mid, role, got, e["value"], fy, extra={"base_read": near, "base_expected": base}))
            if abs(near - base) > max(1e-9, 2e-3 * fy["span"]) and not fy["log"]:
                fails.append({"code": "BAR_BASE_WRONG", "where": mid, "detail": f"bar starts at {near:.4g}, expected {base:.4g}"})
        elif role == "errorbar":
            lo_r, hi_r = sorted([axis_value(fy, min(ys)), axis_value(fy, max(ys))])
            shift = e.get("shift", 0.0)
            rows.append(_cmp_fit(mid + ":lo", role, lo_r - shift, e["lo"], fy))
            rows.append(_cmp_fit(mid + ":hi", role, hi_r - shift, e["hi"], fy))
        elif role in ("point", "center", "median"):
            y = sum(ys) / len(ys)
            rows.append(_cmp_fit(mid, role, axis_value(fy, y), e["value"], fy))
        elif role == "xy":
            rows.append(_cmp_fit(mid + ":y", role, axis_value(fy, ys[0]), e["value"], fy))
            fx = (fits.get(pid) or {}).get("x")
            if fx:
                rows.append(_cmp_fit(mid + ":x", role, axis_value(fx, pts[0][0]), e["x"], fx))
            else:
                rows.extend(_unread(mid + ":x", role, 1, "x axis unreadable"))
        elif role == "box":
            a_, b_ = axis_value(fy, min(ys)), axis_value(fy, max(ys))
            rows.append(_cmp_fit(mid + ":q1", role, min(a_, b_), e["q1"], fy))
            rows.append(_cmp_fit(mid + ":q3", role, max(a_, b_), e["q3"], fy))
        elif role == "whisker":
            a_, b_ = axis_value(fy, min(ys)), axis_value(fy, max(ys))
            rows.append(_cmp_fit(mid + ":lo", role, min(a_, b_), e["lo"], fy))
            rows.append(_cmp_fit(mid + ":hi", role, max(a_, b_), e["hi"], fy))
    # horizontal placement -----------------------------------------------------------------------
    for mid, e in mark_map.items():
        g = groups.get(mid)
        if not g or e["role"] not in ("errorbar", "point"):
            continue
        panel = next(p for p in plan["panels"] if p["id"] == e["panel"])
        xs = _xs(g)
        if not xs:
            continue
        cx = (min(xs) + max(xs)) / 2
        if panel["type"] in ("scatter", "line"):
            fx = (fits.get(panel["id"]) or {}).get("x")
            x_exp = e.get("x")
            if fx and x_exp is not None:
                xr = _cmp_fit(mid + ":x", e["role"], axis_value(fx, cx), x_exp, fx)
                if not xr["ok"]:
                    fails.append({"code": "MARK_MOVED_X", "where": mid, "detail": f"error bar sits at x={xr['svg']:.6g}, its point is at x={x_exp:.6g}"})
            continue
        base_id = re.sub(r"-(err|pt\d+)$", "", mid)
        parent = groups.get(base_id + "-bar") or groups.get(base_id + "-center") or groups.get(base_id + "-box")
        if not parent:
            continue
        pxs = _xs(parent)
        if not pxs:
            continue
        width = max(pxs) - min(pxs)
        # where the renderer put it: error bars on the centre, replicate dots at their planned jitter offset
        want = (min(pxs) + max(pxs)) / 2 + float(e.get("x_offset_frac") or 0.0) * width
        tol = 0.5 + 0.02 * width
        if abs(cx - want) > tol:
            fails.append({"code": "MARK_MOVED_X", "where": mid, "detail": f"{e['role']} is {cx - want:+.2f} px from where it was drawn "
                          f"(centre of its {'bar' if base_id + '-bar' in groups else 'group'} + planned offset; allowed ±{tol:.2f})"})
    # category placement: each categorical mark sits over the x tick labelled with its category
    cat_rows = []
    for panel in plan["panels"]:
        if panel["type"] not in CATEGORICAL:
            continue
        # tick mark position, or the label anchor when the style draws no tick marks (centred under the tick)
        tl = [t for t in sv["ticks"].get(f"ax-{panel['id']}/x", []) if t["pos"] or t.get("text_xy")]
        if not tl:
            continue
        merged: Dict[Tuple[float, float], str] = {}
        for t in tl:
            xy = t["pos"] or t["text_xy"]
            key = (round(xy[0], 2), round(t["pos"][1], 2) if t["pos"] else 0.0)
            merged[key] = (merged.get(key, "") + t["label"])
        for mid, e in mark_map.items():
            if e["panel"] != panel["id"] or e["role"] not in ("bar", "box", "center"):
                continue
            g = groups.get(mid)
            if not g:
                continue
            pts = g["points"] or g["uses"]
            cx = (min(p[0] for p in pts) + max(p[0] for p in pts)) / 2
            near = min(merged.items(), key=lambda kv: abs(kv[0][0] - cx))
            ok = re.sub(r"\s+", "", near[1]) == re.sub(r"\s+", "", e["category"])
            cat_rows.append({"mark": mid, "expected": e["category"], "under_tick": near[1], "ok": ok})
            if not ok:
                fails.append({"code": "CATEGORY_MISPLACED", "where": mid, "detail": f"mark sits over tick '{near[1]}', expected '{e['category']}'"})
    bad = [r for r in rows if not r["ok"]]
    for r in bad:
        if r["svg"] is None:
            continue  # unreadable marks are reported through AXIS_UNREADABLE / MARK_MISSING_IN_SVG / MARK_EMPTY
        fails.append({"code": "VALUE_MISMATCH_SVG", "where": r["id"], "detail": f"SVG reads {r['svg']:.6g}, source gives {r['expected']:.6g}"
                      + (" (log axis)" if r.get("space") == "log10" else "")})
    if len(rows) < expected:
        fails.append({"code": "MARK_UNVERIFIED", "where": "svg", "detail": f"only {len(rows)} of {expected} expected read-backs were made"})
    spans = {pid: (f["y"]["span"] if f.get("y") and not f["y"]["log"] else None) for pid, f in fits.items()}
    frac = [r["abs_err"] / spans[r["id"].split("-")[1]] for r in rows if r["role"] != "cell" and r["svg"] is not None and spans.get(r["id"].split("-")[1])]
    passed = len(rows) - len(bad)
    return {"checked": max(expected, len(rows)), "expected": expected, "read": len(rows), "passed": passed,
            "max_abs_err": max((r["abs_err"] for r in rows if r["svg"] is not None), default=0.0),
            "max_err_fraction_of_axis_span": max(frac, default=0.0),
            "tolerance": "0.2% of the tick span (in decades on log axes; colour LUT step for heatmaps)", "category_checks": len(cat_rows),
            "category_ok": sum(1 for r in cat_rows if r["ok"]),
            "axis_fits": {k: {a: ({kk: round(vv, 6) for kk, vv in f.items() if kk != 'log'} | {"log": f["log"]}) if f else None for a, f in v.items()} for k, v in fits.items()},
            "rows_sample": rows[:12], "fails": fails}


def _cmp(mid, role, got, exp, tol, extra=None):
    err = abs(got - exp)
    r = {"id": mid, "role": role, "svg": got, "expected": exp, "abs_err": err, "ok": err <= tol}
    if extra:
        r.update(extra)
    return r


def _check_heat_cell(mid, e, g, panel):
    import matplotlib as mpl

    if e.get("value") is None:
        return {"id": mid, "role": "cell", "svg": None, "expected": None, "abs_err": 0.0, "ok": True}
    fill = hex_color((g["fills"] or [""])[0])
    cmap = mpl.colormaps.get_cmap(panel["cmap"])
    lut = [mpl.colors.to_hex(cmap(i / 1023)) for i in range(1024)]
    if fill is None:
        return {"id": mid, "role": "cell", "svg": float("nan"), "expected": e["value"], "abs_err": float("inf"), "ok": False}
    rgb = tuple(int(fill[i:i + 2], 16) for i in (1, 3, 5))
    best = min(range(1024), key=lambda i: sum((int(lut[i][k:k + 2], 16) - rgb[n]) ** 2 for n, k in enumerate((1, 3, 5))))
    got = panel["vmin"] + best / 1023 * (panel["vmax"] - panel["vmin"])
    tol = (panel["vmax"] - panel["vmin"]) / 255 * 1.5
    return _cmp(mid, "cell", got, e["value"], tol)


def legend_check(svg_path: Path, plan: Dict[str, Any], mark_map: Dict[str, Any]) -> Dict[str, Any]:
    sv = read_svg(svg_path)
    groups = sv["groups"]
    out, fails = [], []
    for panel in plan["panels"]:
        if panel["type"] == "heatmap" or len(panel["series"]) < 2:
            continue
        lid = f"legend-{panel['id']}"
        if lid not in groups:
            fails.append({"code": "LEGEND_MISSING", "where": panel["id"], "detail": f"{len(panel['series'])} series but no legend"})
            continue
        for k, s in enumerate(panel["series"], start=1):
            t = "".join(groups.get(f"{lid}-t{k}", {}).get("text", []))
            h = groups.get(f"{lid}-h{k}", {})
            hc = hex_color((h.get("fills") or h.get("strokes") or [""])[0])
            mark_cols = set()
            for mid, e in mark_map.items():
                if e["panel"] == panel["id"] and e.get("series") == s["name"] and e["role"] in ("bar", "box", "xy", "center", "line"):
                    g = groups.get(mid, {})
                    cols = g.get("fills") if e["role"] in ("bar", "box", "xy") else g.get("strokes")
                    if cols:
                        mark_cols.add(hex_color(cols[0]))
            ok_name = re.sub(r"\s+", "", t) == re.sub(r"\s+", "", s["name"])  # italic gene names are split into tspans
            ok_col = hc is not None and mark_cols == {hc}
            out.append({"panel": panel["id"], "entry": k, "legend_text": t, "series": s["name"], "legend_color": hc,
                        "mark_colors": sorted(c for c in mark_cols if c), "ok": ok_name and ok_col})
            if not ok_name:
                fails.append({"code": "LEGEND_SERIES_MISMATCH", "where": f"{lid}-t{k}", "detail": f"legend says '{t}', series is '{s['name']}'"})
            if not ok_col:
                fails.append({"code": "LEGEND_COLOR_MISMATCH", "where": f"{lid}-h{k}", "detail": f"legend colour {hc} vs mark colours {sorted(c for c in mark_cols if c)}"})
        cols = [hex_color(s["color"]) for s in panel["series"]]
        if len(set(cols)) != len(cols):
            fails.append({"code": "SERIES_SAME_COLOR", "where": panel["id"], "detail": "two series share a colour"})
    return {"entries": out, "fails": fails}


# =========================================================================== export checks
def png_info(path: Path) -> Dict[str, Any]:
    b = path.read_bytes()
    if b[:8] != b"\x89PNG\r\n\x1a\n":
        return {"ok": False}
    w, h, depth, ctype = struct.unpack(">IIBB", b[16:26])
    dpi = None
    i = 8
    srgb = False
    while i < len(b):
        ln = struct.unpack(">I", b[i:i + 4])[0]
        typ = b[i + 4:i + 8]
        if typ == b"pHYs":
            px, py, unit = struct.unpack(">IIB", b[i + 8:i + 17])
            if unit == 1:
                dpi = round(px * 0.0254, 1)
        if typ in (b"sRGB", b"iCCP"):
            srgb = True
        if typ == b"IEND":
            break
        i += 12 + ln
    return {"ok": True, "width_px": w, "height_px": h, "bit_depth": depth, "color_type": {2: "RGB", 6: "RGBA", 0: "Gray", 4: "GrayA", 3: "Palette"}.get(ctype, ctype),
            "dpi": dpi, "srgb_chunk": srgb}


def pdf_fonts(pdf: Path) -> List[Dict[str, Any]]:
    fonts = []
    if C.which("pdffonts"):
        code, out, _ = C.run(["pdffonts", str(pdf)], timeout=30)
        lines = out.splitlines()
        if code == 0 and len(lines) >= 2:
            spans = [m.span() for m in re.finditer(r"-+", lines[1])]  # column widths from the dash ruler (names may contain spaces)
            for line in lines[2:]:
                cols = [line[a:(spans[k + 1][0] if k + 1 < len(spans) else len(line))].strip() for k, (a, _) in enumerate(spans)]
                if len(cols) >= 6 and cols[3] in ("yes", "no"):
                    fonts.append({"name": cols[0], "type": cols[1], "encoding": cols[2], "embedded": cols[3] == "yes",
                                  "subset": cols[4] == "yes", "tool": "pdffonts"})
            return fonts
    try:
        fitz = C.mupdf()

        doc = fitz.open(str(pdf))
        for f in doc.get_page_fonts(0):
            fonts.append({"name": f[3], "type": f[2], "embedded": f[1] not in ("n/a", ""), "tool": "pymupdf"})
    except Exception:
        pass
    return fonts


def pdf_text_tool() -> Optional[str]:
    try:
        C.mupdf()
        return "pymupdf"
    except ImportError:
        return "pdftotext" if C.which("pdftotext") else None


def pdf_vector_info(pdf: Path) -> Optional[Dict[str, int]]:
    """Count embedded images and vector drawing operations on page 1 (None when no tool can tell)."""
    try:
        fitz = C.mupdf()
        doc = fitz.open(str(pdf))
        pg = doc[0]
        return {"images": len(pg.get_images(full=True)), "drawings": len(pg.get_drawings())}
    except Exception:
        pass
    if C.which("pdfimages"):
        code, out, _ = C.run(["pdfimages", "-list", "-f", "1", "-l", "1", str(pdf)], timeout=30)
        if code == 0:
            n = max(0, len([ln for ln in out.splitlines() if ln.strip()]) - 2)
            return {"images": n, "drawings": -1}
    return None


def pdf_text_and_size(pdf: Path) -> Tuple[str, Optional[Tuple[float, float]]]:
    try:
        fitz = C.mupdf()

        doc = fitz.open(str(pdf))
        pg = doc[0]
        return pg.get_text("text"), (pg.rect.width * 25.4 / 72, pg.rect.height * 25.4 / 72)
    except Exception:
        pass
    txt = ""
    if C.which("pdftotext"):
        _, txt, _ = C.run(["pdftotext", str(pdf), "-"], timeout=30)
    size = None
    if C.which("pdfinfo"):
        _, info, _ = C.run(["pdfinfo", str(pdf)], timeout=30)
        m = re.search(r"Page size:\s+([\d.]+) x ([\d.]+) pts", info)
        if m:
            size = (float(m.group(1)) * 25.4 / 72, float(m.group(2)) * 25.4 / 72)
    return txt, size


def raster_consistency(pdf: Path, png: Path) -> Optional[float]:
    """Mean absolute pixel difference (0-1) between the PDF rendered at the PNG's size and the PNG."""
    try:
        fitz = C.mupdf()
        import numpy as np
        from PIL import Image

        im = Image.open(png).convert("RGB")
        doc = fitz.open(str(pdf))
        pg = doc[0]
        zoom = im.width / pg.rect.width
        pix = pg.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
        a = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, 3)
        small = (min(400, im.width), int(min(400, im.width) * im.height / im.width))
        a = np.asarray(Image.fromarray(a).resize(small)).astype(float)
        b = np.asarray(im.resize(small)).astype(float)
        return float(np.abs(a - b).mean() / 255.0)
    except Exception:
        return None


def svg_opens(svg: Path) -> Dict[str, Any]:
    try:
        fitz = C.mupdf()

        doc = fitz.open(str(svg))
        pix = doc[0].get_pixmap(dpi=40, alpha=False)
        s = pix.samples
        nonwhite = sum(1 for i in range(0, len(s), 3 * 7) if s[i] < 240) / max(1, len(s) // (3 * 7))
        return {"opened_with": "pymupdf", "ok": True, "nonwhite_fraction": round(nonwhite, 4)}
    except Exception as e:
        return {"opened_with": "pymupdf", "ok": None, "detail": f"not checked: {type(e).__name__}"}


# colour-vision simulation (Machado et al. 2009, severity 1.0) and CIELAB distance
_CVD = {
    "protan": ((0.152286, 1.052583, -0.204868), (0.114503, 0.786281, 0.099216), (-0.003882, -0.048116, 1.051998)),
    "deutan": ((0.367322, 0.860646, -0.227968), (0.280085, 0.672501, 0.047413), (-0.011820, 0.042940, 0.968881)),
    "tritan": ((1.255528, -0.076749, -0.178779), (-0.078411, 0.930809, 0.147602), (0.004733, 0.691367, 0.303900)),
}


def _lin(c):
    return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4


def _lab(rgb_lin):
    r, g, b = rgb_lin
    X = (0.4124 * r + 0.3576 * g + 0.1805 * b) / 0.95047
    Y = 0.2126 * r + 0.7152 * g + 0.0722 * b
    Z = (0.0193 * r + 0.1192 * g + 0.9505 * b) / 1.08883
    f = lambda t: t ** (1 / 3) if t > 0.008856 else 7.787 * t + 16 / 116
    return 116 * f(Y) - 16, 500 * (f(X) - f(Y)), 200 * (f(Y) - f(Z))


def colorblind_check(colors: List[str]) -> Dict[str, Any]:
    cols = [c for c in dict.fromkeys(hex_color(c) for c in colors) if c]
    if len(cols) < 2:
        return {"n_colors": len(cols), "min_delta_e": None, "ok": True}
    lin = [tuple(_lin(int(c[i:i + 2], 16) / 255) for i in (1, 3, 5)) for c in cols]
    worst = {}
    for name, M in list(_CVD.items()) + [("normal", ((1, 0, 0), (0, 1, 0), (0, 0, 1)))]:
        sim = [tuple(max(0.0, min(1.0, sum(M[r][k] * v[k] for k in range(3)))) for r in range(3)) for v in lin]
        labs = [_lab(s) for s in sim]
        d = min(math.dist(labs[i], labs[j]) for i in range(len(labs)) for j in range(i + 1, len(labs)))
        worst[name] = round(d, 1)
    m = min(worst.values())
    return {"n_colors": len(cols), "min_delta_e_by_vision": worst, "min_delta_e": m, "ok": m >= 10}


# =========================================================================== entity check
def entity_check(label_texts: List[str], corpus: set) -> Dict[str, Any]:
    """Every entity-like token on the figure must occur verbatim (case-sensitive) in the
    source materials.  Case-only differences and 1-2 character near misses are errors."""
    lower_map: Dict[str, List[str]] = {}
    norm_map: Dict[str, str] = {}
    for t in corpus:
        lower_map.setdefault(t.lower(), []).append(t)
        norm_map.setdefault(re.sub(r"[-_\s]", "", t.lower()), t)
    checked, errors, unknown = [], [], []
    seen = set()
    for txt in label_texts:
        for tok in C.tokens(txt):
            if tok in seen or len(tok) < 2:
                continue
            seen.add(tok)
            entity_like = bool(re.search(r"\d", tok) or re.search(r"[A-Z].*[A-Z]", tok) or re.search(r"[Ͱ-Ͽ]", tok) or re.search(r"[a-z][A-Z]", tok))
            if tok in corpus:
                checked.append(tok)
                continue
            if tok.lower() in lower_map and entity_like:
                errors.append({"code": "ENTITY_CASE_MISMATCH", "token": tok, "source_spelling": lower_map[tok.lower()][:3]})
                continue
            if tok.lower() in lower_map:
                checked.append(tok)
                continue
            n = re.sub(r"[-_\s]", "", tok.lower())
            if n in norm_map:
                checked.append(tok)
                continue
            if entity_like:
                cand = None
                if len(tok) >= 3:
                    for t in corpus:
                        if abs(len(t) - len(tok)) <= 1 and t[:1].lower() == tok[:1].lower():
                            d = C.edit_distance(t, tok, cap=2)
                            if d <= (1 if len(tok) < 7 else 2):
                                cand = t
                                break
                if cand:
                    errors.append({"code": "ENTITY_TYPO", "token": tok, "closest_in_source": cand})
                else:
                    unknown.append(tok)
    return {"verified_tokens": len(checked), "errors": errors, "not_in_sources": unknown[:30]}


# =========================================================================== SVG in-place edit
def _style_dict(s: str) -> Dict[str, str]:
    d = {}
    for part in (s or "").split(";"):
        if ":" in part:
            k, v = part.split(":", 1)
            d[k.strip()] = v.strip()
    return d


def _style_str(d: Dict[str, str]) -> str:
    return "; ".join(f"{k}: {v}" for k, v in d.items())


_DRAW_TAGS = ("path", "use", "rect", "line", "circle", "ellipse", "polyline", "polygon", "image")
_GEOM_ATTRS = ("d", "x", "y", "width", "height", "x1", "y1", "x2", "y2", "cx", "cy", "r", "rx", "ry", "points", "href",
               "{http://www.w3.org/1999/xlink}href", "clip-path", "mask", "marker-start", "marker-mid", "marker-end")
_ANNOT_ID = re.compile(r"^(legend|text_\d|title|[xy]label|sig-|annot|note|caption|panel-?label|label-)|-(n?label|t\d+)$", re.I)


def _annot_id(i: Optional[str]) -> bool:
    return bool(i and _ANNOT_ID.search(i))


def _text_region(ids: List[str]) -> str:
    """Where a text element sits, from its own and its ancestors' ids (innermost first)."""
    for i in ids:
        il = i.lower()
        if re.match(r"xtick", il) or il.startswith("xticks"):
            return "xticks"
        if re.match(r"ytick", il) or il.startswith("yticks"):
            return "yticks"
        if il.startswith("legend"):
            return "legend"
        for r in ("xlabel", "ylabel", "title"):
            if il.startswith(r):
                return r
    return "text"


def _num_text(s: str) -> bool:
    v, _ = C.parse_number((s or "").replace("−", "-").strip())
    return v is not None


def geometry_signature(root) -> Dict[str, Any]:
    """Everything that decides where a data mark is drawn and whether it is seen: shape attributes (incl. circle r,
    ellipse rx/ry), the chain of SVG and CSS transforms of the element and all its ancestors, clip paths,
    visibility (display / visibility / opacity / both paints none), the root viewBox, numeric tick labels (the
    numbers the reader maps positions to) and the number of data marks. Anonymous elements are keyed by their
    nearest id'd ancestor, so deleting one annotation does not renumber every other element."""
    elements: Dict[str, Any] = {}
    ticks: Dict[str, Any] = {}
    counter: Dict[str, int] = {}
    n_data = 0

    def walk(el, chain: Tuple[Any, ...], ids: List[str], vis: Dict[str, Any], in_defs: bool):
        nonlocal n_data
        tag = el.tag.split("}")[-1]
        st = _style_dict(el.get("style"))
        tr = el.get("transform")
        css_tr = st.get("transform")
        here = chain + (((tr or "") + "|" + (css_tr or "") + "|" + (el.get("clip-path") or st.get("clip-path") or ""),)
                        if (tr or css_tr or el.get("clip-path") or st.get("clip-path")) else ())
        v = dict(vis)
        disp = (st.get("display") or el.get("display") or "").strip().lower()
        visi = (st.get("visibility") or el.get("visibility") or "").strip().lower()
        if disp == "none":
            v["hidden"] = True
        if visi in ("hidden", "collapse"):
            v["hidden"] = True
        elif visi == "visible":
            v["hidden"] = v.get("hidden_display", False)
        if disp == "none":
            v["hidden_display"] = True
        for key in ("opacity", "fill-opacity", "stroke-opacity"):
            raw = st.get(key) or el.get(key)
            if raw is not None:
                try:
                    f = float(str(raw).strip().rstrip("%")) / (100.0 if str(raw).strip().endswith("%") else 1.0)
                except ValueError:
                    f = 1.0
                v[key] = (v.get(key, 1.0) * f) if key == "opacity" else f
        for key in ("fill", "stroke"):
            raw = st.get(key) or el.get(key)
            if raw is not None:
                v[key] = str(raw).strip().lower()
        own = el.get("id")
        ids_here = ([own] if own else []) + ids
        defs_here = in_defs or tag in ("defs", "clipPath", "marker", "symbol", "pattern", "mask")
        if tag in _DRAW_TAGS and not defs_here:
            anchor = ids[0] if ids else "svg"
            n = counter.get(f"{anchor}/{tag}", 0)
            counter[f"{anchor}/{tag}"] = n + 1
            key = own or f"{anchor}/{tag}#{n}"
            fill_off = v.get("fill", "black") in ("none", "transparent") or v.get("fill-opacity", 1.0) <= 1e-3
            stroke_off = v.get("stroke", "none") in ("none", "transparent") or v.get("stroke-opacity", 1.0) <= 1e-3
            hidden = bool(v.get("hidden")) or v.get("opacity", 1.0) <= 1e-3 or (fill_off and stroke_off and tag not in ("use", "image"))
            # tick labels drawn as glyph paths are not annotations: they are the numbers the axis is read with
            annot = any(_annot_id(i) for i in ids_here) and not any(re.match(r"[xy]tick", i, re.I) for i in ids_here)
            elements[key] = tuple(el.get(a) for a in _GEOM_ATTRS) + (here, hidden, annot)
            if not annot and not hidden:
                n_data += 1
        if tag == "text" and not defs_here:
            content = "".join(el.itertext()).strip()
            region = _text_region(ids_here)
            anchor = ids[0] if ids else "svg"
            n = counter.get(f"{anchor}/text", 0)
            counter[f"{anchor}/text"] = n + 1
            if region in ("xticks", "yticks") and _num_text(content):
                ticks[own or f"{anchor}/text#{n}"] = (content.replace("\u2212", "-"), el.get("x"), el.get("y"), here,
                                                     bool(v.get("hidden")) or v.get("opacity", 1.0) <= 1e-3)
        for c in el:
            walk(c, here, ids_here, v, defs_here)

    walk(root, (), [], {}, False)
    return {"elements": elements, "ticks": ticks, "viewBox": root.get("viewBox"), "data_marks": n_data}


def geometry_diff(before: Dict[str, Any], after: Dict[str, Any]) -> Dict[str, Any]:
    eb, ea = before["elements"], after["elements"]
    moved = [k for k in eb if k in ea and eb[k][:-2] != ea[k][:-2]]
    vis = [k for k in eb if k in ea and eb[k][-2] != ea[k][-2]]
    lost = [k for k in eb if k not in ea and not eb[k][-1]]
    added = [k for k in ea if k not in eb and not ea[k][-1]]
    tb, ta = before["ticks"], after["ticks"]
    tick_changed = [f"{k}: '{tb[k][0]}' -> '{ta[k][0]}'" if k in ta else f"{k}: '{tb[k][0]}' removed" for k in tb if ta.get(k) != tb[k]]
    tick_changed += [f"{k}: '{ta[k][0]}' added" for k in ta if k not in tb]
    vb = before["viewBox"] != after["viewBox"]
    fewer = after["data_marks"] < before["data_marks"]
    return {"geometry_changed": moved[:20], "visibility_changed": vis[:20], "geometry_removed_unrequested": lost[:20],
            "geometry_added": added[:20], "tick_labels_changed": tick_changed[:20], "viewbox_changed": vb,
            "data_marks_before": before["data_marks"], "data_marks_after": after["data_marks"],
            "geometry_preserved": not (moved or vis or lost or added or tick_changed or vb or fewer)}


def _select(root, parent, op) -> Optional[set]:
    """Elements an op is limited to: by 'id' (the element or an ancestor) or 'selector' ('#id', '[attr=v]', '[attr^=v]')."""
    sel = op.get("selector") or (f"#{op['id']}" if op.get("id") else None)
    if not sel:
        return None
    sel = str(sel).strip()
    m = re.fullmatch(r"#([\w\-.:]+)", sel) or re.fullmatch(r"\[\s*([\w\-:]+)\s*(\^?=)\s*['\"]?([^'\"\]]*)['\"]?\s*\]", sel)
    if not m:
        return set()
    if sel.startswith("#"):
        heads = [el for el in root.iter() if el.get("id") == m.group(1)]
    else:
        a, opx, val = m.group(1), m.group(2), m.group(3)
        heads = [el for el in root.iter() if el.get(a) is not None and (el.get(a) == val if opx == "=" else el.get(a).startswith(val))]
    return {d for h in heads for d in h.iter()}


def svg_inplace_edit(src: Path, dst: Path, ops: List[Dict[str, Any]]) -> Dict[str, Any]:
    tree = ET.parse(src)
    root = tree.getroot()
    before = geometry_signature(root)
    changes, errors = [], []
    parent = {c: p for p in root.iter() for c in p}

    def gid_of(el):
        e = el
        while e is not None:
            if e.get("id"):
                return e.get("id")
            e = parent.get(e)
        return None

    def ids_of(el):
        out, e = [], el
        while e is not None:
            if e.get("id"):
                out.append(e.get("id"))
            e = parent.get(e)
        return out

    def colors_of(el):
        st = _style_dict(el.get("style"))
        return {hex_color(c) for c in (st.get("fill"), st.get("stroke"), el.get("fill"), el.get("stroke")) if c and hex_color(c)}

    def paint(el, frm_set, to, i):
        st = _style_dict(el.get("style"))
        touched = False
        for key in ("fill", "stroke"):
            cur = hex_color(st.get(key, "")) if st.get(key) else None
            if cur and cur in frm_set:
                st[key] = to
                touched = True
            if el.get(key) and hex_color(el.get(key)) in frm_set:
                el.set(key, to)
                touched = True
        if touched:
            el.set("style", _style_str(st)) if st else None
            changes.append({"op": i, "element": gid_of(el), "attr": "color", "before": sorted(c for c in frm_set if c), "after": to})
        return touched

    for i, op in enumerate(ops):
        kind = op.get("op")
        n = 0
        n_err = len(errors)
        scope = _select(root, parent, op)
        if kind == "relabel":
            frm, to = str(op.get("from", "")), str(op.get("to", ""))
            regions = op.get("region")
            regions = {regions} if isinstance(regions, str) else set(regions or [])
            explicit = bool(regions) or scope is not None
            allowed = regions or {"text", "title", "xlabel", "ylabel"}
            protected = []
            for el in root.iter():
                if el.tag.split("}")[-1] not in ("text", "tspan") or (scope is not None and el not in scope):
                    continue
                if not (el.text and (el.text == frm or (op.get("partial") and frm in el.text))):
                    continue
                region = _text_region(ids_of(el))
                if (region not in allowed and not (scope is not None and not regions)) or (_num_text(el.text) and not explicit):
                    protected.append(f"{gid_of(el)} ({region})")
                    continue
                old = el.text
                new_txt = el.text.replace(frm, to) if op.get("partial") else to
                ub, ua = C.parse_unit(old), C.parse_unit(new_txt)
                if ub and (ua or "").replace(" ", "") != ub.replace(" ", ""):
                    errors.append({"code": "INPLACE_UNIT_CHANGE", "op": i, "detail": f"'{old}' -> '{new_txt}' changes the unit but not the tick values; use edit.mode='rebuild' with an op {{'op':'unit'}}"})
                    continue
                el.text = new_txt
                changes.append({"op": i, "element": gid_of(el), "region": region, "attr": "text", "before": old, "after": el.text})
                n += 1
            if n == 0 and protected and len(errors) == n_err:
                errors.append({"code": "EDIT_TARGET_PROTECTED", "op": i, "detail": f"'{frm}' only found in {protected[:4]}: tick labels and legend "
                               "entries are left alone unless the op names them (region: 'xticks' / 'legend', or id / selector); "
                               "numeric tick labels cannot be changed in place"})
        elif kind == "recolor":
            to = hex_color(op.get("to", ""))
            if to is None:
                errors.append({"code": "EDIT_COLOR_INVALID", "op": i, "detail": f"'to' must be a colour like #0072B2, got {op.get('to')!r}"})
                continue
            frm = hex_color(op.get("from", "")) if op.get("from") else None
            if op.get("series"):
                grp = [g for g in root.iter() if g.get("data-series") == op["series"]]
                data_cols = {c for g in grp if g.get("data-role") in ("bar", "box", "xy", "center", "line") for d in g.iter() for c in colors_of(d)}
                frm_set = {frm} if frm else data_cols
                if not frm_set:
                    errors.append({"code": "EDIT_TARGET_NOT_FOUND", "op": i, "detail": f"no data marks of series '{op['series']}' carry a colour"})
                    continue
                targets = {d for g in grp for d in g.iter()}
                # the legend swatch of that series shares its colour: recolour it with the marks
                targets |= {d for lg in root.iter() if (lg.get("id") or "").lower().startswith("legend") for d in lg.iter()
                            if (lg.get("id") or "").lower().startswith("legend") and not d.tag.endswith("text")}
                for el in targets:
                    if scope is not None and el not in scope:
                        continue
                    n += paint(el, frm_set, to, i)
            else:
                if frm is None:
                    errors.append({"code": "EDIT_COLOR_INVALID", "op": i, "detail": "recolor needs 'from' (a colour) or 'series'"})
                    continue
                for el in root.iter():
                    if scope is not None and el not in scope:
                        continue
                    n += paint(el, {frm}, to, i)
        elif kind == "font":
            for el in root.iter():
                if el.tag.split("}")[-1] != "text" or (scope is not None and el not in scope):
                    continue
                st = _style_dict(el.get("style"))
                old = dict(st)
                if "font" in st:
                    m = re.match(r"(?:(\w+)\s+)?([\d.]+)px\s+(.*)", st["font"])
                    if m:
                        size = float(m.group(2))
                        fam = m.group(3)
                        if op.get("size_pt"):
                            size = float(op["size_pt"])
                        elif op.get("scale"):
                            size = size * float(op["scale"])
                        if op.get("family"):
                            fam = f"'{op['family']}'"
                        st["font"] = f"{m.group(1) + ' ' if m.group(1) else ''}{size:.4g}px {fam}"
                else:
                    if op.get("size_pt"):
                        st["font-size"] = f"{float(op['size_pt']):.4g}px"
                    if op.get("family"):
                        st["font-family"] = f"'{op['family']}'"
                if st != old:
                    el.set("style", _style_str(st))
                    changes.append({"op": i, "element": gid_of(el), "attr": "font", "before": _style_str(old), "after": _style_str(st)})
                    n += 1
        elif kind == "delete":
            for el in list(root.iter()):
                if el.get("id") != op.get("id") or el not in parent:
                    continue
                draws = [d for d in el.iter() if d.tag.split("}")[-1] in _DRAW_TAGS]
                if draws and not any(_annot_id(x) for x in ids_of(el)) or el.get("data-src") is not None \
                        or any(d.get("data-src") is not None for d in el.iter()):
                    errors.append({"code": "EDIT_DELETES_DATA", "op": i, "detail": f"'{op.get('id')}' holds data marks or axes; only annotations "
                                   "(text, legend, significance marks, notes) may be deleted in place - a data point is never removed silently"})
                    n_err = -1
                    continue
                parent[el].remove(el)
                changes.append({"op": i, "element": op.get("id"), "attr": "deleted", "before": "present", "after": None})
                n += 1
        elif kind == "set_attr":
            for el in root.iter():
                if el.get("id") == op.get("id") or (el is root and op.get("id") in ("svg", "root")):
                    old = el.get(op["attr"])
                    el.set(op["attr"], str(op["value"]))
                    changes.append({"op": i, "element": op.get("id"), "attr": op["attr"], "before": old, "after": str(op["value"])})
                    n += 1
        elif kind == "resize":
            for k in ("width", "height"):
                v = op.get(f"{k}_mm")
                if v:
                    old = root.get(k)
                    root.set(k, f"{float(v) * 72 / 25.4:.3f}pt")
                    changes.append({"op": i, "element": "svg", "attr": k, "before": old, "after": root.get(k)})
                    n += 1
        else:
            errors.append({"code": "EDIT_OP_UNKNOWN", "op": i, "detail": f"'{kind}' not in relabel/recolor/font/delete/set_attr/resize"})
            continue
        if n == 0 and len(errors) == n_err:
            errors.append({"code": "EDIT_TARGET_NOT_FOUND", "op": i, "detail": json.dumps(op, ensure_ascii=False)[:160]})
    for e in errors:
        e.setdefault("where", f"edit.ops[{e['op']}]")
    after = geometry_signature(root)
    diff = geometry_diff(before, after)
    dst.parent.mkdir(parents=True, exist_ok=True)
    tree.write(dst, encoding="utf-8", xml_declaration=True)
    return {"changes": changes, "errors": errors, "geometry_elements": len(before["elements"]), **diff}


_MUPDF_SANS = ("arial", "helvetica", "dejavu sans", "bitstream vera sans", "verdana", "geneva", "lucida grande", "liberation sans",
               "nimbus sans", "sans-serif", "heiti", "pingfang", "noto sans", "source han sans", "microsoft yahei", "simhei", "wenquanyi")
_MUPDF_SERIF = ("times", "serif", "georgia", "dejavu serif", "songti", "simsun", "宋体", "stix", "cmu serif", "computer modern roman")
_MUPDF_MONO = ("courier", "monospace", "mono")


def _mupdf_family(fam: str) -> str:
    """Map a CSS font-family list to a face MuPDF has built in (it falls back to Times when the first family is unknown)."""
    names = [f.strip().strip("'\"").lower() for f in fam.split(",") if f.strip()]
    for n in names:
        if any(k in n for k in _MUPDF_MONO):
            return "Courier"
        if any(k in n for k in _MUPDF_SERIF) and "sans" not in n:
            return "Times"
        if any(k in n for k in _MUPDF_SANS):
            return "Helvetica"
    return "Helvetica"


def svg_export_with_mupdf(svg: Path, pdf: Path, png: Path, dpi: int) -> Dict[str, Any]:
    """Export an edited (foreign) SVG to PDF/PNG with MuPDF. The export copy maps CSS font lists to
    MuPDF's metric-compatible built-ins (Arial->Helvetica, Times New Roman->Times); CJK glyphs use
    MuPDF's fallback font. The editable SVG keeps its original font names."""
    fitz = C.mupdf()

    raw = svg.read_text(encoding="utf-8", errors="ignore")
    mapping: Dict[str, str] = {}

    def repl(m):
        fam = m.group(2)
        to = _mupdf_family(fam)
        mapping[fam.strip()[:80]] = to
        return f"{m.group(1)}{to}"

    mapped = re.sub(r"(font-family\s*:\s*)([^;\"]+)", repl, raw)
    mapped = re.sub(r'(font-family=")([^"]+)', lambda m: f'{m.group(1)}{_mupdf_family(m.group(2))}', mapped)
    doc = fitz.open(stream=mapped.encode("utf-8"), filetype="svg")
    pdf.write_bytes(doc.convert_to_pdf())
    pix = doc[0].get_pixmap(dpi=dpi, alpha=False)
    pix.set_dpi(dpi, dpi)
    pix.save(str(png))
    return {"renderer": f"PyMuPDF {fitz.VersionBind}", "pdf": str(pdf), "png": str(png), "export_font_map": mapping}


# =========================================================================== spec edit ops
def apply_spec_ops(spec: Dict[str, Any], ops: List[Dict[str, Any]]) -> Tuple[Dict[str, Any], List[Dict[str, Any]], List[Dict[str, Any]]]:
    """Apply high-level edit ops to a copy of the spec (rebuild mode)."""
    new = copy.deepcopy(spec)
    new.pop("edit", None)
    log, errors = [], []
    for i, op in enumerate(ops):
        kind = op.get("op")
        hit = 0
        if kind == "style":
            old = new.setdefault("figure", {}).get("style")
            new["figure"]["style"] = op.get("preset")
            log.append({"op": i, "what": "style preset", "before": old, "after": op.get("preset")})
            hit = 1
        elif kind == "relabel":
            frm, to, part = str(op.get("from", "")), str(op.get("to", "")), bool(op.get("partial"))

            def sub(v):
                nonlocal hit
                if isinstance(v, str) and (v == frm or (part and frm in v)):
                    hit += 1
                    return v.replace(frm, to) if part else to
                return v

            for p in new.get("panels", []):
                for k in ("title", "x_label", "y_label", "value_label"):
                    if k in p:
                        nv = sub(p[k])
                        if nv != p[k]:
                            log.append({"op": i, "what": f"panel {p.get('id')} {k}", "before": p[k], "after": nv})
                            p[k] = nv
                for s in p.get("series", []):
                    nv = sub(s.get("name"))
                    if nv != s.get("name"):
                        log.append({"op": i, "what": f"panel {p.get('id')} series name", "before": s.get("name"), "after": nv})
                        s["name"] = nv
                    if isinstance(s.get("data"), dict):
                        nd = {}
                        for c, r in s["data"].items():
                            nc = sub(c)
                            if nc != c:
                                log.append({"op": i, "what": f"panel {p.get('id')} category", "before": c, "after": nc})
                            nd[nc] = r
                        s["data"] = nd
                if p.get("categories"):
                    p["categories"] = [sub(c) for c in p["categories"]]
                for a in p.get("annotations", []):
                    for key in ("from", "to"):
                        if isinstance(a.get(key), str):
                            sn, sep, ca = a[key].partition("|")
                            if sep:
                                a[key] = f"{sub(sn) if sn == frm or (part and frm in sn) else sn}|{sub(ca) if ca == frm or (part and frm in ca) else ca}"
                            else:
                                a[key] = sub(a[key]) if (a[key] == frm or (part and frm in a[key])) else a[key]
                if isinstance(p.get("row_labels"), list):
                    p["row_labels"] = [sub(x) for x in p["row_labels"]]
                if isinstance(p.get("col_labels"), list):
                    p["col_labels"] = [sub(x) for x in p["col_labels"]]
            if isinstance(new.get("caption"), str) and frm in new["caption"]:
                new["caption"] = new["caption"].replace(frm, to)
                hit += 1
        elif kind == "recolor":
            for p in new.get("panels", []):
                for s in p.get("series", []):
                    if s.get("name") == op.get("series"):
                        log.append({"op": i, "what": f"panel {p.get('id')} series '{s['name']}' colour", "before": s.get("color"), "after": op.get("to")})
                        s["color"] = op.get("to")
                        hit += 1
        elif kind == "unit":
            for p in new.get("panels", []):
                if op.get("panel") in (None, p.get("id")):
                    log.append({"op": i, "what": f"panel {p.get('id')} unit", "before": p.get("y_unit"), "after": op.get("to")})
                    p["convert"] = {"from": op.get("from") or p.get("y_unit"), "factor": op.get("factor")}
                    p["y_unit"] = op.get("to")
                    hit += 1
        elif kind == "font":
            f = new.setdefault("figure", {})
            if op.get("family"):
                log.append({"op": i, "what": "font family", "before": f.get("font"), "after": op["family"]})
                f["font"] = op["family"]
            if op.get("size_pt"):
                log.append({"op": i, "what": "font size pt", "before": f.get("font_size_pt"), "after": op["size_pt"]})
                f["font_size_pt"] = op["size_pt"]
            hit = 1
        elif kind == "size":
            f = new.setdefault("figure", {})
            for k in ("width_mm", "height_mm", "width"):
                if op.get(k) is not None:
                    log.append({"op": i, "what": f"figure {k}", "before": f.get(k), "after": op[k]})
                    f[k] = op[k]
                    hit = 1
        elif kind == "set":
            try:
                tgt, key = _resolve_path(new, op["path"])
                old = tgt.get(key) if isinstance(tgt, dict) else tgt[key]
                tgt[key] = op.get("value")
                log.append({"op": i, "what": op["path"], "before": old, "after": op.get("value")})
                hit = 1
            except Exception as e:
                errors.append({"code": "EDIT_PATH_INVALID", "op": i, "detail": f"{op.get('path')}: {e}"})
                continue
        else:
            errors.append({"code": "EDIT_OP_UNKNOWN", "op": i, "detail": f"'{kind}' not in style/relabel/recolor/unit/font/size/set"})
            continue
        if not hit:
            errors.append({"code": "EDIT_TARGET_NOT_FOUND", "op": i, "detail": json.dumps(op, ensure_ascii=False)[:160]})
    for e in errors:
        e.setdefault("where", f"edit.ops[{e['op']}]")
    return new, log, errors


def _resolve_path(obj, path: str):
    toks = re.findall(r"[^.\[\]]+|\[\d+\]", path)
    cur = obj
    for t in toks[:-1]:
        cur = cur[int(t[1:-1])] if t.startswith("[") else cur[t]
    last = toks[-1]
    return (cur, int(last[1:-1])) if last.startswith("[") else (cur, last)


# =========================================================================== pipeline (shared with make_figure.py)
def workspace_from_map(smap: Dict[str, Any], base: Path) -> Workspace:
    files = []
    for v in smap.values():
        f = (base / v["file"]) if not Path(v["file"]).is_absolute() else Path(v["file"])
        if f not in files:
            files.append(f)
    sheets = C.load_tables(files, base if base.is_dir() else Path("."))
    out = []
    for sid, v in smap.items():
        f = ((base / v["file"]) if not Path(v["file"]).is_absolute() else Path(v["file"])).resolve()
        match = next((sh for sh in sheets if Path(sh["file"]).resolve() == f and sh.get("sheet") == v.get("sheet")), None)
        if match is not None:
            # keep the input-relative name and the content hash recorded at prepare time, so a rerun from the copied
            # source package writes the same data-src strings (and the same SVG bytes)
            out.append({**match, "id": sid, "rel": v.get("rel") or match.get("rel"), "sha256_expected": v.get("sha256"),
                        "sha256": match.get("sha256")})
    return Workspace(out)


def provenance(spec: Dict[str, Any], ws: Workspace, version: str) -> Dict[str, Any]:
    import hashlib

    import matplotlib

    srcs = {}
    for sh in ws.sheets.values():
        srcs[sh.get("rel") or Path(sh["file"]).name] = sh.get("sha256") or C.sha256_file(Path(sh["file"]))
    canon = json.dumps(spec, ensure_ascii=False, sort_keys=True).encode("utf-8")
    return {"generator": f"source-bound chart skill {version}", "matplotlib": matplotlib.__version__,
            "spec_sha256": hashlib.sha256(canon).hexdigest(), "sources_sha256": dict(sorted(srcs.items()))}


def render_pipeline(spec: Dict[str, Any], ws: Workspace, style: Dict[str, Any], out_base: Path, version: str) -> Dict[str, Any]:
    plan, warn, changes = build_plan(spec, ws, style)
    fig = spec.get("figure") or {}
    dpi = int(fig.get("dpi") or style.get("dpi", 600))
    transparent = bool(fig.get("transparent", style.get("transparent", False)))
    reg = render(plan, spec, style, {}, out_base, dpi, transparent)
    units = {p["id"]: (p.get("y_unit") if p["type"] != "heatmap" else (p.get("y_unit") or None)) for p in plan["panels"]}
    mm = make_mark_map(reg, plan, units)
    prov = provenance(spec, ws, version)
    tag = tag_svg(Path(reg["files"]["svg"]), mm, prov)
    return {"plan": plan, "reg": reg, "mark_map": mm, "units": units, "warn": warn, "changes": changes, "tag": tag,
            "provenance": prov, "dpi": dpi, "transparent": transparent}
