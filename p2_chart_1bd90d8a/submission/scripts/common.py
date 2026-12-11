"""Shared helpers for the source-bound chart skill.

Paths, timing, one-line JSON errors, output_contract normalisation (dict / list /
JSON Schema), table readers that keep physical cell addresses (CSV/TSV/XLSX/JSON,
XLSX via the standard library), unit parsing and conversion, PDF text and caption
extraction, and font discovery.  Standard library only (PyMuPDF optional).
"""
from __future__ import annotations

import csv
import hashlib
import io
import json
import math
import os
import re
import shutil
import subprocess
import sys
import time
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_DIR = SCRIPT_DIR.parent
SOFT_DEADLINE_S = 600.0  # after this, build.py finalises instead of iterating
HARD_DEADLINE_S = 870.0  # absolute end of all work (900 s platform budget minus a margin for result.json)


# --------------------------------------------------------------------------- paths
def paths() -> Dict[str, Path]:
    inp = Path(os.environ.get("CHART_INPUT_DIR", "/input"))
    work = Path(os.environ.get("CHART_WORK_DIR", "/app/work"))
    out = Path(os.environ.get("CHART_OUTPUT_DIR", "/app/output"))
    return {"input": inp.resolve(), "work": work.resolve(), "output": out.resolve(), "skill": SKILL_DIR}


def state_path() -> Path:
    return paths()["work"] / "state.json"


def load_state() -> Dict[str, Any]:
    p = state_path()
    if p.exists():
        try:
            return json.loads(p.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {}


def save_state(st: Dict[str, Any]) -> None:
    write_json(state_path(), st)


def elapsed_total() -> float:
    st = load_state()
    t0 = st.get("t0")
    return round(time.time() - t0, 1) if t0 else 0.0


def remaining_s() -> float:
    """Seconds left before the shared absolute deadline (t0 of prepare.py + HARD_DEADLINE_S).
    CHART_BUDGET_S overrides the budget (tests, slower platforms)."""
    budget = float(os.environ.get("CHART_BUDGET_S") or HARD_DEADLINE_S)
    return round(budget - elapsed_total(), 1)


def run_group(cmd: List[str], timeout: float, env: Optional[Dict[str, str]] = None, new_group: bool = True) -> Tuple[Optional[int], str, str]:
    """Run cmd with a hard timeout. new_group=True: in its own process group, and on timeout the whole group
    (the command and everything it started) is killed. new_group=False keeps it in the caller's group, so a
    parent that kills the caller's group also stops it. Returns (exit code or None on timeout, stdout, stderr)."""
    import signal

    p = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, env=env, start_new_session=new_group)
    try:
        out, err = p.communicate(timeout=max(1.0, timeout))
        return p.returncode, out, err
    except subprocess.TimeoutExpired:
        try:
            os.killpg(p.pid, signal.SIGKILL) if new_group else p.kill()
        except Exception:
            p.kill()
        try:
            out, err = p.communicate(timeout=10)
        except Exception:
            out, err = "", ""
        return None, out or "", (err or "") + f"\nkilled after {timeout:.0f} s (process group)"


def fault(name: str) -> bool:
    """Fault injection for the regression tests only (CHART_FAULT=render_hang,mupdf_fail,...)."""
    return name in {x.strip() for x in os.environ.get("CHART_FAULT", "").split(",") if x.strip()}


# --------------------------------------------------------------------------- io
def write_json(path: Path, obj: Any) -> None:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_text(json.dumps(obj, ensure_ascii=False, indent=2, default=_json_default), encoding="utf-8")
    os.replace(tmp, path)


def _json_default(o: Any) -> Any:
    if isinstance(o, Path):
        return str(o)
    if isinstance(o, (set, tuple)):
        return list(o)
    try:
        import numpy as np  # noqa

        if isinstance(o, np.generic):
            return o.item()
    except Exception:
        pass
    return str(o)


def read_json(path: Path, default: Any = None) -> Any:
    try:
        return json.loads(Path(path).read_text(encoding="utf-8"))
    except Exception:
        return default


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 16), b""):
            h.update(chunk)
    return h.hexdigest()


def emit(payload: Dict[str, Any]) -> None:
    sys.stdout.write(json.dumps(payload, ensure_ascii=False, separators=(",", ":"), default=_json_default) + "\n")
    sys.stdout.flush()


def fail(error_code: str, hint: str, path: str = "", exit_code: int = 2, **extra: Any) -> None:
    out = {"ok": False, "error_code": error_code, "path": path, "hint": hint}
    out.update(extra)
    out["elapsed"] = elapsed_total()
    emit(out)
    sys.exit(exit_code)


def which(name: str) -> Optional[str]:
    return shutil.which(name)


def plotting_ready() -> Optional[str]:
    """None if this interpreter can import matplotlib and numpy, else the ImportError text."""
    try:
        import matplotlib  # noqa: F401
        import numpy  # noqa: F401
        return None
    except Exception as e:  # ImportError or a broken install
        return f"{type(e).__name__}: {e}"


def python_with_matplotlib() -> Optional[str]:
    """Another python on this machine that has matplotlib + numpy (the sandbox's login shell may pick a bare one)."""
    on_path = [str(Path(d) / n) for d in os.environ.get("PATH", "").split(os.pathsep) if d for n in ("python3", "python")]
    cands = [sys.executable] + on_path + ["/usr/bin/python3", "/usr/local/bin/python3", "/opt/conda/bin/python3", "/opt/conda/bin/python",
                                          str(Path.home() / ".local/bin/python3")]
    seen = set()
    for c in cands:
        if not c or c in seen or not Path(c).exists():
            continue
        seen.add(c)
        code, _, _ = run([c, "-c", "import matplotlib, numpy"], timeout=30)
        if code == 0:
            return c
    return None


def run(cmd: List[str], timeout: float = 60.0) -> Tuple[int, str, str]:
    try:
        p = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
        return p.returncode, p.stdout, p.stderr
    except subprocess.TimeoutExpired:
        return 124, "", "timeout"
    except Exception as e:  # pragma: no cover
        return 127, "", str(e)


# --------------------------------------------------------------------------- case discovery
def find_case_and_task() -> Tuple[Optional[Path], Optional[Path]]:
    p = paths()
    case_cands = [p["input"] / "case.json", Path("/app/input/case.json"), Path("case.json")]
    task_cands = [p["input"] / "task.md", Path("/app/task.md"), Path("/app/input/task.md"), Path("task.md")]
    case = next((c for c in case_cands if c.is_file()), None)
    if case is None and p["input"].is_dir():
        found = sorted(p["input"].rglob("case.json"), key=lambda f: (len(f.parts), str(f)))
        case = found[0] if found else None
    if case is not None:  # the task description that belongs to this case sits next to it
        task_cands = [case.parent / "task.md", case.parent / "TASK.md"] + task_cands
    task = next((c for c in task_cands if c.is_file()), None)
    return case, task


def iter_strings(obj: Any, prefix: str = "") -> Iterable[Tuple[str, str]]:
    if isinstance(obj, dict):
        for k, v in obj.items():
            yield from iter_strings(v, f"{prefix}.{k}" if prefix else str(k))
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            yield from iter_strings(v, f"{prefix}[{i}]")
    elif isinstance(obj, str):
        yield prefix, obj


def find_key(obj: Any, names: Tuple[str, ...]) -> Any:
    """Depth-first search for the first key in names (case-insensitive)."""
    low = {n.lower() for n in names}
    if isinstance(obj, dict):
        for k, v in obj.items():
            if str(k).lower() in low:
                return v
        for v in obj.values():
            r = find_key(v, names)
            if r is not None:
                return r
    elif isinstance(obj, list):
        for v in obj:
            r = find_key(v, names)
            if r is not None:
                return r
    return None


# --------------------------------------------------------------------------- contract
_META_KEYS = {
    "required_fields", "required", "fields", "properties", "additionalProperties", "type",
    "$schema", "title", "description", "status_values", "status_key", "forbid_extra_fields",
    "definitions", "$defs", "result_json", "result_schema", "$id", "examples",
}
_FILE_RE = re.compile(r"\.(svg|pdf|png|tif|tiff|jpg|jpeg|eps|pptx|json|csv|xlsx|py|md|txt)$", re.I)


def normalize_contract(case: Dict[str, Any]) -> Dict[str, Any]:
    """Return {form, fields, descriptions, types, enums, status_key, status_values,
    forbid_extra, file_hints, raw}.  Works for dict-of-descriptions, list of names,
    and JSON Schema (also nested under result_json/result_schema)."""
    raw = None
    for k in ("output_contract", "outputContract", "contract", "expected_outputs", "deliverables"):
        if isinstance(case, dict) and k in case:
            raw = case[k]
            break
    if raw is None:
        raw = find_key(case, ("output_contract", "outputContract"))
    if isinstance(raw, str):
        try:
            raw = json.loads(raw)
        except Exception:
            raw = [s.strip() for s in re.split(r"[,;\n]", raw) if s.strip()]

    fields: List[str] = []
    desc: Dict[str, str] = {}
    types: Dict[str, Any] = {}
    enums: Dict[str, List[Any]] = {}
    status_values: Optional[List[str]] = None
    status_key = "status"
    forbid_extra = False
    file_hints: Dict[str, str] = {}
    form = "none"

    file_list: Dict[str, List[str]] = {}

    def note_file(val: Any) -> None:
        if isinstance(val, str) and _FILE_RE.search(val.strip()):
            ext = _FILE_RE.search(val.strip()).group(1).lower()
            if ext in ("tif", "tiff"):
                ext = "tiff"
            if ext == "jpeg":
                ext = "jpg"
            rel = safe_relpath(val.strip())
            file_hints.setdefault(ext, rel)
            if rel not in file_list.setdefault(ext, []):
                file_list[ext].append(rel)

    def take_schema(sch: Dict[str, Any]) -> None:
        nonlocal forbid_extra, status_values, status_key
        if sch.get("additionalProperties") is False:
            forbid_extra = True
        props = sch.get("properties") if isinstance(sch.get("properties"), dict) else {}
        req = sch.get("required") if isinstance(sch.get("required"), list) else []
        for k in list(req) + list(props.keys()):
            if str(k) not in fields:
                fields.append(str(k))
        for k, spec in props.items():
            if not isinstance(spec, dict):
                continue
            if isinstance(spec.get("description"), str):
                desc[str(k)] = spec["description"]
            t = spec.get("type")
            if isinstance(t, list):
                t = next((x for x in t if x != "null"), t[0] if t else None)
            if t:
                types[str(k)] = t
            if isinstance(spec.get("enum"), list):
                enums[str(k)] = spec["enum"]
                if str(k).lower() in ("status", "case_status", "run_status", "state"):
                    status_key = str(k)
                    status_values = [str(x) for x in spec["enum"]]
            if "const" in spec:
                enums[str(k)] = [spec["const"]]
            note_file(spec.get("default"))
            note_file(spec.get("const"))

    if isinstance(raw, list):
        form = "list"
        for item in raw:
            if isinstance(item, str):
                s = item.strip()
                if s:
                    fields.append(s)
                    note_file(s)
            elif isinstance(item, dict):
                nm = item.get("name") or item.get("field") or item.get("key")
                if isinstance(nm, str):
                    fields.append(nm)
                    if isinstance(item.get("description"), str):
                        desc[nm] = item["description"]
                    if item.get("type"):
                        types[nm] = item["type"]
                note_file(item.get("path") or item.get("filename"))
    elif isinstance(raw, dict):
        inner = raw.get("result_json") or raw.get("result_schema") or raw.get("schema")
        if isinstance(inner, dict) and (inner.get("properties") or inner.get("required")):
            form = "schema"
            take_schema(inner)
        if raw.get("properties") or (raw.get("type") == "object" and "required" in raw):
            form = "schema"
            take_schema(raw)
        for rk in ("required_fields", "fields"):
            if isinstance(raw.get(rk), list):
                form = "schema" if form == "schema" else "dict"
                for x in raw[rk]:
                    nm = x if isinstance(x, str) else (x.get("name") if isinstance(x, dict) else None)
                    if nm and nm not in fields:
                        fields.append(str(nm))
        if isinstance(raw.get("status_values"), list):
            status_values = [str(x) for x in raw["status_values"]]
        if raw.get("forbid_extra_fields") is True:
            forbid_extra = True
        if form != "schema":
            form = "dict"
            for k, v in raw.items():
                ks = str(k).strip()
                if not ks or ks in _META_KEYS:
                    continue
                if ks not in fields:
                    fields.append(ks)
                if isinstance(v, str):
                    desc[ks] = v
                    note_file(v)
                elif isinstance(v, dict):
                    if isinstance(v.get("description"), str):
                        desc[ks] = v["description"]
                    if v.get("type"):
                        types[ks] = v["type"]
                    note_file(v.get("filename") or v.get("path") or v.get("default"))
                elif isinstance(v, list):
                    enums[ks] = v
                    if ks.lower() in ("status", "status_values", "allowed_status"):
                        status_values = [str(x) for x in v]
        for k, v in raw.items():
            if isinstance(v, str):
                note_file(v)
    # strings anywhere in contract that look like output filenames
    for _, s in iter_strings(raw):
        for m in re.finditer(r"((?:[\w\-.]+/)*[\w\-.]+\.(svg|pdf|png|tiff?))\b", s, re.I):
            note_file(m.group(1))
    if "case_id" not in fields:
        fields.insert(0, "case_id")
    return {
        "form": form,
        "fields": list(dict.fromkeys(fields)),
        "descriptions": desc,
        "types": types,
        "enums": enums,
        "status_key": status_key,
        "status_values": status_values,
        "forbid_extra": forbid_extra,
        "file_hints": file_hints,
        "file_list": file_list,
        "raw": raw,
    }


def safe_relpath(val: str) -> str:
    """'figures/figure03.svg' stays a relative sub-path of /app/output; absolute paths, '..', drive letters and
    the /app/output prefix are reduced to what is safe to write inside the output folder."""
    v = val.strip().replace("\\", "/")
    for pre in ("/app/output/", "app/output/", "./"):
        if v.startswith(pre):
            v = v[len(pre):]
    parts = [x for x in v.split("/") if x not in ("", ".")]
    if v.startswith("/") or any(x == ".." for x in parts) or (parts and re.match(r"^[A-Za-z]:$", parts[0])):
        return parts[-1] if parts else v
    return "/".join(parts)


def map_status(internal: str, allowed: Optional[List[str]]) -> str:
    """Map complete|incomplete|failed to the contract's own vocabulary, never upgrading."""
    if not allowed:
        return internal
    if internal in allowed:
        return internal
    syn = {
        "complete": ["complete", "completed", "success", "succeeded", "ok", "done", "pass", "passed"],
        "incomplete": ["incomplete", "partial", "partially_complete", "needs_review", "in_progress"],
        "failed": ["failed", "failure", "error", "blocked", "incomplete", "partial"],
    }
    lower = {a.lower(): a for a in allowed}
    for cand in syn.get(internal, []):
        if cand in lower:
            return lower[cand]
    success = set(syn["complete"])
    if internal != "complete":
        for a in allowed:
            if a.lower() not in success:
                return a
        return internal  # the vocabulary has only success words: never claim success; finish.py records the conflict
    return allowed[0]


# --------------------------------------------------------------------------- numbers & units
_MISSING_TOKENS = {"", "na", "n/a", "nan", "nd", "n.d.", "n.d", "none", "null", "-", "--", "—", "missing", "#n/a", "#div/0!", "#value!", "nr", "n.r."}


def parse_number(s: Any) -> Tuple[Optional[float], str]:
    """Return (value, kind) where kind in num|pct|empty|missing|text."""
    if s is None:
        return None, "empty"
    if isinstance(s, bool):
        return None, "text"
    if isinstance(s, (int, float)):
        if isinstance(s, float) and (math.isnan(s) or math.isinf(s)):
            return None, "missing"
        return float(s), "num"
    t = unicodedata.normalize("NFKC", str(s)).strip()
    if t == "":
        return None, "empty"
    if t.lower() in _MISSING_TOKENS:
        return None, "missing"
    t2 = t.replace("−", "-").replace("–", "-").replace(" ", "")
    pct = t2.endswith("%")
    if pct:
        t2 = t2[:-1]
    if re.fullmatch(r"[-+]?\d{1,3}(,\d{3})+(\.\d+)?", t2):
        t2 = t2.replace(",", "")
    m = re.fullmatch(r"[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?", t2)
    if m:
        v = float(t2)
        if math.isinf(v) or math.isnan(v):
            return None, "missing"
        return v, "pct" if pct else "num"
    m = re.fullmatch(r"([-+]?\d+\.?\d*)[x×]10\^?([-+]?\d+)", t2)
    if m:
        return float(m.group(1)) * 10 ** int(m.group(2)), "num"
    return None, "text"


_UNIT_PAREN = re.compile(r"[\(\[（【]\s*([^()\[\]（）【】]{1,40})\s*[\)\]）】]\s*$")


def parse_unit(header: str) -> Optional[str]:
    if not header:
        return None
    h = unicodedata.normalize("NFKC", str(header)).strip()
    m = _UNIT_PAREN.search(h)
    if m:
        u = m.group(1).strip()
        bad = re.fullmatch(r"n\s*=\s*\d+", u, re.I) or "," in u or len(u.split()) > 3 or \
            re.search(r"\b(mean|median|s\.?e\.?m|s\.?d|sd|sem|n|ci|replicates?|samples?|group|vs\.?)\b", u, re.I)
        if not bad:
            return normalize_unit(u)
    m = re.search(r",\s*([^,]{1,20})$", h)
    if m and looks_like_unit(m.group(1)):
        return normalize_unit(m.group(1))
    m = re.search(r"(?:unit|单位)\s*[:：]\s*(\S+)", h, re.I)
    if m:
        return normalize_unit(m.group(1))
    return None


def normalize_unit(u: str) -> str:
    u = unicodedata.normalize("NFKC", u).strip()
    u = u.replace("μ", "µ").replace("u", "µ") if re.fullmatch(r"u(g|l|L|m|M|mol|s)(/.*)?", u) else u.replace("μ", "µ")
    return u


_UNIT_WORDS = {"%", "fold", "a.u.", "au", "rlu", "cpm", "cells", "count", "counts", "ratio", "°c", "h", "hr", "min", "s", "d", "days", "mm", "cm", "kg", "g"}


def looks_like_unit(s: str) -> bool:
    s = s.strip().lower()
    if s in _UNIT_WORDS:
        return True
    return bool(re.fullmatch(r"[pnµumckμ]?(g|l|m|mol|s|hz|pa|v|a)(/[pnµumckμ]?(g|l|ml|m|mol|s|kg|cell|cells|well|mg))?", s))


_PREFIX = {"p": 1e-12, "n": 1e-9, "µ": 1e-6, "u": 1e-6, "μ": 1e-6, "m": 1e-3, "c": 1e-2, "d": 1e-1, "": 1.0, "k": 1e3}
_BASES = {"g": "mass", "l": "volume", "L": "volume", "M": "molar", "mol": "amount", "m": "length", "s": "time", "Hz": "freq", "Pa": "pressure", "V": "volt", "A": "amp"}
_TIME = {"s": 1.0, "sec": 1.0, "min": 60.0, "h": 3600.0, "hr": 3600.0, "hrs": 3600.0, "d": 86400.0, "day": 86400.0, "days": 86400.0}


def _simple_unit(u: str) -> Optional[Tuple[str, float]]:
    u = u.strip()
    if u in _TIME:
        return "time", _TIME[u]
    for base in sorted(_BASES, key=len, reverse=True):
        if u.endswith(base):
            pre = u[: -len(base)]
            if pre in _PREFIX:
                return _BASES[base], _PREFIX[pre]
    return None


def unit_factor(src: str, dst: str) -> Optional[float]:
    """Multiplicative factor converting a value in src unit to dst unit, or None."""
    if not src or not dst:
        return None
    a = normalize_unit(src).replace(" ", "")
    b = normalize_unit(dst).replace(" ", "")
    if a == b:
        return 1.0
    if a == "%" and b.lower() in ("fraction", "1", "ratio"):
        return 0.01
    if b == "%" and a.lower() in ("fraction", "1", "ratio"):
        return 100.0
    pa, pb = a.split("/"), b.split("/")
    if len(pa) != len(pb) or len(pa) > 2:
        return None
    f = 1.0
    for i, (x, y) in enumerate(zip(pa, pb)):
        sx, sy = _simple_unit(x), _simple_unit(y)
        if not sx or not sy or sx[0] != sy[0]:
            return None
        r = sx[1] / sy[1]
        f = f * r if i == 0 else f / r
    return f


# --------------------------------------------------------------------------- A1 refs
def col_to_idx(col: str) -> int:
    n = 0
    for ch in col.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def idx_to_col(i: int) -> str:
    s = ""
    while i > 0:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


_REF_RE = re.compile(r"^\s*(.+)!\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?\s*$")


def parse_ref(ref: str) -> Optional[Tuple[str, int, int, int, int]]:
    """'S1!B5:B10' -> ('S1', r0, c0, r1, c1) 1-based inclusive. The table part may also be an input-relative
    path ('a/data.csv!B2:B6', 'b/book.xlsx[Sheet1]!C3'); row 0 does not exist and is rejected."""
    m = _REF_RE.match(str(ref))
    if not m:
        return None
    sid, c0, r0, c1, r1 = m.group(1).strip().strip("'\""), m.group(2), int(m.group(3)), m.group(4), m.group(5)
    if r0 < 1 or (r1 is not None and int(r1) < 1) or not sid:
        return None
    c0i = col_to_idx(c0)
    c1i = col_to_idx(c1) if c1 else c0i
    r1i = int(r1) if r1 else r0
    return sid, min(r0, r1i), min(c0i, c1i), max(r0, r1i), max(c0i, c1i)


# --------------------------------------------------------------------------- tables
def make_cell(raw: Any, numfmt_date: bool = False, formula: Optional[str] = None, nocache: bool = False) -> Dict[str, Any]:
    if nocache:
        return {"raw": "", "num": None, "kind": "formula_nocache", "formula": formula}
    v, kind = parse_number(raw)
    c: Dict[str, Any] = {"raw": "" if raw is None else str(raw), "num": v, "kind": kind}
    if numfmt_date and kind == "num":
        c["kind"] = "date"
        c["num"] = None
        try:
            import datetime as _dt

            c["raw"] = (_dt.datetime(1899, 12, 30) + _dt.timedelta(days=float(raw))).date().isoformat()
        except Exception:
            pass
    if formula:
        c["formula"] = formula
    return c


def _decode_text(b: bytes) -> str:
    for enc in ("utf-8-sig", "gb18030", "latin-1"):
        try:
            return b.decode(enc)
        except Exception:
            continue
    return b.decode("utf-8", "replace")


def _sniff_delimiter(sample: str) -> str:
    """Pick the delimiter that splits the first lines into the most consistent column count (>1),
    parsing quotes properly, so '"a;b",1' stays two columns."""
    lines = [ln for ln in sample.splitlines() if ln.strip()][:40]
    if len(lines) > 1 and len(sample) >= 5000:
        lines = lines[:-1]  # last line of a cut sample may be partial
    best, best_score = ",", (-1.0, 0)
    for d in (",", "\t", ";", "|"):
        try:
            counts = [len(r) for r in csv.reader(io.StringIO("\n".join(lines)), delimiter=d)]
        except csv.Error:
            continue
        if not counts:
            continue
        mode = max(set(counts), key=counts.count)
        if mode < 2:
            continue
        score = (counts.count(mode) / len(counts), mode)
        if score > best_score:
            best, best_score = d, score
    return best


def read_csv_sheet(path: Path) -> Dict[str, Any]:
    text = _decode_text(path.read_bytes())
    sample = text[:5000]
    delim = ","
    if path.suffix.lower() == ".tsv":
        delim = "\t"
    else:
        delim = _sniff_delimiter(sample)
    cells: Dict[Tuple[int, int], Dict[str, Any]] = {}
    nrows = ncols = 0
    for r, row in enumerate(csv.reader(io.StringIO(text), delimiter=delim), start=1):
        nrows = r
        for c, val in enumerate(row, start=1):
            if val.strip() != "":
                cells[(r, c)] = make_cell(val)
                ncols = max(ncols, c)
    return {"sheet": None, "cells": cells, "nrows": nrows, "ncols": ncols, "hidden_rows": [], "merged": [], "hidden": False}


_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
_RNS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
_DATE_FMT_IDS = set(range(14, 23)) | {45, 46, 47}


def _is_date_fmt(code: str) -> bool:
    c = re.sub(r'"[^"]*"|\[[^\]]*\]|\\.', "", code or "").lower()
    return bool(re.search(r"[dmy]", c)) and not re.search(r"[0#?]", c)


def read_xlsx_sheets(path: Path) -> List[Dict[str, Any]]:
    out: List[Dict[str, Any]] = []
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        shared: List[str] = []
        if "xl/sharedStrings.xml" in names:
            root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in root.findall("m:si", _NS):
                shared.append("".join(t.text or "" for t in si.iter("{%s}t" % _NS["m"])))
        date_styles: set = set()
        pct_styles: set = set()
        if "xl/styles.xml" in names:
            st = ET.fromstring(z.read("xl/styles.xml"))
            custom = {}
            nf = st.find("m:numFmts", _NS)
            if nf is not None:
                for f in nf.findall("m:numFmt", _NS):
                    custom[int(f.get("numFmtId", "0"))] = f.get("formatCode", "")
            xfs = st.find("m:cellXfs", _NS)
            if xfs is not None:
                for i, xf in enumerate(xfs.findall("m:xf", _NS)):
                    fid = int(xf.get("numFmtId", "0"))
                    if fid in _DATE_FMT_IDS or (fid in custom and _is_date_fmt(custom[fid])):
                        date_styles.add(i)
                    elif fid in (9, 10) or (fid in custom and "%" in re.sub(r'"[^"]*"|\\.', "", custom[fid])):
                        pct_styles.add(i)
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = {}
        if "xl/_rels/workbook.xml.rels" in names:
            rr = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
            for rel in rr:
                tgt = rel.get("Target", "")
                tgt = tgt.lstrip("/") if tgt.startswith("/") else "xl/" + tgt
                rels[rel.get("Id")] = tgt.replace("xl/xl/", "xl/")
        sheets_el = wb.find("m:sheets", _NS)
        for sh in (sheets_el if sheets_el is not None else []):
            name = sh.get("name")
            target = rels.get(sh.get(_RNS), "")
            if target not in names:
                continue
            root = ET.fromstring(z.read(target))
            cells: Dict[Tuple[int, int], Dict[str, Any]] = {}
            hidden_rows: List[int] = []
            nrows = ncols = 0
            sd = root.find("m:sheetData", _NS)
            for row in (sd if sd is not None else []):
                r = int(row.get("r", "0") or 0)
                if row.get("hidden") in ("1", "true"):
                    hidden_rows.append(r)
                for c in row.findall("m:c", _NS):
                    ref = c.get("r", "")
                    m = re.match(r"([A-Z]+)(\d+)", ref)
                    if not m:
                        continue
                    ci, ri = col_to_idx(m.group(1)), int(m.group(2))
                    t = c.get("t", "n")
                    s_idx = int(c.get("s", "0") or 0)
                    v_el = c.find("m:v", _NS)
                    f_el = c.find("m:f", _NS)
                    formula = f_el.text if f_el is not None and f_el.text else None
                    v = v_el.text if v_el is not None else None
                    if t == "s" and v is not None:
                        raw = shared[int(v)] if int(v) < len(shared) else ""
                        cell = make_cell(raw, formula=formula)
                        if cell["kind"] in ("num", "pct"):
                            cell["stored_as_text"] = True
                    elif t == "inlineStr":
                        is_el = c.find("m:is", _NS)
                        raw = "".join(x.text or "" for x in is_el.iter("{%s}t" % _NS["m"])) if is_el is not None else ""
                        cell = make_cell(raw, formula=formula)
                    elif t == "str":
                        cell = make_cell(v, formula=formula, nocache=(v is None and formula is not None))
                    elif t == "b":
                        cell = {"raw": "TRUE" if v == "1" else "FALSE", "num": None, "kind": "text"}
                    elif t == "e":
                        cell = {"raw": v or "#ERR", "num": None, "kind": "missing", "excel_error": True}
                    else:
                        if v is None and formula is not None:
                            cell = make_cell(None, formula=formula, nocache=True)
                        elif v is None:
                            continue
                        else:
                            cell = make_cell(v, numfmt_date=(s_idx in date_styles), formula=formula)
                            if s_idx in pct_styles and cell["kind"] == "num":
                                # Excel stores 0.5 and shows 50%: use what the author sees, keep the stored value
                                cell.update({"stored": cell["num"], "num": round(cell["num"] * 100, 12), "kind": "pct",
                                             "raw": f"{cell['num'] * 100:.10g}%", "excel_percent_format": True})
                    if cell["kind"] == "empty":
                        continue
                    cells[(ri, ci)] = cell
                    nrows, ncols = max(nrows, ri), max(ncols, ci)
            merged = []
            mc = root.find("m:mergeCells", _NS)
            if mc is not None:
                merged = [m.get("ref") for m in mc.findall("m:mergeCell", _NS)]
            out.append({"sheet": name, "cells": cells, "nrows": nrows, "ncols": ncols, "hidden_rows": hidden_rows,
                        "merged": merged, "hidden": sh.get("state") in ("hidden", "veryHidden")})
    return out


def read_json_sheet(path: Path) -> Optional[Dict[str, Any]]:
    data = read_json(path)
    rows: List[List[Any]] = []
    if isinstance(data, dict):
        for k in ("data", "rows", "records", "table"):
            if isinstance(data.get(k), list):
                data = data[k]
                break
    if isinstance(data, list) and data and all(isinstance(x, dict) for x in data):
        header = list(dict.fromkeys(k for d in data for k in d.keys()))
        rows = [header] + [[d.get(h) for h in header] for d in data]
    elif isinstance(data, dict) and data and all(isinstance(v, list) for v in data.values()):
        header = list(data.keys())
        n = max(len(v) for v in data.values())
        rows = [header] + [[data[h][i] if i < len(data[h]) else None for h in header] for i in range(n)]
    else:
        return None
    cells = {}
    for r, row in enumerate(rows, start=1):
        for c, val in enumerate(row, start=1):
            if val is not None and str(val).strip() != "":
                cells[(r, c)] = make_cell(val)
    return {"sheet": None, "cells": cells, "nrows": len(rows), "ncols": len(rows[0]) if rows else 0, "hidden_rows": [], "merged": [], "hidden": False}


def convert_xls(path: Path, work: Path) -> Optional[Path]:
    """Convert once into <work>/converted and reuse that copy (never write next to the inputs)."""
    outdir = paths()["work"] / "converted" / hashlib.sha256(str(Path(path).resolve()).encode()).hexdigest()[:10]
    cand = outdir / (path.stem + ".xlsx")
    if cand.exists():
        return cand
    soff = which("soffice") or which("libreoffice")
    if not soff:
        return None
    outdir.mkdir(parents=True, exist_ok=True)
    code, _, _ = run([soff, "--headless", "--convert-to", "xlsx", "--outdir", str(outdir), str(path)], timeout=90)
    cand = outdir / (path.stem + ".xlsx")
    return cand if code == 0 and cand.exists() else None


def load_tables(files: List[Path], work: Path) -> List[Dict[str, Any]]:
    """Read every tabular file; assign stable ids S1, S2, ... in sorted path order."""
    sheets: List[Dict[str, Any]] = []
    for f in files:
        ext = f.suffix.lower()
        try:
            if ext in (".csv", ".tsv", ".txt"):
                sh = read_csv_sheet(f)
                if sh["cells"]:
                    sheets.append({**sh, "file": f})
            elif ext in (".xlsx", ".xlsm"):
                for sh in read_xlsx_sheets(f):
                    if sh["cells"]:
                        sheets.append({**sh, "file": f})
            elif ext == ".xls":
                conv = convert_xls(f, work)
                if conv:
                    for sh in read_xlsx_sheets(conv):
                        if sh["cells"]:
                            sheets.append({**sh, "file": f, "converted_from_xls": str(conv)})
                else:
                    sheets.append({"file": f, "sheet": None, "cells": {}, "nrows": 0, "ncols": 0,
                                   "error": "XLS_UNREADABLE: legacy .xls needs LibreOffice (soffice) to convert; none found. Ask for .xlsx/.csv or install it"})
            elif ext == ".json":
                sh = read_json_sheet(f)
                if sh and sh["cells"]:
                    sheets.append({**sh, "file": f})
        except Exception as e:
            sheets.append({"file": f, "sheet": None, "cells": {}, "nrows": 0, "ncols": 0, "error": f"{type(e).__name__}: {e}"})
    inp = paths()["input"]
    hashes: Dict[str, str] = {}
    for i, sh in enumerate(sheets, start=1):
        sh["id"] = f"S{i}"
        f = Path(sh["file"])
        sh.setdefault("rel", rel_input(f, inp))
        if "sha256" not in sh and f.is_file():
            hashes.setdefault(str(f), sha256_file(f))
            sh["sha256"] = hashes[str(f)]
    return sheets


def rel_input(f: Path, inp: Optional[Path] = None) -> str:
    """Path of an input file relative to the input folder (posix); the unique name used in specs, data-src and maps."""
    inp = inp or paths()["input"]
    try:
        return Path(f).resolve().relative_to(Path(inp).resolve()).as_posix()
    except Exception:
        return Path(f).name


def detect_blocks(sh: Dict[str, Any], max_blocks: int = 16) -> List[Dict[str, Any]]:
    """Split a sheet into rectangular blocks separated by empty rows/columns and describe
    each block's header, columns (with ready-to-use range refs) and row labels."""
    cells = sh["cells"]
    if not cells:
        return []
    rows = sorted({r for r, _ in cells})
    bands: List[Tuple[int, int]] = []
    start = prev = rows[0]
    for r in rows[1:]:
        if r != prev + 1:
            bands.append((start, prev))
            start = r
        prev = r
    bands.append((start, prev))
    merged_vals: Dict[Tuple[int, int], str] = {}
    for ref in sh.get("merged") or []:
        pr = parse_ref("X!" + ref)
        if not pr:
            continue
        _, r0, c0, r1, c1 = pr
        top = cells.get((r0, c0))
        if top:
            for rr in range(r0, r1 + 1):
                for cc in range(c0, c1 + 1):
                    if (rr, cc) != (r0, c0):
                        merged_vals[(rr, cc)] = top["raw"]
    blocks = []
    pending_titles: List[str] = []
    for (b0, b1) in bands:
        band_cells = [cells[(r, c)] for (r, c) in cells if b0 <= r <= b1]
        if b0 == b1 and all(v["kind"] in ("text", "date") for v in band_cells) and len(band_cells) <= 2:
            pending_titles.extend(v["raw"] for v in band_cells)
            continue
        cols = sorted({c for (r, c) in cells if b0 <= r <= b1})
        segs: List[Tuple[int, int]] = []
        s = p = cols[0]
        for c in cols[1:]:
            if c != p + 1:
                segs.append((s, p))
                s = c
            p = c
        segs.append((s, p))
        for (c0, c1) in segs:
            blk = _describe_block(sh, b0, b1, c0, c1, merged_vals)
            if pending_titles:
                blk["title"] = pending_titles + blk["title"]
            blocks.append(blk)
            if len(blocks) >= max_blocks:
                return blocks
        pending_titles = []
    return blocks


def _describe_block(sh, r0, r1, c0, c1, merged_vals) -> Dict[str, Any]:
    cells = sh["cells"]
    sid = sh["id"]
    data_row = None
    title_lines: List[str] = []
    for r in range(r0, r1 + 1):
        vals = [cells[(r, c)] for c in range(c0, c1 + 1) if (r, c) in cells]
        nnum = sum(1 for v in vals if v["kind"] in ("num", "pct"))
        if vals and nnum >= max(1, 0.5 * len(vals)):
            data_row = r
            break
    if data_row is None:
        data_row = r1 + 1
    header_rows = list(range(r0, data_row))
    # rows with a single text cell at top are titles ("Fig. 3b", "Source data for ...")
    while header_rows and sum(1 for c in range(c0, c1 + 1) if (header_rows[0], c) in cells) == 1 and len(header_rows) > 1:
        r = header_rows.pop(0)
        title_lines.append(next(cells[(r, c)]["raw"] for c in range(c0, c1 + 1) if (r, c) in cells))
    columns = []
    label_col = None
    for c in range(c0, c1 + 1):
        hparts = []
        for r in header_rows:
            v = cells.get((r, c), {}).get("raw") or merged_vals.get((r, c))
            if v and v not in hparts:
                hparts.append(str(v).strip())
        header = " | ".join(hparts)
        nums, n_missing, n_text, n_date, last = [], 0, 0, 0, data_row
        texts = []
        for r in range(data_row, r1 + 1):
            cell = cells.get((r, c))
            if cell is None:
                continue
            last = r
            if cell["kind"] in ("num", "pct"):
                nums.append(cell["num"])
            elif cell["kind"] in ("missing", "formula_nocache"):
                n_missing += 1
            elif cell["kind"] == "date":
                n_date += 1
                texts.append(cell["raw"])
            else:
                n_text += 1
                texts.append(cell["raw"])
        col = idx_to_col(c)
        info: Dict[str, Any] = {"col": col, "header": header}
        if data_row <= r1:
            info["ref"] = f"{sid}!{col}{data_row}:{col}{last}"
        u = parse_unit(header)
        if u:
            info["unit"] = u
        if nums:
            info.update({"n_num": len(nums), "mean": round(sum(nums) / len(nums), 6), "min": min(nums), "max": max(nums)})
        if n_missing:
            info["n_missing"] = n_missing
        if n_text:
            info["n_text"] = n_text
            distinct = list(dict.fromkeys(texts))
            info["distinct_text"] = distinct[:20] + (["..."] if len(distinct) > 20 else [])
        if n_date:
            info["n_date_formatted"] = n_date
        if n_text and not nums and label_col is None:
            label_col = col
        columns.append(info)
    preview = []
    for r in range(data_row, min(r1, data_row + 2) + 1):
        preview.append([cells.get((r, c), {}).get("raw", "") for c in range(c0, c1 + 1)])
    rng = f"{idx_to_col(c0)}{r0}:{idx_to_col(c1)}{r1}"
    blk = {"range": f"{sid}!{rng}", "title": title_lines, "header_rows": header_rows, "first_data_row": data_row,
           "last_row": r1, "columns": columns[:40], "preview_rows": preview}
    if label_col:
        blk["label_col"] = label_col
    if len(columns) > 40:
        blk["columns_truncated"] = len(columns)
    hid = [r for r in sh.get("hidden_rows", []) if r0 <= r <= r1]
    if hid:
        blk["hidden_rows"] = hid
    return blk


def sheet_label(sh: Dict[str, Any]) -> str:
    return f"{Path(sh['file']).name}" + (f" [{sh['sheet']}]" if sh.get("sheet") else "")


# --------------------------------------------------------------------------- PDF
def mupdf():
    """PyMuPDF module (new name first, so no deprecation warning). Raises ImportError if absent."""
    try:
        import pymupdf as m  # type: ignore
    except ImportError:
        import fitz as m  # type: ignore
    return m


def pdf_pages_text(pdf: Path) -> Tuple[List[str], str]:
    try:
        fitz = mupdf()

        doc = fitz.open(str(pdf))
        if doc.needs_pass:
            return [], "encrypted"
        pages = [p.get_text("text") for p in doc]
        return pages, "pymupdf"
    except ImportError:
        pass
    except Exception as e:
        return [], f"error: {e}"
    if which("pdftotext"):
        code, out, err = run(["pdftotext", "-layout", str(pdf), "-"], timeout=60)
        if code == 0:
            return out.split("\f"), "pdftotext"
        return [], f"pdftotext failed: {err[:200]}"
    return [], "no_pdf_tool"


_CAP_RE = re.compile(r"^[ \t]*(Extended Data Fig(?:ure)?\.?|Supplementary Fig(?:ure)?\.?|Supp(?:l)?\.? Fig\.?|Fig\.?|Figure|FIGURE|FIG\.?|图)"
                     r"\s*0*(\d+)(?=\s*[\.:｜|：]|\s+[A-Z\u4e00-\u9fff]|\s*$)", re.M)


def _cap_kind(prefix: str) -> str:
    p = prefix.lower()
    return "extended" if p.startswith("extended") else ("supplementary" if p.startswith("sup") else "main")


def find_captions(pages: List[str], fig_no: Optional[int], kind: str = "main") -> List[Dict[str, Any]]:
    """Caption paragraphs of figure fig_no. A real caption starts a paragraph ('Figure 3. Title...', 'Fig. 3 | ...');
    an in-text mention ('as shown in Fig. 3b', 'Extended Data Fig. 3' when the main figure is wanted) ranks below.
    Ranked by that evidence, then page order - never by length."""
    caps = []
    for pi, text in enumerate(pages, start=1):
        for m in _CAP_RE.finditer(text):
            n = int(m.group(2))
            if fig_no is not None and n != fig_no:
                continue
            ck = _cap_kind(m.group(1))
            seg = text[m.start(): m.start() + 2500]
            nxt = _CAP_RE.search(seg, 10)
            if nxt:
                seg = seg[: nxt.start()]
            seg = re.sub(r"[ \t]+", " ", seg).strip()
            if len(seg) < 40:
                continue
            before = text[max(0, m.start() - 3): m.start()]
            prev_line = text[:m.start()].rstrip(" \t").rsplit("\n", 2)
            para_start = m.start() == 0 or before.endswith("\n\n") or "\n\n" in text[max(0, m.start() - 4): m.start() + 1] \
                or (len(prev_line) >= 2 and prev_line[-2].rstrip().endswith((".", ":", "。")) and prev_line[-1].strip() == "") \
                or text[:m.start()].strip() == ""
            after = text[m.end(): m.end() + 3]
            punct = bool(re.match(r"\s*[\.:｜|：]", after))
            score = (3 if para_start else 0) + (2 if punct else 0) + (4 if ck == kind else -4)
            caps.append({"page": pi, "figure": n, "kind": ck, "score": score, "paragraph_start": para_start, "text": seg[:1800]})
    caps.sort(key=lambda c: (-c["score"], c["page"]))
    return caps[:4]


_PANEL_MARK = re.compile(r"(?:(?<=^)|(?<=[\.;:。]\s)|(?<=\|\s)|(?<=\n))\(?([a-h])\)?[,\.|:)]\s+(?=[A-Z0-9\u4e00-\u9fff(])|\(([a-h])\)\s", re.M)


def caption_panels(text: str) -> Dict[str, str]:
    """Split a caption into per-panel segments: 'a, Serum IL-6 ... b, Body weight ...' or '(a) ... (b) ...'."""
    hits = [(m.start(), (m.group(1) or m.group(2)).lower()) for m in _PANEL_MARK.finditer(text)]
    out: Dict[str, str] = {}
    for k, (pos, letter) in enumerate(hits):
        end = hits[k + 1][0] if k + 1 < len(hits) else len(text)
        if letter not in out:
            out[letter] = text[pos:end].strip()
    return out


def caption_facts(text: str) -> Dict[str, Any]:
    """Error-bar words and n values stated in one caption (or one panel's part of it)."""
    low = text.lower()
    errs = []
    for key, pat in (("sem", r"s\.?e\.?m\.?|standard error"), ("sd", r"\bs\.?d\.?\b|standard deviation"), ("ci95", r"95\s*%\s*(c\.?i\.?|confidence)")):
        if re.search(pat, low):
            errs.append(key)
    ns = sorted({int(x) for x in re.findall(r"\bn\s*=\s*(\d+)", text)})
    return {"error_types": errs, "n_values": ns}


def target_figure_kind(texts: List[str]) -> str:
    """'extended' / 'supplementary' when the task names such a figure, else 'main'."""
    for t in texts:
        m = re.search(r"(extended\s+data|supplementary|supp\.?)\s+fig", t or "", re.I)
        if m:
            return "extended" if m.group(1).lower().startswith("extended") else "supplementary"
    return "main"


def target_figure_number(texts: List[str]) -> Optional[int]:
    for t in texts:
        m = re.search(r"(?:fig(?:ure)?|图)[\s_\-\.]*0*(\d{1,2})", t or "", re.I)
        if m:
            return int(m.group(1))
    return None


# --------------------------------------------------------------------------- fonts
LATIN_SANS = ["Arial", "Helvetica", "Liberation Sans", "Nimbus Sans", "TeX Gyre Heros", "Noto Sans", "DejaVu Sans"]
LATIN_SERIF = ["Times New Roman", "Times", "Liberation Serif", "Nimbus Roman", "TeX Gyre Termes", "Noto Serif", "DejaVu Serif"]
CJK_SANS = ["Noto Sans CJK SC", "Noto Sans SC", "Source Han Sans SC", "Source Han Sans CN", "WenQuanYi Micro Hei", "WenQuanYi Zen Hei",
            "Microsoft YaHei", "SimHei", "PingFang SC", "Heiti SC", "STHeiti", "Hiragino Sans GB", "Arial Unicode MS", "Droid Sans Fallback",
            "Noto Sans CJK JP", "Noto Serif CJK SC"]
CJK_SERIF = ["Noto Serif CJK SC", "Noto Serif SC", "Source Han Serif SC", "SimSun", "Songti SC", "STSong", "AR PL UMing CN", "Noto Sans CJK SC"]


def probe_fonts() -> Dict[str, Any]:
    """Families visible to matplotlib (preferred) or fontconfig."""
    names: Dict[str, str] = {}
    try:
        from matplotlib import font_manager as fm  # type: ignore

        for f in fm.fontManager.ttflist:
            names.setdefault(f.name, f.fname)
    except Exception:
        pass
    if not names and which("fc-list"):
        code, out, _ = run(["fc-list", "--format", "%{family[0]}\t%{file}\n"], timeout=30)
        for line in out.splitlines():
            if "\t" in line:
                fam, fn = line.split("\t", 1)
                names.setdefault(fam.strip(), fn.strip())

    def pick(cands: List[str]) -> Optional[str]:
        return next((c for c in cands if c in names), None)

    res = {
        "sans": pick(LATIN_SANS), "serif": pick(LATIN_SERIF),
        "cjk_sans": pick(CJK_SANS), "cjk_serif": pick(CJK_SERIF),
        "n_families": len(names),
    }
    res["files"] = {k: names.get(v) for k, v in res.items() if isinstance(v, str)}
    return res


def has_cjk(s: str) -> bool:
    return any("㐀" <= ch <= "鿿" or "豈" <= ch <= "﫿" or "　" <= ch <= "〿" or "＀" <= ch <= "￯" for ch in s or "")


# --------------------------------------------------------------------------- tokens
_TOKEN_RE = re.compile(r"[A-Za-zͰ-Ͽµ][A-Za-z0-9Ͱ-Ͽµ\-+/.]*[A-Za-z0-9+Ͱ-Ͽ]|[A-Za-z]")


def tokens(text: str) -> List[str]:
    return [t.strip(".-/") for t in _TOKEN_RE.findall(unicodedata.normalize("NFKC", text or "")) if t.strip(".-/")]


def edit_distance(a: str, b: str, cap: int = 3) -> int:
    if abs(len(a) - len(b)) > cap:
        return cap + 1
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i] + [0] * len(b)
        for j, cb in enumerate(b, 1):
            cur[j] = min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb))
        prev = cur
    return prev[-1]
