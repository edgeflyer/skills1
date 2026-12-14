#!/usr/bin/env python3
"""Shared utilities: paths, state, honest result plumbing, output_contract
normalisation (dict / list / JSON Schema), PDF spans, table cells, fonts.

Every skill script imports this. Pure standard library.
"""
from __future__ import annotations

import json
import os
import platform
import re
import shutil
import subprocess
import sys
import time
import unicodedata
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

sys.dont_write_bytecode = True

SOFT_DEADLINE_S = 870.0   # the case budget is 900 s; stop spending at 870
EXPORT_TOOL_TIMEOUT_S = 60.0


# --------------------------------------------------------------------------- paths & state
def paths() -> Dict[str, Path]:
    env = os.environ
    d = {
        "input": Path(env.get("ROUTE_INPUT_DIR", "/input")),
        "work": Path(env.get("ROUTE_WORK_DIR", "/app/work")),
        "output": Path(env.get("ROUTE_OUTPUT_DIR", "/app/output")),
        "skill": Path(__file__).resolve().parent.parent,
    }
    d["work"].mkdir(parents=True, exist_ok=True)
    d["output"].mkdir(parents=True, exist_ok=True)
    return d


def state_path() -> Path:
    return paths()["work"] / "state.json"


def load_state() -> Dict[str, Any]:
    try:
        return json.loads(state_path().read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_state(st: Dict[str, Any]) -> None:
    write_json(state_path(), st)


def elapsed_total() -> float:
    st = load_state()
    t0 = st.get("t0")
    return time.time() - float(t0) if t0 else 0.0


def fault(name: str) -> None:
    """Test-only fault injection, enabled exclusively via the ROUTE_FAULT env var.

    ROUTE_FAULT=hang -> time.sleep(86400); ROUTE_FAULT=crash -> RuntimeError;
    ROUTE_FAULT=noexport -> build.py behaves as if no PDF/PNG exporter existed.
    Never set in production runs; used by the regression suite to prove the
    child-process timeout isolation and the previous-figure preservation path.
    """
    mode = os.environ.get("ROUTE_FAULT", "").strip()
    if not mode:
        return
    if mode == "hang" and name in ("render", "child_render"):
        time.sleep(86400)
    if mode == "crash" and name == "crash":
        raise RuntimeError("injected crash (ROUTE_FAULT)")


def remaining_s() -> float:
    return SOFT_DEADLINE_S - elapsed_total()


def now_str() -> str:
    return time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime())


# --------------------------------------------------------------------------- files & processes
def write_jsonl(path: Path, rows: List[Any]) -> None:
    """One JSON object per line, so `grep -i word file` shows the span id next to its text."""
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_text("".join(json.dumps(r, ensure_ascii=False, default=_json_default) + "\n" for r in rows), encoding="utf-8")
    os.replace(str(tmp), str(path))


def write_json(path: Path, obj: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_text(json.dumps(obj, ensure_ascii=False, indent=2, default=_json_default) + "\n", encoding="utf-8")
    os.replace(str(tmp), str(path))


def _json_default(o: Any) -> Any:
    if isinstance(o, Path):
        return str(o)
    return str(o)


def read_json(path: Path, default: Any = None) -> Any:
    try:
        return json.loads(path.read_text(encoding="utf-8-sig"))
    except Exception:
        return default


def sha256_file(path: Path) -> str:
    import hashlib

    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def sha8(text: str) -> str:
    import hashlib

    return hashlib.sha256(text.encode("utf-8")).hexdigest()[:8]


def which(name: str) -> Optional[str]:
    cand = shutil.which(name) or shutil.which(name, path="/usr/bin:/usr/local/bin:/opt/homebrew/bin:/snap/bin")
    if cand:
        return cand
    for p in (f"/Applications/LibreOffice.app/Contents/MacOS/{name}",):
        if Path(p).is_file():
            return p
    return None


def run(cmd: List[str], timeout: float = 60.0, env: Optional[Dict[str, str]] = None) -> Tuple[int, str, str]:
    """Run with a hard timeout; returns (returncode, stdout, stderr)."""
    try:
        p = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout, env=env)
        return p.returncode, p.stdout or "", p.stderr or ""
    except subprocess.TimeoutExpired as e:
        out = (e.stdout or b"")
        err = (e.stderr or b"") + f"\n[timeout after {timeout}s]".encode()
        return 124, out.decode("utf-8", "ignore"), err.decode("utf-8", "ignore")
    except FileNotFoundError as e:
        return 127, "", f"command not found: {e}"
    except Exception as e:
        return 1, "", f"{type(e).__name__}: {e}"


def emit(payload: Dict[str, Any]) -> None:
    sys.stdout.write(json.dumps(payload, ensure_ascii=False) + "\n")
    sys.stdout.flush()


def fail(error_code: str, hint: str, path: str = "", exit_code: int = 2, **extra: Any) -> None:
    emit({"ok": False, "error_code": error_code, "path": path, "hint": hint, **extra})
    sys.exit(exit_code)


def find_case_and_task() -> Tuple[Optional[Path], Optional[Path]]:
    p = paths()
    case_cands = [p["input"] / "case.json", Path("/input/case.json"), Path("case.json")]
    task_cands = [p["input"] / "task.md", Path("/app/task.md"), Path("/input/task.md"), Path("task.md")]
    case = next((c for c in case_cands if c.is_file()), None)
    if case is None and p["input"].is_dir():
        found = sorted(p["input"].rglob("case.json"), key=lambda f: (len(f.parts), str(f)))
        case = found[0] if found else None
    if case is not None:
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


def rel_input(f: Path, inp: Optional[Path] = None) -> str:
    inp = inp or paths()["input"]
    try:
        return str(f.resolve().relative_to(inp.resolve()))
    except Exception:
        return f.name


# --------------------------------------------------------------------------- output contract
_META_KEYS = {
    "required_fields", "required", "fields", "properties", "additionalProperties", "type",
    "$schema", "title", "description", "status_values", "status_key", "forbid_extra_fields",
    "definitions", "$defs", "result_json", "result_schema", "$id", "examples",
}
_FILE_RE = re.compile(r"\.(svg|pdf|png|tif|tiff|jpg|jpeg|eps|pptx|json|csv|xlsx|py|md|txt)$", re.I)


def _ref_target(ref: str, roots: List[Dict[str, Any]]) -> Optional[Dict[str, Any]]:
    for root in roots:
        cur: Any = root
        for part in ref[2:].split("/"):
            cur = cur.get(part.replace("~1", "/").replace("~0", "~")) if isinstance(cur, dict) else None
        if isinstance(cur, dict):
            return cur
    return None


def _merge_schema(a: Any, b: Any) -> Any:
    """Two allOf branches constraining the same property: union of properties and required fields."""
    if not (isinstance(a, dict) and isinstance(b, dict)):
        return a if a else b
    out = dict(b)
    out.update(a)
    if isinstance(a.get("properties"), dict) or isinstance(b.get("properties"), dict):
        pr = dict(b.get("properties") or {})
        for k, v in (a.get("properties") or {}).items():
            pr[k] = _merge_schema(v, pr[k]) if k in pr else v
        out["properties"] = pr
    req = list(a.get("required") or []) + [r for r in b.get("required") or [] if r not in (a.get("required") or [])]
    if req:
        out["required"] = req
    return out


def deref_root(sch: Any, roots: Optional[List[Dict[str, Any]]] = None) -> Any:
    """A schema whose root is only a local $ref (or an allOf of object parts) becomes a plain object schema,
    so its properties / required fields are visible; $defs / definitions are kept for the nested refs."""
    if not isinstance(sch, dict):
        return sch
    roots = [sch] + list(roots or [])
    out = dict(sch)
    for _ in range(8):
        ref = out.get("$ref")
        tgt = _ref_target(ref, roots) if isinstance(ref, str) and ref.startswith("#/") else None
        if tgt is None:
            break
        out.pop("$ref")
        merged = dict(tgt)
        merged.update(out)              # keys written next to the $ref win
        out = merged
    if isinstance(out.get("allOf"), list):
        props: Dict[str, Any] = dict(out.get("properties") or {})
        req: List[Any] = list(out.get("required") or [])
        for part in out["allOf"]:
            part = deref_root(part, roots) if isinstance(part, dict) else None
            if not isinstance(part, dict):
                continue
            for k_, v_ in (part.get("properties") or {}).items():
                props[k_] = _merge_schema(props[k_], v_) if k_ in props else v_
            req += [r for r in part.get("required") or [] if r not in req]
            if part.get("additionalProperties") is False and "additionalProperties" not in out:
                out["additionalProperties"] = False
        if props or req:
            out["properties"], out["required"] = props, req
            out.setdefault("type", "object")
    return out


def normalize_contract(case: Dict[str, Any]) -> Dict[str, Any]:
    """Return {form, fields, descriptions, types, enums, status_key, status_values,
    forbid_extra, file_hints, raw} for dict-of-descriptions, list of names or JSON Schema."""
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
    required_fields: List[str] = []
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
        for k in req:
            ks = str(k)
            if ks not in required_fields:
                required_fields.append(ks)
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
                if str(k) == status_key or str(k).lower() in ("status", "case_status", "run_status", "state") \
                        or re.search(r"(?:^|_)(?:status|state)$", str(k), re.I):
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
        raw = deref_root(raw)
        for ik in ("result_json", "result_schema", "schema"):
            if isinstance(raw.get(ik), dict):
                raw = dict(raw, **{ik: deref_root(raw[ik], [raw])})
        if isinstance(raw.get("status_key"), str) and raw["status_key"].strip():
            status_key = raw["status_key"].strip()
        if isinstance(raw.get("status_values"), list):
            status_values = [str(x) for x in raw["status_values"]]
        if raw.get("forbid_extra_fields") is True:
            forbid_extra = True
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
                    if isinstance(v.get("enum"), list):
                        enums[ks] = v["enum"]
                        if ks.lower() in ("status", "case_status", "run_status", "state") or ks == status_key:
                            status_key = ks
                            status_values = [str(x) for x in v["enum"]]
                    if "const" in v:
                        enums[ks] = [v["const"]]
                    note_file(v.get("filename") or v.get("path") or v.get("default") or v.get("const"))
                elif isinstance(v, list):
                    enums[ks] = v
                    if ks.lower() in ("status", "status_values", "allowed_status", "case_status", "run_status", "state") or ks == status_key:
                        status_key = ks
                        status_values = [str(x) for x in v]
        for k, v in raw.items():
            if isinstance(v, str):
                note_file(v)
    for _, s in iter_strings(raw):
        s_clean = s.replace(r"\.", ".")
        for m in re.finditer(r"((?:[\w\-.]+/)*[\w\-.]+\.(svg|pdf|png|tiff?))\b", s_clean, re.I):
            note_file(m.group(1))
    if "case_id" not in fields:
        fields.insert(0, "case_id")
    if form == "none":
        # no contract found anywhere: deliver the skill's standard fields
        form = "list"
        fields = ["case_id", "status", "editable_source", "export_artifact",
                  "content_map", "compliance_checks", "exceptions"]
        desc = {"editable_source": "the editable SVG plus how to reproduce it",
                "export_artifact": "vector PDF and >=300 DPI PNG rendered from the SVG",
                "content_map": "element_map.json/csv binding every drawn element to its source",
                "compliance_checks": "the 9 verification checks and their results",
                "exceptions": "material-level or runtime limitations, honestly declared"}
    return {
        "form": form,
        "fields": list(dict.fromkeys(fields)),
        "required_fields": list(dict.fromkeys(required_fields)) if form == "schema" else list(dict.fromkeys(fields)),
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
    v = val.strip().replace("\\", "/")
    for pre in ("/app/output/", "app/output/", "./"):
        if v.startswith(pre):
            v = v[len(pre):]
    parts = [x for x in v.split("/") if x not in ("", ".")]
    if v.startswith("/") or any(x == ".." for x in parts) or (parts and re.match(r"^[A-Za-z]:$", parts[0])):
        return parts[-1] if parts else v
    return "/".join(parts)


def map_status(internal: str, allowed: Optional[List[str]]) -> str:
    """Map complete|incomplete|failed into the contract's own vocabulary, never upgrading
    failures to success and never mapping success to a failure label."""
    if not allowed:
        return internal
    if internal in allowed:
        return internal
    syn = {
        "complete": ["complete", "completed", "success", "succeeded", "successfully_delivered",
                     "delivered", "ok", "done", "pass", "passed", "valid", "成功", "完成", "已完成", "通过", "已交付"],
        "incomplete": ["incomplete", "partial", "partially_complete", "needs_review", "in_progress", "pending",
                       "部分完成", "未完成", "不完整", "部分成功", "待复核"],
        "failed": ["failed", "failure", "error", "blocked", "aborted", "rejected", "失败", "运行失败", "错误",
                   "incomplete", "partial", "未完成", "部分完成"],
    }
    fail_tokens = ("fail", "error", "err", "block", "incomp", "partial", "abort", "reject", "invalid", "miss", "unsuccess",
                   "失败", "错误", "未完成", "不完整", "部分", "中止", "终止", "拒绝", "缺失", "阻塞", "异常", "待", "未通过")
    succ_tokens = ("complete", "success", "deliver", "ok", "done", "pass", "valid", "ready", "finish", "accept",
                   "成功", "完成", "通过", "交付", "就绪", "合格")

    negated = ("无错误", "没有错误", "零错误", "无异常", "无问题", "无缺失", "未发现问题", "no error", "no errors", "error-free",
               "error free", "without error", "no issue", "no issues", "no failure", "no failures", "zero errors")

    def _norm(s: str) -> str:   # "无错误" / "error-free" / "no_errors" are success words, not failure words
        sl = re.sub(r"[_\-.]+", " ", s.lower())
        sl = re.sub(r"\b(no|zero|without)\s*(errors?|issues?|failures?|problems?)\b", " ok ", sl)
        sl = re.sub(r"\b(errors?|issues?|failures?)\s*free\b", " ok ", sl)
        for ng in negated:
            sl = sl.replace(ng, " ok ")
        return sl

    def _looks_fail(s: str) -> bool:
        sl = _norm(s)
        return any(tok in sl for tok in fail_tokens) or any(t in sl for t in ("需处理", "需要处理", "需修改", "需修复", "需复核", "需人工"))

    def _looks_succ(s: str) -> bool:
        sl = _norm(s)
        return any(tok in sl for tok in succ_tokens) and not _looks_fail(s)

    lower = {a.lower(): a for a in allowed}
    for cand in syn.get(internal, []):
        if cand in lower:
            return lower[cand]
    if internal == "complete":
        for a in allowed:
            if _looks_succ(a):
                return a
        for a in allowed:
            if not _looks_fail(a):
                return a
        return internal  # vocabulary only contains failure labels: never map success to failure
    # non-complete: never upgrade to a success label
    for a in allowed:
        if _looks_fail(a):
            return a
    if any(_looks_succ(a) for a in allowed):
        for a in allowed:
            if not _looks_succ(a):
                return a
    return internal  # unrecognised or success-only vocabulary: never claim success


# --------------------------------------------------------------------------- PDF text & spans
def pdf_pages_text(pdf: Path) -> Tuple[List[str], str]:
    """Per-page text via pdftotext (poppler) or PyMuPDF; returns (pages, tool)."""
    tool = "pdftotext"
    try:
        import fitz  # type: ignore

        doc = fitz.open(str(pdf))
        if doc.needs_pass:
            return [], "encrypted"
        pages = [doc[i].get_text("text") for i in range(len(doc))]
        doc.close()
        if any(p.strip() for p in pages):
            return pages, "fitz"
    except Exception:
        pass
    pdftotext = which("pdftotext")
    if pdftotext:
        try:
            import subprocess as sp

            info = sp.run([pdftotext, "-v"], capture_output=True, text=True, timeout=10)
            out = info.stdout + info.stderr
            m = re.search(r"pdfinfo version (\d+\.\d+)", out) or re.search(r"version (\d+\.\d+)", out)
            ver = tuple(int(x) for x in (m.group(1).split(".") if m else ["0", "0"]))
            if ver >= (0, 62):
                r = sp.run([pdftotext, "-layout", str(pdf), "-"], capture_output=True, text=True, timeout=120)
            else:
                r = sp.run([pdftotext, str(pdf), "-"], capture_output=True, text=True, timeout=120)
            txt = r.stdout or ""
            if "may not be copied" in txt or "encrypted" in (r.stderr or "").lower():
                return [], "encrypted"
            parts = txt.split("\f")
            if len(parts) > 1 and not parts[-1].strip():
                parts = parts[:-1]          # pdftotext ends every page, including the last, with a form feed
            if r.returncode == 0 and any(x.strip() for x in parts):
                return parts, "pdftotext"   # otherwise (crash / empty output) fall through to the built-in reader
        except Exception:
            pass
    # last resort: the bundled standard-library extractor (no external tools needed)
    try:
        import pdf_text

        pages = pdf_text.extract_pages(pdf)
        if any(p.strip() for p in pages):
            return pages, "stdlib pdf_text"
        return pages, "none"
    except ValueError:
        return [], "encrypted"
    except Exception:
        return [], "none"


def _join_lines(text: str) -> str:
    """Re-flow PDF line breaks inside a paragraph. Blank lines and short heading-like lines
    (no closing punctuation, much shorter than a body line) stay paragraph breaks."""
    lines = [l.strip() for l in text.split("\n")]
    lens = sorted(len(l) for l in lines if l)
    typical = lens[int(len(lens) * 0.75)] if len(lens) >= 4 else 80
    paras: List[str] = []
    buf, last = "", ""
    for l in lines:
        if not l:
            if buf:
                paras.append(buf)
            buf, last = "", ""
            continue
        if not buf:
            buf, last = l, l
            continue
        heading = (len(last) < 0.6 * typical and not re.search(r"[.,;:，。；：、(\-]$", last)
                   and (l[:1].isupper() or l[:1].isdigit() or has_cjk(l[:1]) or l[:1] in "([“\""))
        if heading:
            paras.append(buf)
            buf = l
        elif last.endswith("-") and l[:1].islower() and len(last) >= 0.6 * typical:
            buf = buf[:-1] + l
        else:
            buf += ("" if (has_cjk(buf[-1:]) and has_cjk(l[:1])) else " ") + l
        last = l
    if buf:
        paras.append(buf)
    return "\n\n".join(paras)


def split_sentences(text: str) -> List[str]:
    text = _join_lines(text.replace("\r", ""))
    text = re.sub(r"[ \t]+", " ", text)
    parts = re.split(r"(?<=[.!?。！？；;])\s+(?=[A-Z0-9(\[\u4e00-\u9fff“\"])|(?<=[。！？；])|\n\s*\n+", text)
    out: List[str] = []
    for p in parts:
        p = (p or "").strip()
        if not p:
            continue
        if out and (_ABBR_END.search(out[-1]) or re.fullmatch(r"\(?\d{1,2}[.)]", out[-1])):
            out[-1] = out[-1] + " " + p
            continue
        out.append(p)
    return [o for o in out if len(o) >= 2]


_ABBR_END = re.compile(r"(?:\b(?:Fig|Figs|Eq|Eqs|Ref|Refs|No|Nos|vs|ca|approx|al|e\.g|i\.e|cf|resp|Tab|Sect|Ch|Vol|pp|St|Dr|Mr|Ms|Inc|Ltd|Co|Corp)\.)$")


def build_spans(pages: List[str]) -> List[Dict[str, Any]]:
    """p<page>-s<idx> span ids; one per sentence, kept as extracted."""
    spans: List[Dict[str, Any]] = []
    for pi, page in enumerate(pages, start=1):
        for si, sent in enumerate(split_sentences(page), start=1):
            spans.append({"span_id": f"p{pi}-s{si:02d}", "page": pi, "text": sent[:8000]})   # full sentence: values late in a long one stay citable
    return spans


# --------------------------------------------------------------------------- tables
def sniff(path: Path) -> str:
    try:
        head = path.open("rb").read(4096)
    except Exception:
        return "unreadable"
    ext = path.suffix.lower()
    if head.startswith(b"%PDF"):
        return "pdf"
    if head.startswith(b"\x89PNG"):
        return "png"
    if head[:3] == b"\xff\xd8\xff":
        return "jpg"
    if head.startswith(b"PK"):
        import zipfile

        try:
            names = zipfile.ZipFile(path).namelist()
            if any(n.startswith("xl/") for n in names):
                return "xlsx"
            if any(n.startswith("ppt/") for n in names):
                return "pptx"
            if any(n.startswith("word/") for n in names):
                return "docx"
        except Exception:
            pass
        return "zip"
    txt = head.decode("utf-8", "ignore").lstrip().lower()
    if "<svg" in txt[:2000] or "<svg" in txt:
        return "svg"
    if ext == ".csv":
        return "csv"
    if ext == ".tsv":
        return "tsv"
    if ext == ".json":
        return "json"
    if ext in (".md", ".txt"):
        return "text"
    return ext[1:] or "unknown"


def _col_letters(i: int) -> str:
    s = ""
    i += 1
    while i > 0:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def _cell_name(r: int, c: int) -> str:
    return f"{_col_letters(c)}{r + 1}"


def read_xlsx(path: Path) -> List[Dict[str, Any]]:
    """Minimal xlsx reader (zipfile + xml, stdlib only). One dict per sheet."""
    import xml.etree.ElementTree as ET
    import zipfile

    NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    z = zipfile.ZipFile(path)
    shared = []
    if "xl/sharedStrings.xml" in z.namelist():
        root = ET.fromstring(z.read("xl/sharedStrings.xml"))
        for si in root.findall(f"{{{NS}}}si"):
            shared.append("".join(t.text or "" for t in si.iter(f"{{{NS}}}t")))
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    sheets = []
    for sh in wb.find(f"{{{NS}}}sheets").findall(f"{{{NS}}}sheet"):
        rid = sh.get(f"{{{'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}}}id")
        name = sh.get("name", "")
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        target = None
        for rel in rels:
            if rel.get("Id") == rid:
                target = rel.get("Target", "")
        if target:
            target = target.lstrip("/")
            if not target.startswith("xl/"):
                target = "xl/" + target
        if target and target in z.namelist():
            sr = ET.fromstring(z.read(target))
            rows = sr.find(f"{{{NS}}}sheetData")
            grid: Dict[str, Dict[str, Any]] = {}
            nrows = ncols = 0
            for row in rows.findall(f"{{{NS}}}row") if rows is not None else []:
                for c in row.findall(f"{{{NS}}}c"):
                    ref = c.get("r", "")
                    m = re.match(r"([A-Z]+)(\d+)", ref)
                    if not m:
                        continue
                    col = 0
                    for ch in m.group(1):
                        col = col * 26 + (ord(ch) - 64)
                    col -= 1
                    rn = int(m.group(2)) - 1
                    v = c.find(f"{{{NS}}}v")
                    raw: Any = None
                    if c.get("t") == "inlineStr":
                        is_el = c.find(f"{{{NS}}}is")
                        if is_el is not None:
                            raw = "".join(t.text or "" for t in is_el.iter(f"{{{NS}}}t"))
                    elif v is not None:
                        if c.get("t") == "s":
                            raw = shared[int(v.text)] if int(v.text) < len(shared) else v.text
                        elif c.get("t") == "b":
                            raw = v.text == "1"
                        elif c.get("t") == "str":
                            raw = v.text
                        else:
                            raw = v.text
                    grid[_cell_name(rn, col)] = {"raw": raw, "row": rn + 1, "col": col}
                    nrows = max(nrows, rn + 1)
                    ncols = max(ncols, col + 1)
            sheets.append({"sheet": name, "nrows": nrows, "ncols": ncols, "cells": grid})
    if not sheets:
        raise ValueError("no readable sheets in xlsx")
    return sheets


def read_delimited(path: Path, delim: str) -> Dict[str, Any]:
    import csv

    rows = []
    with path.open("r", encoding="utf-8-sig", errors="replace", newline="") as f:
        for row in csv.reader(f, delimiter=delim):
            rows.append([c.strip() for c in row])     # blank rows keep their place: addresses match the file
    while rows and not any(rows[-1]):
        rows.pop()
    cells: Dict[str, Dict[str, Any]] = {}
    for r, row in enumerate(rows):
        for c, v in enumerate(row):
            if v != "":
                cells[_cell_name(r, c)] = {"raw": v, "row": r + 1, "col": c}
    return {"sheet": "", "nrows": len(rows), "ncols": max((len(r) for r in rows), default=0), "cells": cells}


def read_table(path: Path) -> List[Dict[str, Any]]:
    kind = sniff(path)
    if kind == "csv":
        return [read_delimited(path, ",")]
    if kind == "tsv":
        return [read_delimited(path, "\t")]
    if kind == "xlsx":
        return read_xlsx(path)
    if kind == "json":
        obj = read_json(path)
        if obj is None:
            return []
        if isinstance(obj, list) and obj and all(isinstance(x, dict) for x in obj):
            keys = list(dict.fromkeys(k for x in obj for k in x.keys()))
            cells: Dict[str, Dict[str, Any]] = {}
            for r, x in enumerate(obj):
                for c, k in enumerate(keys):
                    cells[_cell_name(r, c)] = {"raw": x.get(k), "row": r + 1, "col": c}
            return [{"sheet": "", "nrows": len(obj), "ncols": len(keys), "cells": cells,
                     "header_note": f"columns are JSON keys: {keys[:12]}"}]
        return []
    return []


def load_tables(files: List[Path], work: Path) -> List[Dict[str, Any]]:
    """Read every table file; assign deterministic short ids S1..Sn in file order."""
    out: List[Dict[str, Any]] = []
    for f in files:
        try:
            sheets = read_table(f)
        except Exception as e:
            out.append({"file": str(f), "rel": rel_input(f), "error": f"{type(e).__name__}: {e}", "id": None})
            continue
        for sh in sheets:
            sh["file"] = str(f)
            sh["rel"] = rel_input(f)
            sh["sha256"] = sha256_file(f)
            sh["id"] = f"S{len(out) + 1}"
            out.append(sh)
    return out


# --------------------------------------------------------------------------- fonts & text
CJK_FONT_PRIORITY = (
    "Noto Sans CJK SC", "Noto Sans SC", "Noto Sans CJK",
    "PingFang SC", "Heiti SC",
    "WenQuanYi Micro Hei", "WenQuanYi Zen Hei",
    "Source Han Sans SC", "Source Han Sans CN", "Source Han Sans",
    "Microsoft YaHei", "Hiragino Sans GB", "SimHei", "SimSun", "AR PL",
)
SANS_FONT_PRIORITY = (
    "Arial", "Helvetica Neue", "Helvetica", "DejaVu Sans", "Liberation Sans", "Noto Sans",
)
SERIF_FONT_PRIORITY = (
    "DejaVu Serif", "Times New Roman", "Liberation Serif", "Georgia",
)


def _pick_font_by_priority(families: List[str], priority: Tuple[str, ...], substr: bool = False) -> Optional[str]:
    clean = [f for f in families if f and not f.startswith(".")]
    by_low = {f.lower(): f for f in clean}
    for want in priority:
        if want.lower() in by_low:
            return by_low[want.lower()]
    if substr:
        for want in priority:
            wl = want.lower()
            matches = [f for f in clean if wl in f.lower()]
            if matches:
                # prefer shortest / base family name (e.g. "Hiragino Sans GB" over "... W6")
                matches.sort(key=lambda s: (len(s), s))
                return matches[0]
    return None


def probe_fonts() -> Dict[str, Any]:
    fc = which("fc-list")
    sans = cjk = serif = None
    cjk_available: List[str] = []
    if fc:
        code, out, _ = run([fc, ":", "family"], timeout=20)
        families = set()
        for line in (out or "").splitlines():
            for f in line.split(","):
                f = f.strip()
                if f and not f.startswith("."):
                    families.add(f)
        fl = sorted(families)
        cjk = _pick_font_by_priority(fl, CJK_FONT_PRIORITY, substr=True)
        for want in CJK_FONT_PRIORITY:
            hit = _pick_font_by_priority(fl, (want,), substr=True)
            if hit and hit not in cjk_available:
                cjk_available.append(hit)
        sans = _pick_font_by_priority(fl, SANS_FONT_PRIORITY, substr=False) or (fl[0] if fl else None)
        serif = _pick_font_by_priority(fl, SERIF_FONT_PRIORITY, substr=False)
    # On macOS, PingFang SC / Heiti SC are native Simplified Chinese fonts (avoid Japanese HiraginoSans bold fallback)
    if platform.system() == "Darwin":
        if "Heiti SC" in cjk_available:
            cjk = "Heiti SC"
        if Path("/System/Library/Fonts/PingFang.ttc").exists() or "Heiti SC" in cjk_available:
            if "PingFang SC" not in cjk_available:
                cjk_available.insert(0, "PingFang SC")
            if not cjk:
                cjk = "PingFang SC"
    sans_final = sans or "DejaVu Sans"
    serif_final = serif or "DejaVu Serif"
    cjk_chain: List[str] = []
    for f in ([cjk] if cjk else []) + cjk_available + ["Noto Sans CJK SC", "Noto Sans SC", "PingFang SC",
                                                        "Heiti SC", "WenQuanYi Micro Hei", "Source Han Sans SC",
                                                        "Microsoft YaHei", "Hiragino Sans GB", sans_final, "sans-serif"]:
        if f and f not in cjk_chain:
            cjk_chain.append(f)
    sans_chain: List[str] = []
    for f in [sans_final, "Arial", "Helvetica Neue", "Helvetica", "DejaVu Sans", "Liberation Sans", "sans-serif"]:
        if f and f not in sans_chain:
            sans_chain.append(f)
    return {
        "sans": sans_final,
        "serif": serif_final,
        "cjk_sans": cjk,
        "sans_stack": ", ".join(sans_chain),
        "cjk_stack": ", ".join(cjk_chain),
        "cjk_available": cjk_available[:8],
    }


def has_cjk(s: str) -> bool:
    return any("\u2e80" <= ch <= "\u9fff" or "\uf900" <= ch <= "\ufaff" for ch in s)


def tokens(text: str) -> List[str]:
    return sorted(set(re.findall(r"[A-Za-z0-9][A-Za-z0-9._()'/-]{1,40}", unicodedata.normalize("NFKC", text))))


# --------------------------------------------------------------------------- cell references
def parse_cell_ref(ref: str) -> Optional[Tuple[str, int, int]]:
    """'S1!B4' or 'B4' -> (sheet_id_or_None, row1, col1); row/col are 1-based."""
    m = re.fullmatch(r"([A-Za-z0-9_\-./\\]+!)?([A-Za-z]+)(\d+)", (ref or "").strip())
    if not m:
        return None
    col = 0
    for ch in m.group(2).upper():
        col = col * 26 + (ord(ch) - 64)
    return m.group(1).rstrip("!") if m.group(1) else None, int(m.group(3)), col


def parse_range_ref(ref: str) -> Optional[Tuple[str, int, int, int, int]]:
    """'S1!B4:B9' -> (sheet_id_or_None, r1, c1, r2, c2)."""
    parts = (ref or "").strip().split("!")
    sheet = parts[0] if len(parts) == 2 else None
    rng = parts[-1].split(":")
    a = parse_cell_ref(rng[0])
    b = parse_cell_ref(rng[1]) if len(rng) == 2 else a
    if not a or not b:
        return None
    return sheet, a[1], a[2], b[1], b[2]


def cell_value(table: Dict[str, Any], ref: str) -> Tuple[Optional[str], str]:
    """Resolve a single cell ref against a table dict; returns (raw_value_or_None, note)."""
    if "S" not in ref and "!" not in ref:
        p = parse_cell_ref(ref)
        if not p:
            return None, f"bad cell ref {ref!r}"
        r, c = p[1], p[2]
        cells = table.get("cells", {})
        v = cells.get(_cell_name(r - 1, c - 1))
        if v is None:
            return None, f"cell {_cell_name(r - 1, c - 1)} empty in {table.get('rel')}"
        return (v.get("raw") if isinstance(v, dict) else v), ""
    return None, "sheet-qualified refs are resolved by the caller"


def ref_sheet_cells(tables: List[Dict[str, Any]], ref: str) -> List[Dict[str, Any]]:
    """Resolve 'S1!B4:B9' or 'S1!B4' or 'rel/path!B4:B9' to {table, cell_name, raw, row, col} list."""
    r = parse_range_ref(ref)
    if not r:
        return []
    sheet, r1, c1, r2, c2 = r
    out = []
    for t in tables:
        if t.get("error") or not t.get("id"):
            continue
        hit = (sheet is None and "!" not in ref) or sheet in (t["id"], t.get("rel"), str(t.get("file")),
                                                              str(Path(t.get("rel", "")).name))
        if not hit:
            continue
        cells = t.get("cells", {})
        for rn in range(r1, r2 + 1):
            for cn in range(c1, c2 + 1):
                name = _cell_name(rn - 1, cn - 1)
                v = cells.get(name)
                if v is None:
                    continue  # out-of-range or blank: never fabricate a cell
                out.append({"table": t["id"], "rel": t.get("rel"), "cell": name, "row": rn, "col": cn,
                            "raw": (v.get("raw") if isinstance(v, dict) else v)})
        if out:
            return out
    return out


def looks_before(stem: str) -> bool:
    """File names that ask for the unedited figure (before.svg, original_figure.svg, 原图.svg)."""
    return bool(re.search(r"(^|[_\-\s.])(before|original|orig|old|input|unedited)([_\-\s.]|$)|原图|原始|修改前|旧图",
                          str(stem or ""), re.I))


HOST_LIMIT_CODES = ("EXPORT_PDF_FAILED", "EXPORT_PNG_FAILED", "EXPORT_PNG_DPI", "EXPORT_FONT_NOT_EMBEDDED",
                    "CJK_FONT_MISSING", "PNG_TEXT_MISSING", "PNG_IMAGES_OMITTED", "PDF_IMAGES_OMITTED")


def host_limited(hard: List[Dict[str, Any]]) -> bool:
    """True when every hard failure comes from the machine (no renderer / font / decoder), so a new spec cannot
    fix it. A missing deliverable counts only when an exporter failure explains it."""
    codes = [str(h.get("code")) for h in hard or []]
    if not codes:
        return False
    exp = any(c in ("EXPORT_PDF_FAILED", "EXPORT_PNG_FAILED") for c in codes)
    return all(c in HOST_LIMIT_CODES or (c == "DELIVERABLE_MISSING" and exp) for c in codes)
