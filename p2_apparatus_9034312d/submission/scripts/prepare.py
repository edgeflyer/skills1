#!/usr/bin/env python3
"""Step 1: inventory /input, normalise the output_contract, extract source spans
(paper text -> p<page>-s<idx>, task -> task:<line>), profile tables (S1!B4:B9 refs)
and supplied SVGs, probe fonts/exporters, and write an honest 'incomplete' result.json
skeleton before anything slow runs.

Usage: python3 prepare.py   (dirs overridable via ROUTE_INPUT_DIR / ROUTE_WORK_DIR / ROUTE_OUTPUT_DIR)
"""
from __future__ import annotations

import json
import platform
import re
import sys
import time
from pathlib import Path
from typing import Any, Dict, List, Tuple

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.dont_write_bytecode = True
import common as C  # noqa: E402
import diagram_svg as D  # noqa: E402
import svg_io as S  # noqa: E402

SKILL_VERSION = "1.0.0"


def profile_svg(path: Path) -> Dict[str, Any]:
    info: Dict[str, Any] = {"kind": "svg"}
    try:
        raw = path.read_text(encoding="utf-8", errors="ignore")
        info["bytes"] = len(raw)
        info["text_elements"] = raw.count("<text")
        info["has_ids"] = bool(re.search(r'\bid="', raw))
        info["has_tspans"] = "<tspan" in raw
        info["has_inline_style"] = 'style="' in raw
        info["has_data_src"] = "data-src=" in raw
        info["matplotlib"] = "matplotlib" in raw[:3000].lower()
        parsed = S.parse_any_svg(path)
        info["texts"] = [t["text"] for t in parsed["texts"] if t["text"]][:40]
        info["text_items"] = [{k: v for k, v in t.items() if v not in (None, 0, "") or k == "index"}
                              for t in parsed["texts"]][:60]
        info["connectors"] = parsed["connectors"][:40]
        info["filled_arrowheads"] = parsed["filled_arrowheads"]
        info["own_generator"] = 'data-generator="source-bound-apparatus-route"' in raw[:1500]
        cols: Dict[str, int] = {}
        for c in re.findall(r"(?:fill|stroke)\s*[:=]\s*\"?(#[0-9a-fA-F]{3,6})\b", raw):
            cols[c.lower()] = cols.get(c.lower(), 0) + 1
        info["colors"] = dict(sorted(cols.items(), key=lambda kv: -kv[1])[:8])
        info["elements"] = len(raw)
    except Exception as e:
        info["error"] = f"{type(e).__name__}: {e}"
    return info


_KEY = re.compile(r"pump|valve|reactor|reservoir|tank|vessel|column|mixer|heater|cool|condens|filter|separat|detector|sensor|"
                  r"analy[sz]er|spectro|electrode|cell|chamber|furnace|lamp|led|laser|light|power|supply|controller|computer|pc\b|"
                  r"inlet|outlet|connect|flow|feed|stream|recycl|return|waste|vent|exhaust|drain|collect|tube|tubing|coil|line|"
                  r"cylinder|gas|pressure|temperature|°c|rpm|ml/min|l/min|\bnm\b|\bkv\b|\bw\b|step|stage|then|after|until|repeat|"
                  r"wash|incubat|centrifug|stir|dry|calcin|anneal|measure|phase|aim|objective|task|work ?package|milestone|deliver|"
                  r"泵|阀|反应器|釜|罐|柱|混合|加热|冷却|冷凝|过滤|分离|检测|传感|分析|电极|电源|控制|计算机|进口|出口|入口|连接|流|"
                  r"回流|循环|废|排|收集|管|气|压力|温度|步骤|阶段|随后|然后|直至|重复|洗涤|离心|搅拌|干燥|煅烧|测定|目标|任务|"
                  r"研究内容|技术路线|里程碑|成果|产出|"
                  r"cultur|seed|transfect|transduc|infect|harvest|lys[ie]|extract|purif|digest|stain|fix(?:ed|ation)|permeabil|"
                  r"sort|cytometr|facs|sequenc|pcr|rna|dna|librar|amplif|hybridi|blot|elisa|microscop|imag|inject|mice|mouse|"
                  r"\brats?\b|treat|administ|dissect|sampl|isolat|enrich|resuspend|plate|well|buffer|kit|"
                  r"培养|转染|感染|收获|裂解|提取|纯化|消化|染色|固定|分选|测序|扩增|建库|注射|小鼠|大鼠|处理|取样|富集|孵育|重悬", re.I)
_HEADING = re.compile(r"^\s*(?:(\d+(?:\.\d+){0,3})\.?\s+[A-Z\u4e00-\u9fff]|(?:materials? and methods|methods?|experimental(?: section| procedures?)?|"
                      r"results?|discussion|conclusions?|references|acknowledg\w*|bibliography|supplementary|"
                      r"材料与方法|实验方法|实验部分|方法|结果|讨论|结论|参考文献|致谢)\b)", re.I)


def _sections(spans: List[Dict[str, Any]]) -> List[Tuple[str, str]]:
    """(section number, section kind) for every span, carried forward from the last heading.
    Subsection numbers (2.3 ...) count even when merged with the first sentence; a bare top-level
    number counts only on a short line without a final period (so '1. Author A, ...' is not a heading);
    once References starts, the rest stays references."""
    num, kind, out = "", "", []
    for s in spans:
        t = str(s.get("text") or "").strip()
        tl = t.lower()
        if kind != "references":
            m_sub = re.match(r"^(\d+(?:\.\d+){1,3})\.?\s+[A-Z\u4e00-\u9fff]", t)
            m_top = re.match(r"^(\d+)\.?\s+[A-Z\u4e00-\u9fff]", t) if len(t) < 90 and not t.endswith(".") else None
            m_named = _HEADING.match(t) if len(t) < 90 and not t.endswith(".") else None
            if m_sub or m_top or m_named:
                if m_sub or m_top:
                    num = (m_sub or m_top).group(1)
                head = tl[:60]
                if re.search(r"method|experimental|材料与方法|实验|方法", head):
                    kind = "methods"
                elif re.search(r"^(?:\d+\.?\s+)?(?:references|bibliograph|参考文献|acknowledg|致谢)", head):
                    kind = "references"
                elif re.search(r"result|discussion|conclusion|结果|讨论|结论", head):
                    kind = "results"
                elif m_top and not m_sub:
                    kind = ""    # a new top-level numbered section of unknown type
        out.append((num, kind))
    return out


def pick_spans(catalog: List[Dict[str, Any]], context: str, cap: int = 70) -> List[Dict[str, Any]]:
    """Choose the spans worth printing: apparatus/process/roadmap vocabulary, numbers with
    units, words shared with the task; always the first few; returned in document order."""
    spans = [s for s in catalog if not str(s.get("span_id", "")).startswith(("task:", "workorder:"))]
    if len(spans) <= cap:
        return spans
    ctx_words = {w.lower() for w in re.findall(r"[A-Za-z]{5,}", context or "")} | set(re.findall(r"[\u4e00-\u9fff]{2}", context or ""))
    want_sec = set(re.findall(r"(?:section|sect\.|§|第)\s*(\d+(?:\.\d+){0,3})", context or "", re.I))
    want_fig = set(re.findall(r"(?:fig(?:ure)?\.?\s*|图\s*)0*(\d+)", context or "", re.I))
    secs = _sections(spans)
    scored = []
    for i, s in enumerate(spans):
        t = str(s.get("text") or "")
        tl = t.lower()
        num, kind = secs[i]
        sc = 2.0 * len(_KEY.findall(t)) + 1.5 * len(re.findall(r"\d+(?:\.\d+)?\s?(?:°C|K|nm|mm|cm|mL|L|min|h|s|W|V|kV|mA|bar|psi|MPa|rpm|M|mM|%)\b", t))
        sc += 1.0 * sum(1 for w in set(re.findall(r"[a-z]{5,}", tl)) if w in ctx_words)
        sc += 1.0 * sum(1 for w in set(re.findall(r"[\u4e00-\u9fff]{2}", t)) if w in ctx_words)
        if re.search(r"\bet al\.|\[\d+(?:[,–-]\d+)*\]|doi|copyright|received|accepted|journal", tl):
            sc -= 3
        if want_sec and any(num == w or num.startswith(w + ".") for w in want_sec):
            sc += 8          # the section the task points at
        if kind == "methods":
            sc += 3
        elif kind == "references":
            sc -= 20
        if want_fig and any(re.search(r"(?:fig(?:ure)?\.?\s*|图\s*)0*" + f + r"(?!\d)", tl) for f in want_fig):
            sc += 6          # caption / text describing the requested figure
        if i < 3:
            sc += 50
        scored.append((sc, i))
    keep = sorted(i for _, i in sorted(scored, key=lambda x: (-x[0], x[1]))[:cap])
    return [spans[i] for i in keep]


def _looks_tabular(p: Path) -> bool:
    try:
        head = p.read_text(encoding="utf-8", errors="ignore")[:2000].splitlines()[:5]
    except Exception:
        return False
    return len(head) >= 2 and all(l.count(",") >= 1 or l.count("\t") >= 1 for l in head)


def main() -> None:
    t_start = time.time()
    PP = C.paths()
    st = C.load_state()
    st.setdefault("t0", t_start)
    st["prepare_runs"] = st.get("prepare_runs", 0) + 1
    C.save_state(st)

    case_path, task_path = C.find_case_and_task()
    case: Dict[str, Any] = {}
    case_err = None
    if case_path:
        try:
            case = json.loads(case_path.read_text(encoding="utf-8-sig"))
        except Exception as e:
            case_err = f"{type(e).__name__}: {e}"
    task_text = task_path.read_text(encoding="utf-8", errors="ignore") if task_path else ""
    case_id = str(case.get("case_id") or case.get("id") or C.find_key(case, ("case_id",)) or "unknown_case")
    contract = C.normalize_contract(case)

    st = C.load_state()
    st.update({"case_id": case_id, "contract": contract})
    C.save_state(st)
    import finish  # noqa: E402

    finish.write_result(final=False, note="skeleton written by prepare.py before reading the materials")

    # ---------------------------------------------------------------- inventory
    files: List[Path] = []
    if PP["input"].is_dir():
        for f in sorted(PP["input"].rglob("*")):
            if f.is_file() and not any(part.startswith(".") for part in f.relative_to(PP["input"]).parts):
                files.append(f)
    inv = []
    for f in files[:400]:
        inv.append({"path": str(f), "kind": C.sniff(f), "bytes": f.stat().st_size, "sha256": C.sha256_file(f)})

    # ---------------------------------------------------------------- workorder & task lines
    workorder: Dict[str, Any] = {}
    wo_path = None
    for i in inv:
        if Path(i["path"]).name in ("figure-workorder.json", "workorder.json") or "figure-workorder" in i["path"]:
            wo = C.read_json(Path(i["path"]))
            if isinstance(wo, dict):
                workorder = wo
                wo_path = i["path"]
            break
    task_lines = []
    for li, line in enumerate((task_text or "").splitlines(), start=1):
        if line.strip():
            task_lines.append({"span_id": f"task:{li}", "line": li, "text": line.strip()[:400]})
    # every leaf of the work order is citable as workorder:<n> (labels or values it fixes may not be in the paper)
    wo_lines: List[Dict[str, Any]] = []

    def _flat(v: Any, pre: str) -> Any:
        if isinstance(v, dict):
            for k, x in v.items():
                yield from _flat(x, f"{pre}.{k}" if pre else str(k))
        elif isinstance(v, list):
            for k, x in enumerate(v):
                yield from _flat(x, f"{pre}[{k}]")
        elif v is not None and str(v).strip():
            yield pre, v
    if workorder:
        for li, (k, v) in enumerate(_flat(workorder, ""), start=1):
            wo_lines.append({"span_id": f"workorder:{li}", "line": li, "text": f"{k}: {v}"[:400],
                             "file": C.rel_input(Path(wo_path)) if wo_path else "figure-workorder.json"})
            if li >= 400:
                break
    task_lines += wo_lines

    # ---------------------------------------------------------------- PDFs -> spans
    pdfs: List[Dict[str, Any]] = []
    span_catalog: List[Dict[str, Any]] = list(task_lines)
    for i in inv:
        if i["kind"] != "pdf":
            continue
        p = Path(i["path"])
        pages, how = C.pdf_pages_text(p)
        d: Dict[str, Any] = {"path": i["path"], "rel": C.rel_input(p), "pages": len(pages), "text_tool": how}
        tag = re.sub(r"[^0-9A-Za-z]+", "_", C.rel_input(p).rsplit(".", 1)[0]).strip("_")[:50] + "_" + i["sha256"][:8]
        if how == "encrypted":
            d["error"] = "PDF_ENCRYPTED"
        elif not pages or not any(x.strip() for x in pages):
            d["warning"] = ("no text could be extracted (scanned images or an unsupported font encoding) - nothing in "
                            "this PDF can be cited by span id; cite task lines or list the gap in uncertainty[] (type missing)")
        elif sum(len(x.strip()) for x in pages) < 50 * max(1, len(pages)):
            d["warning"] = "little extractable text (scanned?) - spans may be incomplete"
        elif pages:
            empty = [k for k, x in enumerate(pages, start=1) if len(x.strip()) < 20]
            if empty and len(pages) > 1:
                d["warning"] = (f"pages {empty[:12]} have no extractable text (scanned images?) - nothing on them can be cited; "
                                "list what you cannot read in uncertainty[] with type missing")
        tdir = PP["work"] / "pdf_text"
        tdir.mkdir(parents=True, exist_ok=True)
        d["text_files"] = f"pdf_text/{tag}_p*.txt"
        for k, ptxt in enumerate(pages, start=1):
            (tdir / f"{tag}_p{k:03d}.txt").write_text(ptxt, encoding="utf-8")
        if pages:
            spans = C.build_spans(pages)
            sdir = PP["work"] / "spans"
            sdir.mkdir(parents=True, exist_ok=True)
            for s in spans:
                s["file"] = C.rel_input(p)
                s["tag"] = tag
                s["span_id"] = f"{tag}:{s['span_id']}"  # fully qualified, citation-ready id
            C.write_jsonl(sdir / f"{tag}.jsonl", spans)
            d["spans_file"] = f"spans/{tag}.jsonl"
            d["first_spans"] = [{"id": s["span_id"], "text": s["text"][:120]} for s in spans[:6]]
            span_catalog.extend(spans)
        pdfs.append(d)

    # text/markdown sources -> spans
    for i in inv:
        if i["kind"] in ("text", "md") and Path(i["path"]).name.lower() not in ("task.md", "case.json"):
            try:
                raw = Path(i["path"]).read_text(encoding="utf-8", errors="ignore")
                tag = re.sub(r"[^0-9A-Za-z]+", "_", C.rel_input(Path(i["path"])).rsplit(".", 1)[0]).strip("_")[:50]
                spans = C.build_spans(raw.splitlines())
                for s in spans:
                    s["span_id"] = f"{tag}:{s['span_id']}"
                    s["file"] = C.rel_input(Path(i["path"]))
                sdir = PP["work"] / "spans"
                sdir.mkdir(parents=True, exist_ok=True)
                C.write_jsonl(sdir / f"{tag}_text.jsonl", spans)
                span_catalog.extend(spans)
            except Exception:
                pass
    C.write_jsonl(PP["work"] / "spans" / "catalog.jsonl", span_catalog)

    # ---------------------------------------------------------------- tables
    table_files = [Path(i["path"]) for i in inv if i["kind"] in ("csv", "tsv", "xlsx")
                   or (i["kind"] == "json" and Path(i["path"]).name != "case.json" and "workorder" not in i["path"])
                   or (i["kind"] == "text" and Path(i["path"]).suffix.lower() in (".txt", ".dat") and _looks_tabular(Path(i["path"])))]
    tables = C.load_tables(table_files, PP["work"])

    # ---------------------------------------------------------------- existing SVGs
    figures = [{"path": i["path"], **profile_svg(Path(i["path"]))} for i in inv if i["kind"] == "svg"]

    # ---------------------------------------------------------------- fonts & exporters
    fonts = C.probe_fonts()
    exporters = S.probe_exporters()
    env = {"python": platform.python_version(), "platform": platform.platform(), "exporters": exporters, "fonts": fonts}

    instr = []
    for k, s in C.iter_strings(case):
        if len(s) >= 12 and not s.startswith("/") and not re.fullmatch(r"[\w./-]+\.\w{2,4}", s):
            instr.append({"field": k, "text": s[:1200]})
    case_wo_contract = {k: v for k, v in case.items() if k not in ("output_contract", "outputContract", "contract")} if isinstance(case, dict) else case
    edit_words = re.search(r"\bedit(?!able)|\bmodif|\brevis|restyle|\bchange (the|to|from)|\bconvert|\breplace|\brecolou?r|\brelabel|"
                           r"\breverse|修改|编辑(?!的|版)|改为|调整|替换|改成|换成|反转|重新着色",
                           json.dumps(case_wo_contract, ensure_ascii=False) + " " + task_text[:4000], re.I)

    brief = {
        "skill_version": SKILL_VERSION, "case_id": case_id, "case_path": str(case_path) if case_path else None,
        "case_error": case_err, "task_path": str(task_path) if task_path else None,
        "case": case if len(json.dumps(case, ensure_ascii=False)) < 12000 else {"_truncated": True, "keys": list(case)[:50]},
        "instructions": instr[:30], "task_text": task_text[:20000], "edit_requested": bool(edit_words),
        "workorder": workorder, "workorder_path": wo_path,
        "contract": {k: v for k, v in contract.items() if k != "raw"},
        "inventory": inv, "pdfs": pdfs, "tables": tables, "existing_svgs": figures,
        "fonts": fonts, "environment": env, "span_catalog": str(PP["work"] / "spans" / "catalog.jsonl"),
    }
    C.write_json(PP["work"] / "brief.json", brief)
    st = C.load_state()
    st.update({"case_id": case_id, "contract": contract, "brief": str(PP["work"] / "brief.json")})
    C.save_state(st)
    finish.write_result(final=False, note="skeleton written by prepare.py; materials inventoried")

    # ---------------------------------------------------------------- compact stdout report
    out = [f"case_id: {case_id}   edit requested: {bool(edit_words)}",
           f"contract ({contract['form']}): fields={contract['fields']} status_values={contract['status_values']} files={contract['file_hints']}"]
    if case_err:
        out.append(f"!! case.json unreadable: {case_err}")
    for it in instr[:8]:
        out.append(f"instruction [{it['field']}]: {it['text'][:600]}")
    if task_text.strip():
        tt = re.sub(r"\n{3,}", "\n\n", task_text.strip())
        out.append("task.md" + (" (first 3000 chars; full text in /input/task.md)" if len(tt) > 3000 else "") + ":\n" + tt[:3000])
    if wo_lines:
        wl, used = [], 0
        for w in wo_lines:
            line = f"  {w['span_id']}  {w['text'][:200]}"
            if used + len(line) > 2800:
                wl.append(f"  ... {len(wo_lines) - len(wl)} more leaves: grep workorder: {PP['work'] / 'spans' / 'catalog.jsonl'}")
                break
            wl.append(line)
            used += len(line)
        out.append("figure-workorder.json (cite a leaf as workorder:<n>):\n" + "\n".join(wl))
    out.append("inputs: " + ", ".join(f"{C.rel_input(Path(i['path']))}({i['kind']})" for i in inv[:30]))
    for d in pdfs:
        out.append(f"pdf {Path(d['path']).name}: {d['pages']} pages ({d['text_tool']}) {d.get('error') or d.get('warning') or ''}")
    picked = pick_spans(span_catalog, task_text + " " + " ".join(i["text"] for i in instr) + " " + json.dumps(workorder, ensure_ascii=False))
    n_pdf = sum(1 for s_ in span_catalog if not str(s_.get("span_id", "")).startswith(("task:", "workorder:")))
    if picked:
        out.append(f"source spans (cite these ids; {len(picked)} most relevant of {n_pdf}, document order; "
                   f"all spans: grep -i <word> {PP['work'] / 'spans' / 'catalog.jsonl'}):")
        for s_ in picked:
            out.append(f"  {s_['span_id']}: {s_['text'][:230]}")
    for t in tables:
        if t.get("error"):
            out.append(f"table {t.get('id')} {Path(str(t['file'])).name}: ERROR {t['error']}")
            continue
        grid = t.get("cells", {})
        head: Dict[str, str] = {}
        for (name, v) in grid.items():
            m = re.match(r"([A-Z]+)(\d+)", name)
            if m and m.group(2) == "1" and v.get("raw") not in (None, ""):
                head[m.group(1)] = str(v["raw"])[:28]
        out.append(f"table {t['id']} = {t.get('rel') or Path(str(t.get('file'))).name}" + (f" [{t['sheet']}]" if t.get("sheet") else "")
                   + f" ({t['nrows']}x{t['ncols']}) headers: " + json.dumps(head, ensure_ascii=False)[:400])
        if t.get("header_note"):
            out.append(f"  {t['header_note']}")
    for f in figures:
        desc = {k: v for k, v in f.items() if k in ("text_elements", "has_ids", "has_tspans", "has_inline_style", "colors",
                                                    "filled_arrowheads", "own_generator", "error")}
        out.append(f"existing svg {C.rel_input(Path(f['path']))}: {json.dumps(desc, ensure_ascii=False)}")
        for t in (f.get("text_items") or [])[:40]:
            out.append("  text " + json.dumps({k: t.get(k) for k in ("text", "id", "index", "fill", "tspans") if t.get(k) not in (None, "")},
                                              ensure_ascii=False))
        for c in (f.get("connectors") or [])[:30]:
            out.append("  conn " + json.dumps({k: c.get(k) for k in ("tag", "id", "index", "stroke", "dash", "marker_end", "from", "to")
                                               if c.get(k) not in (None, "")}, ensure_ascii=False))
    out.append(f"fonts: sans={fonts.get('sans')} cjk={fonts.get('cjk_sans') or 'NONE'}")
    out.append("exporters: " + ", ".join(k for k, v in exporters.items() if v))
    print("\n".join(out))
    C.emit({"ok": True, "step": "prepare", "case_id": case_id, "pdfs": len(pdfs), "tables": len(tables),
            "svgs": len(figures), "brief": str(PP["work"] / "brief.json"), "result": str(PP["output"] / "result.json"),
            "next": "write /app/work/route_spec.json (format in SKILL.md), then run build.py", "elapsed": round(time.time() - t_start, 1)})


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as e:
        try:
            import finish

            finish.write_result(final=False, note=f"prepare.py crashed: {type(e).__name__}: {e}")
        except Exception:
            pass
        C.fail("PREPARE_CRASH", f"{type(e).__name__}: {e}", path="prepare.py", exit_code=3)
