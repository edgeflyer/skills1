#!/usr/bin/env python3
"""Step 1: inventory /input, normalise the output_contract, extract source spans
(paper text -> p<page>-s<idx>, task -> task:<line>), profile tables (S1!B4:B9 refs)
and supplied SVGs, probe fonts/exporters, and write an honest 'incomplete' result.json
skeleton before anything slow runs.

Usage: python3 prepare.py   (dirs overridable via PATHWAY_INPUT_DIR / PATHWAY_WORK_DIR / PATHWAY_OUTPUT_DIR)
"""
from __future__ import annotations

import json
import platform
import re
import sys
import time
from pathlib import Path
from typing import Any, Dict, List

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.dont_write_bytecode = True
import common as C  # noqa: E402
import pathway_svg as P  # noqa: E402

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
        parsed = P.parse_svg(path)
        info["texts"] = [t["text"] for t in parsed["texts"] if t["text"]][:40]
        cols: Dict[str, int] = {}
        for c in re.findall(r"(?:fill|stroke)\s*[:=]\s*\"?(#[0-9a-fA-F]{3,6})\b", raw):
            cols[c.lower()] = cols.get(c.lower(), 0) + 1
        info["colors"] = dict(sorted(cols.items(), key=lambda kv: -kv[1])[:8])
        info["elements"] = len(raw)
    except Exception as e:
        info["error"] = f"{type(e).__name__}: {e}"
    return info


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
        elif pages and sum(len(x.strip()) for x in pages) < 50 * max(1, len(pages)):
            d["warning"] = "little extractable text (scanned?) - spans may be incomplete"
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
            C.write_json(sdir / f"{tag}.jsonl", spans)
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
                C.write_json(sdir / f"{tag}_text.jsonl", spans)
                span_catalog.extend(spans)
            except Exception:
                pass
    C.write_json(PP["work"] / "spans" / "catalog.jsonl", span_catalog)

    # ---------------------------------------------------------------- tables
    table_files = [Path(i["path"]) for i in inv if i["kind"] in ("csv", "tsv", "xlsx")
                   or (i["kind"] == "json" and Path(i["path"]).name != "case.json" and "workorder" not in i["path"])
                   or (i["kind"] == "text" and Path(i["path"]).suffix.lower() in (".txt", ".dat") and _looks_tabular(Path(i["path"])))]
    tables = C.load_tables(table_files, PP["work"])

    # ---------------------------------------------------------------- existing SVGs
    figures = [{"path": i["path"], **profile_svg(Path(i["path"]))} for i in inv if i["kind"] == "svg"]

    # ---------------------------------------------------------------- fonts & exporters
    fonts = C.probe_fonts()
    exporters = P.probe_exporters()
    env = {"python": platform.python_version(), "platform": platform.platform(), "exporters": exporters, "fonts": fonts}

    instr = []
    for k, s in C.iter_strings(case):
        if len(s) >= 12 and not s.startswith("/") and not re.fullmatch(r"[\w./-]+\.\w{2,4}", s):
            instr.append({"field": k, "text": s[:1200]})
    case_wo_contract = {k: v for k, v in case.items() if k not in ("output_contract", "outputContract", "contract")} if isinstance(case, dict) else case
    edit_words = re.search(r"\bedit|modif|revis|restyle|\bchange (the|to|from)|convert|replace|修改|编辑|改为|调整|替换|改成|换成",
                           json.dumps(case_wo_contract, ensure_ascii=False), re.I)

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
    if workorder:
        out.append("figure-workorder.json: " + json.dumps(workorder, ensure_ascii=False)[:2500])
    out.append("inputs: " + ", ".join(f"{C.rel_input(Path(i['path']))}({i['kind']})" for i in inv[:30]))
    for d in pdfs:
        out.append(f"pdf {Path(d['path']).name}: {d['pages']} pages ({d['text_tool']}) {d.get('error') or d.get('warning') or ''}")
        for s in d.get("first_spans", [])[:6]:
            out.append(f"  span {s['id']}: {s['text']}")
        out.append(f"  full spans in /app/work/spans/{Path(d.get('spans_file', '')).name}")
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
        desc = {k: v for k, v in f.items() if k in ("kind", "text_elements", "has_ids", "has_data_src", "matplotlib", "texts", "colors")}
        out.append(f"existing svg {Path(f['path']).name}: {json.dumps(desc, ensure_ascii=False)[:700]}")
    out.append(f"fonts: sans={fonts.get('sans')} cjk={fonts.get('cjk_sans') or 'NONE'}")
    out.append("exporters: " + ", ".join(k for k, v in exporters.items() if v))
    print("\n".join(out))
    C.emit({"ok": True, "step": "prepare", "case_id": case_id, "pdfs": len(pdfs), "tables": len(tables),
            "svgs": len(figures), "brief": str(PP["work"] / "brief.json"), "result": str(PP["output"] / "result.json"),
            "next": "write /app/work/pathway_spec.json, then run build.py", "elapsed": round(time.time() - t_start, 1)})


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
