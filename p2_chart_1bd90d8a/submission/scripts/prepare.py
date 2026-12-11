#!/usr/bin/env python3
"""Step 1: inventory /input, normalise the output_contract, profile every table into
blocks with ready-to-use cell references, pull the target figure caption from the
paper, profile existing figures, and write an honest 'incomplete' result.json at once.

Usage: python3 prepare.py            (paths overridable by CHART_INPUT_DIR / CHART_WORK_DIR / CHART_OUTPUT_DIR)
"""
from __future__ import annotations

import json
import os
import platform
import re
import sys
import time
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.dont_write_bytecode = True
import common as C  # noqa: E402

SKILL_VERSION = "1.0.0"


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
    if head[:4] in (b"II*\x00", b"MM\x00*"):
        return "tiff"
    if head.startswith(b"PK"):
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
    if head[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        return "xls" if ext == ".xls" else "ole"
    txt = head.decode("utf-8", "ignore").lstrip().lower()
    if "<svg" in txt[:2000]:
        return "svg"
    if ext in (".csv", ".tsv"):
        return ext[1:]
    if ext == ".json":
        return "json"
    if ext == ".py" or "import matplotlib" in txt or "plt." in txt:
        return "py"
    if ext in (".md", ".txt"):
        return "text"
    if ext in (".r", ".R"):
        return "r"
    return ext[1:] or "unknown"


def profile_svg(path: Path) -> dict:
    import chartlib as L

    info = {"kind": "svg"}
    try:
        raw = path.read_text(encoding="utf-8", errors="ignore")
        info["matplotlib"] = "matplotlib" in raw[:3000].lower()
        info["text_elements"] = raw.count("<text")
        info["outlined_glyphs"] = bool(re.search(r'<path id="[A-Za-z]+[\w-]*-[0-9a-f]{1,4}"', raw)) and info["text_elements"] == 0
        sv = L.read_svg(path)
        info["ids"] = len(sv["groups"])
        info["text_labels"] = [t["text"] for t in sv["texts"]][:60]
        info["tick_axes"] = {k: [t["label"] for t in v][:12] for k, v in sv["ticks"].items()}
        info["has_data_src"] = "data-src=" in raw
        info["viewBox"] = sv["viewBox"]
        ticks = {t["label"] for v in sv["ticks"].values() for t in v}
        info["other_texts"] = [t for t in dict.fromkeys(x["text"] for x in sv["texts"]) if t not in ticks][:20]  # titles, axis labels, legend
        cols: dict = {}
        for c in re.findall(r"(?:fill|stroke)\s*[:=]\s*\"?(#[0-9a-fA-F]{6})", raw):
            cols[c.lower()] = cols.get(c.lower(), 0) + 1
        info["colors"] = dict(sorted(cols.items(), key=lambda kv: -kv[1])[:8])
    except Exception as e:
        info["error"] = f"{type(e).__name__}: {e}"
    return info


def profile_image(path: Path, kind: str) -> dict:
    info = {"kind": kind}
    try:
        from PIL import Image

        im = Image.open(path)
        info.update({"size_px": list(im.size), "mode": im.mode, "dpi": im.info.get("dpi")})
    except Exception:
        if kind == "png":
            import chartlib as L

            info.update(L.png_info(path))
    return info


def profile_py(path: Path) -> dict:
    t = path.read_text(encoding="utf-8", errors="ignore")
    return {"kind": "py", "lines": t.count("\n") + 1, "reads": sorted(set(re.findall(r"['\"]([^'\"]+\.(?:csv|xlsx|tsv|json|txt))['\"]", t)))[:10],
            "savefig": re.findall(r"savefig\(([^)]*)\)", t)[:5], "head": t[:1500]}


def profile_pptx(path: Path) -> dict:
    info = {"kind": "pptx"}
    try:
        z = zipfile.ZipFile(path)
        names = z.namelist()
        info["slides"] = len([n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n)])
        info["charts"] = [n for n in names if n.startswith("ppt/charts/chart")][:10]
        info["embedded_workbooks"] = [n for n in names if n.startswith("ppt/embeddings/") and n.endswith(".xlsx")][:10]
    except Exception as e:
        info["error"] = str(e)
    return info


def main() -> None:
    t_start = time.time()
    P = C.paths()
    P["work"].mkdir(parents=True, exist_ok=True)
    P["output"].mkdir(parents=True, exist_ok=True)
    st = C.load_state()
    st.setdefault("t0", t_start)
    st["prepare_runs"] = st.get("prepare_runs", 0) + 1
    C.save_state(st)

    case_path, task_path = C.find_case_and_task()
    case = {}
    case_err = None
    if case_path:
        try:
            case = json.loads(case_path.read_text(encoding="utf-8-sig"))
        except Exception as e:
            case_err = f"{type(e).__name__}: {e}"
    task_text = task_path.read_text(encoding="utf-8", errors="ignore") if task_path else ""
    case_id = str(case.get("case_id") or case.get("id") or C.find_key(case, ("case_id",)) or "unknown_case")
    contract = C.normalize_contract(case)
    # honest skeleton first, before any slow step: a timeout later still leaves a gradable result.json
    st = C.load_state()
    st.update({"case_id": case_id, "contract": contract})
    C.save_state(st)
    import finish

    finish.write_result(final=False, note="skeleton written by prepare.py before reading the materials")

    # ---------------------------------------------------------------- inventory
    files = []
    if P["input"].is_dir():
        for f in sorted(P["input"].rglob("*")):
            if f.is_file() and not any(part.startswith(".") for part in f.relative_to(P["input"]).parts):
                files.append(f)
    inv = []
    for f in files[:400]:
        kind = sniff(f)
        inv.append({"path": str(f), "kind": kind, "bytes": f.stat().st_size, "sha256": C.sha256_file(f)})
    table_files = [Path(i["path"]) for i in inv if i["kind"] in ("csv", "tsv", "xlsx", "xls") or
                   (i["kind"] == "json" and Path(i["path"]).name != "case.json") or
                   (i["kind"] == "text" and Path(i["path"]).suffix.lower() == ".txt" and _looks_tabular(Path(i["path"])))]
    sheets = C.load_tables(table_files, P["work"])
    tables = []
    for sh in sheets:
        if sh.get("error"):
            tables.append({"id": sh["id"], "file": str(sh["file"]), "rel": sh.get("rel"), "error": sh["error"]})
            continue
        blocks = C.detect_blocks(sh)
        t = {"id": sh["id"], "file": str(sh["file"]), "rel": sh.get("rel"), "sha256": sh.get("sha256"), "sheet": sh.get("sheet"),
             "rows": sh["nrows"], "cols": sh["ncols"], "blocks": blocks}
        if sh.get("hidden"):
            t["hidden_sheet"] = True
        if sh.get("hidden_rows"):
            t["hidden_rows"] = sh["hidden_rows"][:50]
        if sh.get("merged"):
            t["merged_cells"] = sh["merged"][:30]
        n_text_nums = sum(1 for c in sh["cells"].values() if c.get("stored_as_text"))
        if n_text_nums:
            t["numbers_stored_as_text"] = n_text_nums
        n_dates = [f"{C.idx_to_col(c)}{r}" for (r, c), v in sh["cells"].items() if v["kind"] == "date"]
        if n_dates:
            t["date_formatted_cells"] = n_dates[:20]
        tables.append(t)

    # ---------------------------------------------------------------- PDFs and captions
    case_strings = [s for _, s in C.iter_strings(case)]
    fig_no = C.target_figure_number(case_strings + [task_text[-3000:]])
    fig_kind = C.target_figure_kind(case_strings + [task_text[-3000:]])
    pdfs = []
    corpus_text = [json.dumps(case, ensure_ascii=False), task_text[-6000:]]
    for i in inv:
        if i["kind"] != "pdf":
            continue
        pages, how = C.pdf_pages_text(Path(i["path"]))
        d = {"path": i["path"], "pages": len(pages), "text_tool": how}
        if how == "encrypted":
            d["error"] = "PDF_ENCRYPTED"
        elif pages and sum(len(p.strip()) for p in pages) < 50 * max(1, len(pages)):
            d["warning"] = "little extractable text (scanned?) - captions may be missing; OCR tool may be needed"
        tdir = P["work"] / "pdf_text"
        tdir.mkdir(parents=True, exist_ok=True)
        rel = C.rel_input(Path(i["path"]))
        tag = re.sub(r"[^0-9A-Za-z]+", "_", rel.rsplit(".", 1)[0]).strip("_")[:60] + "_" + i["sha256"][:8]
        d["rel"], d["text_files"] = rel, f"pdf_text/{tag}_p*.txt"
        for k, ptxt in enumerate(pages, start=1):
            (tdir / f"{tag}_p{k:03d}.txt").write_text(ptxt, encoding="utf-8")
        caps = C.find_captions(pages, fig_no, kind=fig_kind)
        d["target_figure"] = fig_no
        d["captions"] = caps
        if caps:
            d["caption_page_png"] = _render_page(Path(i["path"]), caps[0]["page"], P["work"] / "evidence", tag)
        for c in caps[:1]:
            facts = C.caption_facts(c["text"])
            d["caption_error_types"] = facts["error_types"]
            d["caption_n_values"] = facts["n_values"]
            # per-panel facts: 'a, ... mean ± s.e.m., n = 6. b, ... s.d., n = 5' must not be merged
            d["caption_panels"] = {k: C.caption_facts(v) | {"text": v[:400]} for k, v in C.caption_panels(c["text"]).items()}
        pdfs.append(d)
        corpus_text.extend(pages)

    # ---------------------------------------------------------------- existing figures / editable sources
    figures = []
    for i in inv:
        p = Path(i["path"])
        if i["kind"] == "svg":
            figures.append({"path": i["path"], **profile_svg(p)})
        elif i["kind"] in ("png", "jpg", "tiff"):
            figures.append({"path": i["path"], **profile_image(p, i["kind"])})
        elif i["kind"] == "py":
            figures.append({"path": i["path"], **profile_py(p)})
        elif i["kind"] == "pptx":
            figures.append({"path": i["path"], **profile_pptx(p)})
    for sh in sheets:
        for (r, c), v in sh.get("cells", {}).items():
            if v.get("kind") in ("text", "date") and v.get("raw"):
                corpus_text.append(v["raw"])
    corpus = sorted(set(C.tokens("\n".join(corpus_text))))
    C.write_json(P["work"] / "corpus.json", corpus)

    instr = []
    for k, s in C.iter_strings(case):
        if len(s) >= 12 and not s.startswith("/") and not re.fullmatch(r"[\w./-]+\.\w{2,4}", s):
            instr.append({"field": k, "text": s[:1500]})
    case_wo_contract = {k: v for k, v in case.items() if k not in ("output_contract", "outputContract", "contract")} if isinstance(case, dict) else case
    edit_words = re.search(r"\bedit|modif|revis|restyle|\bchange (the|to|from)|convert|replace|修改|编辑|改为|调整|替换|改成|换成",
                           json.dumps(case_wo_contract, ensure_ascii=False), re.I)
    fonts = C.probe_fonts()
    import chartlib as L

    styles = {k: v.get("label", "") for k, v in L.load_styles().items() if not k.startswith("_")}
    env = {"python": platform.python_version(), "platform": platform.platform()}
    for mod in ("matplotlib", "numpy", "pymupdf", "PIL", "lxml", "openpyxl", "pandas"):
        try:
            m = C.mupdf() if mod == "pymupdf" else __import__(mod)
            env[mod] = getattr(m, "__version__", None) or getattr(m, "VersionBind", "present")
        except Exception:
            env[mod] = None
    env["python"] = f"{platform.python_version()} ({sys.executable})"
    dep = C.plotting_ready()
    if dep:
        env["plotting_missing"] = dep
        env["python_with_matplotlib"] = C.python_with_matplotlib()
    for tool in ("soffice", "pdftoppm", "pdffonts", "pdftotext", "fc-list", "tesseract"):
        env[tool] = bool(C.which(tool))

    brief = {
        "skill_version": SKILL_VERSION, "case_id": case_id, "case_path": str(case_path) if case_path else None,
        "case_error": case_err, "task_path": str(task_path) if task_path else None,
        "case": case if len(json.dumps(case, ensure_ascii=False)) < 12000 else {"_truncated": True, "keys": list(case)[:50]},
        "instructions": instr[:30], "task_text": task_text[:20000], "edit_requested": bool(edit_words), "target_figure": fig_no,
        "contract": {k: v for k, v in contract.items() if k != "raw"}, "inventory": inv, "tables": tables, "pdfs": pdfs,
        "existing_figures": figures, "fonts": fonts, "styles": styles, "environment": env,
    }
    C.write_json(P["work"] / "brief.json", brief)
    st = C.load_state()
    st.update({"case_id": case_id, "contract": contract, "brief": str(P["work"] / "brief.json")})
    C.save_state(st)

    # ---------------------------------------------------------------- skeleton result, now with the material status
    finish.write_result(final=False, note="skeleton written by prepare.py before any figure was built")

    # ---------------------------------------------------------------- compact report for the model
    out = [f"case_id: {case_id}   target figure: {fig_no}   edit requested: {bool(edit_words)}",
           f"contract ({contract['form']}): fields={contract['fields']} status_values={contract['status_values']} files={contract['file_hints']}"]
    if case_err:
        out.append(f"!! case.json unreadable: {case_err}")
    for it in instr[:8]:
        out.append(f"instruction [{it['field']}]: {it['text'][:600]}")
    if task_text.strip():
        tt = re.sub(r"\n{3,}", "\n\n", task_text.strip())
        out.append("task.md" + (" (first 3000 chars; full text in /input/task.md)" if len(tt) > 3000 else "") + ":\n" + tt[:3000])
    out.append("inputs: " + ", ".join(f"{C.rel_input(Path(i['path']))}({i['kind']})" for i in inv[:30]))
    nlines = 0
    for t in tables:
        if t.get("error"):
            out.append(f"table {t['id']} {t['file']}: ERROR {t['error']}")
            continue
        out.append(f"table {t['id']} = {t.get('rel') or Path(t['file']).name}" + (f" [{t['sheet']}]" if t.get("sheet") else "") + f" ({t['rows']}x{t['cols']})"
                   + (f" hidden_rows={t['hidden_rows'][:5]}" if t.get("hidden_rows") else "") + (f" date_cells={t['date_formatted_cells'][:5]}" if t.get("date_formatted_cells") else ""))
        for b in t["blocks"]:
            if nlines > 90:
                break
            out.append(f"  block {b['range']} title={b['title'][:2]} header_rows={b['header_rows']}" + (f" label_col={b['label_col']}" if b.get("label_col") else ""))
            nlines += 1
            for col in b["columns"]:
                if nlines > 90:
                    break
                bits = [f"    {col['col']} '{col['header'][:50]}' -> {col.get('ref', '(no data rows)')}"]
                if "n_num" in col:
                    bits.append(f"n={col['n_num']} mean={col['mean']:.4g} min={col['min']:.4g} max={col['max']:.4g}")
                if col.get("unit"):
                    bits.append(f"unit={col['unit']}")
                if col.get("n_missing"):
                    bits.append(f"missing={col['n_missing']}")
                if col.get("distinct_text"):
                    bits.append(f"text={col['distinct_text'][:8]}")
                out.append(" ".join(bits))
                nlines += 1
            units = {}
            for col in b["columns"]:
                if col.get("unit") and "n_num" in col:
                    units.setdefault(C.normalize_unit(col["unit"]), []).append(col["col"])
            mixed = [(u, v) for u, v in units.items() for u2 in units if u2 != u and C.unit_factor(u, u2) is not None]
            if mixed:
                out.append("    ! same quantity, different units in this block: " + "; ".join(f"{u}={','.join(v)}" for u, v in dict(mixed).items())
                           + " (check magnitudes: header typo or real unit? convert per series with 'convert')")
    if nlines > 90:
        out.append("  ... more blocks/columns in /app/work/brief.json (tables[].blocks[])")
    for d in pdfs:
        out.append(f"pdf {Path(d['path']).name}: {d['pages']} pages ({d['text_tool']})" + (f" {d.get('error') or d.get('warning') or ''}"))
        for c in d.get("captions", [])[:1]:
            out.append(f"  caption p{c['page']}: {c['text'][:900]}")
        if d.get("caption_error_types") is not None:
            out.append(f"  caption error-bar words: {d['caption_error_types']}  n values: {d.get('caption_n_values')}")
        if len(d.get("caption_panels") or {}) > 1:
            out.append("  per panel: " + "; ".join(f"{k}: {v['error_types']} n={v['n_values']}" for k, v in d["caption_panels"].items()))
    for f in figures:
        desc = {k: v for k, v in f.items() if k in ("kind", "matplotlib", "text_elements", "has_data_src", "size_px", "dpi", "slides", "charts", "reads", "tick_axes", "other_texts", "colors")}
        out.append(f"existing figure {Path(f['path']).name}: {json.dumps(desc, ensure_ascii=False)[:700]}")
    out.append(f"fonts: latin={fonts.get('sans')} serif={fonts.get('serif')} cjk={fonts.get('cjk_sans')}")
    if env.get("plotting_missing"):
        alt = env.get("python_with_matplotlib")
        out.append(f"!! {sys.executable} cannot import matplotlib/numpy; " + (f"run build.py with {alt}" if alt else "install: python3 -m pip install --user matplotlib numpy"))
    out.append("styles: " + ", ".join(styles))
    print("\n".join(out))
    C.emit({"ok": True, "step": "prepare", "case_id": case_id, "tables": len(tables), "pdfs": len(pdfs), "figures": len(figures),
            "brief": str(P["work"] / "brief.json"), "result": str(P["output"] / "result.json"),
            "next": "write /app/work/chart_spec.json, then run build.py", "elapsed": round(time.time() - t_start, 1)})


def _looks_tabular(p: Path) -> bool:
    try:
        head = p.read_text(encoding="utf-8", errors="ignore")[:2000].splitlines()[:5]
    except Exception:
        return False
    return len(head) >= 2 and all(l.count(",") >= 1 or l.count("\t") >= 1 for l in head)


def _render_page(pdf: Path, page: int, outdir: Path, tag: str = ""):
    try:
        fitz = C.mupdf()

        outdir.mkdir(parents=True, exist_ok=True)
        doc = fitz.open(str(pdf))
        pix = doc[page - 1].get_pixmap(dpi=110, alpha=False)
        out = outdir / f"{tag or pdf.stem}_p{page:03d}.png"
        pix.save(str(out))
        return str(out)
    except Exception:
        return None


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as e:  # last-resort: still leave a skeleton
        try:
            import finish

            finish.write_result(final=False, note=f"prepare.py crashed: {type(e).__name__}: {e}")
        except Exception:
            pass
        C.fail("PREPARE_CRASH", f"{type(e).__name__}: {e}", path="prepare.py", exit_code=3)
