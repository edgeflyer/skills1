#!/usr/bin/env python3
"""Command 3: finish.py

Renders PPTX -> PDF -> 150 dpi PNG previews (unless --no-render), executes
all 7 verification checks into verification.json, computes honest status and
repair_targets, and writes result.json (<= 20 KB, with audit.json fallback if
contract forbids extra fields). Safe to run with --final at any stage.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

sys.path.insert(0, str(Path(__file__).resolve().parent))
import pptx_lib as lib


# ---------------------------------------------------------------------------
# Rendering: LibreOffice PDF + pdftoppm 150 dpi PNG
# ---------------------------------------------------------------------------


def render_deck(
    pptx_path: Path,
    pdf_path: Path,
    previews_dir: Path,
    work_dir: Path,
    env_info: Dict[str, Any],
    is_final: bool = False,
) -> Tuple[bool, List[str], List[str], Optional[str]]:
    """Render PPTX to PDF (120s timeout) and 150 dpi PNGs (60s timeout).

    Returns (ok, preview_rel_paths, warnings, error_code_if_fatal).
    """
    soffice_bin = (env_info.get("binaries") or {}).get("soffice") or shutil.which("soffice") or shutil.which("libreoffice")
    pdftoppm_bin = (env_info.get("binaries") or {}).get("pdftoppm") or shutil.which("pdftoppm")
    warnings: List[str] = []

    if not soffice_bin or not pdftoppm_bin:
        # Degrade gracefully to no-render incomplete (do NOT crash with ENV_MISSING!)
        return False, [], ["Renderer unavailable (soffice or pdftoppm missing); skipping PDF/PNG render and marking result incomplete."], None

    lo_profile = (work_dir / "lo_profile").resolve()
    lo_profile.mkdir(parents=True, exist_ok=True)
    user_inst = f"file://{lo_profile}"

    # Render into work_dir/render_tmp first, then atomically replace target PDF
    render_tmp = work_dir / "render_tmp"
    if render_tmp.exists():
        shutil.rmtree(render_tmp, ignore_errors=True)
    render_tmp.mkdir(parents=True, exist_ok=True)

    lo_timeout = 120
    ppm_timeout = 60

    cmd_lo = [
        soffice_bin,
        "--headless",
        "--invisible",
        "--norestore",
        f"-env:UserInstallation={user_inst}",
        "--convert-to",
        "pdf",
        "--outdir",
        str(render_tmp),
        str(pptx_path),
    ]
    try:
        proc = subprocess.run(cmd_lo, capture_output=True, text=True, timeout=lo_timeout, check=False)
    except subprocess.TimeoutExpired:
        if not is_final:
            return False, [], [f"LibreOffice PDF export timed out after {lo_timeout}s"], "RENDER_TIMEOUT"
        return False, [], [f"LibreOffice PDF export timed out after {lo_timeout}s during --final"], None

    produced_pdf = render_tmp / (pptx_path.stem + ".pdf")
    if proc.returncode != 0 or not produced_pdf.exists():
        err_msg = (proc.stderr or proc.stdout or "unknown error").strip()[:240]
        return False, [], [f"LibreOffice PDF conversion failed: {err_msg}"], None

    lib.atomic_write_bytes(pdf_path, produced_pdf.read_bytes())

    # Clear stale preview PNGs and render fresh 150 dpi PNGs
    if previews_dir.exists():
        shutil.rmtree(previews_dir, ignore_errors=True)
    previews_dir.mkdir(parents=True, exist_ok=True)

    raw_prefix = render_tmp / "slide"
    cmd_ppm = [pdftoppm_bin, "-png", "-r", "150", str(pdf_path), str(raw_prefix)]
    try:
        p2 = subprocess.run(cmd_ppm, capture_output=True, text=True, timeout=ppm_timeout, check=False)
    except subprocess.TimeoutExpired:
        if not is_final:
            return False, [], [f"pdftoppm 150 dpi export timed out after {ppm_timeout}s"], "RENDER_TIMEOUT"
        return False, [], [f"pdftoppm 150 dpi export timed out during --final"], None

    if p2.returncode != 0:
        return False, [], [f"pdftoppm failed: {(p2.stderr or '')[:200]}"], None

    raw_pngs = sorted(
        render_tmp.glob("slide-*.png"),
        key=lambda p: int(re.search(r"(\d+)$", p.stem).group(1)) if re.search(r"(\d+)$", p.stem) else 0,
    )
    rel_paths: List[str] = []
    for idx, src_png in enumerate(raw_pngs, start=1):
        dst_name = f"slide_{idx:02d}.png"
        dst_png = previews_dir / dst_name
        shutil.move(str(src_png), str(dst_png))
        rel_paths.append(f"previews/{dst_name}")

    return True, rel_paths, warnings, None


# ---------------------------------------------------------------------------
# 7 Verification Checks
# ---------------------------------------------------------------------------


def check_1_contract_and_pptx(
    pptx_path: Path,
    meta: Dict[str, Any],
    deck_state: Dict[str, Any],
) -> Dict[str, Any]:
    hard_fails: List[Dict[str, Any]] = []
    soft_warnings: List[Dict[str, Any]] = []

    if not pptx_path.exists():
        hard_fails.append({"code": "PPTX_MISSING", "detail": f"Expected PPTX not found: {pptx_path.name}"})
    else:
        ok_open, actual_slides, msg_open = lib.inspect_pptx_slide_count(pptx_path)
        if not ok_open:
            hard_fails.append({"code": "PPTX_UNREADABLE", "detail": msg_open})
        elif actual_slides != deck_state.get("total_slides", 0):
            hard_fails.append(
                {
                    "code": "SLIDE_COUNT_MISMATCH",
                    "detail": f"PPTX has {actual_slides} slides but deck_state expects {deck_state.get('total_slides')}",
                }
            )

    return {
        "check": "1_contract_and_pptx",
        "status": "fail" if hard_fails else "pass",
        "hard_fails": hard_fails,
        "soft_warnings": soft_warnings,
    }


def check_2_evidence_coverage(
    slides: List[Dict[str, Any]],
    spans_map: Dict[str, Dict[str, Any]],
) -> Dict[str, Any]:
    hard_fails: List[Dict[str, Any]] = []
    soft_warnings: List[Dict[str, Any]] = []
    repair_targets: List[Dict[str, Any]] = []

    for sl in slides:
        sno = sl["slide_no"]
        role = sl["role"]
        if sl.get("plan_status") == "PLAN_PENDING" or role in ("title", "section", "references"):
            continue
        ev = sl.get("evidence") or []
        valid_ev = [sid for sid in ev if sid in spans_map]
        invalid_ev = [sid for sid in ev if sid not in spans_map]
        if invalid_ev:
            msg = f"Invalid span_id(s): {', '.join(invalid_ev)}"
            hard_fails.append({"slide_index": sno, "code": "SPAN_NOT_FOUND", "detail": msg})
            repair_targets.append({"slide_no": sno, "code": "SPAN_NOT_FOUND", "hint": msg})
        elif not valid_ev:
            msg = "Content slide has no valid evidence span_id"
            hard_fails.append({"slide_index": sno, "code": "MISSING_EVIDENCE", "detail": msg})
            repair_targets.append({"slide_no": sno, "code": "MISSING_EVIDENCE", "hint": "Add at least 1 valid span_id to evidence[]"})

    return {
        "check": "2_evidence_coverage",
        "status": "fail" if hard_fails else "pass",
        "hard_fails": hard_fails,
        "soft_warnings": soft_warnings,
        "repair_targets": repair_targets,
    }


def check_3_two_layer_numbers(
    slides: List[Dict[str, Any]],
    spans_map: Dict[str, Dict[str, Any]],
    tables_map: Dict[str, Any],
) -> Dict[str, Any]:
    hard_fails: List[Dict[str, Any]] = []
    soft_warnings: List[Dict[str, Any]] = []
    repair_targets: List[Dict[str, Any]] = []
    verified_details: List[Dict[str, Any]] = []

    for sl in slides:
        sno = sl["slide_no"]
        if sl.get("plan_status") == "PLAN_PENDING" or sl["role"] in ("title", "section", "references"):
            continue

        declared_raws: List[str] = []

        # Layer 1: Declared numbers[] (must pass or hard_fail)
        for ni, nobj in enumerate(sl.get("numbers") or []):
            val_raw = str(nobj.get("value", "")).strip()
            declared_raws.append(val_raw)

            matched_any = False
            if nobj.get("span_id"):
                sid = str(nobj["span_id"])
                rec = spans_map.get(sid)
                if rec and lib.number_matches_text(val_raw, rec["text"]):
                    verified_details.append(
                        {"slide_index": sno, "value": val_raw, "source_type": "span", "span": lib.expand_span(sid, spans_map), "passed": True}
                    )
                    matched_any = True
                elif not nobj.get("table") and not nobj.get("derivation"):
                    msg = f"numbers[{ni}] span_id '{sid}' not found" if not rec else f"Declared number '{val_raw}' not found in {sid}"
                    hard_fails.append(
                        {
                            "slide_index": sno,
                            "code": "NUMBER_MISMATCH",
                            "value": val_raw,
                            "span": lib.expand_span(sid, spans_map),
                            "detail": msg,
                        }
                    )
                    repair_targets.append({"slide_no": sno, "code": "NUMBER_MISMATCH", "hint": f"Fix number '{val_raw}' or cite matching span_id"})
            if not matched_any and nobj.get("table"):
                tid = str(nobj["table"])
                ok_cell, cell_txt, msg = lib.lookup_table_cell(tables_map, tid, nobj.get("row"), nobj.get("col"))
                if ok_cell and lib.number_matches_text(val_raw, cell_txt or ""):
                    verified_details.append(
                        {
                            "slide_index": sno,
                            "value": val_raw,
                            "source_type": "table",
                            "table_ref": {"table": tid, "row": nobj.get("row"), "col": nobj.get("col"), "cell": cell_txt},
                            "passed": True,
                        }
                    )
                    matched_any = True
                elif not nobj.get("derivation"):
                    detail = f"Table cell mismatch for '{val_raw}' in {tid}[row={nobj.get('row')}, col={nobj.get('col')}]: {msg} (cell='{cell_txt}')"
                    hard_fails.append({"slide_index": sno, "code": "TABLE_NUMBER_MISMATCH", "value": val_raw, "detail": detail})
                    repair_targets.append({"slide_no": sno, "code": "TABLE_NUMBER_MISMATCH", "hint": detail})
            if not matched_any and nobj.get("derivation"):
                ok_d, msg_d, comp = lib.verify_derivation(val_raw, nobj["derivation"], spans_map, tables_map)
                exp_inputs = []
                for inp in (nobj["derivation"].get("inputs") or []):
                    ei: Dict[str, Any] = {"value": str(inp.get("value", ""))}
                    if inp.get("span_id"):
                        ei["span"] = lib.expand_span(inp["span_id"], spans_map)
                    exp_inputs.append(ei)
                if ok_d:
                    verified_details.append(
                        {
                            "slide_index": sno,
                            "value": val_raw,
                            "source_type": "derivation",
                            "op": nobj["derivation"].get("op"),
                            "computed": round(comp, 6) if comp is not None else None,
                            "inputs": exp_inputs,
                            "passed": True,
                        }
                    )
                    matched_any = True
                else:
                    hard_fails.append({"slide_index": sno, "code": "DERIVATION_FAIL", "value": val_raw, "inputs": exp_inputs, "detail": msg_d})
                    repair_targets.append({"slide_no": sno, "code": "DERIVATION_FAIL", "hint": msg_d})
            if not matched_any and not nobj.get("span_id") and not nobj.get("table") and not nobj.get("derivation"):
                msg = f"numbers[{ni}] '{val_raw}' missing span_id, table, or derivation"
                hard_fails.append({"slide_index": sno, "code": "NUMBER_UNGROUNDED", "value": val_raw, "detail": msg})
                repair_targets.append({"slide_no": sno, "code": "NUMBER_UNGROUNDED", "hint": msg})

        # Layer 2: Undeclared numbers on slide text (strict unit- and sign-aware comparator!)
        slide_visible = sl["claim_title"] + "\n" + "\n".join(sl.get("final_bullets") or sl.get("bullets") or [])
        extracted = lib.extract_numbers_from_text(slide_visible, apply_whitelist=True)
        ev_texts = [spans_map[sid]["text"] for sid in (sl.get("evidence") or []) if sid in spans_map]
        if sl.get("figure") and sl["figure"].get("id") in tables_map:
            trec = tables_map[sl["figure"]["id"]]
            ev_texts.append(" ".join(" ".join(r) for r in (trec.get("rows") or [])))

        for tok in extracted:
            # Skip ONLY if covered by a declared number under the SAME strict sign+unit comparator
            if any(lib.numbers_equivalent(tok["raw"], d_raw) for d_raw in declared_raws):
                continue
            matched_ev = any(lib.number_matches_text(tok["raw"], et) for et in ev_texts)
            if not matched_ev:
                soft_warnings.append(
                    {
                        "slide_index": sno,
                        "code": "UNDECLARED_NUMBER",
                        "value": tok["raw"],
                        "detail": f"Slide {sno} displays '{tok['raw']}' not found in cited evidence spans with matching sign/unit; declare in numbers[] or verify.",
                    }
                )

    return {
        "check": "3_two_layer_numbers",
        "status": "fail" if hard_fails else ("warn" if soft_warnings else "pass"),
        "declared_verified_count": len(verified_details),
        "verified_numbers": verified_details,
        "hard_fails": hard_fails,
        "soft_warnings": soft_warnings,
        "repair_targets": repair_targets,
    }


def check_4_figures_and_tables(
    slides: List[Dict[str, Any]],
    figures_map: Dict[str, Dict[str, Any]],
    spans_map: Dict[str, Dict[str, Any]],
    layout_report: Dict[str, Any],
) -> Dict[str, Any]:
    hard_fails: List[Dict[str, Any]] = []
    soft_warnings: List[Dict[str, Any]] = []
    repair_targets: List[Dict[str, Any]] = []

    known_fig_nums = {str(f["number"]).lower() for f in figures_map.values() if f["kind"] == "figure"}
    known_tab_nums = {str(f["number"]).lower() for f in figures_map.values() if f["kind"] == "table"}
    all_paper_text = " ".join(sp["text"] for sp in spans_map.values())
    layout_by_idx = {r["slide_index"]: r for r in (layout_report.get("slides") or [])}

    for sl in slides:
        sno = sl["slide_no"]
        fig = sl.get("figure")
        if fig:
            fid = str(fig.get("id", ""))
            frec = figures_map.get(fid)
            if not frec:
                msg = f"Figure/Table '{fid}' does not exist in paper"
                hard_fails.append({"slide_index": sno, "code": "FIG_NOT_FOUND", "detail": msg})
                repair_targets.append({"slide_no": sno, "code": "FIG_NOT_FOUND", "hint": msg})
            else:
                # Verify figure was actually placed into PPTX (no silent drop!)
                rep = layout_by_idx.get(sno) or {}
                if sl.get("plan_status") != "PLAN_PENDING" and sl["role"] not in ("title", "section") and not rep.get("figure_placement"):
                    msg = f"Slide {sno} declared figure '{fid}' but no picture was placed into PPTX"
                    hard_fails.append({"slide_index": sno, "code": "FIG_NOT_PLACED", "detail": msg})
                    repair_targets.append({"slide_no": sno, "code": "FIG_NOT_PLACED", "hint": msg})
                if frec.get("confidence") == "low":
                    soft_warnings.append(
                        {
                            "slide_index": sno,
                            "code": "LOW_CROP_CONFIDENCE",
                            "figure_id": fid,
                            "detail": f"{fid} (p.{frec['source_page']}) used low-confidence full-page thumbnail crop.",
                        }
                    )
                panel = fig.get("panel")
                if panel and frec.get("panels") and str(panel).lower() not in [p.lower() for p in frec["panels"]]:
                    soft_warnings.append(
                        {
                            "slide_index": sno,
                            "code": "PANEL_UNCONFIRMED",
                            "figure_id": fid,
                            "detail": f"Panel '{panel}' not explicitly listed in {fid} caption panels {frec['panels']}.",
                        }
                    )

        # Verify explicit Fig./Table numbers mentioned in slide visible text exist in paper
        vis = sl["claim_title"] + " " + " ".join(sl.get("final_bullets") or sl.get("bullets") or [])
        for m in re.finditer(r"(?:Fig(?:ure)?\.?|图)\s*(\d+[a-zA-Z]?)", vis, re.IGNORECASE):
            num = m.group(1).lower()
            base_num = re.match(r"(\d+)", num).group(1) if re.match(r"(\d+)", num) else num
            if num not in known_fig_nums and base_num not in known_fig_nums:
                if not re.search(rf"(?:Fig(?:ure)?\.?|图)\s*{re.escape(base_num)}(?![0-9])", all_paper_text, re.IGNORECASE):
                    msg = f"Slide text references non-existent Figure {m.group(1)}"
                    hard_fails.append({"slide_index": sno, "code": "HALLUCINATED_FIG_REF", "detail": msg})
                    repair_targets.append({"slide_no": sno, "code": "HALLUCINATED_FIG_REF", "hint": msg})
        for m in re.finditer(r"(?:Tab(?:le)?\.?|表)\s*(\d+[a-zA-Z]?)", vis, re.IGNORECASE):
            num = m.group(1).lower()
            base_num = re.match(r"(\d+)", num).group(1) if re.match(r"(\d+)", num) else num
            if num not in known_tab_nums and base_num not in known_tab_nums:
                if not re.search(rf"(?:Tab(?:le)?\.?|表)\s*{re.escape(base_num)}(?![0-9])", all_paper_text, re.IGNORECASE):
                    msg = f"Slide text references non-existent Table {m.group(1)}"
                    hard_fails.append({"slide_index": sno, "code": "HALLUCINATED_TAB_REF", "detail": msg})
                    repair_targets.append({"slide_no": sno, "code": "HALLUCINATED_TAB_REF", "hint": msg})

    return {
        "check": "4_figures_and_tables",
        "status": "fail" if hard_fails else ("warn" if soft_warnings else "pass"),
        "hard_fails": hard_fails,
        "soft_warnings": soft_warnings,
        "repair_targets": repair_targets,
    }


def check_5_render_verification(
    pdf_path: Path,
    previews_dir: Path,
    slides: List[Dict[str, Any]],
    layout_report: Dict[str, Any],
    env_info: Dict[str, Any],
) -> Dict[str, Any]:
    hard_fails: List[Dict[str, Any]] = []
    soft_warnings: List[Dict[str, Any]] = []
    repair_targets: List[Dict[str, Any]] = []
    pdf_fonts_seen: List[str] = []

    if not pdf_path.exists():
        hard_fails.append({"code": "PDF_MISSING", "detail": f"Rendered PDF missing: {pdf_path.name}"})
        return {
            "check": "5_render_verification",
            "status": "fail",
            "hard_fails": hard_fails,
            "soft_warnings": soft_warnings,
            "repair_targets": repair_targets,
        }

    pdftotext_bin = (env_info.get("binaries") or {}).get("pdftotext") or shutil.which("pdftotext")
    pdffonts_bin = (env_info.get("binaries") or {}).get("pdffonts") or shutil.which("pdffonts")

    # Extract per-page text via pdftotext for title/body readability verification (timeout-safe)
    pdftotext_pages: List[str] = []
    if pdftotext_bin:
        try:
            p_txt = subprocess.run([pdftotext_bin, str(pdf_path), "-"], capture_output=True, text=True, timeout=25, check=False)
            if p_txt.returncode == 0:
                raw_p = p_txt.stdout.split("\x0c")
                if raw_p and not raw_p[-1].strip():
                    raw_p.pop()
                pdftotext_pages = raw_p
        except subprocess.TimeoutExpired:
            soft_warnings.append({"code": "PDFTOTEXT_TIMEOUT", "detail": "pdftotext timed out during render check."})

    # Inspect fonts via pdffonts (timeout-safe + check embedded status)
    unembedded_fonts: List[str] = []
    if pdffonts_bin:
        try:
            p_fnt = subprocess.run([pdffonts_bin, str(pdf_path)], capture_output=True, text=True, timeout=15, check=False)
            if p_fnt.returncode == 0:
                for ln in p_fnt.stdout.splitlines()[2:]:
                    parts = ln.split()
                    if parts:
                        fname = parts[0]
                        clean_f = fname.split("+")[-1] if "+" in fname else fname
                        if clean_f not in pdf_fonts_seen:
                            pdf_fonts_seen.append(clean_f)
                        # Check 'emb' column (usually token 'yes' or 'no')
                        if "no" in parts[2:6] and "yes" not in parts[2:6]:
                            if clean_f not in unembedded_fonts:
                                unembedded_fonts.append(clean_f)
        except subprocess.TimeoutExpired:
            soft_warnings.append({"code": "PDFFONTS_TIMEOUT", "detail": "pdffonts timed out during render check."})

    if unembedded_fonts:
        soft_warnings.append(
            {
                "code": "FONT_NOT_EMBEDDED",
                "detail": f"Unembedded PDF fonts detected: {', '.join(unembedded_fonts)}",
            }
        )

    # Check font substitutions from layout_report for non-metric-compatible replacements
    for fsub in layout_report.get("font_substitutions") or []:
        if not fsub.get("metric_compatible", True):
            soft_warnings.append(
                {
                    "code": "NON_METRIC_FONT_SUB",
                    "detail": f"Font '{fsub['from']}' substituted with non-metric-compatible '{fsub['to']}'",
                }
            )

    # Inspect rendered PDF geometry & actual font sizes using fitz (guard if fitz unavailable)
    layout_by_idx = {r["slide_index"]: r for r in (layout_report.get("slides") or [])}
    expected_slides = len(slides)
    pdf_pages = len(pdftotext_pages)

    try:
        import fitz
        has_fitz = True
    except Exception:
        has_fitz = False
        soft_warnings.append(
            {
                "code": "FITZ_UNAVAILABLE",
                "detail": "PyMuPDF (fitz) unavailable; skipped PDF bbox/font-size geometry inspection.",
            }
        )

    if has_fitz:
        doc = fitz.open(str(pdf_path))
        pdf_pages = len(doc)
        if pdf_pages != expected_slides:
            hard_fails.append(
                {
                    "code": "PDF_PAGE_COUNT_MISMATCH",
                    "detail": f"Rendered PDF has {pdf_pages} pages, expected {expected_slides} slides",
                }
            )

        for idx in range(min(pdf_pages, expected_slides)):
            sno = idx + 1
            sl = slides[idx]
            page = doc[idx]
            pw, ph = float(page.rect.width), float(page.rect.height)
            rep = layout_by_idx.get(sno) or {}

            # Blank page check
            page_text = page.get_text("text").strip()
            if not page_text and not page.get_images() and not page.get_drawings():
                hard_fails.append({"slide_index": sno, "code": "BLANK_SLIDE", "detail": f"Rendered slide {sno} is blank"})
                repair_targets.append({"slide_no": sno, "code": "BLANK_SLIDE", "hint": "Slide rendered blank"})
                continue

            # pdftotext title & bullet visibility check (use rendered_title when deterministically shortened)
            title_clean = re.sub(r"\s+", "", sl.get("rendered_title") or sl["claim_title"]).rstrip("….").lower()
            extract_src = pdftotext_pages[idx] if idx < len(pdftotext_pages) else page_text
            extract_clean = re.sub(r"\s+", "", extract_src).lower()
            probe = title_clean[: min(12, len(title_clean))]
            title_tokens = [t for t in re.findall(r"[\u4e00-\u9fff]{2,}|[a-z0-9]{3,}", title_clean)]
            token_hit = sum(1 for t in title_tokens if t in extract_clean) / max(1, len(title_tokens))
            if probe and probe not in extract_clean and token_hit < 0.6:
                hard_fails.append(
                    {
                        "slide_index": sno,
                        "code": "TITLE_NOT_IN_PDF",
                        "detail": f"Slide {sno} title could not be extracted by pdftotext (possible font/rendering corruption).",
                    }
                )
                repair_targets.append({"slide_no": sno, "code": "TITLE_NOT_IN_PDF", "hint": "Check title text/font encoding"})

            # Check body bullets actually rendered when slide has bullets
            final_bullets = sl.get("final_bullets") or sl.get("bullets") or []
            if final_bullets and sl.get("plan_status") != "PLAN_PENDING" and sl["role"] not in ("title", "section"):
                b_tokens = [t for b in final_bullets for t in re.findall(r"[\u4e00-\u9fff]{2,}|[a-z0-9]{4,}", b.lower())]
                if b_tokens:
                    bhit = sum(1 for t in b_tokens if t in extract_clean) / len(b_tokens)
                    if bhit < 0.4:
                        hard_fails.append(
                            {
                                "slide_index": sno,
                                "code": "BODY_NOT_IN_PDF",
                                "detail": f"Slide {sno} body bullets largely missing from rendered PDF text (hit={bhit:.2f}).",
                            }
                        )
                        repair_targets.append({"slide_no": sno, "code": "BODY_NOT_IN_PDF", "hint": "Verify body placeholder text rendered properly"})

            # Build placeholder boxes in PDF points (1 in = 72 pt)
            ph_boxes: Dict[str, List[Tuple[float, float, float, float]]] = {"title": [], "body": [], "footnote": []}
            for pu in rep.get("placeholders_used") or []:
                box = pu.get("box_in")
                rkey = pu.get("role")
                if box and len(box) == 4 and rkey in ph_boxes:
                    x0, y0, w, h = [v * 72.0 for v in box]
                    ph_boxes[rkey].append((x0, y0, x0 + w, y0 + h))

            # Inspect text spans via fitz dict
            pdict = page.get_text("dict")
            out_of_page = False
            body_overflow_box = False
            min_title_seen: Optional[float] = None
            min_body_seen: Optional[float] = None
            min_foot_seen: Optional[float] = None

            for blk in pdict.get("blocks") or []:
                if blk.get("type") != 0:
                    continue
                for ln in blk.get("lines") or []:
                    for sp in ln.get("spans") or []:
                        stxt = (sp.get("text") or "").strip()
                        if not stxt:
                            continue
                        sz = float(sp.get("size") or 0.0)
                        bb = sp.get("bbox")
                        if not bb or len(bb) != 4:
                            continue
                        x0, y0, x1, y1 = map(float, bb)
                        if x0 < -3.0 or y0 < -3.0 or x1 > pw + 3.0 or y1 > ph + 3.0:
                            out_of_page = True

                        cy = (y0 + y1) / 2.0
                        cx = (x0 + x1) / 2.0

                        in_title = any(bx0 - 6 <= cx <= bx1 + 6 and by0 - 6 <= cy <= by1 + 12 for (bx0, by0, bx1, by1) in ph_boxes["title"])
                        in_foot = any(bx0 - 6 <= cx <= bx1 + 6 and by0 - 8 <= cy <= by1 + 8 for (bx0, by0, bx1, by1) in ph_boxes["footnote"])
                        in_body = any(bx0 - 6 <= cx <= bx1 + 6 and by0 - 6 <= cy <= by1 + 24 for (bx0, by0, bx1, by1) in ph_boxes["body"])

                        if in_title and not in_foot:
                            min_title_seen = sz if min_title_seen is None else min(min_title_seen, sz)
                        elif in_foot:
                            min_foot_seen = sz if min_foot_seen is None else min(min_foot_seen, sz)
                        elif in_body and not in_title:
                            min_body_seen = sz if min_body_seen is None else min(min_body_seen, sz)
                            for (bx0, by0, bx1, by1) in ph_boxes["body"]:
                                if bx0 - 8 <= cx <= bx1 + 8 and y1 > by1 + 10.0:
                                    body_overflow_box = True

            if out_of_page:
                repair_targets.append({"slide_no": sno, "code": "OVERFLOW", "hint": f"Slide {sno} rendered text extends beyond page boundary; shorten text."})
                soft_warnings.append({"slide_index": sno, "code": "OVERFLOW_PAGE_EDGE", "detail": f"Slide {sno} text crosses page edge in rendered PDF."})
            if body_overflow_box:
                repair_targets.append({"slide_no": sno, "code": "OVERFLOW", "hint": f"Slide {sno} rendered body text overflows placeholder height; trim bullets."})
            if min_title_seen is not None and min_title_seen < lib.FONT_MIN_PT["title"] - 0.8:
                repair_targets.append(
                    {
                        "slide_no": sno,
                        "code": "OVERFLOW",
                        "hint": f"Slide {sno} rendered title font {min_title_seen:.1f}pt < 20pt floor; shorten title.",
                    }
                )
            if min_body_seen is not None and min_body_seen < lib.FONT_MIN_PT["body"] - 0.8:
                repair_targets.append(
                    {
                        "slide_no": sno,
                        "code": "OVERFLOW",
                        "hint": f"Slide {sno} rendered body font {min_body_seen:.1f}pt < 12pt floor; shorten bullets.",
                    }
                )
            if min_foot_seen is not None and min_foot_seen < lib.FONT_MIN_PT["footnote"] - 0.8:
                soft_warnings.append(
                    {
                        "slide_index": sno,
                        "code": "FOOTNOTE_FONT_SMALL",
                        "detail": f"Slide {sno} rendered footnote font {min_foot_seen:.1f}pt < 10pt floor.",
                    }
                )

        doc.close()

    # Check preview PNG count against ACTUAL files on disk and report exact missing slide numbers
    pngs = sorted(previews_dir.glob("slide_*.png")) if previews_dir.exists() else []
    actual_nums = {
        int(m.group(1))
        for p in pngs
        for m in [re.search(r"slide_(\d+)\.png$", p.name)]
        if m
    }
    expected_nums = set(range(1, expected_slides + 1))
    missing_pngs = sorted(expected_nums - actual_nums)
    if missing_pngs or len(pngs) != expected_slides:
        miss_str = ", ".join(f"slide_{n:02d}.png" for n in missing_pngs) if missing_pngs else f"got {len(pngs)} != {expected_slides}"
        hard_fails.append(
            {
                "code": "PREVIEW_PNG_MISMATCH",
                "detail": f"Found {len(pngs)}/{expected_slides} preview PNGs on disk (missing: {miss_str})",
            }
        )

    return {
        "check": "5_render_verification",
        "status": "fail" if hard_fails else ("warn" if (soft_warnings or repair_targets) else "pass"),
        "pdf_pages": pdf_pages,
        "preview_pngs": len(pngs),
        "pdf_fonts": pdf_fonts_seen,
        "hard_fails": hard_fails,
        "soft_warnings": soft_warnings,
        "repair_targets": repair_targets,
    }


def check_6_notes_overlap(slides: List[Dict[str, Any]]) -> Dict[str, Any]:
    soft_warnings: List[Dict[str, Any]] = []
    per_slide: List[Dict[str, Any]] = []

    for sl in slides:
        sno = sl["slide_no"]
        if sl.get("plan_status") == "PLAN_PENDING" or sl["role"] in ("title", "section", "references"):
            continue
        notes = sl.get("notes") if isinstance(sl.get("notes"), dict) else {}
        spoken = " ".join(
            str(notes.get(k) or "") for k in ("transition", "emphasis", "conditions_and_limits")
        ).strip()
        if not spoken:
            soft_warnings.append(
                {
                    "slide_index": sno,
                    "code": "MISSING_NOTES",
                    "detail": f"Slide {sno} has empty speaker notes.",
                }
            )
            continue
        slide_vis = sl["claim_title"] + " " + " ".join(sl.get("final_bullets") or sl.get("bullets") or [])
        ov = lib.compute_notes_overlap(slide_vis, spoken)
        per_slide.append({"slide_index": sno, **ov})
        if ov["max_overlap"] > 0.35:
            soft_warnings.append(
                {
                    "slide_index": sno,
                    "code": "NOTES_OVERLAP_HIGH",
                    "overlap": ov["max_overlap"],
                    "detail": f"Slide {sno} speaker notes overlap slide text ({ov['max_overlap']:.2f} > 0.35); rewrite notes to explain rather than repeat bullets.",
                }
            )

    return {
        "check": "6_notes_overlap",
        "status": "warn" if soft_warnings else "pass",
        "hard_fails": [],
        "soft_warnings": soft_warnings,
        "per_slide_overlap": per_slide,
    }


def check_7_storyline_and_pacing(
    slides: List[Dict[str, Any]],
    constraints: Dict[str, Any],
    has_pending: bool,
    edit_mode: bool = False,
) -> Dict[str, Any]:
    hard_fails: List[Dict[str, Any]] = []
    soft_warnings: List[Dict[str, Any]] = []
    repair_targets: List[Dict[str, Any]] = []

    roles_present = {sl["role"] for sl in slides}
    missing_core = [r for r in lib.CORE_ROLES if r not in roles_present]
    # On short <=5-slide decks or starting-deck edits, allow 'limitation' to be integrated inside conclusion/notes
    if "limitation" in missing_core and (len(slides) <= 5 or edit_mode):
        all_txt = " ".join(
            sl.get("claim_title", "")
            + " "
            + " ".join(sl.get("bullets") or [])
            + " "
            + str((sl.get("notes") or {}).get("conditions_and_limits", ""))
            for sl in slides
        )
        if re.search(r"\b(limitation|caveat|future\s+work|boundary|weakness)\b|局限|不足|边界|限制", all_txt, re.IGNORECASE):
            missing_core.remove("limitation")
    if missing_core:
        msg = f"Missing core storyline role(s): {', '.join(missing_core)}"
        hard_fails.append({"code": "MISSING_CORE_ROLES", "detail": msg})
        repair_targets.append({"slide_no": 1, "code": "MISSING_CORE_ROLES", "hint": msg})

    n = len(slides)
    exact = constraints.get("exact_slides")
    min_s = constraints.get("min_slides")
    max_s = constraints.get("max_slides")
    if exact is not None and n != int(exact):
        hard_fails.append({"code": "SLIDE_COUNT_VIOLATION", "detail": f"Slide count {n} != exact_slides={exact}"})
    if min_s is not None and n < int(min_s):
        hard_fails.append({"code": "SLIDE_COUNT_VIOLATION", "detail": f"Slide count {n} < min_slides={min_s}"})
    if max_s is not None and n > int(max_s):
        hard_fails.append({"code": "SLIDE_COUNT_VIOLATION", "detail": f"Slide count {n} > max_slides={max_s}"})

    # Bilingual speech rate check across non-backup slides
    spoken_all: List[str] = []
    for sl in slides:
        if sl["role"] == "backup":
            continue
        notes = sl.get("notes") if isinstance(sl.get("notes"), dict) else {}
        for k in ("transition", "emphasis", "conditions_and_limits"):
            if notes.get(k):
                spoken_all.append(str(notes[k]))
    speech = lib.estimate_speech_seconds(" ".join(spoken_all))
    dur_min = float(constraints.get("duration_min") or 10.0)
    target_sec = dur_min * 60.0
    if not has_pending and speech["estimated_seconds"] > target_sec * 1.1:
        soft_warnings.append(
            {
                "code": "SPEECH_DURATION_OVER",
                "estimated_seconds": speech["estimated_seconds"],
                "target_seconds": target_sec,
                "detail": f"Estimated talk time {speech['estimated_seconds']:.0f}s exceeds 1.1x target ({target_sec:.0f}s); tighten speaker notes.",
            }
        )

    return {
        "check": "7_storyline_and_pacing",
        "status": "fail" if hard_fails else ("warn" if soft_warnings else "pass"),
        "roles_present": sorted(roles_present),
        "missing_core_roles": missing_core,
        "slide_count": n,
        "speech_estimate": speech,
        "target_duration_sec": target_sec,
        "hard_fails": hard_fails,
        "soft_warnings": soft_warnings,
        "repair_targets": repair_targets,
    }


# ---------------------------------------------------------------------------
# Result Assembly (<= 20 KB, expanded spans, contract-compliant)
# ---------------------------------------------------------------------------


def _schema_type_matches(val: Any, expected_type: Optional[str]) -> bool:
    if not expected_type:
        return True
    if expected_type == "string":
        return isinstance(val, str)
    if expected_type == "array":
        return isinstance(val, list)
    if expected_type == "object":
        return isinstance(val, dict)
    if expected_type == "integer":
        return isinstance(val, int) and not isinstance(val, bool)
    if expected_type == "number":
        return isinstance(val, (int, float)) and not isinstance(val, bool)
    if expected_type == "boolean":
        return isinstance(val, bool)
    return True


def _validate_and_load_result_extra(
    work_dir: Optional[Path],
    contract: Dict[str, Any],
) -> Tuple[Dict[str, Any], List[Dict[str, Any]]]:
    """Validate optional /app/work/plan/result_extra.json against contract keys, non-emptiness, and schema types."""
    valid_overrides: Dict[str, Any] = {}
    invalid_errors: List[Dict[str, Any]] = []
    if work_dir is None:
        return valid_overrides, invalid_errors
    extra_path = work_dir / "plan" / "result_extra.json"
    if not extra_path.exists():
        return valid_overrides, invalid_errors
    try:
        extra_data = json.loads(extra_path.read_text(encoding="utf-8"))
    except Exception as exc:
        invalid_errors.append({"code": "CONTRACT_FIELD_INVALID", "detail": f"Invalid JSON in result_extra.json: {exc}"})
        return valid_overrides, invalid_errors
    if not isinstance(extra_data, dict):
        invalid_errors.append({"code": "CONTRACT_FIELD_INVALID", "detail": "result_extra.json root must be a JSON object"})
        return valid_overrides, invalid_errors

    allowed_keys = set(contract.get("required_fields") or []) | set(contract.get("allowed_properties") or [])
    prop_types = contract.get("property_types") or {}
    protected = {"case_id", "status", contract.get("status_key") or "status"}

    for ek, ev in extra_data.items():
        if ek in protected:
            invalid_errors.append({"code": "CONTRACT_FIELD_INVALID", "field": ek, "detail": f"result_extra.json cannot override protected key '{ek}'"})
            continue
        if allowed_keys and ek not in allowed_keys:
            invalid_errors.append({"code": "CONTRACT_FIELD_INVALID", "field": ek, "detail": f"Key '{ek}' in result_extra.json is not in output_contract required/allowed fields"})
            continue
        if ev is None or ev == "" or ev == [] or ev == {}:
            invalid_errors.append({"code": "CONTRACT_FIELD_INVALID", "field": ek, "detail": f"Key '{ek}' in result_extra.json must be non-empty"})
            continue
        exp_t = prop_types.get(ek)
        if not _schema_type_matches(ev, exp_t):
            invalid_errors.append({"code": "CONTRACT_FIELD_INVALID", "field": ek, "detail": f"Key '{ek}' in result_extra.json violates expected schema type '{exp_t}'"})
            continue
        valid_overrides[ek] = ev
    return valid_overrides, invalid_errors


def build_result_and_audit(
    meta: Dict[str, Any],
    deck_state: Dict[str, Any],
    evidence_map: Dict[str, Any],
    layout_report: Dict[str, Any],
    verification: Dict[str, Any],
    spans_map: Dict[str, Dict[str, Any]],
    figures_map: Dict[str, Dict[str, Any]],
    case_status: str,
    preview_paths: List[str],
    rendered: bool,
    output_dir: Path,
    work_dir: Optional[Path] = None,
) -> Tuple[Dict[str, Any], Optional[Dict[str, Any]]]:
    contract = meta["contract"]
    paper = meta["paper"]
    mapped_status = lib.map_contract_status(case_status, contract["status_values"])

    # Collect ALL unique cited spans across evidence[], numbers[], derivation inputs, figure captions, and backup_qa[]
    seen_sids: Set[str] = set()
    expanded_sources: List[Dict[str, Any]] = []

    def _add_sid(sid: Any) -> None:
        if isinstance(sid, str) and sid in spans_map and sid not in seen_sids:
            seen_sids.add(sid)
            expanded_sources.append(lib.expand_span(sid, spans_map))

    for sl in deck_state.get("slides") or []:
        for sid in sl.get("evidence") or []:
            _add_sid(sid)
        for nobj in sl.get("numbers") or []:
            _add_sid(nobj.get("span_id"))
            if isinstance(nobj.get("derivation"), dict):
                for inp in nobj["derivation"].get("inputs") or []:
                    if isinstance(inp, dict):
                        _add_sid(inp.get("span_id"))
        fig = sl.get("figure")
        if isinstance(fig, dict) and fig.get("id") in figures_map:
            _add_sid(figures_map[fig["id"]].get("caption_span_id"))
        notes = sl.get("notes") if isinstance(sl.get("notes"), dict) else {}
        for qa in notes.get("backup_qa") or []:
            if isinstance(qa, dict):
                _add_sid(qa.get("span_id"))

    # Categorized uncertainty
    unc: Dict[str, List[str]] = {
        "extraction": list(meta.get("parse_warnings") or []),
        "figures": [],
        "numbers": [],
        "layout": [],
        "content": [],
    }
    for chk in verification.get("checks") or []:
        cname = chk.get("check", "")
        for item in (chk.get("hard_fails") or []) + (chk.get("soft_warnings") or []):
            msg = item.get("detail") or str(item)
            if "figure" in cname or "FIG" in item.get("code", "") or "CROP" in item.get("code", ""):
                unc["figures"].append(msg)
            elif "number" in cname or "NUMBER" in item.get("code", "") or "DERIV" in item.get("code", ""):
                unc["numbers"].append(msg)
            elif "render" in cname or "OVERFLOW" in item.get("code", "") or "FONT" in item.get("code", ""):
                unc["layout"].append(msg)
            else:
                unc["content"].append(msg)
    if deck_state.get("pending_slides"):
        unc["content"].append(f"Slides awaiting detailed plan (PLAN_PENDING): {deck_state['pending_slides']}")
    if not rendered:
        unc["layout"].append("PDF/PNG rendering skipped (--no-render) or incomplete.")

    # Always derive previews strictly from ACTUAL files on disk (never advertise a missing PNG!)
    previews_dir = output_dir / "previews"
    actual_preview_paths = (
        [f"previews/{p.name}" for p in sorted(previews_dir.glob("slide_*.png"))]
        if (rendered and previews_dir.exists())
        else []
    )

    artifacts: Dict[str, Any] = {
        "pptx": contract["pptx_filename"],
        "pdf": contract["pdf_filename"] if (rendered and (output_dir / contract["pdf_filename"]).exists()) else None,
        "previews": actual_preview_paths,
        "evidence_map": "evidence_map.json",
        "layout_report": "layout_report.json",
        "verification": "verification.json",
    }
    if (output_dir / "before_after_diff.json").exists():
        artifacts["before_after_diff"] = "before_after_diff.json"

    status_detail = {
        "build_id": deck_state.get("build_id"),
        "case_status": case_status,
        "parse_status": paper.get("parse_status", "ok"),
        "edit_mode": bool(deck_state.get("edit_mode")),
        "rendered": rendered,
        "pending_slides": deck_state.get("pending_slides") or [],
        "hard_fail_count": verification["summary"]["hard_fail_count"],
        "soft_warning_count": verification["summary"]["soft_warning_count"],
        "overflow_count": verification["summary"]["overflow_count"],
    }

    # Build full result object
    full_result: Dict[str, Any] = {
        "case_id": meta["case_id"],
        contract["status_key"]: mapped_status,
        "status_detail": status_detail,
        "paper_file": paper["file"],
        "total_slides": deck_state["total_slides"],
        "edit_mode": bool(deck_state.get("edit_mode")),
        "sources": expanded_sources,
        "changes": list(deck_state.get("changes") or []),
        "uncertainty": unc,
        "artifacts": artifacts,
    }
    if contract["status_key"] != "status":
        full_result["status"] = mapped_status

    # Merge validated model-supplied custom contract fields (/app/work/plan/result_extra.json)
    valid_extra, _ = _validate_and_load_result_extra(work_dir, contract)
    for ek, ev in valid_extra.items():
        full_result[ek] = ev

    # Inline any contract-named fields explicitly (supports JSON Schema, plain dict, and string-list contracts!)
    inline_set = set(contract.get("inline_fields") or []) | set(contract.get("required_fields") or [])
    field_descs = contract.get("field_descriptions") or {}
    c5_check = next((c for c in (verification.get("checks") or []) if c.get("check") == "5_render_verification"), {})
    constraints = meta.get("constraints") or {}

    editable_pres_payload = {
        "pptx": contract["pptx_filename"],
        "total_slides": deck_state["total_slides"],
        "template_file": layout_report.get("template_file"),
        "edit_mode": bool(deck_state.get("edit_mode")),
        "slides": [
            {
                "slide_index": s.get("slide_index", s["slide_no"]),
                "role": s["role"],
                "claim_title": s["claim_title"],
                "bullets_count": len(s.get("final_bullets") or s.get("bullets") or []),
                "figure_id": (s.get("figure") or {}).get("id"),
                "has_notes": bool(s.get("notes")),
            }
            for s in (deck_state.get("slides") or [])
        ],
    }
    render_version_payload: Dict[str, Any] = {
        "pptx": contract["pptx_filename"],
        "pdf": artifacts["pdf"],
        "previews": actual_preview_paths,
        "rendered": rendered,
        "template_file": layout_report.get("template_file"),
        "edit_mode": bool(deck_state.get("edit_mode")),
        "font_substitutions": layout_report.get("font_substitutions") or [],
        "cjk_font": layout_report.get("cjk_font"),
        "pdf_fonts": c5_check.get("pdf_fonts") or [],
        "changes": list(deck_state.get("changes") or []),
    }
    if artifacts.get("before_after_diff"):
        render_version_payload["before_after_diff"] = artifacts["before_after_diff"]

    speaker_notes_payload = [
        {
            "slide_index": s.get("slide_index", s["slide_no"]),
            "role": s["role"],
            "claim_title": s["claim_title"],
            "notes": s.get("notes") or {},
        }
        for s in (deck_state.get("slides") or [])
    ]
    all_output_files = [contract["pptx_filename"]] + ([artifacts["pdf"]] if artifacts["pdf"] else []) + actual_preview_paths + [
        "evidence_map.json", "layout_report.json", "verification.json", "result.json"
    ]

    inline_map = {
        "evidence_map": evidence_map,
        "slide_evidence_map": evidence_map,
        "evidence_map_path": "evidence_map.json",
        "layout_report": layout_report,
        "verification": verification,
        "editable_presentation": editable_pres_payload,
        "presentation": editable_pres_payload,
        "deck": editable_pres_payload,
        "render_and_version_record": render_version_payload,
        "render_record": render_version_payload,
        "render_report": render_version_payload,
        "version_record": render_version_payload,
        "pptx_filename": contract["pptx_filename"],
        "pptx_file": contract["pptx_filename"],
        "pptx_path": contract["pptx_filename"],
        "pptx": contract["pptx_filename"],
        "deck_path": contract["pptx_filename"],
        "deck_file": contract["pptx_filename"],
        "slides_pptx": contract["pptx_filename"],
        "pdf_filename": artifacts["pdf"] or contract["pdf_filename"],
        "pdf_file": artifacts["pdf"] or contract["pdf_filename"],
        "pdf_path": artifacts["pdf"] or "",
        "pdf": artifacts["pdf"] or "",
        "previews": actual_preview_paths,
        "preview_paths": actual_preview_paths,
        "preview_images": actual_preview_paths,
        "files": all_output_files,
        "slides": evidence_map.get("slides") or [],
        "slide_count": deck_state["total_slides"],
        "speaker_notes": speaker_notes_payload,
        "notes": speaker_notes_payload,
        "audience": constraints.get("audience", ""),
        "duration_minutes": constraints.get("duration_min", 10.0),
        "template_used": layout_report.get("template_file", ""),
        "template_compliance": layout_report,
        "font_report": {"font_substitutions": layout_report.get("font_substitutions") or [], "cjk_font": layout_report.get("cjk_font"), "pdf_fonts": c5_check.get("pdf_fonts") or []},
        "key_claims": [{"slide_index": s.get("slide_index", s["slide_no"]), "role": s["role"], "claim_title": s["claim_title"]} for s in (deck_state.get("slides") or [])],
        "limitations": [s["claim_title"] for s in (deck_state.get("slides") or []) if s["role"] == "limitation"] or unc.get("content") or [],
        "deck_summary": editable_pres_payload,
    }

    has_large_inline = False
    for fname in inline_set:
        if fname in full_result:
            continue
        if fname in inline_map:
            full_result[fname] = inline_map[fname]
            if fname in ("evidence_map", "slide_evidence_map", "layout_report", "verification", "slides", "speaker_notes", "template_compliance"):
                has_large_inline = True
            continue
        # Semantic match on English/Chinese contract key name + description
        hint_text = f"{fname} {field_descs.get(fname, '')}".lower()
        if any(k in hint_text for k in ("证据映射", "evidence_map", "evidence map", "页级证据", "evidence")):
            full_result[fname] = evidence_map
            has_large_inline = True
        elif any(k in hint_text for k in ("渲染", "版本记录", "render", "version_record", "font", "preview", "导出")):
            full_result[fname] = render_version_payload
        elif any(k in hint_text for k in ("讲稿", "备注", "speaker", "notes")):
            full_result[fname] = speaker_notes_payload
            has_large_inline = True
        elif any(k in hint_text for k in ("演示文件", "可编辑", "presentation", "pptx", "slide_deck", "deck", "幻灯片")):
            full_result[fname] = editable_pres_payload
        elif any(k in hint_text for k in ("核验", "校验", "verify", "verification", "check")):
            full_result[fname] = verification
            has_large_inline = True
        elif any(k in hint_text for k in ("版面", "布局", "layout", "模板")):
            full_result[fname] = layout_report
            has_large_inline = True
        elif any(k in hint_text for k in ("总结", "摘要", "summary")):
            full_result[fname] = f"{deck_state['total_slides']} slides generated from {paper['file']} ({contract['pptx_filename']})"

    # Enforce <= 20 KB cap on result.json (excluding contract-mandated large inline fields)
    max_bytes = 20 * 1024
    if not has_large_inline:
        raw_bytes = len(json.dumps(full_result, ensure_ascii=False, indent=2).encode("utf-8"))
        if raw_bytes > max_bytes:
            for s in full_result["sources"]:
                if len(s.get("quote", "")) > 160:
                    s["quote"] = s["quote"][:157] + "..."
            raw_bytes = len(json.dumps(full_result, ensure_ascii=False, indent=2).encode("utf-8"))
        if raw_bytes > max_bytes and len(full_result["sources"]) > 15:
            full_result["sources"] = full_result["sources"][:15]
            full_result["sources_note"] = "Additional expanded spans are stored in evidence_map.json."

    strict_or_full, audit_obj, _ = lib.serialize_contract_result(full_result, contract)
    return strict_or_full, audit_obj


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------


def main() -> None:
    defaults = lib.default_paths()
    parser = argparse.ArgumentParser(description="Render PPTX previews, run 7 verification checks, and finalize result.json.")
    parser.add_argument("--work-dir", type=Path, default=defaults["work_dir"])
    parser.add_argument("--output-dir", type=Path, default=defaults["output_dir"])
    parser.add_argument("--no-render", action="store_true", help="Skip LibreOffice/pdftoppm rendering (fast check after part1).")
    parser.add_argument("--final", action="store_true", help="Fallback finalization safe to run at any stage or when elapsed > 600s.")
    args = parser.parse_args()

    work_dir: Path = args.work_dir
    output_dir: Path = args.output_dir
    output_dir.mkdir(parents=True, exist_ok=True)

    meta = lib.read_json(work_dir / "prepare_meta.json")
    env_info = lib.read_json(work_dir / "env.json", {})
    deck_state = lib.read_json(work_dir / "deck_state.json")

    if not meta:
        lib.emit_error("INPUT_UNREADABLE", "prepare_meta.json missing; run prepare.py first.")

    # Handle --final when build.py hasn't even run yet (still strictly contract-compliant!)
    if not deck_state:
        if args.final:
            contract = meta["contract"]
            mapped = lib.map_contract_status("incomplete", contract["status_values"])
            base = {
                "case_id": meta["case_id"],
                contract["status_key"]: mapped,
                "status_detail": {"case_status": "incomplete", "parse_status": meta["paper"].get("parse_status", "ok"), "rendered": False},
                "sources": [],
                "changes": [],
                "uncertainty": {"extraction": meta.get("parse_warnings") or [], "figures": [], "numbers": [], "layout": ["Finalized before build.py completed."], "content": ["Finalized before build.py completed."]},
                "artifacts": {},
                "pptx_path": "",
                "pdf_path": "",
                "previews": [],
                "slides": [],
            }
            if contract["status_key"] != "status":
                base["status"] = mapped
            res_obj, aud_obj, _ = lib.serialize_contract_result(base, contract)
            lib.atomic_write_json(output_dir / contract["result_filename"], res_obj)
            if aud_obj is not None:
                lib.atomic_write_json(output_dir / "audit.json", aud_obj)
            lib.emit_ok({"step": "finish", "case_status": "incomplete", "repair_targets": [], "elapsed": lib.clock_elapsed(work_dir), "next": "final"})
            return
        lib.emit_error("PLAN_SCHEMA", "deck_state.json missing; run build.py before finish.py.")

    spans_map = lib.load_spans(work_dir)
    tables_map = lib.read_json(work_dir / "tables.json", {})
    figures_list = lib.read_json(work_dir / "figures.json", [])
    figures_map = {f["id"]: f for f in figures_list}
    layout_report = lib.read_json(output_dir / "layout_report.json", {"slides": [], "overflows": [], "font_substitutions": []})
    evidence_map = lib.read_json(output_dir / "evidence_map.json", {"slides": []})

    contract = meta["contract"]
    pptx_path = output_dir / contract["pptx_filename"]
    pdf_path = output_dir / contract["pdf_filename"]
    previews_dir = output_dir / "previews"
    slides = deck_state.get("slides") or []
    pending_slides = deck_state.get("pending_slides") or []
    has_pending = bool(pending_slides)

    # Step A: Render unless --no-render
    rendered = False
    preview_paths: List[str] = []
    render_warns: List[str] = []
    fatal_render_code: Optional[str] = None

    if not args.no_render:
        ok_r, preview_paths, render_warns, fatal_render_code = render_deck(
            pptx_path=pptx_path,
            pdf_path=pdf_path,
            previews_dir=previews_dir,
            work_dir=work_dir,
            env_info=env_info,
            is_final=args.final,
        )
        rendered = ok_r

    # Step B: Execute 7 Verification Checks (even on RENDER_TIMEOUT so honest verification.json + result.json are persisted!)
    c1 = check_1_contract_and_pptx(pptx_path, meta, deck_state)
    c2 = check_2_evidence_coverage(slides, spans_map)
    c3 = check_3_two_layer_numbers(slides, spans_map, tables_map)
    c4 = check_4_figures_and_tables(slides, figures_map, spans_map, layout_report)
    if args.no_render:
        c5 = {
            "check": "5_render_verification",
            "status": "skipped",
            "detail": "Skipped via --no-render",
            "hard_fails": [],
            "soft_warnings": [],
            "repair_targets": [],
        }
    else:
        c5 = check_5_render_verification(pdf_path, previews_dir, slides, layout_report, env_info)
        for rw in render_warns:
            c5["soft_warnings"].append({"code": "RENDER_WARN", "detail": rw})
    c6 = check_6_notes_overlap(slides)
    c7 = check_7_storyline_and_pacing(slides, meta.get("constraints") or {}, has_pending=has_pending, edit_mode=bool(deck_state.get("edit_mode")))

    checks = [c1, c2, c3, c4, c5, c6, c7]

    # Validate optional result_extra.json strictly (unknown keys, empty values, or schema type mismatches -> hard_fail!)
    _, extra_errs = _validate_and_load_result_extra(work_dir, contract)
    for ee in extra_errs:
        c1["hard_fails"].append(ee)
        c1["status"] = "fail"
        c1.setdefault("repair_targets", []).append({"slide_no": 1, "code": "CONTRACT_FIELD_INVALID", "hint": ee["detail"]})

    # Collect all hard_fails, soft_warnings, and repair_targets
    all_hard: List[Dict[str, Any]] = []
    all_soft: List[Dict[str, Any]] = []
    repair_targets: List[Dict[str, Any]] = []
    seen_rt: Set[Tuple[int, str, str]] = set()

    def _add_rt(sno: int, code: str, hint: str) -> None:
        key = (int(sno), str(code), str(hint))
        if key not in seen_rt:
            seen_rt.add(key)
            repair_targets.append({"slide_no": int(sno), "code": str(code), "hint": str(hint)})

    # If real PDF rendering + fitz geometry inspection ran and found ZERO rendered overflow on a slide,
    # trust real rendered PDF geometry over heuristic body overflow estimates (downgrade to soft_warning).
    rendered_overflow_slides = {
        int(rt.get("slide_no", 0))
        for rt in (c5.get("repair_targets") or [])
        if rt.get("code") == "OVERFLOW"
    }
    fitz_checked = rendered and c5.get("status") != "skipped" and not any(
        w.get("code") == "FITZ_UNAVAILABLE" for w in (c5.get("soft_warnings") or [])
    )

    for ov in layout_report.get("overflows") or []:
        sno_ov = int(ov.get("slide_no", 1))
        elem_ov = ov.get("element", "")
        if fitz_checked and elem_ov == "body" and sno_ov not in rendered_overflow_slides:
            all_soft.append(
                {
                    "slide_index": sno_ov,
                    "code": "HEURISTIC_OVERFLOW_RENDER_OK",
                    "detail": f"Slide {sno_ov} heuristic body overflow cleared by real PDF render verification.",
                }
            )
            continue
        _add_rt(sno_ov, ov.get("code", "OVERFLOW"), ov.get("hint", "Text overflows placeholder"))

    for chk in checks:
        all_hard.extend(chk.get("hard_fails") or [])
        all_soft.extend(chk.get("soft_warnings") or [])
        for rt in chk.get("repair_targets") or []:
            _add_rt(rt.get("slide_no", 1), rt.get("code", "REPAIR"), rt.get("hint", ""))

    # Determine honest case_status and unambiguous next action (write_part2 | render | repair | done | final):
    has_hard_fail = len(all_hard) > 0
    has_hard_overflow = any(rt["code"] == "OVERFLOW" for rt in repair_targets)
    has_any_repair = len(repair_targets) > 0
    elapsed = lib.clock_elapsed(work_dir)
    render_available = bool(env_info.get("render_available", True))

    if has_hard_fail or has_pending or (not rendered) or has_hard_overflow:
        case_status = "incomplete"
    else:
        case_status = "complete"

    if args.final:
        next_action = "final"
    elif has_pending:
        next_action = "write_part2"
    elif has_hard_fail or has_any_repair:
        next_action = "repair"
    elif not rendered:
        # Distinguish cleanly: if no targets to repair and only render is missing -> next="render" (or "final" if renderer missing!)
        next_action = "render" if render_available else "final"
    else:
        next_action = "done"

    verification = {
        "case_id": meta["case_id"],
        "build_id": deck_state.get("build_id"),
        "case_status": case_status,
        "rendered": rendered,
        "elapsed_seconds": elapsed,
        "summary": {
            "hard_fail_count": len(all_hard),
            "soft_warning_count": len(all_soft),
            "overflow_count": sum(1 for rt in repair_targets if rt["code"] == "OVERFLOW"),
            "pending_slide_count": len(pending_slides),
        },
        "repair_targets": repair_targets,
        "checks": checks,
    }
    lib.atomic_write_json(output_dir / "verification.json", verification)

    result_obj, audit_obj = build_result_and_audit(
        meta=meta,
        deck_state=deck_state,
        evidence_map=evidence_map,
        layout_report=layout_report,
        verification=verification,
        spans_map=spans_map,
        figures_map=figures_map,
        case_status=case_status,
        preview_paths=preview_paths,
        rendered=rendered,
        output_dir=output_dir,
        work_dir=work_dir,
    )

    # Check 1 contract completeness enforcement: EVERY output_contract required field must exist AND be non-empty!
    def _is_empty_contract_val(v: Any) -> bool:
        return v is None or v == "" or v == [] or v == {}

    allow_empty_fields = {"changes", "uncertainty", "warnings"}
    missing_req = [rf for rf in (contract.get("required_fields") or []) if rf not in result_obj]
    empty_req = [
        rf
        for rf in (contract.get("required_fields") or [])
        if rf in result_obj and rf not in allow_empty_fields and _is_empty_contract_val(result_obj[rf])
    ]
    if missing_req or empty_req:
        if missing_req:
            msg = f"Missing required output_contract fields in result.json: {', '.join(missing_req)} (provide via /app/work/plan/result_extra.json)"
            c1["hard_fails"].append({"code": "CONTRACT_FIELD_MISSING", "detail": msg})
            all_hard.append({"code": "CONTRACT_FIELD_MISSING", "detail": msg})
            _add_rt(1, "CONTRACT_FIELD_MISSING", msg)
        if empty_req:
            msg = f"Empty required output_contract fields in result.json: {', '.join(empty_req)} (provide via /app/work/plan/result_extra.json)"
            c1["hard_fails"].append({"code": "CONTRACT_FIELD_EMPTY", "detail": msg})
            all_hard.append({"code": "CONTRACT_FIELD_EMPTY", "detail": msg})
            _add_rt(1, "CONTRACT_FIELD_EMPTY", msg)
        c1["status"] = "fail"
        case_status = "incomplete"
        if not args.final:
            next_action = "repair"
        verification["case_status"] = case_status
        verification["summary"]["hard_fail_count"] = len(all_hard)
        verification["repair_targets"] = repair_targets
        lib.atomic_write_json(output_dir / "verification.json", verification)
        result_obj, audit_obj = build_result_and_audit(
            meta=meta,
            deck_state=deck_state,
            evidence_map=evidence_map,
            layout_report=layout_report,
            verification=verification,
            spans_map=spans_map,
            figures_map=figures_map,
            case_status=case_status,
            preview_paths=preview_paths,
            rendered=rendered,
            output_dir=output_dir,
            work_dir=work_dir,
        )

    lib.atomic_write_json(output_dir / contract["result_filename"], result_obj)
    if audit_obj is not None:
        lib.atomic_write_json(output_dir / "audit.json", audit_obj)

    if fatal_render_code and not args.final:
        lib.emit_error(fatal_render_code, "; ".join(render_warns) or "Render failed")

    lib.emit_ok(
        {
            "step": "finish",
            "build_id": deck_state.get("build_id"),
            "case_status": case_status,
            "hard_fails": len(all_hard),
            "soft_warnings": len(all_soft),
            "repair_targets": repair_targets[:12],
            "elapsed": elapsed,
            "next": next_action,
        }
    )


if __name__ == "__main__":
    main()
