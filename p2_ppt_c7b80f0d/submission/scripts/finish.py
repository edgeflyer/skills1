#!/usr/bin/env python3
"""Command 3: finish.py (v3.0)

Independent PDF/PNG render state machine (instant zero-rerender --final),
post-save PPTX read-back verification, strict dimensional/attribution/value-kind
numeric checks, real fitz bbox/overlap/contrast render checks, notes pacing
(upper & lower bounds), and strict JSON Schema contract serialization.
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
# Rendering State Machine: Independent pdf_rendered & png_rendered
# ---------------------------------------------------------------------------


def render_deck(
    pptx_path: Path,
    pdf_path: Path,
    previews_dir: Path,
    work_dir: Path,
    env_info: Dict[str, Any],
) -> Tuple[bool, bool, List[str], List[str], Optional[str]]:
    """Render PPTX to PDF (120s timeout) and 150 dpi PNGs (60s timeout).

    Returns (pdf_rendered, png_rendered, preview_rel_paths, warnings, fatal_error_code).
    If soffice is available but pdftoppm is missing, STILL exports & registers PDF!
    """
    soffice_bin = (env_info.get("binaries") or {}).get("soffice") or shutil.which("soffice") or shutil.which("libreoffice")
    pdftoppm_bin = (env_info.get("binaries") or {}).get("pdftoppm") or shutil.which("pdftoppm")
    warnings: List[str] = []

    if not soffice_bin:
        return False, False, [], ["LibreOffice (soffice) unavailable; skipping PDF/PNG render and marking result incomplete."], None

    lo_profile = (work_dir / "lo_profile").resolve()
    lo_profile.mkdir(parents=True, exist_ok=True)
    user_inst = f"file://{lo_profile}"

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
        return False, False, [], [f"LibreOffice PDF export timed out after {lo_timeout}s"], "RENDER_TIMEOUT"

    produced_pdf = render_tmp / (pptx_path.stem + ".pdf")
    if proc.returncode != 0 or not produced_pdf.exists():
        err_msg = (proc.stderr or proc.stdout or "unknown error").strip()[:240]
        return False, False, [], [f"LibreOffice PDF conversion failed: {err_msg}"], None

    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    lib.atomic_write_bytes(pdf_path, produced_pdf.read_bytes())
    pdf_rendered = True

    if not pdftoppm_bin:
        warnings.append("pdftoppm unavailable; PDF exported successfully but 150 dpi PNG previews could not be generated.")
        return pdf_rendered, False, [], warnings, None

    if previews_dir.exists():
        shutil.rmtree(previews_dir, ignore_errors=True)
    previews_dir.mkdir(parents=True, exist_ok=True)

    raw_prefix = render_tmp / "slide"
    cmd_ppm = [pdftoppm_bin, "-png", "-r", "150", str(pdf_path), str(raw_prefix)]
    try:
        p2 = subprocess.run(cmd_ppm, capture_output=True, text=True, timeout=ppm_timeout, check=False)
    except subprocess.TimeoutExpired:
        return pdf_rendered, False, [], [f"pdftoppm 150 dpi export timed out after {ppm_timeout}s"], "RENDER_TIMEOUT"

    if p2.returncode != 0:
        return pdf_rendered, False, [], [f"pdftoppm failed: {(p2.stderr or '')[:200]}"], None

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

    return pdf_rendered, bool(rel_paths), rel_paths, warnings, None


# ---------------------------------------------------------------------------
# 7 Verification Checks (Backed by Post-Save PPTX Read-Back!)
# ---------------------------------------------------------------------------


def check_1_contract_and_pptx(
    pptx_path: Path,
    meta: Dict[str, Any],
    deck_state: Dict[str, Any],
    layout_report: Dict[str, Any],
    evidence_map: Dict[str, Any],
) -> Dict[str, Any]:
    hard_fails: List[Dict[str, Any]] = []
    soft_warnings: List[Dict[str, Any]] = []

    if not pptx_path.exists():
        hard_fails.append({"code": "PPTX_MISSING", "detail": f"Expected PPTX not found: {pptx_path}"})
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

    # Verify build_id consistency across deck_state and sidecars (missing build_id anywhere is a mismatch!)
    bid = deck_state.get("build_id")
    if not bid:
        hard_fails.append({"code": "SIDECAR_BUILD_MISMATCH", "detail": "deck_state.json is missing required build_id"})
    else:
        if layout_report.get("build_id") != bid:
            hard_fails.append({"code": "SIDECAR_BUILD_MISMATCH", "detail": f"layout_report build_id={layout_report.get('build_id')!r} != deck_state {bid!r}"})
        if evidence_map.get("build_id") != bid:
            hard_fails.append({"code": "SIDECAR_BUILD_MISMATCH", "detail": f"evidence_map build_id={evidence_map.get('build_id')!r} != deck_state {bid!r}"})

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
        if sl.get("plan_status") in ("PLAN_PENDING", "KEEP_UNCHANGED") or role in ("title", "section", "references"):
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


_NON_METHOD_SUBJECT_WORDS = {
    "table", "tab", "figure", "fig", "section", "sec", "equation", "eq", "appendix", "slide",
    "accuracy", "acc", "throughput", "latency", "memory", "recall", "precision", "score", "loss",
    "error", "speedup", "performance", "context", "sequence", "length", "budget", "ratio", "rate",
    "gain", "drop", "reduction", "overhead", "cost", "time", "size", "bandwidth", "quality",
    "model", "models", "method", "methods", "system", "framework", "approach", "results", "result",
    "evaluation", "experiment", "experiments", "benchmark", "benchmarks", "dataset", "datasets",
    "setup", "setting", "settings", "hardware", "config", "configuration", "note", "notes",
    "conclusion", "limitation", "limitations", "summary", "takeaway", "finding", "findings",
    "problem", "motivation", "background", "overview", "mechanism", "architecture", "design",
    "overall", "average", "mean", "total", "peak", "max", "min", "median", "gpu", "a100", "h100",
    "longbench", "ruler", "imagenet", "mmlu", "gsm8k", "squad", "glue", "superglue", "wikitext",
    "this", "that", "these", "those", "here", "there", "our", "ours", "we", "it", "they", "the",
    "in", "on", "at", "for", "with", "under", "across", "when", "after", "before", "while", "where",
    "however", "moreover", "furthermore", "additionally", "notably", "specifically", "finally",
    "all", "both", "each", "most", "some", "many", "higher", "lower", "better", "worse",
}

_CONDITION_AFTER_NUM_RE = re.compile(
    r"^\s*(?:kv\s+)?(?:cache\s+)?(?:budget|context|sequence|seq|length|gpu|vram|ram|batch|window|prompt|tokens?|layers?|heads?|bits?|预算|上下文|缓存)",
    re.IGNORECASE,
)


def _extract_other_method_subjects(clause: str, ours_cue: str) -> List[str]:
    """Identify named rival/baseline methods acting as subject of a quantitative clause (e.g. 'BM25 reaches 82.4%')."""
    found: List[str] = []
    # Pattern 1: Named method followed by a result verb (reaches/achieves/scores/gets/obtains/attains/yields/delivers)
    for m in re.finditer(
        r"\b([A-Za-z][A-Za-z0-9\-_+/.]{1,22})\s+(?:reaches?|achieves?|attains?|obtains?|scores?|gets?|yields?|delivers?|maintains?|retains?|records?|drops?\s+to|falls?\s+to)\b",
        clause,
    ):
        cand = m.group(1).strip(".:,;()")
        clow = cand.lower()
        if clow in _NON_METHOD_SUBJECT_WORDS:
            continue
        if ours_cue and (ours_cue in clow or clow in ours_cue):
            continue
        if re.search(r"[A-Z0-9]", cand) and any(ch.isalpha() for ch in cand):
            if cand not in found:
                found.append(cand)
    # Pattern 2: Explicit compact score pair like "BM25: 82.4%" or "H2O (88.4%)" (must have number right after delimiter!)
    for m2 in re.finditer(r"(?:^|[;,]\s*)([A-Z][A-Za-z0-9\-_+.]{1,20})\s*(?::\s*|=\s*|\(\s*)\d+(?:\.\d+)?\s*(?:%|ms|s|x|×|tok/s|GB|MB)?", clause):
        cand = m2.group(1).strip()
        clow = cand.lower()
        if clow not in _NON_METHOD_SUBJECT_WORDS and not (ours_cue and (ours_cue in clow or clow in ours_cue)):
            if cand not in found:
                found.append(cand)
    return found


def _verify_saved_native_tables(
    sno: int,
    sl: Dict[str, Any],
    saved_tables: List[List[List[str]]],
    tables_map: Dict[str, Any],
    paper_meta: Dict[str, Any],
    hard_fails: List[Dict[str, Any]],
    repair_targets: List[Dict[str, Any]],
) -> None:
    """Verify every numeric cell in saved PPTX native <a:tbl> row-by-row & column-by-column against tables.json."""
    if not saved_tables or not tables_map:
        return

    def _norm_label(s: str) -> str:
        s = re.sub(r"\s*[\(（\[][^)）\]]*[\)）\]]", "", str(s or "")).strip().lower()
        return re.sub(r"[^a-z0-9\u4e00-\u9fff]+", "", s)

    cand_tids: List[str] = []
    if sl.get("table") and sl["table"].get("id") in tables_map:
        cand_tids.append(sl["table"]["id"])
    if sl.get("figure") and sl["figure"].get("id") in tables_map and sl["figure"]["id"] not in cand_tids:
        cand_tids.append(sl["figure"]["id"])

    for stbl in saved_tables:
        if len(stbl) < 2 or not stbl[0]:
            continue
        shdrs = [str(h or "").strip() for h in stbl[0]]
        srows = stbl[1:]

        matched_tid: Optional[str] = None
        if cand_tids:
            matched_tid = cand_tids[0]
        else:
            s_row_norms = {_norm_label(r[0]) for r in srows if r and r[0].strip()}
            s_hdr_norms = {_norm_label(h) for h in shdrs if h.strip()}
            best_score = 0
            for tid, trec in tables_map.items():
                t_row_norms = {_norm_label(r[0]) for r in (trec.get("rows") or []) if r and r[0].strip()}
                t_hdr_norms = {_norm_label(h) for h in (trec.get("headers") or []) if h.strip()}
                ov = len(s_row_norms & t_row_norms) * 2 + len(s_hdr_norms & t_hdr_norms)
                if ov > best_score and len(s_row_norms & t_row_norms) >= 1 and len(s_hdr_norms & t_hdr_norms) >= 1:
                    best_score = ov
                    matched_tid = tid
        if not matched_tid:
            continue

        trec = tables_map[matched_tid]
        src_hdrs = [str(h or "").strip() for h in (trec.get("headers") or [])]
        src_hunits = [str(u or "") for u in (trec.get("header_units") or [])]
        src_rows = trec.get("rows") or []
        if not src_hdrs or not src_rows:
            continue

        col_map: Dict[int, int] = {}
        for sci, sh in enumerate(shdrs):
            if sci == 0:
                continue
            sh_norm = _norm_label(sh)
            if not sh_norm:
                continue
            hits = [ti for ti, th in enumerate(src_hdrs) if _norm_label(th) == sh_norm]
            if not hits:
                hits = [ti for ti, th in enumerate(src_hdrs) if sh_norm in _norm_label(th) or _norm_label(th) in sh_norm]
            if len(hits) == 1:
                col_map[sci] = hits[0]

        # Fallback for renamed column headers (e.g. 'Acc (%)' -> 'Top-1 (%)'): match by value-multiset or same-width position!
        used_tcols = set(col_map.values())
        for sci in range(1, len(shdrs)):
            if sci in col_map:
                continue
            s_col_nums = [
                n["raw"]
                for sr in srows
                if sci < len(sr)
                for n in lib.extract_numbers_from_text(str(sr[sci]), apply_whitelist=False)[:1]
            ]
            if not s_col_nums:
                continue
            val_hits: List[int] = []
            for tci in range(1, len(src_hdrs)):
                if tci in used_tcols:
                    continue
                t_hu = src_hunits[tci] if tci < len(src_hunits) else lib.extract_header_unit(src_hdrs[tci])
                t_col_cells = [str(tr[tci]) for tr in src_rows if tci < len(tr) and str(tr[tci]).strip()]
                if t_col_cells and all(any(lib.number_matches_text(sn, tc, header_unit=t_hu) for tc in t_col_cells) for sn in s_col_nums):
                    val_hits.append(tci)
            if len(val_hits) == 1:
                col_map[sci] = val_hits[0]
                used_tcols.add(val_hits[0])
            elif len(shdrs) == len(src_hdrs) and sci not in used_tcols:
                col_map[sci] = sci
                used_tcols.add(sci)

        if not col_map:
            continue

        for srow in srows:
            if not srow or not str(srow[0]).strip():
                continue
            s_lbl = str(srow[0]).strip()
            s_lbl_norm = _norm_label(s_lbl)
            r_hits = [ri for ri, tr in enumerate(src_rows) if tr and _norm_label(tr[0]) == s_lbl_norm]
            if not r_hits:
                r_hits = [
                    ri
                    for ri, tr in enumerate(src_rows)
                    if tr and s_lbl_norm and (s_lbl_norm in _norm_label(tr[0]) or _norm_label(tr[0]) in s_lbl_norm)
                ]
            if len(r_hits) != 1:
                continue
            src_row = src_rows[r_hits[0]]

            for sci, tci in col_map.items():
                if sci >= len(srow) or tci >= len(src_row):
                    continue
                s_cell = str(srow[sci] or "").strip()
                t_cell = str(src_row[tci] or "").strip()
                if not s_cell or not t_cell:
                    continue
                s_nums = lib.extract_numbers_from_text(s_cell, apply_whitelist=False)
                if not s_nums:
                    continue
                t_hunit = src_hunits[tci] if tci < len(src_hunits) else lib.extract_header_unit(src_hdrs[tci])
                s_hunit = lib.extract_header_unit(shdrs[sci])
                eff_hu = t_hunit or s_hunit
                if not lib.number_matches_text(s_nums[0]["raw"], t_cell, header_unit=eff_hu):
                    swapped_from = None
                    for other_ri, other_r in enumerate(src_rows):
                        if other_ri != r_hits[0] and tci < len(other_r):
                            if lib.number_matches_text(s_nums[0]["raw"], str(other_r[tci]), header_unit=eff_hu):
                                swapped_from = str(other_r[0]).strip()
                                break
                    if swapped_from:
                        msg = (
                            f"Saved native table row/value swap on slide {sno} ({matched_tid}): "
                            f"row '{s_lbl}' col '{shdrs[sci]}' shows '{s_cell}', "
                            f"but source {matched_tid} has '{t_cell}' for '{s_lbl}' and '{s_cell}' belongs to '{swapped_from}'!"
                        )
                        code = "ATTRIBUTION_MISMATCH"
                    else:
                        msg = (
                            f"Saved native table cell mismatch on slide {sno} ({matched_tid}): "
                            f"row '{s_lbl}' col '{shdrs[sci]}' shows '{s_cell}', expected '{t_cell}'."
                        )
                        code = "TABLE_NUMBER_MISMATCH"
                    hard_fails.append({"slide_index": sno, "code": code, "detail": msg})
                    repair_targets.append({"slide_no": sno, "code": code, "hint": msg})


def _check_attribution_and_value_kind(
    sno: int,
    sl: Dict[str, Any],
    visible_text: str,
    prose_visible_text: str,
    spans_map: Dict[str, Dict[str, Any]],
    tables_map: Dict[str, Any],
    paper_meta: Dict[str, Any],
    hard_fails: List[Dict[str, Any]],
    soft_warnings: List[Dict[str, Any]],
    repair_targets: List[Dict[str, Any]],
) -> None:
    """Detect baseline/ours inversion (tagged & untagged), relative-retention conflation, and single-point overclaims."""
    paper_title = str(paper_meta.get("title") or "")
    ours_cue = paper_title.split(":")[0].strip().lower() if ":" in paper_title else ""
    if len(ours_cue) < 3 or len(ours_cue) > 24:
        ours_cue = ""

    def _is_ours_label(label: str) -> bool:
        low = (label or "").lower()
        return any(k in low for k in ("ours", "proposed", "our method", "our approach", "our model", "our system", "this work", "we achieve", "we reach", "we obtain", "we attain", "本文", "本方法")) or (bool(ours_cue) and ours_cue in low)

    def _is_baseline_label(label: str) -> bool:
        low = (label or "").lower()
        # Comparative/retention phrases ("retains 98.2% of full-cache", "outperforms H2O", "保留...全缓存/基线", "较 H2O 提升") describe OUR method relative to baseline!
        if re.search(
            r"(?:\b(?:retain(?:s|ed|ing)?|retention|preserv(?:e|es|ed|ing)|outperform(?:s|ed|ing)?|beats?|over|vs\.?|versus|compared\s+(?:to|with))\b|保留|优于|超过|高于|较)[^;]*?(?:\b(?:full[\-\s]?cache|baseline|h2o|prior|sota)\b|全缓存|基线|现有|对比方法)",
            low,
        ):
            return False
        return any(k in low for k in ("baseline", "full cache", "full-cache", "h2o", "prior", "sota", "existing", "standard", "vanilla", "基线", "现有", "对比方法")) and not _is_ours_label(low)

    # 1. Check declared claims[] and numbers[] carrying attribution / value_kind
    check_items: List[Dict[str, Any]] = list(sl.get("claims") or []) + [
        n for n in (sl.get("numbers") or []) if n.get("attribution") or n.get("value_kind")
    ]
    for item in check_items:
        attr = str(item.get("attribution") or "").strip().lower()
        vkind = str(item.get("value_kind") or "").strip().lower()
        val_raw = str(item.get("value") or "").strip()
        src_ref = str(item.get("source_ref") or item.get("span_id") or item.get("table") or "").strip()

        # Table-backed attribution verification (defensive against malformed non-string table/span fields)
        raw_tbl_ref = item.get("table")
        tbl_id = raw_tbl_ref if isinstance(raw_tbl_ref, str) else (src_ref if src_ref in tables_map else None)
        if isinstance(tbl_id, str) and tbl_id in tables_map and attr in ("this_work", "baseline_prior_work"):
            trec = tables_map[tbl_id]
            row_spec = item.get("row")
            if row_spec is not None:
                rows = trec.get("rows") or []
                r_idx = None
                if isinstance(row_spec, int) and 1 <= row_spec <= len(rows):
                    r_idx = row_spec - 1
                elif isinstance(row_spec, str):
                    for ri, r in enumerate(rows):
                        if r and row_spec.lower() in str(r[0]).lower():
                            r_idx = ri
                            break
                if r_idx is not None and rows[r_idx]:
                    row_label = str(rows[r_idx][0])
                    if attr == "this_work" and not _is_ours_label(row_label):
                        if _is_baseline_label(row_label) or any(_is_ours_label(str(r[0])) for r in rows if r):
                            msg = f"Attribution inversion: '{val_raw}' labeled as this_work but cites rival/baseline row '{row_label}' in {tbl_id}"
                            hard_fails.append({"slide_index": sno, "code": "ATTRIBUTION_MISMATCH", "detail": msg})
                            repair_targets.append({"slide_no": sno, "code": "ATTRIBUTION_MISMATCH", "hint": msg})
                    elif attr == "baseline_prior_work" and _is_ours_label(row_label):
                        msg = f"Attribution inversion: '{val_raw}' labeled as baseline_prior_work but cites our row '{row_label}' in {tbl_id}"
                        hard_fails.append({"slide_index": sno, "code": "ATTRIBUTION_MISMATCH", "detail": msg})
                        repair_targets.append({"slide_no": sno, "code": "ATTRIBUTION_MISMATCH", "hint": msg})

        # Span-backed attribution verification (catch "Baseline/BM25 98%, Ours 83%" flipped!)
        raw_span_ref = item.get("span_id")
        span_id = raw_span_ref if isinstance(raw_span_ref, str) else (src_ref if src_ref in spans_map else None)
        if isinstance(span_id, str) and span_id in spans_map and val_raw and attr in ("this_work", "baseline_prior_work"):
            stext = spans_map[span_id]["text"]
            clauses = re.split(r"[;，,。]|(?<!\d)\.(?!\d)|(?:\b(?:while|whereas|vs\.?|compared\s+(?:to|with)|versus|but|however)\b)|(?:而|相比|对比)", stext, flags=re.IGNORECASE)
            matching_clauses = [cl for cl in clauses if lib.number_matches_text(val_raw, cl)]
            if matching_clauses:
                cl_any_ours = any(_is_ours_label(cl) for cl in matching_clauses)
                cl_other_subjects = [subj for cl in matching_clauses for subj in _extract_other_method_subjects(cl, ours_cue)]
                cl_any_base = any(_is_baseline_label(cl) for cl in matching_clauses) or bool(cl_other_subjects)
                if attr == "this_work" and cl_any_base and not cl_any_ours:
                    msg = f"Attribution inversion: '{val_raw}' attributed to this_work, but source clause in {span_id} attributes it to {cl_other_subjects or 'baseline'} ('{matching_clauses[0].strip()[:90]}')"
                    hard_fails.append({"slide_index": sno, "code": "ATTRIBUTION_MISMATCH", "detail": msg})
                    repair_targets.append({"slide_no": sno, "code": "ATTRIBUTION_MISMATCH", "hint": msg})
                elif attr == "baseline_prior_work" and cl_any_ours and not cl_any_base:
                    msg = f"Attribution inversion: '{val_raw}' attributed to baseline, but source clause in {span_id} attributes it to this_work ('{matching_clauses[0].strip()[:90]}')"
                    hard_fails.append({"slide_index": sno, "code": "ATTRIBUTION_MISMATCH", "detail": msg})
                    repair_targets.append({"slide_no": sno, "code": "ATTRIBUTION_MISMATCH", "hint": msg})

        # Relative-retention vs absolute-accuracy conflation check
        if vkind == "relative_retention" and val_raw:
            esc = re.escape(val_raw.rstrip("%"))
            for m_vis in re.finditer(rf"{esc}\s*%?", visible_text, re.IGNORECASE):
                win = visible_text[max(0, m_vis.start() - 35) : min(len(visible_text), m_vis.end() + 45)]
                if re.search(r"\b(accuracy|acc\.?|precision|f1)\b|精度|准确率", win, re.IGNORECASE):
                    if not re.search(r"\b(retain(?:s|ed|ing)?|retention|relative|full[\-\s]?cache|of\s+(?:full|baseline|original))\b|保留|相对|全缓存|基线精度", win, re.IGNORECASE):
                        msg = f"Value-kind conflation: relative retention '{val_raw}' displayed as absolute accuracy without retention qualifier ('{win.strip()}')"
                        hard_fails.append({"slide_index": sno, "code": "VALUE_KIND_CONFLATION", "detail": msg})
                        repair_targets.append({"slide_no": sno, "code": "VALUE_KIND_CONFLATION", "hint": "Clarify 'retains X% of baseline/full-cache accuracy' instead of 'X% accuracy'"})
                        break

    # 1B. Automatic UNTAGGED visible-text attribution verification (prose/title/KPIs/takeaway; native tables verified cell-by-cell above!)
    ev_span_ids: List[str] = list(dict.fromkeys(
        [sid for sid in (sl.get("evidence") or []) if sid in spans_map]
        + [n["span_id"] for n in (sl.get("numbers") or []) if isinstance(n, dict) and n.get("span_id") in spans_map]
    ))
    ev_texts = [spans_map[sid]["text"] for sid in ev_span_ids]

    # Collect cited tables (and values appearing as shared experimental conditions across BOTH baseline & ours rows)
    cited_tids_attr: List[str] = []
    for cand_t in [
        sl.get("table", {}).get("id") if isinstance(sl.get("table"), dict) else None,
        sl.get("figure", {}).get("id") if isinstance(sl.get("figure"), dict) else None,
    ] + [n.get("table") for n in (sl.get("numbers") or []) if isinstance(n, dict)]:
        if isinstance(cand_t, str) and cand_t in tables_map and cand_t not in cited_tids_attr:
            cited_tids_attr.append(cand_t)

    shared_table_vals: Set[str] = set()
    for tid in cited_tids_attr:
        trows = tables_map[tid].get("rows") or []
        for ci in range(1, max((len(r) for r in trows), default=0)):
            col_vals = [str(r[ci]).strip() for r in trows if ci < len(r) and str(r[ci]).strip()]
            for cv in set(col_vals):
                if col_vals.count(cv) >= 2:
                    shared_table_vals.add(cv)

    vis_clauses = re.split(r"[\n;；。，]|(?:\b(?:while|whereas|vs\.?|versus|compared\s+(?:to|with))\b)|(?:相比|对比|较)", prose_visible_text, flags=re.IGNORECASE)
    for vcl in vis_clauses:
        vcl_s = vcl.strip()
        if not vcl_s:
            continue
        v_is_ours = _is_ours_label(vcl_s)
        v_is_base = _is_baseline_label(vcl_s)
        v_other = _extract_other_method_subjects(vcl_s, ours_cue)
        if not (v_is_ours ^ (v_is_base or bool(v_other))):
            continue
        v_nums = lib.extract_numbers_from_text(vcl_s, apply_whitelist=True)
        for tok in v_nums:
            if not (tok["unit"] or tok["decimals"] > 0):
                continue
            val_raw = tok["raw"]
            if _CONDITION_AFTER_NUM_RE.match(vcl_s[tok["end"] : tok["end"] + 28]):
                continue
            if any(lib.numbers_equivalent(val_raw, sv) for sv in shared_table_vals):
                continue
            src_match_clauses: List[str] = []
            for et in ev_texts:
                for scl in re.split(r"[;，,。]|(?<!\d)\.(?!\d)|(?:\b(?:while|whereas|vs\.?|compared\s+(?:to|with)|versus|but|however)\b)|(?:而|相比|对比)", et, flags=re.IGNORECASE):
                    if lib.number_matches_text(val_raw, scl):
                        src_match_clauses.append(scl.strip())

            # Also check cited tables (catches untagged prose claiming a baseline-only table score as ours!)
            tbl_matched_row_labels: List[str] = []
            for tid in cited_tids_attr:
                trec = tables_map[tid]
                t_hdrs = trec.get("headers") or []
                t_hunits = trec.get("header_units") or []
                for tr in trec.get("rows") or []:
                    if not tr:
                        continue
                    r_lbl = str(tr[0]).strip()
                    for ci in range(1, len(tr)):
                        hu = t_hunits[ci] if ci < len(t_hunits) else (lib.extract_header_unit(t_hdrs[ci]) if ci < len(t_hdrs) else "")
                        if lib.number_matches_text(val_raw, str(tr[ci]), header_unit=hu):
                            tbl_matched_row_labels.append(r_lbl)
                            break

            if not src_match_clauses and not tbl_matched_row_labels:
                continue

            src_has_ours = any(_is_ours_label(scl) for scl in src_match_clauses) or any(_is_ours_label(rl) for rl in tbl_matched_row_labels)
            src_other_subjs = [s for scl in src_match_clauses for s in _extract_other_method_subjects(scl, ours_cue)]
            tbl_rival_rows = [rl for rl in tbl_matched_row_labels if rl and not _is_ours_label(rl)]
            src_has_base = any(_is_baseline_label(scl) for scl in src_match_clauses) or bool(src_other_subjs) or bool(tbl_rival_rows)

            if v_is_ours and src_has_base and not src_has_ours:
                who = src_other_subjs or tbl_rival_rows or ["baseline"]
                src_preview = (src_match_clauses[0][:95] if src_match_clauses else f"table row(s) {tbl_rival_rows}")
                msg = (
                    f"Untagged attribution inversion on slide {sno}: slide claims '{vcl_s[:95]}', "
                    f"but cited source assigns '{val_raw}' to {who} ('{src_preview}')."
                )
                hard_fails.append({"slide_index": sno, "code": "ATTRIBUTION_MISMATCH", "detail": msg})
                repair_targets.append({"slide_no": sno, "code": "ATTRIBUTION_MISMATCH", "hint": msg})
                break
            if (v_is_base or v_other) and not v_is_ours and src_has_ours and not src_has_base:
                src_preview = (src_match_clauses[0][:95] if src_match_clauses else f"table row(s) {tbl_matched_row_labels}")
                msg = (
                    f"Untagged attribution inversion on slide {sno}: slide attributes '{val_raw}' to baseline/other ('{vcl_s[:95]}'), "
                    f"but cited source assigns '{val_raw}' to this work ('{src_preview}')."
                )
                hard_fails.append({"slide_index": sno, "code": "ATTRIBUTION_MISMATCH", "detail": msg})
                repair_targets.append({"slide_no": sno, "code": "ATTRIBUTION_MISMATCH", "hint": msg})
                break

    # 2. Automatic span-vs-visible check for relative-retention phrasing (including "retains 98.2% of baseline accuracy"!)
    for et in ev_texts:
        for m_ret in re.finditer(
            r"(?:retain(?:s|ed|ing)?|keeps?|preserves?|保留(?:了)?)\s*(\d+(?:\.\d+)?\s*%)\s*(?:of\s+)?(?:(?:the\s+)?(?:full[\-\s]?cache|baseline|original|uncompressed|reference|dense)\s+)?(?:accuracy|acc\.?|performance|quality|score|f1|全缓存精度|基线精度|原始精度|精度)",
            et,
            re.IGNORECASE,
        ):
            ret_val = m_ret.group(1).replace(" ", "")
            esc = re.escape(ret_val.rstrip("%"))
            for m_vis in re.finditer(rf"(?<![\d.]){esc}\s*%", visible_text):
                win = visible_text[max(0, m_vis.start() - 35) : min(len(visible_text), m_vis.end() + 45)]
                if re.search(r"\b(accuracy|acc\.?|performance|score|f1)\b|精度|准确率", win, re.IGNORECASE):
                    if not re.search(r"\b(retain(?:s|ed|ing)?|retention|relative|full[\-\s]?cache|of\s+(?:full|baseline|original))\b|保留|相对|全缓存|基线精度", win, re.IGNORECASE):
                        msg = f"Relative retention '{ret_val}' in source mislabeled as absolute accuracy on slide {sno}: '{win.strip()}'"
                        hard_fails.append({"slide_index": sno, "code": "VALUE_KIND_CONFLATION", "detail": msg})
                        repair_targets.append({"slide_no": sno, "code": "VALUE_KIND_CONFLATION", "hint": f"State '{ret_val} of baseline/full-cache accuracy retained' rather than absolute accuracy"})
                        break

    # 3. Single-point snapshot vs cross-length trend check (e.g. 64K snapshot claimed as across 16K-128K)
    if re.search(r"\b(scales?\s+to|across\s+\d+K\s*[-–~]\s*\d+K|all\s+sequence\s+lengths)\b", visible_text, re.IGNORECASE):
        ev_joined = " ".join(ev_texts)
        if re.search(r"\b64K\b", ev_joined) and not re.search(r"16K\s*[-–~to\s]+128K", ev_joined, re.IGNORECASE):
            soft_warnings.append(
                {
                    "slide_index": sno,
                    "code": "SINGLE_POINT_OVERCLAIM",
                    "detail": f"Slide {sno} implies cross-length scaling trend, while cited evidence only proves a single length point.",
                }
            )


def check_3_two_layer_numbers(
    slides: List[Dict[str, Any]],
    readback_by_idx: Dict[int, Dict[str, Any]],
    spans_map: Dict[str, Dict[str, Any]],
    tables_map: Dict[str, Any],
    paper_meta: Dict[str, Any],
) -> Dict[str, Any]:
    hard_fails: List[Dict[str, Any]] = []
    soft_warnings: List[Dict[str, Any]] = []
    repair_targets: List[Dict[str, Any]] = []
    verified_details: List[Dict[str, Any]] = []

    all_paper_texts = [sp["text"] for sp in spans_map.values()]
    for trec in tables_map.values():
        all_paper_texts.append(" ".join(" ".join(r) for r in (trec.get("rows") or [])))
    all_paper_joined = "\n".join(all_paper_texts)
    verified_slides_scope: List[int] = []
    inherited_slides_scope: List[int] = []

    for sl in slides:
        sno = sl["slide_no"]
        if sl.get("plan_status") == "KEEP_UNCHANGED":
            inherited_slides_scope.append(sno)
            continue
        if sl.get("plan_status") == "PLAN_PENDING" or sl["role"] in ("section", "references"):
            continue
        # On title/cover slide, verify ACTUAL saved cover text (highlights + saved body/kpi/other boxes, excluding eyebrow talk duration & year)!
        if sl["role"] == "title":
            rb_cov = readback_by_idx.get(sno) or {}
            cov_parts = [str(h).strip() for h in (sl.get("highlights") or []) if str(h).strip()]
            for lst_k in ("body_texts", "kpi_texts", "takeaway_texts", "other_texts"):
                for txt_item in rb_cov.get(lst_k) or []:
                    # Skip eyebrow duration/audience banner (e.g. '10-MINUTE TALK') and plain author byline
                    if txt_item and txt_item.strip() != str(sl.get("subtitle") or "").strip():
                        if not re.search(r"\b(?:minute|min|second|sec)\s+talk\b|分钟汇报", txt_item, re.IGNORECASE):
                            cov_parts.append(txt_item.strip())
            if not cov_parts:
                continue
            verified_slides_scope.append(sno)
            hl_text = "\n".join(dict.fromkeys(cov_parts))
            for tok in lib.extract_numbers_from_text(hl_text, apply_whitelist=True):
                raw_t = tok["raw"]
                after_win = hl_text[tok["end"] : tok["end"] + 20]
                is_metric_int = bool(re.match(r"^\s*(?:mAP|AP\d*|BLEU|ROUGE|FID|FPS|PPL|F1|AUC|IoU|Dice|EM|Pass@|Acc|accuracy|score|pts|points|tok/s)\b", after_win, re.IGNORECASE))
                if (tok["unit"] or tok["decimals"] > 0 or is_metric_int) and not lib.number_matches_text(raw_t, all_paper_joined):
                    msg = f"Cover slide {sno} displays ungrounded quantitative metric '{raw_t}' not found in paper."
                    hard_fails.append({"slide_index": sno, "code": "UNGROUNDED_METRIC", "value": raw_t, "detail": msg})
                    repair_targets.append({"slide_no": sno, "code": "UNGROUNDED_METRIC", "hint": msg})
            continue
        verified_slides_scope.append(sno)

        declared_raws: List[str] = []

        # Layer 1: Declared numbers[] + registered metrics[] (must pass or hard_fail)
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
                    msg = f"numbers[{ni}] span_id '{sid}' not found" if not rec else f"Declared number '{val_raw}' not found in {sid} (unit/sign/value mismatch)"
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
                ok_cell, cell_txt, h_unit, msg = lib.lookup_table_cell_ex(tables_map, tid, nobj.get("row"), nobj.get("col"))
                if ok_cell and lib.number_matches_text(val_raw, cell_txt or "", header_unit=h_unit):
                    verified_details.append(
                        {
                            "slide_index": sno,
                            "value": val_raw,
                            "source_type": "table",
                            "table_ref": {"table": tid, "row": nobj.get("row"), "col": nobj.get("col"), "cell": cell_txt, "header_unit": h_unit},
                            "passed": True,
                        }
                    )
                    matched_any = True
                elif not nobj.get("derivation"):
                    detail = f"Table cell mismatch for '{val_raw}' in {tid}[row={nobj.get('row')}, col={nobj.get('col')}]: {msg} (cell='{cell_txt}', header_unit='{h_unit}')"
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

        # Use ACTUAL post-save PPTX read-back visible text (title + body + tables + KPI cards + takeaway + captions)!
        rb = readback_by_idx.get(sno) or {}
        slide_visible = rb.get("all_visible_text") or (
            sl["claim_title"] + "\n" + "\n".join(sl.get("final_bullets") or sl.get("bullets") or [])
        )

        # Layer 1B: Saved native <a:tbl> row-by-row & column-by-column verification against tables.json!
        _verify_saved_native_tables(
            sno, sl, rb.get("tables") or [], tables_map, paper_meta, hard_fails, repair_targets
        )

        # Layer 1C: Attribution (tagged + untagged) & Value-Kind checks
        prose_parts = (
            [rb.get("title") or ""]
            + list(rb.get("body_texts") or [])
            + list(rb.get("kpi_texts") or [])
            + list(rb.get("takeaway_texts") or [])
            + list(rb.get("caption_texts") or [])
            + list(rb.get("other_texts") or [])
        )
        prose_visible = "\n".join(p for p in prose_parts if p).strip() or slide_visible
        _check_attribution_and_value_kind(
            sno, sl, slide_visible, prose_visible, spans_map, tables_map, paper_meta, hard_fails, soft_warnings, repair_targets
        )

        # Layer 2: Verify ALL visible quantitative numbers from actual saved PPTX (closing the omit-numbers[] loophole!)
        ev_texts = [spans_map[sid]["text"] for sid in (sl.get("evidence") or []) if sid in spans_map]
        cited_tids: List[str] = []
        if sl.get("figure") and sl["figure"].get("id") in tables_map:
            cited_tids.append(sl["figure"]["id"])
        if sl.get("table") and sl["table"].get("id") in tables_map:
            cited_tids.append(sl["table"]["id"])
        for tid in cited_tids:
            trec = tables_map[tid]
            ev_texts.append(" ".join(" ".join(r) for r in (trec.get("rows") or [])))
            for ci, hu in enumerate(trec.get("header_units") or []):
                if hu:
                    for r in trec.get("rows") or []:
                        if ci < len(r) and r[ci]:
                            ev_texts.append(f"{r[ci]}{hu}")

        extracted = lib.extract_numbers_from_text(slide_visible, apply_whitelist=True)
        kpi_joined = " ".join(rb.get("kpi_texts") or [])

        for tok in extracted:
            raw_t = tok["raw"]
            if any(lib.numbers_equivalent(raw_t, d_raw) for d_raw in declared_raws):
                continue
            if any(lib.number_matches_text(raw_t, et) for et in ev_texts):
                continue
            # Check if the number exists anywhere in the full paper/supplements
            in_paper = lib.number_matches_text(raw_t, all_paper_joined)
            if in_paper:
                soft_warnings.append(
                    {
                        "slide_index": sno,
                        "code": "UNDECLARED_NUMBER_IN_PAPER",
                        "value": raw_t,
                        "detail": f"Slide {sno} displays '{raw_t}' found elsewhere in paper but not in this slide's cited evidence[]/numbers[].",
                    }
                )
            else:
                # Quantitative metric (physical/metric unit, decimal, KPI card, OR followed by metric label like '900 mAP') appearing NOWHERE in paper!
                after_win = slide_visible[tok["end"] : tok["end"] + 22]
                is_metric_labeled = bool(
                    re.match(
                        r"^\s*(?:mAP|AP\d*|BLEU|ROUGE|FID|FPS|PPL|perplexity|F1|AUC|IoU|Dice|EM|Pass@\d+|Acc(?:uracy)?|score|pts|points|epochs|params)\b",
                        after_win,
                        re.IGNORECASE,
                    )
                )
                is_strong_quant = bool(tok["unit"]) or tok["decimals"] > 0 or (raw_t in kpi_joined) or is_metric_labeled
                # Ignore tiny harmless structural integers like '1', '2', '3', '4' without units/metric labels outside KPI cards
                if not is_strong_quant and abs(tok["value"]) <= 12:
                    continue
                if is_strong_quant:
                    msg = f"Slide {sno} displays ungrounded quantitative metric '{raw_t}' not found in paper or declared derivation."
                    hard_fails.append({"slide_index": sno, "code": "UNGROUNDED_METRIC", "value": raw_t, "detail": msg})
                    repair_targets.append({"slide_no": sno, "code": "UNGROUNDED_METRIC", "hint": f"Verify '{raw_t}' against paper or declare derivation in numbers[]"})
                else:
                    soft_warnings.append(
                        {
                            "slide_index": sno,
                            "code": "UNDECLARED_NUMBER",
                            "value": raw_t,
                            "detail": f"Slide {sno} displays '{raw_t}' not found in cited evidence spans; declare in numbers[] or verify.",
                        }
                    )

    return {
        "check": "3_two_layer_numbers",
        "status": "fail" if hard_fails else ("warn" if soft_warnings else "pass"),
        "declared_verified_count": len(verified_details),
        "verification_scope": {
            "authored_verified_slides": verified_slides_scope,
            "inherited_unchanged_slides": inherited_slides_scope,
        },
        "verified_numbers": verified_details,
        "hard_fails": hard_fails,
        "soft_warnings": soft_warnings,
        "repair_targets": repair_targets,
    }


def check_4_figures_and_tables(
    slides: List[Dict[str, Any]],
    readback_by_idx: Dict[int, Dict[str, Any]],
    figures_map: Dict[str, Dict[str, Any]],
    tables_map: Dict[str, Any],
    spans_map: Dict[str, Dict[str, Any]],
    layout_report: Dict[str, Any],
    starting_deck_map: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    hard_fails: List[Dict[str, Any]] = []
    soft_warnings: List[Dict[str, Any]] = []
    repair_targets: List[Dict[str, Any]] = []

    known_fig_nums = {str(f["number"]).lower() for f in figures_map.values() if f["kind"] == "figure"}
    known_tab_nums = {str(f["number"]).lower() for f in figures_map.values() if f["kind"] == "table"} | {
        str(t["number"]).lower() for t in tables_map.values()
    }
    all_source_texts = [sp["text"] for sp in spans_map.values()]
    if starting_deck_map:
        for s in starting_deck_map.get("slides") or []:
            all_source_texts.append(str(s.get("title") or ""))
            for el in s.get("elements") or []:
                all_source_texts.append(str(el.get("full_text") or el.get("text_preview") or ""))
    all_paper_text = "\n".join(all_source_texts)
    layout_by_idx = {r["slide_index"]: r for r in (layout_report.get("slides") or [])}

    for sl in slides:
        sno = sl["slide_no"]
        if sl.get("plan_status") in ("PLAN_PENDING", "KEEP_UNCHANGED"):
            continue
        rb = readback_by_idx.get(sno) or {}
        fig = sl.get("figure")
        if fig:
            fid = str(fig.get("id", ""))
            frec = figures_map.get(fid)
            if not frec:
                msg = f"Figure/Table '{fid}' does not exist in extracted visuals"
                hard_fails.append({"slide_index": sno, "code": "FIG_NOT_FOUND", "detail": msg})
                repair_targets.append({"slide_no": sno, "code": "FIG_NOT_FOUND", "hint": msg})
            else:
                rep = layout_by_idx.get(sno) or {}
                is_table_fig = frec.get("kind") == "table" or bool(sl.get("table") and sl["table"].get("id") == fid)
                if is_table_fig:
                    placed_ok = bool(rb.get("has_table") or rb.get("has_picture"))
                else:
                    # Non-table figure MUST actually have a picture in the saved PPTX (not satisfied by an unrelated table!)
                    placed_ok = bool(rb.get("has_picture"))
                if sl["role"] not in ("title", "section") and not placed_ok:
                    msg = f"Slide {sno} declared {'table' if is_table_fig else 'figure'} '{fid}' but it was not placed into saved PPTX"
                    hard_fails.append({"slide_index": sno, "code": "FIG_NOT_PLACED", "detail": msg})
                    repair_targets.append({"slide_no": sno, "code": "FIG_NOT_PLACED", "hint": msg})
                if sl["role"] == "result" and frec.get("visual_kind") == "schematic_or_architecture" and not rb.get("has_table"):
                    soft_warnings.append(
                        {
                            "slide_index": sno,
                            "code": "SCHEMATIC_ON_RESULT_SLIDE",
                            "figure_id": fid,
                            "detail": f"Result slide {sno} uses schematic/architecture figure '{fid}' without an experimental chart or native results table.",
                        }
                    )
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
                            "detail": f"Panel '{panel}' not listed in {fid} caption panels {frec['panels']}.",
                        }
                    )

        # Verify explicit Fig./Table numbers (including plurals like 'Figures 87 and 88' and invalid panels like 'Fig. 1z') in ACTUAL saved PPTX visible text!
        vis = rb.get("all_visible_text") or (sl["claim_title"] + " " + " ".join(sl.get("final_bullets") or sl.get("bullets") or []))
        figs_by_num: Dict[str, List[Dict[str, Any]]] = {}
        for fobj in figures_map.values():
            if fobj.get("kind") == "figure":
                figs_by_num.setdefault(str(fobj.get("number") or "").lower(), []).append(fobj)

        fig_refs_found: List[str] = []
        for m in re.finditer(
            r"(?:Fig(?:ure)?s?\.?|图)\s*([A-Za-z]?\d+[a-zA-Z]?(?:\s*(?:,|and|&|和|与)\s*[A-Za-z]?\d+[a-zA-Z]?)*)",
            vis,
            re.IGNORECASE,
        ):
            for tok_ref in re.findall(r"[A-Za-z]?\d+[a-zA-Z]?", m.group(1)):
                fig_refs_found.append(tok_ref)

        for raw_ref in fig_refs_found:
            num = raw_ref.lower()
            m_bn = re.match(r"^([a-z]?\d+)([a-z])?$", num)
            base_num = m_bn.group(1) if m_bn else num
            panel_ch = m_bn.group(2) if m_bn else None
            if num not in known_fig_nums and base_num not in known_fig_nums:
                if re.search(rf"(?:Fig(?:ure)?s?\.?|图)\s*{re.escape(base_num)}(?![0-9])", all_paper_text, re.IGNORECASE):
                    soft_warnings.append(
                        {
                            "slide_index": sno,
                            "code": "SOURCE_REF_UNRESOLVED",
                            "detail": f"Slide {sno} mentions Figure {raw_ref} present in source text but not extracted as an image crop.",
                        }
                    )
                else:
                    msg = f"Slide {sno} text references non-existent Figure {raw_ref} (not found in any input source)"
                    hard_fails.append({"slide_index": sno, "code": "HALLUCINATED_FIG_REF", "detail": msg})
                    repair_targets.append({"slide_no": sno, "code": "HALLUCINATED_FIG_REF", "hint": msg})
            elif panel_ch and base_num in figs_by_num:
                known_panels = {p.lower() for fobj in figs_by_num[base_num] for p in (fobj.get("panels") or [])}
                in_src_panel = bool(
                    re.search(rf"(?:Fig(?:ure)?s?\.?|图)\s*{re.escape(base_num)}\s*[\(\[]?{re.escape(panel_ch)}[\)\]]?(?![a-z0-9])", all_paper_text, re.IGNORECASE)
                )
                if known_panels and panel_ch not in known_panels and not in_src_panel:
                    msg = f"Slide {sno} references invalid panel 'Figure {raw_ref}' (known panels for Fig {base_num}: {sorted(known_panels)})"
                    hard_fails.append({"slide_index": sno, "code": "HALLUCINATED_FIG_REF", "detail": msg})
                    repair_targets.append({"slide_no": sno, "code": "HALLUCINATED_FIG_REF", "hint": msg})
                elif not known_panels and not in_src_panel:
                    soft_warnings.append(
                        {
                            "slide_index": sno,
                            "code": "PANEL_UNCONFIRMED",
                            "detail": f"Slide {sno} references panel 'Figure {raw_ref}' not confirmed in source captions or text.",
                        }
                    )

        tab_refs_found: List[str] = []
        for m in re.finditer(
            r"(?:Tab(?:le)?s?\.?|表)\s*([A-Za-z]?\d+[a-zA-Z]?(?:\s*(?:,|and|&|和|与)\s*[A-Za-z]?\d+[a-zA-Z]?)*)",
            vis,
            re.IGNORECASE,
        ):
            for tok_ref in re.findall(r"[A-Za-z]?\d+[a-zA-Z]?", m.group(1)):
                tab_refs_found.append(tok_ref)

        for raw_ref in tab_refs_found:
            num = raw_ref.lower()
            base_num = re.match(r"([a-z]?\d+)", num).group(1) if re.match(r"([a-z]?\d+)", num) else num
            if num not in known_tab_nums and base_num not in known_tab_nums:
                if re.search(rf"(?:Tab(?:le)?s?\.?|表)\s*{re.escape(base_num)}(?![0-9])", all_paper_text, re.IGNORECASE):
                    soft_warnings.append(
                        {
                            "slide_index": sno,
                            "code": "SOURCE_REF_UNRESOLVED",
                            "detail": f"Slide {sno} mentions Table {raw_ref} present in source text but not extracted into tables.json.",
                        }
                    )
                else:
                    msg = f"Slide {sno} text references non-existent Table {raw_ref} (not found in any input source)"
                    hard_fails.append({"slide_index": sno, "code": "HALLUCINATED_TAB_REF", "detail": msg})
                    repair_targets.append({"slide_no": sno, "code": "HALLUCINATED_TAB_REF", "hint": msg})

    return {
        "check": "4_figures_and_tables",
        "status": "fail" if hard_fails else ("warn" if soft_warnings else "pass"),
        "hard_fails": hard_fails,
        "soft_warnings": soft_warnings,
        "repair_targets": repair_targets,
    }


def _int_color_to_rgb(c: Any) -> Tuple[int, int, int]:
    try:
        iv = int(c)
        return ((iv >> 16) & 255, (iv >> 8) & 255, iv & 255)
    except Exception:
        return (0, 0, 0)


def check_5_render_verification(
    pdf_path: Path,
    previews_dir: Path,
    slides: List[Dict[str, Any]],
    readback_by_idx: Dict[int, Dict[str, Any]],
    layout_report: Dict[str, Any],
    template_map: Dict[str, Any],
    env_info: Dict[str, Any],
    require_pngs: bool = True,
) -> Dict[str, Any]:
    hard_fails: List[Dict[str, Any]] = []
    soft_warnings: List[Dict[str, Any]] = []
    repair_targets: List[Dict[str, Any]] = []
    pdf_fonts_seen: List[str] = []
    verified_clean_slides: Set[int] = set()

    if not pdf_path.exists():
        hard_fails.append({"code": "PDF_MISSING", "detail": f"Rendered PDF missing: {pdf_path}"})
        return {
            "check": "5_render_verification",
            "status": "fail",
            "hard_fails": hard_fails,
            "soft_warnings": soft_warnings,
            "repair_targets": repair_targets,
            "verified_clean_slides": [],
        }

    pdftotext_bin = (env_info.get("binaries") or {}).get("pdftotext") or shutil.which("pdftotext")
    pdffonts_bin = (env_info.get("binaries") or {}).get("pdffonts") or shutil.which("pdffonts")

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
                        if "no" in parts[2:6] and "yes" not in parts[2:6]:
                            if clean_f not in unembedded_fonts:
                                unembedded_fonts.append(clean_f)
        except subprocess.TimeoutExpired:
            soft_warnings.append({"code": "PDFFONTS_TIMEOUT", "detail": "pdffonts timed out during render check."})

    if unembedded_fonts:
        soft_warnings.append({"code": "FONT_NOT_EMBEDDED", "detail": f"Unembedded PDF fonts detected: {', '.join(unembedded_fonts)}"})

    for fsub in layout_report.get("font_substitutions") or []:
        if not fsub.get("metric_compatible", True):
            soft_warnings.append(
                {
                    "code": "NON_METRIC_FONT_SUB",
                    "detail": f"Font '{fsub['from']}' substituted with non-metric-compatible '{fsub['to']}'",
                }
            )

    layout_by_idx = {r["slide_index"]: r for r in (layout_report.get("slides") or [])}
    layout_map_by_idx = {lo["layout_index"]: lo for lo in (template_map.get("layouts") or [])}
    expected_slides = len(slides)
    pdf_pages = len(pdftotext_pages)

    try:
        import fitz

        has_fitz = True
    except Exception:
        has_fitz = False
        soft_warnings.append({"code": "FITZ_UNAVAILABLE", "detail": "PyMuPDF (fitz) unavailable; skipped PDF geometry/contrast inspection."})

    if has_fitz:
        try:
            doc = fitz.open(str(pdf_path))
        except Exception as exc:
            hard_fails.append({"code": "PDF_CORRUPT", "detail": f"Rendered PDF unreadable by PyMuPDF: {exc}"})
            doc = None
        if doc is not None:
            pdf_pages = len(doc)
            if pdf_pages != expected_slides:
                hard_fails.append({"code": "PDF_PAGE_COUNT_MISMATCH", "detail": f"Rendered PDF has {pdf_pages} pages, expected {expected_slides} slides"})

            for idx in range(min(pdf_pages, expected_slides)):
                sno = idx + 1
                sl = slides[idx]
                rb = readback_by_idx.get(sno) or {}
                page = doc[idx]
                pw, ph = float(page.rect.width), float(page.rect.height)
                rep = layout_by_idx.get(sno) or {}
                lo_meta = layout_map_by_idx.get(rep.get("layout_index")) or {}
                bg_hex = lo_meta.get("bg_hex") or (template_map.get("palette") or {}).get("bg_hex") or "#FFFFFF"
                bg_rgb = lib.hex_to_rgb(bg_hex, (255, 255, 255))
                slide_had_issue = False

                page_text = page.get_text("text").strip()
                if not page_text and not page.get_images() and not page.get_drawings():
                    hard_fails.append({"slide_index": sno, "code": "BLANK_SLIDE", "detail": f"Rendered slide {sno} is blank"})
                    repair_targets.append({"slide_no": sno, "code": "BLANK_SLIDE", "hint": "Slide rendered blank"})
                    continue

                extract_src = pdftotext_pages[idx] if idx < len(pdftotext_pages) else page_text
                extract_clean = re.sub(r"\s+", "", extract_src).lower()

                expected_title = rb.get("title") or sl.get("rendered_title") or sl["claim_title"]
                if expected_title.rstrip().endswith(("...", "…")) and not sl["claim_title"].rstrip().endswith(("...", "…")):
                    slide_had_issue = True
                    repair_targets.append({"slide_no": sno, "code": "TITLE_TRUNCATED", "hint": f"Slide {sno} title was truncated with ellipsis; rewrite concisely."})
                title_tokens = [t for t in re.findall(r"[\u4e00-\u9fff]{2,}|[a-z0-9]{2,}", expected_title.lower())]
                if title_tokens:
                    thit = sum(1 for t in title_tokens if t in extract_clean) / len(title_tokens)
                    if thit < 0.78:
                        slide_had_issue = True
                        hard_fails.append(
                            {
                                "slide_index": sno,
                                "code": "TITLE_NOT_IN_PDF",
                                "detail": f"Slide {sno} title missing/corrupted in rendered PDF (token hit={thit:.2f}).",
                            }
                        )
                        repair_targets.append({"slide_no": sno, "code": "TITLE_NOT_IN_PDF", "hint": "Check title text/font encoding"})

                if sl.get("plan_status") not in ("PLAN_PENDING", "KEEP_UNCHANGED") and sl["role"] not in ("title", "section"):
                    key_texts = list(rb.get("body_texts") or []) + list(rb.get("kpi_texts") or []) + list(rb.get("takeaway_texts") or [])
                    for tbl in rb.get("tables") or []:
                        for r in tbl:
                            key_texts.append(" ".join(r))
                    if key_texts:
                        k_tokens = [t for kt in key_texts for t in re.findall(r"[\u4e00-\u9fff]{2,}|[a-z0-9]{3,}", kt.lower())]
                        if k_tokens:
                            khit = sum(1 for t in k_tokens if t in extract_clean) / len(k_tokens)
                            if khit < 0.70:
                                slide_had_issue = True
                                hard_fails.append(
                                    {
                                        "slide_index": sno,
                                        "code": "CONTENT_MISSING_IN_PDF",
                                        "detail": f"Slide {sno} visible content/table/KPI largely missing in rendered PDF (hit={khit:.2f}).",
                                    }
                                )
                                repair_targets.append({"slide_no": sno, "code": "CONTENT_MISSING_IN_PDF", "hint": "Verify body/table/KPI rendering and fonts"})

                ph_boxes: Dict[str, List[Tuple[float, float, float, float]]] = {"title": [], "body": [], "footnote": [], "takeaway": []}
                for pu in rep.get("placeholders_used") or []:
                    box = pu.get("box_in")
                    rkey = pu.get("role")
                    if box and len(box) == 4 and rkey in ph_boxes:
                        x0, y0, w, h = [v * 72.0 for v in box]
                        ph_boxes[rkey].append((x0, y0, x0 + w, y0 + h))

                fig_rect: Optional[Tuple[float, float, float, float]] = None
                fp = rep.get("figure_placement")
                if fp and not fp.get("native_table") and all(k in fp for k in ("left_in", "top_in", "width_in", "height_in")):
                    fx0 = float(fp["left_in"]) * 72.0
                    fy0 = float(fp["top_in"]) * 72.0
                    fig_rect = (fx0, fy0, fx0 + float(fp["width_in"]) * 72.0, fy0 + float(fp["height_in"]) * 72.0)

                pdict = page.get_text("dict")
                out_of_page = False
                body_overflow_box = False
                text_overlaps_figure = False
                low_contrast_spans = 0
                total_main_spans = 0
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
                            in_foot = (
                                any(bx0 - 6 <= cx <= bx1 + 6 and by0 - 8 <= cy <= by1 + 8 for (bx0, by0, bx1, by1) in ph_boxes["footnote"])
                                or (y0 >= ph - 46.0 and sz <= 11.5)
                            )
                            in_body = (not in_foot) and any(
                                bx0 - 6 <= cx <= bx1 + 6 and by0 - 6 <= cy <= by1 + 6 for (bx0, by0, bx1, by1) in ph_boxes["body"]
                            )

                            if (in_title or (in_body and not rep.get("has_native_table"))) and sz >= 11.0:
                                total_main_spans += 1
                                sp_rgb = _int_color_to_rgb(sp.get("color", 0))
                                if lib.contrast_ratio(sp_rgb, bg_rgb) < 2.6:
                                    low_contrast_spans += 1

                            if in_title and not in_foot:
                                min_title_seen = sz if min_title_seen is None else min(min_title_seen, sz)
                            elif in_foot:
                                min_foot_seen = sz if min_foot_seen is None else min(min_foot_seen, sz)
                            elif in_body and not in_title:
                                min_body_seen = sz if min_body_seen is None else min(min_body_seen, sz)
                                for (bx0, by0, bx1, by1) in ph_boxes["body"]:
                                    if bx0 - 8 <= cx <= bx1 + 8 and y1 > by1 + 10.0:
                                        body_overflow_box = True
                                if fig_rect is not None:
                                    ox = max(0.0, min(x1, fig_rect[2]) - max(x0, fig_rect[0]))
                                    oy = max(0.0, min(y1, fig_rect[3]) - max(y0, fig_rect[1]))
                                    if ox > 12.0 and oy > 6.0:
                                        text_overlaps_figure = True

                if out_of_page:
                    slide_had_issue = True
                    repair_targets.append({"slide_no": sno, "code": "OVERFLOW", "hint": f"Slide {sno} rendered text crosses page boundary."})
                    soft_warnings.append({"slide_index": sno, "code": "OVERFLOW_PAGE_EDGE", "detail": f"Slide {sno} text crosses page edge in rendered PDF."})
                if body_overflow_box:
                    slide_had_issue = True
                    repair_targets.append({"slide_no": sno, "code": "OVERFLOW", "hint": f"Slide {sno} rendered body text overflows box height; trim bullets."})
                if text_overlaps_figure:
                    slide_had_issue = True
                    repair_targets.append({"slide_no": sno, "code": "OVERFLOW", "hint": f"Slide {sno} rendered body text overlaps figure region."})
                if total_main_spans >= 2 and (low_contrast_spans / total_main_spans) > 0.35:
                    slide_had_issue = True
                    soft_warnings.append(
                        {
                            "slide_index": sno,
                            "code": "LOW_CONTRAST",
                            "detail": f"Slide {sno} has low text contrast against canvas background {bg_hex} ({low_contrast_spans}/{total_main_spans} spans).",
                        }
                    )
                if min_title_seen is not None and min_title_seen < lib.FONT_MIN_PT["title"] - 0.8:
                    slide_had_issue = True
                    repair_targets.append({"slide_no": sno, "code": "OVERFLOW", "hint": f"Slide {sno} rendered title font {min_title_seen:.1f}pt < 20pt floor."})
                if min_body_seen is not None and min_body_seen < lib.FONT_MIN_PT["body"] - 0.8:
                    slide_had_issue = True
                    repair_targets.append({"slide_no": sno, "code": "OVERFLOW", "hint": f"Slide {sno} rendered body font {min_body_seen:.1f}pt < 12pt floor."})
                if min_foot_seen is not None and min_foot_seen < lib.FONT_MIN_PT["footnote"] - 0.8:
                    soft_warnings.append({"slide_index": sno, "code": "FOOTNOTE_FONT_SMALL", "detail": f"Slide {sno} footnote font {min_foot_seen:.1f}pt < 10pt."})

                if not slide_had_issue:
                    verified_clean_slides.add(sno)

            doc.close()

    pngs = sorted(previews_dir.glob("slide_*.png")) if previews_dir.exists() else []
    if require_pngs:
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
            hard_fails.append({"code": "PREVIEW_PNG_MISMATCH", "detail": f"Found {len(pngs)}/{expected_slides} preview PNGs on disk (missing: {miss_str})"})

    return {
        "check": "5_render_verification",
        "status": "fail" if hard_fails else ("warn" if (soft_warnings or repair_targets) else "pass"),
        "pdf_pages": pdf_pages,
        "preview_pngs": len(pngs),
        "pdf_fonts": pdf_fonts_seen,
        "verified_clean_slides": sorted(verified_clean_slides),
        "hard_fails": hard_fails,
        "soft_warnings": soft_warnings,
        "repair_targets": repair_targets,
    }


def _extract_saved_spoken_notes(raw_notes: str) -> str:
    """Strip [Backup Q&A] section and section headers from saved PPTX notes to get spoken delivery text."""
    if not raw_notes:
        return ""
    body = re.split(r"\[(?:Backup\s+Q&A|备用问答)\]", raw_notes, maxsplit=1, flags=re.IGNORECASE)[0]
    cleaned_lines: List[str] = []
    for ln in body.splitlines():
        s = re.sub(r"^(?:Transition|Emphasis|Conditions\s*/\s*Limits|过渡|重点|条件与边界)\s*[:：]\s*", "", ln.strip(), flags=re.IGNORECASE)
        if s:
            cleaned_lines.append(s)
    return " ".join(cleaned_lines).strip()


def check_6_notes_quality(
    slides: List[Dict[str, Any]],
    readback_by_idx: Dict[int, Dict[str, Any]],
) -> Dict[str, Any]:
    soft_warnings: List[Dict[str, Any]] = []
    repair_targets: List[Dict[str, Any]] = []
    per_slide: List[Dict[str, Any]] = []

    for sl in slides:
        sno = sl["slide_no"]
        if sl.get("plan_status") in ("PLAN_PENDING", "KEEP_UNCHANGED") or sl["role"] in ("title", "section", "references"):
            continue
        rb = readback_by_idx.get(sno) or {}
        # Always verify ACTUAL saved PPTX speaker notes (not just plan JSON)!
        raw_saved_notes = str(rb.get("notes") or "").strip()
        spoken = _extract_saved_spoken_notes(raw_saved_notes)
        if not spoken:
            msg = f"Slide {sno} has empty saved speaker notes in PPTX."
            soft_warnings.append({"slide_index": sno, "code": "MISSING_NOTES", "detail": msg})
            repair_targets.append({"slide_no": sno, "code": "MISSING_NOTES", "hint": msg})
            continue
        slide_vis = rb.get("all_visible_text") or (sl["claim_title"] + " " + " ".join(sl.get("final_bullets") or sl.get("bullets") or []))
        ov = lib.compute_notes_overlap(slide_vis, spoken)
        per_slide.append({"slide_index": sno, **ov})
        if ov["max_overlap"] > 0.35:
            msg = f"Slide {sno} saved speaker notes overlap slide text ({ov['max_overlap']:.2f} > 0.35); explain rather than repeat bullets."
            soft_warnings.append({"slide_index": sno, "code": "NOTES_OVERLAP_HIGH", "overlap": ov["max_overlap"], "detail": msg})
            repair_targets.append({"slide_no": sno, "code": "NOTES_OVERLAP_HIGH", "hint": msg})
        if sl["role"] == "result":
            has_boundary_cue = bool(
                re.search(
                    r"(?:Conditions\s*/\s*Limits|条件与边界|\b(under|on|when|at\s+\d|limit|caveat|bound|baseline|compar|versus|vs\.?|table|figure|chart|panel|column|row)\b|在.*条件下|相比|基线|局限|边界|表|图)",
                    raw_saved_notes,
                    re.IGNORECASE,
                )
            )
            if len(spoken) < 45 or not has_boundary_cue:
                msg = f"Result slide {sno} saved speaker notes should clearly explain where to look, comparator baseline, and boundary conditions."
                soft_warnings.append({"slide_index": sno, "code": "RESULT_NOTES_THIN", "detail": msg})

    return {
        "check": "6_notes_overlap",
        "status": "warn" if soft_warnings else "pass",
        "hard_fails": [],
        "soft_warnings": soft_warnings,
        "repair_targets": repair_targets,
        "per_slide_overlap": per_slide,
    }


def check_7_storyline_and_pacing(
    slides: List[Dict[str, Any]],
    constraints: Dict[str, Any],
    has_pending: bool,
    edit_mode: bool = False,
    readback_by_idx: Optional[Dict[int, Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    hard_fails: List[Dict[str, Any]] = []
    soft_warnings: List[Dict[str, Any]] = []
    repair_targets: List[Dict[str, Any]] = []
    rb_map = readback_by_idx or {}

    roles_covered: Set[str] = set()
    for sl in slides:
        roles_covered.add(sl["role"])
        for c in sl.get("covers") or []:
            cl = str(c).strip().lower()
            if sl["role"] == "title" and cl in lib.CORE_ROLES:
                if not (sl.get("highlights") or sl.get("bullets")):
                    continue
            roles_covered.add(cl)

    missing_core = [r for r in lib.CORE_ROLES if r not in roles_covered]

    if missing_core and len(slides) <= 5:
        all_txt = " ".join(
            sl.get("claim_title", "")
            + " "
            + " ".join(sl.get("bullets") or [])
            + " "
            + str(sl.get("takeaway") or "")
            + " "
            + str((rb_map.get(sl["slide_no"]) or {}).get("notes") or "")
            for sl in slides
        )
        if "limitation" in missing_core and re.search(r"\b(limitation|caveat|future\s+work|boundary|weakness|trade[\-\s]?off)\b|局限|不足|边界|限制", all_txt, re.IGNORECASE):
            missing_core.remove("limitation")

    if missing_core and not edit_mode:
        msg = f"Missing core storyline role(s): {', '.join(missing_core)} (set slide role or covers[] to include them)"
        hard_fails.append({"code": "MISSING_CORE_ROLES", "detail": msg})
        repair_targets.append({"slide_no": 1, "code": "MISSING_CORE_ROLES", "hint": msg})
    elif missing_core and edit_mode:
        soft_warnings.append(
            {
                "code": "EDIT_MODE_PARTIAL_ROLES",
                "detail": f"Targeted edit mode deck does not explicitly tag roles {missing_core}; verify if intended.",
            }
        )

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

    # Estimate speaking duration from ACTUAL saved PPTX speaker notes (not just plan JSON)!
    spoken_all: List[str] = []
    for sl in slides:
        if sl["role"] == "backup":
            continue
        rb = rb_map.get(sl["slide_no"]) or {}
        saved_spoken = _extract_saved_spoken_notes(str(rb.get("notes") or ""))
        if saved_spoken:
            spoken_all.append(saved_spoken)
    speech = lib.estimate_speech_seconds(" ".join(spoken_all))
    target_sec = float(constraints.get("duration_sec") or (float(constraints.get("duration_min") or 10.0) * 60.0))

    if not has_pending:
        if speech["estimated_seconds"] > target_sec * 1.15:
            soft_warnings.append(
                {
                    "code": "SPEECH_DURATION_OVER",
                    "estimated_seconds": speech["estimated_seconds"],
                    "target_seconds": target_sec,
                    "detail": f"Estimated talk time {speech['estimated_seconds']:.0f}s exceeds 1.15x target ({target_sec:.0f}s); tighten speaker notes.",
                }
            )
        elif target_sec >= 60.0 and speech["estimated_seconds"] < target_sec * 0.55 and not edit_mode:
            soft_warnings.append(
                {
                    "code": "SPEECH_DURATION_UNDER",
                    "estimated_seconds": speech["estimated_seconds"],
                    "target_seconds": target_sec,
                    "detail": f"Estimated talk time {speech['estimated_seconds']:.0f}s is below 55% of target ({target_sec:.0f}s); expand spoken explanation in transition/emphasis/conditions_and_limits.",
                }
            )

    return {
        "check": "7_storyline_and_pacing",
        "status": "fail" if hard_fails else ("warn" if soft_warnings else "pass"),
        "roles_covered": sorted(roles_covered),
        "missing_core_roles": missing_core,
        "slide_count": n,
        "speech_estimate": speech,
        "target_duration_sec": target_sec,
        "hard_fails": hard_fails,
        "soft_warnings": soft_warnings,
        "repair_targets": repair_targets,
    }


# ---------------------------------------------------------------------------
# Strict Result Assembly & Protected System Fields
# ---------------------------------------------------------------------------


def _infer_generated_field_kind(fname: str, field_descs: Dict[str, str]) -> Optional[str]:
    """Classify contract fields whose values are authoritatively computed by the pipeline."""
    hint_text = f"{fname} {field_descs.get(fname, '')}".lower()
    if any(k in hint_text for k in ("证据映射", "evidence_map", "evidence map", "页级证据", "evidence")):
        return "evidence_map"
    if any(k in hint_text for k in ("渲染", "版本记录", "render", "version_record", "font", "preview", "导出")):
        return "render_version"
    if any(k in hint_text for k in ("讲稿", "备注", "speaker", "notes")):
        return "speaker_notes"
    if any(k in hint_text for k in ("演示文件", "可编辑", "presentation", "pptx", "slide_deck", "slide deck", "deck", "幻灯片")):
        return "editable_presentation"
    if any(k in hint_text for k in ("核验", "校验", "verify", "verification", "check")):
        return "verification"
    if any(k in hint_text for k in ("版面", "布局", "layout", "模板")):
        return "layout_report"
    if any(k in hint_text for k in ("总结", "摘要", "summary")):
        return "summary"
    return None


def _validate_and_load_result_extra(
    work_dir: Optional[Path],
    contract: Dict[str, Any],
) -> Tuple[Dict[str, Any], List[Dict[str, Any]]]:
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
    prop_schemas = contract.get("property_schemas") or {}
    forbid_extra = bool(contract.get("forbid_extra_fields"))
    # Protect ALL critical system fields, generated facts, and inline contract aliases!
    protected = {
        "case_id",
        "status",
        contract.get("status_key") or "status",
        "sources",
        "artifacts",
        "status_detail",
        "build_id",
        "paper_file",
        "total_slides",
        "slide_count",
        "edit_mode",
        "changes",
        "uncertainty",
        "pptx",
        "pptx_file",
        "pptx_filename",
        "pptx_path",
        "deck",
        "deck_path",
        "deck_file",
        "deck_summary",
        "presentation",
        "editable_presentation",
        "slides_pptx",
        "pdf",
        "pdf_file",
        "pdf_filename",
        "pdf_path",
        "previews",
        "preview_paths",
        "preview_images",
        "evidence_map",
        "slide_evidence_map",
        "evidence_map_path",
        "layout_report",
        "verification",
        "render_and_version_record",
        "render_record",
        "render_report",
        "version_record",
        "speaker_notes",
        "notes",
        "slides",
        "files",
        "audience",
        "duration_minutes",
        "duration_seconds",
        "template_used",
        "template_compliance",
        "font_report",
        "key_claims",
        "limitations",
    }

    field_descs = contract.get("field_descriptions") or {}
    for ek, ev in extra_data.items():
        if ek in protected or _infer_generated_field_kind(ek, field_descs) is not None:
            invalid_errors.append({"code": "CONTRACT_FIELD_INVALID", "field": ek, "detail": f"result_extra.json cannot override pipeline-generated key '{ek}'"})
            continue
        if (forbid_extra or allowed_keys) and ek not in allowed_keys:
            invalid_errors.append({"code": "CONTRACT_FIELD_INVALID", "field": ek, "detail": f"Key '{ek}' in result_extra.json is not allowed by output_contract"})
            continue
        if ek in prop_schemas:
            sch_errs = lib.validate_schema_value(ek, ev, prop_schemas[ek])
            if sch_errs:
                invalid_errors.append({"code": "CONTRACT_FIELD_INVALID", "field": ek, "detail": "; ".join(sch_errs)})
                continue
        else:
            if ev is None or ev == "" or ev == {}:
                invalid_errors.append({"code": "CONTRACT_FIELD_INVALID", "field": ek, "detail": f"Key '{ek}' in result_extra.json must be non-empty"})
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
    pdf_rendered: bool,
    png_rendered: bool,
    output_dir: Path,
    work_dir: Optional[Path] = None,
) -> Tuple[Dict[str, Any], Optional[Dict[str, Any]], List[str]]:
    contract = meta["contract"]
    paper = meta["paper"]
    mapped_status = lib.map_contract_status(case_status, contract["status_values"])
    rendered = bool(pdf_rendered and png_rendered)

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
            code = item.get("code", "")
            if "figure" in cname or "FIG" in code or "CROP" in code or "SOURCE_REF" in code:
                unc["figures"].append(msg)
            elif "number" in cname or "NUMBER" in code or "DERIV" in code or "ATTRIBUTION" in code or "METRIC" in code or "VALUE_KIND" in code:
                unc["numbers"].append(msg)
            elif "render" in cname or "OVERFLOW" in code or "FONT" in code or "CONTRAST" in code:
                unc["layout"].append(msg)
            else:
                unc["content"].append(msg)
    if deck_state.get("pending_slides"):
        unc["content"].append(f"Slides awaiting detailed plan (PLAN_PENDING): {deck_state['pending_slides']}")
    if not pdf_rendered:
        unc["layout"].append("PDF rendering skipped or unavailable.")
    elif not png_rendered:
        unc["layout"].append("PDF exported, but PNG preview rendering skipped or unavailable.")

    previews_dir = output_dir / "previews"
    actual_preview_paths = (
        [f"previews/{p.name}" for p in sorted(previews_dir.glob("slide_*.png"))]
        if (png_rendered and previews_dir.exists())
        else []
    )
    pdf_exists = bool(pdf_rendered and (output_dir / contract["pdf_filename"]).exists())

    artifacts: Dict[str, Any] = {
        "pptx": contract["pptx_filename"],
        "pdf": contract["pdf_filename"] if pdf_exists else None,
        "previews": actual_preview_paths,
        "evidence_map": "evidence_map.json",
        "layout_report": "layout_report.json",
        "verification": "verification.json",
    }
    if (output_dir / "before_after_diff.json").exists():
        artifacts["before_after_diff"] = "before_after_diff.json"

    status_detail = {
        "build_id": deck_state.get("build_id"),
        "task_mode": deck_state.get("task_mode", "create_from_template"),
        "case_status": case_status,
        "parse_status": paper.get("parse_status", "ok"),
        "edit_mode": bool(deck_state.get("edit_mode")),
        "rendered": rendered,
        "pdf_rendered": pdf_exists,
        "png_rendered": bool(actual_preview_paths),
        "pending_slides": deck_state.get("pending_slides") or [],
        "hard_fail_count": verification["summary"]["hard_fail_count"],
        "soft_warning_count": verification["summary"]["soft_warning_count"],
        "overflow_count": verification["summary"]["overflow_count"],
    }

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

    valid_extra, _ = _validate_and_load_result_extra(work_dir, contract)
    for ek, ev in valid_extra.items():
        full_result[ek] = ev

    inline_set = set(contract.get("inline_fields") or []) | set(contract.get("required_fields") or [])
    field_descs = contract.get("field_descriptions") or {}
    c5_check = next((c for c in (verification.get("checks") or []) if c.get("check") == "5_render_verification"), {})
    constraints = meta.get("constraints") or {}

    editable_pres_payload = {
        "pptx": contract["pptx_filename"],
        "total_slides": deck_state["total_slides"],
        "template_file": layout_report.get("template_file"),
        "task_mode": deck_state.get("task_mode", "create_from_template"),
        "edit_mode": bool(deck_state.get("edit_mode")),
        "slides": [
            {
                "slide_index": s.get("slide_index", s["slide_no"]),
                "role": s["role"],
                "covers": s.get("covers") or [s["role"]],
                "claim_title": s.get("rendered_title") or s["claim_title"],
                "bullets_count": len(s.get("final_bullets") or s.get("bullets") or []),
                "figure_id": (s.get("figure") or {}).get("id"),
                "table_id": (s.get("table") or {}).get("id"),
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
        "pdf_rendered": pdf_exists,
        "png_rendered": bool(actual_preview_paths),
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
            "claim_title": s.get("rendered_title") or s["claim_title"],
            "notes": s.get("notes") or {},
        }
        for s in (deck_state.get("slides") or [])
    ]
    all_output_files = (
        [contract["pptx_filename"]]
        + ([artifacts["pdf"]] if artifacts["pdf"] else [])
        + actual_preview_paths
        + ["evidence_map.json", "layout_report.json", "verification.json", contract["result_filename"]]
    )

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
        "pdf_path": artifacts["pdf"],
        "pdf": artifacts["pdf"],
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
        "duration_seconds": constraints.get("duration_sec", 600.0),
        "template_used": layout_report.get("template_file", ""),
        "template_compliance": layout_report,
        "font_report": {"font_substitutions": layout_report.get("font_substitutions") or [], "cjk_font": layout_report.get("cjk_font"), "pdf_fonts": c5_check.get("pdf_fonts") or []},
        "key_claims": [{"slide_index": s.get("slide_index", s["slide_no"]), "role": s["role"], "claim_title": s.get("rendered_title") or s["claim_title"]} for s in (deck_state.get("slides") or [])],
        "limitations": [s.get("rendered_title") or s["claim_title"] for s in (deck_state.get("slides") or []) if "limitation" in (s.get("covers") or [s["role"]])] or unc.get("content") or [],
        "deck_summary": editable_pres_payload,
    }

    has_large_inline = False
    for fname in inline_set:
        if fname in full_result:
            continue
        if fname in inline_map:
            val_cand = inline_map[fname]
            # Respect schema type if declared (e.g., if pdf_path expects string not null, convert None->"" only if string required)
            ps = (contract.get("property_schemas") or {}).get(fname) or {}
            if val_cand is None and ps.get("type") == "string":
                val_cand = ""
            full_result[fname] = val_cand
            if fname in ("evidence_map", "slide_evidence_map", "layout_report", "verification", "slides", "speaker_notes", "template_compliance"):
                has_large_inline = True
            continue
        gen_kind = _infer_generated_field_kind(fname, field_descs)
        if gen_kind == "evidence_map":
            full_result[fname] = evidence_map
            has_large_inline = True
        elif gen_kind == "render_version":
            full_result[fname] = render_version_payload
        elif gen_kind == "speaker_notes":
            full_result[fname] = speaker_notes_payload
            has_large_inline = True
        elif gen_kind == "editable_presentation":
            full_result[fname] = editable_pres_payload
        elif gen_kind == "verification":
            full_result[fname] = verification
            has_large_inline = True
        elif gen_kind == "layout_report":
            full_result[fname] = layout_report
            has_large_inline = True
        elif gen_kind == "summary":
            full_result[fname] = f"{deck_state['total_slides']} slides generated from {paper['file']} ({contract['pptx_filename']})"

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

    strict_or_full, audit_obj, schema_issues = lib.serialize_contract_result(full_result, contract)
    return strict_or_full, audit_obj, schema_issues


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------


def main() -> None:
    defaults = lib.default_paths()
    parser = argparse.ArgumentParser(description="Render PPTX previews, run 7 verification checks, and finalize result.json.")
    parser.add_argument("--work-dir", type=Path, default=defaults["work_dir"])
    parser.add_argument("--output-dir", type=Path, default=defaults["output_dir"])
    parser.add_argument("--no-render", action="store_true", help="Skip LibreOffice/pdftoppm rendering (fast check after part1).")
    parser.add_argument("--final", action="store_true", help="Instant honest finalization using current verified disk artifacts (NEVER reruns 180s render).")
    args = parser.parse_args()

    work_dir: Path = args.work_dir
    output_dir: Path = args.output_dir
    output_dir.mkdir(parents=True, exist_ok=True)

    meta = lib.read_json(work_dir / "prepare_meta.json")
    env_info = lib.read_json(work_dir / "env.json", {})
    deck_state = lib.read_json(work_dir / "deck_state.json")
    template_map = lib.read_json(work_dir / "template_map.json", {})
    starting_deck_map = lib.read_json(work_dir / "starting_deck_map.json")

    if not meta:
        lib.emit_error("INPUT_UNREADABLE", "prepare_meta.json missing; run prepare.py first.")

    if not deck_state:
        if args.final:
            contract = meta["contract"]
            mapped = lib.map_contract_status("incomplete", contract["status_values"])
            base = {
                "case_id": meta["case_id"],
                contract["status_key"]: mapped,
                "status_detail": {"build_id": None, "case_status": "incomplete", "parse_status": meta["paper"].get("parse_status", "ok"), "rendered": False, "pdf_rendered": False, "png_rendered": False},
                "sources": [],
                "changes": [],
                "uncertainty": {"extraction": meta.get("parse_warnings") or [], "figures": [], "numbers": [], "layout": ["Finalized before build.py completed."], "content": ["Finalized before build.py completed."]},
                "artifacts": {},
            }
            if contract["status_key"] != "status":
                base["status"] = mapped
            res_obj, aud_obj, pre_schema_issues = lib.serialize_contract_result(base, contract)
            if pre_schema_issues:
                base["uncertainty"]["content"].extend([f"schema: {s}" for s in pre_schema_issues])
                res_obj, aud_obj, _ = lib.serialize_contract_result(base, contract)
            lib.atomic_write_json(output_dir / contract["result_filename"], res_obj)
            if aud_obj is not None:
                lib.atomic_write_json(output_dir / "audit.json", aud_obj)
            lib.emit_ok({"step": "finish", "case_status": "incomplete", "pdf_rendered": False, "png_rendered": False, "schema_issues": pre_schema_issues, "repair_targets": [], "elapsed": lib.clock_elapsed(work_dir), "next": "final"})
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

    # Post-save PPTX read-back (safe against corrupt PPTX so structured result.json is always emitted!)
    readback_slides: List[Dict[str, Any]] = []
    if pptx_path.exists():
        try:
            readback_slides = lib.read_back_pptx_slides(pptx_path)
        except Exception:
            readback_slides = []
    readback_by_idx = {r["slide_index"]: r for r in readback_slides}

    # Step A: Render state machine — --final NEVER spawns LibreOffice/pdftoppm/pdftotext/pdffonts!
    pdf_rendered = False
    png_rendered = False
    preview_paths: List[str] = []
    render_warns: List[str] = []
    fatal_render_code: Optional[str] = None
    reused_c5: Optional[Dict[str, Any]] = None
    renderer_missing = not bool(env_info.get("pdf_render_available", True))

    if args.final:
        # Consume saved verification state from THIS build_id with ZERO subprocesses!
        prev_ver = lib.read_json(output_dir / "verification.json")
        if prev_ver and prev_ver.get("build_id") and prev_ver.get("build_id") == deck_state.get("build_id"):
            prev_c5 = next((c for c in (prev_ver.get("checks") or []) if c.get("check") == "5_render_verification"), None)
            if prev_c5 and prev_c5.get("status") != "skipped":
                reused_c5 = prev_c5
                pdf_rendered = bool(prev_ver.get("pdf_rendered")) and pdf_path.exists()
                existing_pngs = sorted(previews_dir.glob("slide_*.png")) if previews_dir.exists() else []
                png_rendered = bool(prev_ver.get("png_rendered")) and len(existing_pngs) == len(slides) and len(existing_pngs) > 0
                preview_paths = [f"previews/{p.name}" for p in existing_pngs] if png_rendered else []
    elif not args.no_render:
        if renderer_missing:
            render_warns.append("LibreOffice (soffice) unavailable in environment; PDF/PNG rendering skipped.")
        else:
            pdf_rendered, png_rendered, preview_paths, render_warns, fatal_render_code = render_deck(
                pptx_path=pptx_path,
                pdf_path=pdf_path,
                previews_dir=previews_dir,
                work_dir=work_dir,
                env_info=env_info,
            )

    rendered = bool(pdf_rendered and png_rendered)

    # Step B: Execute 7 Verification Checks against REAL post-save PPTX read-back!
    c1 = check_1_contract_and_pptx(pptx_path, meta, deck_state, layout_report, evidence_map)
    c2 = check_2_evidence_coverage(slides, spans_map)
    c3 = check_3_two_layer_numbers(slides, readback_by_idx, spans_map, tables_map, meta.get("paper") or {})
    c4 = check_4_figures_and_tables(slides, readback_by_idx, figures_map, tables_map, spans_map, layout_report, starting_deck_map)

    if reused_c5 is not None:
        c5 = reused_c5
    elif args.no_render or args.final or renderer_missing:
        c5 = {
            "check": "5_render_verification",
            "status": "skipped",
            "detail": (
                "Skipped via --no-render"
                if args.no_render
                else ("LibreOffice renderer unavailable" if renderer_missing else "Finalized without prior verified render (--final instant mode)")
            ),
            "pdf_pages": 0,
            "preview_pngs": len(preview_paths),
            "verified_clean_slides": [],
            "hard_fails": [],
            "soft_warnings": [{"code": "RENDER_WARN", "detail": rw} for rw in render_warns],
            "repair_targets": [],
        }
    else:
        c5 = check_5_render_verification(
            pdf_path=pdf_path,
            previews_dir=previews_dir,
            slides=slides,
            readback_by_idx=readback_by_idx,
            layout_report=layout_report,
            template_map=template_map,
            env_info=env_info,
            require_pngs=png_rendered or bool(env_info.get("png_render_available", True)),
        )
        for rw in render_warns:
            c5["soft_warnings"].append({"code": "RENDER_WARN", "detail": rw})

    c6 = check_6_notes_quality(slides, readback_by_idx)
    c7 = check_7_storyline_and_pacing(
        slides,
        meta.get("constraints") or {},
        has_pending=has_pending,
        edit_mode=bool(deck_state.get("edit_mode")),
        readback_by_idx=readback_by_idx,
    )

    checks = [c1, c2, c3, c4, c5, c6, c7]

    _, extra_errs = _validate_and_load_result_extra(work_dir, contract)
    for ee in extra_errs:
        c1["hard_fails"].append(ee)
        c1["status"] = "fail"
        c1.setdefault("repair_targets", []).append({"slide_no": 1, "code": "CONTRACT_FIELD_INVALID", "hint": ee["detail"]})

    all_hard: List[Dict[str, Any]] = []
    all_soft: List[Dict[str, Any]] = []
    repair_targets: List[Dict[str, Any]] = []
    seen_rt: Set[Tuple[int, str, str]] = set()

    def _add_rt(sno: int, code: str, hint: str) -> None:
        key = (int(sno), str(code), str(hint))
        if key not in seen_rt:
            seen_rt.add(key)
            repair_targets.append({"slide_no": int(sno), "code": str(code), "hint": str(hint)})

    verified_clean_slides = set(c5.get("verified_clean_slides") or [])
    fitz_checked = pdf_rendered and c5.get("status") != "skipped" and not any(
        w.get("code") == "FITZ_UNAVAILABLE" for w in (c5.get("soft_warnings") or [])
    )

    for ov in layout_report.get("overflows") or []:
        sno_ov = int(ov.get("slide_no", 1))
        elem_ov = ov.get("element", "")
        # ONLY clear heuristic body overflow if the slide actually passed full fitz geometry + completeness verification!
        if fitz_checked and elem_ov == "body" and sno_ov in verified_clean_slides:
            all_soft.append(
                {
                    "slide_index": sno_ov,
                    "code": "HEURISTIC_OVERFLOW_RENDER_OK",
                    "detail": f"Slide {sno_ov} heuristic body overflow cleared after passing full fitz bbox & completeness check.",
                }
            )
            continue
        _add_rt(sno_ov, ov.get("code", "OVERFLOW"), ov.get("hint", "Text overflows placeholder"))

    for chk in checks:
        all_hard.extend(chk.get("hard_fails") or [])
        all_soft.extend(chk.get("soft_warnings") or [])
        for rt in chk.get("repair_targets") or []:
            _add_rt(rt.get("slide_no", 1), rt.get("code", "REPAIR"), rt.get("hint", ""))

    # Enrich evidence_map.json with verified readback status per slide
    ev_slides = evidence_map.get("slides") or []
    hard_slides = {int(h.get("slide_index", 0)) for h in all_hard if h.get("slide_index")}
    for ev_sl in ev_slides:
        si = ev_sl.get("slide_index")
        rb = readback_by_idx.get(si) or {}
        ev_sl["pptx_verified"] = (si not in hard_slides) and bool(rb.get("title") or rb.get("all_visible_text"))
        if rb.get("tables"):
            ev_sl["visible_table_rows"] = len(rb["tables"][0])
        if rb.get("kpi_texts"):
            ev_sl["visible_kpi_cards"] = rb["kpi_texts"]
    lib.atomic_write_json(output_dir / "evidence_map.json", evidence_map)

    has_hard_fail = len(all_hard) > 0
    has_blocking_layout = any(rt["code"] in ("OVERFLOW", "TITLE_TOO_LONG", "TITLE_TRUNCATED") for rt in repair_targets)
    has_any_repair = len(repair_targets) > 0
    elapsed = lib.clock_elapsed(work_dir)
    render_available = bool(env_info.get("png_render_available", True))

    if has_hard_fail or has_pending or (not rendered) or has_blocking_layout:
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
        next_action = "render" if render_available else "final"
    else:
        next_action = "done"

    verification = {
        "case_id": meta["case_id"],
        "build_id": deck_state.get("build_id"),
        "case_status": case_status,
        "rendered": rendered,
        "pdf_rendered": pdf_rendered,
        "png_rendered": png_rendered,
        "elapsed_seconds": elapsed,
        "summary": {
            "hard_fail_count": len(all_hard),
            "soft_warning_count": len(all_soft),
            "overflow_count": sum(1 for rt in repair_targets if rt["code"] in ("OVERFLOW", "TITLE_TOO_LONG", "TITLE_TRUNCATED")),
            "pending_slide_count": len(pending_slides),
        },
        "repair_targets": repair_targets,
        "checks": checks,
    }
    lib.atomic_write_json(output_dir / "verification.json", verification)

    result_obj, audit_obj, schema_issues = build_result_and_audit(
        meta=meta,
        deck_state=deck_state,
        evidence_map=evidence_map,
        layout_report=layout_report,
        verification=verification,
        spans_map=spans_map,
        figures_map=figures_map,
        case_status=case_status,
        pdf_rendered=pdf_rendered,
        png_rendered=png_rendered,
        output_dir=output_dir,
        work_dir=work_dir,
    )

    # Check 1 contract completeness & schema enforcement (allow legal empty arrays [] & explicitly nullable null!)
    prop_schemas = contract.get("property_schemas") or {}
    allow_empty_fields = {"changes", "uncertainty", "warnings", "previews", "errors"}

    def _is_illegally_empty(rf: str, v: Any) -> bool:
        ps = prop_schemas.get(rf) or {}
        if v is None:
            t = ps.get("type")
            if ps.get("nullable") is True or t == "null" or (isinstance(t, list) and "null" in t):
                return False
            return True
        if isinstance(v, list):
            # Legal empty array is permitted when schema declares array (including ['array', 'null']), unless minItems >= 1
            t = ps.get("type")
            is_arr_schema = (t == "array") or (isinstance(t, list) and "array" in t)
            if is_arr_schema or rf in allow_empty_fields:
                min_i = int(ps.get("minItems") or 0)
                return len(v) < min_i
            return len(v) == 0
        if v == "" or v == {}:
            return rf not in allow_empty_fields
        return False

    missing_req = [rf for rf in (contract.get("required_fields") or []) if rf not in result_obj]
    empty_req = [rf for rf in (contract.get("required_fields") or []) if rf in result_obj and _is_illegally_empty(rf, result_obj[rf])]

    if missing_req or empty_req or schema_issues:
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
        for si in schema_issues:
            c1["hard_fails"].append({"code": "CONTRACT_SCHEMA_VIOLATION", "detail": si})
            all_hard.append({"code": "CONTRACT_SCHEMA_VIOLATION", "detail": si})
            _add_rt(1, "CONTRACT_SCHEMA_VIOLATION", si)
        c1["status"] = "fail"
        case_status = "incomplete"
        if not args.final:
            next_action = "repair"
        verification["case_status"] = case_status
        verification["summary"]["hard_fail_count"] = len(all_hard)
        verification["repair_targets"] = repair_targets
        lib.atomic_write_json(output_dir / "verification.json", verification)
        result_obj, audit_obj, _ = build_result_and_audit(
            meta=meta,
            deck_state=deck_state,
            evidence_map=evidence_map,
            layout_report=layout_report,
            verification=verification,
            spans_map=spans_map,
            figures_map=figures_map,
            case_status=case_status,
            pdf_rendered=pdf_rendered,
            png_rendered=png_rendered,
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
            "pdf_rendered": pdf_rendered,
            "png_rendered": png_rendered,
            "hard_fails": len(all_hard),
            "soft_warnings": len(all_soft),
            "repair_targets": repair_targets[:12],
            "elapsed": elapsed,
            "next": next_action,
        }
    )


if __name__ == "__main__":
    main()
