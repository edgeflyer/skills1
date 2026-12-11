#!/usr/bin/env python3
"""Command 1: Multi-source discovery, target template contract extraction,
Mode A lossless source-deck extraction, Mode B/C paper extraction, and honest
incomplete result.json skeleton.
"""

from __future__ import annotations

import csv
import io
import json
import os
import re
import shutil
import subprocess
import sys
import time
import uuid
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from template_ooxml import (
    atomic_write_bytes,
    atomic_write_json,
    atomic_write_text,
    clean_pdf_text,
    create_minimal_template_zip_stdlib,
    default_paths,
    emit_error,
    emit_ok,
    extract_header_unit,
    extract_source_deck_full,
    has_python_pptx,
    parse_output_contract,
    parse_template_contract_stdlib,
    read_image_size,
    read_json,
    segment_sentences,
    serialize_contract_result,
)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

PAPER_EXTS = {".pdf", ".md", ".txt", ".tex", ".docx"}
TABLE_EXTS = {".csv", ".tsv"}
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".gif", ".bmp"}
DECK_EXTS = {".pptx", ".potx"}


_PRESERVE_PLAN_FILES = {"adapt_plan.json", "storyline.json", "result_extra.json", "plan.json"}


def _clean_work_dir(work_dir: Path) -> None:
    """Clean stale work artifacts while preserving Agent-authored plan files."""
    work_dir.mkdir(parents=True, exist_ok=True)
    for child in list(work_dir.iterdir()):
        if child.is_file() and (child.name in _PRESERVE_PLAN_FILES or re.fullmatch(r"part\d+\.json", child.name)):
            continue
        try:
            if child.is_dir() and not child.is_symlink():
                shutil.rmtree(child)
            else:
                child.unlink()
        except Exception:
            pass


def _clean_stale_output_dir(output_dir: Path) -> None:
    """Clean stale artifacts in /app/output at the start of prepare.py."""
    output_dir.mkdir(parents=True, exist_ok=True)
    for child in list(output_dir.iterdir()):
        try:
            if child.is_dir() and not child.is_symlink():
                shutil.rmtree(child)
            else:
                child.unlink()
        except Exception:
            pass


def _discover_input_files(input_dir: Path) -> List[Tuple[str, Path]]:
    found: List[Tuple[str, Path]] = []
    if not input_dir.exists():
        return found
    for root, dirs, files in os.walk(input_dir):
        dirs[:] = sorted(d for d in dirs if not d.startswith(".") and d != "__pycache__")
        for fn in sorted(files):
            if fn.startswith("."):
                continue
            p = Path(root) / fn
            rel = p.relative_to(input_dir).as_posix()
            found.append((rel, p))
    return found


def _resolve_case_path(input_dir: Path, raw: Any) -> Optional[Tuple[str, Path]]:
    if isinstance(raw, dict):
        raw = raw.get("path") or raw.get("file") or raw.get("filepath") or ""
    if not isinstance(raw, str) or not raw.strip():
        return None
    s = raw.strip().replace("\\", "/")
    cands = [Path(s)]
    if s.startswith("/input/"):
        cands.append(input_dir / s[len("/input/") :])
    cands.append(input_dir / s.lstrip("/"))
    for c in cands:
        if c.exists() and c.is_file():
            try:
                rel = c.resolve().relative_to(input_dir.resolve()).as_posix()
            except Exception:
                rel = c.name
            return rel, c
    return None


def _score_deck_as_template(rel: str, path: Path) -> Tuple[int, Dict[str, Any]]:
    """Heuristic score (>0 favors target_template, <0 favors source_deck) plus deck stats."""
    low = rel.lower()
    score = 0
    if path.suffix.lower() == ".potx":
        score += 100
    if any(k in low for k in ("template", "tpl", "master", "theme", "target", "style", "模板", "母版")):
        score += 40
    if any(k in low for k in ("source", "draft", "starting", "old", "original", "deck", "slides", "talk", "原稿", "草稿", "旧")):
        score -= 40

    stats = {"slide_count": 0, "substantive_slides": 0, "tables": 0, "images": 0, "notes_slides": 0}
    try:
        tmp_dir = Path(os.environ.get("PPT_WORK_DIR", "/app/work")) / "_probe_tmp"
        ext = extract_source_deck_full(path, tmp_dir, rel)
        shutil.rmtree(tmp_dir, ignore_errors=True)
        stats["slide_count"] = ext["slide_count"]
        stats["tables"] = ext["total_tables"]
        stats["images"] = ext["total_images"]
        for sl in ext["slides"]:
            txt = (sl.get("title", "") + " " + " ".join(sl.get("bullets", []))).strip()
            is_placeholder_sample = bool(re.search(r"click to (?:add|edit)|sample title|placeholder|lorem ipsum", txt, re.IGNORECASE))
            if (len(txt) >= 35 and not is_placeholder_sample) or sl["tables"] or sl["images"]:
                stats["substantive_slides"] += 1
            if sl.get("speaker_notes"):
                stats["notes_slides"] += 1
    except Exception:
        pass
    return score, stats


def _classify_inputs(
    input_dir: Path,
    case_data: Dict[str, Any],
    all_files: List[Tuple[str, Path]],
) -> Dict[str, Any]:
    """Classify inputs into target_template, source_deck, paper_files, table_files, loose_images.
    Supports unified case.json manifest (dicts, lists, objects with path+role), rejects identical
    target_template/source_deck paths, never treats .potx as source_deck, and ignores task.md/README.md."""
    target_tpl: Optional[Tuple[str, Path]] = None
    source_deck: Optional[Tuple[str, Path]] = None
    input_errors: List[str] = []
    manifest_files: List[Tuple[str, Path]] = []

    # 1. Explicit top-level case.json declarations
    for k in ("target_template", "template", "template_path", "style_template", "target_template_path"):
        hit = _resolve_case_path(input_dir, case_data.get(k))
        if hit and hit[1].suffix.lower() in DECK_EXTS:
            target_tpl = hit
            break
    for k in ("source_deck", "starting_deck", "input_deck", "draft_pptx", "draft_deck", "source_pptx", "deck_path"):
        hit = _resolve_case_path(input_dir, case_data.get(k))
        if hit and hit[1].suffix.lower() in DECK_EXTS:
            if target_tpl is not None and hit[1].resolve() == target_tpl[1].resolve():
                input_errors.append(f"target_template and source_deck point to the same file: {hit[0]}")
            elif hit[1].suffix.lower() == ".potx":
                input_errors.append(f"source_deck cannot be a .potx template: {hit[0]}")
            else:
                source_deck = hit
            break

    # 1b. Unified inputs / files manifest (dict OR list of strings/objects)
    for manifest_key in ("inputs", "files", "materials", "artifacts"):
        m_obj = case_data.get(manifest_key)
        if isinstance(m_obj, dict):
            if target_tpl is None:
                for k in ("target_template", "template", "template_path", "style_template"):
                    hit = _resolve_case_path(input_dir, m_obj.get(k))
                    if hit and hit[1].suffix.lower() in DECK_EXTS:
                        target_tpl = hit
                        break
            if source_deck is None:
                for k in ("source_deck", "starting_deck", "draft_pptx", "draft_deck", "deck"):
                    hit = _resolve_case_path(input_dir, m_obj.get(k))
                    if hit and hit[1].suffix.lower() in DECK_EXTS:
                        if target_tpl is not None and hit[1].resolve() == target_tpl[1].resolve():
                            input_errors.append(f"target_template and source_deck point to the same file: {hit[0]}")
                        elif hit[1].suffix.lower() != ".potx":
                            source_deck = hit
                        break
            for mk, mv in m_obj.items():
                items = mv if isinstance(mv, list) else [mv]
                for it in items:
                    hit = _resolve_case_path(input_dir, it)
                    if hit:
                        manifest_files.append(hit)
        elif isinstance(m_obj, list):
            for it in m_obj:
                hit = _resolve_case_path(input_dir, it)
                if not hit:
                    continue
                manifest_files.append(hit)
                role_s = str(it.get("role") or it.get("kind") or it.get("type") or "").lower() if isinstance(it, dict) else ""
                if hit[1].suffix.lower() in DECK_EXTS:
                    if any(rk in role_s for rk in ("template", "tpl", "master", "target")) and target_tpl is None:
                        target_tpl = hit
                    elif any(rk in role_s for rk in ("source", "draft", "starting", "deck")) and source_deck is None:
                        if target_tpl is not None and hit[1].resolve() == target_tpl[1].resolve():
                            input_errors.append(f"target_template and source_deck point to the same file: {hit[0]}")
                        elif hit[1].suffix.lower() != ".potx":
                            source_deck = hit

    # Merge discovered + manifest files deduplicated by resolved path
    seen_res: set = set()
    merged_files: List[Tuple[str, Path]] = []
    for rel, p in all_files + manifest_files:
        rp = p.resolve()
        if rp not in seen_res:
            seen_res.add(rp)
            merged_files.append((rel, p))

    # 2. Classify remaining deck files (NEVER turn a .potx into source_deck!)
    deck_files = [(rel, p) for rel, p in merged_files if p.suffix.lower() in DECK_EXTS]
    assigned = {x[1].resolve() for x in (target_tpl, source_deck) if x is not None}
    remaining_decks = [(rel, p) for rel, p in deck_files if p.resolve() not in assigned]

    if remaining_decks:
        scored = []
        for rel, p in remaining_decks:
            sc, st = _score_deck_as_template(rel, p)
            scored.append((sc, st, rel, p))

        if target_tpl is None and source_deck is None:
            if len(scored) == 1:
                sc, st, rel, p = scored[0]
                if p.suffix.lower() == ".potx" or sc >= 0 or st["substantive_slides"] == 0:
                    target_tpl = (rel, p)
                else:
                    source_deck = (rel, p)
            else:
                scored.sort(key=lambda x: (x[0], -x[1]["substantive_slides"], -x[1]["tables"], -x[1]["notes_slides"]), reverse=True)
                target_tpl = (scored[0][2], scored[0][3])
                # Only non-.potx decks with substantive content or source-like names can be source_deck!
                others = [x for x in scored[1:] if x[3].suffix.lower() != ".potx"]
                if others:
                    others.sort(key=lambda x: (x[1]["substantive_slides"], x[1]["tables"] + x[1]["images"], x[1]["slide_count"], -x[0]), reverse=True)
                    if others[0][1]["substantive_slides"] > 0 or others[0][0] < 0:
                        source_deck = (others[0][2], others[0][3])
        elif target_tpl is None:
            scored.sort(key=lambda x: (x[0], -x[1]["substantive_slides"]), reverse=True)
            target_tpl = (scored[0][2], scored[0][3])
        elif source_deck is None:
            non_potx = [x for x in scored if x[3].suffix.lower() != ".potx"]
            if non_potx:
                non_potx.sort(key=lambda x: (x[1]["substantive_slides"], x[1]["slide_count"], -x[0]), reverse=True)
                if non_potx[0][1]["substantive_slides"] > 0 or non_potx[0][0] < 0:
                    source_deck = (non_potx[0][2], non_potx[0][3])

    # 3. Paper, table, and loose image files (NEVER treat any task.md / README.md / case.json as a paper!)
    paper_files: List[Tuple[str, Path]] = []
    table_files: List[Tuple[str, Path]] = []
    loose_images: List[Tuple[str, Path]] = []
    for rel, p in merged_files:
        bname = p.name.lower()
        if bname in ("case.json", "task.md", "readme.md"):
            continue
        ext = p.suffix.lower()
        if ext in PAPER_EXTS:
            paper_files.append((rel, p))
        elif ext in TABLE_EXTS:
            table_files.append((rel, p))
        elif ext in IMAGE_EXTS:
            loose_images.append((rel, p))

    if source_deck is not None and paper_files:
        mode = "hybrid"
    elif source_deck is not None:
        mode = "migrate"
    else:
        mode = "paper_to_template"

    return {
        "mode": mode,
        "target_template": target_tpl,
        "source_deck": source_deck,
        "paper_files": paper_files,
        "table_files": table_files,
        "loose_images": loose_images,
        "input_errors": input_errors,
    }


# ---------------------------------------------------------------------------
# Paper & Multi-Format Extraction (PDF / MD / TXT / TEX / DOCX / CSV)
# ---------------------------------------------------------------------------

_SECTION_HEADING_RE = re.compile(
    r"^(?:(?:\d+(?:\.\d+)*\.?\s+)|(?:#{1,4}\s+))?"
    r"(Abstract|Introduction|Background|Related Work|Motivation|Problem(?: Statement)?|"
    r"Method(?:ology|s)?|Approach|Architecture|System Design|Framework|"
    r"Experiment(?:s|al Setup)?|Evaluation|Results?|Main Results?|Ablation(?: Study)?|Analysis|"
    r"Discussion|Limitations?|Threats to Validity|Future Work|Conclusion(?:s)?|References|"
    r"摘要|引言|背景|相关工作|方法|系统设计|实验|结果|消融实验|分析|讨论|局限性?|结论|参考文献)\b",
    re.IGNORECASE,
)

_CAPTION_FIG_RE = re.compile(
    r"^(?:Fig(?:ure)?\.?|图)\s*([0-9]+(?:[A-Za-z]|\.[0-9]+)?)\s*(?:[:.\-–—]|(?=\s+[A-Z\u4e00-\u9fff]))\s*(.*)$",
    re.IGNORECASE,
)
_BODY_FIG_MENTION_RE = re.compile(
    r"^(?:Fig(?:ure)?\.?|图)\s*[0-9A-Za-z.]+\s+(?:shows?|illustrates?|depicts?|presents?|compares?|demonstrates?|reports?|summarizes?|is\s|are\s|was\s|were\s|展示|显示|说明|比较|给出)",
    re.IGNORECASE,
)
_CAPTION_TBL_RE = re.compile(
    r"^(?:Tab(?:le)?\.?|表)\s*([0-9]+(?:[A-Za-z]|\.[0-9]+)?)\s*(?:[:.\-–—]|(?=\s+[A-Z\u4e00-\u9fff]))\s*(.*)$",
    re.IGNORECASE,
)


def _extract_authors_and_meta(page1_text: str) -> Dict[str, Any]:
    """Extract likely title, real authors, affiliations, and year from page 1 top."""
    lines = [ln.strip() for ln in (page1_text or "").splitlines() if ln.strip()]
    top_lines: List[str] = []
    for ln in lines[:22]:
        # Recognize English section headings AND unspaced Chinese "摘要..." / "引言..."
        if re.match(r"^(?:Abstract\b|1\.?\s+Introduction\b|摘要|引言)", ln, re.IGNORECASE):
            break
        top_lines.append(ln)

    title = ""
    author_lines: List[str] = []
    affiliation_lines: List[str] = []
    year = ""

    m_yr = re.search(r"\b(20[1-3]\d)\b", "\n".join(top_lines + lines[:30]))
    if m_yr:
        year = m_yr.group(1)

    # Strict word boundaries \b on acronyms (MIT, CMU, Lab, ETH, NYU) so 'Alice Smith' never hits 'MIT'!
    affil_re = re.compile(
        r"(?:\b(?:University|Institute|Laboratory|Lab|College|School|Department|Academy|Research|"
        r"Google|Microsoft|Meta|MIT|Stanford|CMU|ETH|NYU|UCLA|Tsinghua|Peking)\b|大学|学院|研究院|实验室|@)",
        re.IGNORECASE,
    )

    for idx, ln in enumerate(top_lines):
        if idx == 0:
            title = ln.lstrip("#").strip()
            continue
        if affil_re.search(ln):
            affiliation_lines.append(ln)
        elif (
            len(ln) <= 140
            and not re.match(r"^(?:arXiv|Proceedings|Preprint|Published|Accepted|Keywords|Index Terms)", ln, re.IGNORECASE)
            and ("," in ln or " and " in ln or "、" in ln or re.search(r"[A-Z][a-z]+\s+[A-Z][a-z]+", ln) or re.search(r"[\u4e00-\u9fff]{2,4}", ln))
        ):
            if not title:
                title = ln
            else:
                author_lines.append(ln)

    return {
        "inferred_title": title[:180],
        "authors": "; ".join(author_lines[:3])[:220],
        "affiliations": "; ".join(affiliation_lines[:2])[:220],
        "year": year,
    }


def _sort_pdf_blocks_two_column(blocks: List[Tuple[Any, ...]], page_w: float) -> List[Tuple[Any, ...]]:
    """Sort PyMuPDF text blocks respecting two-column academic paper layout."""
    text_blocks = [b for b in blocks if len(b) >= 5 and isinstance(b[4], str) and b[4].strip()]
    if not text_blocks:
        return []
    mid = page_w * 0.5
    left_narrow = [b for b in text_blocks if b[2] < mid + page_w * 0.04 and (b[2] - b[0]) < page_w * 0.52]
    right_narrow = [b for b in text_blocks if b[0] > mid - page_w * 0.04 and (b[2] - b[0]) < page_w * 0.52]

    if len(left_narrow) >= 2 and len(right_narrow) >= 2:
        # Wide blocks above the column split stay first; wide blocks below stay last
        col_top = min(min(b[1] for b in left_narrow), min(b[1] for b in right_narrow))
        top_wide = sorted([b for b in text_blocks if b not in left_narrow and b not in right_narrow and b[1] < col_top + 10], key=lambda b: (b[1], b[0]))
        bot_wide = sorted([b for b in text_blocks if b not in left_narrow and b not in right_narrow and b[1] >= col_top + 10], key=lambda b: (b[1], b[0]))
        left_sorted = sorted(left_narrow, key=lambda b: (b[1], b[0]))
        right_sorted = sorted(right_narrow, key=lambda b: (b[1], b[0]))
        return top_wide + left_sorted + right_sorted + bot_wide

    return sorted(text_blocks, key=lambda b: (round(b[1], 1), round(b[0], 1)))


def _extract_pdf_with_fitz(
    pdf_path: Path,
    rel_name: str,
    fig_dir: Path,
    prefix: str,
) -> Dict[str, Any]:
    import fitz

    doc = fitz.open(str(pdf_path))
    if doc.is_encrypted:
        if not doc.authenticate(""):
            doc.close()
            return {"status": "encrypted", "source_file": rel_name, "pages": [], "figures": [], "tables": [], "meta": {}}

    pages_out: List[Dict[str, Any]] = []
    figures_out: List[Dict[str, Any]] = []
    tables_out: List[Dict[str, Any]] = []
    fig_dir.mkdir(parents=True, exist_ok=True)
    ocr_attempts = 0
    seen_fig_ids: Set[str] = set()

    for p_idx in range(len(doc)):
        page = doc[p_idx]
        p_num = p_idx + 1
        pw, ph = float(page.rect.width), float(page.rect.height)
        blocks = page.get_text("blocks")
        ordered = _sort_pdf_blocks_two_column(blocks, pw)
        page_text = "\n\n".join(b[4].strip() for b in ordered if b[4].strip())
        is_ocr = False

        # Bounded OCR fallback capped strictly by ATTEMPT count (max 5 attempts)
        if len(page_text.strip()) < 40 and ocr_attempts < 5 and shutil.which("tesseract"):
            ocr_attempts += 1
            try:
                pix = page.get_pixmap(dpi=200)
                tmp_png = fig_dir / f"_ocr_p{p_num}.png"
                pix.save(str(tmp_png))
                proc = subprocess.run(
                    ["tesseract", str(tmp_png), "stdout", "-l", "eng+chi_sim"],
                    capture_output=True, text=True, timeout=25, check=False,
                )
                tmp_png.unlink(missing_ok=True)
                if proc.returncode == 0 and len(proc.stdout.strip()) > len(page_text.strip()):
                    page_text = proc.stdout.strip()
                    is_ocr = True
            except Exception:
                pass

        pages_out.append({"page": p_num, "text": page_text, "is_ocr": is_ocr})

        # Extract figures by matching genuine captions + nearest graphic/image bbox
        caption_blocks: List[Tuple[str, str, Tuple[float, float, float, float]]] = []
        for b in ordered:
            btxt = re.sub(r"\s+", " ", b[4]).strip()
            if _BODY_FIG_MENTION_RE.match(btxt):
                continue
            m = _CAPTION_FIG_RE.match(btxt)
            if m:
                fnum = m.group(1)
                fid = f"{prefix}F{fnum}" if prefix else f"F{fnum}"
                caption_blocks.append((fid, btxt[:260], (b[0], b[1], b[2], b[3])))

        # Candidate graphic bounding boxes on this page (embedded images + vector drawings cluster)
        graphic_rects: List[Tuple[float, float, float, float]] = []
        try:
            for img_info in page.get_image_info(xrefs=True):
                bb = img_info.get("bbox")
                if bb and (bb[2] - bb[0]) >= 40 and (bb[3] - bb[1]) >= 35:
                    graphic_rects.append((float(bb[0]), float(bb[1]), float(bb[2]), float(bb[3])))
        except Exception:
            pass
        try:
            drawings = page.get_drawings()
            if drawings:
                d_rects = [d["rect"] for d in drawings if d.get("rect") and (d["rect"].width > 8 or d["rect"].height > 8)]
                # Cluster drawings near captions
                for _, _, cb in caption_blocks:
                    near = [
                        r for r in d_rects
                        if r.y1 <= cb[1] + 8 and r.y0 >= max(0.0, cb[1] - ph * 0.58)
                        and r.x1 >= cb[0] - 40 and r.x0 <= cb[2] + 40
                    ]
                    if len(near) >= 3:
                        u_x0 = min(r.x0 for r in near)
                        u_y0 = min(r.y0 for r in near)
                        u_x1 = max(r.x1 for r in near)
                        u_y1 = max(r.y1 for r in near)
                        if (u_x1 - u_x0) >= 60 and (u_y1 - u_y0) >= 45:
                            graphic_rects.append((u_x0, u_y0, u_x1, u_y1))
        except Exception:
            pass

        for fid, caption, cb in caption_blocks:
            if fid in seen_fig_ids:
                continue
            # Prefer graphic box immediately above caption (or nearest below if none above)
            best_rect = None
            best_dist = 1e9
            for gr in graphic_rects:
                # Overlap horizontally with caption or same column
                h_ov = min(gr[2], cb[2]) - max(gr[0], cb[0])
                if h_ov < -60:
                    continue
                if gr[3] <= cb[1] + 16:
                    dist = max(0.0, cb[1] - gr[3])
                    if dist < best_dist:
                        best_dist = dist
                        best_rect = gr
                elif best_rect is None and gr[1] >= cb[3] - 10:
                    dist = (gr[1] - cb[3]) + 200.0
                    if dist < best_dist:
                        best_dist = dist
                        best_rect = gr

            if best_rect is None:
                # Fallback crop: region directly above caption up to nearest previous text block
                prev_bottom = 24.0
                for b in ordered:
                    if b[3] <= cb[1] - 20 and min(b[2], cb[2]) - max(b[0], cb[0]) > 10:
                        if not _CAPTION_FIG_RE.match(b[4].strip()):
                            prev_bottom = max(prev_bottom, b[3] + 4.0)
                if cb[1] - prev_bottom >= 55:
                    best_rect = (max(12.0, cb[0] - 12.0), prev_bottom, min(pw - 12.0, cb[2] + 12.0), cb[1] - 4.0)

            if best_rect is not None:
                clip = fitz.Rect(
                    max(0.0, best_rect[0] - 4.0),
                    max(0.0, best_rect[1] - 4.0),
                    min(pw, best_rect[2] + 4.0),
                    min(ph, best_rect[3] + 4.0),
                )
                if clip.width >= 40 and clip.height >= 35:
                    out_png = fig_dir / f"{fid}.png"
                    pix = page.get_pixmap(clip=clip, dpi=180)
                    pix.save(str(out_png))
                    w_px, h_px = read_image_size(out_png)
                    seen_fig_ids.add(fid)
                    figures_out.append(
                        {
                            "id": fid,
                            "source_file": rel_name,
                            "source_page": p_num,
                            "caption": caption,
                            "image_path": str(out_png),
                            "width_px": w_px,
                            "height_px": h_px,
                            "aspect_ratio": round(w_px / max(1, h_px), 3),
                        }
                    )

        # Also extract PDF tables via fitz find_tables if available (match nearest caption above each table!)
        try:
            if hasattr(page, "find_tables"):
                tf = page.find_tables()
                tbl_captions: List[Tuple[str, str, float]] = []
                for b in ordered:
                    btxt_c = re.sub(r"\s+", " ", b[4]).strip()
                    mt = _CAPTION_TBL_RE.match(btxt_c)
                    if mt:
                        tbl_captions.append((mt.group(1), btxt_c[:220], float(b[3])))
                used_cap_idxs: set = set()
                for t_idx, tab in enumerate(tf.tables, start=1):
                    ext_rows = tab.extract()
                    cleaned_rows = [[str(c or "").replace("\n", " ").strip() for c in r] for r in ext_rows if any(str(c or "").strip() for c in r)]
                    if len(cleaned_rows) >= 2 and len(cleaned_rows[0]) >= 2:
                        t_cap = ""
                        t_num = f"{p_num}_{t_idx}"
                        tb_top = float(tab.bbox[1]) if hasattr(tab, "bbox") and tab.bbox else 0.0
                        best_ci = None
                        best_dist = 1e9
                        for ci, (cnum, ctxt, cbot) in enumerate(tbl_captions):
                            if ci in used_cap_idxs:
                                continue
                            dist = abs(tb_top - cbot) if cbot <= tb_top + 24 else abs(tb_top - cbot) + 300.0
                            if dist < best_dist:
                                best_dist = dist
                                best_ci = ci
                        if best_ci is not None:
                            used_cap_idxs.add(best_ci)
                            t_num, t_cap, _ = tbl_captions[best_ci]
                        tid = f"{prefix}T{t_num}" if prefix else f"T{t_num}"
                        headers = cleaned_rows[0]
                        rows = cleaned_rows[1:]
                        tables_out.append(
                            {
                                "table_id": tid,
                                "source_file": rel_name,
                                "source_page": p_num,
                                "caption": t_cap,
                                "headers": headers,
                                "rows": rows,
                                "col_ids": [f"c{i}" for i in range(len(headers))],
                                "row_ids": [f"r{i}" for i in range(len(rows))],
                                "header_units": [extract_header_unit(h) for h in headers],
                            }
                        )
        except Exception:
            pass

    meta = _extract_authors_and_meta(pages_out[0]["text"] if pages_out else "")
    doc.close()
    return {
        "status": "ok",
        "source_file": rel_name,
        "pages": pages_out,
        "figures": figures_out,
        "tables": tables_out,
        "meta": meta,
    }


def _extract_pdf_with_pdftotext(pdf_path: Path, rel_name: str) -> Dict[str, Any]:
    exe = shutil.which("pdftotext")
    if not exe:
        return {"status": "unreadable", "source_file": rel_name, "pages": [], "figures": [], "tables": [], "meta": {}}
    proc = subprocess.run([exe, str(pdf_path), "-"], capture_output=True, text=True, timeout=30, check=False)
    if proc.returncode != 0:
        st = "encrypted" if "encrypt" in (proc.stderr or "").lower() or "password" in (proc.stderr or "").lower() else "unreadable"
        return {"status": st, "source_file": rel_name, "pages": [], "figures": [], "tables": [], "meta": {}}
    raw_pages = proc.stdout.split("\f")
    pages = [{"page": i + 1, "text": p.strip(), "is_ocr": False} for i, p in enumerate(raw_pages) if p.strip()]
    meta = _extract_authors_and_meta(pages[0]["text"] if pages else "")
    return {
        "status": "ok",
        "source_file": rel_name,
        "pages": pages,
        "figures": [],
        "tables": [],
        "meta": meta,
        "warnings": [f"PyMuPDF unavailable: {rel_name} parsed via pdftotext fallback (embedded PDF figures/tables not cropped)."],
    }


def _extract_docx_stdlib(path: Path, rel_name: str, prefix: str) -> Dict[str, Any]:
    """Pure-stdlib DOCX text & table extractor."""
    paras: List[str] = []
    tables_out: List[Dict[str, Any]] = []
    with zipfile.ZipFile(path, "r") as zf:
        if "word/document.xml" not in zf.namelist():
            return {"status": "unreadable", "source_file": rel_name, "pages": [], "figures": [], "tables": [], "meta": {}}
        root = ET.fromstring(zf.read("word/document.xml"))
        body = root.find(f"{{{W_NS}}}body")
        if body is not None:
            for child in list(body):
                tag = child.tag.split("}", 1)[-1]
                if tag == "p":
                    txt = "".join(t.text for t in child.findall(f".//{{{W_NS}}}t") if t.text).strip()
                    if txt:
                        paras.append(txt)
                elif tag == "tbl":
                    raw_rows = []
                    for tr in child.findall(f"{{{W_NS}}}tr"):
                        row = []
                        for tc in tr.findall(f"{{{W_NS}}}tc"):
                            cell = " ".join(t.text.strip() for t in tc.findall(f".//{{{W_NS}}}t") if t.text and t.text.strip())
                            row.append(cell)
                        if any(row):
                            raw_rows.append(row)
                    if len(raw_rows) >= 2:
                        tid = f"{prefix}T{len(tables_out) + 1}" if prefix else f"T{len(tables_out) + 1}"
                        headers = raw_rows[0]
                        rows = raw_rows[1:]
                        tables_out.append(
                            {
                                "table_id": tid,
                                "source_file": rel_name,
                                "source_page": 1,
                                "caption": "",
                                "headers": headers,
                                "rows": rows,
                                "col_ids": [f"c{i}" for i in range(len(headers))],
                                "row_ids": [f"r{i}" for i in range(len(rows))],
                                "header_units": [extract_header_unit(h) for h in headers],
                            }
                        )
    full_text = "\n\n".join(paras)
    return {
        "status": "ok",
        "source_file": rel_name,
        "pages": [{"page": 1, "text": full_text, "is_ocr": False}],
        "figures": [],
        "tables": tables_out,
        "meta": _extract_authors_and_meta(full_text),
    }


def _extract_markdown_tables(text: str, rel_name: str, prefix: str) -> List[Dict[str, Any]]:
    tables: List[Dict[str, Any]] = []
    lines = (text or "").splitlines()
    i = 0
    while i < len(lines) - 1:
        if "|" in lines[i] and re.match(r"^\s*\|?[\s:\-|\+]+\|?\s*$", lines[i + 1]) and "-" in lines[i + 1]:
            headers = [c.strip() for c in lines[i].strip().strip("|").split("|")]
            i += 2
            rows = []
            while i < len(lines) and "|" in lines[i] and lines[i].strip():
                row = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if len(row) >= 2:
                    rows.append(row)
                i += 1
            if headers and rows:
                tid = f"{prefix}T{len(tables) + 1}" if prefix else f"T{len(tables) + 1}"
                tables.append(
                    {
                        "table_id": tid,
                        "source_file": rel_name,
                        "source_page": 1,
                        "caption": "",
                        "headers": headers,
                        "rows": rows,
                        "col_ids": [f"c{j}" for j in range(len(headers))],
                        "row_ids": [f"r{j}" for j in range(len(rows))],
                        "header_units": [extract_header_unit(h) for h in headers],
                    }
                )
            continue
        i += 1
    return tables


def _extract_text_doc(path: Path, rel_name: str, prefix: str) -> Dict[str, Any]:
    raw = path.read_text(encoding="utf-8", errors="replace")
    if path.suffix.lower() == ".tex":
        # Strip LaTeX comments and simple commands while keeping prose
        cleaned = re.sub(r"(?<!\\)%.*$", "", raw, flags=re.MULTILINE)
        cleaned = re.sub(r"\\(?:textbf|textit|emph|section\*?|subsection\*?|title|author)\{([^}]*)\}", r"\1", cleaned)
        cleaned = re.sub(r"\\[a-zA-Z]+\*?(?:\[[^\]]*\])?", " ", cleaned)
        raw_clean = clean_pdf_text(cleaned)
    else:
        raw_clean = clean_pdf_text(raw)
    tables = _extract_markdown_tables(raw, rel_name, prefix) if path.suffix.lower() == ".md" else []
    return {
        "status": "ok",
        "source_file": rel_name,
        "pages": [{"page": 1, "text": raw_clean, "is_ocr": False}],
        "figures": [],
        "tables": tables,
        "meta": _extract_authors_and_meta(raw_clean),
    }


def _extract_csv_table(path: Path, rel_name: str, tid: str) -> Optional[Dict[str, Any]]:
    try:
        raw = path.read_text(encoding="utf-8", errors="replace")
        delim = "\t" if path.suffix.lower() == ".tsv" else ","
        rows_all = [r for r in csv.reader(io.StringIO(raw), delimiter=delim) if any(c.strip() for c in r)]
        if len(rows_all) < 2:
            return None
        headers = [c.strip() for c in rows_all[0]]
        rows = [[c.strip() for c in r] for r in rows_all[1:]]
        return {
            "table_id": tid,
            "source_file": rel_name,
            "source_page": 1,
            "caption": path.stem,
            "headers": headers,
            "rows": rows,
            "col_ids": [f"c{i}" for i in range(len(headers))],
            "row_ids": [f"r{i}" for i in range(len(rows))],
            "header_units": [extract_header_unit(h) for h in headers],
        }
    except Exception:
        return None


def _build_evidence_pack(spans: List[Dict[str, Any]], max_spans: int = 120) -> List[Dict[str, Any]]:
    """Select high-priority spans preserving Abstract/Problem, Method, Results, Figures, Tables, Limitations, Conclusion."""
    if len(spans) <= max_spans:
        return spans
    priority_re = re.compile(
        r"(?:abstract|problem|motivat|method|propose|architect|result|table|fig|accuracy|latency|speedup|improve|"
        r"outperform|ablation|limit|weakness|future|conclu|摘要|问题|方法|结果|表|图|提升|局限|不足|结论|\d+(?:\.\d+)?\s*(?:%|ms|s|x|×|pp))",
        re.IGNORECASE,
    )
    scored: List[Tuple[int, int, Dict[str, Any]]] = []
    for idx, sp in enumerate(spans):
        sc = 0
        txt = sp.get("text", "")
        sec = (sp.get("section") or "").lower()
        if idx < 12 or idx >= len(spans) - 12:
            sc += 3
        if any(k in sec for k in ("abstract", "result", "limit", "conclu", "method", "摘要", "结果", "局限", "结论")):
            sc += 4
        if priority_re.search(txt):
            sc += 3
        scored.append((sc, idx, sp))
    scored.sort(key=lambda x: (-x[0], x[1]))
    chosen = sorted(scored[:max_spans], key=lambda x: x[1])
    return [x[2] for x in chosen]


def _find_task_md(input_dir: Path) -> Optional[Path]:
    for cand in (input_dir / "task.md", Path("/app/task.md"), Path("task.md")):
        if cand.exists() and cand.is_file():
            return cand
    return None


def main() -> None:
    paths = default_paths()
    input_dir = paths["input_dir"]
    work_dir = paths["work_dir"]
    output_dir = paths["output_dir"]

    _clean_work_dir(work_dir)
    _clean_stale_output_dir(output_dir)
    build_id = uuid.uuid4().hex[:12]
    atomic_write_json(work_dir / "clock.json", {"start_epoch": time.time(), "build_id": build_id})

    case_data = read_json(input_dir / "case.json", {}) or {}
    task_md_path = _find_task_md(input_dir)
    task_text = task_md_path.read_text(encoding="utf-8", errors="replace") if task_md_path else ""
    case_id = str(case_data.get("case_id") or case_data.get("id") or "case")

    contract_info = parse_output_contract(case_data, task_text)

    # Write minimal honest incomplete skeleton IMMEDIATELY before parsing potentially corrupt binary inputs!
    serialize_contract_result(
        {
            "case_id": case_id,
            "status": "incomplete",
            "artifacts": {},
            "sources": [],
            "uncertainty": ["Input discovery and template extraction in progress."],
            "change_records": [{"stage": "prepare_init", "build_id": build_id}],
        },
        contract_info,
        output_dir,
        work_dir=work_dir,
    )

    all_files = _discover_input_files(input_dir)
    classified = _classify_inputs(input_dir, case_data, all_files)
    if classified.get("input_errors"):
        emit_error("INPUT_UNREADABLE", "; ".join(classified["input_errors"]), extra={"errors": classified["input_errors"]})
        return
    mode = classified["mode"]

    # Resolve or synthesize target template
    template_fallback_used = False
    missing_required_template = False
    if classified["target_template"] is not None:
        tpl_rel, tpl_path = classified["target_template"]
    else:
        tpl_path = work_dir / "fallback_template.pptx"
        create_minimal_template_zip_stdlib(tpl_path)
        tpl_rel = "fallback_template.pptx"
        template_fallback_used = True
        if contract_info.get("requires_target_template"):
            missing_required_template = True

    try:
        with zipfile.ZipFile(tpl_path, "r") as _tzf:
            _tnames = set(_tzf.namelist())
            for _req_part in ("[Content_Types].xml", "_rels/.rels", "ppt/presentation.xml"):
                if _req_part not in _tnames:
                    raise ValueError(f"missing required OPC part '{_req_part}'")
        tpl_contract = parse_template_contract_stdlib(tpl_path)
    except Exception as exc:
        emit_error("TEMPLATE_INVALID", f"Failed to parse target template {tpl_rel}: {exc}", path=str(tpl_path))
        return
    if not tpl_contract.get("masters") or not tpl_contract.get("layouts"):
        emit_error(
            "TEMPLATE_INVALID",
            f"Target template {tpl_rel} has {len(tpl_contract.get('masters') or [])} master(s) and {len(tpl_contract.get('layouts') or [])} layout(s); at least 1 slideMaster and 1 slideLayout are required.",
            path=str(tpl_path),
        )
        return

    tpl_contract["template_rel"] = tpl_rel
    tpl_contract["fallback_generated"] = template_fallback_used
    atomic_write_json(output_dir / "template_contract.json", tpl_contract)
    atomic_write_json(work_dir / "template_contract.json", tpl_contract)

    all_spans: List[Dict[str, Any]] = []
    all_figures: List[Dict[str, Any]] = []
    all_tables: List[Dict[str, Any]] = []
    blocked_sources: List[Dict[str, Any]] = []
    prepare_warnings: List[str] = []
    if missing_required_template:
        prepare_warnings.append("REQUIRED_TEMPLATE_MISSING: target template was required by task/case but absent; synthetic fallback used.")
    source_files_used: List[str] = [tpl_rel]
    paper_meta: Dict[str, Any] = {}
    source_deck_extract: Optional[Dict[str, Any]] = None

    # Mode A / C: Extract full source deck losslessly (guard against corrupt deck!)
    if classified["source_deck"] is not None:
        sd_rel, sd_path = classified["source_deck"]
        try:
            source_deck_extract = extract_source_deck_full(sd_path, work_dir / "migrated_imgs", source_rel_name=sd_rel)
            source_files_used.append(sd_rel)
            atomic_write_json(work_dir / "source_deck_extract.json", source_deck_extract)
            all_figures.extend(source_deck_extract["images"])
            all_tables.extend(source_deck_extract["tables"])
            for deg in source_deck_extract.get("degraded_objects") or []:
                prepare_warnings.append(f"DEGRADED_SOURCE_OBJECT slide {deg['slide_index']} ({deg['kind']}): {deg['summary']}")

            for sl in source_deck_extract["slides"]:
                s_num = int(sl["slide_index"])
                combined_lines = []
                if sl.get("title"):
                    combined_lines.append(sl["title"])
                if sl.get("subtitle"):
                    combined_lines.append(sl["subtitle"])
                combined_lines.extend(sl.get("bullets") or [])
                if sl.get("speaker_notes"):
                    combined_lines.append(sl["speaker_notes"])
                sents = segment_sentences("\n\n".join(combined_lines))
                for s_i, sent in enumerate(sents, start=1):
                    all_spans.append(
                        {
                            "span_id": f"D-s{s_num}-s{s_i}",
                            "source_file": sd_rel,
                            "source_page": max(1, s_num),
                            "section": f"slide_{s_num}",
                            "text": sent,
                        }
                    )
        except Exception as exc:
            blocked_sources.append({"source_file": sd_rel, "reason": f"corrupt_source_deck: {exc}"})

    # Mode B / C: Extract paper / research documents (guard every parser against corrupt files!)
    has_fitz = False
    try:
        __import__("fitz")
        has_fitz = True
    except Exception:
        has_fitz = False

    multi_paper = len(classified["paper_files"]) > 1
    for p_idx, (rel, path) in enumerate(classified["paper_files"], start=1):
        prefix = f"S{p_idx}-" if multi_paper else ""
        ext = path.suffix.lower()
        try:
            if ext == ".pdf":
                extracted = (
                    _extract_pdf_with_fitz(path, rel, work_dir / "figures", prefix)
                    if has_fitz
                    else _extract_pdf_with_pdftotext(path, rel)
                )
            elif ext == ".docx":
                extracted = _extract_docx_stdlib(path, rel, prefix)
            else:
                extracted = _extract_text_doc(path, rel, prefix)
        except Exception as exc:
            extracted = {"status": f"corrupt_{ext.lstrip('.')}: {exc}", "source_file": rel, "pages": [], "figures": [], "tables": [], "meta": {}}

        if extracted["status"] != "ok":
            blocked_sources.append({"source_file": rel, "reason": extracted["status"]})
            continue
        prepare_warnings.extend(extracted.get("warnings") or [])

        source_files_used.append(rel)
        if not paper_meta and extracted.get("meta"):
            paper_meta = extracted["meta"]
        all_figures.extend(extracted.get("figures") or [])
        all_tables.extend(extracted.get("tables") or [])

        cur_section = "Header"
        for pg in extracted.get("pages") or []:
            p_num = max(1, int(pg["page"]))
            sents = segment_sentences(pg["text"])
            for s_i, sent in enumerate(sents, start=1):
                if _SECTION_HEADING_RE.match(sent) and len(sent) <= 90:
                    cur_section = sent[:60]
                all_spans.append(
                    {
                        "span_id": f"{prefix}p{p_num}-s{s_i}",
                        "source_file": rel,
                        "source_page": p_num,
                        "section": cur_section,
                        "text": sent,
                        "is_ocr": bool(pg.get("is_ocr")),
                    }
                )

    # Supplementary CSV / TSV tables
    for t_idx, (rel, path) in enumerate(classified["table_files"], start=1):
        tb = _extract_csv_table(path, rel, f"ST{t_idx}")
        if tb:
            source_files_used.append(rel)
            all_tables.append(tb)

    # Loose image assets in /input
    for img_idx, (rel, path) in enumerate(classified["loose_images"], start=1):
        w_px, h_px = read_image_size(path)
        if w_px <= 0 or h_px <= 0:
            prepare_warnings.append(f"Skipped unreadable/corrupt image header: {rel}")
            continue
        source_files_used.append(rel)
        all_figures.append(
            {
                "id": f"IMG{img_idx}",
                "source_file": rel,
                "source_page": 1,
                "caption": path.stem,
                "image_path": str(path),
                "width_px": w_px,
                "height_px": h_px,
                "aspect_ratio": round(w_px / max(1, h_px), 3),
            }
        )

    # Write spans.jsonl, figures.json, tables.json
    spans_text = "\n".join(json.dumps(s, ensure_ascii=False) for s in all_spans) + ("\n" if all_spans else "")
    atomic_write_text(work_dir / "spans.jsonl", spans_text)
    atomic_write_json(work_dir / "figures.json", all_figures)
    atomic_write_json(work_dir / "tables.json", all_tables)

    evidence_pack = _build_evidence_pack(all_spans, max_spans=120)
    atomic_write_json(work_dir / "evidence_pack.json", {"span_count": len(all_spans), "selected_count": len(evidence_pack), "spans": evidence_pack})

    # Compact brief.json for low-token Agent reasoning
    brief: Dict[str, Any] = {
        "case_id": case_id,
        "build_id": build_id,
        "mode": mode,
        "backend": "python-pptx" if has_python_pptx() else "stdlib_ooxml",
        "constraints": contract_info["constraints"],
        "output_targets": {
            "pptx": contract_info["pptx_rel"],
            "pdf": contract_info["pdf_rel"],
            "previews_dir": contract_info["previews_rel"],
        },
        "template_summary": {
            "template_file": tpl_contract["template_file"],
            "template_rel": tpl_rel,
            "is_potx": tpl_contract["is_potx"],
            "slide_size_in": tpl_contract["slide_size_in"],
            "master_count": tpl_contract["master_count"],
            "layout_count": tpl_contract["layout_count"],
            "is_dark_bg": tpl_contract["masters"][0]["is_dark_bg"] if tpl_contract["masters"] else False,
            "template_footer_texts": tpl_contract["template_footer_texts"],
            "font_resolution": tpl_contract["font_resolution"],
            "recommended_layouts": tpl_contract["recommended_layouts"],
            "layouts_compact": [
                {
                    "global_index": l["global_index"],
                    "master_index": l["master_index"],
                    "name": l["name"],
                    "kind": l["kind"],
                    "is_dark_bg": l["is_dark_bg"],
                    "placeholder_types": [f"{p['type']}(idx={p['idx']})" for p in l["placeholders"]],
                    "decoration_zones": [d["zone"] for d in l["decorations"]],
                    "safe_content_box_in": l["safe_content_box_in"],
                }
                for l in tpl_contract["layouts"]
            ],
        },
        "paper_meta": paper_meta,
        "source_deck_summary": (
            {
                "source_deck_file": source_deck_extract["source_deck_file"],
                "slide_size_in": source_deck_extract["slide_size_in"],
                "slide_count": source_deck_extract["slide_count"],
                "total_tables": source_deck_extract["total_tables"],
                "total_images": source_deck_extract["total_images"],
                "slides": [
                    {
                        "slide_index": s["slide_index"],
                        "is_title_slide": s["is_title_slide"],
                        "title": s["title"],
                        "subtitle": s["subtitle"],
                        "bullet_count": len(s["bullets"]),
                        "bullets_preview": s["bullets"][:6],
                        "table_ids": [t["table_id"] for t in s["tables"]],
                        "image_ids": [im["id"] for im in s["images"]],
                        "has_notes": bool(s["speaker_notes"]),
                    }
                    for s in source_deck_extract["slides"]
                ],
            }
            if source_deck_extract
            else None
        ),
        "figures_compact": [
            {
                "id": f["id"],
                "source_file": f.get("source_file", ""),
                "source_page": f.get("source_page") or f.get("source_slide") or 1,
                "aspect_ratio": f["aspect_ratio"],
                "layout_hint": "top_bottom_wide" if f["aspect_ratio"] >= 1.8 else "left_right",
                "caption": f.get("caption", "")[:160],
            }
            for f in all_figures
        ],
        "tables_compact": [
            {
                "table_id": t["table_id"],
                "source_file": t.get("source_file", ""),
                "source_page": t.get("source_page") or t.get("source_slide") or 1,
                "headers": t["headers"],
                "row_count": len(t["rows"]),
                "sample_rows": t["rows"][:4],
            }
            for t in all_tables
        ],
        "blocked_sources": blocked_sources,
        "source_files_used": source_files_used,
    }
    atomic_write_json(work_dir / "brief.json", brief)
    atomic_write_json(work_dir / "prepare_state.json", {
        "case_id": case_id,
        "build_id": build_id,
        "mode": mode,
        "template_path": str(tpl_path),
        "template_rel": tpl_rel,
        "missing_required_template": missing_required_template,
        "source_deck_path": str(classified["source_deck"][1]) if classified["source_deck"] else None,
        "source_deck_rel": classified["source_deck"][0] if classified["source_deck"] else None,
        "contract_info": contract_info,
        "source_files_used": source_files_used,
        "blocked_sources": blocked_sources,
        "prepare_warnings": prepare_warnings,
        "paper_meta": paper_meta,
    })

    # Write honest incomplete skeleton result.json immediately
    all_blocked = (len(all_spans) == 0 and len(blocked_sources) > 0)
    skeleton_status = "blocked" if all_blocked else "incomplete"
    skeleton_payload: Dict[str, Any] = {
        "case_id": case_id,
        "status": skeleton_status,
        "mode": mode,
        "artifacts": {
            "template_contract": "template_contract.json",
        },
        "sources": source_files_used,
        "uncertainty": [
            "Prepared template contract and extracted inputs; deck build and verification not yet completed."
        ] + prepare_warnings + [f"Blocked source {b['source_file']}: {b['reason']}" for b in blocked_sources],
        "change_records": [
            {"stage": "prepare", "build_id": build_id, "mode": mode, "template": tpl_rel}
        ],
    }
    serialize_contract_result(skeleton_payload, contract_info, output_dir)

    emit_ok(
        {
            "case_id": case_id,
            "mode": mode,
            "backend": brief["backend"],
            "template": tpl_rel,
            "canvas": tpl_contract["slide_size_in"]["canvas_class"],
            "is_dark_bg": brief["template_summary"]["is_dark_bg"],
            "masters": tpl_contract["master_count"],
            "layouts": tpl_contract["layout_count"],
            "source_deck_slides": source_deck_extract["slide_count"] if source_deck_extract else 0,
            "spans": len(all_spans),
            "figures": len(all_figures),
            "tables": len(all_tables),
            "blocked_sources": len(blocked_sources),
            "brief_path": str(work_dir / "brief.json"),
            "template_contract_path": str(output_dir / "template_contract.json"),
        }
    )


if __name__ == "__main__":
    main()
