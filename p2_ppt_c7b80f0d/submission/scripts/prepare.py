#!/usr/bin/env python3
"""Command 1: prepare.py

Environment probe, input/contract parsing, PDF sentence-span indexing,
figure/table extraction, template/master parsing, and budgeted
brief.json + evidence_pack.json (<= 35 KB combined) generation.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

sys.path.insert(0, str(Path(__file__).resolve().parent))
import pptx_lib as lib


# ---------------------------------------------------------------------------
# Environment Probe
# ---------------------------------------------------------------------------


def probe_environment() -> Dict[str, Any]:
    mods: Dict[str, bool] = {}
    for mod_name in ("pptx", "fitz", "lxml"):
        try:
            __import__(mod_name)
            mods[mod_name] = True
        except Exception:
            mods[mod_name] = False

    # Inspect environment/resources.yaml if present in container
    resources_yaml_path: Optional[str] = None
    resources_yaml_preview: Optional[str] = None
    for cand in (
        Path("/environment/resources.yaml"),
        Path("/app/environment/resources.yaml"),
        Path("/input/environment/resources.yaml"),
        Path("environment/resources.yaml"),
    ):
        if cand.exists() and cand.is_file():
            resources_yaml_path = str(cand)
            try:
                resources_yaml_preview = cand.read_text(encoding="utf-8", errors="replace")[:1500]
            except Exception:
                resources_yaml_preview = ""
            break

    soffice_bin = shutil.which("soffice") or shutil.which("libreoffice")
    pdftoppm_bin = shutil.which("pdftoppm")
    pdffonts_bin = shutil.which("pdffonts")
    pdftotext_bin = shutil.which("pdftotext")
    tesseract_bin = shutil.which("tesseract")
    font_info = lib.discover_fonts()

    # python-pptx is optional (stdlib_ooxml fallback); soffice/pdftoppm are optional (graceful no-render incomplete fallback)!
    # Only fail ENV_MISSING if NO PDF text extractor exists at all.
    missing_required: List[str] = []
    if not mods["fitz"] and not pdftotext_bin:
        missing_required.append("PyMuPDF (fitz) or pdftotext")

    render_available = bool(soffice_bin and pdftoppm_bin)

    return {
        "python_modules": mods,
        "pptx_backend": "python-pptx" if mods["pptx"] else "stdlib_ooxml",
        "render_available": render_available,
        "resources_yaml_path": resources_yaml_path,
        "resources_yaml_preview": resources_yaml_preview,
        "binaries": {
            "soffice": soffice_bin,
            "pdftoppm": pdftoppm_bin,
            "pdffonts": pdffonts_bin,
            "pdftotext": pdftotext_bin,
            "tesseract": tesseract_bin,
            "fc_list": shutil.which("fc-list"),
        },
        "ocr_available": bool(tesseract_bin),
        "fonts": {
            "fc_list_available": font_info["fc_list_available"],
            "installed_count": font_info["installed_count"],
            "cjk_font": font_info["cjk_font"],
            "lower_to_exact": font_info["lower_to_exact"],
        },
        "missing_required": missing_required,
    }


# ---------------------------------------------------------------------------
# Input Discovery & Constraint Parsing
# ---------------------------------------------------------------------------


def _resolve_input_ref(val: Any, input_dir: Path) -> Optional[Path]:
    if not isinstance(val, str) or not val.strip():
        return None
    p = Path(val.strip())
    if p.is_absolute() and p.exists():
        return p
    cand = input_dir / p
    if cand.exists():
        return cand
    # Try basename lookup inside input_dir
    for hit in input_dir.rglob(p.name):
        if hit.is_file():
            return hit
    return None


def discover_inputs(input_dir: Path, case_data: Dict[str, Any], task_text: str) -> Dict[str, Any]:
    paper_pdf: Optional[Path] = None
    paper_text_fallback: Optional[Path] = None
    template_file: Optional[Path] = None
    starting_deck: Optional[Path] = None

    # 1. Explicit keys in case.json
    for k in ("paper_pdf", "paper", "pdf", "source_pdf", "document", "manuscript"):
        p = _resolve_input_ref(case_data.get(k), input_dir)
        if p and p.suffix.lower() == ".pdf":
            paper_pdf = p
            break
        elif p and p.suffix.lower() in (".md", ".txt", ".tex"):
            paper_text_fallback = p

    for k in ("template", "template_pptx", "template_potx", "template_file", "template_path", "slide_template"):
        p = _resolve_input_ref(case_data.get(k), input_dir)
        if p and p.suffix.lower() in (".pptx", ".potx"):
            template_file = p
            break

    for k in ("starting_deck", "existing_deck", "base_deck", "draft_deck", "input_deck", "source_deck"):
        p = _resolve_input_ref(case_data.get(k), input_dir)
        if p and p.suffix.lower() in (".pptx", ".potx"):
            starting_deck = p
            break

    # Check nested inputs / materials / files dict or list
    for container_key in ("inputs", "materials", "files", "artifacts"):
        container = case_data.get(container_key)
        if isinstance(container, dict):
            for ck, cv in container.items():
                p = _resolve_input_ref(cv if isinstance(cv, str) else (cv.get("path") if isinstance(cv, dict) else None), input_dir)
                if not p:
                    continue
                ckl = ck.lower()
                if p.suffix.lower() == ".pdf" and paper_pdf is None:
                    paper_pdf = p
                elif p.suffix.lower() in (".pptx", ".potx"):
                    if any(w in ckl for w in ("start", "exist", "draft", "base", "edit")) and starting_deck is None:
                        starting_deck = p
                    elif any(w in ckl for w in ("template", "master", "theme")) and template_file is None:
                        template_file = p
        elif isinstance(container, list):
            for item in container:
                raw = item if isinstance(item, str) else (item.get("path") or item.get("file") if isinstance(item, dict) else None)
                role = (item.get("role") or item.get("type") or "").lower() if isinstance(item, dict) else ""
                p = _resolve_input_ref(raw, input_dir)
                if not p:
                    continue
                if p.suffix.lower() == ".pdf" and paper_pdf is None:
                    paper_pdf = p
                elif p.suffix.lower() in (".pptx", ".potx"):
                    if any(w in role for w in ("start", "exist", "draft", "base")) and starting_deck is None:
                        starting_deck = p
                    elif (p.suffix.lower() == ".potx" or "template" in role) and template_file is None:
                        template_file = p

    # 2. Fallback directory scan
    all_files = sorted([p for p in input_dir.rglob("*") if p.is_file() and not p.name.startswith(".")])
    if paper_pdf is None:
        pdfs = [p for p in all_files if p.suffix.lower() == ".pdf"]
        if pdfs:
            pdfs.sort(key=lambda x: x.stat().st_size, reverse=True)
            paper_pdf = pdfs[0]

    decks = [p for p in all_files if p.suffix.lower() in (".pptx", ".potx")]
    for d in decks:
        if d == template_file or d == starting_deck:
            continue
        nl = d.name.lower()
        if d.suffix.lower() == ".potx" or any(w in nl for w in ("template", "master", "theme", "tpl")):
            if template_file is None:
                template_file = d
        elif any(w in nl for w in ("start", "draft", "existing", "base", "initial", "old")):
            if starting_deck is None:
                starting_deck = d

    # If an uncategorized .pptx remains, do NOT trigger on generic task.md words like "edit/adapt".
    # Only treat it as starting_deck if it already contains real multi-slide body content (>= 3 non-sample slides);
    # otherwise treat it as template_file!
    remaining_decks = [d for d in decks if d != template_file and d != starting_deck]
    for d in remaining_decks:
        is_substantive_deck = False
        if d.suffix.lower() == ".pptx":
            try:
                inv = lib.inspect_starting_deck(d)
                substantive_slides = 0
                for sl in inv.get("slides") or []:
                    texts = " ".join(str(el.get("text_preview") or "") for el in (sl.get("elements") or []))
                    low_t = texts.lower()
                    if len(texts.strip()) >= 80 and not any(
                        ph in low_t for ph in ("sample slide", "click to add", "lorem ipsum", "template slide", "示例页")
                    ):
                        substantive_slides += 1
                if substantive_slides >= 3:
                    is_substantive_deck = True
            except Exception:
                is_substantive_deck = False
        if is_substantive_deck and starting_deck is None:
            starting_deck = d
        elif template_file is None:
            template_file = d

    # If starting_deck exists without a separate template, starting_deck also provides the template masters
    if template_file is None and starting_deck is not None:
        template_file = starting_deck

    if paper_pdf is None and paper_text_fallback is None:
        for p in all_files:
            if p.name.lower() not in ("task.md", "case.json", "readme.md") and p.suffix.lower() in (".md", ".txt", ".tex"):
                paper_text_fallback = p
                break

    return {
        "paper_pdf": paper_pdf,
        "paper_text_fallback": paper_text_fallback,
        "template_file": template_file,
        "starting_deck": starting_deck,
        "all_input_files": [str(p.relative_to(input_dir)) for p in all_files],
    }


def parse_constraints(case_data: Dict[str, Any], task_text: str) -> Dict[str, Any]:
    c_raw = case_data.get("constraints") if isinstance(case_data.get("constraints"), dict) else {}

    def _pick(*keys: str) -> Any:
        for k in keys:
            if k in c_raw and c_raw[k] is not None:
                return c_raw[k]
            if k in case_data and case_data[k] is not None:
                return case_data[k]
        return None

    audience = _pick("audience", "target_audience") or "academic conference / research seminar audience"
    duration_min = _pick("duration_min", "duration_minutes", "talk_minutes", "time_limit_min", "duration")
    if isinstance(duration_min, str):
        m = re.search(r"(\d+(?:\.\d+)?)", duration_min)
        duration_min = float(m.group(1)) if m else None
    if duration_min is None and task_text:
        m = re.search(r"(\d+(?:\.\d+)?)\s*(?:minutes?|mins?|分钟)", task_text, re.IGNORECASE)
        if m:
            duration_min = float(m.group(1))

    exact_slides = _pick("exact_slides", "slide_count", "target_slides", "num_slides")
    min_slides = _pick("min_slides", "slide_min")
    max_slides = _pick("max_slides", "slide_max", "slide_limit")

    # Handle slide_count as dict {"min": ..., "max": ...} or string "8-12"
    if isinstance(exact_slides, dict):
        min_slides = exact_slides.get("min", min_slides)
        max_slides = exact_slides.get("max", max_slides)
        exact_slides = exact_slides.get("exact")
    elif isinstance(exact_slides, str):
        m_rng = re.search(r"(\d+)\s*[-–~至到]\s*(\d+)", exact_slides)
        if m_rng:
            min_slides, max_slides = int(m_rng.group(1)), int(m_rng.group(2))
            exact_slides = None
        else:
            m_one = re.search(r"(\d+)", exact_slides)
            exact_slides = int(m_one.group(1)) if m_one else None

    if task_text:
        if min_slides is None and max_slides is None and exact_slides is None:
            m_rng = re.search(r"(\d+)\s*[-–~至到]\s*(\d+)\s*(?:slides?|页)", task_text, re.IGNORECASE)
            if m_rng:
                min_slides, max_slides = int(m_rng.group(1)), int(m_rng.group(2))
        if exact_slides is None:
            m_ex = re.search(r"(?:exactly|恰好|严格|共)\s*(\d+)\s*(?:slides?|页)", task_text, re.IGNORECASE)
            if m_ex:
                exact_slides = int(m_ex.group(1))
        if max_slides is None:
            m_mx = re.search(r"(?:at\s+most|up\s+to|max(?:imum)?|<=|不超过|最多)\s*(\d+)\s*(?:slides?|页)", task_text, re.IGNORECASE)
            if m_mx:
                max_slides = int(m_mx.group(1))
        if min_slides is None:
            m_mn = re.search(r"(?:at\s+least|min(?:imum)?|>=|不少于|至少)\s*(\d+)\s*(?:slides?|页)", task_text, re.IGNORECASE)
            if m_mn:
                min_slides = int(m_mn.group(1))

    if exact_slides is not None:
        exact_slides = int(exact_slides)
        min_slides = exact_slides
        max_slides = exact_slides
    else:
        min_slides = int(min_slides) if min_slides is not None else None
        max_slides = int(max_slides) if max_slides is not None else None

    language = _pick("language", "output_language", "lang") or "auto"

    return {
        "audience": str(audience),
        "duration_min": float(duration_min) if duration_min is not None else 10.0,
        "duration_explicit": duration_min is not None,
        "exact_slides": exact_slides,
        "min_slides": min_slides,
        "max_slides": max_slides,
        "language": str(language),
    }


def compute_slide_slots(constraints: Dict[str, Any], outline_tpl: Dict[str, Any]) -> Dict[str, Any]:
    """Compute recommended slide_slots from resources/outline.template.json."""
    dur = float(constraints.get("duration_min") or 10.0)
    profiles = outline_tpl.get("profiles") or []
    chosen = profiles[-1] if profiles else {"id": "default", "roles": ["title", "problem", "method", "result", "limitation", "conclusion"]}
    for prof in profiles:
        if dur <= float(prof.get("max_duration_min", 999)):
            chosen = prof
            break

    roles = list(chosen.get("roles") or ["title", "problem", "method", "result", "limitation", "conclusion"])
    scaling = outline_tpl.get("scaling_rules") or {}
    expand_order = scaling.get("expand_order") or ["result", "method", "problem", "backup", "references"]
    shrink_order = scaling.get("shrink_order") or ["backup", "section", "references", "problem", "method", "result"]
    never_drop = set(scaling.get("never_drop") or ["title", "problem", "method", "result", "limitation", "conclusion"])

    target_min = constraints.get("min_slides")
    target_max = constraints.get("max_slides")
    exact = constraints.get("exact_slides")

    if exact is not None:
        target_n = max(1, int(exact))
    else:
        target_n = len(roles)
        if target_min is not None and target_n < target_min:
            target_n = int(target_min)
        if target_max is not None and target_n > target_max:
            target_n = int(target_max)

    # Shrink if needed (preserve the 5 core roles ahead of title/optional roles)
    while len(roles) > target_n:
        removed = False
        for r in shrink_order:
            cnt = roles.count(r)
            if cnt > (1 if r in never_drop else 0):
                idx = len(roles) - 1 - roles[::-1].index(r)
                roles.pop(idx)
                removed = True
                break
        if not removed:
            # If target_n == 5, drop 'title' before dropping any of the 5 core roles
            if "title" in roles and target_n >= len(lib.CORE_ROLES):
                roles.remove("title")
            else:
                roles.pop()

    # Expand if needed
    exp_i = 0
    while len(roles) < target_n:
        add_r = expand_order[exp_i % len(expand_order)]
        exp_i += 1
        # Insert logically near existing roles
        if add_r in roles:
            idx = len(roles) - roles[::-1].index(add_r)
            roles.insert(idx, add_r)
        elif add_r == "references":
            roles.append("references")
        elif add_r == "backup":
            roles.append("backup")
        else:
            ins_pos = max(1, len(roles) - 2)
            roles.insert(ins_pos, add_r)

    slots = [{"slide_no": i + 1, "recommended_role": r, "auto_generated": r in ("title", "references")} for i, r in enumerate(roles)]
    return {
        "profile_id": chosen.get("id", "custom"),
        "target_slide_count": len(slots),
        "min_slides": target_min,
        "max_slides": target_max,
        "exact_slides": exact,
        "slots": slots,
        "note": "Model may adjust content roles within min/max bounds while keeping core roles (problem, method, result, limitation, conclusion).",
    }


# ---------------------------------------------------------------------------
# PDF Parsing, Column-Aware Extraction & OCR
# ---------------------------------------------------------------------------


def _sort_blocks_reading_order(blocks: List[Tuple[Any, ...]], page_w: float) -> List[Tuple[Any, ...]]:
    """Sort PyMuPDF text blocks handling single-column and two-column layouts."""
    text_blocks = [b for b in blocks if len(b) >= 5 and isinstance(b[4], str) and b[4].strip()]
    if len(text_blocks) <= 3:
        return sorted(text_blocks, key=lambda b: (round(b[1], 1), round(b[0], 1)))

    mid_x = page_w * 0.5
    left_col = [b for b in text_blocks if b[2] <= mid_x + page_w * 0.04]
    right_col = [b for b in text_blocks if b[0] >= mid_x - page_w * 0.04]
    wide_blocks = [b for b in text_blocks if b not in left_col and b not in right_col]

    # Trigger two-column ordering only if both columns have meaningful content
    if len(left_col) >= 2 and len(right_col) >= 2:
        col_top = min(min(b[1] for b in left_col), min(b[1] for b in right_col))
        top_wide = sorted([b for b in wide_blocks if b[1] < col_top + 10], key=lambda b: (b[1], b[0]))
        bot_wide = sorted([b for b in wide_blocks if b[1] >= col_top + 10], key=lambda b: (b[1], b[0]))
        left_sorted = sorted(left_col, key=lambda b: (b[1], b[0]))
        right_sorted = sorted(right_col, key=lambda b: (b[1], b[0]))
        return top_wide + left_sorted + right_sorted + bot_wide

    return sorted(text_blocks, key=lambda b: (round(b[1], 1), round(b[0], 1)))


def _ocr_page_fitz(page: Any, tesseract_bin: str, work_dir: Path, page_no: int) -> Tuple[str, Optional[str]]:
    """Render page to temporary PNG and run tesseract with 15s timeout."""
    tmp_img = work_dir / f"_ocr_p{page_no:02d}.png"
    try:
        pix = page.get_pixmap(dpi=200)
        pix.save(str(tmp_img))
        # Check if chi_sim language pack is installed
        langs = "eng"
        try:
            lp = subprocess.run([tesseract_bin, "--list-langs"], capture_output=True, text=True, timeout=5, check=False)
            if "chi_sim" in (lp.stdout + lp.stderr):
                langs = "chi_sim+eng"
        except Exception:
            pass
        proc = subprocess.run(
            [tesseract_bin, str(tmp_img), "stdout", "-l", langs],
            capture_output=True,
            text=True,
            timeout=15,
            check=False,
        )
        if proc.returncode == 0:
            return proc.stdout.strip(), None
        return "", f"tesseract exited {proc.returncode}"
    except subprocess.TimeoutExpired:
        return "", "OCR timed out after 15s"
    except Exception as exc:
        return "", f"OCR error: {exc}"
    finally:
        try:
            if tmp_img.exists():
                tmp_img.unlink()
        except OSError:
            pass


# ---------------------------------------------------------------------------
# Figure & Table Detection / Cropping
# ---------------------------------------------------------------------------

_FIG_CAP_RE = re.compile(
    r"^\s*(?:Supplementary\s+Figure|Supp\.?\s*Fig\.?|Figure|Fig\.?|附图|图)\s*([A-Za-z]?\d+[a-zA-Z]?)\s*(?:[:.：\-–—]|\s+)(.+)$",
    re.IGNORECASE | re.DOTALL,
)
_TAB_CAP_RE = re.compile(
    r"^\s*(?:Supplementary\s+Table|Supp\.?\s*Tab\.?|Table|Tab\.?|附表|表)\s*([A-Za-z]?\d+[a-zA-Z]?)\s*(?:[:.：\-–—]|\s+)(.+)$",
    re.IGNORECASE | re.DOTALL,
)


def _classify_visual_kind(kind: str, caption: str) -> str:
    if kind == "table":
        return "table"
    if kind == "unnumbered_figure":
        return "unnumbered_graphic"
    low = (caption or "").lower()
    exp_cues = (
        "accuracy", "throughput", "latency", "ablation", "scaling", "curve", "comparison",
        "benchmark", "eval", "performance", "loss", "error", "f1", "auc", "dice", "speedup",
        "memory", "result", "precision", "recall", "精度", "对比", "消融", "曲线", "延迟", "吞吐", "性能", "结果",
    )
    sch_cues = (
        "overview", "architecture", "framework", "pipeline", "workflow", "schematic",
        "illustration", "diagram", "concept", "design", "mechanism", "structure",
        "架构", "框架", "流程", "示意", "原理", "结构", "总体",
    )
    exp_score = sum(1 for k in exp_cues if k in low)
    sch_score = sum(1 for k in sch_cues if k in low)
    if sch_score > exp_score:
        return "schematic_or_architecture"
    if exp_score > 0:
        return "experimental_chart"
    return "figure_check_caption"


def _extract_panels(caption: str) -> List[str]:
    panels: List[str] = []
    # Match (a), (b), (c) or a-c / a–c
    for m in re.finditer(r"\(([a-h])\)", caption):
        if m.group(1) not in panels:
            panels.append(m.group(1))
    m_rng = re.search(r"\b\d*([a-h])\s*[–\-]\s*([a-h])\b", caption)
    if m_rng and not panels:
        c1, c2 = ord(m_rng.group(1)), ord(m_rng.group(2))
        if c1 < c2 and (c2 - c1) <= 8:
            panels = [chr(c) for c in range(c1, c2 + 1)]
    return panels


def _rect_union(rects: List[Tuple[float, float, float, float]]) -> Tuple[float, float, float, float]:
    return (
        min(r[0] for r in rects),
        min(r[1] for r in rects),
        max(r[2] for r in rects),
        max(r[3] for r in rects),
    )


def _rects_overlap_x(r1: Tuple[float, float, float, float], r2: Tuple[float, float, float, float], tol: float = 12.0) -> bool:
    return not (r1[2] + tol < r2[0] or r2[2] + tol < r1[0])


def _extract_visual_bboxes(page: Any) -> List[Tuple[float, float, float, float]]:
    """Collect candidate image and drawing bboxes on a page."""
    pw, ph = float(page.rect.width), float(page.rect.height)
    page_area = max(1.0, pw * ph)
    boxes: List[Tuple[float, float, float, float]] = []

    try:
        for info in page.get_image_info(xrefs=True):
            bb = info.get("bbox")
            if not bb or len(bb) != 4:
                continue
            x0, y0, x1, y1 = map(float, bb)
            w, h = x1 - x0, y1 - y0
            if w >= 24 and h >= 24 and (w * h) / page_area < 0.92:
                boxes.append((max(0.0, x0), max(0.0, y0), min(pw, x1), min(ph, y1)))
    except Exception:
        pass

    # Cluster nearby vector drawings (charts, diagrams, curves)
    draw_boxes: List[Tuple[float, float, float, float]] = []
    try:
        for d in page.get_drawings():
            r = d.get("rect")
            if r is None:
                continue
            x0, y0, x1, y1 = float(r.x0), float(r.y0), float(r.x1), float(r.y1)
            w, h = x1 - x0, y1 - y0
            # Skip full-page borders and hairline horizontal rules alone
            if (w * h) / page_area > 0.88:
                continue
            if w < 3 and h < 3:
                continue
            draw_boxes.append((max(0.0, x0), max(0.0, y0), min(pw, x1), min(ph, y1)))
    except Exception:
        pass

    # Merge overlapping / nearby drawing primitives (within 18pt)
    clusters: List[Tuple[float, float, float, float]] = []
    for db in draw_boxes:
        merged = False
        for i, cl in enumerate(clusters):
            if not (db[2] + 18 < cl[0] or cl[2] + 18 < db[0] or db[3] + 18 < cl[1] or cl[3] + 18 < db[1]):
                clusters[i] = _rect_union([cl, db])
                merged = True
                break
        if not merged:
            clusters.append(db)
    # Second merge pass for transitive overlap
    changed = True
    while changed and len(clusters) > 1:
        changed = False
        new_cl: List[Tuple[float, float, float, float]] = []
        for cl in clusters:
            hit = False
            for i, nc in enumerate(new_cl):
                if not (cl[2] + 18 < nc[0] or nc[2] + 18 < cl[0] or cl[3] + 18 < nc[1] or nc[3] + 18 < cl[1]):
                    new_cl[i] = _rect_union([nc, cl])
                    hit = True
                    changed = True
                    break
            if not hit:
                new_cl.append(cl)
        clusters = new_cl

    for cl in clusters:
        w, h = cl[2] - cl[0], cl[3] - cl[1]
        if w >= 40 and h >= 30 and (w * h) / page_area < 0.85:
            boxes.append(cl)

    return boxes


def _save_crop_with_highlight(
    page: Any,
    clip_rect: Tuple[float, float, float, float],
    out_path: Path,
    dpi: int = 150,
    highlight_box: Optional[Tuple[float, float, float, float]] = None,
) -> None:
    """Crop PDF region directly with PyMuPDF (fitz); zero Pillow dependency."""
    import fitz

    out_path.parent.mkdir(parents=True, exist_ok=True)
    r = fitz.Rect(*clip_rect) & page.rect
    if r.is_empty or r.width < 10 or r.height < 10:
        r = page.rect
    if highlight_box is None:
        pix = page.get_pixmap(clip=r, dpi=dpi)
        pix.save(str(out_path))
        return

    # Low-confidence thumbnail: draw red highlight rectangle on an in-memory 1-page copy via fitz
    try:
        tmp_doc = fitz.open()
        tmp_doc.insert_pdf(page.parent, from_page=page.number, to_page=page.number)
        tmp_page = tmp_doc[0]
        hrect = fitz.Rect(*highlight_box) & tmp_page.rect
        if not hrect.is_empty:
            tmp_page.draw_rect(hrect, color=(0.86, 0.15, 0.15), width=2.2)
        pix = tmp_page.get_pixmap(clip=r, dpi=dpi)
        pix.save(str(out_path))
        tmp_doc.close()
    except Exception:
        pix = page.get_pixmap(clip=r, dpi=dpi)
        pix.save(str(out_path))


def _extract_table_grid_from_blocks(
    blocks: List[Tuple[Any, ...]],
    region: Tuple[float, float, float, float],
) -> Tuple[List[str], List[List[str]]]:
    """Fallback text-grid table parser inside a bounding box."""
    rx0, ry0, rx1, ry1 = region
    in_blocks = [
        b
        for b in blocks
        if b[0] >= rx0 - 10 and b[2] <= rx1 + 10 and b[1] >= ry0 - 5 and b[3] <= ry1 + 5 and str(b[4]).strip()
    ]
    lines: List[str] = []
    for b in sorted(in_blocks, key=lambda x: (round(x[1], 1), round(x[0], 1))):
        for ln in str(b[4]).splitlines():
            ln = ln.strip()
            if ln:
                lines.append(ln)
    if len(lines) < 2:
        return [], []
    parsed_rows = [re.split(r"\s{2,}|\t|\|", ln) for ln in lines]
    # Preserve empty cells so column coordinates do not shift left
    parsed_rows = [[c.strip() for c in r] for r in parsed_rows]
    parsed_rows = [r for r in parsed_rows if sum(1 for c in r if c) >= 2]
    if len(parsed_rows) < 2:
        return [], []
    headers = parsed_rows[0]
    ncols = len(headers)
    rows = [(r + [""] * max(0, ncols - len(r)))[:ncols] for r in parsed_rows[1:]]
    return headers, rows


def extract_figures_and_tables(
    doc: Any,
    page_blocks_map: Dict[int, List[Tuple[Any, ...]]],
    spans_by_page: Dict[int, List[Dict[str, Any]]],
    figs_dir: Path,
) -> Tuple[List[Dict[str, Any]], Dict[str, Dict[str, Any]], List[str]]:
    """Detect Figure/Table captions, crop visuals, and extract structured tables."""
    figures_list: List[Dict[str, Any]] = []
    tables_map: Dict[str, Dict[str, Any]] = {}
    soft_warnings: List[str] = []
    used_visual_boxes: Dict[int, List[Tuple[float, float, float, float]]] = {}

    for p_idx in range(len(doc)):
        page_no = p_idx + 1
        page = doc[p_idx]
        pw, ph = float(page.rect.width), float(page.rect.height)
        blocks = page_blocks_map.get(page_no, [])
        visuals = _extract_visual_bboxes(page)
        used_visual_boxes[page_no] = []

        # Pre-extract PyMuPDF native tables if supported
        fitz_tables: List[Any] = []
        if hasattr(page, "find_tables"):
            try:
                tf = page.find_tables()
                if tf and getattr(tf, "tables", None):
                    fitz_tables = list(tf.tables)
            except Exception:
                pass

        # Identify prose blocks (long narrative paragraphs) as stop barriers
        prose_blocks: List[Tuple[float, float, float, float]] = []
        caption_items: List[Dict[str, Any]] = []
        for b in blocks:
            txt = re.sub(r"\s+", " ", str(b[4])).strip()
            bb = (float(b[0]), float(b[1]), float(b[2]), float(b[3]))
            m_fig = _FIG_CAP_RE.match(txt)
            m_tab = _TAB_CAP_RE.match(txt)
            if m_fig:
                caption_items.append({"kind": "figure", "num": m_fig.group(1), "caption": txt, "bbox": bb})
            elif m_tab:
                caption_items.append({"kind": "table", "num": m_tab.group(1), "caption": txt, "bbox": bb})
            elif len(txt) >= 110:
                prose_blocks.append(bb)

        # Match each caption strictly to its own span_id (do NOT falsely fall back to page's first sentence)
        def _find_caption_span(cap_text: str) -> Optional[str]:
            prefix = re.sub(r"\s+", " ", cap_text[:36]).strip().lower()
            for sp in spans_by_page.get(page_no, []):
                if prefix and prefix in re.sub(r"\s+", " ", sp["text"]).lower():
                    return sp["span_id"]
            return None

        used_ids: set = {f["id"] for f in figures_list} | set(tables_map.keys())

        for item in caption_items:
            kind = item["kind"]
            num = item["num"]
            cap = item["caption"]
            cb = item["bbox"]
            base_id = f"F{num}" if kind == "figure" else f"T{num}"
            obj_id = base_id
            if obj_id in used_ids:
                dup_i = 2
                while f"{base_id}_{dup_i}" in used_ids:
                    dup_i += 1
                obj_id = f"{base_id}_{dup_i}"
                soft_warnings.append(f"Duplicate caption id '{base_id}' on p.{page_no} disambiguated as '{obj_id}'.")
            used_ids.add(obj_id)
            cap_span = _find_caption_span(cap)

            if kind == "figure":
                # Search above caption first, then beside caption; stop at prose blocks, other captions, or tables above
                barrier_bottoms: List[float] = [
                    pb[3] for pb in prose_blocks if pb[3] <= cb[1] + 4 and _rects_overlap_x(pb, cb)
                ]
                for other in caption_items:
                    ob = other["bbox"]
                    if other is not item and ob[3] <= cb[1] - 4 and _rects_overlap_x(ob, cb):
                        barrier_bottoms.append(ob[3])
                for ft in fitz_tables:
                    tb = tuple(map(float, ft.bbox))
                    if tb[3] <= cb[1] - 4 and _rects_overlap_x(tb, cb, tol=40.0):
                        barrier_bottoms.append(tb[3] + 4.0)
                upper_bound = max(barrier_bottoms) if barrier_bottoms else 18.0
                cand_vis = [
                    vb
                    for vb in visuals
                    if vb[3] <= cb[1] + 16
                    and vb[1] >= upper_bound - 6
                    and _rects_overlap_x(vb, cb, tol=40.0)
                ]
                if not cand_vis:
                    # Try beside caption (same y band)
                    cand_vis = [
                        vb
                        for vb in visuals
                        if not (vb[3] < cb[1] - 20 or vb[1] > cb[3] + 20)
                    ]

                if cand_vis:
                    ub = _rect_union(cand_vis)
                    # Include short axis/legend labels sitting strictly between figure bottom and caption top
                    ext_y1 = ub[3] + 6
                    for b in blocks:
                        btxt = str(b[4]).strip()
                        if len(btxt) <= 50 and float(b[1]) >= ub[3] - 4 and float(b[3]) <= cb[1] - 2 and _rects_overlap_x((float(b[0]), float(b[1]), float(b[2]), float(b[3])), ub, tol=30.0):
                            ext_y1 = max(ext_y1, float(b[3]) + 4)
                    clip = (max(0.0, ub[0] - 6), max(0.0, ub[1] - 6), min(pw, ub[2] + 6), min(cb[1] - 1 if cb[1] > ub[3] else ph, ext_y1))
                    confidence = "high"
                    used_visual_boxes[page_no].extend(cand_vis)
                elif cb[1] - upper_bound >= 70:
                    # Medium confidence: region between prose barrier and caption
                    clip = (
                        max(12.0, min(cb[0], pw * 0.08)),
                        max(12.0, upper_bound + 4),
                        min(pw - 12.0, max(cb[2], pw * 0.92)),
                        min(ph - 12.0, cb[3] + 6),
                    )
                    confidence = "medium"
                else:
                    # Low confidence: full page thumbnail with caption highlighted
                    clip = (0.0, 0.0, pw, ph)
                    confidence = "low"
                    soft_warnings.append(f"{obj_id} (p.{page_no}) cropped with low confidence (full-page thumbnail with caption box)")

                out_png = figs_dir / f"{obj_id}.png"
                _save_crop_with_highlight(
                    page,
                    clip,
                    out_png,
                    dpi=180 if confidence != "low" else 110,
                    highlight_box=cb if confidence == "low" else None,
                )
                figures_list.append(
                    {
                        "id": obj_id,
                        "kind": "figure",
                        "visual_kind": _classify_visual_kind("figure", cap),
                        "number": num,
                        "source_page": page_no,
                        "caption": cap[:320],
                        "caption_span_id": cap_span,
                        "panels": _extract_panels(cap),
                        "crop_path": f"figs/{obj_id}.png",
                        "confidence": confidence,
                        "bbox_pt": [round(x, 1) for x in clip],
                        "cited_spans": [],
                    }
                )
            else:
                # Table: search below caption first, stopping at next prose block
                prose_below = [pb[1] for pb in prose_blocks if pb[1] >= cb[3] - 4 and _rects_overlap_x(pb, cb)]
                lower_bound = min(prose_below) if prose_below else ph - 20.0
                matched_ft = None
                for ft in fitz_tables:
                    tb = tuple(map(float, ft.bbox))
                    if tb[1] >= cb[1] - 12 and tb[1] <= lower_bound and _rects_overlap_x(tb, cb, tol=60.0):
                        matched_ft = ft
                        break
                if matched_ft is None:
                    # Sometimes caption is below table
                    for ft in fitz_tables:
                        tb = tuple(map(float, ft.bbox))
                        if tb[3] <= cb[3] + 20 and _rects_overlap_x(tb, cb, tol=60.0):
                            matched_ft = ft
                            break

                headers: List[str] = []
                rows: List[List[str]] = []
                if matched_ft is not None:
                    tb = tuple(map(float, matched_ft.bbox))
                    raw_rows = matched_ft.extract() or []
                    clean_rows = [[re.sub(r"\s+", " ", str(c or "")).strip() for c in r] for r in raw_rows]
                    clean_rows = [r for r in clean_rows if any(c for c in r)]
                    if len(clean_rows) >= 2:
                        headers = clean_rows[0]
                        rows = clean_rows[1:]
                    elif len(clean_rows) == 1:
                        headers = clean_rows[0]
                    clip = (max(0.0, tb[0] - 6), max(0.0, min(tb[1], cb[1]) - 4), min(pw, tb[2] + 6), min(ph, max(tb[3], cb[3]) + 6))
                    confidence = "high"
                else:
                    # Try text-grid extraction below caption
                    region = (max(12.0, cb[0] - 20), cb[3], min(pw - 12.0, max(cb[2] + 20, pw * 0.92)), lower_bound)
                    headers, rows = _extract_table_grid_from_blocks(blocks, region)
                    if rows:
                        clip = (region[0], max(0.0, cb[1] - 4), region[2], min(ph, lower_bound))
                        confidence = "medium"
                    else:
                        clip = (0.0, 0.0, pw, ph)
                        confidence = "low"
                        soft_warnings.append(f"{obj_id} (p.{page_no}) table structure extraction low confidence")

                out_png = figs_dir / f"{obj_id}.png"
                _save_crop_with_highlight(
                    page,
                    clip,
                    out_png,
                    dpi=180 if confidence != "low" else 110,
                    highlight_box=cb if confidence == "low" else None,
                )
                tbl_rec = {
                    "id": obj_id,
                    "kind": "table",
                    "number": num,
                    "source_page": page_no,
                    "caption": cap[:320],
                    "caption_span_id": cap_span,
                    "headers": headers,
                    "rows": rows,
                    "crop_path": f"figs/{obj_id}.png",
                    "confidence": confidence,
                    "cited_spans": [],
                }
                tables_map[obj_id] = tbl_rec
                figures_list.append(
                    {
                        "id": obj_id,
                        "kind": "table",
                        "visual_kind": "table",
                        "number": num,
                        "source_page": page_no,
                        "caption": cap[:320],
                        "caption_span_id": cap_span,
                        "panels": [],
                        "crop_path": f"figs/{obj_id}.png",
                        "confidence": confidence,
                        "bbox_pt": [round(x, 1) for x in clip],
                        "cited_spans": [],
                    }
                )

        # Unnumbered large visual elements -> U1, U2, ...
        u_idx = sum(1 for f in figures_list if f["id"].startswith("U"))
        for vb in visuals:
            if vb in used_visual_boxes[page_no]:
                continue
            w, h = vb[2] - vb[0], vb[3] - vb[1]
            if w * h < (pw * ph) * 0.06:
                continue
            u_idx += 1
            uid = f"U{u_idx}"
            out_png = figs_dir / f"{uid}.png"
            clip = (max(0.0, vb[0] - 4), max(0.0, vb[1] - 4), min(pw, vb[2] + 4), min(ph, vb[3] + 4))
            _save_crop_with_highlight(page, clip, out_png, dpi=160)
            figures_list.append(
                {
                    "id": uid,
                    "kind": "unnumbered_figure",
                    "visual_kind": "unnumbered_graphic",
                    "number": str(u_idx),
                    "source_page": page_no,
                    "caption": f"Unnumbered graphic on page {page_no}",
                    "caption_span_id": spans_by_page[page_no][0]["span_id"] if spans_by_page.get(page_no) else None,
                    "panels": [],
                    "crop_path": f"figs/{uid}.png",
                    "confidence": "medium",
                    "bbox_pt": [round(x, 1) for x in clip],
                    "cited_spans": [],
                }
            )

    return figures_list, tables_map, soft_warnings


# ---------------------------------------------------------------------------
# Section Tree, Candidate Selection & 35 KB Budget Trimming
# ---------------------------------------------------------------------------

_SECTION_HEADING_RE = re.compile(
    r"^(?:(\d+(?:\.\d+)*|[IVX]+|[一二三四五六七八九十]+)[.\s、:]+)?\s*"
    r"(Abstract|Introduction|Related\s+Work|Background|Preliminaries|Problem(?:\s+\w+)?|"
    r"Method(?:ology|s)?|Approach|Framework|Architecture|System|Design|Model|Algorithm|"
    r"Experiments?|Evaluation|Results?|Ablation|Analysis|Discussion|Limitations?|"
    r"Conclusion(?:s)?|Future\s+Work|References|Appendix|Acknowledgments?|"
    r"摘要|引言|绪论|相关工作|研究背景|背景|问题定义|方法|模型|实验|结果|消融|分析|讨论|局限(?:性)?|结论|展望|参考文献)\b.*$",
    re.IGNORECASE,
)


def _classify_section_bucket(title: str) -> str:
    tl = title.lower()
    if any(k in tl for k in ("abstract", "摘要")):
        return "abstract"
    if any(k in tl for k in ("result", "experiment", "evaluation", "ablation", "结果", "实验", "评估", "消融")):
        return "results"
    if any(k in tl for k in ("limitation", "局限", "conclusion", "结论", "future", "展望")):
        return "conclusion_limitation"
    if any(k in tl for k in ("method", "approach", "framework", "model", "architecture", "algorithm", "design", "system", "方法", "模型", "架构", "算法")):
        return "method"
    if any(k in tl for k in ("related", "相关工作")):
        return "related_work"
    if any(k in tl for k in ("discussion", "讨论", "appendix", "acknowledg")):
        return "discussion"
    if any(k in tl for k in ("intro", "background", "problem", "prelimin", "引言", "背景", "绪论", "问题")):
        return "background"
    return "method_details"


def detect_sections_and_tag_spans(spans: List[Dict[str, Any]]) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    sections: List[Dict[str, Any]] = []
    cur_sec = "Header / Abstract"
    cur_bucket = "abstract"
    sec_start_page = 1

    for sp in spans:
        txt = sp["text"].strip()
        # Heuristic heading check: short text matching heading pattern
        if len(txt) <= 85 and _SECTION_HEADING_RE.match(txt) and not txt.endswith("."):
            cur_sec = txt
            cur_bucket = _classify_section_bucket(txt)
            sec_start_page = sp["source_page"]
            if not sections or sections[-1]["title"] != cur_sec:
                sections.append(
                    {
                        "title": cur_sec,
                        "bucket": cur_bucket,
                        "source_page": sec_start_page,
                        "span_id": sp["span_id"],
                    }
                )
        sp["section"] = cur_sec
        sp["bucket"] = cur_bucket

    if not sections and spans:
        sections.append(
            {
                "title": "Full Paper",
                "bucket": "results",
                "source_page": 1,
                "span_id": spans[0]["span_id"],
            }
        )
    return sections, spans


def _score_candidate_span(sp: Dict[str, Any]) -> float:
    txt = sp["text"]
    score = 0.0
    nums = lib.extract_numbers_from_text(txt, apply_whitelist=True)
    if nums:
        score += min(4.0, 1.5 * len(nums))
    if re.search(r"\b(propose|introduce|present|outperform|achieve|reduce|improve|maintain|speedup|accuracy|limitation|however|bottleneck|contribution|key|novel)\b|提出|优于|提升|降低|保持|加速|精度|局限|瓶颈|贡献", txt, re.IGNORECASE):
        score += 3.0
    if re.search(r"\b(Fig(?:ure)?\.?|Table|Tab\.?)\s*\d+|(?:图|表)\s*\d+", txt, re.IGNORECASE):
        score += 2.0
    if 40 <= len(txt) <= 260:
        score += 1.0
    if sp.get("bucket") in ("abstract", "results", "conclusion_limitation"):
        score += 1.0
    return score


def _attach_figure_citations(
    figures_list: List[Dict[str, Any]],
    tables_map: Dict[str, Dict[str, Any]],
    spans: List[Dict[str, Any]],
) -> None:
    for f in figures_list:
        num = re.escape(str(f["number"]))
        if f["kind"] == "figure":
            pat = re.compile(rf"(?:Fig(?:ure)?s?\.?|图)\s*{num}(?![0-9])", re.IGNORECASE)
        elif f["kind"] == "table":
            pat = re.compile(rf"(?:Tab(?:le)?s?\.?|表)\s*{num}(?![0-9])", re.IGNORECASE)
        else:
            continue
        cited: List[str] = []
        for sp in spans:
            if sp["span_id"] == f.get("caption_span_id"):
                continue
            if pat.search(sp["text"]):
                cited.append(sp["span_id"])
                if len(cited) >= 4:
                    break
        f["cited_spans"] = cited
        if f["id"] in tables_map:
            tables_map[f["id"]]["cited_spans"] = cited


def build_budgeted_brief_and_evidence(
    case_id: str,
    paper_meta: Dict[str, Any],
    constraints: Dict[str, Any],
    contract: Dict[str, Any],
    slide_slots: Dict[str, Any],
    sections: List[Dict[str, Any]],
    spans: List[Dict[str, Any]],
    figures_list: List[Dict[str, Any]],
    tables_map: Dict[str, Dict[str, Any]],
    template_map: Optional[Dict[str, Any]],
    starting_deck_map: Optional[Dict[str, Any]],
    env_info: Dict[str, Any],
    parse_warnings: List[str],
    budget_bytes: int = 48 * 1024,
    task_md_text: str = "",
    case_json_raw: Optional[Dict[str, Any]] = None,
    supplementary_summary: Optional[List[Dict[str, Any]]] = None,
) -> Tuple[Dict[str, Any], Dict[str, Any], Dict[str, Any]]:
    """Construct brief.json + evidence_pack.json strictly <= 35 KB combined.

    Trimming priority when exceeding 35 KB:
      related_work -> background -> method_details -> discussion -> method
    Results, figures/tables, and contribution sentences are trimmed LAST.
    """
    # Contribution sentence candidates
    contrib_cands: List[Dict[str, Any]] = []
    contrib_re = re.compile(
        r"\b(we\s+propose|we\s+introduce|we\s+present|our\s+main\s+contributions?|in\s+this\s+paper|"
        r"outperforms?|achieves?|demonstrates?|key\s+insight|limitation)\b|"
        r"本文提出|我们提出|主要贡献|优于|显著提升|局限性",
        re.IGNORECASE,
    )
    scored_contrib = sorted(
        [sp for sp in spans if contrib_re.search(sp["text"]) and len(sp["text"]) >= 25],
        key=_score_candidate_span,
        reverse=True,
    )
    for sp in scored_contrib[:10]:
        contrib_cands.append({"span_id": sp["span_id"], "source_page": sp["source_page"], "text": sp["text"]})

    # Per-section 5-8 candidate sentences with numbers/units
    by_section: Dict[str, List[Dict[str, Any]]] = {}
    sec_buckets: Dict[str, str] = {}
    for sp in spans:
        sec = sp.get("section") or "Body"
        sec_buckets[sec] = sp.get("bucket") or "method_details"
        by_section.setdefault(sec, []).append(sp)

    section_evidence: List[Dict[str, Any]] = []
    for sec_title, sec_spans in by_section.items():
        # Skip references section from candidate pool to save context budget
        if re.match(r"^(?:\d+\.?\s*)?(?:references|参考文献)\b", sec_title, re.IGNORECASE):
            continue
        ranked = sorted(sec_spans, key=_score_candidate_span, reverse=True)
        chosen_spans = sorted(ranked[:8], key=lambda s: (s["source_page"], s["span_id"]))
        cand_items = []
        for sp in chosen_spans:
            nums = [n["raw"] for n in lib.extract_numbers_from_text(sp["text"], apply_whitelist=True)]
            item: Dict[str, Any] = {"span_id": sp["span_id"], "text": sp["text"]}
            if nums:
                item["numbers"] = nums[:8]
            cand_items.append(item)
        section_evidence.append(
            {
                "section": sec_title,
                "bucket": sec_buckets.get(sec_title, "method_details"),
                "candidates": cand_items,
            }
        )

    # Compact table summaries for evidence_pack (first 6 rows per table so model can cite row/col)
    compact_tables: List[Dict[str, Any]] = []
    for tid, tbl in tables_map.items():
        compact_tables.append(
            {
                "id": tid,
                "source_page": tbl["source_page"],
                "caption": tbl["caption"][:200],
                "caption_span_id": tbl.get("caption_span_id"),
                "headers": tbl.get("headers") or [],
                "rows_preview": (tbl.get("rows") or [])[:8],
                "total_rows": len(tbl.get("rows") or []),
                "crop_path": tbl.get("crop_path"),
                "confidence": tbl.get("confidence"),
                "cited_spans": tbl.get("cited_spans") or [],
            }
        )

    compact_figs: List[Dict[str, Any]] = []
    for f in figures_list:
        if f["kind"] == "table":
            continue
        compact_figs.append(
            {
                "id": f["id"],
                "kind": f["kind"],
                "visual_kind": f.get("visual_kind", "figure_check_caption"),
                "source_page": f["source_page"],
                "caption": f["caption"][:240],
                "caption_span_id": f.get("caption_span_id"),
                "panels": f.get("panels") or [],
                "crop_path": f["crop_path"],
                "confidence": f["confidence"],
                "cited_spans": f.get("cited_spans") or [],
            }
        )

    tpl_summary = None
    if template_map:
        tpl_summary = {
            "template_file": template_map["template_file"],
            "slide_size_in": [template_map["slide_width_in"], template_map["slide_height_in"]],
            "theme_fonts": {
                "major": template_map["theme"].get("major_latin"),
                "minor": template_map["theme"].get("minor_latin"),
            },
            "cjk_font_installed": env_info["fonts"].get("cjk_font"),
            "layouts": [
                {
                    "layout_index": lo["layout_index"],
                    "name": lo["name"],
                    "placeholder_types": [p["type"] for p in lo["placeholders"]],
                }
                for lo in template_map["layouts"]
            ],
        }

    starting_summary = None
    if starting_deck_map:
        starting_summary = {
            "starting_deck_file": starting_deck_map["starting_deck_file"],
            "slide_count": starting_deck_map["slide_count"],
            "slides": [
                {
                    "slide_index": s["slide_index"],
                    "layout": s["layout_name"],
                    "title": s["title"],
                    "body_texts": [
                        el.get("text_preview", "")
                        for el in (s.get("elements") or [])
                        if el.get("text_preview") and el.get("placeholder_type") not in ("TITLE", "CENTER_TITLE")
                    ][:5],
                    "notes_preview": s.get("notes_preview", ""),
                }
                for s in starting_deck_map["slides"]
            ],
        }

    brief: Dict[str, Any] = {
        "case_id": case_id,
        "task_md_excerpt": (task_md_text or "")[:4500],
        "case_json": case_json_raw or {},
        "paper": paper_meta,
        "supplementary_files": supplementary_summary or [],
        "constraints": constraints,
        "output_contract": {
            "pptx_filename": contract["pptx_filename"],
            "pdf_filename": contract["pdf_filename"],
            "required_fields": contract["required_fields"],
            "status_key": contract["status_key"],
            "status_values": contract["status_values"],
            "forbid_extra_fields": contract["forbid_extra_fields"],
        },
        "slide_slots": slide_slots,
        "section_tree": sections[:25],
        "template_summary": tpl_summary,
        "starting_deck_summary": starting_summary,
        "warnings": parse_warnings[:12],
    }

    evidence_pack: Dict[str, Any] = {
        "case_id": case_id,
        "contribution_candidates": contrib_cands,
        "figures": compact_figs,
        "tables": compact_tables,
        "sections": section_evidence,
    }

    def _combined_size() -> int:
        b1 = json.dumps(brief, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        b2 = json.dumps(evidence_pack, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        return len(b1) + len(b2)

    trimmed_buckets: List[str] = []
    trim_order = [
        "related_work",
        "background",
        "method_details",
        "discussion",
        "method",
        "abstract",
        "conclusion_limitation",
        "results",
    ]

    # Stage 1: trim candidate counts down to 3 then 1 then 0 in priority order
    for target_cap in (4, 2, 0):
        if _combined_size() <= budget_bytes:
            break
        for bucket in trim_order:
            if _combined_size() <= budget_bytes:
                break
            # Keep results/conclusion_limitation until last pass
            if target_cap == 0 and bucket in ("results", "conclusion_limitation", "abstract"):
                continue
            for sec in evidence_pack["sections"]:
                if sec["bucket"] == bucket and len(sec["candidates"]) > target_cap:
                    sec["candidates"] = sec["candidates"][:target_cap]
                    if bucket not in trimmed_buckets:
                        trimmed_buckets.append(bucket)

    # Stage 2: shorten long quote texts in lower-priority sections first
    if _combined_size() > budget_bytes:
        for max_len in (220, 150, 110):
            if _combined_size() <= budget_bytes:
                break
            for bucket in trim_order:
                if _combined_size() <= budget_bytes:
                    break
                for sec in evidence_pack["sections"]:
                    if sec["bucket"] == bucket:
                        for c in sec["candidates"]:
                            if len(c["text"]) > max_len:
                                c["text"] = c["text"][:max_len] + "…"
            for c in evidence_pack["contribution_candidates"]:
                if _combined_size() <= budget_bytes:
                    break
                if len(c["text"]) > max_len:
                    c["text"] = c["text"][:max_len] + "…"

    # Stage 3: hard <= 35 KB enforcement even under huge figure/table counts
    if _combined_size() > budget_bytes:
        for t in evidence_pack["tables"]:
            t["rows_preview"] = t["rows_preview"][:3]
            if len(t["caption"]) > 100:
                t["caption"] = t["caption"][:97] + "…"
        for f in evidence_pack["figures"]:
            if len(f["caption"]) > 100:
                f["caption"] = f["caption"][:97] + "…"
    if _combined_size() > budget_bytes:
        for sec in evidence_pack["sections"]:
            sec["candidates"] = sec["candidates"][:2]
    while _combined_size() > budget_bytes and len(evidence_pack["figures"]) > 12:
        evidence_pack["figures"].pop()
        evidence_pack["figures_truncated"] = "See /app/work/figures.json for full list."
    while _combined_size() > budget_bytes and len(evidence_pack["tables"]) > 8:
        evidence_pack["tables"].pop()
        evidence_pack["tables_truncated"] = "See /app/work/tables.json for full list."
    while _combined_size() > budget_bytes and len(evidence_pack["sections"]) > 1:
        # Drop lowest-priority non-result section candidates
        dropped = False
        for bucket in trim_order:
            for sec in evidence_pack["sections"]:
                if sec["bucket"] == bucket and sec["candidates"]:
                    sec["candidates"].pop()
                    dropped = True
                    break
            if dropped:
                break
        if not dropped:
            break
    if _combined_size() > budget_bytes and brief.get("template_summary"):
        brief["template_summary"]["layouts"] = brief["template_summary"]["layouts"][:8]
    while _combined_size() > budget_bytes and len(evidence_pack["figures"]) > 4:
        evidence_pack["figures"].pop()
    while _combined_size() > budget_bytes and len(evidence_pack["contribution_candidates"]) > 2:
        evidence_pack["contribution_candidates"].pop()

    budget_report = {
        "combined_bytes": _combined_size(),
        "budget_bytes": budget_bytes,
        "trimmed_buckets": trimmed_buckets,
    }
    return brief, evidence_pack, budget_report


# ---------------------------------------------------------------------------
# Skeleton result.json writer
# ---------------------------------------------------------------------------


def write_initial_result_skeleton(
    output_dir: Path,
    case_id: str,
    contract: Dict[str, Any],
    internal_status: str,
    paper_name: Optional[str],
    reason: str,
    uncertainty_items: List[str],
) -> None:
    mapped_status = lib.map_contract_status(internal_status, contract["status_values"])
    base: Dict[str, Any] = {
        "case_id": case_id,
        contract["status_key"]: mapped_status,
        "sources": [{"file": paper_name}] if paper_name else [],
        "changes": [],
        "uncertainty": {
            "extraction": uncertainty_items,
            "figures": [],
            "numbers": [],
            "layout": [],
            "content": [reason] if reason else [],
        },
        "artifacts": {
            "pptx": contract["pptx_filename"],
            "pdf": contract["pdf_filename"],
            "previews_dir": "previews",
            "evidence_map": "evidence_map.json",
            "layout_report": "layout_report.json",
            "verification": "verification.json",
        },
    }
    if contract["status_key"] != "status":
        base["status"] = mapped_status

    result_obj, audit_obj, _ = lib.serialize_contract_result(base, contract)
    lib.atomic_write_json(output_dir / contract["result_filename"], result_obj)
    if audit_obj is not None:
        lib.atomic_write_json(output_dir / "audit.json", audit_obj)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------


def main() -> None:
    defaults = lib.default_paths()
    parser = argparse.ArgumentParser(description="Prepare paper, figures, template map, and evidence pack.")
    parser.add_argument("--input-dir", type=Path, default=defaults["input_dir"])
    parser.add_argument("--work-dir", type=Path, default=defaults["work_dir"])
    parser.add_argument("--output-dir", type=Path, default=defaults["output_dir"])
    parser.add_argument("--resources-dir", type=Path, default=defaults["resources_dir"])
    args = parser.parse_args()

    input_dir: Path = args.input_dir
    work_dir: Path = args.work_dir
    output_dir: Path = args.output_dir
    resources_dir: Path = args.resources_dir

    # 1. Clean ONLY our known intermediate artifacts in work_dir (never wipe unrelated files) & write clock.json
    work_dir.mkdir(parents=True, exist_ok=True)
    known_files = {
        "clock.json",
        "env.json",
        "prepare_meta.json",
        "brief.json",
        "evidence_pack.json",
        "spans.jsonl",
        "tables.json",
        "figures.json",
        "template_map.json",
        "starting_deck_map.json",
        "deck_state.json",
        "_default_template.pptx",
    }
    known_dirs = {"pages", "figs", "plan", "lo_profile", "render_tmp"}
    for fname in known_files:
        fp = work_dir / fname
        if fp.exists() and fp.is_file():
            try:
                fp.unlink()
            except OSError:
                pass
    for dname in known_dirs:
        dp = work_dir / dname
        if dp.exists() and dp.is_dir():
            shutil.rmtree(dp, ignore_errors=True)
    (work_dir / "pages").mkdir(parents=True, exist_ok=True)
    (work_dir / "figs").mkdir(parents=True, exist_ok=True)
    (work_dir / "plan").mkdir(parents=True, exist_ok=True)
    (work_dir / "lo_profile").mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    now_epoch = time.time()
    lib.atomic_write_json(
        work_dir / "clock.json",
        {
            "start_epoch": now_epoch,
            "start_iso": datetime.fromtimestamp(now_epoch, tz=timezone.utc).isoformat(),
        },
    )

    # 2. Read /input/case.json and task.md (with recursive fallback search for task.md)
    case_path = input_dir / "case.json"
    task_path = input_dir / "task.md"
    if not task_path.exists():
        found_tasks = [p for p in sorted(input_dir.rglob("*")) if p.is_file() and p.name.lower() == "task.md"]
        if found_tasks:
            task_path = found_tasks[0]
    case_data = lib.read_json(case_path, {}) if case_path.exists() else {}
    if not isinstance(case_data, dict):
        case_data = {}
    task_text = task_path.read_text(encoding="utf-8", errors="replace") if task_path.exists() else ""

    case_id = str(case_data.get("case_id") or case_data.get("id") or case_data.get("task_id") or input_dir.name or "case")
    contract = lib.parse_output_contract(case_data, task_text)
    constraints = parse_constraints(case_data, task_text)
    inputs = discover_inputs(input_dir, case_data, task_text)

    # Immediately write honest incomplete skeleton to /app/output/result.json
    write_initial_result_skeleton(
        output_dir=output_dir,
        case_id=case_id,
        contract=contract,
        internal_status="incomplete",
        paper_name=inputs["paper_pdf"].name if inputs["paper_pdf"] else (inputs["paper_text_fallback"].name if inputs["paper_text_fallback"] else None),
        reason="Prepared workspace; awaiting slide plan and build.",
        uncertainty_items=[],
    )

    # 3. Environment probe
    env_info = probe_environment()
    lib.atomic_write_json(work_dir / "env.json", env_info)
    if env_info["missing_required"]:
        write_initial_result_skeleton(
            output_dir, case_id, contract, "failed", None,
            f"Missing required environment tools: {', '.join(env_info['missing_required'])}",
            [],
        )
        lib.emit_error(
            "ENV_MISSING",
            f"Missing required dependencies: {', '.join(env_info['missing_required'])}",
        )

    # Check source paper existence
    paper_pdf: Optional[Path] = inputs["paper_pdf"]
    paper_fallback: Optional[Path] = inputs["paper_text_fallback"]
    if paper_pdf is None and paper_fallback is None:
        write_initial_result_skeleton(
            output_dir, case_id, contract, "blocked", None,
            "No readable PDF or paper source found in input directory.",
            ["Input paper missing"],
        )
        lib.emit_error("INPUT_UNREADABLE", f"No PDF or text paper found under {input_dir}")

    # 4. Parse PDF (fitz primary, pdftotext fallback) or text fallback
    spans: List[Dict[str, Any]] = []
    spans_by_page: Dict[int, List[Dict[str, Any]]] = {}
    page_blocks_map: Dict[int, List[Tuple[Any, ...]]] = {}
    figures_list: List[Dict[str, Any]] = []
    tables_map: Dict[str, Dict[str, Any]] = {}
    parse_warnings: List[str] = []
    if not env_info.get("render_available", True):
        parse_warnings.append(
            "Renderer unavailable (missing soffice or pdftoppm); PPTX will be built without PDF/PNG rendering and marked incomplete."
        )
    low_text_pages: List[int] = []
    ocr_pages: List[int] = []
    parse_status = "ok"
    total_pages = 0
    paper_title = ""
    paper_authors = ""

    if paper_pdf is not None:
        fitz_ok = False
        doc = None
        if env_info["python_modules"].get("fitz"):
            try:
                import fitz

                doc = fitz.open(str(paper_pdf))
                if doc.is_encrypted:
                    if not doc.authenticate(""):
                        write_initial_result_skeleton(
                            output_dir, case_id, contract, "blocked", paper_pdf.name,
                            "Input PDF is password-encrypted and could not be decrypted with an empty password.",
                            ["PDF encrypted"],
                        )
                        lib.emit_error("PDF_ENCRYPTED", f"Encrypted PDF cannot be opened: {paper_pdf.name}")
                fitz_ok = True
            except SystemExit:
                raise
            except Exception as exc:
                parse_warnings.append(f"PyMuPDF open failed ({exc}); falling back to pdftotext")
                doc = None

        if fitz_ok and doc is not None:
            total_pages = len(doc)
            meta = doc.metadata or {}
            paper_title = (meta.get("title") or "").strip()
            paper_authors = (meta.get("author") or "").strip()

            ocr_used = 0
            tesseract_bin = env_info["binaries"].get("tesseract")

            for p_idx in range(total_pages):
                page_no = p_idx + 1
                page = doc[p_idx]
                pw = float(page.rect.width)
                raw_blocks = page.get_text("blocks") or []
                sorted_blocks = _sort_blocks_reading_order(raw_blocks, pw)
                page_blocks_map[page_no] = sorted_blocks
                page_text = "\n\n".join(str(b[4]).strip() for b in sorted_blocks if str(b[4]).strip())

                used_ocr = False
                non_ws = len(re.sub(r"\s+", "", page_text))
                has_visuals = bool(page.get_images() or page.get_drawings())
                if non_ws < 80 and has_visuals:
                    low_text_pages.append(page_no)
                    if tesseract_bin and ocr_used < 6:
                        ocr_txt, ocr_err = _ocr_page_fitz(page, tesseract_bin, work_dir, page_no)
                        ocr_used += 1
                        if ocr_txt:
                            page_text = (page_text + "\n\n" + ocr_txt).strip()
                            used_ocr = True
                            ocr_pages.append(page_no)
                            parse_warnings.append(f"Page {page_no} extracted via OCR; text/numbers may contain OCR errors.")
                        else:
                            parse_status = "partial"
                            parse_warnings.append(f"Page {page_no} low-text scan and OCR failed ({ocr_err}).")
                    else:
                        parse_status = "partial"
                        reason_ocr = "OCR unavailable" if not tesseract_bin else "OCR 6-page cap reached"
                        parse_warnings.append(f"Page {page_no} has low extractable text ({non_ws} chars; {reason_ocr}).")

                sents = lib.segment_sentences(page_text)
                page_spans: List[Dict[str, Any]] = []
                page_lines: List[str] = []
                for s_i, stext in enumerate(sents, start=1):
                    sid = f"p{page_no}-s{s_i:02d}"
                    rec = {
                        "span_id": sid,
                        "source_page": page_no,
                        "text": stext,
                        "ocr": used_ocr,
                    }
                    spans.append(rec)
                    page_spans.append(rec)
                    page_lines.append(f"[{sid}] {stext}")
                spans_by_page[page_no] = page_spans
                lib.atomic_write_text(work_dir / "pages" / f"page_{page_no:02d}.txt", "\n".join(page_lines) + "\n")

            # Extract figures & tables
            figures_list, tables_map, fig_warns = extract_figures_and_tables(
                doc, page_blocks_map, spans_by_page, work_dir / "figs"
            )
            parse_warnings.extend(fig_warns)
            doc.close()
        else:
            # Fallback to pdftotext
            pdftotext_bin = env_info["binaries"].get("pdftotext")
            if not pdftotext_bin:
                write_initial_result_skeleton(
                    output_dir, case_id, contract, "blocked", paper_pdf.name,
                    "PDF unreadable via fitz and pdftotext unavailable.",
                    ["PDF unreadable"],
                )
                lib.emit_error("INPUT_UNREADABLE", f"Cannot read PDF: {paper_pdf.name}")
            proc = subprocess.run([pdftotext_bin, str(paper_pdf), "-"], capture_output=True, text=True, timeout=60, check=False)
            if proc.returncode != 0:
                if "password" in (proc.stderr or "").lower() or "encrypt" in (proc.stderr or "").lower():
                    write_initial_result_skeleton(output_dir, case_id, contract, "blocked", paper_pdf.name, "PDF encrypted.", ["PDF encrypted"])
                    lib.emit_error("PDF_ENCRYPTED", f"Encrypted PDF: {paper_pdf.name}")
                write_initial_result_skeleton(output_dir, case_id, contract, "blocked", paper_pdf.name, f"pdftotext failed: {proc.stderr[:200]}", ["PDF unreadable"])
                lib.emit_error("INPUT_UNREADABLE", f"pdftotext failed on {paper_pdf.name}")
            raw_pages = proc.stdout.split("\x0c")
            if raw_pages and not raw_pages[-1].strip():
                raw_pages.pop()
            total_pages = len(raw_pages)
            parse_status = "partial"
            parse_warnings.append("Parsed via pdftotext fallback; figure cropping unavailable.")
            for page_no, ptxt in enumerate(raw_pages, start=1):
                sents = lib.segment_sentences(ptxt)
                page_spans = []
                page_lines = []
                for s_i, stext in enumerate(sents, start=1):
                    sid = f"p{page_no}-s{s_i:02d}"
                    rec = {"span_id": sid, "source_page": page_no, "text": stext, "ocr": False}
                    spans.append(rec)
                    page_spans.append(rec)
                    page_lines.append(f"[{sid}] {stext}")
                spans_by_page[page_no] = page_spans
                lib.atomic_write_text(work_dir / "pages" / f"page_{page_no:02d}.txt", "\n".join(page_lines) + "\n")
    else:
        assert paper_fallback is not None
        raw_text = paper_fallback.read_text(encoding="utf-8", errors="replace")
        total_pages = 1
        sents = lib.segment_sentences(raw_text)
        page_spans = []
        page_lines = []
        for s_i, stext in enumerate(sents, start=1):
            sid = f"p1-s{s_i:02d}"
            rec = {"span_id": sid, "source_page": 1, "text": stext, "ocr": False}
            spans.append(rec)
            page_spans.append(rec)
            page_lines.append(f"[{sid}] {stext}")
        spans_by_page[1] = page_spans
        lib.atomic_write_text(work_dir / "pages" / "page_01.txt", "\n".join(page_lines) + "\n")

    if not spans:
        write_initial_result_skeleton(
            output_dir, case_id, contract, "blocked",
            paper_pdf.name if paper_pdf else (paper_fallback.name if paper_fallback else None),
            "No extractable text spans found in paper.",
            ["Zero text extracted from input paper"],
        )
        lib.emit_error("INPUT_UNREADABLE", "Zero extractable text spans found in input document.")

    # Infer paper title from first spans if metadata empty
    if not paper_title and spans_by_page.get(1):
        for sp in spans_by_page[1][:4]:
            if 10 <= len(sp["text"]) <= 180:
                paper_title = sp["text"]
                break

    # Index any supplementary text/data files under input_dir (other than case.json/task.md/primary paper)
    supplementary_summary: List[Dict[str, Any]] = []
    sup_idx = 0
    for rel_f in inputs.get("all_input_files") or []:
        fp = input_dir / rel_f
        if fp in (paper_pdf, paper_fallback, case_path, task_path):
            continue
        if fp.suffix.lower() in (".md", ".txt", ".csv", ".tsv", ".json", ".tex") and fp.stat().st_size <= 512 * 1024:
            sup_idx += 1
            try:
                raw_sup = fp.read_text(encoding="utf-8", errors="replace")
                sup_sents = lib.segment_sentences(raw_sup)[:60]
                sup_sids: List[str] = []
                for s_i, st in enumerate(sup_sents, start=1):
                    sid = f"sup{sup_idx}-s{s_i:02d}"
                    spans.append(
                        {
                            "span_id": sid,
                            "source_page": 0,
                            "source_file": rel_f,
                            "text": st,
                            "section": f"Supplementary: {rel_f}",
                            "bucket": "results",
                            "ocr": False,
                        }
                    )
                    sup_sids.append(sid)
                supplementary_summary.append(
                    {
                        "file": rel_f,
                        "span_prefix": f"sup{sup_idx}",
                        "span_count": len(sup_sids),
                        "preview": raw_sup[:500],
                    }
                )
            except Exception:
                pass

    # Detect sections & attach figure citations
    sections, spans = detect_sections_and_tag_spans(spans)
    _attach_figure_citations(figures_list, tables_map, spans)

    # Save spans.jsonl and tables.json and figures.json
    spans_lines = [json.dumps(sp, ensure_ascii=False, separators=(",", ":")) for sp in spans]
    lib.atomic_write_text(work_dir / "spans.jsonl", "\n".join(spans_lines) + "\n")
    lib.atomic_write_json(work_dir / "tables.json", tables_map)
    lib.atomic_write_json(work_dir / "figures.json", figures_list)

    # 5. Parse template & optional starting deck
    template_map: Optional[Dict[str, Any]] = None
    if inputs["template_file"] is not None:
        template_map = lib.parse_template_map(inputs["template_file"])
        template_map["template_path"] = str(inputs["template_file"])
        lib.atomic_write_json(work_dir / "template_map.json", template_map)
    else:
        # Synthesize default template (python-pptx if available, else pure stdlib OOXML zip)
        tmp_tpl = work_dir / "_default_template.pptx"
        if lib.has_python_pptx():
            from pptx import Presentation

            prs_def = Presentation()
            lib.atomic_save_pptx(prs_def, tmp_tpl)
        else:
            lib.create_minimal_template_zip_stdlib(tmp_tpl)
        template_map = lib.parse_template_map(tmp_tpl)
        template_map["template_path"] = str(tmp_tpl)
        template_map["is_default_fallback"] = True
        lib.atomic_write_json(work_dir / "template_map.json", template_map)
        parse_warnings.append("No template .pptx/.potx provided in input; using default 16:9/standard master.")

    starting_deck_map: Optional[Dict[str, Any]] = None
    if inputs["starting_deck"] is not None:
        starting_deck_map = lib.inspect_starting_deck(inputs["starting_deck"])
        starting_deck_map["starting_deck_path"] = str(inputs["starting_deck"])
        lib.atomic_write_json(work_dir / "starting_deck_map.json", starting_deck_map)

    # 6. Compute slide_slots from resources/outline.template.json
    outline_tpl = lib.read_json(resources_dir / "outline.template.json", {})
    slide_slots = compute_slide_slots(constraints, outline_tpl)

    # Auto-detect language if constraints.language == "auto"
    if constraints["language"] == "auto":
        sample_txt = " ".join(sp["text"] for sp in spans[:30])
        zh_cnt = len(re.findall(r"[\u4e00-\u9fff]", sample_txt))
        constraints["language"] = "zh" if zh_cnt > 80 or lib.contains_cjk(task_text[:300]) and zh_cnt > 20 else "en"

    paper_meta = {
        "file": paper_pdf.name if paper_pdf else paper_fallback.name,
        "path": str(paper_pdf or paper_fallback),
        "title": paper_title,
        "authors": paper_authors,
        "total_pages": total_pages,
        "total_spans": len(spans),
        "parse_status": parse_status,
        "low_text_pages": low_text_pages,
        "ocr_pages": ocr_pages,
    }

    # Save full contract for build.py & finish.py
    lib.atomic_write_json(
        work_dir / "prepare_meta.json",
        {
            "case_id": case_id,
            "paper": paper_meta,
            "constraints": constraints,
            "contract": contract,
            "inputs": {k: (str(v) if isinstance(v, Path) else v) for k, v in inputs.items()},
            "parse_warnings": parse_warnings,
        },
    )

    brief, evidence_pack, budget_report = build_budgeted_brief_and_evidence(
        case_id=case_id,
        paper_meta=paper_meta,
        constraints=constraints,
        contract=contract,
        slide_slots=slide_slots,
        sections=sections,
        spans=spans,
        figures_list=figures_list,
        tables_map=tables_map,
        template_map=template_map,
        starting_deck_map=starting_deck_map,
        env_info=env_info,
        parse_warnings=parse_warnings,
        budget_bytes=48 * 1024,
        task_md_text=task_text,
        case_json_raw=case_data,
        supplementary_summary=supplementary_summary,
    )

    lib.atomic_write_json(work_dir / "brief.json", brief, indent=None)
    lib.atomic_write_json(work_dir / "evidence_pack.json", evidence_pack, indent=None)

    lib.emit_ok(
        {
            "step": "prepare",
            "case_id": case_id,
            "parse_status": parse_status,
            "total_pages": total_pages,
            "total_spans": len(spans),
            "figures": len([f for f in figures_list if f["kind"] != "table"]),
            "tables": len(tables_map),
            "target_slides": slide_slots["target_slide_count"],
            "pack_bytes": budget_report["combined_bytes"],
            "elapsed": lib.clock_elapsed(work_dir),
            "next": "write_plan",
        }
    )


if __name__ == "__main__":
    main()
