#!/usr/bin/env python3
"""Command 1: prepare.py (v3.0)

Environment probe, multi-source input & contract parsing, homepage
author/affiliation/year extraction, column-aware PDF sentence-span indexing,
1-to-1 figure/table extraction with nearest-table & multi-row header support,
multi-master template & starting-deck inspection, and importance-budgeted
brief.json + evidence_pack.json generation.
"""

from __future__ import annotations

import argparse
import csv
import io
import json
import os
import re
import shutil
import subprocess
import sys
import time
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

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

    missing_required: List[str] = []
    # Do not fail if text-only inputs exist; only flag if fitz and pdftotext are both missing when PDF needed
    pdf_reader_available = bool(mods["fitz"] or pdftotext_bin)
    pdf_render_available = bool(soffice_bin)
    png_render_available = bool(soffice_bin and pdftoppm_bin)

    return {
        "python_modules": mods,
        "pptx_backend": "python-pptx" if (mods["pptx"] and os.environ.get("PPT_FORCE_STDLIB") != "1") else "stdlib_ooxml",
        "pdf_reader_available": pdf_reader_available,
        "pdf_render_available": pdf_render_available,
        "png_render_available": png_render_available,
        "render_available": png_render_available,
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
# Multi-Source Discovery, Task Mode & Constraint Parsing
# ---------------------------------------------------------------------------


def _resolve_input_ref(val: Any, input_dir: Path, warnings: Optional[List[str]] = None) -> Optional[Path]:
    if not isinstance(val, str) or not val.strip():
        return None
    raw = val.strip()
    p = Path(raw)
    if p.is_absolute() and p.exists():
        return p
    cand = input_dir / p
    if cand.exists():
        return cand
    matches = [hit for hit in sorted(input_dir.rglob(p.name)) if hit.is_file()]
    if len(matches) == 1:
        return matches[0]
    if len(matches) > 1:
        if warnings is not None:
            rels = [_rel_str(m, input_dir) for m in matches[:4]]
            warnings.append(f"Ambiguous input reference '{raw}' matched multiple files {rels}; skipped auto-binding.")
        return None
    if warnings is not None:
        warnings.append(f"Declared input reference '{raw}' not found under input directory.")
    return None


def _rel_str(p: Path, input_dir: Path) -> str:
    try:
        return str(p.relative_to(input_dir)).replace("\\", "/")
    except ValueError:
        return p.name


def _score_primary_pdf_candidate(p: Path, input_dir: Path) -> Tuple[int, int]:
    """Higher score = more likely to be the primary paper rather than a supplement."""
    rel_low = _rel_str(p, input_dir).lower()
    name_low = p.name.lower()
    score = 0
    if any(k in rel_low for k in ("supp", "supplement", "appendix", "extra", "notes", "slide", "poster", "review", "checklist")):
        score -= 50
    if any(k in name_low for k in ("paper", "manuscript", "main", "article", "preprint", "camera_ready")):
        score += 30
    if len(p.relative_to(input_dir).parts) == 1:
        score += 10
    size = p.stat().st_size if p.exists() else 0
    return (score, size)


def discover_inputs(input_dir: Path, case_data: Dict[str, Any], task_text: str) -> Dict[str, Any]:
    """Build unified multi-source manifest distinguishing primary paper, supplements, template, and starting deck."""
    paper_pdf: Optional[Path] = None
    paper_text_fallback: Optional[Path] = None
    template_file: Optional[Path] = None
    starting_deck: Optional[Path] = None
    explicit_supplements: List[Path] = []
    discovery_warnings: List[str] = []

    # 1. Explicit keys in case.json
    for k in ("paper_pdf", "paper", "pdf", "source_pdf", "document", "manuscript", "main_paper"):
        p = _resolve_input_ref(case_data.get(k), input_dir, discovery_warnings)
        if p and p.suffix.lower() == ".pdf":
            paper_pdf = p
            break
        elif p and p.suffix.lower() in (".md", ".txt", ".tex", ".docx"):
            paper_text_fallback = p

    for k in ("template", "template_pptx", "template_potx", "template_file", "template_path", "slide_template", "target_template"):
        p = _resolve_input_ref(case_data.get(k), input_dir, discovery_warnings)
        if p and p.suffix.lower() in (".pptx", ".potx"):
            template_file = p
            break

    for k in ("starting_deck", "existing_deck", "base_deck", "draft_deck", "input_deck", "source_deck"):
        p = _resolve_input_ref(case_data.get(k), input_dir, discovery_warnings)
        if p and p.suffix.lower() in (".pptx", ".potx"):
            starting_deck = p
            break

    for container_key in ("inputs", "materials", "files", "artifacts", "supplementary", "supplements"):
        container = case_data.get(container_key)
        is_supp_container = container_key in ("supplementary", "supplements")
        if isinstance(container, dict):
            for ck, cv in container.items():
                cv_role = (cv.get("role") or cv.get("type") or "").lower() if isinstance(cv, dict) else ""
                p = _resolve_input_ref(cv if isinstance(cv, str) else (cv.get("path") or cv.get("file") if isinstance(cv, dict) else None), input_dir, discovery_warnings)
                if not p:
                    continue
                ckl = f"{ck.lower()} {cv_role}"
                if p.suffix.lower() == ".pdf":
                    if is_supp_container or any(w in ckl for w in ("supp", "appendix", "extra")):
                        explicit_supplements.append(p)
                    elif paper_pdf is None and (any(w in ckl for w in ("paper", "manuscript", "main", "primary")) or paper_text_fallback is None):
                        paper_pdf = p
                    else:
                        explicit_supplements.append(p)
                elif p.suffix.lower() in (".pptx", ".potx"):
                    if any(w in ckl for w in ("start", "exist", "draft", "base", "edit")) and starting_deck is None:
                        starting_deck = p
                    elif any(w in ckl for w in ("template", "master", "theme", "target")) and template_file is None:
                        template_file = p
                elif p.suffix.lower() in (".md", ".txt", ".tex", ".docx", ".csv", ".tsv", ".json"):
                    if not is_supp_container and not any(w in ckl for w in ("supp", "appendix", "extra")) and any(w in ckl for w in ("paper", "manuscript", "main", "primary")) and paper_text_fallback is None:
                        paper_text_fallback = p
                    else:
                        explicit_supplements.append(p)
        elif isinstance(container, list):
            for item in container:
                raw = item if isinstance(item, str) else (item.get("path") or item.get("file") if isinstance(item, dict) else None)
                role = (item.get("role") or item.get("type") or "").lower() if isinstance(item, dict) else ""
                p = _resolve_input_ref(raw, input_dir, discovery_warnings)
                if not p:
                    continue
                if p.suffix.lower() == ".pdf":
                    if is_supp_container or any(w in role for w in ("supp", "appendix", "extra")):
                        explicit_supplements.append(p)
                    elif any(w in role for w in ("paper", "manuscript", "main", "primary")) and paper_pdf is None:
                        paper_pdf = p
                    elif paper_pdf is None and not any(w in p.name.lower() for w in ("supp", "appendix")):
                        paper_pdf = p
                    else:
                        explicit_supplements.append(p)
                elif p.suffix.lower() in (".pptx", ".potx"):
                    if any(w in role for w in ("start", "exist", "draft", "base")) and starting_deck is None:
                        starting_deck = p
                    elif (p.suffix.lower() == ".potx" or "template" in role) and template_file is None:
                        template_file = p
                elif p.suffix.lower() in (".md", ".txt", ".tex", ".docx", ".csv", ".tsv", ".json"):
                    if not is_supp_container and any(w in role for w in ("paper", "manuscript", "main", "primary")) and paper_text_fallback is None:
                        paper_text_fallback = p
                    else:
                        explicit_supplements.append(p)

    # 2. Full recursive directory scan (strictly respecting explicitly declared roles!)
    explicit_supp_resolved = {p.resolve() for p in explicit_supplements}
    all_files = sorted([p for p in input_dir.rglob("*") if p.is_file() and not p.name.startswith(".")])
    all_pdfs = [p for p in all_files if p.suffix.lower() == ".pdf" and p.resolve() not in explicit_supp_resolved]

    if paper_pdf is None and paper_text_fallback is None and all_pdfs:
        ranked_pdfs = sorted(all_pdfs, key=lambda x: _score_primary_pdf_candidate(x, input_dir), reverse=True)
        paper_pdf = ranked_pdfs[0]
    elif paper_pdf is None and paper_text_fallback is not None and all_pdfs:
        # Preserve an explicitly declared text manuscript over unlabelled/supplementary PDFs
        for cand_pdf in all_pdfs:
            explicit_supplements.append(cand_pdf)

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

    # Determine explicit task_mode: honor case.json declaration first, then infer cleanly
    declared_mode = str(case_data.get("task_mode") or case_data.get("mode") or "").strip().lower()
    if declared_mode in ("create_from_template", "create", "new"):
        task_mode = "create_from_template"
        if template_file is None and starting_deck is not None:
            template_file = starting_deck
            starting_deck = None
    elif declared_mode in ("edit_starting_deck", "edit", "update") and starting_deck is not None:
        task_mode = "edit_starting_deck"
        template_file = starting_deck
    elif declared_mode in ("adapt_to_template", "adapt", "retheme") and starting_deck is not None and template_file is not None:
        task_mode = "adapt_to_template"
    elif starting_deck is not None and template_file is not None and starting_deck.resolve() != template_file.resolve():
        task_mode = "adapt_to_template"
    elif starting_deck is not None:
        task_mode = "edit_starting_deck"
        template_file = starting_deck
    else:
        task_mode = "create_from_template"

    if paper_pdf is None and paper_text_fallback is None:
        for p in all_files:
            if p.name.lower() not in ("task.md", "case.json", "readme.md") and p.suffix.lower() in (".md", ".txt", ".tex", ".docx"):
                paper_text_fallback = p
                break

    # Collect ALL supplementary readable files (including secondary PDFs, CSVs, JSONs, MDs, TXTs, DOCXs)
    skip_meta = {
        (input_dir / "case.json").resolve(),
        (input_dir / "task.md").resolve(),
    }
    primary_set = {p.resolve() for p in (paper_pdf, paper_text_fallback, template_file, starting_deck) if p is not None}
    supp_files: List[Path] = []
    seen_supp: Set[Path] = set()
    for p in explicit_supplements + all_files:
        rp = p.resolve()
        if rp in primary_set or rp in skip_meta or rp in seen_supp:
            continue
        if p.name.lower() in ("case.json", "task.md"):
            continue
        if p.suffix.lower() in (".pdf", ".md", ".txt", ".tex", ".docx", ".csv", ".tsv", ".json"):
            seen_supp.add(rp)
            supp_files.append(p)

    # Unified sources manifest
    sources_manifest: List[Dict[str, Any]] = []
    if paper_pdf:
        sources_manifest.append({"role": "primary_paper", "source_file": _rel_str(paper_pdf, input_dir), "kind": "pdf", "path": str(paper_pdf)})
    elif paper_text_fallback:
        sources_manifest.append({"role": "primary_paper", "source_file": _rel_str(paper_text_fallback, input_dir), "kind": paper_text_fallback.suffix.lower().lstrip("."), "path": str(paper_text_fallback)})
    if paper_pdf and paper_text_fallback:
        supp_files.insert(0, paper_text_fallback)
    for sf in supp_files:
        sources_manifest.append({"role": "supplementary", "source_file": _rel_str(sf, input_dir), "kind": sf.suffix.lower().lstrip("."), "path": str(sf)})
    if template_file:
        sources_manifest.append({"role": "template", "source_file": _rel_str(template_file, input_dir), "kind": template_file.suffix.lower().lstrip("."), "path": str(template_file)})
    if starting_deck:
        sources_manifest.append({"role": "starting_deck", "source_file": _rel_str(starting_deck, input_dir), "kind": starting_deck.suffix.lower().lstrip("."), "path": str(starting_deck)})

    return {
        "task_mode": task_mode,
        "paper_pdf": paper_pdf,
        "paper_text_fallback": paper_text_fallback,
        "supplementary_files": supp_files,
        "template_file": template_file,
        "starting_deck": starting_deck,
        "sources_manifest": sources_manifest,
        "all_input_files": [_rel_str(p, input_dir) for p in all_files],
        "discovery_warnings": discovery_warnings,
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

    duration_sec: Optional[float] = None
    duration_min: Optional[float] = None

    raw_dur_sec = _pick("duration_sec", "duration_seconds", "time_limit_sec", "talk_seconds")
    if raw_dur_sec is not None:
        m = re.search(r"(\d+(?:\.\d+)?)", str(raw_dur_sec))
        if m:
            duration_sec = float(m.group(1))
            duration_min = round(duration_sec / 60.0, 3)

    raw_dur = _pick("duration_min", "duration_minutes", "talk_minutes", "time_limit_min", "duration")
    if duration_sec is None and raw_dur is not None:
        if isinstance(raw_dur, (int, float)):
            duration_min = float(raw_dur)
            duration_sec = duration_min * 60.0
        else:
            s_dur = str(raw_dur).strip()
            m_comp = re.search(
                r"(\d+(?:\.\d+)?)\s*(?:minutes?|mins?|min|m|分钟|分)\s*(?:and\s+)?(\d+(?:\.\d+)?)\s*(?:seconds?|secs?|sec|s|秒)\b",
                s_dur,
                re.IGNORECASE,
            )
            m_sec = re.search(r"(\d+(?:\.\d+)?)\s*(?:seconds?|secs?|sec|s|秒)\b", s_dur, re.IGNORECASE)
            m_min = re.search(r"(\d+(?:\.\d+)?)\s*(?:minutes?|mins?|min|m|分钟|分)\b", s_dur, re.IGNORECASE)
            if m_comp:
                duration_sec = float(m_comp.group(1)) * 60.0 + float(m_comp.group(2))
                duration_min = round(duration_sec / 60.0, 3)
            elif m_sec and not m_min:
                duration_sec = float(m_sec.group(1))
                duration_min = round(duration_sec / 60.0, 3)
            elif m_min:
                duration_min = float(m_min.group(1))
                duration_sec = duration_min * 60.0
            else:
                m_num = re.search(r"(\d+(?:\.\d+)?)", s_dur)
                if m_num:
                    duration_min = float(m_num.group(1))
                    duration_sec = duration_min * 60.0

    if duration_sec is None and task_text:
        m_comp = re.search(
            r"\b(\d+(?:\.\d+)?)\s*(?:minutes?|mins?|min|m|分钟|分)\s*(?:and\s+)?(\d+(?:\.\d+)?)\s*(?:seconds?|secs?|sec|s|秒)\b",
            task_text,
            re.IGNORECASE,
        )
        if m_comp:
            duration_sec = float(m_comp.group(1)) * 60.0 + float(m_comp.group(2))
            duration_min = round(duration_sec / 60.0, 3)
        else:
            m_min = re.search(r"(\d+(?:\.\d+)?)\s*(?:-|\s)?(?:minutes?|mins?|分钟)", task_text, re.IGNORECASE)
            m_sec = re.search(r"(\d+(?:\.\d+)?)\s*(?:-|\s)?(?:seconds?|secs?|秒)", task_text, re.IGNORECASE)
            if m_sec and (not m_min or m_sec.start() < m_min.start()):
                duration_sec = float(m_sec.group(1))
                duration_min = round(duration_sec / 60.0, 3)
            elif m_min:
                duration_min = float(m_min.group(1))
                duration_sec = duration_min * 60.0

    exact_slides = _pick("exact_slides", "slide_count", "target_slides", "num_slides")
    min_slides = _pick("min_slides", "slide_min")
    max_slides = _pick("max_slides", "slide_max", "slide_limit")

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
        if max_slides is None:
            m_mx = re.search(
                r"(?:no\s+more\s+than|not\s+exceed(?:ing)?|at\s+most|up\s+to|max(?:imum)?(?:\s+of)?|<=|≤|不超过|最多|至多)\s*(\d+)\s*(?:slides?|页)",
                task_text,
                re.IGNORECASE,
            )
            if m_mx:
                max_slides = int(m_mx.group(1))
        if min_slides is None:
            m_mn = re.search(
                r"(?:no\s+(?:fewer|less)\s+than|at\s+least|min(?:imum)?(?:\s+of)?|>=|≥|不少于|至少)\s*(\d+)\s*(?:slides?|页)",
                task_text,
                re.IGNORECASE,
            )
            if m_mn:
                min_slides = int(m_mn.group(1))
        if exact_slides is None and max_slides is None and min_slides is None:
            m_ex = re.search(
                r"(?:exactly|strictly|恰好|严格|共)\s*(\d+)\s*(?:slides?|页)|(\d+)\s*-\s*slide\b",
                task_text,
                re.IGNORECASE,
            )
            if m_ex:
                exact_slides = int(m_ex.group(1) or m_ex.group(2))

    if exact_slides is not None:
        exact_slides = max(1, int(exact_slides))
        min_slides = exact_slides
        max_slides = exact_slides
    else:
        min_slides = max(1, int(min_slides)) if min_slides is not None else None
        max_slides = max(1, int(max_slides)) if max_slides is not None else None

    language = _pick("language", "output_language", "lang") or "auto"
    final_dur_min = float(duration_min) if duration_min is not None else 10.0
    final_dur_sec = float(duration_sec) if duration_sec is not None else round(final_dur_min * 60.0, 1)

    return {
        "audience": str(audience),
        "duration_min": round(final_dur_min, 3),
        "duration_sec": round(final_dur_sec, 1),
        "duration_explicit": duration_sec is not None,
        "exact_slides": exact_slides,
        "min_slides": min_slides,
        "max_slides": max_slides,
        "language": str(language),
    }


def compute_slide_slots(constraints: Dict[str, Any], outline_tpl: Dict[str, Any]) -> Dict[str, Any]:
    """Compute recommended slide_slots with explicit covers[] so <=4-slide decks never self-contradict."""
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
        target_n = max(1, target_n)

    # Compact multi-element slots for short talks (<= 4 slides) so all 5 core narrative roles remain on content slides!
    if target_n <= 4:
        compact_templates = {
            1: [("conclusion", ["problem", "method", "result", "limitation", "conclusion"])],
            2: [("method", ["problem", "method"]), ("conclusion", ["result", "limitation", "conclusion"])],
            3: [("title", ["title"]), ("method", ["problem", "method"]), ("conclusion", ["result", "limitation", "conclusion"])],
            4: [
                ("title", ["title"]),
                ("method", ["problem", "method"]),
                ("result", ["result"]),
                ("conclusion", ["limitation", "conclusion"]),
            ],
        }
        pairs = compact_templates[target_n]
        slots = [
            {
                "slide_no": i + 1,
                "recommended_role": r,
                "recommended_covers": cov,
                "auto_generated": (r == "title" and cov == ["title"]),
            }
            for i, (r, cov) in enumerate(pairs)
        ]
        return {
            "profile_id": f"ultra_compact_{target_n}slides",
            "target_slide_count": target_n,
            "min_slides": target_min,
            "max_slides": target_max,
            "exact_slides": exact,
            "slots": slots,
            "note": "Compact talk: use each slide's covers[] list to carry multiple narrative roles (e.g. problem+method, limitation+conclusion).",
        }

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
            if "limitation" in roles and target_n == 5:
                roles.remove("limitation")
            elif "title" in roles and target_n >= len(lib.CORE_ROLES):
                roles.remove("title")
            else:
                roles.pop()

    exp_i = 0
    while len(roles) < target_n:
        add_r = expand_order[exp_i % len(expand_order)]
        exp_i += 1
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

    slots = []
    for i, r in enumerate(roles):
        cov = [r]
        if target_n == 5 and r == "conclusion" and "limitation" not in roles:
            cov = ["limitation", "conclusion"]
        slots.append(
            {
                "slide_no": i + 1,
                "recommended_role": r,
                "recommended_covers": cov,
                "auto_generated": r in ("title", "references"),
            }
        )
    return {
        "profile_id": chosen.get("id", "custom"),
        "target_slide_count": len(slots),
        "min_slides": target_min,
        "max_slides": target_max,
        "exact_slides": exact,
        "slots": slots,
        "note": "Model may adjust content roles within min/max bounds; use covers[] when one slide carries multiple narrative elements.",
    }


# ---------------------------------------------------------------------------
# Homepage Author / Affiliation / Year Extraction
# ---------------------------------------------------------------------------


def extract_paper_header_meta(
    first_page_blocks: List[Tuple[Any, ...]],
    first_page_spans: List[Dict[str, Any]],
    pdf_meta: Dict[str, Any],
    fallback_file: str,
) -> Dict[str, str]:
    """Extract clean title, authors, affiliation, year, and byline from page-1 top blocks + PDF metadata."""
    meta_title = str((pdf_meta or {}).get("title") or "").strip()
    meta_author = str((pdf_meta or {}).get("author") or "").strip()
    if meta_title.lower() in ("untitled", "document", "microsoft word", "latex", "none"):
        meta_title = ""

    # Collect lines strictly before Abstract / Introduction from top of page 1
    header_lines: List[str] = []
    if first_page_blocks:
        top_sorted = sorted(first_page_blocks, key=lambda b: (round(float(b[1]), 1), round(float(b[0]), 1)))
        for b in top_sorted:
            raw = str(b[4] or "").strip()
            if not raw:
                continue
            stop_hit = False
            for ln in raw.splitlines():
                ls = re.sub(r"\s+", " ", ln).strip()
                if not ls:
                    continue
                if re.match(r"^(?:abstract|摘要|1[\.\s]+introduction|1[\.\s]+引言|keywords?|关键词)\b", ls, re.IGNORECASE):
                    stop_hit = True
                    break
                header_lines.append(ls)
            if stop_hit or len(header_lines) >= 14:
                break
    elif first_page_spans:
        for sp in first_page_spans[:6]:
            txt = sp["text"].strip()
            if re.match(r"^(?:abstract|摘要|1[\.\s]+introduction|1[\.\s]+引言)\b", txt, re.IGNORECASE):
                break
            header_lines.append(txt)

    def _looks_like_author_line(line: str) -> bool:
        s = line.strip()
        if not s or len(s) > 140:
            return False
        if "@" in s or "·" in s or "•" in s:
            return True
        if re.search(r"\b[A-Z][a-zA-Z\-]+\s+[A-Z][a-zA-Z\-]+(?:\s*,\s*|\s+and\s+)[A-Z][a-zA-Z\-]+\s+[A-Z][a-zA-Z\-]+", s):
            return True
        if re.search(r"[A-Z][a-z]+\s+[A-Z][a-z]+\s*[\d\*†‡]+", s):
            return True
        if len(s.split(",")) >= 2 and len(s) <= 95 and not re.search(r"\b(using|with|for|via|from|into|toward|towards)\b", s, re.IGNORECASE):
            return True
        return False

    title = meta_title
    title_end_idx = 0
    if not title and header_lines:
        # First 1-2 lines before author/affiliation cues form title
        t_parts: List[str] = []
        for idx, ln in enumerate(header_lines[:3]):
            if idx > 0 and (
                "@" in ln
                or _looks_like_author_line(ln)
                or re.search(r"\b(university|institute|lab|laboratory|department|college|research|corp|inc|china|usa|20\d{2})\b|大学|学院|研究所|实验室", ln, re.IGNORECASE)
            ):
                break
            t_parts.append(ln)
            title_end_idx = idx + 1
            if len(" ".join(t_parts)) >= 45 and idx == 0 and not ln.endswith((":", "-", "–")):
                if idx + 1 < len(header_lines):
                    nxt = header_lines[idx + 1]
                    if _looks_like_author_line(nxt) or re.search(r"(?:20\d{2}|university|lab|大学|学院)", nxt, re.IGNORECASE):
                        break
        title = " ".join(t_parts).strip()
    elif title and header_lines:
        # Skip header lines overlapping with meta_title
        t_norm = re.sub(r"\W+", "", title.lower())
        for idx, ln in enumerate(header_lines[:4]):
            ln_norm = re.sub(r"\W+", "", ln.lower())
            if ln_norm and (ln_norm in t_norm or t_norm[:20] in ln_norm):
                title_end_idx = idx + 1

    post_title_lines = header_lines[title_end_idx:] if title_end_idx < len(header_lines) else []
    authors = meta_author
    affiliations: List[str] = []
    year = ""

    # Search year from PDF metadata or page-1 header
    for cand_str in [str((pdf_meta or {}).get("creationDate") or ""), " ".join(post_title_lines), " ".join(header_lines)]:
        m_y = re.search(r"\b((?:19|20)\d{2})\b", cand_str)
        if m_y:
            y_val = int(m_y.group(1))
            if 1980 <= y_val <= 2035:
                year = str(y_val)
                break

    affil_re = re.compile(
        r"\b(university|institute|lab(?:oratory)?|department|dept\.?|school|college|research|center|centre|academy|google|meta|microsoft|nvidia|openai|anthropic|deepmind|mit|stanford|cmu|berkeley|tsinghua|peking)\b|"
        r"大学|学院|研究所|研究院|实验室|中心",
        re.IGNORECASE,
    )

    for ln in post_title_lines:
        clean_ln = re.sub(r"\S+@\S+", "", ln).strip(" ,;·•|")
        if not clean_ln or len(clean_ln) > 160:
            continue
        # Handle combined line like "Alice Chen, Bob Lin, Carol Wu · Research Lab (2025)" or "Author1, Author2 | Lab"
        if re.search(r"[·•|]", clean_ln) and affil_re.search(clean_ln):
            segs = [s.strip() for s in re.split(r"[·•|]", clean_ln) if s.strip()]
            for seg in segs:
                seg_no_yr = re.sub(r"[\(（]\s*(?:19|20)\d{2}\s*[\)）]", "", seg).strip(" ,")
                if affil_re.search(seg_no_yr):
                    if seg_no_yr and seg_no_yr not in affiliations:
                        affiliations.append(seg_no_yr)
                elif not authors and len(seg_no_yr) >= 3:
                    authors = seg_no_yr
            continue
        if affil_re.search(clean_ln):
            aff_clean = re.sub(r"[\(（]\s*(?:19|20)\d{2}\s*[\)）]", "", clean_ln).strip(" ,")
            if aff_clean and aff_clean not in affiliations:
                affiliations.append(aff_clean)
        elif not authors:
            # Looks like an author line (short/medium, names, no full prose sentence ending in period)
            if not clean_ln.endswith(".") or len(clean_ln.split()) <= 12:
                if not re.match(r"^(?:arXiv|Preprint|Proceedings|Accepted|Published|Under review)", clean_ln, re.IGNORECASE):
                    authors = re.sub(r"[\(（]\s*(?:19|20)\d{2}\s*[\)）]", "", clean_ln).strip(" ,")

    affiliation = "; ".join(affiliations[:3])

    # Build clean academic byline
    byline_parts: List[str] = []
    if authors:
        byline_parts.append(authors)
    if affiliation and affiliation.lower() not in authors.lower():
        byline_parts.append(affiliation)
    byline = " · ".join(byline_parts)
    if year and year not in byline:
        byline = f"{byline} ({year})" if byline else year

    return {
        "title": title or fallback_file,
        "authors": authors,
        "affiliation": affiliation,
        "year": year,
        "byline": byline,
    }


# ---------------------------------------------------------------------------
# PDF Parsing, Column-Aware Extraction, DOCX/CSV/Text Extraction & OCR
# ---------------------------------------------------------------------------


def _sort_blocks_reading_order(blocks: List[Tuple[Any, ...]], page_w: float) -> List[Tuple[Any, ...]]:
    text_blocks = [b for b in blocks if len(b) >= 5 and isinstance(b[4], str) and b[4].strip()]
    if len(text_blocks) <= 3:
        return sorted(text_blocks, key=lambda b: (round(b[1], 1), round(b[0], 1)))

    mid_x = page_w * 0.5
    left_col = [b for b in text_blocks if b[2] <= mid_x + page_w * 0.04]
    right_col = [b for b in text_blocks if b[0] >= mid_x - page_w * 0.04]
    wide_blocks = [b for b in text_blocks if b not in left_col and b not in right_col]

    if len(left_col) >= 2 and len(right_col) >= 2:
        col_top = min(min(b[1] for b in left_col), min(b[1] for b in right_col))
        top_wide = sorted([b for b in wide_blocks if b[1] < col_top + 10], key=lambda b: (b[1], b[0]))
        bot_wide = sorted([b for b in wide_blocks if b[1] >= col_top + 10], key=lambda b: (b[1], b[0]))
        left_sorted = sorted(left_col, key=lambda b: (b[1], b[0]))
        right_sorted = sorted(right_col, key=lambda b: (b[1], b[0]))
        return top_wide + left_sorted + right_sorted + bot_wide

    return sorted(text_blocks, key=lambda b: (round(b[1], 1), round(b[0], 1)))


def _extract_docx_text(docx_path: Path) -> str:
    """Pure stdlib DOCX text extractor (reads word/document.xml)."""
    W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    try:
        with zipfile.ZipFile(docx_path, "r") as zf:
            if "word/document.xml" not in zf.namelist():
                return ""
            root = ET.fromstring(zf.read("word/document.xml"))
            paras: List[str] = []
            for p in root.findall(f".//{{{W_NS}}}p"):
                txt = "".join(t.text or "" for t in p.findall(f".//{{{W_NS}}}t")).strip()
                if txt:
                    paras.append(txt)
            return "\n\n".join(paras)
    except Exception:
        return ""


def _ocr_page_fitz(page: Any, tesseract_bin: str, work_dir: Path, page_no: int) -> Tuple[str, Optional[str]]:
    tmp_img = work_dir / f"_ocr_p{page_no:02d}.png"
    try:
        pix = page.get_pixmap(dpi=200)
        pix.save(str(tmp_img))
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
# Figure & Table Detection / 1-to-1 Column-Aware Matching / Multi-Row Headers
# ---------------------------------------------------------------------------

_FIG_CAP_RE = re.compile(
    r"^\s*(?:Supplementary\s+Figure|Supp\.?\s*Fig\.?|Figure|Fig\.?|附图|图)\s*([A-Za-z]?\d+[a-zA-Z]?)\s*([:.：\-–—]|\s+)(.+)$",
    re.IGNORECASE | re.DOTALL,
)
_TAB_CAP_RE = re.compile(
    r"^\s*(?:Supplementary\s+Table|Supp\.?\s*Tab\.?|Table|Tab\.?|附表|表)\s*([A-Za-z]?\d+[a-zA-Z]?)\s*([:.：\-–—]|\s+)(.+)$",
    re.IGNORECASE | re.DOTALL,
)

# Prose verbs that indicate an in-text reference ("Figure 2 shows ...") rather than a true caption!
_PROSE_REF_LEAD_RE = re.compile(
    r"^(?:shows?|illustrates?|compares?|demonstrates?|presents?|depicts?|summarizes?|plots?|reports?|"
    r"highlights?|lists?|gives?|displays?|reveals?|confirms?|validates?|is\s+shown|are\s+shown|"
    r"in\s+|of\s+|and\s+|further|also|can\s+be|we\s+|see\s+|"
    r"展示|表明|对比|给出|显示|说明|可见|汇总|列出|报告|呈现)",
    re.IGNORECASE,
)


def _is_true_caption(sep: str, body: str, full_text: str) -> bool:
    """Reject body prose references like 'Figure 2 shows ...' while accepting real captions."""
    sep_clean = (sep or "").strip()
    body_clean = (body or "").strip()
    if not body_clean:
        return False
    # If there is an explicit caption separator (: . ： — – -), it's almost always a caption
    # unless it's 'Fig. 2. We observe...' -> check if body starts with lowercase prose verb
    if sep_clean in (":", "：", "—", "–", "-"):
        return True
    if _PROSE_REF_LEAD_RE.match(body_clean):
        return False
    if sep_clean == ".":
        # 'Figure 2. Architecture overview...' is valid caption; 'Figure 2. shows...' already rejected above
        return len(full_text) <= 420
    # Space-only separator (e.g. '图 1 系统框架图' or 'Table 1 Main results')
    if len(full_text) > 260:
        return False
    # Reject lowercase English sentence continuation without punctuation
    if re.match(r"^[a-z]", body_clean):
        return False
    return True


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
    for m in re.finditer(r"\(([a-h])\)|\[([a-h])\]|(?:^|[\s,;:])([a-h])\)", caption):
        ch = m.group(1) or m.group(2) or m.group(3)
        if ch and ch not in panels:
            panels.append(ch)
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


def _horiz_overlap_ratio(r1: Tuple[float, float, float, float], r2: Tuple[float, float, float, float]) -> float:
    inter = max(0.0, min(r1[2], r2[2]) - max(r1[0], r2[0]))
    denom = max(1.0, min(r1[2] - r1[0], r2[2] - r2[0]))
    return inter / denom


def _rects_overlap_x(r1: Tuple[float, float, float, float], r2: Tuple[float, float, float, float], tol: float = 12.0) -> bool:
    return not (r1[2] + tol < r2[0] or r2[2] + tol < r1[0])


def _column_band(bbox: Tuple[float, float, float, float], page_w: float) -> str:
    mid = page_w * 0.5
    if bbox[2] <= mid + page_w * 0.04:
        return "left"
    if bbox[0] >= mid - page_w * 0.04:
        return "right"
    return "wide"


def _columns_compatible(cap_col: str, vis_col: str) -> bool:
    if cap_col == "wide":
        return True
    return vis_col == cap_col


def _extract_visual_bboxes(page: Any) -> List[Tuple[float, float, float, float]]:
    """Collect candidate image & column-respecting drawing clusters on a page."""
    pw, ph = float(page.rect.width), float(page.rect.height)
    page_area = max(1.0, pw * ph)
    mid_x = pw * 0.5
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

    draw_boxes: List[Tuple[float, float, float, float]] = []
    try:
        for d in page.get_drawings():
            r = d.get("rect")
            if r is None:
                continue
            x0, y0, x1, y1 = float(r.x0), float(r.y0), float(r.x1), float(r.y1)
            w, h = x1 - x0, y1 - y0
            if (w * h) / page_area > 0.88:
                continue
            if w < 3 and h < 3:
                continue
            draw_boxes.append((max(0.0, x0), max(0.0, y0), min(pw, x1), min(ph, y1)))
    except Exception:
        pass

    # Merge nearby drawing primitives WITHOUT bridging across column gutter (> 14pt gap across mid_x)!
    def _can_merge(a: Tuple[float, float, float, float], b: Tuple[float, float, float, float]) -> bool:
        if a[3] + 16 < b[1] or b[3] + 16 < a[1]:
            return False
        if a[2] + 16 < b[0] or b[2] + 16 < a[0]:
            return False
        # Prevent merging two separate columns across the center gutter if they don't overlap horizontally
        if (a[2] <= mid_x - 4 and b[0] >= mid_x + 4) or (b[2] <= mid_x - 4 and a[0] >= mid_x + 4):
            return False
        return True

    clusters: List[Tuple[float, float, float, float]] = []
    for db in draw_boxes:
        merged = False
        for i, cl in enumerate(clusters):
            if _can_merge(cl, db):
                clusters[i] = _rect_union([cl, db])
                merged = True
                break
        if not merged:
            clusters.append(db)

    changed = True
    while changed and len(clusters) > 1:
        changed = False
        new_cl: List[Tuple[float, float, float, float]] = []
        for cl in clusters:
            hit = False
            for i, nc in enumerate(new_cl):
                if _can_merge(nc, cl):
                    new_cl[i] = _rect_union([nc, cl])
                    hit = True
                    changed = True
                    break
            if not hit:
                new_cl.append(cl)
        clusters = new_cl

    for cl in clusters:
        w, h = cl[2] - cl[0], cl[3] - cl[1]
        if w >= 40 and h >= 28 and (w * h) / page_area < 0.85:
            boxes.append(cl)

    return boxes


def _save_crop_with_highlight(
    page: Any,
    clip_rect: Tuple[float, float, float, float],
    out_path: Path,
    dpi: int = 180,
    highlight_box: Optional[Tuple[float, float, float, float]] = None,
) -> None:
    import fitz

    out_path.parent.mkdir(parents=True, exist_ok=True)
    r = fitz.Rect(*clip_rect) & page.rect
    if r.is_empty or r.width < 10 or r.height < 10:
        r = page.rect
    if highlight_box is None:
        pix = page.get_pixmap(clip=r, dpi=dpi)
        pix.save(str(out_path))
        return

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


def _normalize_multirow_table(clean_rows: List[List[str]]) -> Tuple[List[str], List[List[str]]]:
    """Detect and merge 2-row headers (e.g. parent group + unit sub-header) cleanly."""
    if not clean_rows:
        return [], []
    if len(clean_rows) == 1:
        return clean_rows[0], []

    r0 = clean_rows[0]
    r1 = clean_rows[1]
    # Check if r1 looks like a sub-header row (no numeric data values except units like '(%)', '(ms)', '64K')
    r1_nonempty = [c for c in r1 if c]
    r1_has_plain_metric = any(
        re.match(
            r"^[+\-]?\d+(?:\.\d+)?(?:\s*[±\+\-]\s*\d+(?:\.\d+)?)?(?:\s*(?:%|pp|x|×|ms|us|μs|µs|ns|s|tok/s|tokens/s|GB|MB|KB|TB|GHz|MHz|dB|k|K|M|B))?$",
            c.strip(),
        )
        for c in r1[1:]
        if c.strip()
    )
    r1_first_is_method = bool(
        r1 and re.search(r"\b(ours|proposed|baseline|full|vanilla|gpt|llama|bert|resnet|vit)\b|本文|基线", r1[0].strip(), re.IGNORECASE)
    )
    r0_has_blanks = any(not c.strip() for c in r0)
    r1_has_units_or_blanks = any(
        (not c.strip()) or re.search(r"^\(?[%a-zA-Z/μµ]+\)?$", c.strip())
        for c in r1
    )
    if len(clean_rows) >= 3 and not r1_has_plain_metric and not r1_first_is_method and (r0_has_blanks or (r1_has_units_or_blanks and len(r1_nonempty) >= 1)):
        # Merge r0 + r1 with forward-fill on r0 spanning headers
        ncols = max(len(r0), len(r1))
        merged_hdrs: List[str] = []
        last_parent = ""
        for ci in range(ncols):
            p0 = r0[ci].strip() if ci < len(r0) else ""
            p1 = r1[ci].strip() if ci < len(r1) else ""
            if p0:
                last_parent = p0
            if p0 and p1:
                merged_hdrs.append(f"{p0} {p1}".strip())
            elif p1 and last_parent and ci > 0:
                merged_hdrs.append(f"{last_parent} / {p1}".strip())
            else:
                merged_hdrs.append(p0 or p1)
        data_rows = [(r + [""] * max(0, ncols - len(r)))[:ncols] for r in clean_rows[2:]]
        return merged_hdrs, data_rows

    ncols = max(len(r) for r in clean_rows)
    headers = (r0 + [""] * max(0, ncols - len(r0)))[:ncols]
    data_rows = [(r + [""] * max(0, ncols - len(r)))[:ncols] for r in clean_rows[1:]]
    return headers, data_rows


def _extract_table_grid_from_blocks(
    blocks: List[Tuple[Any, ...]],
    region: Tuple[float, float, float, float],
) -> Tuple[List[str], List[List[str]]]:
    rx0, ry0, rx1, ry1 = region
    in_blocks = [
        b
        for b in blocks
        if b[0] >= rx0 - 15 and b[2] <= rx1 + 15 and b[1] >= ry0 - 5 and b[3] <= ry1 + 5 and str(b[4]).strip()
    ]
    in_blocks.sort(key=lambda x: (round(x[1], 1), round(x[0], 1)))

    # Strategy 1: Single-row blocks where PyMuPDF joins horizontal cells with '\n' (common in booktabs / HTML PDFs)
    row_blocks: List[List[str]] = []
    for b in in_blocks:
        bh = float(b[3]) - float(b[1])
        parts = [ln.strip() for ln in str(b[4]).splitlines() if ln.strip()]
        if bh <= 28.0 and len(parts) >= 2 and all(len(p) <= 45 for p in parts):
            row_blocks.append(parts)
        elif row_blocks:
            # Stop at next non-table heading/prose block
            break
    if len(row_blocks) >= 2:
        col_counts = [len(r) for r in row_blocks]
        if max(col_counts) >= 2 and min(col_counts) >= max(2, max(col_counts) - 1):
            return _normalize_multirow_table(row_blocks)

    # Strategy 2: Classic multi-space / tab / pipe delimited lines
    lines: List[str] = []
    for b in in_blocks:
        for ln in str(b[4]).splitlines():
            ln = ln.strip()
            if ln:
                lines.append(ln)
    if len(lines) < 2:
        return [], []
    parsed_rows = [[c.strip() for c in re.split(r"\s{2,}|\t|\|", ln)] for ln in lines]
    parsed_rows = [r for r in parsed_rows if sum(1 for c in r if c) >= 2]
    if len(parsed_rows) < 2:
        return [], []
    return _normalize_multirow_table(parsed_rows)


def extract_figures_and_tables(
    doc: Any,
    page_blocks_map: Dict[int, List[Tuple[Any, ...]]],
    spans_by_page: Dict[int, List[Dict[str, Any]]],
    figs_dir: Path,
    source_file: str,
    id_prefix: str = "",
    existing_ids: Optional[Set[str]] = None,
) -> Tuple[List[Dict[str, Any]], Dict[str, Dict[str, Any]], List[str]]:
    """Detect real Figure/Table captions, match 1-to-1 within column, and extract structured tables."""
    figures_list: List[Dict[str, Any]] = []
    tables_map: Dict[str, Dict[str, Any]] = {}
    soft_warnings: List[str] = []
    used_ids: Set[str] = set(existing_ids or set())

    for p_idx in range(len(doc)):
        page_no = p_idx + 1
        page = doc[p_idx]
        pw, ph = float(page.rect.width), float(page.rect.height)
        blocks = page_blocks_map.get(page_no, [])
        mid_x = pw * 0.5
        _l_cnt = sum(1 for b in blocks if float(b[2]) <= mid_x + pw * 0.04)
        _r_cnt = sum(1 for b in blocks if float(b[0]) >= mid_x - pw * 0.04)
        is_two_col_page = (_l_cnt >= 2 and _r_cnt >= 2)
        visuals = _extract_visual_bboxes(page)
        assigned_visual_idxs: Set[int] = set()

        fitz_tables: List[Any] = []
        if hasattr(page, "find_tables"):
            try:
                tf = page.find_tables()
                if tf and getattr(tf, "tables", None):
                    fitz_tables = list(tf.tables)
            except Exception:
                pass
        assigned_table_idxs: Set[int] = set()

        prose_blocks: List[Tuple[float, float, float, float]] = []
        caption_items: List[Dict[str, Any]] = []
        for b in blocks:
            txt = re.sub(r"\s+", " ", str(b[4])).strip()
            bb = (float(b[0]), float(b[1]), float(b[2]), float(b[3]))
            m_fig = _FIG_CAP_RE.match(txt)
            m_tab = _TAB_CAP_RE.match(txt)
            if m_fig and _is_true_caption(m_fig.group(2), m_fig.group(3), txt):
                caption_items.append({"kind": "figure", "num": m_fig.group(1), "caption": txt, "bbox": bb})
            elif m_tab and _is_true_caption(m_tab.group(2), m_tab.group(3), txt):
                caption_items.append({"kind": "table", "num": m_tab.group(1), "caption": txt, "bbox": bb})
            elif len(txt) >= 110:
                prose_blocks.append(bb)

        def _find_caption_span(cap_text: str) -> Optional[str]:
            prefix = re.sub(r"\s+", " ", cap_text[:36]).strip().lower()
            for sp in spans_by_page.get(page_no, []):
                if prefix and prefix in re.sub(r"\s+", " ", sp["text"]).lower():
                    return sp["span_id"]
            return None

        # Process tables first so their bounding boxes act as clean barriers for figures
        ordered_captions = sorted(caption_items, key=lambda c: (0 if c["kind"] == "table" else 1, round(c["bbox"][1], 1), round(c["bbox"][0], 1)))

        for item in ordered_captions:
            kind = item["kind"]
            num = item["num"]
            cap = item["caption"]
            cb = item["bbox"]
            cap_col = _column_band(cb, pw) if is_two_col_page else "wide"
            base_id = f"{id_prefix}{'F' if kind == 'figure' else 'T'}{num}"
            obj_id = base_id
            if obj_id in used_ids:
                dup_i = 2
                while f"{base_id}_{dup_i}" in used_ids:
                    dup_i += 1
                obj_id = f"{base_id}_{dup_i}"
                soft_warnings.append(f"Duplicate caption id '{base_id}' ({source_file} p.{page_no}) disambiguated as '{obj_id}'.")
            used_ids.add(obj_id)
            cap_span = _find_caption_span(cap)

            if kind == "table":
                # Barriers below and above caption in same column
                prose_below = [pb[1] for pb in prose_blocks if pb[1] >= cb[3] - 4 and _rects_overlap_x(pb, cb)]
                other_below = [
                    o["bbox"][1]
                    for o in caption_items
                    if o is not item and o["bbox"][1] >= cb[3] + 4 and _rects_overlap_x(o["bbox"], cb)
                ]
                lower_bound = min(prose_below + other_below) if (prose_below or other_below) else ph - 18.0

                prose_above = [pb[3] for pb in prose_blocks if pb[3] <= cb[1] + 4 and _rects_overlap_x(pb, cb)]
                other_above = [
                    o["bbox"][3]
                    for o in caption_items
                    if o is not item and o["bbox"][3] <= cb[1] - 4 and _rects_overlap_x(o["bbox"], cb)
                ]
                upper_bound_tbl = max(prose_above + other_above) if (prose_above or other_above) else 18.0

                # Score BOTH directions fairly by actual distance with strict column compatibility & distance cutoff!
                scored_tables: List[Tuple[float, float, int, Any]] = []
                for ft_i, ft in enumerate(fitz_tables):
                    if ft_i in assigned_table_idxs:
                        continue
                    tb = tuple(map(float, ft.bbox))
                    t_col = _column_band(tb, pw)
                    if not _columns_compatible(cap_col, t_col) and _horiz_overlap_ratio(tb, cb) < 0.45:
                        continue
                    # Reject if another table/figure caption lies strictly between this table and this caption
                    if tb[1] >= cb[1] - 12 and tb[1] <= lower_bound + 8:
                        dist = max(0.0, tb[1] - cb[3])
                        if dist <= 160.0:
                            scored_tables.append((dist, dist, ft_i, ft))
                    elif tb[3] <= cb[3] + 20 and tb[3] >= upper_bound_tbl - 8:
                        dist = max(0.0, cb[1] - tb[3])
                        if dist <= 160.0:
                            # Tiny 6pt tie-breaker in favor of standard above-table captions; 5pt above easily beats 200pt below!
                            scored_tables.append((dist + 6.0, dist, ft_i, ft))

                matched_ft = None
                matched_ft_idx: Optional[int] = None
                ambiguous_table = False
                if scored_tables:
                    scored_tables.sort(key=lambda x: x[0])
                    if len(scored_tables) >= 2 and abs(scored_tables[1][1] - scored_tables[0][1]) <= 6.0 and scored_tables[0][1] > 20.0:
                        ambiguous_table = True
                        soft_warnings.append(f"{obj_id} ({source_file} p.{page_no}) has ambiguous nearby tables; left unresolved for safety.")
                    else:
                        _, _, matched_ft_idx, matched_ft = scored_tables[0]

                headers: List[str] = []
                rows: List[List[str]] = []
                footnote = ""
                if matched_ft is not None and matched_ft_idx is not None:
                    assigned_table_idxs.add(matched_ft_idx)
                    tb = tuple(map(float, matched_ft.bbox))
                    raw_rows = matched_ft.extract() or []
                    clean_rows = [[re.sub(r"\s+", " ", str(c or "")).strip() for c in r] for r in raw_rows]
                    clean_rows = [r for r in clean_rows if any(c for c in r)]
                    headers, rows = _normalize_multirow_table(clean_rows)
                    # Mark overlapping visual boxes as assigned so they aren't misread as figures
                    for vi, vb in enumerate(visuals):
                        if not (vb[2] < tb[0] or tb[2] < vb[0] or vb[3] < tb[1] or tb[3] < vb[1]):
                            assigned_visual_idxs.add(vi)
                    # Check for short footnote immediately below table
                    for b in blocks:
                        bt = re.sub(r"\s+", " ", str(b[4])).strip()
                        if float(b[1]) >= tb[3] - 2 and float(b[1]) <= tb[3] + 28 and _rects_overlap_x((float(b[0]), float(b[1]), float(b[2]), float(b[3])), tb):
                            if re.match(r"^(?:Note|Notes|注|说明|\*|†)\s*[:：]?", bt, re.IGNORECASE) and len(bt) <= 240:
                                footnote = bt
                                break
                    clip = (max(0.0, tb[0] - 6), max(0.0, min(tb[1], cb[1]) - 4), min(pw, tb[2] + 6), min(ph, max(tb[3], cb[3]) + 6))
                    confidence = "high"
                else:
                    col_x0 = max(12.0, cb[0] - 20) if cap_col != "right" else max(pw * 0.5, cb[0] - 12)
                    col_x1 = min(pw - 12.0, cb[2] + 20) if cap_col == "left" else min(pw - 12.0, max(cb[2] + 20, pw * 0.92))
                    region = (col_x0, cb[3], col_x1, lower_bound)
                    headers, rows = _extract_table_grid_from_blocks(blocks, region)
                    if rows:
                        clip = (region[0], max(0.0, cb[1] - 4), region[2], min(ph, lower_bound))
                        confidence = "medium"
                    else:
                        clip = (0.0, 0.0, pw, ph)
                        confidence = "low"
                        soft_warnings.append(f"{obj_id} ({source_file} p.{page_no}) table structure extraction low confidence")

                header_units = [lib.extract_header_unit(h) for h in headers]
                col_ids = [f"c{ci}" for ci in range(len(headers))]
                row_ids = [f"r{ri + 1}" for ri in range(len(rows))]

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
                    "source_file": source_file,
                    "number": num,
                    "source_page": page_no,
                    "caption": cap[:320],
                    "caption_span_id": cap_span,
                    "headers": headers,
                    "header_units": header_units,
                    "col_ids": col_ids,
                    "row_ids": row_ids,
                    "rows": rows,
                    "footnote": footnote,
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
                        "source_file": source_file,
                        "number": num,
                        "source_page": page_no,
                        "caption": cap[:320],
                        "caption_span_id": cap_span,
                        "panels": [],
                        "panel_crop_mode": "full_table",
                        "crop_path": f"figs/{obj_id}.png",
                        "confidence": confidence,
                        "bbox_pt": [round(x, 1) for x in clip],
                        "cited_spans": [],
                    }
                )
            else:
                # Figure: 1-to-1 column-aware scored matching
                barrier_bottoms: List[float] = [
                    pb[3] for pb in prose_blocks if pb[3] <= cb[1] + 4 and _rects_overlap_x(pb, cb)
                ]
                for other in caption_items:
                    ob = other["bbox"]
                    if other is not item and ob[3] <= cb[1] - 4 and _rects_overlap_x(ob, cb):
                        barrier_bottoms.append(ob[3])
                for ft in fitz_tables:
                    tb = tuple(map(float, ft.bbox))
                    if tb[3] <= cb[1] - 4 and _rects_overlap_x(tb, cb, tol=24.0):
                        barrier_bottoms.append(tb[3] + 4.0)
                upper_bound = max(barrier_bottoms) if barrier_bottoms else 18.0

                scored_vis: List[Tuple[float, int, Tuple[float, float, float, float]]] = []
                for vi, vb in enumerate(visuals):
                    if vi in assigned_visual_idxs:
                        continue
                    v_col = _column_band(vb, pw)
                    if not _columns_compatible(cap_col, v_col) and _horiz_overlap_ratio(vb, cb) < 0.25:
                        continue
                    if vb[3] <= cb[1] + 18 and vb[1] >= upper_bound - 6:
                        v_gap = max(0.0, cb[1] - vb[3])
                        h_ov = _horiz_overlap_ratio(vb, cb)
                        area_bonus = min(1.0, ((vb[2] - vb[0]) * (vb[3] - vb[1])) / max(1.0, pw * ph * 0.15))
                        score = (2.5 * h_ov) + area_bonus - (v_gap / max(40.0, ph * 0.35))
                        scored_vis.append((score, vi, vb))

                chosen_vis_idxs: List[int] = []
                chosen_vis_boxes: List[Tuple[float, float, float, float]] = []
                if scored_vis:
                    scored_vis.sort(key=lambda x: x[0], reverse=True)
                    best_score, best_vi, best_vb = scored_vis[0]
                    chosen_vis_idxs.append(best_vi)
                    chosen_vis_boxes.append(best_vb)
                    # Include sibling visual sub-components ONLY if vertically aligned with best_vb in same column band
                    for sc, vi, vb in scored_vis[1:]:
                        if _column_band(vb, pw) == _column_band(best_vb, pw) or cap_col == "wide":
                            if not (vb[3] + 16 < best_vb[1] or best_vb[3] + 16 < vb[1]):
                                if cap_col == "wide" or _rects_overlap_x(vb, cb, tol=20.0):
                                    chosen_vis_idxs.append(vi)
                                    chosen_vis_boxes.append(vb)
                else:
                    # Beside-caption fallback ONLY on single-column / wide captions with small horizontal gap!
                    beside_matched = False
                    if (not is_two_col_page) or cap_col == "wide":
                        for vi, vb in enumerate(visuals):
                            if vi in assigned_visual_idxs:
                                continue
                            v_col = _column_band(vb, pw)
                            if is_two_col_page and not _columns_compatible(cap_col, v_col):
                                continue
                            if not (vb[3] < cb[1] - 20 or vb[1] > cb[3] + 20):
                                gap_x = max(0.0, cb[0] - vb[2], vb[0] - cb[2])
                                if gap_x <= 36.0:
                                    chosen_vis_idxs.append(vi)
                                    chosen_vis_boxes.append(vb)
                                    beside_matched = True
                                    break
                # End beside fallback

                if chosen_vis_boxes:
                    ub = _rect_union(chosen_vis_boxes)
                    ext_y1 = ub[3] + 6
                    for b in blocks:
                        btxt = str(b[4]).strip()
                        bb_t = (float(b[0]), float(b[1]), float(b[2]), float(b[3]))
                        if len(btxt) <= 55 and bb_t[1] >= ub[3] - 4 and bb_t[3] <= cb[1] - 2 and _rects_overlap_x(bb_t, ub, tol=24.0):
                            ext_y1 = max(ext_y1, bb_t[3] + 4)
                    clip = (max(0.0, ub[0] - 6), max(0.0, ub[1] - 6), min(pw, ub[2] + 6), min(cb[1] - 1 if cb[1] > ub[3] else ph, ext_y1))
                    confidence = "high" if scored_vis else "medium"
                    for vi in chosen_vis_idxs:
                        assigned_visual_idxs.add(vi)
                elif cb[1] - upper_bound >= 70:
                    col_x0 = max(12.0, cb[0]) if cap_col == "right" else max(12.0, min(cb[0], pw * 0.08))
                    col_x1 = min(pw * 0.5, max(cb[2], pw * 0.48)) if cap_col == "left" else min(pw - 12.0, max(cb[2], pw * 0.92))
                    clip = (col_x0, max(12.0, upper_bound + 4), col_x1, min(ph - 12.0, cb[1] - 2))
                    confidence = "medium"
                else:
                    clip = (0.0, 0.0, pw, ph)
                    confidence = "low"
                    soft_warnings.append(f"{obj_id} ({source_file} p.{page_no}) cropped with low confidence (full-page thumbnail)")

                out_png = figs_dir / f"{obj_id}.png"
                _save_crop_with_highlight(
                    page,
                    clip,
                    out_png,
                    dpi=180 if confidence != "low" else 110,
                    highlight_box=cb if confidence == "low" else None,
                )
                panels = _extract_panels(cap)
                img_w_px, img_h_px = lib.read_png_size(out_png)
                figures_list.append(
                    {
                        "id": obj_id,
                        "kind": "figure",
                        "visual_kind": _classify_visual_kind("figure", cap),
                        "source_file": source_file,
                        "number": num,
                        "source_page": page_no,
                        "caption": cap[:320],
                        "caption_span_id": cap_span,
                        "panels": panels,
                        "panel_crop_mode": "full_figure_with_panel_focus" if panels else "full_figure",
                        "crop_path": f"figs/{obj_id}.png",
                        "crop_size_px": [img_w_px, img_h_px],
                        "aspect_ratio": round(img_w_px / max(1.0, float(img_h_px)), 3),
                        "confidence": confidence,
                        "bbox_pt": [round(x, 1) for x in clip],
                        "cited_spans": [],
                    }
                )

        # Unnumbered large visual elements -> U1, U2, ...
        u_idx = sum(1 for f in figures_list if f["id"].startswith(f"{id_prefix}U"))
        for vi, vb in enumerate(visuals):
            if vi in assigned_visual_idxs:
                continue
            w, h = vb[2] - vb[0], vb[3] - vb[1]
            if w * h < (pw * ph) * 0.06:
                continue
            u_idx += 1
            uid = f"{id_prefix}U{u_idx}"
            while uid in used_ids:
                u_idx += 1
                uid = f"{id_prefix}U{u_idx}"
            used_ids.add(uid)
            out_png = figs_dir / f"{uid}.png"
            clip = (max(0.0, vb[0] - 4), max(0.0, vb[1] - 4), min(pw, vb[2] + 4), min(ph, vb[3] + 4))
            _save_crop_with_highlight(page, clip, out_png, dpi=160)
            img_w_px, img_h_px = lib.read_png_size(out_png)
            figures_list.append(
                {
                    "id": uid,
                    "kind": "unnumbered_figure",
                    "visual_kind": "unnumbered_graphic",
                    "source_file": source_file,
                    "number": str(u_idx),
                    "source_page": page_no,
                    "caption": f"Unnumbered graphic on page {page_no} ({source_file})",
                    "caption_span_id": spans_by_page[page_no][0]["span_id"] if spans_by_page.get(page_no) else None,
                    "panels": [],
                    "panel_crop_mode": "full_figure",
                    "crop_path": f"figs/{uid}.png",
                    "crop_size_px": [img_w_px, img_h_px],
                    "aspect_ratio": round(img_w_px / max(1.0, float(img_h_px)), 3),
                    "confidence": "medium",
                    "bbox_pt": [round(x, 1) for x in clip],
                    "cited_spans": [],
                }
            )

    return figures_list, tables_map, soft_warnings


# ---------------------------------------------------------------------------
# Section Tree, Candidate Selection & Importance-Based Budget Trimming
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
    cur_file = spans[0].get("source_file", "") if spans else ""

    for sp in spans:
        sf = sp.get("source_file", "")
        if sf != cur_file:
            cur_file = sf
            cur_sec = sp.get("section") or f"Source: {sf}"
            cur_bucket = sp.get("bucket") or "results"
        txt = sp["text"].strip()
        if len(txt) <= 85 and _SECTION_HEADING_RE.match(txt) and not txt.endswith("."):
            cur_sec = txt
            cur_bucket = _classify_section_bucket(txt)
            if not sections or sections[-1]["title"] != cur_sec or sections[-1].get("source_file") != sf:
                sections.append(
                    {
                        "title": cur_sec,
                        "bucket": cur_bucket,
                        "source_file": sf,
                        "source_page": sp["source_page"],
                        "span_id": sp["span_id"],
                    }
                )
        sp["section"] = sp.get("section") or cur_sec
        sp["bucket"] = sp.get("bucket") or cur_bucket

    if not sections and spans:
        sections.append(
            {
                "title": "Full Paper",
                "bucket": "results",
                "source_file": spans[0].get("source_file", ""),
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
        score += min(4.5, 1.5 * len(nums))
    if re.search(r"\b(propose|introduce|present|outperform|achieve|reduce|improve|maintain|retain|speedup|accuracy|limitation|however|bottleneck|contribution|key|novel|baseline)\b|提出|优于|提升|降低|保持|保留|加速|精度|局限|瓶颈|贡献|基线", txt, re.IGNORECASE):
        score += 3.0
    if re.search(r"\b(Fig(?:ure)?\.?|Table|Tab\.?)\s*\d+|(?:图|表)\s*\d+", txt, re.IGNORECASE):
        score += 2.0
    if 40 <= len(txt) <= 280:
        score += 1.0
    if sp.get("bucket") in ("abstract", "results", "conclusion_limitation"):
        score += 1.5
    return score


def _score_visual_importance(item: Dict[str, Any]) -> float:
    """Importance score for budget trimming (never blindly pop later-page result figures/tables!)."""
    vk = item.get("visual_kind", "")
    score = 0.0
    if vk == "table":
        score += 10.0
    elif vk == "experimental_chart":
        score += 9.0
    elif vk == "schematic_or_architecture":
        score += 7.0
    elif vk == "figure_check_caption":
        score += 5.0
    else:
        score += 1.5
    score += min(6.0, 1.5 * len(item.get("cited_spans") or []))
    if item.get("confidence") == "high":
        score += 2.0
    elif item.get("confidence") == "low":
        score -= 2.0
    cap = (item.get("caption") or "").lower()
    if any(k in cap for k in ("main", "overall", "comparison", "ablation", "scaling", "accuracy", "throughput", "主要", "对比", "消融")):
        score += 2.5
    return score


def _attach_figure_citations(
    figures_list: List[Dict[str, Any]],
    tables_map: Dict[str, Dict[str, Any]],
    spans: List[Dict[str, Any]],
) -> None:
    for f in figures_list:
        num = re.escape(str(f["number"]))
        is_supp_fig = str(f.get("id") or "").startswith("S") and "_" in str(f.get("id") or "")
        if f["kind"] == "figure":
            pat = re.compile(rf"(?:Fig(?:ure)?s?\.?|图)\s*{num}(?![0-9])", re.IGNORECASE)
            supp_pat = re.compile(rf"(?:Supplementary|Supp\.?|Appendix|附)\s*(?:Fig(?:ure)?s?\.?|图)\s*{num}(?![0-9])", re.IGNORECASE)
        elif f["kind"] == "table":
            pat = re.compile(rf"(?:Tab(?:le)?s?\.?|表)\s*{num}(?![0-9])", re.IGNORECASE)
            supp_pat = re.compile(rf"(?:Supplementary|Supp\.?|Appendix|附)\s*(?:Tab(?:le)?s?\.?|表)\s*{num}(?![0-9])", re.IGNORECASE)
        else:
            continue
        cited: List[str] = []
        f_src = f.get("source_file") or ""
        for sp in spans:
            if sp["span_id"] == f.get("caption_span_id"):
                continue
            sp_src = sp.get("source_file") or ""
            txt = sp["text"]
            if sp_src == f_src:
                if pat.search(txt):
                    cited.append(sp["span_id"])
            elif is_supp_fig and supp_pat.search(txt):
                cited.append(sp["span_id"])
            if len(cited) >= 4:
                break
        f["cited_spans"] = cited
        if f["id"] in tables_map:
            tables_map[f["id"]]["cited_spans"] = cited


def build_budgeted_brief_and_evidence(
    case_id: str,
    task_mode: str,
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
    sources_manifest: Optional[List[Dict[str, Any]]] = None,
) -> Tuple[Dict[str, Any], Dict[str, Any], Dict[str, Any]]:
    """Construct brief.json + evidence_pack.json with importance-based trimming."""
    contrib_cands: List[Dict[str, Any]] = []
    contrib_re = re.compile(
        r"\b(we\s+propose|we\s+introduce|we\s+present|our\s+main\s+contributions?|in\s+this\s+paper|"
        r"outperforms?|achieves?|demonstrates?|key\s+insight|limitation|retains?)\b|"
        r"本文提出|我们提出|主要贡献|优于|显著提升|局限性|保留",
        re.IGNORECASE,
    )
    scored_contrib = sorted(
        [sp for sp in spans if contrib_re.search(sp["text"]) and len(sp["text"]) >= 25],
        key=_score_candidate_span,
        reverse=True,
    )
    for sp in scored_contrib[:10]:
        contrib_cands.append(
            {
                "span_id": sp["span_id"],
                "source_file": sp.get("source_file", ""),
                "source_page": sp["source_page"],
                "text": sp["text"],
            }
        )

    by_section: Dict[str, List[Dict[str, Any]]] = {}
    sec_buckets: Dict[str, str] = {}
    for sp in spans:
        sec = sp.get("section") or "Body"
        sec_buckets[sec] = sp.get("bucket") or "method_details"
        by_section.setdefault(sec, []).append(sp)

    section_evidence: List[Dict[str, Any]] = []
    for sec_title, sec_spans in by_section.items():
        if re.match(r"^(?:\d+\.?\s*)?(?:references|参考文献)\b", sec_title, re.IGNORECASE):
            continue
        ranked = sorted(sec_spans, key=_score_candidate_span, reverse=True)
        chosen_spans = sorted(ranked[:8], key=lambda s: (s.get("source_file", ""), s["source_page"], s["span_id"]))
        cand_items = []
        for sp in chosen_spans:
            nums = [n["raw"] for n in lib.extract_numbers_from_text(sp["text"], apply_whitelist=True)]
            item: Dict[str, Any] = {
                "span_id": sp["span_id"],
                "source_file": sp.get("source_file", ""),
                "source_page": sp["source_page"],
                "text": sp["text"],
            }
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

    compact_tables: List[Dict[str, Any]] = []
    for tid, tbl in tables_map.items():
        compact_tables.append(
            {
                "id": tid,
                "source_file": tbl.get("source_file", ""),
                "source_page": tbl["source_page"],
                "caption": tbl["caption"][:200],
                "caption_span_id": tbl.get("caption_span_id"),
                "headers": tbl.get("headers") or [],
                "header_units": tbl.get("header_units") or [],
                "rows_preview": (tbl.get("rows") or [])[:8],
                "total_rows": len(tbl.get("rows") or []),
                "footnote": (tbl.get("footnote") or "")[:160],
                "crop_path": tbl.get("crop_path"),
                "confidence": tbl.get("confidence"),
                "cited_spans": tbl.get("cited_spans") or [],
                "_imp": _score_visual_importance({"visual_kind": "table", **tbl}),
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
                "source_file": f.get("source_file", ""),
                "source_page": f["source_page"],
                "caption": f["caption"][:240],
                "caption_span_id": f.get("caption_span_id"),
                "panels": f.get("panels") or [],
                "panel_crop_mode": f.get("panel_crop_mode", "full_figure"),
                "aspect_ratio": f.get("aspect_ratio"),
                "crop_path": f["crop_path"],
                "confidence": f["confidence"],
                "cited_spans": f.get("cited_spans") or [],
                "_imp": _score_visual_importance(f),
            }
        )

    tpl_summary = None
    if template_map:
        tpl_summary = {
            "template_file": template_map["template_file"],
            "slide_size_in": [template_map["slide_width_in"], template_map["slide_height_in"]],
            "is_4_3": template_map.get("is_4_3", False),
            "is_dark_bg": template_map.get("is_dark_bg", False),
            "master_count": template_map.get("master_count", 1),
            "theme_fonts": {
                "major": template_map["theme"].get("major_latin"),
                "minor": template_map["theme"].get("minor_latin"),
            },
            "cjk_font_installed": env_info["fonts"].get("cjk_font"),
            "layouts": [
                {
                    "layout_index": lo["layout_index"],
                    "master_index": lo.get("master_index", 0),
                    "name": lo["name"],
                    "is_dark_bg": lo.get("is_dark_bg", False),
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
                    "slide_id": s.get("slide_id", ""),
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
        "task_mode": task_mode,
        "task_md_excerpt": (task_md_text or "")[:4500],
        "case_json": case_json_raw or {},
        "paper": paper_meta,
        "sources_manifest": [
            {"role": m["role"], "source_file": m["source_file"], "kind": m["kind"]}
            for m in (sources_manifest or [])
        ],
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
        "warnings": parse_warnings[:14],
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

    for target_cap in (4, 2, 0):
        if _combined_size() <= budget_bytes:
            break
        for bucket in trim_order:
            if _combined_size() <= budget_bytes:
                break
            if target_cap == 0 and bucket in ("results", "conclusion_limitation", "abstract"):
                continue
            for sec in evidence_pack["sections"]:
                if sec["bucket"] == bucket and len(sec["candidates"]) > target_cap:
                    sec["candidates"] = sec["candidates"][:target_cap]
                    if bucket not in trimmed_buckets:
                        trimmed_buckets.append(bucket)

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

    if _combined_size() > budget_bytes:
        for t in evidence_pack["tables"]:
            t["rows_preview"] = t["rows_preview"][:4]
            if len(t["caption"]) > 100:
                t["caption"] = t["caption"][:97] + "…"
        for f in evidence_pack["figures"]:
            if len(f["caption"]) > 100:
                f["caption"] = f["caption"][:97] + "…"

    # Drop LOWEST-importance figures/tables first (NEVER blindly pop later-page result charts/tables!)
    while _combined_size() > budget_bytes and len(evidence_pack["figures"]) > 12:
        drop_i = min(range(len(evidence_pack["figures"])), key=lambda idx: evidence_pack["figures"][idx].get("_imp", 0.0))
        evidence_pack["figures"].pop(drop_i)
        evidence_pack["figures_truncated"] = "Lowest-priority figures trimmed; see /app/work/figures.json for full list."
    while _combined_size() > budget_bytes and len(evidence_pack["tables"]) > 8:
        drop_i = min(range(len(evidence_pack["tables"])), key=lambda idx: evidence_pack["tables"][idx].get("_imp", 0.0))
        evidence_pack["tables"].pop(drop_i)
        evidence_pack["tables_truncated"] = "Lowest-priority tables trimmed; see /app/work/tables.json for full list."

    while _combined_size() > budget_bytes and len(evidence_pack["sections"]) > 1:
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
        brief["template_summary"]["layouts"] = brief["template_summary"]["layouts"][:10]
    while _combined_size() > budget_bytes and len(evidence_pack["figures"]) > 4:
        drop_i = min(range(len(evidence_pack["figures"])), key=lambda idx: evidence_pack["figures"][idx].get("_imp", 0.0))
        evidence_pack["figures"].pop(drop_i)
    while _combined_size() > budget_bytes and len(evidence_pack["contribution_candidates"]) > 2:
        evidence_pack["contribution_candidates"].pop()

    # Strip internal _imp score before saving
    for f in evidence_pack["figures"]:
        f.pop("_imp", None)
    for t in evidence_pack["tables"]:
        t.pop("_imp", None)

    budget_report = {
        "combined_bytes": _combined_size(),
        "budget_bytes": budget_bytes,
        "trimmed_buckets": trimmed_buckets,
    }
    return brief, evidence_pack, budget_report


# ---------------------------------------------------------------------------
# Honest Skeleton result.json writer (never advertises nonexistent files!)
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
        "status_detail": {
            "build_id": None,
            "case_status": internal_status,
            "rendered": False,
            "pdf_rendered": False,
            "png_rendered": False,
        },
        "sources": [{"source_file": paper_name}] if paper_name else [],
        "changes": [],
        "uncertainty": {
            "extraction": list(uncertainty_items),
            "figures": [],
            "numbers": [],
            "layout": [],
            "content": [reason] if reason else [],
        },
        # Honest: do NOT claim nonexistent pptx/pdf/evidence_map paths before build.py creates them!
        "artifacts": {},
    }
    if contract["status_key"] != "status":
        base["status"] = mapped_status

    result_obj, audit_obj, schema_issues = lib.serialize_contract_result(base, contract)
    if schema_issues:
        base["uncertainty"]["content"].extend([f"schema: {s}" for s in schema_issues[:8]])
        result_obj, audit_obj, _ = lib.serialize_contract_result(base, contract)
    lib.atomic_write_json(output_dir / contract["result_filename"], result_obj)
    if audit_obj is not None:
        lib.atomic_write_json(output_dir / "audit.json", audit_obj)


# ---------------------------------------------------------------------------
# PDF & Text Source Indexers
# ---------------------------------------------------------------------------


def _index_pdf_document(
    pdf_path: Path,
    source_file: str,
    span_prefix: str,
    fig_prefix: str,
    env_info: Dict[str, Any],
    work_dir: Path,
    existing_fig_ids: Set[str],
    write_page_files: bool = True,
) -> Dict[str, Any]:
    """Extract spans, blocks, metadata, figures, and tables from one PDF."""
    spans: List[Dict[str, Any]] = []
    spans_by_page: Dict[int, List[Dict[str, Any]]] = {}
    page_blocks_map: Dict[int, List[Tuple[Any, ...]]] = {}
    figures_list: List[Dict[str, Any]] = []
    tables_map: Dict[str, Dict[str, Any]] = {}
    warnings: List[str] = []
    low_text_pages: List[int] = []
    ocr_pages: List[int] = []
    pdf_meta: Dict[str, Any] = {}
    total_pages = 0
    parse_status = "ok"
    encrypted = False

    fitz_ok = False
    doc = None
    if env_info["python_modules"].get("fitz"):
        try:
            import fitz

            doc = fitz.open(str(pdf_path))
            if doc.is_encrypted:
                if not doc.authenticate(""):
                    doc.close()
                    return {
                        "ok": False,
                        "encrypted": True,
                        "error": f"Encrypted PDF cannot be opened: {source_file}",
                        "spans": [],
                        "figures": [],
                        "tables": {},
                        "warnings": [f"PDF encrypted: {source_file}"],
                        "total_pages": 0,
                        "pdf_meta": {},
                        "first_page_blocks": [],
                        "first_page_spans": [],
                        "parse_status": "blocked",
                        "low_text_pages": [],
                        "ocr_pages": [],
                    }
            fitz_ok = True
        except Exception as exc:
            warnings.append(f"PyMuPDF open failed on {source_file} ({exc}); falling back to pdftotext")
            doc = None

    if fitz_ok and doc is not None:
        total_pages = len(doc)
        pdf_meta = dict(doc.metadata or {})
        ocr_used = 0
        tesseract_bin = env_info["binaries"].get("tesseract")

        for p_idx in range(total_pages):
            page_no = p_idx + 1
            try:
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
                            warnings.append(f"{source_file} p.{page_no} extracted via OCR; verify numbers carefully.")
                        else:
                            parse_status = "partial"
                            warnings.append(f"{source_file} p.{page_no} low-text scan and OCR failed ({ocr_err}).")
                    else:
                        parse_status = "partial"
                        reason_ocr = "OCR unavailable" if not tesseract_bin else "OCR 6-page cap reached"
                        warnings.append(f"{source_file} p.{page_no} has low extractable text ({non_ws} chars; {reason_ocr}).")

                sents = lib.segment_sentences(page_text)
                page_spans: List[Dict[str, Any]] = []
                page_lines: List[str] = []
                for s_i, stext in enumerate(sents, start=1):
                    sid = f"{span_prefix}p{page_no}-s{s_i:02d}"
                    rec = {
                        "span_id": sid,
                        "source_file": source_file,
                        "source_page": page_no,
                        "section": "",
                        "text": stext,
                        "is_ocr": used_ocr,
                    }
                    spans.append(rec)
                    page_spans.append(rec)
                    page_lines.append(f"[{sid}] {stext}")
                spans_by_page[page_no] = page_spans
                if write_page_files:
                    fname = f"page_{page_no:02d}.txt" if not span_prefix else f"{span_prefix}page_{page_no:02d}.txt"
                    lib.atomic_write_text(work_dir / "pages" / fname, "\n".join(page_lines) + "\n")
            except Exception as page_exc:
                parse_status = "partial"
                warnings.append(f"{source_file} p.{page_no} extraction failed ({page_exc}); skipped page.")

        try:
            figures_list, tables_map, fig_warns = extract_figures_and_tables(
                doc=doc,
                page_blocks_map=page_blocks_map,
                spans_by_page=spans_by_page,
                figs_dir=work_dir / "figs",
                source_file=source_file,
                id_prefix=fig_prefix,
                existing_ids=existing_fig_ids,
            )
            warnings.extend(fig_warns)
        except Exception as fig_exc:
            parse_status = "partial"
            warnings.append(f"{source_file} figure/table extraction failed ({fig_exc}); continuing with text spans.")
        doc.close()
    else:
        pdftotext_bin = env_info["binaries"].get("pdftotext")
        if not pdftotext_bin:
            return {
                "ok": False,
                "encrypted": False,
                "error": f"PDF unreadable via fitz and pdftotext unavailable: {source_file}",
                "spans": [],
                "figures": [],
                "tables": {},
                "warnings": [f"PDF unreadable: {source_file}"],
                "total_pages": 0,
                "pdf_meta": {},
                "first_page_blocks": [],
                "first_page_spans": [],
                "parse_status": "blocked",
                "low_text_pages": [],
                "ocr_pages": [],
            }
        try:
            proc = subprocess.run([pdftotext_bin, str(pdf_path), "-"], capture_output=True, text=True, timeout=60, check=False)
        except (subprocess.TimeoutExpired, OSError) as exc:
            return {
                "ok": False,
                "encrypted": False,
                "error": f"pdftotext failed/timed out on {source_file}: {exc}",
                "spans": [],
                "figures": [],
                "tables": {},
                "warnings": [f"pdftotext failed/timed out on {source_file}: {exc}"],
                "total_pages": 0,
                "pdf_meta": {},
                "first_page_blocks": [],
                "first_page_spans": [],
                "parse_status": "blocked",
                "low_text_pages": [],
                "ocr_pages": [],
            }
        if proc.returncode != 0:
            is_enc = "password" in (proc.stderr or "").lower() or "encrypt" in (proc.stderr or "").lower()
            return {
                "ok": False,
                "encrypted": is_enc,
                "error": f"{'Encrypted PDF' if is_enc else 'pdftotext failed'}: {source_file}",
                "spans": [],
                "figures": [],
                "tables": {},
                "warnings": [f"{'PDF encrypted' if is_enc else 'pdftotext failed'}: {source_file}"],
                "total_pages": 0,
                "pdf_meta": {},
                "first_page_blocks": [],
                "first_page_spans": [],
                "parse_status": "blocked",
                "low_text_pages": [],
                "ocr_pages": [],
            }
        raw_pages = proc.stdout.split("\x0c")
        if raw_pages and not raw_pages[-1].strip():
            raw_pages.pop()
        total_pages = len(raw_pages)
        parse_status = "partial"
        warnings.append(f"{source_file} parsed via pdftotext fallback; figure cropping unavailable.")
        for page_no, ptxt in enumerate(raw_pages, start=1):
            sents = lib.segment_sentences(ptxt)
            page_spans = []
            page_lines = []
            for s_i, stext in enumerate(sents, start=1):
                sid = f"{span_prefix}p{page_no}-s{s_i:02d}"
                rec = {
                    "span_id": sid,
                    "source_file": source_file,
                    "source_page": page_no,
                    "section": "",
                    "text": stext,
                    "is_ocr": False,
                }
                spans.append(rec)
                page_spans.append(rec)
                page_lines.append(f"[{sid}] {stext}")
            spans_by_page[page_no] = page_spans
            if write_page_files:
                fname = f"page_{page_no:02d}.txt" if not span_prefix else f"{span_prefix}page_{page_no:02d}.txt"
                lib.atomic_write_text(work_dir / "pages" / fname, "\n".join(page_lines) + "\n")

    return {
        "ok": True,
        "encrypted": encrypted,
        "error": None,
        "spans": spans,
        "figures": figures_list,
        "tables": tables_map,
        "warnings": warnings,
        "total_pages": total_pages,
        "pdf_meta": pdf_meta,
        "first_page_blocks": page_blocks_map.get(1, []),
        "first_page_spans": spans_by_page.get(1, []),
        "parse_status": parse_status,
        "low_text_pages": low_text_pages,
        "ocr_pages": ocr_pages,
    }


def _index_text_or_data_file(
    fp: Path,
    source_file: str,
    span_prefix: str,
    max_spans: int = 120,
    tables_map: Optional[Dict[str, Dict[str, Any]]] = None,
    existing_fig_ids: Optional[Set[str]] = None,
) -> Tuple[List[Dict[str, Any]], str]:
    """Index .md / .txt / .tex / .docx / .csv / .tsv / .json with preserved source_file."""
    ext = fp.suffix.lower()
    raw_text = ""
    if ext == ".docx":
        raw_text = _extract_docx_text(fp)
    elif ext in (".csv", ".tsv"):
        raw_text = fp.read_text(encoding="utf-8", errors="replace")
        if tables_map is not None and existing_fig_ids is not None:
            try:
                delim = "\t" if ext == ".tsv" else ","
                reader = list(csv.reader(io.StringIO(raw_text), delimiter=delim))
                clean_rows = [[c.strip() for c in r] for r in reader if any(c.strip() for c in r)]
                if len(clean_rows) >= 2:
                    t_idx = len(tables_map) + 1
                    tid = f"T_csv{t_idx}"
                    while tid in existing_fig_ids:
                        t_idx += 1
                        tid = f"T_csv{t_idx}"
                    existing_fig_ids.add(tid)
                    hdrs = clean_rows[0]
                    rows = clean_rows[1:]
                    tables_map[tid] = {
                        "id": tid,
                        "kind": "table",
                        "source_file": source_file,
                        "number": f"csv{t_idx}",
                        "source_page": 1,
                        "caption": f"Supplementary table from {source_file}",
                        "caption_span_id": None,
                        "headers": hdrs,
                        "header_units": [lib.extract_header_unit(h) for h in hdrs],
                        "col_ids": [f"c{i}" for i in range(len(hdrs))],
                        "row_ids": [f"r{i + 1}" for i in range(len(rows))],
                        "rows": rows,
                        "footnote": "",
                        "crop_path": None,
                        "confidence": "high",
                        "cited_spans": [],
                    }
            except Exception:
                pass
    else:
        raw_text = fp.read_text(encoding="utf-8", errors="replace")

    sents = lib.segment_sentences(raw_text)[:max_spans]
    spans_out: List[Dict[str, Any]] = []
    for s_i, st in enumerate(sents, start=1):
        sid = f"{span_prefix}-s{s_i:02d}"
        spans_out.append(
            {
                "span_id": sid,
                "source_file": source_file,
                "source_page": 1,
                "section": f"Source: {source_file}",
                "bucket": "results",
                "text": st,
                "is_ocr": False,
            }
        )
    return spans_out, raw_text[:500]


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------


def main() -> None:
    defaults = lib.default_paths()
    parser = argparse.ArgumentParser(description="Prepare multi-source papers, figures/tables, template map, and evidence pack.")
    parser.add_argument("--input-dir", type=Path, default=defaults["input_dir"])
    parser.add_argument("--work-dir", type=Path, default=defaults["work_dir"])
    parser.add_argument("--output-dir", type=Path, default=defaults["output_dir"])
    parser.add_argument("--resources-dir", type=Path, default=defaults["resources_dir"])
    args = parser.parse_args()

    input_dir: Path = args.input_dir
    work_dir: Path = args.work_dir
    output_dir: Path = args.output_dir
    resources_dir: Path = args.resources_dir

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
    task_mode = inputs["task_mode"]

    primary_src_rel = (
        _rel_str(inputs["paper_pdf"], input_dir)
        if inputs["paper_pdf"]
        else (_rel_str(inputs["paper_text_fallback"], input_dir) if inputs["paper_text_fallback"] else None)
    )

    write_initial_result_skeleton(
        output_dir=output_dir,
        case_id=case_id,
        contract=contract,
        internal_status="incomplete",
        paper_name=primary_src_rel,
        reason="Prepared workspace; awaiting slide plan and build.",
        uncertainty_items=[],
    )

    env_info = probe_environment()
    lib.atomic_write_json(work_dir / "env.json", env_info)

    paper_pdf: Optional[Path] = inputs["paper_pdf"]
    paper_fallback: Optional[Path] = inputs["paper_text_fallback"]
    supp_files: List[Path] = inputs["supplementary_files"]

    if paper_pdf is not None and not env_info["pdf_reader_available"] and paper_fallback is None and not supp_files:
        write_initial_result_skeleton(
            output_dir, case_id, contract, "failed", primary_src_rel,
            "Missing required PDF text extractor (PyMuPDF or pdftotext).",
            ["PDF reader missing"],
        )
        lib.emit_error("ENV_MISSING", "Missing required dependencies: PyMuPDF (fitz) or pdftotext")

    if paper_pdf is None and paper_fallback is None and not supp_files:
        write_initial_result_skeleton(
            output_dir, case_id, contract, "blocked", None,
            "No readable PDF or paper source found in input directory.",
            ["Input paper missing"],
        )
        lib.emit_error("INPUT_UNREADABLE", f"No PDF or text paper found under {input_dir}")

    spans: List[Dict[str, Any]] = []
    figures_list: List[Dict[str, Any]] = []
    tables_map: Dict[str, Dict[str, Any]] = {}
    parse_warnings: List[str] = list(inputs.get("discovery_warnings") or [])
    if not env_info.get("png_render_available", True):
        if env_info.get("pdf_render_available", False):
            parse_warnings.append("pdftoppm unavailable; PDF will be rendered via soffice without PNG previews (marked incomplete).")
        else:
            parse_warnings.append("Renderer unavailable (soffice missing); PPTX will be built without PDF/PNG rendering (marked incomplete).")

    existing_fig_ids: Set[str] = set()
    low_text_pages: List[int] = []
    ocr_pages: List[int] = []
    parse_status = "ok"
    total_pages = 0
    primary_encrypted_error: Optional[str] = None
    header_meta = {"title": "", "authors": "", "affiliation": "", "year": "", "byline": ""}

    # 4A. Parse primary paper (PDF or text/docx)
    if paper_pdf is not None:
        pdf_rel = _rel_str(paper_pdf, input_dir)
        res = _index_pdf_document(
            pdf_path=paper_pdf,
            source_file=pdf_rel,
            span_prefix="",
            fig_prefix="",
            env_info=env_info,
            work_dir=work_dir,
            existing_fig_ids=existing_fig_ids,
            write_page_files=True,
        )
        parse_warnings.extend(res["warnings"])
        if res["ok"]:
            spans.extend(res["spans"])
            figures_list.extend(res["figures"])
            tables_map.update(res["tables"])
            existing_fig_ids.update(f["id"] for f in res["figures"])
            total_pages = res["total_pages"]
            low_text_pages = res["low_text_pages"]
            ocr_pages = res["ocr_pages"]
            parse_status = res["parse_status"]
            header_meta = extract_paper_header_meta(
                res["first_page_blocks"], res["first_page_spans"], res["pdf_meta"], paper_pdf.name
            )
        else:
            parse_status = "partial"
            if res["encrypted"]:
                primary_encrypted_error = res["error"]
            # Do NOT abort yet if other readable materials exist!
    elif paper_fallback is not None:
        fb_rel = _rel_str(paper_fallback, input_dir)
        fb_spans, _ = _index_text_or_data_file(
            paper_fallback, fb_rel, "p1", max_spans=300, tables_map=tables_map, existing_fig_ids=existing_fig_ids
        )
        spans.extend(fb_spans)
        total_pages = 1
        lib.atomic_write_text(
            work_dir / "pages" / "page_01.txt",
            "\n".join(f"[{s['span_id']}] {s['text']}" for s in fb_spans) + "\n",
        )
        header_meta = extract_paper_header_meta([], fb_spans[:6], {}, paper_fallback.name)

    # 4B. Index ALL supplementary files (including secondary PDFs, CSVs, JSONs, MDs, TXTs, DOCXs)
    supplementary_summary: List[Dict[str, Any]] = []
    sup_idx = 0
    for sf in supp_files:
        if not sf.exists() or sf.stat().st_size > 20 * 1024 * 1024:
            continue
        rel_f = _rel_str(sf, input_dir)
        sup_idx += 1
        if sf.suffix.lower() == ".pdf":
            s_res = _index_pdf_document(
                pdf_path=sf,
                source_file=rel_f,
                span_prefix=f"sup{sup_idx}-",
                fig_prefix=f"S{sup_idx}_",
                env_info=env_info,
                work_dir=work_dir,
                existing_fig_ids=existing_fig_ids,
                write_page_files=True,
            )
            parse_warnings.extend(s_res["warnings"])
            if s_res["ok"]:
                spans.extend(s_res["spans"])
                figures_list.extend(s_res["figures"])
                tables_map.update(s_res["tables"])
                existing_fig_ids.update(f["id"] for f in s_res["figures"])
                supplementary_summary.append(
                    {
                        "source_file": rel_f,
                        "kind": "pdf",
                        "span_prefix": f"sup{sup_idx}-p",
                        "span_count": len(s_res["spans"]),
                        "pages": s_res["total_pages"],
                        "preview": " ".join(sp["text"] for sp in s_res["spans"][:3])[:400],
                    }
                )
            else:
                supplementary_summary.append(
                    {"source_file": rel_f, "kind": "pdf", "status": "unreadable", "error": s_res["error"]}
                )
        elif sf.stat().st_size <= 1024 * 1024:
            try:
                sup_spans, preview = _index_text_or_data_file(
                    sf, rel_f, f"sup{sup_idx}", max_spans=120, tables_map=tables_map, existing_fig_ids=existing_fig_ids
                )
                spans.extend(sup_spans)
                supplementary_summary.append(
                    {
                        "source_file": rel_f,
                        "kind": sf.suffix.lower().lstrip("."),
                        "span_prefix": f"sup{sup_idx}",
                        "span_count": len(sup_spans),
                        "preview": preview,
                    }
                )
            except Exception as exc:
                parse_warnings.append(f"Failed to index supplementary file {rel_f}: {exc}")

    # If zero readable spans were extracted across ALL sources, emit blocked error
    if not spans:
        if primary_encrypted_error:
            write_initial_result_skeleton(
                output_dir, case_id, contract, "blocked", primary_src_rel,
                "Input PDF is password-encrypted and no other readable material was found.",
                ["PDF encrypted"],
            )
            lib.emit_error("PDF_ENCRYPTED", primary_encrypted_error)
        write_initial_result_skeleton(
            output_dir, case_id, contract, "blocked", primary_src_rel,
            "No extractable text spans found in any input material.",
            ["Zero text extracted from input documents"],
        )
        lib.emit_error("INPUT_UNREADABLE", "Zero extractable text spans found in input documents.")

    header_source_file = primary_src_rel or ""
    if not header_meta["title"]:
        fb_src = spans[0].get("source_file", primary_src_rel or "paper") if spans else (primary_src_rel or "paper")
        header_meta = extract_paper_header_meta([], spans[:6], {}, fb_src)
        header_source_file = fb_src
        if primary_src_rel and fb_src != primary_src_rel:
            parse_warnings.append(
                f"Primary source '{primary_src_rel}' unreadable; cover metadata derived from fallback source '{fb_src}'."
            )

    # Detect sections & attach figure citations
    sections, spans = detect_sections_and_tag_spans(spans)
    _attach_figure_citations(figures_list, tables_map, spans)

    spans_lines = [json.dumps(sp, ensure_ascii=False, separators=(",", ":")) for sp in spans]
    lib.atomic_write_text(work_dir / "spans.jsonl", "\n".join(spans_lines) + "\n")
    lib.atomic_write_json(work_dir / "tables.json", tables_map)
    lib.atomic_write_json(work_dir / "figures.json", figures_list)

    # 5. Parse target template & optional starting deck (kept cleanly separate for adapt_to_template!)
    template_map: Optional[Dict[str, Any]] = None
    if inputs["template_file"] is not None:
        template_map = lib.parse_template_map(inputs["template_file"])
        template_map["template_path"] = str(inputs["template_file"])
        lib.atomic_write_json(work_dir / "template_map.json", template_map)
    else:
        tmp_tpl = work_dir / "_default_template.pptx"
        # Always synthesize a clean 16:9 template with FOOTER & SLIDE_NUMBER placeholders
        lib.create_minimal_template_zip_stdlib(tmp_tpl)
        template_map = lib.parse_template_map(tmp_tpl)
        template_map["template_path"] = str(tmp_tpl)
        template_map["is_default_fallback"] = True
        lib.atomic_write_json(work_dir / "template_map.json", template_map)
        parse_warnings.append(
            f"No template .pptx/.potx provided; using built-in {template_map['slide_width_in']}x{template_map['slide_height_in']}in master."
        )

    starting_deck_map: Optional[Dict[str, Any]] = None
    if inputs["starting_deck"] is not None:
        starting_deck_map = lib.inspect_starting_deck(inputs["starting_deck"])
        starting_deck_map["starting_deck_path"] = str(inputs["starting_deck"])
        lib.atomic_write_json(work_dir / "starting_deck_map.json", starting_deck_map)

    # 6. Compute slide_slots
    outline_tpl = lib.read_json(resources_dir / "outline.template.json", {})
    slide_slots = compute_slide_slots(constraints, outline_tpl)

    if constraints["language"] == "auto":
        sample_txt = " ".join(sp["text"] for sp in spans[:30])
        zh_cnt = len(re.findall(r"[\u4e00-\u9fff]", sample_txt))
        constraints["language"] = "zh" if zh_cnt > 80 or (lib.contains_cjk(task_text[:300]) and zh_cnt > 20) else "en"

    paper_meta = {
        "file": primary_src_rel or (inputs["supplementary_files"][0].name if inputs["supplementary_files"] else ""),
        "header_source_file": header_source_file or primary_src_rel or "",
        "path": str(paper_pdf or paper_fallback or (supp_files[0] if supp_files else "")),
        "title": header_meta["title"],
        "authors": header_meta["authors"],
        "affiliation": header_meta["affiliation"],
        "year": header_meta["year"],
        "byline": header_meta["byline"],
        "total_pages": total_pages,
        "total_spans": len(spans),
        "parse_status": parse_status,
        "low_text_pages": low_text_pages,
        "ocr_pages": ocr_pages,
    }

    lib.atomic_write_json(
        work_dir / "prepare_meta.json",
        {
            "case_id": case_id,
            "task_mode": task_mode,
            "paper": paper_meta,
            "constraints": constraints,
            "contract": contract,
            "sources_manifest": inputs["sources_manifest"],
            "inputs": {
                "task_mode": task_mode,
                "paper_pdf": str(paper_pdf) if paper_pdf else None,
                "paper_text_fallback": str(paper_fallback) if paper_fallback else None,
                "template_file": str(inputs["template_file"]) if inputs["template_file"] else None,
                "starting_deck": str(inputs["starting_deck"]) if inputs["starting_deck"] else None,
                "supplementary_files": [str(p) for p in supp_files],
                "all_input_files": inputs["all_input_files"],
            },
            "parse_warnings": parse_warnings,
        },
    )

    brief, evidence_pack, budget_report = build_budgeted_brief_and_evidence(
        case_id=case_id,
        task_mode=task_mode,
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
        sources_manifest=inputs["sources_manifest"],
    )

    lib.atomic_write_json(work_dir / "brief.json", brief, indent=None)
    lib.atomic_write_json(work_dir / "evidence_pack.json", evidence_pack, indent=None)

    lib.emit_ok(
        {
            "step": "prepare",
            "case_id": case_id,
            "task_mode": task_mode,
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
