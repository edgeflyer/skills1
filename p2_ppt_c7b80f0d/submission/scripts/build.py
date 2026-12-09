#!/usr/bin/env python3
"""Command 2: build.py

Pre-validates storyline/part1/part2 plans, merges slides by slide_no, builds
or edits the PPTX strictly using template masters/layouts/placeholders with
<a:noAutofit/> and aspect-ratio-safe figure insertion, and writes deck_state,
expanded evidence_map.json, and layout_report.json.
"""

from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
import uuid
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

sys.path.insert(0, str(Path(__file__).resolve().parent))
import pptx_lib as lib


# ---------------------------------------------------------------------------
# Plan Loading & Pre-Validation
# ---------------------------------------------------------------------------


def _load_plan_list(path: Path, label: str) -> List[Dict[str, Any]]:
    if not path.exists():
        return []
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        lib.emit_error(
            "PLAN_SCHEMA",
            f"Invalid JSON in {label} (line {exc.lineno}, col {exc.colno}): {exc.msg}",
            path=label,
        )
    if data is None:
        return []
    if isinstance(data, dict):
        slides = data.get("slides")
        if slides is None:
            lib.emit_error("PLAN_SCHEMA", f"{label} must contain a 'slides' list", path=label)
    elif isinstance(data, list):
        slides = data
    else:
        lib.emit_error("PLAN_SCHEMA", f"{label} must be a JSON object with 'slides' or a list", path=label)

    if not isinstance(slides, list):
        lib.emit_error("PLAN_SCHEMA", f"{label}.slides must be a list", path=f"{label}.slides")
    for idx, item in enumerate(slides):
        if not isinstance(item, dict):
            lib.emit_error("PLAN_SCHEMA", f"{label}.slides[{idx}] must be an object", path=f"{label}.slides[{idx}]")
        if isinstance(item.get("slide_no"), bool) or not isinstance(item.get("slide_no"), int) or item["slide_no"] < 1:
            lib.emit_error("PLAN_SCHEMA", f"{label}.slides[{idx}].slide_no must be a positive integer", path=f"{label}.slides[{idx}].slide_no")
    return slides


def merge_and_validate_plans(
    work_dir: Path,
    meta: Dict[str, Any],
    spans_map: Dict[str, Dict[str, Any]],
    figures_map: Dict[str, Dict[str, Any]],
    tables_map: Dict[str, Dict[str, Any]],
    template_map: Dict[str, Any],
) -> Tuple[List[Dict[str, Any]], List[str]]:
    plan_dir = work_dir / "plan"
    story_path = plan_dir / "storyline.json"
    part1_path = plan_dir / "part1.json"
    part2_path = plan_dir / "part2.json"

    if not story_path.exists():
        lib.emit_error("PLAN_SCHEMA", "Missing /app/work/plan/storyline.json", path="plan/storyline.json")

    story_slides = _load_plan_list(story_path, "storyline")
    if not story_slides:
        lib.emit_error("PLAN_SCHEMA", "storyline.json contains zero slides", path="storyline.slides")

    part1_slides = _load_plan_list(part1_path, "part1") if part1_path.exists() else []
    part2_slides = _load_plan_list(part2_path, "part2") if part2_path.exists() else []

    merged_by_no: Dict[int, Dict[str, Any]] = {}
    detailed_nos: set = set()

    for idx, s in enumerate(story_slides):
        sno = int(s["slide_no"])
        if sno in merged_by_no:
            lib.emit_error("PLAN_SCHEMA", f"Duplicate slide_no={sno} in storyline.json", path=f"storyline.slides[{idx}].slide_no")
        role = str(s.get("role", "")).strip().lower()
        if role not in lib.ALLOWED_ROLES:
            lib.emit_error("PLAN_SCHEMA", f"Invalid role '{role}'", path=f"storyline.slides[{idx}].role")
        title = str(s.get("claim_title") or s.get("title") or "").strip()
        if not title:
            lib.emit_error("PLAN_SCHEMA", "Missing claim_title", path=f"storyline.slides[{idx}].claim_title")
        entry = dict(s)
        entry["role"] = role
        entry["claim_title"] = title
        merged_by_no[sno] = entry

    # Require storyline slide_no values to be contiguous 1..N so slide_no == physical slide_index
    expected_nos = list(range(1, len(merged_by_no) + 1))
    actual_nos = sorted(merged_by_no.keys())
    if actual_nos != expected_nos:
        lib.emit_error(
            "PLAN_SCHEMA",
            f"storyline.json slide_no must be contiguous 1..{len(merged_by_no)} (got {actual_nos})",
            path="storyline.slides",
        )

    for label, plist in (("part1", part1_slides), ("part2", part2_slides)):
        for idx, s in enumerate(plist):
            sno = int(s["slide_no"])
            if sno not in merged_by_no:
                lib.emit_error(
                    "PLAN_SCHEMA",
                    f"{label}.slides[{idx}].slide_no={sno} does not exist in storyline.json (valid: 1..{len(merged_by_no)})",
                    path=f"{label}.slides[{idx}].slide_no",
                )
            base = dict(merged_by_no[sno])
            base.update(s)
            role = str(base.get("role", "")).strip().lower()
            if role not in lib.ALLOWED_ROLES:
                lib.emit_error("PLAN_SCHEMA", f"Invalid role '{role}'", path=f"{label}.slides[{idx}].role")
            base["role"] = role
            base["claim_title"] = str(base.get("claim_title") or base.get("title") or "").strip()
            if not base["claim_title"]:
                lib.emit_error("PLAN_SCHEMA", "Missing claim_title", path=f"{label}.slides[{idx}].claim_title")
            merged_by_no[sno] = base
            detailed_nos.add(sno)

    ordered = [merged_by_no[k] for k in sorted(merged_by_no.keys())]
    for phys_idx, sl in enumerate(ordered, start=1):
        sl["slide_index"] = phys_idx

    # Slide count constraint check
    constraints = meta.get("constraints") or {}
    n_slides = len(ordered)
    exact = constraints.get("exact_slides")
    min_s = constraints.get("min_slides")
    max_s = constraints.get("max_slides")
    if exact is not None and n_slides != int(exact):
        lib.emit_error(
            "PLAN_SLIDE_COUNT",
            f"Slide count {n_slides} violates exact_slides={exact}",
            path="storyline.slides",
        )
    if min_s is not None and n_slides < int(min_s):
        lib.emit_error(
            "PLAN_SLIDE_COUNT",
            f"Slide count {n_slides} is below min_slides={min_s}",
            path="storyline.slides",
        )
    if max_s is not None and n_slides > int(max_s):
        lib.emit_error(
            "PLAN_SLIDE_COUNT",
            f"Slide count {n_slides} exceeds max_slides={max_s}",
            path="storyline.slides",
        )

    # Known layout names/indices
    layout_names = {lo["name"].lower(): lo["layout_index"] for lo in template_map.get("layouts") or []}
    layout_indices = {lo["layout_index"] for lo in template_map.get("layouts") or []}

    changes: List[str] = []
    # Validate each slide
    for i, sl in enumerate(ordered):
        sno = sl["slide_no"]
        role = sl["role"]
        is_detailed = sno in detailed_nos or bool(sl.get("bullets") or sl.get("evidence") or sl.get("notes"))

        if role in ("title", "references") and not is_detailed:
            sl["plan_status"] = "AUTO_GENERATED"
        elif is_detailed or role == "section":
            sl["plan_status"] = "READY"
        else:
            sl["plan_status"] = "PLAN_PENDING"

        # Layout validation
        lo_req = sl.get("layout", "auto")
        if lo_req not in (None, "", "auto"):
            if isinstance(lo_req, int):
                if lo_req not in layout_indices:
                    lib.emit_error("LAYOUT_MISSING", f"Layout index {lo_req} not found in template", path=f"slides[{i}].layout")
            else:
                if str(lo_req).strip().lower() not in layout_names:
                    lib.emit_error("LAYOUT_MISSING", f"Layout '{lo_req}' not found in template", path=f"slides[{i}].layout")

        # Bullets validation (single flat level, <= 4 items; merge excess cleanly if 5-6)
        bullets = sl.get("bullets")
        if bullets is not None:
            if not isinstance(bullets, list):
                lib.emit_error("PLAN_SCHEMA", "bullets must be a list of strings", path=f"slides[{i}].bullets")
            clean_bullets: List[str] = []
            for bi, b in enumerate(bullets):
                if not isinstance(b, str):
                    lib.emit_error("PLAN_SCHEMA", "bullets must be flat strings (no nested lists/objects)", path=f"slides[{i}].bullets[{bi}]")
                bt = b.strip()
                if bt:
                    clean_bullets.append(bt)
            if len(clean_bullets) > 4:
                sep = "；" if lib.contains_cjk("".join(clean_bullets)) else "; "
                merged_tail = sep.join(clean_bullets[3:])
                clean_bullets = clean_bullets[:3] + [merged_tail]
                changes.append(f"Slide {sno}: merged >4 bullets into 4 top-level bullets.")
            sl["bullets"] = clean_bullets
        else:
            sl["bullets"] = []

        # Evidence span_id validation
        ev = sl.get("evidence") or []
        if not isinstance(ev, list):
            lib.emit_error("PLAN_SCHEMA", "evidence must be a list of span_id strings", path=f"slides[{i}].evidence")
        for ei, sid in enumerate(ev):
            if not isinstance(sid, str) or sid not in spans_map:
                lib.emit_error("SPAN_NOT_FOUND", f"span_id '{sid}' not found in spans.jsonl", path=f"slides[{i}].evidence[{ei}]")

        # Figure validation with forgiving ID normalization (e.g. "Fig. 3b" / "Figure 3" -> "F3" + panel "b", "Table 2" -> "T2")
        fig = sl.get("figure")
        if fig is not None:
            if isinstance(fig, str):
                fig = {"id": fig}
                sl["figure"] = fig
            if not isinstance(fig, dict) or not fig.get("id"):
                lib.emit_error("PLAN_SCHEMA", "figure must be an object with 'id'", path=f"slides[{i}].figure")
            raw_fid = str(fig["id"]).strip()
            fid = raw_fid
            if fid not in figures_map:
                m_f = re.match(r"^(?:Figure|Fig\.?|图|F)\s*([A-Za-z]?\d+)([a-z])?$", raw_fid, re.IGNORECASE)
                m_t = re.match(r"^(?:Table|Tab\.?|表|T)\s*([A-Za-z]?\d+)([a-z])?$", raw_fid, re.IGNORECASE)
                if m_f:
                    cand = f"F{m_f.group(1)}"
                    if cand in figures_map:
                        fid = cand
                        fig["id"] = cand
                        if m_f.group(2) and not fig.get("panel"):
                            fig["panel"] = m_f.group(2)
                elif m_t:
                    cand = f"T{m_t.group(1)}"
                    if cand in figures_map:
                        fid = cand
                        fig["id"] = cand
            if fid not in figures_map:
                lib.emit_error("FIG_NOT_FOUND", f"Figure/Table '{raw_fid}' not found in extracted figures (available: {sorted(figures_map.keys())})", path=f"slides[{i}].figure.id")
            crop_p = work_dir / str(figures_map[fid].get("crop_path") or "")
            if not crop_p.exists() or not crop_p.is_file():
                lib.emit_error("FIG_NOT_FOUND", f"Cropped image for '{fid}' missing on disk: {crop_p.name}", path=f"slides[{i}].figure.id")

        # Numbers validation (strict types; allow >=1 source so model supplying both span_id and table never crashes)
        nums = sl.get("numbers") or []
        if not isinstance(nums, list):
            lib.emit_error("PLAN_SCHEMA", "numbers must be a list", path=f"slides[{i}].numbers")
        for ni, nobj in enumerate(nums):
            if not isinstance(nobj, dict) or "value" not in nobj:
                lib.emit_error("PLAN_SCHEMA", "Each numbers entry must be an object with 'value'", path=f"slides[{i}].numbers[{ni}]")
            src_kinds = sum(1 for k in ("span_id", "table", "derivation") if nobj.get(k) is not None)
            if src_kinds < 1:
                lib.emit_error(
                    "PLAN_SCHEMA",
                    "Each numbers entry must specify at least one of span_id, table, or derivation",
                    path=f"slides[{i}].numbers[{ni}]",
                )
            if nobj.get("span_id") is not None:
                sid = str(nobj["span_id"])
                if sid not in spans_map:
                    lib.emit_error("SPAN_NOT_FOUND", f"span_id '{sid}' not found", path=f"slides[{i}].numbers[{ni}].span_id")
            if nobj.get("derivation") is not None:
                deriv = nobj["derivation"]
                if not isinstance(deriv, dict):
                    lib.emit_error("PLAN_SCHEMA", "derivation must be an object", path=f"slides[{i}].numbers[{ni}].derivation")
                d_inputs = deriv.get("inputs")
                if not isinstance(d_inputs, list) or len(d_inputs) < 2:
                    lib.emit_error("PLAN_SCHEMA", "derivation.inputs must be a list of >=2 objects", path=f"slides[{i}].numbers[{ni}].derivation.inputs")
                for di, dinp in enumerate(d_inputs):
                    if not isinstance(dinp, dict):
                        lib.emit_error("PLAN_SCHEMA", "derivation.inputs item must be an object", path=f"slides[{i}].numbers[{ni}].derivation.inputs[{di}]")
                    if dinp.get("span_id") is not None:
                        sid = str(dinp["span_id"])
                        if sid not in spans_map:
                            lib.emit_error(
                                "SPAN_NOT_FOUND",
                                f"span_id '{sid}' not found",
                                path=f"slides[{i}].numbers[{ni}].derivation.inputs[{di}].span_id",
                            )

        # Notes & backup_qa validation (tolerate missing span_id on backup_qa as soft warning in finish.py)
        notes = sl.get("notes")
        if notes is not None:
            if not isinstance(notes, dict):
                lib.emit_error("PLAN_SCHEMA", "notes must be an object with transition/emphasis/conditions_and_limits/backup_qa", path=f"slides[{i}].notes")
            bqa = notes.get("backup_qa") or []
            if not isinstance(bqa, list):
                lib.emit_error("PLAN_SCHEMA", "notes.backup_qa must be a list", path=f"slides[{i}].notes.backup_qa")
            for qi, qitem in enumerate(bqa):
                if not isinstance(qitem, dict):
                    lib.emit_error("PLAN_SCHEMA", "backup_qa item must be an object", path=f"slides[{i}].notes.backup_qa[{qi}]")
                if not str(qitem.get("q") or "").strip():
                    lib.emit_error("PLAN_SCHEMA", "backup_qa item missing non-empty 'q'", path=f"slides[{i}].notes.backup_qa[{qi}].q")
                qsid = qitem.get("span_id")
                if qsid is not None and (not isinstance(qsid, str) or qsid not in spans_map):
                    lib.emit_error("SPAN_NOT_FOUND", f"backup_qa span_id '{qsid}' not found", path=f"slides[{i}].notes.backup_qa[{qi}].span_id")

    # Auto-populate title and references slides when AUTO_GENERATED
    paper = meta.get("paper") or {}
    all_cited_spans: List[str] = []
    for sl in ordered:
        for sid in sl.get("evidence") or []:
            if sid not in all_cited_spans:
                all_cited_spans.append(sid)

    for sl in ordered:
        if sl["plan_status"] == "AUTO_GENERATED":
            if sl["role"] == "title":
                if not sl.get("claim_title") or sl["claim_title"].lower() in ("title", "cover"):
                    sl["claim_title"] = paper.get("title") or meta.get("case_id") or "Research Presentation"
                sub_parts = []
                if paper.get("authors"):
                    sub_parts.append(paper["authors"])
                aud = (meta.get("constraints") or {}).get("audience")
                dur = (meta.get("constraints") or {}).get("duration_min")
                if aud:
                    sub_parts.append(f"{aud} ({int(dur)} min)" if dur else str(aud))
                sl["subtitle"] = " | ".join(sub_parts) if sub_parts else f"Source: {paper.get('file', '')}"
                if not sl.get("evidence") and spans_map:
                    first_sid = next(iter(spans_map.keys()))
                    sl["evidence"] = [first_sid]
                if not sl.get("notes"):
                    sl["notes"] = {
                        "transition": "Open the talk by framing the paper's core research question and contribution.",
                        "emphasis": f"Anchor the audience on the source study: {paper.get('file', '')}.",
                        "conditions_and_limits": "Scope follows the provided manuscript and constraints.",
                        "backup_qa": [],
                    }
            elif sl["role"] == "references":
                ref_lines: List[str] = []
                ref_lines.append(f"Primary Source: {paper.get('title') or paper.get('file', '')} ({paper.get('total_pages', '?')} pp.)")
                pages_cited = sorted({spans_map[s]["source_page"] for s in all_cited_spans if s in spans_map})
                if pages_cited:
                    ref_lines.append("Cited Paper Pages: p." + ", p.".join(str(p) for p in pages_cited[:12]))
                figs_used = []
                for s2 in ordered:
                    if s2.get("figure"):
                        fid = s2["figure"]["id"]
                        if fid not in figs_used:
                            figs_used.append(fid)
                if figs_used:
                    ref_lines.append("Figures & Tables Referenced: " + ", ".join(figs_used))
                sl["bullets"] = ref_lines[:4]
                sl["evidence"] = all_cited_spans[:4]
                if not sl.get("notes"):
                    sl["notes"] = {
                        "transition": "Summarize source provenance and invite questions from the audience.",
                        "emphasis": "Every slide claim and figure maps to explicit sentence spans in evidence_map.json.",
                        "conditions_and_limits": "Additional citations appear in the original paper bibliography.",
                        "backup_qa": [],
                    }

    return ordered, changes


# ---------------------------------------------------------------------------
# Layout Selection & Placeholder Filling
# ---------------------------------------------------------------------------


def select_layout_info(
    template_map: Dict[str, Any],
    role: str,
    has_figure: bool,
    requested_layout: Any,
) -> Dict[str, Any]:
    layouts = template_map.get("layouts") or []
    if not layouts:
        lib.emit_error("LAYOUT_MISSING", "Template contains zero slide layouts")

    if requested_layout not in (None, "", "auto"):
        if isinstance(requested_layout, int):
            for lo in layouts:
                if lo["layout_index"] == requested_layout:
                    return lo
        else:
            rl = str(requested_layout).strip().lower()
            for lo in layouts:
                if lo["name"].lower() == rl:
                    return lo

    def _ph_types(lo: Dict[str, Any]) -> List[str]:
        return [p["type"] for p in lo["placeholders"]]

    def _body_phs(lo: Dict[str, Any]) -> List[Dict[str, Any]]:
        return [p for p in lo["placeholders"] if p["type"] in ("BODY", "OBJECT", "PICTURE")]

    def _has_title(lo: Dict[str, Any]) -> bool:
        return any(p["type"] in ("TITLE", "CENTER_TITLE") for p in lo["placeholders"])

    if role == "title":
        for lo in layouts:
            pts = _ph_types(lo)
            if "CENTER_TITLE" in pts or ("TITLE" in pts and "SUBTITLE" in pts) or "title slide" in lo["name"].lower():
                return lo
        return layouts[0]

    if role == "section":
        for lo in layouts:
            nl = lo["name"].lower()
            if "section" in nl or ("TITLE" in _ph_types(lo) and not _body_phs(lo)):
                return lo
        for lo in layouts:
            if _has_title(lo):
                return lo
        return layouts[0]

    if has_figure:
        # Prefer layout with TITLE + (>= 2 content/picture placeholders)
        best = None
        for lo in layouts:
            if not _has_title(lo):
                continue
            bphs = _body_phs(lo)
            if len(bphs) >= 2:
                # Prefer PICTURE + BODY or Two Content
                nl = lo["name"].lower()
                if any(p["type"] == "PICTURE" for p in bphs) or "two" in nl or "comparison" in nl or "picture" in nl:
                    return lo
                if best is None:
                    best = lo
        if best is not None:
            return best

    # Standard Title + Content
    for lo in layouts:
        if _has_title(lo) and len(_body_phs(lo)) >= 1:
            if len(_body_phs(lo)) == 1 or "title and content" in lo["name"].lower():
                return lo
    for lo in layouts:
        if _has_title(lo) and len(_body_phs(lo)) >= 1:
            return lo
    return layouts[0]


def _get_placeholder_by_idx(slide: Any, idx: int) -> Optional[Any]:
    for ph in slide.placeholders:
        if int(ph.placeholder_format.idx) == int(idx):
            return ph
    return None


def _write_text_to_frame(
    text_frame: Any,
    paragraphs: Sequence[str],
    font_pt: float,
    latin_sub: Optional[str],
    ea_font: Optional[str],
    is_bullet: bool = False,
) -> None:
    from pptx.util import Pt

    text_frame.clear()
    text_frame.word_wrap = True
    # Enforce <a:noAutofit/> in strict OOXML schema order on slide-level <a:bodyPr>
    lib.enforce_no_autofit(text_frame._txBody)

    non_empty = [p.strip() for p in paragraphs if p and p.strip()]
    if not non_empty:
        return

    for idx, ptext in enumerate(non_empty):
        p = text_frame.paragraphs[0] if idx == 0 else text_frame.add_paragraph()
        p.level = 0
        run = p.add_run()
        run.text = ptext
        run.font.size = Pt(font_pt)
        # Preserve theme color inheritance: never hardcode run.font.color.rgb!
        use_ea = ea_font if (ea_font and lib.contains_cjk(ptext)) else None
        lib.set_run_fonts(run, latin_font=latin_sub, ea_font=use_ea)


def _compute_aspect_fit_box(
    img_path: Path,
    box_left_in: float,
    box_top_in: float,
    box_w_in: float,
    box_h_in: float,
) -> Dict[str, Any]:
    """Compute centered aspect-ratio-preserving picture rect using pure stdlib PNG header."""
    img_w_px, img_h_px = lib.read_png_size(img_path)
    aspect = max(0.05, img_w_px / max(1.0, float(img_h_px)))
    pad = 0.06
    avail_w = max(0.5, box_w_in - 2 * pad)
    avail_h = max(0.5, box_h_in - 2 * pad)
    if avail_w / avail_h > aspect:
        final_h = avail_h
        final_w = final_h * aspect
    else:
        final_w = avail_w
        final_h = final_w / aspect
    left = box_left_in + (box_w_in - final_w) / 2.0
    top = box_top_in + (box_h_in - final_h) / 2.0
    return {
        "left_in": round(left, 3),
        "top_in": round(top, 3),
        "width_in": round(final_w, 3),
        "height_in": round(final_h, 3),
        "aspect_ratio": round(aspect, 3),
    }


def _insert_picture_fit(
    slide: Any,
    img_path: Path,
    box_left_in: float,
    box_top_in: float,
    box_w_in: float,
    box_h_in: float,
    target_ph: Optional[Any] = None,
) -> Dict[str, Any]:
    """Insert image preserving exact aspect ratio, centered in target box."""
    from pptx.util import Inches

    box = _compute_aspect_fit_box(img_path, box_left_in, box_top_in, box_w_in, box_h_in)

    # Clear unused placeholder prompt text if we place picture over a generic OBJECT/BODY placeholder
    if target_ph is not None:
        try:
            if target_ph.has_text_frame:
                target_ph.text_frame.clear()
            sp_el = target_ph._element
            sp_el.getparent().remove(sp_el)
        except Exception:
            pass

    slide.shapes.add_picture(
        str(img_path),
        Inches(box["left_in"]),
        Inches(box["top_in"]),
        width=Inches(box["width_in"]),
        height=Inches(box["height_in"]),
    )
    return box


def _format_speaker_notes(notes_obj: Optional[Dict[str, Any]], spans_map: Dict[str, Dict[str, Any]]) -> str:
    if not isinstance(notes_obj, dict):
        return ""
    lines: List[str] = []
    tr = str(notes_obj.get("transition") or "").strip()
    em = str(notes_obj.get("emphasis") or "").strip()
    cl = str(notes_obj.get("conditions_and_limits") or "").strip()
    bqa = notes_obj.get("backup_qa") or []
    if tr:
        lines.append(f"[Transition] {tr}")
    if em:
        lines.append(f"[Emphasis] {em}")
    if cl:
        lines.append(f"[Conditions & Limits] {cl}")
    if bqa:
        lines.append("[Backup Q&A]")
        for item in bqa:
            q = str(item.get("q") or "").strip()
            sid = item.get("span_id")
            if sid and sid in spans_map:
                sp = spans_map[sid]
                ans = str(sp.get("text") or "").strip()
                if len(ans) > 140:
                    ans = ans[:137] + "..."
                lines.append(f"- Q: {q} | A: {ans} (Ref: {sid}, p.{sp['source_page']})")
            elif q:
                lines.append(f"- Q: {q}")
    return "\n".join(lines)


def _deterministic_shorten_title(title: str, width_in: float, height_in: float, target_pt: float) -> Tuple[str, bool, float]:
    """Deterministically shorten an overly long title at clause/word boundaries so it fits at >= target_pt.

    Returns (final_title, was_shortened, cut_ratio).
    """
    orig = title.strip()
    _, ov, _ = lib.fit_font_size([orig], width_in, height_in, template_pt=target_pt, min_pt=target_pt, is_bullet=False)
    if not ov:
        return orig, False, 0.0

    # Try stripping trailing parenthetical or clause after colon/semicolon/comma/dash first
    cleaned = re.sub(r"\s*[\(（][^)）]{6,}[\)）]\s*$", "", orig).strip()
    if cleaned and cleaned != orig:
        _, ov2, _ = lib.fit_font_size([cleaned], width_in, height_in, template_pt=target_pt, min_pt=target_pt, is_bullet=False)
        if not ov2:
            return cleaned, True, max(0.0, 1.0 - len(cleaned) / max(1, len(orig)))

    # Binary search / progressive word or CJK-character truncation until it fits at target_pt
    is_cjk = lib.contains_cjk(orig)
    tokens = list(orig) if is_cjk else orig.split()
    best = orig
    for k in range(len(tokens) - 1, 2, -1):
        cand = ("".join(tokens[:k]) if is_cjk else " ".join(tokens[:k])).rstrip(" ,;:，；：-–—") + "…"
        _, ov_k, _ = lib.fit_font_size([cand], width_in, height_in, template_pt=target_pt, min_pt=target_pt, is_bullet=False)
        if not ov_k:
            best = cand
            break
    cut_ratio = max(0.0, 1.0 - (len(best) - 1) / max(1, len(orig)))
    return best, (best != orig), cut_ratio


def _insert_native_table_pptx(
    slide: Any,
    headers: List[str],
    rows: List[List[str]],
    box_l: float,
    box_t: float,
    box_w: float,
    box_h: float,
    latin_sub: Optional[str],
    ea_font: Optional[str],
) -> Dict[str, Any]:
    """Render a native editable PowerPoint table inside the figure/table placeholder region."""
    from pptx.dml.color import RGBColor
    from pptx.util import Inches, Pt

    max_rows = min(len(rows), 7)
    max_cols = min(len(headers), 6)
    use_headers = headers[:max_cols]
    use_rows = [(r + [""] * max_cols)[:max_cols] for r in rows[:max_rows]]

    total_r = 1 + len(use_rows)
    total_c = max(1, len(use_headers))
    tbl_h = min(box_h, max(1.2, total_r * 0.44))
    tbl_top = box_t + max(0.0, (box_h - tbl_h) / 2.0)

    shape = slide.shapes.add_table(total_r, total_c, Inches(box_l), Inches(tbl_top), Inches(box_w), Inches(tbl_h))
    tbl = shape.table
    font_pt = 11.5 if total_c <= 4 and total_r <= 5 else 10.5

    all_grid = [use_headers] + use_rows
    for r_i, row_vals in enumerate(all_grid):
        for c_i, val in enumerate(row_vals):
            cell = tbl.cell(r_i, c_i)
            tf = cell.text_frame
            tf.clear()
            tf.word_wrap = True
            lib.enforce_no_autofit(tf._txBody)
            p = tf.paragraphs[0]
            run = p.add_run()
            run.text = str(val or "").strip()
            run.font.size = Pt(font_pt)
            if r_i == 0:
                run.font.bold = True
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(0xE8, 0xEE, 0xF7)
            use_ea = ea_font if (ea_font and lib.contains_cjk(run.text)) else None
            lib.set_run_fonts(run, latin_font=latin_sub, ea_font=use_ea)

    return {
        "left_in": round(box_l, 3),
        "top_in": round(tbl_top, 3),
        "width_in": round(box_w, 3),
        "height_in": round(tbl_h, 3),
        "native_table": True,
        "rows": len(use_rows),
        "cols": total_c,
    }


def _format_figure_caption_label(fig: Dict[str, Any], frec: Dict[str, Any]) -> str:
    panel = f"{fig['panel']}" if fig.get("panel") else ""
    prefix = "Table" if frec["kind"] == "table" else "Fig."
    vkind = frec.get("visual_kind", "")
    tag = ""
    if vkind == "schematic_or_architecture":
        tag = " [Schematic]"
    elif vkind == "experimental_chart":
        tag = " [Data]"
    cap_clean = re.sub(r"^(?:Figure|Fig\.?|Table|Tab\.?|图|表)\s*[A-Za-z]?\d+[a-zA-Z]?\s*[:.：\-–—\s]*", "", str(frec.get("caption") or ""), flags=re.IGNORECASE).strip()
    if len(cap_clean) > 68:
        cap_clean = cap_clean[:65] + "…"
    return f"{prefix} {frec['number']}{panel} (p.{frec['source_page']}){tag}: {cap_clean}" if cap_clean else f"{prefix} {frec['number']}{panel} (p.{frec['source_page']}){tag}"


def _format_source_citation(sl: Dict[str, Any], figures_map: Dict[str, Dict[str, Any]], spans_map: Dict[str, Dict[str, Any]]) -> str:
    parts: List[str] = []
    pages = sorted({spans_map[s]["source_page"] for s in (sl.get("evidence") or []) if s in spans_map and spans_map[s].get("source_page", 0) > 0})
    fig = sl.get("figure")
    fig_str = ""
    if fig and fig.get("id") in figures_map:
        frec = figures_map[fig["id"]]
        panel = f"{fig['panel']}" if fig.get("panel") else ""
        prefix = "Table" if frec["kind"] == "table" else "Fig."
        vkind = frec.get("visual_kind", "")
        vtag = " (schematic)" if vkind == "schematic_or_architecture" else ""
        fp = frec["source_page"]
        fig_str = f"{prefix} {frec['number']}{panel}{vtag}" if fp in pages else f"{prefix} {frec['number']}{panel}{vtag} (p.{fp})"
    if pages:
        p_str = ", ".join(f"p.{p}" for p in pages[:4])
        if fig_str:
            parts.append(f"Source: {p_str}, {fig_str}")
        else:
            parts.append(f"Source: {p_str}")
    elif fig_str:
        parts.append(f"Source: {fig_str}")
    return " | ".join(parts)


def _build_slide_content(
    slide: Any,
    layout_info: Dict[str, Any],
    sl: Dict[str, Any],
    work_dir: Path,
    template_map: Dict[str, Any],
    figures_map: Dict[str, Dict[str, Any]],
    spans_map: Dict[str, Dict[str, Any]],
    latin_title_sub: Optional[str],
    latin_body_sub: Optional[str],
    ea_font: Optional[str],
    changes: List[str],
    tables_map: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    tables_map = tables_map or {}
    from pptx.util import Inches, Pt

    sno = sl["slide_no"]
    role = sl["role"]
    phs = layout_info["placeholders"]
    slide_w = float(template_map["slide_width_in"])
    slide_h = float(template_map["slide_height_in"])

    title_ph_info = next((p for p in phs if p["type"] in ("TITLE", "CENTER_TITLE")), None)
    subtitle_ph_info = next((p for p in phs if p["type"] == "SUBTITLE"), None)
    body_phs_info = [p for p in phs if p["type"] in ("BODY", "OBJECT", "PICTURE")]
    body_phs_info.sort(key=lambda p: (round(p["left_in"], 2), round(p["top_in"], 2)))
    footer_ph_info = next((p for p in phs if p["type"] == "FOOTER"), None)
    sldnum_ph_info = next((p for p in phs if p["type"] == "SLIDE_NUMBER"), None)

    overflows: List[Dict[str, Any]] = []
    ph_usage: List[Dict[str, Any]] = []
    added_footnote_box = False

    # 1. Title placeholder: deterministically guarantee commanding >=26pt title hierarchy on content slides!
    title_text = sl["claim_title"]
    chosen_title_pt: Optional[float] = None
    if title_ph_info:
        t_ph = _get_placeholder_by_idx(slide, title_ph_info["idx"])
        if t_ph is not None and t_ph.has_text_frame:
            t_w = title_ph_info["width_in"] or (slide_w - 1.0)
            t_h = title_ph_info["height_in"] or 1.1
            is_cover = role in ("title", "section")
            title_tpl_cap = float(title_ph_info["default_font_pt"]) if is_cover else min(float(title_ph_info["default_font_pt"]), 30.0)
            title_hier_floor = 26.0 if (not is_cover and t_h >= 0.85) else lib.FONT_MIN_PT["title"]
            t_pt, t_ov, t_hint = lib.fit_font_size(
                [title_text],
                t_w,
                t_h,
                template_pt=title_tpl_cap,
                min_pt=title_hier_floor,
                is_bullet=False,
            )
            rendered_title = title_text
            if t_ov and not is_cover:
                # Deterministically shorten on word/clause boundary so rendered slide NEVER collapses below 26pt!
                short_t, did_cut, cut_ratio = _deterministic_shorten_title(title_text, t_w, t_h, title_hier_floor)
                if did_cut:
                    rendered_title = short_t
                    t_pt = title_hier_floor
                    changes.append(f"Slide {sno}: shortened overly long title to fit at {title_hier_floor:.0f}pt ('{short_t}').")
                # Only trigger blocking OVERFLOW if raw title severely exceeded capacity (cut > 30% or overflows even at 20pt)
                _, hard_ov, hard_hint = lib.fit_font_size([title_text], t_w, t_h, template_pt=title_tpl_cap, min_pt=lib.FONT_MIN_PT["title"], is_bullet=False)
                if hard_ov or cut_ratio > 0.30:
                    overflows.append({"slide_no": sno, "element": "title", "code": "OVERFLOW", "hint": hard_hint or t_hint})
            elif t_ov:
                t_pt, t_ov2, t_hint2 = lib.fit_font_size([title_text], t_w, t_h, template_pt=title_tpl_cap, min_pt=lib.FONT_MIN_PT["title"], is_bullet=False)
                if t_ov2:
                    overflows.append({"slide_no": sno, "element": "title", "code": "OVERFLOW", "hint": t_hint2})

            chosen_title_pt = t_pt
            sl["rendered_title"] = rendered_title
            _write_text_to_frame(t_ph.text_frame, [rendered_title], t_pt, latin_title_sub, ea_font, is_bullet=False)
            ph_usage.append(
                {
                    "idx": title_ph_info["idx"],
                    "role": "title",
                    "type": title_ph_info["type"],
                    "font_pt": t_pt,
                    "template_default_pt": title_ph_info["default_font_pt"],
                    "no_autofit_written": True,
                    "shortened": rendered_title != title_text,
                    "box_in": [title_ph_info["left_in"], title_ph_info["top_in"], t_w, t_h],
                }
            )

    # 2. Subtitle for title/section slides
    if role in ("title", "section") and subtitle_ph_info:
        sub_text = str(sl.get("subtitle") or (sl["bullets"][0] if sl.get("bullets") else "")).strip()
        s_ph = _get_placeholder_by_idx(slide, subtitle_ph_info["idx"])
        if s_ph is not None and s_ph.has_text_frame and sub_text:
            sw = subtitle_ph_info["width_in"] or (slide_w - 1.5)
            sh = subtitle_ph_info["height_in"] or 1.2
            s_pt, _, _ = lib.fit_font_size(
                [sub_text], sw, sh, template_pt=subtitle_ph_info["default_font_pt"], min_pt=lib.FONT_MIN_PT["body"]
            )
            _write_text_to_frame(s_ph.text_frame, [sub_text], s_pt, latin_body_sub, ea_font, is_bullet=False)
            ph_usage.append(
                {
                    "idx": subtitle_ph_info["idx"],
                    "role": "subtitle",
                    "type": subtitle_ph_info["type"],
                    "font_pt": s_pt,
                    "template_default_pt": subtitle_ph_info["default_font_pt"],
                    "no_autofit_written": True,
                    "box_in": [subtitle_ph_info["left_in"], subtitle_ph_info["top_in"], sw, sh],
                }
            )

    # 3. Body bullets & optional Figure
    fig = sl.get("figure")
    has_fig = bool(fig and fig.get("id") in figures_map)
    bullets = list(sl.get("bullets") or [])
    if role == "title" and not subtitle_ph_info and sl.get("subtitle"):
        bullets = [sl["subtitle"]] + bullets

    fig_placement: Optional[Dict[str, Any]] = None

    if sl.get("plan_status") != "PLAN_PENDING" and role not in ("title", "section"):
        text_ph_info: Optional[Dict[str, Any]] = None
        fig_ph_info: Optional[Dict[str, Any]] = None

        if has_fig:
            if len(body_phs_info) >= 2:
                # Prefer PICTURE placeholder for figure if one exists, else right-hand content placeholder
                pic_cands = [p for p in body_phs_info if p["type"] == "PICTURE"]
                if pic_cands:
                    fig_ph_info = pic_cands[0]
                    text_ph_info = next((p for p in body_phs_info if p["idx"] != fig_ph_info["idx"]), None)
                else:
                    text_ph_info = body_phs_info[0]
                    fig_ph_info = body_phs_info[1]
            elif len(body_phs_info) == 1:
                text_ph_info = body_phs_info[0]
        else:
            if body_phs_info:
                text_ph_info = next((p for p in body_phs_info if p["type"] != "PICTURE"), body_phs_info[0])

            if text_ph_info is not None and bullets:
                b_ph = _get_placeholder_by_idx(slide, text_ph_info["idx"])
            else:
                b_ph = None

            if text_ph_info is None and bullets:
                # Extreme template fallback: layout has Title + Picture (or Title Only) with zero BODY/OBJECT placeholder
                bw = round((slide_w - 1.2) * (0.48 if has_fig else 1.0), 3)
                bh = round(slide_h - 2.3, 3)
                body_tpl_cap = min(18.0, max(lib.FONT_MIN_PT["body"], (chosen_title_pt or 28.0) - 8.0))
                b_pt, b_ov, b_hint = lib.fit_font_size(bullets, bw, bh, template_pt=body_tpl_cap, min_pt=lib.FONT_MIN_PT["body"], is_bullet=True)
                fb_tb = slide.shapes.add_textbox(Inches(0.5), Inches(1.45), Inches(bw), Inches(bh))
                _write_text_to_frame(fb_tb.text_frame, bullets, b_pt, latin_body_sub, ea_font, is_bullet=True)
                changes.append(f"Slide {sno}: layout '{layout_info['name']}' lacks body placeholder; placed bullets in left textbox.")
                ph_usage.append(
                    {
                        "idx": None,
                        "role": "body",
                        "type": "ADDED_BODY_TEXTBOX",
                        "fallback_reason": "layout_lacks_body_placeholder",
                        "font_pt": b_pt,
                        "template_default_pt": body_tpl_cap,
                        "no_autofit_written": True,
                        "box_in": [0.5, 1.45, bw, bh],
                    }
                )
                if b_ov:
                    overflows.append({"slide_no": sno, "element": "body", "code": "OVERFLOW", "hint": b_hint})

        # Populate text placeholder
        if text_ph_info is not None and bullets:
            b_ph = _get_placeholder_by_idx(slide, text_ph_info["idx"])
            if b_ph is not None and b_ph.has_text_frame:
                bw = text_ph_info["width_in"] or (slide_w - 1.2)
                bh = text_ph_info["height_in"] or (slide_h - 2.4)
                # Only if template lacks any 2-content layout and slide has a figure: split single placeholder width
                if has_fig and fig_ph_info is None:
                    bw = round(bw * 0.48, 3)
                    b_ph.width = Inches(bw)
                    changes.append(f"Slide {sno}: template lacks two-content layout; narrowed body placeholder to place figure beside bullets.")

                # Enforce crisp academic typographic hierarchy: body <= min(tpl, 18pt, title - 8pt), floored at 12pt
                body_tpl_cap = min(float(text_ph_info["default_font_pt"]), 18.0)
                if chosen_title_pt is not None:
                    body_tpl_cap = min(body_tpl_cap, max(lib.FONT_MIN_PT["body"], chosen_title_pt - 8.0))
                b_pt, b_ov, b_hint = lib.fit_font_size(
                    bullets,
                    bw,
                    bh,
                    template_pt=body_tpl_cap,
                    min_pt=lib.FONT_MIN_PT["body"],
                    is_bullet=True,
                )
                # First overflow mitigation: merge adjacent same-level bullets once
                if b_ov and len(bullets) >= 3:
                    sep = "；" if lib.contains_cjk("".join(bullets)) else "; "
                    merged_bullets = bullets[:-2] + [f"{bullets[-2]}{sep}{bullets[-1]}"]
                    m_pt, m_ov, m_hint = lib.fit_font_size(
                        merged_bullets,
                        bw,
                        bh,
                        template_pt=body_tpl_cap,
                        min_pt=lib.FONT_MIN_PT["body"],
                        is_bullet=True,
                    )
                    if not m_ov or m_pt > b_pt:
                        bullets = merged_bullets
                        b_pt, b_ov, b_hint = m_pt, m_ov, m_hint
                        changes.append(f"Slide {sno}: merged last two same-level bullets to fit body placeholder.")

                _write_text_to_frame(b_ph.text_frame, bullets, b_pt, latin_body_sub, ea_font, is_bullet=True)
                ph_usage.append(
                    {
                        "idx": text_ph_info["idx"],
                        "role": "body",
                        "type": text_ph_info["type"],
                        "font_pt": b_pt,
                        "template_default_pt": text_ph_info["default_font_pt"],
                        "no_autofit_written": True,
                        "box_in": [text_ph_info["left_in"], text_ph_info["top_in"], bw, bh],
                    }
                )
                if b_ov:
                    overflows.append({"slide_no": sno, "element": "body", "code": "OVERFLOW", "hint": b_hint})

        # Insert cropped figure OR native editable table (when figure.render=="native" or native_table provided)
        native_tbl_data = sl.get("native_table")
        if not native_tbl_data and has_fig and fig.get("render") == "native":
            t_rec_nat = tables_map.get(fig["id"])
            if t_rec_nat and t_rec_nat.get("headers") and t_rec_nat.get("rows"):
                native_tbl_data = {"headers": t_rec_nat["headers"], "rows": t_rec_nat["rows"]}

        if has_fig or native_tbl_data:
            frec = figures_map[fig["id"]] if has_fig else None
            img_path = (work_dir / frec["crop_path"]) if frec else None
            cap_h = 0.42
            if fig_ph_info is not None:
                f_ph = _get_placeholder_by_idx(slide, fig_ph_info["idx"])
                box_l, box_t = fig_ph_info["left_in"], fig_ph_info["top_in"]
                box_w, box_h = fig_ph_info["width_in"] or 4.2, fig_ph_info["height_in"] or 4.0
            elif text_ph_info is not None:
                f_ph = None
                orig_w = text_ph_info["width_in"] or (slide_w - 1.2)
                box_l, box_t = text_ph_info["left_in"] + orig_w * 0.51, text_ph_info["top_in"]
                box_w, box_h = orig_w * 0.49, text_ph_info["height_in"] or 4.0
            else:
                f_ph = None
                box_l, box_t, box_w, box_h = slide_w * 0.5, 1.5, slide_w * 0.45, slide_h - 2.3

            if native_tbl_data and native_tbl_data.get("headers") and native_tbl_data.get("rows"):
                if f_ph is not None:
                    try:
                        f_ph._element.getparent().remove(f_ph._element)
                    except Exception:
                        pass
                fig_placement = _insert_native_table_pptx(
                    slide, native_tbl_data["headers"], native_tbl_data["rows"], box_l, box_t, box_w, max(1.0, box_h - cap_h), latin_body_sub, ea_font
                )
                fig_placement["placeholder_idx"] = fig_ph_info["idx"] if fig_ph_info else None
            elif img_path is not None and img_path.exists():
                fig_placement = _insert_picture_fit(
                    slide, img_path, box_l, box_t, box_w, max(1.0, box_h - cap_h), target_ph=f_ph
                )
                fig_placement["placeholder_idx"] = fig_ph_info["idx"] if fig_ph_info else None

            if fig_placement is not None and frec is not None:
                cap_label = _format_figure_caption_label(fig, frec)
                cap_top = min(box_t + box_h - cap_h, fig_placement["top_in"] + fig_placement["height_in"] + 0.05)
                cap_tb = slide.shapes.add_textbox(Inches(box_l), Inches(cap_top), Inches(box_w), Inches(cap_h))
                _write_text_to_frame(cap_tb.text_frame, [cap_label], 10.5, latin_body_sub, ea_font, is_bullet=False)
                fig_placement["caption_label"] = cap_label

    # Remove any completely empty leftover body/picture placeholders so LibreOffice doesn't show "Click to add text"
    for pinfo in body_phs_info:
        used_idxs = {u["idx"] for u in ph_usage}
        if fig_placement and fig_placement.get("placeholder_idx") == pinfo["idx"]:
            continue
        if pinfo["idx"] not in used_idxs:
            rem_ph = _get_placeholder_by_idx(slide, pinfo["idx"])
            if rem_ph is not None:
                try:
                    rem_ph._element.getparent().remove(rem_ph._element)
                except Exception:
                    pass

    # 4. Source citation footer: ALWAYS use REAL master FOOTER placeholder (idx) when layout has one!
    #    Only fall back to ADDED_FOOTNOTE_TEXTBOX if template layout genuinely lacks any FOOTER placeholder.
    cite_str = _format_source_citation(sl, figures_map, spans_map)
    fallback_reason: Optional[str] = None
    if cite_str and role != "title":
        ft_pt = max(lib.FONT_MIN_PT["footnote"], min(11.0, footer_ph_info["default_font_pt"])) if footer_ph_info else lib.FONT_MIN_PT["footnote"]
        used_real_footer = False
        if footer_ph_info is not None:
            ft_ph = _get_placeholder_by_idx(slide, footer_ph_info["idx"])
            if ft_ph is not None and ft_ph.has_text_frame:
                _write_text_to_frame(ft_ph.text_frame, [cite_str], ft_pt, latin_body_sub, ea_font, is_bullet=False)
                used_real_footer = True
            else:
                # Instantiate REAL OOXML <p:ph type="ftr" idx="..."/> with empty <p:spPr/> to inherit master footer position/theme!
                used_real_footer = lib.instantiate_footer_or_sldnum_placeholder(
                    slide=slide,
                    ph_type="FOOTER",
                    ph_idx=footer_ph_info["idx"],
                    name=footer_ph_info.get("name", "Footer Placeholder"),
                    text=cite_str,
                    font_pt=ft_pt,
                    latin_sub=latin_body_sub,
                    ea_font=ea_font,
                )
            if used_real_footer:
                ph_usage.append(
                    {
                        "idx": footer_ph_info["idx"],
                        "role": "footnote",
                        "type": "FOOTER",
                        "font_pt": ft_pt,
                        "template_default_pt": footer_ph_info["default_font_pt"],
                        "no_autofit_written": True,
                        "box_in": [
                            footer_ph_info["left_in"],
                            footer_ph_info["top_in"],
                            footer_ph_info["width_in"] or (slide_w - 1.5),
                            footer_ph_info["height_in"] or 0.4,
                        ],
                    }
                )
        if not used_real_footer:
            fallback_reason = "layout_lacks_footer_placeholder" if footer_ph_info is None else "footer_placeholder_instantiation_failed"
            tb_left = 0.5
            tb_w = max(3.0, slide_w - 1.4)
            tb_h = 0.34
            tb_top = max(0.2, slide_h - 0.42)
            tb = slide.shapes.add_textbox(Inches(tb_left), Inches(tb_top), Inches(tb_w), Inches(tb_h))
            _write_text_to_frame(tb.text_frame, [cite_str], lib.FONT_MIN_PT["footnote"], latin_body_sub, ea_font, is_bullet=False)
            added_footnote_box = True
            ph_usage.append(
                {
                    "idx": None,
                    "role": "footnote",
                    "type": "ADDED_FOOTNOTE_TEXTBOX",
                    "fallback_reason": fallback_reason,
                    "font_pt": lib.FONT_MIN_PT["footnote"],
                    "template_default_pt": lib.FONT_MIN_PT["footnote"],
                    "no_autofit_written": True,
                    "box_in": [tb_left, tb_top, tb_w, tb_h],
                }
            )

    if sldnum_ph_info is not None and role != "title":
        sn_ph = _get_placeholder_by_idx(slide, sldnum_ph_info["idx"])
        if sn_ph is not None and sn_ph.has_text_frame:
            _write_text_to_frame(sn_ph.text_frame, [str(sno)], lib.FONT_MIN_PT["footnote"], latin_body_sub, ea_font, is_bullet=False)
        else:
            lib.instantiate_footer_or_sldnum_placeholder(
                slide=slide,
                ph_type="SLIDE_NUMBER",
                ph_idx=sldnum_ph_info["idx"],
                name=sldnum_ph_info.get("name", "Slide Number Placeholder"),
                text=str(sno),
                font_pt=lib.FONT_MIN_PT["footnote"],
                latin_sub=latin_body_sub,
                ea_font=ea_font,
            )

    # 5. Speaker notes
    notes_str = _format_speaker_notes(sl.get("notes"), spans_map)
    if notes_str:
        ns = slide.notes_slide
        if ns and ns.notes_text_frame:
            ns.notes_text_frame.text = notes_str

    return {
        "slide_index": sno,
        "role": role,
        "plan_status": sl["plan_status"],
        "layout_index": layout_info["layout_index"],
        "layout_name": layout_info["name"],
        "placeholders_used": ph_usage,
        "figure_placement": fig_placement,
        "added_footnote_textbox": added_footnote_box,
        "overflows": overflows,
        "final_bullets": bullets,
    }


def _build_slide_spec_stdlib(
    layout_info: Dict[str, Any],
    sl: Dict[str, Any],
    work_dir: Path,
    template_map: Dict[str, Any],
    figures_map: Dict[str, Dict[str, Any]],
    spans_map: Dict[str, Dict[str, Any]],
    latin_title_sub: Optional[str],
    latin_body_sub: Optional[str],
    ea_font: Optional[str],
    changes: List[str],
) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    """Compute exact placeholder/figure/footnote/notes spec for pure-stdlib OOXML backend."""
    sno = sl["slide_no"]
    role = sl["role"]
    phs = layout_info["placeholders"]
    slide_w = float(template_map["slide_width_in"])
    slide_h = float(template_map["slide_height_in"])

    title_ph_info = next((p for p in phs if p["type"] in ("TITLE", "CENTER_TITLE")), None)
    subtitle_ph_info = next((p for p in phs if p["type"] == "SUBTITLE"), None)
    body_phs_info = [p for p in phs if p["type"] in ("BODY", "OBJECT", "PICTURE")]
    body_phs_info.sort(key=lambda p: (round(p["left_in"], 2), round(p["top_in"], 2)))
    footer_ph_info = next((p for p in phs if p["type"] == "FOOTER"), None)
    sldnum_ph_info = next((p for p in phs if p["type"] == "SLIDE_NUMBER"), None)

    overflows: List[Dict[str, Any]] = []
    ph_usage: List[Dict[str, Any]] = []
    ph_specs: List[Dict[str, Any]] = []
    added_footnote_box = False
    footnote_box_spec: Optional[Dict[str, Any]] = None
    picture_spec: Optional[Dict[str, Any]] = None
    fig_placement: Optional[Dict[str, Any]] = None

    # 1. Title (deterministically guarantee >=26pt visual hierarchy in stdlib path too!)
    title_text = sl["claim_title"]
    chosen_title_pt: Optional[float] = None
    if title_ph_info:
        t_w = title_ph_info["width_in"] or (slide_w - 1.0)
        t_h = title_ph_info["height_in"] or 1.1
        is_cover = role in ("title", "section")
        title_tpl_cap = float(title_ph_info["default_font_pt"]) if is_cover else min(float(title_ph_info["default_font_pt"]), 30.0)
        title_hier_floor = 26.0 if (not is_cover and t_h >= 0.85) else lib.FONT_MIN_PT["title"]
        t_pt, t_ov, t_hint = lib.fit_font_size(
            [title_text], t_w, t_h, template_pt=title_tpl_cap, min_pt=title_hier_floor, is_bullet=False
        )
        rendered_title = title_text
        if t_ov and not is_cover:
            short_t, did_cut, cut_ratio = _deterministic_shorten_title(title_text, t_w, t_h, title_hier_floor)
            if did_cut:
                rendered_title = short_t
                t_pt = title_hier_floor
                changes.append(f"Slide {sno}: shortened overly long title to fit at {title_hier_floor:.0f}pt ('{short_t}').")
            _, hard_ov, hard_hint = lib.fit_font_size([title_text], t_w, t_h, template_pt=title_tpl_cap, min_pt=lib.FONT_MIN_PT["title"], is_bullet=False)
            if hard_ov or cut_ratio > 0.30:
                overflows.append({"slide_no": sno, "element": "title", "code": "OVERFLOW", "hint": hard_hint or t_hint})
        elif t_ov:
            t_pt, t_ov2, t_hint2 = lib.fit_font_size([title_text], t_w, t_h, template_pt=title_tpl_cap, min_pt=lib.FONT_MIN_PT["title"], is_bullet=False)
            if t_ov2:
                overflows.append({"slide_no": sno, "element": "title", "code": "OVERFLOW", "hint": t_hint2})
        chosen_title_pt = t_pt
        sl["rendered_title"] = rendered_title
        ph_specs.append(
            {
                "name": title_ph_info.get("name", "Title"),
                "type": title_ph_info["type"],
                "idx": title_ph_info["idx"],
                "paragraphs": [rendered_title],
                "font_pt": t_pt,
                "latin_sub": latin_title_sub,
                "ea_font": ea_font,
                "override_box_in": None,
            }
        )
        ph_usage.append(
            {
                "idx": title_ph_info["idx"],
                "role": "title",
                "type": title_ph_info["type"],
                "font_pt": t_pt,
                "template_default_pt": title_ph_info["default_font_pt"],
                "no_autofit_written": True,
                "shortened": rendered_title != title_text,
                "box_in": [title_ph_info["left_in"], title_ph_info["top_in"], t_w, t_h],
            }
        )

    # 2. Subtitle
    if role in ("title", "section") and subtitle_ph_info:
        sub_text = str(sl.get("subtitle") or (sl["bullets"][0] if sl.get("bullets") else "")).strip()
        if sub_text:
            sw = subtitle_ph_info["width_in"] or (slide_w - 1.5)
            sh = subtitle_ph_info["height_in"] or 1.2
            s_pt, _, _ = lib.fit_font_size(
                [sub_text], sw, sh, template_pt=subtitle_ph_info["default_font_pt"], min_pt=lib.FONT_MIN_PT["body"]
            )
            ph_specs.append(
                {
                    "name": subtitle_ph_info.get("name", "Subtitle"),
                    "type": subtitle_ph_info["type"],
                    "idx": subtitle_ph_info["idx"],
                    "paragraphs": [sub_text],
                    "font_pt": s_pt,
                    "latin_sub": latin_body_sub,
                    "ea_font": ea_font,
                    "override_box_in": None,
                }
            )
            ph_usage.append(
                {
                    "idx": subtitle_ph_info["idx"],
                    "role": "subtitle",
                    "type": subtitle_ph_info["type"],
                    "font_pt": s_pt,
                    "template_default_pt": subtitle_ph_info["default_font_pt"],
                    "no_autofit_written": True,
                    "box_in": [subtitle_ph_info["left_in"], subtitle_ph_info["top_in"], sw, sh],
                }
            )

    # 3. Body & Figure
    fig = sl.get("figure")
    has_fig = bool(fig and fig.get("id") in figures_map)
    bullets = list(sl.get("bullets") or [])
    if role == "title" and not subtitle_ph_info and sl.get("subtitle"):
        bullets = [sl["subtitle"]] + bullets

    if sl.get("plan_status") != "PLAN_PENDING" and role not in ("title", "section"):
        text_ph_info: Optional[Dict[str, Any]] = None
        fig_ph_info: Optional[Dict[str, Any]] = None
        if has_fig:
            if len(body_phs_info) >= 2:
                pic_cands = [p for p in body_phs_info if p["type"] == "PICTURE"]
                if pic_cands:
                    fig_ph_info = pic_cands[0]
                    text_ph_info = next((p for p in body_phs_info if p["idx"] != fig_ph_info["idx"]), None)
                else:
                    text_ph_info = body_phs_info[0]
                    fig_ph_info = body_phs_info[1]
            elif len(body_phs_info) == 1:
                text_ph_info = body_phs_info[0]
        elif body_phs_info:
            text_ph_info = next((p for p in body_phs_info if p["type"] != "PICTURE"), body_phs_info[0])

        if text_ph_info is not None and bullets:
            bw = text_ph_info["width_in"] or (slide_w - 1.2)
            bh = text_ph_info["height_in"] or (slide_h - 2.4)
            override_box = None
            if has_fig and fig_ph_info is None:
                bw = round(bw * 0.48, 3)
                override_box = (text_ph_info["left_in"], text_ph_info["top_in"], bw, bh)
                changes.append(f"Slide {sno}: template lacks two-content layout; narrowed body placeholder to place figure beside bullets.")
            body_tpl_cap = min(float(text_ph_info["default_font_pt"]), 18.0)
            if chosen_title_pt is not None:
                body_tpl_cap = min(body_tpl_cap, max(lib.FONT_MIN_PT["body"], chosen_title_pt - 8.0))
            b_pt, b_ov, b_hint = lib.fit_font_size(
                bullets, bw, bh, template_pt=body_tpl_cap, min_pt=lib.FONT_MIN_PT["body"], is_bullet=True
            )
            if b_ov and len(bullets) >= 3:
                sep = "；" if lib.contains_cjk("".join(bullets)) else "; "
                merged_bullets = bullets[:-2] + [f"{bullets[-2]}{sep}{bullets[-1]}"]
                m_pt, m_ov, m_hint = lib.fit_font_size(
                    merged_bullets, bw, bh, template_pt=body_tpl_cap, min_pt=lib.FONT_MIN_PT["body"], is_bullet=True
                )
                if not m_ov or m_pt > b_pt:
                    bullets = merged_bullets
                    b_pt, b_ov, b_hint = m_pt, m_ov, m_hint
                    changes.append(f"Slide {sno}: merged last two same-level bullets to fit body placeholder.")
            ph_specs.append(
                {
                    "name": text_ph_info.get("name", "Content"),
                    "type": text_ph_info["type"],
                    "idx": text_ph_info["idx"],
                    "paragraphs": bullets,
                    "font_pt": b_pt,
                    "latin_sub": latin_body_sub,
                    "ea_font": ea_font,
                    "override_box_in": override_box,
                }
            )
            ph_usage.append(
                {
                    "idx": text_ph_info["idx"],
                    "role": "body",
                    "type": text_ph_info["type"],
                    "font_pt": b_pt,
                    "template_default_pt": text_ph_info["default_font_pt"],
                    "no_autofit_written": True,
                    "box_in": [text_ph_info["left_in"], text_ph_info["top_in"], bw, bh],
                }
            )
            if b_ov:
                overflows.append({"slide_no": sno, "element": "body", "code": "OVERFLOW", "hint": b_hint})

        if has_fig:
            frec = figures_map[fig["id"]]
            img_path = work_dir / frec["crop_path"]
            if img_path.exists():
                cap_h = 0.42
                if fig_ph_info is not None:
                    box_l, box_t = fig_ph_info["left_in"], fig_ph_info["top_in"]
                    box_w, box_h = fig_ph_info["width_in"] or 4.2, fig_ph_info["height_in"] or 4.0
                    box = _compute_aspect_fit_box(img_path, box_l, box_t, box_w, max(1.0, box_h - cap_h))
                    box["placeholder_idx"] = fig_ph_info["idx"]
                elif text_ph_info is not None:
                    orig_w = text_ph_info["width_in"] or (slide_w - 1.2)
                    box_l, box_t = text_ph_info["left_in"] + orig_w * 0.51, text_ph_info["top_in"]
                    box_w, box_h = orig_w * 0.49, text_ph_info["height_in"] or 4.0
                    box = _compute_aspect_fit_box(img_path, box_l, box_t, box_w, max(1.0, box_h - cap_h))
                    box["placeholder_idx"] = None
                else:
                    box_l, box_t, box_w, box_h = slide_w * 0.5, 1.5, slide_w * 0.45, slide_h - 2.3
                    box = _compute_aspect_fit_box(img_path, box_l, box_t, box_w, max(1.0, box_h - cap_h))
                    box["placeholder_idx"] = None
                cap_label = _format_figure_caption_label(fig, frec)
                cap_top = min(box_t + box_h - cap_h, box["top_in"] + box["height_in"] + 0.05)
                box["caption_label"] = cap_label
                fig_placement = box
                picture_spec = {
                    "fig_id": frec["id"],
                    "img_path": str(img_path),
                    "box_in": (box["left_in"], box["top_in"], box["width_in"], box["height_in"]),
                    "caption_box": {
                        "box_in": (box_l, cap_top, box_w, cap_h),
                        "text": cap_label,
                        "font_pt": 10.5,
                        "latin_sub": latin_body_sub,
                        "ea_font": ea_font,
                    },
                }

    # 4. Footnote / slide number
    cite_str = _format_source_citation(sl, figures_map, spans_map)
    if cite_str and role != "title":
        if footer_ph_info is not None:
            ft_pt = max(lib.FONT_MIN_PT["footnote"], min(11.0, footer_ph_info["default_font_pt"]))
            ph_specs.append(
                {
                    "name": footer_ph_info.get("name", "Footer"),
                    "type": "FOOTER",
                    "idx": footer_ph_info["idx"],
                    "paragraphs": [cite_str],
                    "font_pt": ft_pt,
                    "latin_sub": latin_body_sub,
                    "ea_font": ea_font,
                    "override_box_in": None,
                }
            )
            ph_usage.append(
                {
                    "idx": footer_ph_info["idx"],
                    "role": "footnote",
                    "type": "FOOTER",
                    "font_pt": ft_pt,
                    "template_default_pt": footer_ph_info["default_font_pt"],
                    "no_autofit_written": True,
                    "box_in": [footer_ph_info["left_in"], footer_ph_info["top_in"], footer_ph_info["width_in"] or (slide_w - 1.5), footer_ph_info["height_in"] or 0.4],
                }
            )
        else:
            tb_box = (0.5, max(0.2, slide_h - 0.42), max(3.0, slide_w - 1.4), 0.34)
            footnote_box_spec = {
                "box_in": tb_box,
                "text": cite_str,
                "font_pt": lib.FONT_MIN_PT["footnote"],
                "latin_sub": latin_body_sub,
                "ea_font": ea_font,
            }
            added_footnote_box = True
            ph_usage.append(
                {
                    "idx": None,
                    "role": "footnote",
                    "type": "ADDED_FOOTNOTE_TEXTBOX",
                    "fallback_reason": "layout_lacks_footer_placeholder",
                    "font_pt": lib.FONT_MIN_PT["footnote"],
                    "template_default_pt": lib.FONT_MIN_PT["footnote"],
                    "no_autofit_written": True,
                    "box_in": list(tb_box),
                }
            )

    if sldnum_ph_info is not None and role != "title":
        ph_specs.append(
            {
                "name": sldnum_ph_info.get("name", "Slide Number"),
                "type": "SLIDE_NUMBER",
                "idx": sldnum_ph_info["idx"],
                "paragraphs": [str(sno)],
                "font_pt": lib.FONT_MIN_PT["footnote"],
                "latin_sub": latin_body_sub,
                "ea_font": ea_font,
                "override_box_in": None,
            }
        )

    notes_str = _format_speaker_notes(sl.get("notes"), spans_map)
    slide_spec = {
        "layout_part": layout_info.get("layout_part", ""),
        "placeholders": ph_specs,
        "footnote_box": footnote_box_spec,
        "picture": picture_spec,
        "notes_text": notes_str,
    }
    report = {
        "slide_index": sno,
        "role": role,
        "plan_status": sl["plan_status"],
        "layout_index": layout_info["layout_index"],
        "layout_name": layout_info["name"],
        "placeholders_used": ph_usage,
        "figure_placement": fig_placement,
        "added_footnote_textbox": added_footnote_box,
        "overflows": overflows,
        "final_bullets": bullets,
    }
    return slide_spec, report


def _build_expanded_evidence_map(
    case_id: str,
    paper_file: str,
    slides: List[Dict[str, Any]],
    spans_map: Dict[str, Dict[str, Any]],
    figures_map: Dict[str, Dict[str, Any]],
    tables_map: Dict[str, Dict[str, Any]],
) -> Dict[str, Any]:
    """Expand EVERY span_id (including numbers & backup_qa) to {span_id, source_page, quote}."""
    ev_slides: List[Dict[str, Any]] = []
    for sl in slides:
        ev_list = [lib.expand_span(sid, spans_map) for sid in (sl.get("evidence") or [])]

        fig_out = None
        if sl.get("figure") and sl["figure"].get("id") in figures_map:
            frec = figures_map[sl["figure"]["id"]]
            fig_out = {
                "id": frec["id"],
                "panel": sl["figure"].get("panel"),
                "source_page": frec["source_page"],
                "caption": frec["caption"],
                "crop_confidence": frec["confidence"],
                "crop_path": frec["crop_path"],
            }
            if frec.get("caption_span_id") and frec["caption_span_id"] in spans_map:
                fig_out["caption_span"] = lib.expand_span(frec["caption_span_id"], spans_map)

        nums_out: List[Dict[str, Any]] = []
        for nobj in sl.get("numbers") or []:
            item: Dict[str, Any] = {"value": str(nobj.get("value", ""))}
            if nobj.get("span_id"):
                item["source_type"] = "span"
                item["span"] = lib.expand_span(nobj["span_id"], spans_map)
            elif nobj.get("table"):
                item["source_type"] = "table"
                tid = str(nobj["table"])
                trec = tables_map.get(tid) or {}
                item["table_ref"] = {
                    "table": tid,
                    "row": nobj.get("row"),
                    "col": nobj.get("col"),
                    "source_page": trec.get("source_page"),
                }
            elif nobj.get("derivation"):
                item["source_type"] = "derivation"
                deriv = nobj["derivation"]
                exp_inputs = []
                for inp in deriv.get("inputs") or []:
                    einp: Dict[str, Any] = {"value": str(inp.get("value", ""))}
                    if inp.get("span_id"):
                        einp["span"] = lib.expand_span(inp["span_id"], spans_map)
                    elif inp.get("table"):
                        einp["table_ref"] = {
                            "table": inp["table"],
                            "row": inp.get("row"),
                            "col": inp.get("col"),
                            "source_page": (tables_map.get(inp["table"]) or {}).get("source_page"),
                        }
                    exp_inputs.append(einp)
                item["derivation"] = {"op": deriv.get("op"), "inputs": exp_inputs}
            nums_out.append(item)

        bqa_out: List[Dict[str, Any]] = []
        notes = sl.get("notes") if isinstance(sl.get("notes"), dict) else {}
        for qa in notes.get("backup_qa") or []:
            qentry: Dict[str, Any] = {"q": str(qa.get("q") or "")}
            if qa.get("span_id"):
                qentry["evidence"] = lib.expand_span(qa["span_id"], spans_map)
            bqa_out.append(qentry)

        ev_slides.append(
            {
                "slide_index": sl["slide_no"],
                "role": sl["role"],
                "plan_status": sl["plan_status"],
                "claim_title": sl["claim_title"],
                "evidence": ev_list,
                "figure": fig_out,
                "numbers": nums_out,
                "backup_qa": bqa_out,
            }
        )

    return {
        "case_id": case_id,
        "paper_file": paper_file,
        "total_slides": len(ev_slides),
        "slides": ev_slides,
    }


def _compute_before_after_diff(before_inv: Dict[str, Any], actual_after_inv: Dict[str, Any], planned_slides: List[Dict[str, Any]]) -> Dict[str, Any]:
    """Compute diff from REAL before inventory vs REAL post-save PPTX inventory."""
    before_by_idx = {s["slide_index"]: s for s in (before_inv.get("slides") or [])}
    after_by_idx = {s["slide_index"]: s for s in (actual_after_inv.get("slides") or [])}
    plan_by_idx = {s["slide_index"]: s for s in planned_slides}
    all_idxs = sorted(set(before_by_idx.keys()) | set(after_by_idx.keys()))
    diffs: List[Dict[str, Any]] = []
    for idx in all_idxs:
        b = before_by_idx.get(idx)
        a = after_by_idx.get(idx)
        pl = plan_by_idx.get(idx) or {}
        if b and not a:
            diffs.append({"slide_index": idx, "action": "removed", "before_title": b.get("title", "")})
        elif a and not b:
            diffs.append(
                {
                    "slide_index": idx,
                    "action": "added",
                    "after_title": a.get("title", ""),
                    "after_layout": a.get("layout_name", ""),
                    "after_elements_count": len(a.get("elements") or []),
                    "role": pl.get("role"),
                }
            )
        else:
            assert b is not None and a is not None
            diffs.append(
                {
                    "slide_index": idx,
                    "action": "modified_in_place",
                    "before_title": b.get("title", ""),
                    "after_title": a.get("title", ""),
                    "before_layout": b.get("layout_name", ""),
                    "after_layout": a.get("layout_name", ""),
                    "before_elements_count": len(b.get("elements") or []),
                    "after_elements_count": len(a.get("elements") or []),
                    "role": pl.get("role"),
                    "figure_id": (pl.get("figure") or {}).get("id"),
                }
            )
    return {
        "starting_deck_file": before_inv.get("starting_deck_file"),
        "before_slide_count": before_inv.get("slide_count", 0),
        "after_slide_count": actual_after_inv.get("slide_count", 0),
        "slides": diffs,
    }


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------


def main() -> None:
    defaults = lib.default_paths()
    parser = argparse.ArgumentParser(description="Validate plan and build editable PPTX from template/starting deck.")
    parser.add_argument("--work-dir", type=Path, default=defaults["work_dir"])
    parser.add_argument("--output-dir", type=Path, default=defaults["output_dir"])
    args = parser.parse_args()

    work_dir: Path = args.work_dir
    output_dir: Path = args.output_dir
    output_dir.mkdir(parents=True, exist_ok=True)

    meta = lib.read_json(work_dir / "prepare_meta.json")
    template_map = lib.read_json(work_dir / "template_map.json")
    env_info = lib.read_json(work_dir / "env.json", {})
    if not meta or not template_map:
        lib.emit_error("INPUT_UNREADABLE", "prepare.py artifacts missing; run prepare.py first.")

    # Ensure clock.json exists if build.py is invoked standalone
    if not (work_dir / "clock.json").exists():
        import time as _t
        lib.atomic_write_json(work_dir / "clock.json", {"start_epoch": _t.time()})
    spans_map = lib.load_spans(work_dir)
    tables_map = lib.read_json(work_dir / "tables.json", {})
    figures_list = lib.read_json(work_dir / "figures.json", [])
    figures_map = {f["id"]: f for f in figures_list}

    slides, changes = merge_and_validate_plans(
        work_dir=work_dir,
        meta=meta,
        spans_map=spans_map,
        figures_map=figures_map,
        tables_map=tables_map,
        template_map=template_map,
    )

    # Resolve fonts (only substitute missing Latin fonts; explicit CJK <a:ea> when CJK installed)
    font_info = env_info.get("fonts") or lib.discover_fonts()
    theme = template_map.get("theme") or {}
    major_lat = theme.get("major_latin")
    minor_lat = theme.get("minor_latin")
    latin_title_sub, title_subbed, title_metric_ok = lib.resolve_latin_font(major_lat, font_info)
    latin_body_sub, body_subbed, body_metric_ok = lib.resolve_latin_font(minor_lat, font_info)
    ea_font = font_info.get("cjk_font")

    font_substitutions: List[Dict[str, Any]] = []
    if title_subbed and latin_title_sub:
        changes.append(f"Font substitution (major/title): {major_lat} -> {latin_title_sub} (metric_compatible={title_metric_ok})")
        font_substitutions.append({"role": "title", "from": major_lat, "to": latin_title_sub, "metric_compatible": title_metric_ok})
    if body_subbed and latin_body_sub:
        changes.append(f"Font substitution (minor/body): {minor_lat} -> {latin_body_sub} (metric_compatible={body_metric_ok})")
        font_substitutions.append({"role": "body", "from": minor_lat, "to": latin_body_sub, "metric_compatible": body_metric_ok})
    if ea_font:
        changes.append(f"Explicit East Asian CJK font set on CJK runs: {ea_font}")

    # Open starting_deck (edit in-place) or template (cleanly drop sample slides)
    starting_deck_map = lib.read_json(work_dir / "starting_deck_map.json")
    starting_deck_path = Path(starting_deck_map["starting_deck_path"]) if starting_deck_map and starting_deck_map.get("starting_deck_path") else None
    template_path = Path(template_map["template_path"])

    layout_by_idx = {lo["layout_index"]: lo for lo in template_map["layouts"]}
    layout_by_name = {lo["name"].lower(): lo for lo in template_map["layouts"]}

    slide_reports: List[Dict[str, Any]] = []
    edit_mode = bool(starting_deck_path and starting_deck_path.exists())
    pptx_name = meta["contract"]["pptx_filename"]
    pptx_out = output_dir / pptx_name
    use_python_pptx = lib.has_python_pptx()

    if not use_python_pptx:
        changes.append("OOXML backend: pure Python stdlib fallback (zipfile + ElementTree; python-pptx unavailable).")
        source_zip = starting_deck_path if edit_mode else template_path
        assert source_zip is not None
        slides_specs: List[Dict[str, Any]] = []
        starting_by_idx = {s["slide_index"]: s for s in (starting_deck_map.get("slides") or [])} if edit_mode and starting_deck_map else {}
        for i, sl in enumerate(slides):
            has_fig = bool(sl.get("figure") and sl["figure"].get("id") in figures_map)
            lo_info = None
            if edit_mode and (i + 1) in starting_by_idx:
                prev_lname = (starting_by_idx[i + 1].get("layout_name") or "").lower()
                lo_info = layout_by_name.get(prev_lname)
            if lo_info is None:
                lo_info = select_layout_info(template_map, sl["role"], has_fig, sl.get("layout", "auto"))
            spec, rep = _build_slide_spec_stdlib(
                layout_info=lo_info,
                sl=sl,
                work_dir=work_dir,
                template_map=template_map,
                figures_map=figures_map,
                spans_map=spans_map,
                latin_title_sub=latin_title_sub,
                latin_body_sub=latin_body_sub,
                ea_font=ea_font,
                changes=changes,
            )
            sl["final_bullets"] = rep["final_bullets"]
            slides_specs.append(spec)
            slide_reports.append(rep)

        lib.build_pptx_stdlib(
            source_zip_path=source_zip,
            pptx_out=pptx_out,
            slides_spec=slides_specs,
            edit_mode=edit_mode,
            changes=changes,
        )
        if edit_mode and starting_deck_map:
            actual_after = lib.inspect_starting_deck(pptx_out)
            diff_obj = _compute_before_after_diff(starting_deck_map, actual_after, slides)
            lib.atomic_write_json(output_dir / "before_after_diff.json", diff_obj)
            changes.append(f"Edited starting deck in-place via stdlib OOXML ({source_zip.name}); real before/after diff written to before_after_diff.json.")
    elif edit_mode:
        assert starting_deck_path is not None
        prs = lib.open_pptx_or_potx(starting_deck_path)
        orig_count = len(prs.slides)
        target_count = len(slides)

        # Delete excess trailing slides if target < orig
        if orig_count > target_count:
            for idx in range(orig_count - 1, target_count - 1, -1):
                lib.delete_slide_clean(prs, idx)
            changes.append(f"Removed {orig_count - target_count} trailing slide(s) from starting deck.")

        for i, sl in enumerate(slides):
            has_fig = bool(sl.get("figure") and sl["figure"].get("id") in figures_map)
            if i < len(prs.slides):
                slide = prs.slides[i]
                # Remove old pictures if we are inserting a new figure
                if has_fig:
                    for shp in list(slide.shapes):
                        if not shp.is_placeholder and str(shp.shape_type).startswith("PICTURE"):
                            shp._element.getparent().remove(shp._element)
                cur_lname = (slide.slide_layout.name or "").lower()
                lo_info = layout_by_name.get(cur_lname) or select_layout_info(template_map, sl["role"], has_fig, sl.get("layout", "auto"))
            else:
                lo_info = select_layout_info(template_map, sl["role"], has_fig, sl.get("layout", "auto"))
                slide = prs.slides.add_slide(prs.slide_layouts[lo_info["layout_index"]])

            rep = _build_slide_content(
                slide=slide,
                layout_info=lo_info,
                sl=sl,
                work_dir=work_dir,
                template_map=template_map,
                figures_map=figures_map,
                spans_map=spans_map,
                latin_title_sub=latin_title_sub,
                latin_body_sub=latin_body_sub,
                ea_font=ea_font,
                changes=changes,
                tables_map=tables_map,
            )
            sl["final_bullets"] = rep["final_bullets"]
            slide_reports.append(rep)

        lib.atomic_save_pptx(prs, pptx_out)
        actual_after = lib.inspect_starting_deck(pptx_out)
        diff_obj = _compute_before_after_diff(starting_deck_map, actual_after, slides)
        lib.atomic_write_json(output_dir / "before_after_diff.json", diff_obj)
        changes.append(f"Edited starting deck in-place ({starting_deck_path.name}); real before/after diff written to before_after_diff.json.")
    else:
        prs = lib.open_pptx_or_potx(template_path)
        removed = lib.delete_all_slides_clean(prs)
        if removed:
            changes.append(f"Deleted {removed} template sample slide(s) cleanly (sldId + rels).")

        for sl in slides:
            has_fig = bool(sl.get("figure") and sl["figure"].get("id") in figures_map)
            lo_info = select_layout_info(template_map, sl["role"], has_fig, sl.get("layout", "auto"))
            slide = prs.slides.add_slide(prs.slide_layouts[lo_info["layout_index"]])
            rep = _build_slide_content(
                slide=slide,
                layout_info=lo_info,
                sl=sl,
                work_dir=work_dir,
                template_map=template_map,
                figures_map=figures_map,
                spans_map=spans_map,
                latin_title_sub=latin_title_sub,
                latin_body_sub=latin_body_sub,
                ea_font=ea_font,
                changes=changes,
                tables_map=tables_map,
            )
            sl["final_bullets"] = rep["final_bullets"]
            slide_reports.append(rep)
        lib.atomic_save_pptx(prs, pptx_out)

    # Clear any stale rendered PDF/PNG previews from previous builds so finish.py never checks stale renders
    stale_pdf = output_dir / meta["contract"]["pdf_filename"]
    if stale_pdf.exists():
        try:
            stale_pdf.unlink()
        except OSError:
            pass
    stale_prev = output_dir / "previews"
    if stale_prev.exists():
        shutil.rmtree(stale_prev, ignore_errors=True)

    build_id = uuid.uuid4().hex[:12]

    # Save layout_report.json
    all_overflows: List[Dict[str, Any]] = []
    for rep in slide_reports:
        for ov in rep["overflows"]:
            all_overflows.append(ov)

    layout_report = {
        "case_id": meta["case_id"],
        "build_id": build_id,
        "pptx_file": pptx_name,
        "template_file": template_map["template_file"],
        "edit_mode": edit_mode,
        "slide_size_in": [template_map["slide_width_in"], template_map["slide_height_in"]],
        "font_substitutions": font_substitutions,
        "cjk_font": ea_font,
        "overflow_count": len(all_overflows),
        "overflows": all_overflows,
        "slides": slide_reports,
    }
    lib.atomic_write_json(output_dir / "layout_report.json", layout_report)

    # Save expanded evidence_map.json
    evidence_map = _build_expanded_evidence_map(
        case_id=meta["case_id"],
        paper_file=meta["paper"]["file"],
        slides=slides,
        spans_map=spans_map,
        figures_map=figures_map,
        tables_map=tables_map,
    )
    lib.atomic_write_json(output_dir / "evidence_map.json", evidence_map)

    # Save deck_state.json for finish.py
    pending_nos = [sl["slide_no"] for sl in slides if sl["plan_status"] == "PLAN_PENDING"]
    deck_state = {
        "case_id": meta["case_id"],
        "build_id": build_id,
        "pptx_file": pptx_name,
        "edit_mode": edit_mode,
        "total_slides": len(slides),
        "pending_slides": pending_nos,
        "overflows": all_overflows,
        "changes": changes,
        "font_substitutions": font_substitutions,
        "slides": slides,
    }
    lib.atomic_write_json(work_dir / "deck_state.json", deck_state)

    next_action = "write_part2" if pending_nos else ("repair" if all_overflows else "finish")
    lib.emit_ok(
        {
            "step": "build",
            "build_id": build_id,
            "pptx": pptx_name,
            "total_slides": len(slides),
            "pending_slides": pending_nos,
            "overflows": len(all_overflows),
            "elapsed": lib.clock_elapsed(work_dir),
            "next": next_action,
        }
    )


if __name__ == "__main__":
    main()
