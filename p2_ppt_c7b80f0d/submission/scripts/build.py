#!/usr/bin/env python3
"""Command 2: build.py (v3.0)

Forgiving plan normalization + batch validation, top-conference academic
layouts with 100% theme-linked schemeClr styling (cover strip, wide-figure
top/bottom split, native editable tables, KPI metric cards, bold lead-in
bullets, takeaway banners), zero cy="0" collapse, dual-backend parity
(python-pptx + stdlib_ooxml), and stable-ID starting-deck editing & diff.
"""

from __future__ import annotations

import argparse
import json
import math
import re
import shutil
import sys
import uuid
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

sys.path.insert(0, str(Path(__file__).resolve().parent))
import pptx_lib as lib


# ---------------------------------------------------------------------------
# Forgiving Normalization & Batch Plan Validation
# ---------------------------------------------------------------------------


def _load_plan_list(path: Path, label: str, errors: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    if not path.exists():
        return []
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        errors.append(
            {
                "error_code": "PLAN_SCHEMA",
                "path": label,
                "hint": f"Invalid JSON in {label} (line {exc.lineno}, col {exc.colno}): {exc.msg}",
            }
        )
        return []
    if data is None:
        return []
    if isinstance(data, dict):
        slides = data.get("slides")
        if slides is None:
            errors.append({"error_code": "PLAN_SCHEMA", "path": label, "hint": f"{label} must contain a 'slides' list"})
            return []
    elif isinstance(data, list):
        slides = data
    else:
        errors.append({"error_code": "PLAN_SCHEMA", "path": label, "hint": f"{label} must be an object with 'slides' or a list"})
        return []

    if not isinstance(slides, list):
        errors.append({"error_code": "PLAN_SCHEMA", "path": f"{label}.slides", "hint": f"{label}.slides must be a list"})
        return []

    out: List[Dict[str, Any]] = []
    for idx, item in enumerate(slides):
        if not isinstance(item, dict):
            errors.append({"error_code": "PLAN_SCHEMA", "path": f"{label}.slides[{idx}]", "hint": "Slide entry must be an object"})
            continue
        item = dict(item)
        # Unambiguous normalization: "5" -> 5
        raw_no = item.get("slide_no")
        if isinstance(raw_no, str) and raw_no.strip().isdigit():
            raw_no = int(raw_no.strip())
            item["slide_no"] = raw_no
        if isinstance(raw_no, bool) or not isinstance(raw_no, int) or raw_no < 1:
            # Allow delete-only directives targeting source_slide_id/source_slide_index
            if str(item.get("action") or "").strip().lower() == "delete" and (item.get("source_slide_id") or item.get("source_slide_index")):
                out.append(item)
                continue
            errors.append(
                {
                    "error_code": "PLAN_SCHEMA",
                    "path": f"{label}.slides[{idx}].slide_no",
                    "hint": "slide_no must be a positive integer",
                }
            )
            continue
        out.append(item)
    return out


def _normalize_fig_or_table_id(raw_id: str, figures_map: Dict[str, Any], tables_map: Dict[str, Any]) -> Tuple[str, Optional[str]]:
    """Strip whitespace and canonicalize ' F1 ' / 'Fig. 3b' / 'Supplementary Figure 1' -> (id, panel)."""
    s = str(raw_id or "").strip()
    if s in figures_map or s in tables_map:
        return s, None
    is_supp = bool(re.match(r"^(?:Supplementary|Supp\.?|Appendix|附)", s, re.IGNORECASE))
    m_f = re.match(r"^(?:Supplementary\s+Figure|Supp\.?\s*Fig\.?|Appendix\s+Fig(?:ure)?\.?|Figure|Fig\.?|附图|图|F)\s*([A-Za-z]?\d+)([a-z])?$", s, re.IGNORECASE)
    if m_f:
        num = m_f.group(1)
        panel = m_f.group(2)
        if is_supp:
            for k in figures_map:
                if re.match(rf"^S\d+_F{re.escape(num)}$", k, re.IGNORECASE):
                    return k, panel
            # Never silently bind an explicit Supplementary Figure to primary F{num}!
            return s, panel
        cand = f"F{num}"
        if cand in figures_map:
            return cand, panel
        for k in figures_map:
            if k.lower() == cand.lower():
                return k, panel
    m_t = re.match(r"^(?:Supplementary\s+Table|Supp\.?\s*Tab\.?|Appendix\s+Tab(?:le)?\.?|Table|Tab\.?|附表|表|T)\s*([A-Za-z]?\d+)([a-z])?$", s, re.IGNORECASE)
    if m_t:
        num = m_t.group(1)
        if is_supp:
            for k in tables_map:
                if re.match(rf"^S\d+_T{re.escape(num)}$", k, re.IGNORECASE):
                    return k, None
            for k in figures_map:
                if re.match(rf"^S\d+_T{re.escape(num)}$", k, re.IGNORECASE):
                    return k, None
            return s, None
        cand = f"T{num}"
        if cand in tables_map or cand in figures_map:
            return cand, None
        for k in tables_map:
            if k.lower() == cand.lower():
                return k, None
    return s, None


def merge_and_validate_plans(
    work_dir: Path,
    meta: Dict[str, Any],
    spans_map: Dict[str, Dict[str, Any]],
    figures_map: Dict[str, Dict[str, Any]],
    tables_map: Dict[str, Dict[str, Any]],
    template_map: Dict[str, Any],
    starting_deck_map: Optional[Dict[str, Any]] = None,
) -> Tuple[List[Dict[str, Any]], List[str]]:
    plan_dir = work_dir / "plan"
    story_path = plan_dir / "storyline.json"
    part1_path = plan_dir / "part1.json"
    part2_path = plan_dir / "part2.json"
    single_path = plan_dir / "deck_plan.json"

    errors: List[Dict[str, Any]] = []
    changes: List[str] = []

    if story_path.exists():
        story_slides = _load_plan_list(story_path, "storyline", errors)
        part1_slides = _load_plan_list(part1_path, "part1", errors) if part1_path.exists() else []
        part2_slides = _load_plan_list(part2_path, "part2", errors) if part2_path.exists() else []
    elif single_path.exists():
        story_slides = _load_plan_list(single_path, "deck_plan", errors)
        part1_slides = list(story_slides)
        part2_slides = []
        changes.append("Loaded single-file plan from plan/deck_plan.json.")
    else:
        lib.emit_error("PLAN_SCHEMA", "Missing /app/work/plan/storyline.json (or plan/deck_plan.json)", path="plan/storyline.json")

    if errors:
        lib.emit_error(errors[0]["error_code"], errors[0]["hint"], path=errors[0].get("path"), extra={"errors": errors})

    if not story_slides:
        lib.emit_error("PLAN_SCHEMA", "storyline.json contains zero slides", path="storyline.slides")

    # Separate explicit delete directives from active slides
    delete_directives: List[Dict[str, Any]] = []
    merged_by_no: Dict[int, Dict[str, Any]] = {}
    detailed_nos: Set[int] = set()

    for idx, s in enumerate(story_slides):
        action = str(s.get("action") or "").strip().lower()
        if action == "delete":
            delete_directives.append(s)
            continue
        sno = int(s["slide_no"])
        if sno in merged_by_no:
            errors.append({"error_code": "PLAN_SCHEMA", "path": f"storyline.slides[{idx}].slide_no", "hint": f"Duplicate slide_no={sno} in storyline.json"})
            continue
        role = str(s.get("role") or "method").strip().lower()
        if role not in lib.ALLOWED_ROLES:
            errors.append({"error_code": "PLAN_SCHEMA", "path": f"storyline.slides[{idx}].role", "hint": f"Invalid role '{role}' (allowed: {sorted(lib.ALLOWED_ROLES)})"})
        title = str(s.get("claim_title") or s.get("title") or "").strip()
        if not title and action != "keep":
            errors.append({"error_code": "PLAN_SCHEMA", "path": f"storyline.slides[{idx}].claim_title", "hint": "Missing claim_title"})
        entry = dict(s)
        entry["role"] = role
        entry["claim_title"] = title
        merged_by_no[sno] = entry

    expected_nos = list(range(1, len(merged_by_no) + 1))
    actual_nos = sorted(merged_by_no.keys())
    if actual_nos != expected_nos:
        errors.append(
            {
                "error_code": "PLAN_SCHEMA",
                "path": "storyline.slides",
                "hint": f"storyline.json slide_no must be contiguous 1..{len(merged_by_no)} (got {actual_nos})",
            }
        )

    for label, plist in (("part1", part1_slides), ("part2", part2_slides)):
        for idx, s in enumerate(plist):
            action = str(s.get("action") or "").strip().lower()
            if action == "delete":
                delete_directives.append(s)
                continue
            sno = int(s["slide_no"])
            if sno not in merged_by_no:
                errors.append(
                    {
                        "error_code": "PLAN_SCHEMA",
                        "path": f"{label}.slides[{idx}].slide_no",
                        "hint": f"{label}.slides[{idx}].slide_no={sno} not in storyline.json (1..{len(merged_by_no)})",
                    }
                )
                continue
            base = dict(merged_by_no[sno])
            base.update(s)
            role = str(base.get("role") or "method").strip().lower()
            if role not in lib.ALLOWED_ROLES:
                errors.append({"error_code": "PLAN_SCHEMA", "path": f"{label}.slides[{idx}].role", "hint": f"Invalid role '{role}'"})
            base["role"] = role
            base["claim_title"] = str(base.get("claim_title") or base.get("title") or "").strip()
            if not base["claim_title"] and str(base.get("action") or "").strip().lower() != "keep":
                errors.append({"error_code": "PLAN_SCHEMA", "path": f"{label}.slides[{idx}].claim_title", "hint": "Missing claim_title"})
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
    if exact is not None and n_slides != max(1, int(exact)):
        errors.append({"error_code": "PLAN_SLIDE_COUNT", "path": "storyline.slides", "hint": f"Slide count {n_slides} violates exact_slides={max(1, int(exact))}"})
    if min_s is not None and n_slides < max(1, int(min_s)):
        errors.append({"error_code": "PLAN_SLIDE_COUNT", "path": "storyline.slides", "hint": f"Slide count {n_slides} is below min_slides={max(1, int(min_s))}"})
    if max_s is not None and n_slides > max(1, int(max_s)):
        errors.append({"error_code": "PLAN_SLIDE_COUNT", "path": "storyline.slides", "hint": f"Slide count {n_slides} exceeds max_slides={max(1, int(max_s))}"})

    layout_names = {lo["name"].lower(): lo["layout_index"] for lo in template_map.get("layouts") or []}
    layout_indices = {lo["layout_index"] for lo in template_map.get("layouts") or []}

    # Normalize & validate every slide, collecting ALL errors before returning!
    for i, sl in enumerate(ordered):
        sno = sl["slide_no"]
        role = sl["role"]
        action = str(sl.get("action") or "").strip().lower()
        if action:
            sl["action"] = action

        # Normalize covers[]
        raw_cov = sl.get("covers")
        if isinstance(raw_cov, str):
            sl["covers"] = [c.strip().lower() for c in re.split(r"[,;/+]+", raw_cov) if c.strip()]
        elif isinstance(raw_cov, list):
            sl["covers"] = [str(c).strip().lower() for c in raw_cov if str(c).strip()]
        else:
            sl["covers"] = [role]

        is_detailed = (
            sno in detailed_nos
            or action == "keep"
            or bool(sl.get("bullets") or sl.get("evidence") or sl.get("notes") or sl.get("table") or sl.get("metrics") or sl.get("figure"))
        )
        if action == "keep":
            sl["plan_status"] = "KEEP_UNCHANGED"
        elif role in ("title", "references") and not is_detailed:
            sl["plan_status"] = "AUTO_GENERATED"
        elif is_detailed or role == "section":
            sl["plan_status"] = "READY"
        else:
            sl["plan_status"] = "PLAN_PENDING"

        # Layout validation
        lo_req = sl.get("layout", "auto")
        if isinstance(lo_req, str) and lo_req.strip().isdigit():
            lo_req = int(lo_req.strip())
            sl["layout"] = lo_req
        if lo_req not in (None, "", "auto"):
            if isinstance(lo_req, int):
                if lo_req not in layout_indices:
                    errors.append({"error_code": "LAYOUT_MISSING", "path": f"slides[{i}].layout", "hint": f"Layout index {lo_req} not found in template"})
            else:
                if str(lo_req).strip().lower() not in layout_names:
                    errors.append({"error_code": "LAYOUT_MISSING", "path": f"slides[{i}].layout", "hint": f"Layout '{lo_req}' not found in template"})

        # Bullets normalization (allow single string -> [str], flatten <=4)
        bullets = sl.get("bullets")
        if isinstance(bullets, str):
            bullets = [ln.strip("•-* \t") for ln in bullets.splitlines() if ln.strip()]
        if bullets is not None:
            if not isinstance(bullets, list):
                errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].bullets", "hint": "bullets must be a list of strings"})
                sl["bullets"] = []
            else:
                clean_bullets: List[str] = []
                for bi, b in enumerate(bullets):
                    if not isinstance(b, str):
                        errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].bullets[{bi}]", "hint": "bullets must be flat strings"})
                        continue
                    bt = b.strip()
                    if bt:
                        clean_bullets.append(bt)
                if len(clean_bullets) > 4:
                    sep = "；" if lib.contains_cjk("".join(clean_bullets)) else "; "
                    clean_bullets = clean_bullets[:3] + [sep.join(clean_bullets[3:])]
                    changes.append(f"Slide {sno}: merged >4 bullets into 4 top-level bullets.")
                sl["bullets"] = clean_bullets
        else:
            sl["bullets"] = []

        # Evidence normalization (single string -> list, strip whitespace on every span_id)
        raw_ev = sl.get("evidence")
        if isinstance(raw_ev, str):
            raw_ev = [raw_ev]
        if raw_ev is None:
            raw_ev = []
        if not isinstance(raw_ev, list):
            errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].evidence", "hint": "evidence must be a list of span_id strings"})
            sl["evidence"] = []
        else:
            norm_ev: List[str] = []
            for ei, sid in enumerate(raw_ev):
                if not isinstance(sid, str) or not sid.strip():
                    errors.append({"error_code": "SPAN_NOT_FOUND", "path": f"slides[{i}].evidence[{ei}]", "hint": f"Invalid span_id '{sid}'"})
                    continue
                csid = sid.strip()
                if csid not in spans_map:
                    errors.append({"error_code": "SPAN_NOT_FOUND", "path": f"slides[{i}].evidence[{ei}]", "hint": f"span_id '{csid}' not found in spans.jsonl"})
                else:
                    norm_ev.append(csid)
            sl["evidence"] = norm_ev

        # Top-level table normalization ({"id":"T1"} or "T1" or inline {headers, rows})
        raw_tbl = sl.get("table") or sl.get("native_table")
        if isinstance(raw_tbl, str) and raw_tbl.strip():
            raw_tbl = {"id": raw_tbl.strip()}
        if raw_tbl is not None:
            if not isinstance(raw_tbl, dict):
                errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].table", "hint": "table must be an object with 'id' or 'headers'+'rows'"})
            else:
                tbl_obj = dict(raw_tbl)
                if tbl_obj.get("id"):
                    tid, _ = _normalize_fig_or_table_id(str(tbl_obj["id"]), figures_map, tables_map)
                    tbl_obj["id"] = tid
                    if tid in tables_map:
                        trec = tables_map[tid]
                        if not tbl_obj.get("headers") and trec.get("headers"):
                            tbl_obj["headers"] = list(trec["headers"])
                        if not tbl_obj.get("rows") and trec.get("rows"):
                            tbl_obj["rows"] = [list(r) for r in trec["rows"]]
                        if not tbl_obj.get("caption") and trec.get("caption"):
                            tbl_obj["caption"] = trec["caption"]
                        if not tbl_obj.get("footnote") and trec.get("footnote"):
                            tbl_obj["footnote"] = trec["footnote"]
                        tbl_obj["source_page"] = trec.get("source_page")
                    elif not (tbl_obj.get("headers") and tbl_obj.get("rows")):
                        errors.append(
                            {
                                "error_code": "FIG_NOT_FOUND",
                                "path": f"slides[{i}].table.id",
                                "hint": f"Table '{raw_tbl.get('id')}' not found in tables.json (available: {sorted(tables_map.keys())})",
                            }
                        )
                if tbl_obj.get("headers") is not None or tbl_obj.get("rows") is not None:
                    hdrs = tbl_obj.get("headers")
                    rows = tbl_obj.get("rows")
                    if not isinstance(hdrs, list) or not hdrs:
                        errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].table.headers", "hint": "table.headers must be a non-empty list of strings"})
                    elif not isinstance(rows, list) or not rows or not all(isinstance(r, list) for r in rows):
                        errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].table.rows", "hint": "table.rows must be a non-empty list of row lists"})
                    else:
                        tbl_obj["headers"] = [str(h) for h in hdrs]
                        tbl_obj["rows"] = [[str(c) for c in r] for r in rows]
                        sl["table"] = tbl_obj
                elif not tbl_obj.get("id"):
                    errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].table", "hint": "table requires 'id' or non-empty 'headers' and 'rows'"})

        # Figure normalization (strip whitespace, write canonical ID back to fig["id"]!)
        fig = sl.get("figure")
        if fig is not None:
            if isinstance(fig, str):
                fig = {"id": fig}
                sl["figure"] = fig
            if not isinstance(fig, dict) or not str(fig.get("id") or "").strip():
                errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].figure", "hint": "figure must be an object with non-empty 'id'"})
            else:
                raw_fid = str(fig["id"]).strip()
                fid, inferred_panel = _normalize_fig_or_table_id(raw_fid, figures_map, tables_map)
                fig["id"] = fid  # ALWAYS write stripped canonical ID back!
                if inferred_panel and not fig.get("panel"):
                    fig["panel"] = inferred_panel
                if fid not in figures_map:
                    errors.append(
                        {
                            "error_code": "FIG_NOT_FOUND",
                            "path": f"slides[{i}].figure.id",
                            "hint": f"Figure/Table '{raw_fid}' not found in extracted figures (available: {sorted(figures_map.keys())})",
                        }
                    )
                else:
                    # If figure points to a Table with clean extracted headers+rows and render!='image', auto-promote to native table!
                    if figures_map[fid].get("kind") == "table" and fig.get("render") != "image" and not sl.get("table"):
                        trec = tables_map.get(fid)
                        if trec and trec.get("headers") and trec.get("rows"):
                            sl["table"] = {
                                "id": fid,
                                "headers": list(trec["headers"]),
                                "rows": [list(r) for r in trec["rows"]],
                                "caption": trec.get("caption", ""),
                                "footnote": trec.get("footnote", ""),
                                "source_page": trec.get("source_page"),
                            }
                            changes.append(f"Slide {sno}: rendered table '{fid}' as crisp native editable <a:tbl> instead of raster crop.")
                    else:
                        crop_p = work_dir / str(figures_map[fid].get("crop_path") or "")
                        if not crop_p.exists() or not crop_p.is_file():
                            errors.append({"error_code": "FIG_NOT_FOUND", "path": f"slides[{i}].figure.id", "hint": f"Cropped image for '{fid}' missing on disk"})

        # Numbers & Metrics & Structured Claims normalization
        nums = sl.get("numbers")
        if nums is None:
            nums = []
        if not isinstance(nums, list):
            errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].numbers", "hint": "numbers must be a list"})
            nums = []
        sl["numbers"] = nums

        metrics = sl.get("metrics") or []
        if not isinstance(metrics, list):
            errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].metrics", "hint": "metrics must be a list of KPI objects"})
            metrics = []
        else:
            clean_metrics: List[Dict[str, Any]] = []
            for mi, mobj in enumerate(metrics):
                if not isinstance(mobj, dict) or not str(mobj.get("value") or "").strip():
                    errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].metrics[{mi}]", "hint": "Each metric requires 'value' and 'label'"})
                    continue
                mcopy = dict(mobj)
                if mcopy.get("span_id") is not None:
                    if isinstance(mcopy.get("span_id"), str):
                        mcopy["span_id"] = mcopy["span_id"].strip()
                    else:
                        errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].metrics[{mi}].span_id", "hint": "metric.span_id must be a string"})
                        mcopy["span_id"] = None
                if mcopy.get("table") is not None:
                    if isinstance(mcopy.get("table"), str):
                        mcopy["table"], _ = _normalize_fig_or_table_id(mcopy["table"], figures_map, tables_map)
                    else:
                        errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].metrics[{mi}].table", "hint": "metric.table must be a string"})
                        mcopy["table"] = None
                clean_metrics.append(mcopy)
                # Register KPI metric source into numbers[] if it carries provenance so finish.py verifies it strictly
                if any(mcopy.get(k) is not None for k in ("span_id", "table", "derivation")):
                    nums.append(
                        {
                            "value": str(mcopy["value"]).strip(),
                            "span_id": mcopy.get("span_id"),
                            "table": mcopy.get("table"),
                            "row": mcopy.get("row"),
                            "col": mcopy.get("col"),
                            "derivation": mcopy.get("derivation"),
                            "attribution": mcopy.get("attribution"),
                            "value_kind": mcopy.get("value_kind"),
                            "method": mcopy.get("method"),
                            "condition": mcopy.get("condition"),
                            "_from_metric": True,
                        }
                    )
            sl["metrics"] = clean_metrics[:3]

        claims = sl.get("claims") or []
        if not isinstance(claims, list):
            errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].claims", "hint": "claims must be a list"})
            claims = []
        else:
            valid_claims: List[Dict[str, Any]] = []
            for ci, cobj in enumerate(claims):
                if not isinstance(cobj, dict):
                    errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].claims[{ci}]", "hint": "Each claim must be an object"})
                    continue
                claim_bad = False
                for sk in ("source_ref", "span_id", "table", "attribution", "value_kind", "method", "metric", "condition", "comparator"):
                    sv = cobj.get(sk)
                    if sv is not None and not isinstance(sv, str):
                        errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].claims[{ci}].{sk}", "hint": f"claim.{sk} must be a string"})
                        claim_bad = True
                if cobj.get("value") is not None and isinstance(cobj.get("value"), (list, dict, bool)):
                    errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].claims[{ci}].value", "hint": "claim.value must be a string or number"})
                    claim_bad = True
                if claim_bad:
                    continue
                if isinstance(cobj.get("source_ref"), str):
                    cobj["source_ref"] = cobj["source_ref"].strip()
                valid_claims.append(cobj)
            claims = valid_claims
        sl["claims"] = claims

        # Validate every entry in numbers[]
        for ni, nobj in enumerate(nums):
            if not isinstance(nobj, dict) or "value" not in nobj:
                errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].numbers[{ni}]", "hint": "Each numbers entry must be an object with 'value'"})
                continue
            if nobj.get("span_id") is not None:
                if not isinstance(nobj["span_id"], str):
                    errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].numbers[{ni}].span_id", "hint": "numbers.span_id must be a string"})
                else:
                    nobj["span_id"] = nobj["span_id"].strip()
                    if nobj["span_id"] not in spans_map:
                        errors.append({"error_code": "SPAN_NOT_FOUND", "path": f"slides[{i}].numbers[{ni}].span_id", "hint": f"span_id '{nobj['span_id']}' not found"})
            if nobj.get("table") is not None:
                if not isinstance(nobj["table"], str):
                    errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].numbers[{ni}].table", "hint": "numbers.table must be a string"})
                else:
                    nobj["table"], _ = _normalize_fig_or_table_id(nobj["table"], figures_map, tables_map)
            src_kinds = sum(1 for k in ("span_id", "table", "derivation") if nobj.get(k) is not None)
            if src_kinds < 1:
                errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].numbers[{ni}]", "hint": "Each numbers entry must specify span_id, table, or derivation"})
            if nobj.get("derivation") is not None:
                deriv = nobj["derivation"]
                if not isinstance(deriv, dict):
                    errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].numbers[{ni}].derivation", "hint": "derivation must be an object"})
                else:
                    d_inputs = deriv.get("inputs")
                    if not isinstance(d_inputs, list) or len(d_inputs) < 2:
                        errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].numbers[{ni}].derivation.inputs", "hint": "derivation.inputs must have >=2 objects"})
                    else:
                        for di, dinp in enumerate(d_inputs):
                            if not isinstance(dinp, dict):
                                errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].numbers[{ni}].derivation.inputs[{di}]", "hint": "derivation input must be an object"})
                                continue
                            if dinp.get("span_id") is not None:
                                if not isinstance(dinp["span_id"], str):
                                    errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].numbers[{ni}].derivation.inputs[{di}].span_id", "hint": "derivation input span_id must be a string"})
                                else:
                                    dinp["span_id"] = dinp["span_id"].strip()
                                    if dinp["span_id"] not in spans_map:
                                        errors.append({"error_code": "SPAN_NOT_FOUND", "path": f"slides[{i}].numbers[{ni}].derivation.inputs[{di}].span_id", "hint": f"span_id '{dinp['span_id']}' not found"})
                            if dinp.get("table") is not None:
                                if not isinstance(dinp["table"], str):
                                    errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].numbers[{ni}].derivation.inputs[{di}].table", "hint": "derivation input table must be a string"})
                                else:
                                    dinp["table"], _ = _normalize_fig_or_table_id(dinp["table"], figures_map, tables_map)

        # Notes normalization (tolerate plain string -> structured dict)
        notes = sl.get("notes")
        if isinstance(notes, str):
            notes = {"transition": "", "emphasis": notes.strip(), "conditions_and_limits": "", "backup_qa": []}
            sl["notes"] = notes
        if notes is not None:
            if not isinstance(notes, dict):
                errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].notes", "hint": "notes must be an object"})
            else:
                bqa = notes.get("backup_qa") or []
                if not isinstance(bqa, list):
                    errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].notes.backup_qa", "hint": "backup_qa must be a list"})
                else:
                    for qi, qitem in enumerate(bqa):
                        if not isinstance(qitem, dict):
                            errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].notes.backup_qa[{qi}]", "hint": "backup_qa item must be an object"})
                            continue
                        if not str(qitem.get("q") or "").strip():
                            errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].notes.backup_qa[{qi}].q", "hint": "backup_qa item missing 'q'"})
                        qsid = qitem.get("span_id")
                        if isinstance(qsid, str):
                            qsid = qsid.strip()
                            qitem["span_id"] = qsid
                        if qsid is not None and (not isinstance(qsid, str) or qsid not in spans_map):
                            errors.append({"error_code": "SPAN_NOT_FOUND", "path": f"slides[{i}].notes.backup_qa[{qi}].span_id", "hint": f"backup_qa span_id '{qsid}' not found"})

    # Validate targeted-edit IDs, duplicate targets, and explicit delete directives BEFORE mutating!
    explicit_del_ids: Set[str] = set()
    if starting_deck_map and (meta.get("task_mode") == "edit_starting_deck" or delete_directives):
        orig_slides = starting_deck_map.get("slides") or []
        orig_by_id = {str(s["slide_id"]): s for s in orig_slides if s.get("slide_id")}
        orig_by_idx = {int(s["slide_index"]): s for s in orig_slides}
        targeted_ids: Dict[str, int] = {}

        def _parse_src_idx(raw_val: Any, path_s: str) -> Optional[int]:
            if raw_val is None or raw_val == "":
                return None
            if isinstance(raw_val, bool):
                errors.append({"error_code": "PLAN_SCHEMA", "path": path_s, "hint": "source_slide_index must be a positive integer"})
                return None
            if isinstance(raw_val, int):
                return raw_val
            if isinstance(raw_val, str) and raw_val.strip().isdigit():
                return int(raw_val.strip())
            errors.append({"error_code": "PLAN_SCHEMA", "path": path_s, "hint": f"source_slide_index '{raw_val}' must be a positive integer"})
            return None

        for di, ddir in enumerate(delete_directives):
            d_id = str(ddir.get("source_slide_id") or "").strip()
            d_idx = _parse_src_idx(ddir.get("source_slide_index"), f"delete_directives[{di}].source_slide_index")
            if not d_id and d_idx is not None:
                if d_idx in orig_by_idx:
                    d_id = str(orig_by_idx[d_idx]["slide_id"])
                else:
                    errors.append({"error_code": "PLAN_SCHEMA", "path": f"delete_directives[{di}].source_slide_index", "hint": f"source_slide_index={d_idx} not found in starting deck"})
                    continue
            if not d_id or d_id not in orig_by_id:
                errors.append({"error_code": "PLAN_SCHEMA", "path": f"delete_directives[{di}].source_slide_id", "hint": f"delete target source_slide_id '{d_id}' not found in starting deck"})
            else:
                explicit_del_ids.add(d_id)
                changes.append(f"Validated explicit delete directive for starting-deck slide_id={d_id}.")

        for i, sl in enumerate(ordered):
            act = str(sl.get("action") or "").strip().lower()
            s_id = str(sl.get("source_slide_id") or "").strip()
            s_idx = _parse_src_idx(sl.get("source_slide_index"), f"slides[{i}].source_slide_index")
            if s_idx is not None:
                sl["source_slide_index"] = s_idx
                if not s_id:
                    if s_idx in orig_by_idx:
                        s_id = str(orig_by_idx[s_idx]["slide_id"])
                        sl["source_slide_id"] = s_id
                    else:
                        errors.append({"error_code": "PLAN_SCHEMA", "path": f"slides[{i}].source_slide_index", "hint": f"source_slide_index={s_idx} not found in starting deck"})
                        continue
            if act in ("keep", "modify") or (s_id and act != "add"):
                if not s_id or s_id not in orig_by_id:
                    errors.append(
                        {
                            "error_code": "PLAN_SCHEMA",
                            "path": f"slides[{i}].source_slide_id",
                            "hint": f"action='{act or 'modify'}' references unknown source_slide_id '{s_id}' (available: {sorted(orig_by_id.keys())})",
                        }
                    )
                    continue
                if s_id in explicit_del_ids:
                    errors.append(
                        {
                            "error_code": "PLAN_SCHEMA",
                            "path": f"slides[{i}].source_slide_id",
                            "hint": f"Conflicting actions: source_slide_id '{s_id}' is both deleted and '{act or 'modify'}'",
                        }
                    )
                    continue
                if s_id in targeted_ids:
                    errors.append(
                        {
                            "error_code": "PLAN_SCHEMA",
                            "path": f"slides[{i}].source_slide_id",
                            "hint": f"Duplicate targeting of source_slide_id '{s_id}' (already targeted by slide_no={targeted_ids[s_id]})",
                        }
                    )
                    continue
                targeted_ids[s_id] = sl["slide_no"]

    if errors:
        lib.emit_error(
            errors[0]["error_code"],
            f"Found {len(errors)} plan validation error(s); first: {errors[0]['hint']}",
            path=errors[0].get("path"),
            extra={"error_count": len(errors), "errors": errors},
        )

    # Auto-populate title and references slides (with REAL author/affiliation/year byline — NEVER audience as subtitle!)
    paper = meta.get("paper") or {}
    all_cited_spans: List[str] = []
    for sl in ordered:
        for sid in sl.get("evidence") or []:
            if sid not in all_cited_spans:
                all_cited_spans.append(sid)

    for sl in ordered:
        if sl["role"] == "title":
            if not sl.get("claim_title") or sl["claim_title"].lower() in ("title", "cover"):
                sl["claim_title"] = paper.get("title") or meta.get("case_id") or "Research Presentation"
            # Always populate real author/affiliation/year byline as subtitle unless author explicitly set a real subtitle
            if not sl.get("subtitle"):
                if paper.get("byline"):
                    sl["subtitle"] = paper["byline"]
                elif paper.get("authors"):
                    sl["subtitle"] = paper["authors"]
                else:
                    sl["subtitle"] = f"Source: {paper.get('file', '')}"
            # Put audience + duration into subtle eyebrow (NEVER overwriting author subtitle!)
            if not sl.get("eyebrow"):
                aud = (meta.get("constraints") or {}).get("audience") or ""
                dur_min = (meta.get("constraints") or {}).get("duration_min")
                dur_sec = (meta.get("constraints") or {}).get("duration_sec")
                if dur_sec and float(dur_sec) < 180:
                    dur_lbl = f"{int(round(float(dur_sec)))}s Talk"
                elif dur_min:
                    dur_lbl = f"{int(round(float(dur_min)))}-Minute Talk"
                else:
                    dur_lbl = ""
                ew_parts = [p for p in (aud, dur_lbl) if p]
                sl["eyebrow"] = "  ·  ".join(ew_parts)
            if not sl.get("evidence") and spans_map:
                sl["evidence"] = [next(iter(spans_map.keys()))]
            if sl["plan_status"] == "AUTO_GENERATED" and not sl.get("notes"):
                sl["notes"] = {
                    "transition": "Welcome everyone. Today I will present our paper, framing the core bottleneck, our method, key empirical findings, and practical boundaries.",
                    "emphasis": f"Anchor the talk on the source manuscript ({paper.get('file', '')}) and preview the main takeaway before diving into details.",
                    "conditions_and_limits": "All quantitative claims and figures in this talk trace directly to the manuscript and supplementary materials.",
                    "backup_qa": [],
                }
        elif sl["role"] == "references" and sl["plan_status"] == "AUTO_GENERATED":
            ref_lines: List[str] = [
                f"Primary Source: {paper.get('title') or paper.get('file', '')} ({paper.get('total_pages', '?')} pp.)"
            ]
            if paper.get("byline"):
                ref_lines.append(f"Authors & Venue: {paper['byline']}")
            pages_cited = sorted({spans_map[s]["source_page"] for s in all_cited_spans if s in spans_map and spans_map[s].get("source_page", 0) > 0})
            if pages_cited:
                ref_lines.append("Cited Paper Pages: " + ", ".join(f"p.{p}" for p in pages_cited[:12]))
            figs_used = []
            for s2 in ordered:
                if s2.get("figure") and s2["figure"]["id"] not in figs_used:
                    figs_used.append(s2["figure"]["id"])
                if s2.get("table") and s2["table"].get("id") and s2["table"]["id"] not in figs_used:
                    figs_used.append(s2["table"]["id"])
            if figs_used:
                ref_lines.append("Figures & Tables Referenced: " + ", ".join(figs_used))
            sl["bullets"] = ref_lines[:4]
            sl["evidence"] = all_cited_spans[:4]
            if not sl.get("notes"):
                sl["notes"] = {
                    "transition": "To close, here is the full provenance summary for every claim, table, and figure in this presentation.",
                    "emphasis": "Every visible number and visual artifact maps back to exact source spans in evidence_map.json.",
                    "conditions_and_limits": "Complete bibliography and supplementary derivations are available in the original paper.",
                    "backup_qa": [],
                }

    for sl in ordered:
        if explicit_del_ids:
            sl["_explicit_delete_ids"] = sorted(explicit_del_ids)
    return ordered, changes


# ---------------------------------------------------------------------------
# Layout Selection & Visual Design Helpers
# ---------------------------------------------------------------------------


def select_layout_info(
    template_map: Dict[str, Any],
    role: str,
    want_two_col: bool,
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

    if want_two_col:
        best = None
        for lo in layouts:
            if not _has_title(lo):
                continue
            bphs = _body_phs(lo)
            if len(bphs) >= 2:
                nl = lo["name"].lower()
                if any(p["type"] == "PICTURE" for p in bphs) or "two" in nl or "comparison" in nl or "picture" in nl:
                    return lo
                if best is None:
                    best = lo
        if best is not None:
            return best

    for lo in layouts:
        if _has_title(lo) and len(_body_phs(lo)) >= 1:
            if len(_body_phs(lo)) == 1 or "title and content" in lo["name"].lower():
                return lo
    for lo in layouts:
        if _has_title(lo) and len(_body_phs(lo)) >= 1:
            return lo
    return layouts[0]


def _get_placeholder_by_idx(slide: Any, idx: int, ph_type: Optional[str] = None) -> Optional[Any]:
    for ph in slide.placeholders:
        if int(ph.placeholder_format.idx) == int(idx):
            return ph
    if ph_type:
        for ph in slide.placeholders:
            pt = str(ph.placeholder_format.type).split("(")[0].strip()
            if pt == ph_type:
                return ph
    return None


def _write_text_to_frame(
    text_frame: Any,
    paragraphs: Sequence[str],
    font_pt: float,
    latin_sub: Optional[str],
    ea_font: Optional[str],
    is_bullet: bool = False,
    bold: bool = False,
    scheme_color: Optional[str] = None,
    leadin_scheme: Optional[str] = None,
    align: Optional[str] = None,
) -> None:
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Pt

    align_map = {"l": PP_ALIGN.LEFT, "ctr": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}

    text_frame.clear()
    text_frame.word_wrap = True
    lib.enforce_no_autofit(text_frame._txBody)

    non_empty = [p.strip() for p in paragraphs if p and p.strip()]
    if not non_empty:
        return

    for idx, ptext in enumerate(non_empty):
        p = text_frame.paragraphs[0] if idx == 0 else text_frame.add_paragraph()
        p.level = 0
        if align and align in align_map:
            p.alignment = align_map[align]
        if is_bullet and idx < len(non_empty) - 1:
            p.space_after = Pt(7.0)
        lead, rest = lib.split_bold_leadin(ptext) if is_bullet else (None, ptext)
        if lead:
            r1 = p.add_run()
            r1.text = lead + " "
            r1.font.size = Pt(font_pt)
            r1.font.bold = True
            if leadin_scheme:
                lib.apply_scheme_font_color_lxml(r1, leadin_scheme)
            elif scheme_color:
                lib.apply_scheme_font_color_lxml(r1, scheme_color)
            lib.set_run_fonts(r1, latin_font=latin_sub, ea_font=(ea_font if ea_font and lib.contains_cjk(lead) else None))

            r2 = p.add_run()
            r2.text = rest
            r2.font.size = Pt(font_pt)
            r2.font.bold = bold
            if scheme_color:
                lib.apply_scheme_font_color_lxml(r2, scheme_color)
            lib.set_run_fonts(r2, latin_font=latin_sub, ea_font=(ea_font if ea_font and lib.contains_cjk(rest) else None))
        else:
            run = p.add_run()
            run.text = ptext
            run.font.size = Pt(font_pt)
            if bold:
                run.font.bold = True
            if scheme_color:
                lib.apply_scheme_font_color_lxml(run, scheme_color)
            lib.set_run_fonts(run, latin_font=latin_sub, ea_font=(ea_font if ea_font and lib.contains_cjk(ptext) else None))


def _compute_aspect_fit_box(
    img_path: Path,
    box_left_in: float,
    box_top_in: float,
    box_w_in: float,
    box_h_in: float,
) -> Dict[str, Any]:
    img_w_px, img_h_px = lib.read_png_size(img_path)
    aspect = max(0.05, img_w_px / max(1.0, float(img_h_px)))
    pad = 0.05
    avail_w = max(0.5, box_w_in - 2 * pad)
    avail_h = max(0.4, box_h_in - 2 * pad)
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


def _compute_adaptive_col_widths(headers: List[str], rows: List[List[str]], total_w_in: float) -> List[float]:
    """Compute proportional table column widths based on visual text widths."""
    ncols = max(1, len(headers))
    scores: List[float] = []
    for ci in range(ncols):
        col_texts = [headers[ci]] + [r[ci] for r in rows if ci < len(r)]
        max_em = max((lib._visual_em_width(str(t or "")) for t in col_texts), default=4.0)
        # First column (Method/Model name) gets modest priority
        w_score = max(4.5, min(24.0, max_em + (2.0 if ci == 0 else 0.5)))
        scores.append(w_score)
    s_sum = sum(scores) or float(ncols)
    raw = [total_w_in * (sc / s_sum) for sc in scores]
    # Clamp minimum column width to avoid 1-char vertical wrapping
    min_w = min(total_w_in / ncols * 0.65, 1.05)
    clamped = [max(min_w, w) for w in raw]
    c_sum = sum(clamped)
    return [round(w * (total_w_in / c_sum), 3) for w in clamped]


def _detect_highlight_row(table_obj: Dict[str, Any], paper_title: str) -> Optional[int]:
    rows = table_obj.get("rows") or []
    if not rows:
        return None
    hr = table_obj.get("highlight_row")
    if isinstance(hr, int) and not isinstance(hr, bool):
        if 1 <= hr <= len(rows):
            return hr - 1
        if 0 <= hr < len(rows):
            return hr
    elif isinstance(hr, str) and hr.strip():
        hlow = hr.strip().lower()
        for idx, r in enumerate(rows):
            if r and hlow in str(r[0]).lower():
                return idx
    # Auto-detect 'Ours' / 'Proposed' / paper method name (first token before ':')
    method_cue = ""
    if ":" in paper_title:
        m_tok = paper_title.split(":")[0].strip().lower()
        if 3 <= len(m_tok) <= 24:
            method_cue = m_tok
    for idx, r in enumerate(rows):
        if not r:
            continue
        c0 = str(r[0]).lower()
        if "ours" in c0 or "proposed" in c0 or "本文" in c0 or (method_cue and method_cue in c0):
            return idx
    return None


def _format_speaker_notes(notes_obj: Optional[Dict[str, Any]], spans_map: Dict[str, Dict[str, Any]]) -> str:
    """Format speaker notes preserving substantive backup Q&A answers without 140-char truncation."""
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
            explicit_a = str(item.get("a") or item.get("answer") or "").strip()
            sid = item.get("span_id")
            if sid and sid in spans_map:
                sp = spans_map[sid]
                src_txt = str(sp.get("text") or "").strip()
                ans = f"{explicit_a} ({src_txt})" if explicit_a else src_txt
                sf = sp.get("source_file") or ""
                loc = f"{sf}, p.{sp['source_page']}" if sf else f"p.{sp['source_page']}"
                lines.append(f"- Q: {q} | A: {ans} [Ref: {sid}, {loc}]")
            elif explicit_a:
                lines.append(f"- Q: {q} | A: {explicit_a}")
            elif q:
                lines.append(f"- Q: {q}")
    return "\n".join(lines)


def _format_figure_caption_label(fig: Dict[str, Any], frec: Dict[str, Any]) -> str:
    panel = f"{fig['panel']}" if fig.get("panel") else ""
    prefix = "Table" if frec["kind"] == "table" else "Fig."
    vkind = frec.get("visual_kind", "")
    tag = ""
    if vkind == "schematic_or_architecture":
        tag = " [Schematic]"
    elif vkind == "experimental_chart":
        tag = " [Data]"
    panel_note = " (full fig.)" if (panel and frec.get("panel_crop_mode") == "full_figure_with_panel_focus") else ""
    cap_clean = re.sub(
        r"^(?:Supplementary\s+Figure|Supp\.?\s*Fig\.?|Figure|Fig\.?|Supplementary\s+Table|Table|Tab\.?|附图|附表|图|表)\s*[A-Za-z]?\d+[a-zA-Z]?\s*[:.：\-–—\s]*",
        "",
        str(frec.get("caption") or ""),
        flags=re.IGNORECASE,
    ).strip()
    if len(cap_clean) > 78:
        cap_clean = cap_clean[:75] + "…"
    return f"{prefix} {frec['number']}{panel}{panel_note} (p.{frec['source_page']}){tag}: {cap_clean}" if cap_clean else f"{prefix} {frec['number']}{panel} (p.{frec['source_page']}){tag}"


def _format_source_citation(
    sl: Dict[str, Any],
    figures_map: Dict[str, Dict[str, Any]],
    tables_map: Dict[str, Dict[str, Any]],
    spans_map: Dict[str, Dict[str, Any]],
) -> str:
    pages = sorted({spans_map[s]["source_page"] for s in (sl.get("evidence") or []) if s in spans_map and spans_map[s].get("source_page", 0) > 0})
    refs: List[str] = []
    fig = sl.get("figure")
    if fig and fig.get("id") in figures_map and not (sl.get("table") and sl["table"].get("id") == fig.get("id")):
        frec = figures_map[fig["id"]]
        panel = f"{fig['panel']}" if fig.get("panel") else ""
        prefix = "Table" if frec["kind"] == "table" else "Fig."
        vtag = " (schematic)" if frec.get("visual_kind") == "schematic_or_architecture" else ""
        fp = frec["source_page"]
        refs.append(f"{prefix} {frec['number']}{panel}{vtag}" if fp in pages else f"{prefix} {frec['number']}{panel}{vtag} (p.{fp})")
    tbl = sl.get("table")
    if tbl and tbl.get("id") in tables_map:
        trec = tables_map[tbl["id"]]
        tp = trec["source_page"]
        refs.append(f"Table {trec['number']}" if tp in pages else f"Table {trec['number']} (p.{tp})")
    parts: List[str] = []
    if pages:
        p_str = ", ".join(f"p.{p}" for p in pages[:4])
        parts.append(f"Source: {p_str}" + (f", {', '.join(refs)}" if refs else ""))
    elif refs:
        parts.append("Source: " + ", ".join(refs))
    return " | ".join(parts)


# ---------------------------------------------------------------------------
# Unified Slide Layout Planner (Computes Exact Boxes for Both Backends!)
# ---------------------------------------------------------------------------


def _add_styled_box_pptx(
    slide: Any,
    name: str,
    box_in: Tuple[float, float, float, float],
    runs_paragraphs: List[List[Dict[str, Any]]],
    fill_cfg: Optional[Dict[str, Any]] = None,
    border_cfg: Optional[Dict[str, Any]] = None,
    border_pt: float = 0.75,
    prst: str = "roundRect",
    anchor: str = "ctr",
    inset_in: Tuple[float, float, float, float] = (0.14, 0.08, 0.12, 0.08),
) -> None:
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Inches, Pt

    lx, ty, wx, hy = box_in
    shape_enum = MSO_SHAPE.ROUNDED_RECTANGLE if prst == "roundRect" else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shape_enum, Inches(lx), Inches(ty), Inches(wx), Inches(hy))
    shp.name = name
    if prst == "roundRect":
        try:
            shp.adjustments[0] = 0.05
        except Exception:
            pass
    sp_pr = shp._element.spPr
    if fill_cfg is not None:
        lib.apply_scheme_fill_lxml(sp_pr, fill_cfg)
    else:
        shp.fill.background()
    lib.apply_scheme_line_lxml(sp_pr, border_cfg, width_pt=border_pt)

    tf = shp.text_frame
    tf.clear()
    tf.word_wrap = True
    anchor_map = {"t": MSO_ANCHOR.TOP, "ctr": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}
    tf.vertical_anchor = anchor_map.get(anchor, MSO_ANCHOR.MIDDLE)
    tf.margin_left = Inches(inset_in[0])
    tf.margin_top = Inches(inset_in[1])
    tf.margin_right = Inches(inset_in[2])
    tf.margin_bottom = Inches(inset_in[3])
    lib.enforce_no_autofit(tf._txBody)

    align_map = {"l": PP_ALIGN.LEFT, "ctr": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}
    for p_i, para_runs in enumerate(runs_paragraphs):
        p = tf.paragraphs[0] if p_i == 0 else tf.add_paragraph()
        if para_runs and para_runs[0].get("align") in align_map:
            p.alignment = align_map[para_runs[0]["align"]]
        if para_runs and para_runs[0].get("space_after_pt"):
            p.space_after = Pt(float(para_runs[0]["space_after_pt"]))
        for rspec in para_runs:
            txt = str(rspec.get("text") or "")
            if not txt:
                continue
            r = p.add_run()
            r.text = txt
            r.font.size = Pt(float(rspec.get("font_pt", 13.0)))
            r.font.bold = bool(rspec.get("bold", False))
            if rspec.get("scheme_color"):
                lib.apply_scheme_font_color_lxml(r, str(rspec["scheme_color"]))
            ea = rspec.get("ea_font")
            lib.set_run_fonts(r, latin_font=rspec.get("latin_sub"), ea_font=(ea if ea and lib.contains_cjk(txt) else None))


def _add_native_table_pptx(
    slide: Any,
    name: str,
    box_in: Tuple[float, float, float, float],
    headers: List[str],
    rows: List[List[str]],
    col_widths_in: List[float],
    highlight_row_idx: Optional[int],
    font_pt: float,
    latin_sub: Optional[str],
    ea_font: Optional[str],
    palette: Dict[str, Any],
) -> None:
    from lxml import etree
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Inches, Pt

    lx, ty, wx, hy = box_in
    total_r = 1 + len(rows)
    total_c = max(1, len(headers))
    shp = slide.shapes.add_table(total_r, total_c, Inches(lx), Inches(ty), Inches(wx), Inches(hy))
    shp.name = name
    tbl = shp.table
    for ci, cw in enumerate(col_widths_in):
        if ci < len(tbl.columns):
            tbl.columns[ci].width = Inches(cw)

    q = lambda t: f"{{{lib.A_NS}}}{t}"
    all_grid = [headers] + rows
    border_cfg = palette["border"]

    for r_i, row_vals in enumerate(all_grid):
        is_hdr = r_i == 0
        is_ours = (highlight_row_idx is not None) and ((r_i - 1) == highlight_row_idx)
        for c_i, val in enumerate(row_vals):
            if c_i >= total_c:
                break
            cell = tbl.cell(r_i, c_i)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.10)
            cell.margin_right = Inches(0.10)
            cell.margin_top = Inches(0.05)
            cell.margin_bottom = Inches(0.05)

            tc_pr = cell._tc.get_or_add_tcPr()
            # Clean thin horizontal borders using theme schemeClr (zero hardcoded RGB!)
            for btag in ("lnL", "lnR", "lnT", "lnB"):
                old_b = tc_pr.find(q(btag))
                if old_b is not None:
                    tc_pr.remove(old_b)
                ln = etree.Element(q(btag), {"w": "6350"})
                if btag in ("lnT", "lnB"):
                    sf = etree.SubElement(ln, q("solidFill"))
                    lib._append_scheme_clr_children(sf, border_cfg, lambda t, a: etree.Element(q(t), a))
                else:
                    etree.SubElement(ln, q("noFill"))
                tc_pr.append(ln)

            if is_hdr:
                lib.apply_scheme_fill_lxml(tc_pr, palette["header_fill"])
                txt_scheme = palette["header_text_scheme"]
                is_bold = True
            elif is_ours:
                lib.apply_scheme_fill_lxml(tc_pr, palette["ours_fill"])
                txt_scheme = palette["body_text_scheme"]
                is_bold = True
            else:
                if r_i % 2 == 0:
                    lib.apply_scheme_fill_lxml(tc_pr, palette["zebra_fill"])
                else:
                    for tag in ("noFill", "solidFill", "gradFill"):
                        old = tc_pr.find(q(tag))
                        if old is not None:
                            tc_pr.remove(old)
                    tc_pr.append(etree.Element(q("noFill")))
                txt_scheme = palette["body_text_scheme"]
                is_bold = False

            tf = cell.text_frame
            tf.clear()
            tf.word_wrap = True
            lib.enforce_no_autofit(tf._txBody)
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if c_i == 0 else PP_ALIGN.CENTER
            run = p.add_run()
            run.text = str(val or "").strip()
            run.font.size = Pt(font_pt if not is_hdr else min(font_pt + 0.5, 14.0))
            run.font.bold = is_bold
            lib.apply_scheme_font_color_lxml(run, txt_scheme)
            lib.set_run_fonts(run, latin_font=latin_sub, ea_font=(ea_font if ea_font and lib.contains_cjk(run.text) else None))


def _plan_slide_visuals(
    layout_info: Dict[str, Any],
    sl: Dict[str, Any],
    work_dir: Path,
    template_map: Dict[str, Any],
    figures_map: Dict[str, Dict[str, Any]],
    tables_map: Dict[str, Dict[str, Any]],
    spans_map: Dict[str, Dict[str, Any]],
    paper_meta: Dict[str, Any],
    latin_title_sub: Optional[str],
    latin_body_sub: Optional[str],
    ea_font: Optional[str],
    changes: List[str],
) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    """Unified visual & geometry planner shared by BOTH python-pptx and stdlib_ooxml backends!"""
    sno = sl["slide_no"]
    role = sl["role"]
    phs = layout_info["placeholders"]
    palette = layout_info.get("palette") or template_map.get("palette") or lib.compute_theme_palette_roles({})
    slide_w = float(template_map["slide_width_in"])
    slide_h = float(template_map["slide_height_in"])
    is_4_3 = bool(template_map.get("is_4_3") or (slide_w / max(0.1, slide_h) < 1.5))

    title_ph_info = next((p for p in phs if p["type"] in ("TITLE", "CENTER_TITLE")), None)
    subtitle_ph_info = next((p for p in phs if p["type"] == "SUBTITLE"), None)
    body_phs_info = [p for p in phs if p["type"] in ("BODY", "OBJECT", "PICTURE")]
    body_phs_info.sort(key=lambda p: (round(p["left_in"], 2), round(p["top_in"], 2)))
    footer_ph_info = next((p for p in phs if p["type"] == "FOOTER"), None)
    sldnum_ph_info = next((p for p in phs if p["type"] == "SLIDE_NUMBER"), None)

    overflows: List[Dict[str, Any]] = []
    ph_usage: List[Dict[str, Any]] = []
    ph_specs: List[Dict[str, Any]] = []
    styled_boxes: List[Dict[str, Any]] = []
    native_table_spec: Optional[Dict[str, Any]] = None
    picture_spec: Optional[Dict[str, Any]] = None
    footnote_box_spec: Optional[Dict[str, Any]] = None
    added_footnote_box = False
    fig_placement: Optional[Dict[str, Any]] = None
    remove_ph_idxs: Set[int] = set()

    # Safe content coordinates derived from actual template geometry
    margin_x = 0.45 if is_4_3 else 0.55
    content_l = title_ph_info["left_in"] if (title_ph_info and 0.25 <= title_ph_info["left_in"] <= 1.2) else margin_x
    content_r = (
        min(slide_w - margin_x, title_ph_info["left_in"] + title_ph_info["width_in"])
        if (title_ph_info and title_ph_info["width_in"] >= slide_w * 0.65)
        else (slide_w - margin_x)
    )
    content_w = max(4.0, content_r - content_l)
    title_bottom = (title_ph_info["top_in"] + title_ph_info["height_in"]) if title_ph_info else 1.2
    body_default_top = body_phs_info[0]["top_in"] if body_phs_info else (title_bottom + 0.16)
    content_top = max(title_bottom + 0.12, min(body_default_top, title_bottom + 0.28))
    footer_top = footer_ph_info["top_in"] if (footer_ph_info and footer_ph_info["top_in"] > slide_h * 0.75) else (slide_h - 0.48)
    content_bottom = min(footer_top - 0.14, slide_h - 0.55)
    content_h = max(2.2, content_bottom - content_top)

    # 1. Title placeholder (NEVER auto-truncate with '...'! Allow up to 2 crisp lines >=24pt/22pt)
    title_text = sl["claim_title"]
    chosen_title_pt: Optional[float] = None
    if title_ph_info:
        t_w = title_ph_info["width_in"] or (slide_w - 1.0)
        t_h = title_ph_info["height_in"] or 1.05
        is_cover = role in ("title", "section")
        title_tpl_cap = min(float(title_ph_info["default_font_pt"]), 38.0) if is_cover else min(float(title_ph_info["default_font_pt"]), 28.0)
        title_hier_floor = (28.0 if not is_4_3 else 24.0) if is_cover else (24.0 if (not is_4_3 and t_h >= 0.85) else 22.0)

        t_pt, t_ov, t_hint = lib.fit_font_size(
            [title_text],
            t_w,
            t_h,
            template_pt=title_tpl_cap,
            min_pt=title_hier_floor,
            is_bullet=False,
            max_lines=2 if not is_cover else 3,
        )
        rendered_title = title_text
        if t_ov and sl.get("short_title"):
            st = str(sl["short_title"]).strip()
            s_pt, s_ov, s_hint = lib.fit_font_size(
                [st], t_w, t_h, template_pt=title_tpl_cap, min_pt=title_hier_floor, is_bullet=False, max_lines=2
            )
            if not s_ov:
                rendered_title = st
                t_pt, t_ov, t_hint = s_pt, False, ""
                changes.append(f"Slide {sno}: used plan short_title to keep clean 2-line title at {t_pt:.0f}pt.")
        if t_ov:
            # Try down to 20pt floor before flagging TITLE_TOO_LONG (NEVER chop with '...'!)
            t_pt2, t_ov2, t_hint2 = lib.fit_font_size(
                [rendered_title], t_w, t_h, template_pt=title_hier_floor, min_pt=lib.FONT_MIN_PT["title"], is_bullet=False, max_lines=2 if not is_cover else 3
            )
            t_pt = t_pt2
            if t_ov2 or (not is_cover and t_pt < 22.0):
                overflows.append(
                    {
                        "slide_no": sno,
                        "element": "title",
                        "code": "TITLE_TOO_LONG",
                        "hint": f"{t_hint2 or t_hint} (keep within 2 lines at >=24pt; provide concise claim_title or short_title)",
                    }
                )

        chosen_title_pt = t_pt
        sl["rendered_title"] = rendered_title
        title_ovr = (
            (title_ph_info["left_in"], title_ph_info["top_in"], t_w, t_h)
            if title_ph_info.get("zero_extent")
            else None
        )
        ph_specs.append(
            {
                "name": title_ph_info.get("name", "Title"),
                "type": title_ph_info["type"],
                "idx": title_ph_info["idx"],
                "idx_explicit": title_ph_info.get("idx_explicit", True),
                "paragraphs": [rendered_title],
                "font_pt": t_pt,
                "latin_sub": latin_title_sub,
                "ea_font": ea_font,
                "bold": True,
                "is_bullet": False,
                "override_box_in": title_ovr,
            }
        )
        ph_usage.append(
            {
                "idx": title_ph_info["idx"],
                "binding": "placeholder",
                "role": "title",
                "type": title_ph_info["type"],
                "font_pt": t_pt,
                "template_default_pt": title_ph_info["default_font_pt"],
                "no_autofit_written": True,
                "box_in": [title_ph_info["left_in"], title_ph_info["top_in"], t_w, t_h],
            }
        )
    elif title_text:
        # Layout lacks a title placeholder -> render theme-linked fallback title box so title is never dropped!
        is_cover = role in ("title", "section")
        t_w = content_w
        t_h = 1.15 if is_cover else 0.85
        t_top = 1.65 if is_cover else 0.36
        title_hier_floor = (28.0 if not is_4_3 else 24.0) if is_cover else (24.0 if not is_4_3 else 22.0)
        t_pt, t_ov, t_hint = lib.fit_font_size(
            [title_text], t_w, t_h, template_pt=34.0 if is_cover else 26.0, min_pt=title_hier_floor, is_bullet=False, max_lines=3 if is_cover else 2
        )
        rendered_title = title_text
        if t_ov and sl.get("short_title"):
            st = str(sl["short_title"]).strip()
            s_pt, s_ov, _ = lib.fit_font_size([st], t_w, t_h, template_pt=34.0 if is_cover else 26.0, min_pt=title_hier_floor, is_bullet=False, max_lines=2)
            if not s_ov:
                rendered_title, t_pt, t_ov = st, s_pt, False
        if t_ov:
            overflows.append({"slide_no": sno, "element": "title", "code": "TITLE_TOO_LONG", "hint": t_hint})
        chosen_title_pt = t_pt
        sl["rendered_title"] = rendered_title
        title_bottom = t_top + t_h
        styled_boxes.append(
            {
                "name": "Slide Title",
                "box_in": (round(content_l, 3), round(t_top, 3), round(t_w, 3), round(t_h, 3)),
                "fill_cfg": None,
                "border_cfg": None,
                "prst": "rect",
                "anchor": "ctr" if is_cover else "t",
                "inset_in": (0.04, 0.02, 0.04, 0.02),
                "runs_paragraphs": [
                    [
                        {
                            "text": rendered_title,
                            "font_pt": t_pt,
                            "bold": True,
                            "scheme_color": palette.get("title_scheme") or palette["body_text_scheme"],
                            "align": "ctr" if is_cover else "l",
                            "latin_sub": latin_title_sub,
                            "ea_font": ea_font,
                        }
                    ]
                ],
            }
        )
        ph_usage.append(
            {
                "idx": None,
                "binding": "theme_linked_shape",
                "role": "title",
                "type": "FALLBACK_TITLE",
                "font_pt": t_pt,
                "box_in": [round(content_l, 3), round(t_top, 3), round(t_w, 3), round(t_h, 3)],
            }
        )

    # 2. Cover / Title Slide Enhancements (Eyebrow + Real Author Byline + Highlight Strip — 100% schemeClr!)
    if role == "title":
        eyebrow = str(sl.get("eyebrow") or "").strip()
        if eyebrow and title_ph_info and title_ph_info["top_in"] >= 0.72:
            ew_top = max(0.32, title_ph_info["top_in"] - 0.56)
            styled_boxes.append(
                {
                    "name": "Cover Eyebrow",
                    "box_in": (content_l, ew_top, content_w, 0.36),
                    "fill_cfg": None,
                    "border_cfg": None,
                    "prst": "rect",
                    "anchor": "ctr",
                    "inset_in": (0.04, 0.02, 0.04, 0.02),
                    "runs_paragraphs": [
                        [
                            {
                                "text": eyebrow.upper() if not lib.contains_cjk(eyebrow) else eyebrow,
                                "font_pt": 11.5,
                                "bold": True,
                                "scheme_color": palette["kpi_val_scheme"],
                                "align": "ctr",
                                "latin_sub": latin_body_sub,
                                "ea_font": ea_font,
                            }
                        ]
                    ],
                }
            )

        sub_text = str(sl.get("subtitle") or "").strip()
        if subtitle_ph_info:
            if sub_text:
                sw = subtitle_ph_info["width_in"] or (slide_w - 1.5)
                sh = subtitle_ph_info["height_in"] or 1.1
                s_pt, _, _ = lib.fit_font_size(
                    [sub_text], sw, sh, template_pt=min(float(subtitle_ph_info["default_font_pt"]), 20.0), min_pt=14.0
                )
                sub_ovr = (
                    (subtitle_ph_info["left_in"], subtitle_ph_info["top_in"], sw, sh)
                    if subtitle_ph_info.get("zero_extent")
                    else None
                )
                ph_specs.append(
                    {
                        "name": subtitle_ph_info.get("name", "Subtitle"),
                        "type": subtitle_ph_info["type"],
                        "idx": subtitle_ph_info["idx"],
                        "idx_explicit": subtitle_ph_info.get("idx_explicit", True),
                        "paragraphs": [sub_text],
                        "font_pt": s_pt,
                        "latin_sub": latin_body_sub,
                        "ea_font": ea_font,
                        "bold": False,
                        "is_bullet": False,
                        "override_box_in": sub_ovr,
                    }
                )
                ph_usage.append(
                    {
                        "idx": subtitle_ph_info["idx"],
                        "binding": "placeholder",
                        "role": "subtitle",
                        "type": subtitle_ph_info["type"],
                        "font_pt": s_pt,
                        "template_default_pt": subtitle_ph_info["default_font_pt"],
                        "no_autofit_written": True,
                        "box_in": [subtitle_ph_info["left_in"], subtitle_ph_info["top_in"], sw, sh],
                    }
                )
        elif sub_text:
            # Cover layout has no SUBTITLE placeholder -> render theme-linked Cover Byline box so authors are never dropped!
            sw = min(content_w, slide_w - 1.4)
            sl_x = (slide_w - sw) / 2.0
            st_y = min(slide_h - 1.5, title_bottom + 0.18)
            sh = 0.78
            s_pt, _, _ = lib.fit_font_size([sub_text], sw, sh, template_pt=17.0, min_pt=13.0)
            styled_boxes.append(
                {
                    "name": "Cover Byline",
                    "box_in": (round(sl_x, 3), round(st_y, 3), round(sw, 3), sh),
                    "fill_cfg": None,
                    "border_cfg": None,
                    "prst": "rect",
                    "anchor": "ctr",
                    "inset_in": (0.06, 0.04, 0.06, 0.04),
                    "runs_paragraphs": [
                        [
                            {
                                "text": sub_text,
                                "font_pt": s_pt,
                                "bold": False,
                                "scheme_color": palette.get("muted_scheme") or palette["body_text_scheme"],
                                "align": "ctr",
                                "latin_sub": latin_body_sub,
                                "ea_font": ea_font,
                            }
                        ]
                    ],
                }
            )

        highlights = [str(h).strip() for h in (sl.get("highlights") or []) if str(h).strip()][:4]
        if highlights:
            sub_bottom = (
                (subtitle_ph_info["top_in"] + subtitle_ph_info["height_in"])
                if subtitle_ph_info
                else (title_bottom + 0.8)
            )
            strip_h = 0.68
            strip_top = min(slide_h - strip_h - 0.55, max(sub_bottom + 0.12, slide_h * 0.72))
            strip_w = min(content_w, slide_w - 1.4)
            strip_l = (slide_w - strip_w) / 2.0
            joined_hl = "   |   ".join(highlights)
            hl_pt, _, _ = lib.fit_font_size([joined_hl], strip_w - 0.4, strip_h - 0.14, template_pt=13.5, min_pt=11.0)
            styled_boxes.append(
                {
                    "name": "Cover Highlights Strip",
                    "box_in": (round(strip_l, 3), round(strip_top, 3), round(strip_w, 3), strip_h),
                    "fill_cfg": palette["card_fill"],
                    "border_cfg": palette["border"],
                    "border_pt": 1.0,
                    "prst": "roundRect",
                    "anchor": "ctr",
                    "inset_in": (0.18, 0.08, 0.18, 0.08),
                    "runs_paragraphs": [
                        [
                            {
                                "text": joined_hl,
                                "font_pt": hl_pt,
                                "bold": True,
                                "scheme_color": palette["kpi_val_scheme"],
                                "align": "ctr",
                                "latin_sub": latin_body_sub,
                                "ea_font": ea_font,
                            }
                        ]
                    ],
                }
            )
            ph_usage.append(
                {
                    "idx": None,
                    "binding": "theme_linked_content",
                    "role": "cover_highlights",
                    "type": "THEME_HIGHLIGHT_STRIP",
                    "font_pt": hl_pt,
                    "no_autofit_written": True,
                    "box_in": [round(strip_l, 3), round(strip_top, 3), round(strip_w, 3), strip_h],
                }
            )
    elif role == "section" and subtitle_ph_info:
        sub_text = str(sl.get("subtitle") or (sl["bullets"][0] if sl.get("bullets") else "")).strip()
        if sub_text:
            sw = subtitle_ph_info["width_in"] or (slide_w - 1.5)
            sh = subtitle_ph_info["height_in"] or 1.1
            s_pt, _, _ = lib.fit_font_size([sub_text], sw, sh, template_pt=subtitle_ph_info["default_font_pt"], min_pt=14.0)
            ph_specs.append(
                {
                    "name": subtitle_ph_info.get("name", "Subtitle"),
                    "type": subtitle_ph_info["type"],
                    "idx": subtitle_ph_info["idx"],
                    "idx_explicit": subtitle_ph_info.get("idx_explicit", True),
                    "paragraphs": [sub_text],
                    "font_pt": s_pt,
                    "latin_sub": latin_body_sub,
                    "ea_font": ea_font,
                    "is_bullet": False,
                    "override_box_in": None,
                }
            )

    # 3. Content Slides (Smart Academic Page Types!)
    bullets = list(sl.get("bullets") or [])
    tbl_obj = sl.get("table")
    has_table = bool(tbl_obj and tbl_obj.get("headers") and tbl_obj.get("rows"))
    fig = sl.get("figure")
    has_fig = bool(fig and fig.get("id") in figures_map and not (has_table and tbl_obj.get("id") == fig.get("id")))
    metrics = list(sl.get("metrics") or [])
    has_metrics = bool(metrics)
    takeaway = str(sl.get("takeaway") or "").strip()

    if sl.get("plan_status") != "PLAN_PENDING" and role not in ("title", "section"):
        # Reserve space for bottom takeaway banner if present
        work_top = content_top
        work_bottom = content_bottom
        if takeaway:
            tk_h = 0.56
            tk_top = round(work_bottom - tk_h, 3)
            work_bottom = tk_top - 0.14
            is_zh = lib.contains_cjk(takeaway)
            tk_prefix = "核心结论：" if is_zh else "Takeaway: "
            tk_pt, _, _ = lib.fit_font_size([tk_prefix + takeaway], content_w - 0.35, tk_h - 0.10, template_pt=13.0, min_pt=11.0)
            styled_boxes.append(
                {
                    "name": "Takeaway Accent Bar",
                    "box_in": (round(content_l, 3), tk_top, 0.08, tk_h),
                    "fill_cfg": palette["accent_bar_1"],
                    "border_cfg": None,
                    "prst": "rect",
                    "anchor": "ctr",
                    "inset_in": (0.0, 0.0, 0.0, 0.0),
                    "runs_paragraphs": [],
                }
            )
            styled_boxes.append(
                {
                    "name": "Takeaway Banner",
                    "box_in": (round(content_l + 0.08, 3), tk_top, round(content_w - 0.08, 3), tk_h),
                    "fill_cfg": palette["card_fill"],
                    "border_cfg": palette["border"],
                    "border_pt": 0.6,
                    "prst": "rect",
                    "anchor": "ctr",
                    "inset_in": (0.16, 0.05, 0.14, 0.05),
                    "runs_paragraphs": [
                        [
                            {
                                "text": tk_prefix,
                                "font_pt": tk_pt,
                                "bold": True,
                                "align": "l",
                                "scheme_color": palette["kpi_val_scheme"],
                                "latin_sub": latin_body_sub,
                                "ea_font": ea_font,
                            },
                            {
                                "text": takeaway,
                                "font_pt": tk_pt,
                                "bold": False,
                                "align": "l",
                                "scheme_color": palette["body_text_scheme"],
                                "latin_sub": latin_body_sub,
                                "ea_font": ea_font,
                            },
                        ]
                    ],
                }
            )
            ph_usage.append(
                {
                    "idx": None,
                    "binding": "theme_linked_content",
                    "role": "takeaway",
                    "type": "THEME_TAKEAWAY_BAR",
                    "font_pt": tk_pt,
                    "no_autofit_written": True,
                    "box_in": [round(content_l, 3), tk_top, round(content_w, 3), tk_h],
                }
            )

        work_h = max(1.8, work_bottom - work_top)

        # Helper to stack KPI cards in a given box
        def _add_kpi_cards(kpi_l: float, kpi_t: float, kpi_w: float, kpi_h: float) -> None:
            n_k = len(metrics)
            gap = 0.16
            if n_k == 1:
                card_h = min(kpi_h, 2.25)
                start_t = kpi_t + max(0.0, min(0.35, (kpi_h - card_h) * 0.25))
            else:
                card_h = max(1.05, (kpi_h - gap * (n_k - 1)) / n_k)
                start_t = kpi_t
            for ki, m in enumerate(metrics):
                cy = round(start_t + ki * (card_h + gap), 3)
                ch = round(min(card_h, kpi_t + kpi_h - cy), 3)
                bar_cfg = palette["accent_bar_2"] if ki % 2 == 0 else palette["accent_bar_1"]
                fill_c = palette["card_fill_alt"] if ki % 2 == 0 else palette["card_fill"]
                val_txt = str(m.get("value") or "").strip()
                lbl_txt = str(m.get("label") or "").strip()
                sub_txt = str(m.get("sub") or "").strip()

                val_pt = 26.0 if (n_k <= 2 and not is_4_3) else 22.0
                if len(val_txt) >= 8:
                    val_pt = min(val_pt, 20.0)
                lbl_pt = 13.0 if n_k <= 2 else 11.5
                sub_pt = 11.0 if n_k <= 2 else 10.0

                paras: List[List[Dict[str, Any]]] = [
                    [
                        {
                            "text": val_txt,
                            "font_pt": val_pt,
                            "bold": True,
                            "align": "l",
                            "scheme_color": palette["kpi_val_scheme"],
                            "space_after_pt": 3.0,
                            "latin_sub": latin_title_sub,
                            "ea_font": ea_font,
                        }
                    ]
                ]
                if lbl_txt:
                    paras.append(
                        [
                            {
                                "text": lbl_txt,
                                "font_pt": lbl_pt,
                                "bold": True,
                                "align": "l",
                                "scheme_color": palette["body_text_scheme"],
                                "space_after_pt": 2.0,
                                "latin_sub": latin_body_sub,
                                "ea_font": ea_font,
                            }
                        ]
                    )
                if sub_txt:
                    paras.append(
                        [
                            {
                                "text": sub_txt,
                                "font_pt": sub_pt,
                                "bold": False,
                                "align": "l",
                                "scheme_color": palette["body_text_scheme"],
                                "latin_sub": latin_body_sub,
                                "ea_font": ea_font,
                            }
                        ]
                    )
                styled_boxes.append(
                    {
                        "name": f"KPI Accent {ki + 1}",
                        "box_in": (round(kpi_l, 3), cy, 0.08, ch),
                        "fill_cfg": bar_cfg,
                        "border_cfg": None,
                        "prst": "rect",
                        "anchor": "ctr",
                        "inset_in": (0.0, 0.0, 0.0, 0.0),
                        "runs_paragraphs": [],
                    }
                )
                styled_boxes.append(
                    {
                        "name": f"KPI Metric Card {ki + 1}",
                        "box_in": (round(kpi_l + 0.08, 3), cy, round(kpi_w - 0.08, 3), ch),
                        "fill_cfg": fill_c,
                        "border_cfg": palette["border"],
                        "border_pt": 0.75,
                        "prst": "roundRect",
                        "anchor": "ctr",
                        "inset_in": (0.16, 0.08, 0.12, 0.08),
                        "runs_paragraphs": paras,
                    }
                )
                ph_usage.append(
                    {
                        "idx": None,
                        "binding": "theme_linked_content",
                        "role": "kpi_card",
                        "type": "THEME_KPI_CARD",
                        "font_pt": lbl_pt,
                        "no_autofit_written": True,
                        "box_in": [round(kpi_l, 3), cy, round(kpi_w, 3), ch],
                    }
                )

        # Helper to add native table inside a box
        def _place_native_table(tl: float, tt: float, tw: float, th: float) -> None:
            nonlocal native_table_spec, fig_placement
            headers = [str(h) for h in tbl_obj["headers"]]
            all_rows = [[str(c) for c in r] for r in tbl_obj["rows"]]
            max_cols = min(len(headers), 7)
            use_headers = headers[:max_cols]
            # Keep up to 10 rows without silently dropping Ours row!
            hl_idx = _detect_highlight_row(tbl_obj, paper_meta.get("title", ""))
            if len(all_rows) > 10:
                keep_rows = all_rows[:9]
                if hl_idx is not None and hl_idx >= 9:
                    keep_rows.append(all_rows[hl_idx])
                    hl_idx = 9
                else:
                    keep_rows.append(all_rows[9])
                changes.append(f"Slide {sno}: table had {len(all_rows)} rows; displayed 10 key rows preserving Ours row.")
                all_rows = keep_rows
            use_rows = [(r + [""] * max_cols)[:max_cols] for r in all_rows]
            col_widths = _compute_adaptive_col_widths(use_headers, use_rows, tw)

            cap_txt = str(tbl_obj.get("caption") or "").strip()
            if cap_txt and len(cap_txt) > 95:
                cap_txt = cap_txt[:92] + "…"
            cap_lines = lib.estimate_lines([cap_txt], tw, 11.5) if cap_txt else 0
            cap_h = round(0.24 * cap_lines + 0.14, 3) if cap_txt else 0.0
            foot_txt = str(tbl_obj.get("footnote") or "").strip()
            foot_h = 0.28 if foot_txt else 0.0

            avail_tbl_h = max(1.2, th - cap_h - foot_h - 0.10)
            total_r = 1 + len(use_rows)
            ideal_h = min(avail_tbl_h, max(1.35, total_r * (0.56 if total_r <= 5 else 0.44)))
            tbl_top = round(tt + cap_h + (0.08 if cap_txt else 0.0), 3)

            font_pt = 13.0 if (total_r <= 5 and max_cols <= 4 and not is_4_3) else (12.0 if total_r <= 7 else 11.0)
            cap_box = None
            if cap_txt:
                cap_box = {
                    "name": "Table Caption",
                    "box_in": (round(tl, 3), round(tt, 3), round(tw, 3), cap_h),
                    "text": cap_txt,
                    "font_pt": 11.5,
                    "bold": True,
                    "scheme_color": palette["body_text_scheme"],
                    "latin_sub": latin_body_sub,
                    "ea_font": ea_font,
                }
            native_table_spec = {
                "name": f"Table {tbl_obj.get('id', 'Data')}",
                "box_in": (round(tl, 3), tbl_top, round(tw, 3), round(ideal_h, 3)),
                "headers": use_headers,
                "rows": use_rows,
                "col_widths_in": col_widths,
                "highlight_row_idx": hl_idx,
                "font_pt": font_pt,
                "latin_sub": latin_body_sub,
                "ea_font": ea_font,
                "palette": palette,
                "caption_box": cap_box,
            }
            if foot_txt:
                styled_boxes.append(
                    {
                        "name": "Table Footnote",
                        "box_in": (round(tl, 3), round(tbl_top + ideal_h + 0.05, 3), round(tw, 3), foot_h),
                        "fill_cfg": None,
                        "border_cfg": None,
                        "prst": "rect",
                        "anchor": "t",
                        "inset_in": (0.02, 0.0, 0.02, 0.0),
                        "runs_paragraphs": [
                            [
                                {
                                    "text": foot_txt[:150],
                                    "font_pt": 9.5,
                                    "bold": False,
                                    "scheme_color": palette["body_text_scheme"],
                                    "latin_sub": latin_body_sub,
                                    "ea_font": ea_font,
                                }
                            ]
                        ],
                    }
                )
            fig_placement = {
                "left_in": round(tl, 3),
                "top_in": tbl_top,
                "width_in": round(tw, 3),
                "height_in": round(ideal_h, 3),
                "native_table": True,
                "binding": "theme_linked_content",
                "rows": len(use_rows),
                "cols": max_cols,
                "table_id": tbl_obj.get("id"),
            }

        # Check figure aspect ratio for Wide-Figure Top/Bottom layout!
        fig_aspect = 1.0
        fig_img_path: Optional[Path] = None
        frec: Optional[Dict[str, Any]] = None
        if has_fig:
            frec = figures_map[fig["id"]]
            fig_img_path = work_dir / frec["crop_path"]
            if fig_img_path.exists():
                iw, ih = lib.read_png_size(fig_img_path)
                fig_aspect = iw / max(1.0, float(ih))

        # --- CASE A: Data/Results slide with Native Table (+ optional KPI cards + optional context strip) ---
        if has_table:
            for bp in body_phs_info:
                remove_ph_idxs.add(bp["idx"])
            cur_top = work_top
            cur_h = work_h
            # If bullets also exist alongside table+metrics, render a crisp compact setup/summary strip on top!
            if bullets and has_metrics:
                strip_h = 0.68
                joined_ctx = "   |   ".join(bullets[:4])
                ctx_pt, _, _ = lib.fit_font_size([joined_ctx], content_w - 0.3, strip_h - 0.12, template_pt=12.0, min_pt=10.5)
                styled_boxes.append(
                    {
                        "name": "Context Setup Bar",
                        "box_in": (round(content_l, 3), round(cur_top, 3), round(content_w, 3), strip_h),
                        "fill_cfg": palette["card_fill"],
                        "border_cfg": palette["border"],
                        "border_pt": 0.6,
                        "prst": "roundRect",
                        "anchor": "ctr",
                        "inset_in": (0.14, 0.05, 0.14, 0.05),
                        "runs_paragraphs": [
                            [
                                {
                                    "text": joined_ctx,
                                    "font_pt": ctx_pt,
                                    "bold": False,
                                    "align": "l",
                                    "scheme_color": palette["body_text_scheme"],
                                    "latin_sub": latin_body_sub,
                                    "ea_font": ea_font,
                                }
                            ]
                        ],
                    }
                )
                cur_top = round(cur_top + strip_h + 0.16, 3)
                cur_h = max(1.6, work_bottom - cur_top)

            if has_metrics:
                tbl_w = round(content_w * 0.62, 3)
                kpi_l = round(content_l + tbl_w + 0.28, 3)
                kpi_w = round(content_w - tbl_w - 0.28, 3)
                _place_native_table(content_l, cur_top, tbl_w, cur_h)
                _add_kpi_cards(kpi_l, cur_top + 0.28, kpi_w, max(1.4, cur_h - 0.34))
            elif bullets:
                # Left bullets card + Right native table (or top table + bottom bullets if table has >=5 cols)
                if len(tbl_obj["headers"]) >= 5:
                    tbl_h_slot = round(cur_h * 0.56, 3)
                    _place_native_table(content_l, cur_top, content_w, tbl_h_slot)
                    b_top = round(cur_top + tbl_h_slot + 0.14, 3)
                    b_h = max(1.0, work_bottom - b_top)
                    b_pt, b_ov, b_hint = lib.fit_font_size(bullets, content_w - 0.2, b_h, template_pt=14.5, min_pt=12.0, is_bullet=True)
                    _add_bullet_cards_or_box = True
                    # Render bullets in bottom card
                    paras_b: List[List[Dict[str, Any]]] = []
                    for bt in bullets:
                        ld, rst = lib.split_bold_leadin(bt)
                        if ld:
                            paras_b.append([
                                {"text": "• " + ld + " ", "font_pt": b_pt, "bold": True, "align": "l", "scheme_color": palette["leadin_scheme"], "space_after_pt": 5.0, "latin_sub": latin_body_sub, "ea_font": ea_font},
                                {"text": rst, "font_pt": b_pt, "bold": False, "align": "l", "scheme_color": palette["body_text_scheme"], "latin_sub": latin_body_sub, "ea_font": ea_font},
                            ])
                        else:
                            paras_b.append([{"text": "• " + bt, "font_pt": b_pt, "bold": False, "align": "l", "scheme_color": palette["body_text_scheme"], "space_after_pt": 5.0, "latin_sub": latin_body_sub, "ea_font": ea_font}])
                    styled_boxes.append(
                        {
                            "name": "Results Bullets Box",
                            "box_in": (round(content_l, 3), b_top, round(content_w, 3), round(b_h, 3)),
                            "fill_cfg": palette["card_fill"],
                            "border_cfg": palette["border"],
                            "border_pt": 0.6,
                            "prst": "roundRect",
                            "anchor": "ctr",
                            "inset_in": (0.18, 0.08, 0.16, 0.08),
                            "runs_paragraphs": paras_b,
                        }
                    )
                    if b_ov:
                        overflows.append({"slide_no": sno, "element": "body", "code": "OVERFLOW", "hint": b_hint})
                else:
                    left_w = round(content_w * 0.42, 3)
                    tbl_l = round(content_l + left_w + 0.24, 3)
                    tbl_w = round(content_w - left_w - 0.24, 3)
                    b_pt, b_ov, b_hint = lib.fit_font_size(bullets, left_w - 0.25, cur_h - 0.2, template_pt=15.0, min_pt=12.0, is_bullet=True)
                    paras_b = []
                    for bt in bullets:
                        ld, rst = lib.split_bold_leadin(bt)
                        if ld:
                            paras_b.append([
                                {"text": "• " + ld + " ", "font_pt": b_pt, "bold": True, "align": "l", "scheme_color": palette["leadin_scheme"], "space_after_pt": 7.0, "latin_sub": latin_body_sub, "ea_font": ea_font},
                                {"text": rst, "font_pt": b_pt, "bold": False, "align": "l", "scheme_color": palette["body_text_scheme"], "latin_sub": latin_body_sub, "ea_font": ea_font},
                            ])
                        else:
                            paras_b.append([{"text": "• " + bt, "font_pt": b_pt, "bold": False, "align": "l", "scheme_color": palette["body_text_scheme"], "space_after_pt": 7.0, "latin_sub": latin_body_sub, "ea_font": ea_font}])
                    styled_boxes.append(
                        {
                            "name": "Table Insights Panel",
                            "box_in": (round(content_l, 3), round(cur_top, 3), left_w, round(cur_h, 3)),
                            "fill_cfg": palette["card_fill"],
                            "border_cfg": palette["border"],
                            "border_pt": 0.6,
                            "prst": "roundRect",
                            "anchor": "t",
                            "inset_in": (0.18, 0.14, 0.14, 0.12),
                            "runs_paragraphs": paras_b,
                        }
                    )
                    if b_ov:
                        overflows.append({"slide_no": sno, "element": "body", "code": "OVERFLOW", "hint": b_hint})
                    _place_native_table(tbl_l, cur_top, tbl_w, cur_h)
            else:
                _place_native_table(content_l, cur_top, content_w, cur_h)

        # --- CASE B: Wide Figure (aspect >= 1.8) -> Top Full-Width Figure + Bottom Mechanism Cards! ---
        elif has_fig and fig_img_path and fig_img_path.exists() and fig_aspect >= 1.8 and not has_metrics:
            for bp in body_phs_info:
                remove_ph_idxs.add(bp["idx"])
            cap_h = 0.34
            # Give wide figure ~46-52% of vertical space across full content width!
            fig_zone_h = round(work_h * (0.50 if bullets else 0.88), 3)
            box = _compute_aspect_fit_box(fig_img_path, content_l, work_top, content_w, max(1.0, fig_zone_h - cap_h))
            cap_label = _format_figure_caption_label(fig, frec)
            cap_top = round(box["top_in"] + box["height_in"] + 0.05, 3)
            box["caption_label"] = cap_label
            box["binding"] = "theme_linked_content"
            box["layout_mode"] = "wide_figure_top_bottom"
            fig_placement = box
            picture_spec = {
                "fig_id": frec["id"],
                "img_path": str(fig_img_path),
                "box_in": (box["left_in"], box["top_in"], box["width_in"], box["height_in"]),
                "caption_box": {
                    "box_in": (round(content_l, 3), cap_top, round(content_w, 3), cap_h),
                    "text": cap_label,
                    "font_pt": 10.5,
                    "scheme_color": palette["body_text_scheme"],
                    "align": "ctr",
                    "latin_sub": latin_body_sub,
                    "ea_font": ea_font,
                },
            }

            if bullets:
                cards_top = round(max(cap_top + cap_h + 0.14, work_top + fig_zone_h + 0.12), 3)
                cards_h = max(1.15, round(work_bottom - cards_top, 3))
                # Render 2-4 bullets as sleek side-by-side horizontal mechanism cards (or 2x2 if 4 on 4:3)
                n_cards = min(len(bullets), 3) if not (len(bullets) == 4 and not is_4_3) else len(bullets)
                if len(bullets) > n_cards:
                    sep = "；" if lib.contains_cjk("".join(bullets)) else "; "
                    card_bullets = bullets[: n_cards - 1] + [sep.join(bullets[n_cards - 1 :])]
                else:
                    card_bullets = bullets
                gap_x = 0.18
                cw = round((content_w - gap_x * (len(card_bullets) - 1)) / len(card_bullets), 3)
                for ci, bt in enumerate(card_bullets):
                    cl = round(content_l + ci * (cw + gap_x), 3)
                    ld, rst = lib.split_bold_leadin(bt)
                    b_pt, b_ov, b_hint = lib.fit_font_size([bt], cw - 0.28, cards_h - 0.24, template_pt=14.0, min_pt=11.5, is_bullet=False)
                    if b_ov:
                        overflows.append({"slide_no": sno, "element": "body", "code": "OVERFLOW", "hint": b_hint})
                    if ld:
                        card_paras = [
                            [{"text": ld.rstrip(":："), "font_pt": min(b_pt + 0.5, 14.5), "bold": True, "align": "l", "scheme_color": palette["kpi_val_scheme"], "space_after_pt": 4.0, "latin_sub": latin_body_sub, "ea_font": ea_font}],
                            [{"text": rst, "font_pt": b_pt, "bold": False, "align": "l", "scheme_color": palette["body_text_scheme"], "latin_sub": latin_body_sub, "ea_font": ea_font}],
                        ]
                    else:
                        card_paras = [[{"text": bt, "font_pt": b_pt, "bold": False, "align": "l", "scheme_color": palette["body_text_scheme"], "latin_sub": latin_body_sub, "ea_font": ea_font}]]
                    styled_boxes.append(
                        {
                            "name": f"Mechanism Top Bar {ci + 1}",
                            "box_in": (cl, cards_top, cw, 0.06),
                            "fill_cfg": palette["accent_bar_1"] if ci % 2 == 0 else palette["accent_bar_2"],
                            "border_cfg": None,
                            "prst": "rect",
                            "anchor": "ctr",
                            "inset_in": (0.0, 0.0, 0.0, 0.0),
                            "runs_paragraphs": [],
                        }
                    )
                    styled_boxes.append(
                        {
                            "name": f"Mechanism Card {ci + 1}",
                            "box_in": (cl, round(cards_top + 0.06, 3), cw, round(cards_h - 0.06, 3)),
                            "fill_cfg": palette["card_fill"],
                            "border_cfg": palette["border"],
                            "border_pt": 0.65,
                            "prst": "roundRect",
                            "anchor": "t",
                            "inset_in": (0.14, 0.10, 0.12, 0.08),
                            "runs_paragraphs": card_paras,
                        }
                    )
                    ph_usage.append(
                        {
                            "idx": None,
                            "binding": "theme_linked_content",
                            "role": "body",
                            "type": "THEME_MECHANISM_CARD",
                            "font_pt": b_pt,
                            "no_autofit_written": True,
                            "box_in": [cl, cards_top, cw, cards_h],
                        }
                    )

        # --- CASE C: Figure + KPI Cards (no table) ---
        elif has_fig and fig_img_path and fig_img_path.exists() and has_metrics:
            for bp in body_phs_info:
                remove_ph_idxs.add(bp["idx"])
            cur_top = work_top
            cur_h = work_h
            if bullets:
                strip_h = 0.62
                joined_ctx = "   |   ".join(bullets[:3])
                ctx_pt, _, _ = lib.fit_font_size([joined_ctx], content_w - 0.3, strip_h - 0.1, template_pt=12.0, min_pt=10.5)
                styled_boxes.append(
                    {
                        "name": "Context Setup Bar",
                        "box_in": (round(content_l, 3), round(cur_top, 3), round(content_w, 3), strip_h),
                        "fill_cfg": palette["card_fill"],
                        "border_cfg": palette["border"],
                        "border_pt": 0.6,
                        "prst": "roundRect",
                        "anchor": "ctr",
                        "inset_in": (0.14, 0.05, 0.14, 0.05),
                        "runs_paragraphs": [[{"text": joined_ctx, "font_pt": ctx_pt, "bold": False, "scheme_color": palette["body_text_scheme"], "latin_sub": latin_body_sub, "ea_font": ea_font}]],
                    }
                )
                cur_top = round(cur_top + strip_h + 0.14, 3)
                cur_h = max(1.6, work_bottom - cur_top)
            fig_w = round(content_w * 0.62, 3)
            kpi_l = round(content_l + fig_w + 0.26, 3)
            kpi_w = round(content_w - fig_w - 0.26, 3)
            cap_h = 0.36
            box = _compute_aspect_fit_box(fig_img_path, content_l, cur_top, fig_w, max(1.0, cur_h - cap_h))
            cap_label = _format_figure_caption_label(fig, frec)
            cap_top = round(min(cur_top + cur_h - cap_h, box["top_in"] + box["height_in"] + 0.05), 3)
            box["caption_label"] = cap_label
            box["binding"] = "theme_linked_content"
            fig_placement = box
            picture_spec = {
                "fig_id": frec["id"],
                "img_path": str(fig_img_path),
                "box_in": (box["left_in"], box["top_in"], box["width_in"], box["height_in"]),
                "caption_box": {
                    "box_in": (round(content_l, 3), cap_top, fig_w, cap_h),
                    "text": cap_label,
                    "font_pt": 10.5,
                    "scheme_color": palette["body_text_scheme"],
                    "align": "ctr",
                    "latin_sub": latin_body_sub,
                    "ea_font": ea_font,
                },
            }
            _add_kpi_cards(kpi_l, cur_top, kpi_w, cur_h)

        # --- CASE D: Standard Placeholder Binding (Text-Only, Text+Figure Left/Right, Text+KPI Left/Right) ---
        else:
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

            # Populate real body placeholder (with safe full geometry materialization if resized!)
            if text_ph_info is not None and bullets:
                orig_l = text_ph_info["left_in"]
                orig_t = text_ph_info["top_in"]
                bw = text_ph_info["width_in"] or content_w
                bh = text_ph_info["height_in"] or work_h
                override_box: Optional[Tuple[float, float, float, float]] = None

                # Shrink height cleanly if takeaway banner occupies bottom
                if takeaway and (orig_t + bh) > work_bottom:
                    bh = max(1.4, round(work_bottom - orig_t, 3))
                    override_box = (orig_l, orig_t, bw, bh)

                if has_fig and fig_ph_info is None:
                    bw = round(bw * 0.48, 3)
                    override_box = (orig_l, orig_t, bw, bh)
                    changes.append(f"Slide {sno}: narrowed single body placeholder with full materialized geometry to fit figure.")
                elif has_metrics and not has_fig:
                    bw = round(content_w * 0.58, 3)
                    override_box = (orig_l, orig_t, bw, bh)

                body_tpl_cap = min(float(text_ph_info["default_font_pt"]), 17.5 if not is_4_3 else 15.5)
                if chosen_title_pt is not None:
                    body_tpl_cap = min(body_tpl_cap, max(lib.FONT_MIN_PT["body"], chosen_title_pt - 7.0))
                b_pt, b_ov, b_hint = lib.fit_font_size(
                    bullets, bw, bh, template_pt=body_tpl_cap, min_pt=lib.FONT_MIN_PT["body"], is_bullet=True
                )
                if b_ov and len(bullets) >= 3:
                    sep = "；" if lib.contains_cjk("".join(bullets)) else "; "
                    merged = bullets[:-2] + [f"{bullets[-2]}{sep}{bullets[-1]}"]
                    m_pt, m_ov, m_hint = lib.fit_font_size(
                        merged, bw, bh, template_pt=body_tpl_cap, min_pt=lib.FONT_MIN_PT["body"], is_bullet=True
                    )
                    if not m_ov or m_pt > b_pt:
                        bullets = merged
                        b_pt, b_ov, b_hint = m_pt, m_ov, m_hint
                        changes.append(f"Slide {sno}: merged last two same-level bullets to fit body placeholder.")

                ph_specs.append(
                    {
                        "name": text_ph_info.get("name", "Content"),
                        "type": text_ph_info["type"],
                        "idx": text_ph_info["idx"],
                        "idx_explicit": text_ph_info.get("idx_explicit", True),
                        "paragraphs": bullets,
                        "font_pt": b_pt,
                        "latin_sub": latin_body_sub,
                        "ea_font": ea_font,
                        "is_bullet": True,
                        "bold": False,
                        "leadin_scheme": palette["leadin_scheme"],
                        "override_box_in": override_box,
                    }
                )
                ph_usage.append(
                    {
                        "idx": text_ph_info["idx"],
                        "binding": "placeholder",
                        "role": "body",
                        "type": text_ph_info["type"],
                        "font_pt": b_pt,
                        "template_default_pt": text_ph_info["default_font_pt"],
                        "no_autofit_written": True,
                        "box_in": [orig_l, orig_t, bw, bh],
                    }
                )
                if b_ov:
                    overflows.append({"slide_no": sno, "element": "body", "code": "OVERFLOW", "hint": b_hint})
            elif text_ph_info is None and bullets:
                bw = round(content_w * (0.48 if has_fig else (0.58 if has_metrics else 1.0)), 3)
                b_pt, b_ov, b_hint = lib.fit_font_size(bullets, bw, work_h, template_pt=16.5, min_pt=12.0, is_bullet=True)
                paras_b = []
                for bt in bullets:
                    ld, rst = lib.split_bold_leadin(bt)
                    if ld:
                        paras_b.append([
                            {"text": "• " + ld + " ", "font_pt": b_pt, "bold": True, "scheme_color": palette["leadin_scheme"], "space_after_pt": 7.0, "latin_sub": latin_body_sub, "ea_font": ea_font},
                            {"text": rst, "font_pt": b_pt, "bold": False, "scheme_color": palette["body_text_scheme"], "latin_sub": latin_body_sub, "ea_font": ea_font},
                        ])
                    else:
                        paras_b.append([{"text": "• " + bt, "font_pt": b_pt, "bold": False, "scheme_color": palette["body_text_scheme"], "space_after_pt": 7.0, "latin_sub": latin_body_sub, "ea_font": ea_font}])
                styled_boxes.append(
                    {
                        "name": "Fallback Body Content",
                        "box_in": (round(content_l, 3), round(work_top, 3), bw, round(work_h, 3)),
                        "fill_cfg": None,
                        "border_cfg": None,
                        "prst": "rect",
                        "anchor": "t",
                        "inset_in": (0.08, 0.06, 0.08, 0.06),
                        "runs_paragraphs": paras_b,
                    }
                )
                ph_usage.append(
                    {
                        "idx": None,
                        "binding": "theme_linked_content",
                        "role": "body",
                        "type": "ADDED_BODY_TEXTBOX",
                        "fallback_reason": "layout_lacks_body_placeholder",
                        "font_pt": b_pt,
                        "no_autofit_written": True,
                        "box_in": [round(content_l, 3), round(work_top, 3), bw, round(work_h, 3)],
                    }
                )
                if b_ov:
                    overflows.append({"slide_no": sno, "element": "body", "code": "OVERFLOW", "hint": b_hint})

            if has_metrics and not has_fig:
                for bp in body_phs_info:
                    if text_ph_info is None or bp["idx"] != text_ph_info["idx"]:
                        remove_ph_idxs.add(bp["idx"])
                kpi_l = round(content_l + content_w * 0.61, 3)
                kpi_w = round(content_w * 0.39, 3)
                _add_kpi_cards(kpi_l, work_top, kpi_w, work_h)

            if has_fig and fig_img_path and fig_img_path.exists():
                cap_h = 0.38
                if fig_ph_info is not None:
                    remove_ph_idxs.add(fig_ph_info["idx"])
                    box_l, box_t = fig_ph_info["left_in"], fig_ph_info["top_in"]
                    box_w = fig_ph_info["width_in"] or (content_w * 0.48)
                    box_h = min(fig_ph_info["height_in"] or work_h, work_bottom - box_t)
                elif text_ph_info is not None:
                    orig_w = text_ph_info["width_in"] or content_w
                    box_l = round(text_ph_info["left_in"] + orig_w * 0.51, 3)
                    box_t = text_ph_info["top_in"]
                    box_w = round(orig_w * 0.49, 3)
                    box_h = min(text_ph_info["height_in"] or work_h, work_bottom - box_t)
                else:
                    box_l, box_t, box_w, box_h = round(content_l + content_w * 0.51, 3), work_top, round(content_w * 0.49, 3), work_h

                # Center picture vertically inside the full right safe box!
                box = _compute_aspect_fit_box(fig_img_path, box_l, box_t, box_w, max(1.0, box_h - cap_h))
                cap_label = _format_figure_caption_label(fig, frec)
                cap_top = round(min(box_t + box_h - cap_h, box["top_in"] + box["height_in"] + 0.05), 3)
                box["caption_label"] = cap_label
                # Honest reporting: we removed the empty placeholder shape and placed an aspect-fit picture!
                box["binding"] = "content_zone_picture"
                box["replaced_placeholder_idx"] = fig_ph_info["idx"] if fig_ph_info else None
                fig_placement = box
                picture_spec = {
                    "fig_id": frec["id"],
                    "img_path": str(fig_img_path),
                    "box_in": (box["left_in"], box["top_in"], box["width_in"], box["height_in"]),
                    "caption_box": {
                        "box_in": (round(box_l, 3), cap_top, round(box_w, 3), cap_h),
                        "text": cap_label,
                        "font_pt": 10.5,
                        "scheme_color": palette["body_text_scheme"],
                        "align": "ctr",
                        "latin_sub": latin_body_sub,
                        "ea_font": ea_font,
                    },
                }

            # Mark any unused body placeholders for clean removal
            used_ph_idxs = {p["idx"] for p in ph_specs}
            for bp in body_phs_info:
                if bp["idx"] not in used_ph_idxs:
                    remove_ph_idxs.add(bp["idx"])

    # 4. Source citation footer (preserve existing conference/institution footer text!)
    cite_str = _format_source_citation(sl, figures_map, tables_map, spans_map)
    if cite_str and role != "title":
        if footer_ph_info is not None:
            existing_ft = str(footer_ph_info.get("existing_text") or "").strip()
            final_ft = f"{existing_ft}  |  {cite_str}" if (existing_ft and cite_str not in existing_ft) else cite_str
            ft_pt = max(lib.FONT_MIN_PT["footnote"], min(10.5, footer_ph_info["default_font_pt"]))
            ph_specs.append(
                {
                    "name": footer_ph_info.get("name", "Footer"),
                    "type": "FOOTER",
                    "idx": footer_ph_info["idx"],
                    "idx_explicit": footer_ph_info.get("idx_explicit", True),
                    "paragraphs": [final_ft],
                    "font_pt": ft_pt,
                    "latin_sub": latin_body_sub,
                    "ea_font": ea_font,
                    "is_bullet": False,
                    "bold": False,
                    "override_box_in": None,
                }
            )
            ph_usage.append(
                {
                    "idx": footer_ph_info["idx"],
                    "binding": "placeholder",
                    "role": "footnote",
                    "type": "FOOTER",
                    "font_pt": ft_pt,
                    "template_default_pt": footer_ph_info["default_font_pt"],
                    "no_autofit_written": True,
                    "preserved_template_footer": bool(existing_ft),
                    "box_in": [
                        footer_ph_info["left_in"],
                        footer_ph_info["top_in"],
                        footer_ph_info["width_in"] or (slide_w - 1.5),
                        footer_ph_info["height_in"] or 0.36,
                    ],
                }
            )
        else:
            tb_box = (round(content_l, 3), round(max(0.2, slide_h - 0.40), 3), round(max(3.0, content_w - 0.6), 3), 0.32)
            footnote_box_spec = {
                "box_in": tb_box,
                "text": cite_str,
                "font_pt": lib.FONT_MIN_PT["footnote"],
                "scheme_color": palette["body_text_scheme"],
                "latin_sub": latin_body_sub,
                "ea_font": ea_font,
            }
            added_footnote_box = True
            ph_usage.append(
                {
                    "idx": None,
                    "binding": "theme_linked_content",
                    "role": "footnote",
                    "type": "ADDED_FOOTNOTE_TEXTBOX",
                    "fallback_reason": "layout_lacks_footer_placeholder",
                    "font_pt": lib.FONT_MIN_PT["footnote"],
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
                "idx_explicit": sldnum_ph_info.get("idx_explicit", True),
                "paragraphs": [str(sno)],
                "font_pt": lib.FONT_MIN_PT["footnote"],
                "latin_sub": latin_body_sub,
                "ea_font": ea_font,
                "is_bullet": False,
                "bold": False,
                "override_box_in": None,
            }
        )

    notes_str = _format_speaker_notes(sl.get("notes"), spans_map)

    slide_spec = {
        "layout_part": layout_info.get("layout_part", ""),
        "layout_info": layout_info,
        "placeholders": ph_specs,
        "remove_ph_idxs": sorted(remove_ph_idxs),
        "styled_boxes": styled_boxes,
        "native_table": native_table_spec,
        "picture": picture_spec,
        "footnote_box": footnote_box_spec,
        "notes_text": notes_str,
    }
    report = {
        "slide_index": sno,
        "role": role,
        "covers": sl.get("covers") or [role],
        "plan_status": sl["plan_status"],
        "layout_index": layout_info["layout_index"],
        "master_index": layout_info.get("master_index", 0),
        "layout_name": layout_info["name"],
        "is_dark_bg": bool(layout_info.get("is_dark_bg", False)),
        "placeholders_used": ph_usage,
        "figure_placement": fig_placement,
        "has_native_table": bool(native_table_spec),
        "kpi_card_count": len(metrics),
        "has_takeaway": bool(takeaway),
        "added_footnote_textbox": added_footnote_box,
        "overflows": overflows,
        "final_bullets": bullets,
    }
    return slide_spec, report


def _apply_slide_spec_pptx(slide: Any, spec: Dict[str, Any], template_map: Dict[str, Any]) -> None:
    """Apply unified slide_spec to a python-pptx Slide (preserving master inheritance & zero cy='0')."""
    from pptx.util import Inches

    lo_info = spec["layout_info"]
    ph_info_by_idx = {p["idx"]: p for p in lo_info["placeholders"]}

    # 1. Remove unused placeholders cleanly
    for r_idx in spec.get("remove_ph_idxs") or []:
        rem_ph = _get_placeholder_by_idx(slide, r_idx)
        if rem_ph is not None:
            try:
                rem_ph._element.getparent().remove(rem_ph._element)
            except Exception:
                pass

    # 2. Populate placeholders (NEVER mutate width alone without materializing all 4 coords!)
    for ph_item in spec["placeholders"]:
        ph_type = ph_item["type"]
        ph_idx = ph_item["idx"]
        t_ph = _get_placeholder_by_idx(slide, ph_idx, ph_type=ph_type)
        if t_ph is not None and t_ph.has_text_frame:
            if ph_item.get("override_box_in") is not None:
                lx, ty, wx, hy = ph_item["override_box_in"]
                # Explicitly materialize ALL 4 coords so python-pptx NEVER emits cy="0"!
                t_ph.left = Inches(lx)
                t_ph.top = Inches(ty)
                t_ph.width = Inches(max(0.5, wx))
                t_ph.height = Inches(max(0.3, hy))
            _write_text_to_frame(
                t_ph.text_frame,
                ph_item["paragraphs"],
                ph_item["font_pt"],
                ph_item["latin_sub"],
                ph_item["ea_font"],
                is_bullet=bool(ph_item.get("is_bullet", False)),
                bold=bool(ph_item.get("bold", False)),
                leadin_scheme=ph_item.get("leadin_scheme"),
            )
        elif ph_type in ("FOOTER", "SLIDE_NUMBER"):
            lib.instantiate_footer_or_sldnum_placeholder(
                slide=slide,
                ph_type=ph_type,
                ph_idx=ph_idx,
                name=ph_item["name"],
                text=ph_item["paragraphs"][0] if ph_item["paragraphs"] else "",
                font_pt=ph_item["font_pt"],
                latin_sub=ph_item["latin_sub"],
                ea_font=ph_item["ea_font"],
            )

    # 3. Styled boxes (eyebrow, cover highlights, KPI cards, mechanism cards, takeaway bar)
    for sb in spec.get("styled_boxes") or []:
        _add_styled_box_pptx(
            slide=slide,
            name=sb["name"],
            box_in=sb["box_in"],
            runs_paragraphs=sb["runs_paragraphs"],
            fill_cfg=sb.get("fill_cfg"),
            border_cfg=sb.get("border_cfg"),
            border_pt=float(sb.get("border_pt", 0.75)),
            prst=sb.get("prst", "roundRect"),
            anchor=sb.get("anchor", "ctr"),
            inset_in=sb.get("inset_in", (0.14, 0.08, 0.12, 0.08)),
        )

    # 4. Native editable table
    if spec.get("native_table"):
        nt = spec["native_table"]
        _add_native_table_pptx(
            slide=slide,
            name=nt["name"],
            box_in=nt["box_in"],
            headers=nt["headers"],
            rows=nt["rows"],
            col_widths_in=nt["col_widths_in"],
            highlight_row_idx=nt.get("highlight_row_idx"),
            font_pt=float(nt["font_pt"]),
            latin_sub=nt.get("latin_sub"),
            ea_font=nt.get("ea_font"),
            palette=nt["palette"],
        )
        if nt.get("caption_box"):
            cb = nt["caption_box"]
            lx, ty, wx, hy = cb["box_in"]
            tb = slide.shapes.add_textbox(Inches(lx), Inches(ty), Inches(wx), Inches(hy))
            tb.name = cb.get("name", "Table Caption")
            _write_text_to_frame(
                tb.text_frame,
                [cb["text"]],
                float(cb["font_pt"]),
                cb.get("latin_sub"),
                cb.get("ea_font"),
                bold=bool(cb.get("bold", False)),
                scheme_color=cb.get("scheme_color"),
            )

    # 5. Picture + caption
    if spec.get("picture"):
        pic = spec["picture"]
        img_path = Path(pic["img_path"])
        if img_path.exists():
            lx, ty, wx, hy = pic["box_in"]
            p_shp = slide.shapes.add_picture(str(img_path), Inches(lx), Inches(ty), width=Inches(wx), height=Inches(hy))
            p_shp.name = f"Figure {pic['fig_id']}"
            if pic.get("caption_box"):
                cb = pic["caption_box"]
                cl, ct, cw, ch = cb["box_in"]
                ctb = slide.shapes.add_textbox(Inches(cl), Inches(ct), Inches(cw), Inches(ch))
                ctb.name = f"Figure Caption {pic['fig_id']}"
                _write_text_to_frame(
                    ctb.text_frame,
                    [cb["text"]],
                    float(cb["font_pt"]),
                    cb.get("latin_sub"),
                    cb.get("ea_font"),
                    scheme_color=cb.get("scheme_color"),
                    align=cb.get("align"),
                )

    # 6. Fallback footnote textbox (only when template layout genuinely lacks FOOTER placeholder)
    if spec.get("footnote_box"):
        fb = spec["footnote_box"]
        fl, ft, fw, fh = fb["box_in"]
        ftb = slide.shapes.add_textbox(Inches(fl), Inches(ft), Inches(fw), Inches(fh))
        ftb.name = "Source Footnote"
        _write_text_to_frame(
            ftb.text_frame,
            [fb["text"]],
            float(fb["font_pt"]),
            fb.get("latin_sub"),
            fb.get("ea_font"),
            scheme_color=fb.get("scheme_color"),
        )

    # 7. Speaker notes
    if spec.get("notes_text"):
        ns = slide.notes_slide
        if ns and ns.notes_text_frame:
            ns.notes_text_frame.text = spec["notes_text"]


# ---------------------------------------------------------------------------
# Expanded Evidence Map & Accurate Before/After Diff
# ---------------------------------------------------------------------------


def _build_expanded_evidence_map(
    case_id: str,
    paper_file: str,
    slides: List[Dict[str, Any]],
    spans_map: Dict[str, Dict[str, Any]],
    figures_map: Dict[str, Dict[str, Any]],
    tables_map: Dict[str, Dict[str, Any]],
    readback_slides: Optional[List[Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    """Expand EVERY span_id (preserving source_file, source_page, quote) + actual visible readback."""
    rb_by_idx = {r["slide_index"]: r for r in (readback_slides or [])}
    ev_slides: List[Dict[str, Any]] = []
    for sl in slides:
        sno = sl["slide_no"]
        rb = rb_by_idx.get(sno) or {}
        ev_list = [lib.expand_span(sid, spans_map) for sid in (sl.get("evidence") or [])]

        fig_out = None
        if sl.get("figure") and sl["figure"].get("id") in figures_map:
            frec = figures_map[sl["figure"]["id"]]
            fig_out = {
                "id": frec["id"],
                "panel": sl["figure"].get("panel"),
                "panel_crop_mode": frec.get("panel_crop_mode", "full_figure"),
                "source_file": frec.get("source_file", paper_file),
                "source_page": frec["source_page"],
                "caption": frec["caption"],
                "crop_confidence": frec["confidence"],
                "crop_path": frec["crop_path"],
            }
            if frec.get("caption_span_id") and frec["caption_span_id"] in spans_map:
                fig_out["caption_span"] = lib.expand_span(frec["caption_span_id"], spans_map)

        table_out = None
        if sl.get("table"):
            t = sl["table"]
            tid = t.get("id")
            trec = tables_map.get(tid) if tid else None
            table_out = {
                "id": tid,
                "source_file": (trec or {}).get("source_file", paper_file),
                "source_page": (trec or {}).get("source_page") or t.get("source_page"),
                "headers": t.get("headers") or [],
                "row_count": len(t.get("rows") or []),
            }

        nums_out: List[Dict[str, Any]] = []
        for nobj in sl.get("numbers") or []:
            item: Dict[str, Any] = {"value": str(nobj.get("value", ""))}
            for opt_k in ("attribution", "value_kind", "method", "condition"):
                if nobj.get(opt_k):
                    item[opt_k] = nobj[opt_k]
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
                    "source_file": trec.get("source_file", paper_file),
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
                        trec = tables_map.get(inp["table"]) or {}
                        einp["table_ref"] = {
                            "table": inp["table"],
                            "row": inp.get("row"),
                            "col": inp.get("col"),
                            "source_file": trec.get("source_file", paper_file),
                            "source_page": trec.get("source_page"),
                        }
                    exp_inputs.append(einp)
                item["derivation"] = {"op": deriv.get("op"), "inputs": exp_inputs}
            nums_out.append(item)

        bqa_out: List[Dict[str, Any]] = []
        notes = sl.get("notes") if isinstance(sl.get("notes"), dict) else {}
        for qa in notes.get("backup_qa") or []:
            qentry: Dict[str, Any] = {"q": str(qa.get("q") or "")}
            if qa.get("a") or qa.get("answer"):
                qentry["answer"] = str(qa.get("a") or qa.get("answer"))
            if qa.get("span_id"):
                qentry["evidence"] = lib.expand_span(qa["span_id"], spans_map)
            bqa_out.append(qentry)

        claims_out: List[Dict[str, Any]] = []
        for cobj in sl.get("claims") or []:
            if not isinstance(cobj, dict):
                continue
            cc = dict(cobj)
            sref = str(cc.get("source_ref") or "").strip()
            if sref and sref in spans_map:
                cc["source_evidence"] = lib.expand_span(sref, spans_map)
            elif sref and sref in tables_map:
                trec = tables_map[sref]
                cc["source_evidence"] = {
                    "table_id": sref,
                    "source_file": trec.get("source_file", paper_file),
                    "source_page": trec.get("source_page"),
                    "caption": trec.get("caption", ""),
                }
            claims_out.append(cc)

        ev_slides.append(
            {
                "slide_index": sno,
                "role": sl["role"],
                "covers": sl.get("covers") or [sl["role"]],
                "plan_status": sl["plan_status"],
                "claim_title": rb.get("title") or sl.get("rendered_title") or sl["claim_title"],
                "visible_claims": claims_out,
                "evidence": ev_list,
                "figure": fig_out,
                "table": table_out,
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


def _slide_content_signature(inv_slide: Dict[str, Any]) -> Tuple[Any, ...]:
    els = tuple(
        (
            str(el.get("shape_type") or ""),
            str(el.get("name") or ""),
            tuple(el.get("box_in") or ()),
            str(el.get("full_text") or el.get("text_preview") or "").strip(),
            str(el.get("image_sha") or el.get("image_target") or ""),
            tuple(tuple(str(c) for c in r) for r in (el.get("table_rows") or [])),
        )
        for el in (inv_slide.get("elements") or [])
    )
    return (
        str(inv_slide.get("layout_name") or "").strip(),
        str(inv_slide.get("title") or "").strip(),
        str(inv_slide.get("notes_full") or inv_slide.get("notes_preview") or "").strip(),
        els,
    )


def _compute_before_after_diff(
    before_inv: Dict[str, Any],
    actual_after_inv: Dict[str, Any],
    planned_slides: List[Dict[str, Any]],
) -> Dict[str, Any]:
    """Compute accurate diff by stable slide_id: distinguishes unchanged / modified_in_place / added / deleted."""
    before_slides = before_inv.get("slides") or []
    after_slides = actual_after_inv.get("slides") or []
    before_by_id = {str(s.get("slide_id")): s for s in before_slides if s.get("slide_id")}
    after_by_id = {str(s.get("slide_id")): s for s in after_slides if s.get("slide_id")}

    diffs: List[Dict[str, Any]] = []
    seen_before_ids: Set[str] = set()

    for a in after_slides:
        aid = str(a.get("slide_id") or "")
        a_idx = a["slide_index"]
        pl = planned_slides[a_idx - 1] if (1 <= a_idx <= len(planned_slides)) else {}
        if aid and aid in before_by_id:
            seen_before_ids.add(aid)
            b = before_by_id[aid]
            is_same = _slide_content_signature(b) == _slide_content_signature(a)
            diffs.append(
                {
                    "slide_index": a_idx,
                    "slide_id": aid,
                    "before_slide_index": b["slide_index"],
                    "action": "unchanged" if is_same else "modified_in_place",
                    "before_title": b.get("title", ""),
                    "after_title": a.get("title", ""),
                    "before_layout": b.get("layout_name", ""),
                    "after_layout": a.get("layout_name", ""),
                    "before_elements_count": len(b.get("elements") or []),
                    "after_elements_count": len(a.get("elements") or []),
                    "role": pl.get("role"),
                }
            )
        else:
            diffs.append(
                {
                    "slide_index": a_idx,
                    "slide_id": aid,
                    "action": "added",
                    "after_title": a.get("title", ""),
                    "after_layout": a.get("layout_name", ""),
                    "after_elements_count": len(a.get("elements") or []),
                    "role": pl.get("role"),
                }
            )

    for b in before_slides:
        bid = str(b.get("slide_id") or "")
        if bid and bid not in seen_before_ids:
            diffs.append(
                {
                    "slide_index": None,
                    "slide_id": bid,
                    "before_slide_index": b["slide_index"],
                    "action": "deleted",
                    "before_title": b.get("title", ""),
                    "before_layout": b.get("layout_name", ""),
                }
            )

    return {
        "starting_deck_file": before_inv.get("starting_deck_file"),
        "before_slide_count": before_inv.get("slide_count", 0),
        "after_slide_count": actual_after_inv.get("slide_count", 0),
        "unchanged_count": sum(1 for d in diffs if d["action"] == "unchanged"),
        "modified_count": sum(1 for d in diffs if d["action"] == "modified_in_place"),
        "added_count": sum(1 for d in diffs if d["action"] == "added"),
        "deleted_count": sum(1 for d in diffs if d["action"] == "deleted"),
        "slides": diffs,
    }


def _resolve_starting_deck_edit_plan(
    slides: List[Dict[str, Any]],
    starting_deck_map: Dict[str, Any],
    explicit_delete_ids: Optional[Set[str]] = None,
) -> List[Tuple[str, Optional[str], Dict[str, Any]]]:
    """Map each target slide to (edit_action: 'keep'|'modify'|'add', source_slide_id, slide_dict)."""
    orig_slides = starting_deck_map.get("slides") or []
    orig_by_id = {str(s["slide_id"]): s for s in orig_slides if s.get("slide_id")}
    orig_by_idx = {int(s["slide_index"]): s for s in orig_slides}
    del_ids: Set[str] = set(explicit_delete_ids or set())
    for sl in slides:
        for did in sl.get("_explicit_delete_ids") or []:
            del_ids.add(str(did))

    has_explicit_targeting = any(
        sl.get("action") in ("keep", "modify", "add") or sl.get("source_slide_id") or sl.get("source_slide_index")
        for sl in slides
    )

    surviving_orig = [s for s in orig_slides if str(s.get("slide_id") or "") not in del_ids]

    plan_ops: List[Tuple[str, Optional[str], Dict[str, Any]]] = []
    for i, sl in enumerate(slides):
        if has_explicit_targeting:
            act = str(sl.get("action") or "").strip().lower()
            src_id = str(sl.get("source_slide_id") or "").strip()
            if not src_id and sl.get("source_slide_index"):
                sidx = int(sl["source_slide_index"])
                if sidx in orig_by_idx:
                    src_id = str(orig_by_idx[sidx]["slide_id"])
            if act == "keep" and src_id in orig_by_id:
                plan_ops.append(("keep", src_id, sl))
            elif act == "add" or not src_id or src_id not in orig_by_id:
                plan_ops.append(("add", None, sl))
            else:
                plan_ops.append(("modify", src_id, sl))
        else:
            if i < len(surviving_orig):
                src_id = str(surviving_orig[i]["slide_id"])
                plan_ops.append(("modify", src_id, sl))
            else:
                plan_ops.append(("add", None, sl))
    return plan_ops


def _is_probable_logo_picture(shape: Any, slide_w_in: float, slide_h_in: float) -> bool:
    """Protect small corner/header/footer logos when inserting content figures during edit_starting_deck."""
    try:
        w_in = float(shape.width) / lib.EMU_PER_INCH
        h_in = float(shape.height) / lib.EMU_PER_INCH
        t_in = float(shape.top) / lib.EMU_PER_INCH
        name_low = str(shape.name or "").lower()
        if any(k in name_low for k in ("logo", "brand", "emblem", "watermark", "badge", "icon")):
            return True
        if w_in <= slide_w_in * 0.20 and h_in <= slide_h_in * 0.16:
            if t_in < slide_h_in * 0.18 or (t_in + h_in) > slide_h_in * 0.82:
                return True
    except Exception:
        pass
    return False


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------


def main() -> None:
    defaults = lib.default_paths()
    parser = argparse.ArgumentParser(description="Validate plan and build/edit PPTX from template or starting deck.")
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

    if not (work_dir / "clock.json").exists():
        import time as _t
        lib.atomic_write_json(work_dir / "clock.json", {"start_epoch": _t.time()})

    spans_map = lib.load_spans(work_dir)
    tables_map = lib.read_json(work_dir / "tables.json", {})
    figures_list = lib.read_json(work_dir / "figures.json", [])
    figures_map = {f["id"]: f for f in figures_list}
    starting_deck_map = lib.read_json(work_dir / "starting_deck_map.json")

    slides, changes = merge_and_validate_plans(
        work_dir=work_dir,
        meta=meta,
        spans_map=spans_map,
        figures_map=figures_map,
        tables_map=tables_map,
        template_map=template_map,
        starting_deck_map=starting_deck_map,
    )

    font_info = env_info.get("fonts") or lib.discover_fonts()
    ea_font = font_info.get("cjk_font")
    masters_list = template_map.get("masters") or []
    master_font_cache: Dict[int, Tuple[Optional[str], Optional[str]]] = {}
    font_substitutions: List[Dict[str, Any]] = []
    recorded_sub_keys: Set[Tuple[str, Optional[str], Optional[str]]] = set()

    def _fonts_for_layout(lo_info: Dict[str, Any]) -> Tuple[Optional[str], Optional[str]]:
        m_idx = int(lo_info.get("master_index", 0) or 0)
        if m_idx in master_font_cache:
            return master_font_cache[m_idx]
        m_theme = (masters_list[m_idx].get("theme") if 0 <= m_idx < len(masters_list) else None) or (template_map.get("theme") or {})
        mj = m_theme.get("major_latin")
        mn = m_theme.get("minor_latin")
        t_sub, t_subbed, t_ok = lib.resolve_latin_font(mj, font_info)
        b_sub, b_subbed, b_ok = lib.resolve_latin_font(mn, font_info)
        if t_subbed and t_sub and ("title", mj, t_sub) not in recorded_sub_keys:
            recorded_sub_keys.add(("title", mj, t_sub))
            changes.append(f"Font substitution (master {m_idx} title): {mj} -> {t_sub} (metric_compatible={t_ok})")
            font_substitutions.append({"master_index": m_idx, "role": "title", "from": mj, "to": t_sub, "metric_compatible": t_ok})
        if b_subbed and b_sub and ("body", mn, b_sub) not in recorded_sub_keys:
            recorded_sub_keys.add(("body", mn, b_sub))
            changes.append(f"Font substitution (master {m_idx} body): {mn} -> {b_sub} (metric_compatible={b_ok})")
            font_substitutions.append({"master_index": m_idx, "role": "body", "from": mn, "to": b_sub, "metric_compatible": b_ok})
        master_font_cache[m_idx] = (t_sub, b_sub)
        return t_sub, b_sub

    # Pre-resolve default master 0 fonts so font_substitutions is populated even for keep-only decks
    latin_title_sub, latin_body_sub = _fonts_for_layout({"master_index": 0})
    if ea_font:
        changes.append(f"Explicit East Asian CJK font set on CJK runs: {ea_font}")

    task_mode = meta.get("task_mode") or "create_from_template"
    starting_deck_path = Path(starting_deck_map["starting_deck_path"]) if starting_deck_map and starting_deck_map.get("starting_deck_path") else None
    template_path = Path(template_map["template_path"])

    # Only edit starting deck in-place when task_mode == 'edit_starting_deck'!
    # In 'adapt_to_template' mode, we build cleanly on template_path (never mixing layout_index of two packages!).
    edit_mode = bool(task_mode == "edit_starting_deck" and starting_deck_path and starting_deck_path.exists())

    layout_by_name = {lo["name"].lower(): lo for lo in template_map["layouts"]}
    layout_by_part = {lo["layout_part"]: lo for lo in template_map["layouts"]}
    slide_reports: List[Dict[str, Any]] = []
    pptx_name = meta["contract"]["pptx_filename"]
    pptx_out = output_dir / pptx_name
    pptx_out.parent.mkdir(parents=True, exist_ok=True)
    use_python_pptx = lib.has_python_pptx()

    def _pick_layout(sl: Dict[str, Any], orig_slide: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
        if orig_slide is not None:
            lp = orig_slide.get("layout_part") or ""
            ln = (orig_slide.get("layout_name") or "").lower()
            if lp in layout_by_part:
                return layout_by_part[lp]
            if ln in layout_by_name:
                return layout_by_name[ln]
        has_fig = bool(sl.get("figure") and sl["figure"].get("id") in figures_map)
        has_tbl = bool(sl.get("table") and sl["table"].get("headers"))
        # For wide figures (>=1.8) or native tables, 1-content layout is cleaner; for standard square/tall figure, 2-content layout shines
        want_two_col = False
        if has_fig and not has_tbl and not sl.get("metrics"):
            frec = figures_map[sl["figure"]["id"]]
            ip = work_dir / frec["crop_path"]
            if ip.exists():
                iw, ih = lib.read_png_size(ip)
                if (iw / max(1.0, float(ih))) < 1.8:
                    want_two_col = True
        return select_layout_info(template_map, sl["role"], want_two_col, sl.get("layout", "auto"))

    if edit_mode and starting_deck_map:
        assert starting_deck_path is not None
        orig_by_id = {str(s["slide_id"]): s for s in (starting_deck_map.get("slides") or []) if s.get("slide_id")}
        edit_ops = _resolve_starting_deck_edit_plan(slides, starting_deck_map)

        # Build unified specs for BOTH stdlib and python-pptx targeted editing
        stdlib_specs: List[Dict[str, Any]] = []
        for act, src_id, sl in edit_ops:
            orig_s = orig_by_id.get(src_id) if src_id else None
            lo_info = _pick_layout(sl, orig_s if act in ("keep", "modify") else None)
            if act == "keep" and orig_s is not None:
                sl["rendered_title"] = orig_s.get("title", "")
                sl["final_bullets"] = []
                stdlib_specs.append({"edit_action": "keep", "source_slide_id": src_id, "layout_part": lo_info.get("layout_part", ""), "placeholders": []})
                slide_reports.append(
                    {
                        "slide_index": sl["slide_no"],
                        "role": sl["role"],
                        "covers": sl.get("covers") or [sl["role"]],
                        "plan_status": "KEEP_UNCHANGED",
                        "layout_index": lo_info["layout_index"],
                        "layout_name": lo_info["name"],
                        "placeholders_used": [],
                        "figure_placement": None,
                        "overflows": [],
                        "final_bullets": [],
                    }
                )
            else:
                lt_sub, lb_sub = _fonts_for_layout(lo_info)
                spec, rep = _plan_slide_visuals(
                    layout_info=lo_info,
                    sl=sl,
                    work_dir=work_dir,
                    template_map=template_map,
                    figures_map=figures_map,
                    tables_map=tables_map,
                    spans_map=spans_map,
                    paper_meta=meta.get("paper") or {},
                    latin_title_sub=lt_sub,
                    latin_body_sub=lb_sub,
                    ea_font=ea_font,
                    changes=changes,
                )
                spec["edit_action"] = act
                spec["source_slide_id"] = src_id
                sl["final_bullets"] = rep["final_bullets"]
                stdlib_specs.append(spec)
                slide_reports.append(rep)

        if not use_python_pptx:
            changes.append("OOXML backend: pure Python stdlib fallback (zipfile + ElementTree; targeted stable-ID edit).")
            lib.build_pptx_stdlib(
                source_zip_path=starting_deck_path,
                pptx_out=pptx_out,
                slides_spec=stdlib_specs,
                edit_mode=True,
                changes=changes,
            )
        else:
            prs = lib.open_pptx_or_potx(starting_deck_path)
            slide_w_in = float(template_map["slide_width_in"])
            slide_h_in = float(template_map["slide_height_in"])
            sld_id_lst = prs.slides._sldIdLst
            # Map existing slide_id -> (sldId element, python-pptx Slide)
            orig_id_to_slide: Dict[str, Any] = {}
            orig_id_to_el: Dict[str, Any] = {}
            for sld_el, sld_obj in zip(list(sld_id_lst), list(prs.slides)):
                sid_s = str(sld_el.id)
                orig_id_to_slide[sid_s] = sld_obj
                orig_id_to_el[sid_s] = sld_el

            kept_ids: Set[str] = set()
            final_sld_els: List[Any] = []

            for spec in stdlib_specs:
                act = spec["edit_action"]
                src_id = str(spec.get("source_slide_id") or "")
                if act == "keep" and src_id in orig_id_to_slide:
                    kept_ids.add(src_id)
                    final_sld_els.append(orig_id_to_el[src_id])
                elif act == "modify" and src_id in orig_id_to_slide:
                    kept_ids.add(src_id)
                    slide = orig_id_to_slide[src_id]
                    # If inserting a new figure, remove ONLY non-logo content pictures!
                    if spec.get("picture"):
                        for shp in list(slide.shapes):
                            if not shp.is_placeholder and str(shp.shape_type).startswith("PICTURE"):
                                if not _is_probable_logo_picture(shp, slide_w_in, slide_h_in):
                                    shp._element.getparent().remove(shp._element)
                    _apply_slide_spec_pptx(slide, spec, template_map)
                    final_sld_els.append(orig_id_to_el[src_id])
                else:
                    lo_obj = lib.get_python_pptx_layout(prs, spec["layout_info"])
                    new_slide = prs.slides.add_slide(lo_obj)
                    _apply_slide_spec_pptx(new_slide, spec, template_map)
                    final_sld_els.append(sld_id_lst[-1])

            # Delete omitted original slides cleanly (drop rels + remove sldId)
            deleted_cnt = 0
            for sid_s, sld_el in list(orig_id_to_el.items()):
                if sid_s not in kept_ids:
                    prs.part.drop_rel(sld_el.rId)
                    sld_id_lst.remove(sld_el)
                    deleted_cnt += 1
            if deleted_cnt:
                changes.append(f"Deleted {deleted_cnt} targeted slide(s) from starting deck.")

            # Reorder remaining + added slides to exact target sequence
            for el in list(sld_id_lst):
                sld_id_lst.remove(el)
            for el in final_sld_els:
                sld_id_lst.append(el)

            lib.atomic_save_pptx(prs, pptx_out)

        actual_after = lib.inspect_starting_deck(pptx_out)
        diff_obj = _compute_before_after_diff(starting_deck_map, actual_after, slides)
        lib.atomic_write_json(output_dir / "before_after_diff.json", diff_obj)
        changes.append(
            f"Targeted edit of starting deck ({starting_deck_path.name}): "
            f"{diff_obj['unchanged_count']} unchanged, {diff_obj['modified_count']} modified, "
            f"{diff_obj['added_count']} added, {diff_obj['deleted_count']} deleted."
        )
    else:
        # create_from_template or adapt_to_template (always uses template_path layouts cleanly!)
        specs_all: List[Dict[str, Any]] = []
        for sl in slides:
            lo_info = _pick_layout(sl)
            lt_sub, lb_sub = _fonts_for_layout(lo_info)
            spec, rep = _plan_slide_visuals(
                layout_info=lo_info,
                sl=sl,
                work_dir=work_dir,
                template_map=template_map,
                figures_map=figures_map,
                tables_map=tables_map,
                spans_map=spans_map,
                paper_meta=meta.get("paper") or {},
                latin_title_sub=lt_sub,
                latin_body_sub=lb_sub,
                ea_font=ea_font,
                changes=changes,
            )
            sl["final_bullets"] = rep["final_bullets"]
            specs_all.append(spec)
            slide_reports.append(rep)

        if not use_python_pptx:
            changes.append("OOXML backend: pure Python stdlib fallback (zipfile + ElementTree; full native table & theme support).")
            lib.build_pptx_stdlib(
                source_zip_path=template_path,
                pptx_out=pptx_out,
                slides_spec=specs_all,
                edit_mode=False,
                changes=changes,
            )
        else:
            prs = lib.open_pptx_or_potx(template_path)
            removed = lib.delete_all_slides_clean(prs)
            if removed:
                changes.append(f"Deleted {removed} template sample slide(s) cleanly (sldId + rels).")
            for spec in specs_all:
                lo_obj = lib.get_python_pptx_layout(prs, spec["layout_info"])
                slide = prs.slides.add_slide(lo_obj)
                _apply_slide_spec_pptx(slide, spec, template_map)
            lib.atomic_save_pptx(prs, pptx_out)

        if task_mode == "adapt_to_template" and starting_deck_map:
            # Explicit cross-package adaptation diff: NEVER match unrelated numeric slide_ids across packages!
            actual_after = lib.inspect_starting_deck(pptx_out)
            orig_slides = starting_deck_map.get("slides") or []
            orig_by_id = {str(s["slide_id"]): s for s in orig_slides if s.get("slide_id")}
            orig_by_idx = {int(s["slide_index"]): s for s in orig_slides}
            adapt_diffs: List[Dict[str, Any]] = []
            mapped_orig_ids: Set[str] = set()
            for a in actual_after.get("slides") or []:
                a_idx = a["slide_index"]
                pl = slides[a_idx - 1] if (1 <= a_idx <= len(slides)) else {}
                src_id = str(pl.get("source_slide_id") or "").strip()
                src_idx = pl.get("source_slide_index")
                orig_s = orig_by_id.get(src_id) if src_id else (orig_by_idx.get(int(src_idx)) if isinstance(src_idx, int) else None)
                if orig_s is not None:
                    mapped_orig_ids.add(str(orig_s.get("slide_id") or ""))
                adapt_diffs.append(
                    {
                        "slide_index": a_idx,
                        "new_slide_id": str(a.get("slide_id") or ""),
                        "source_slide_id": str(orig_s.get("slide_id") or "") if orig_s else None,
                        "source_slide_index": orig_s.get("slide_index") if orig_s else None,
                        "action": "adapted_to_template" if orig_s else "added_in_target_template",
                        "before_title": orig_s.get("title", "") if orig_s else "",
                        "after_title": a.get("title", ""),
                        "before_layout": orig_s.get("layout_name", "") if orig_s else "",
                        "after_layout": a.get("layout_name", ""),
                        "role": pl.get("role"),
                    }
                )
            for b in orig_slides:
                bid = str(b.get("slide_id") or "")
                if bid and bid not in mapped_orig_ids:
                    adapt_diffs.append(
                        {
                            "slide_index": None,
                            "source_slide_id": bid,
                            "source_slide_index": b.get("slide_index"),
                            "action": "dropped_during_adaptation",
                            "before_title": b.get("title", ""),
                            "before_layout": b.get("layout_name", ""),
                        }
                    )
            diff_obj = {
                "mode": "adapt_to_template",
                "starting_deck_file": starting_deck_map.get("starting_deck_file"),
                "target_template": template_map["template_file"],
                "before_slide_count": starting_deck_map.get("slide_count", 0),
                "after_slide_count": actual_after.get("slide_count", 0),
                "unchanged_count": 0,
                "adapted_count": sum(1 for d in adapt_diffs if d["action"] == "adapted_to_template"),
                "added_count": sum(1 for d in adapt_diffs if d["action"] == "added_in_target_template"),
                "deleted_count": sum(1 for d in adapt_diffs if d["action"] == "dropped_during_adaptation"),
                "slides": adapt_diffs,
            }
            lib.atomic_write_json(output_dir / "before_after_diff.json", diff_obj)
            changes.append(f"Adapted starting deck to target template ({template_map['template_file']}) without mixing layout indices.")

    # Clear stale rendered PDF/PNG previews from previous builds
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

    # Post-save readback from the ACTUAL PPTX file on disk!
    readback_slides = lib.read_back_pptx_slides(pptx_out)

    all_overflows: List[Dict[str, Any]] = []
    for rep in slide_reports:
        for ov in rep["overflows"]:
            all_overflows.append(ov)

    layout_report = {
        "case_id": meta["case_id"],
        "build_id": build_id,
        "task_mode": task_mode,
        "pptx_file": pptx_name,
        "template_file": template_map["template_file"],
        "edit_mode": edit_mode,
        "slide_size_in": [template_map["slide_width_in"], template_map["slide_height_in"]],
        "is_4_3": template_map.get("is_4_3", False),
        "is_dark_bg": template_map.get("is_dark_bg", False),
        "master_count": template_map.get("master_count", 1),
        "font_substitutions": font_substitutions,
        "cjk_font": ea_font,
        "overflow_count": len(all_overflows),
        "overflows": all_overflows,
        "slides": slide_reports,
    }
    lib.atomic_write_json(output_dir / "layout_report.json", layout_report)

    evidence_map = _build_expanded_evidence_map(
        case_id=meta["case_id"],
        paper_file=meta["paper"]["file"],
        slides=slides,
        spans_map=spans_map,
        figures_map=figures_map,
        tables_map=tables_map,
        readback_slides=readback_slides,
    )
    evidence_map["build_id"] = build_id
    lib.atomic_write_json(output_dir / "evidence_map.json", evidence_map)

    pending_nos = [sl["slide_no"] for sl in slides if sl["plan_status"] == "PLAN_PENDING"]
    deck_state = {
        "case_id": meta["case_id"],
        "build_id": build_id,
        "task_mode": task_mode,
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
