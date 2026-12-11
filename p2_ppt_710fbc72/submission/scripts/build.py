#!/usr/bin/env python3
"""Command 2: Full-deck template adaptation & migration builder.

Supports Mode A (lossless full-deck migration 1..N), Mode B (paper-to-template),
and Mode C (hybrid migrate + verify). Dual backend: python-pptx with automatic
fallback to pure-stdlib OOXML (zero Pillow dependency).
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import uuid
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from template_ooxml import (
    A_NS,
    ALLOWED_ROLES,
    P_NS,
    apply_scheme_fill_lxml,
    apply_scheme_font_color_lxml,
    apply_scheme_line_lxml,
    atomic_save_pptx,
    atomic_write_json,
    build_pptx_stdlib,
    compute_table_col_widths,
    contains_cjk,
    default_paths,
    delete_all_slides_clean,
    emit_error,
    emit_ok,
    enforce_no_autofit,
    expand_span,
    fit_font_size,
    fit_image_in_box,
    get_python_pptx_layout,
    has_python_pptx,
    instantiate_footer_or_sldnum_placeholder,
    is_raw_filename_caption,
    load_policy,
    load_spans,
    materialize_placeholder_geom,
    open_pptx_or_potx,
    read_image_size,
    read_json,
    serialize_contract_result,
    set_run_fonts,
    split_bold_leadin,
)


def _part_sort_key(p: Path) -> Tuple[int, str]:
    m = re.search(r"(\d+)", p.stem)
    return (int(m.group(1)) if m else 999999, p.name)


def _format_notes_value(raw_notes: Any) -> str:
    """Format DeepSeek dict-structured speaker notes cleanly without ever emitting raw str(dict)."""
    if raw_notes is None:
        return ""
    if isinstance(raw_notes, str):
        return raw_notes.strip()
    if isinstance(raw_notes, list):
        return "\n".join(_format_notes_value(x) for x in raw_notes if _format_notes_value(x)).strip()
    if isinstance(raw_notes, dict):
        # Preferred readable speaking order
        order = ("opening", "transition", "emphasis", "key_points", "explanation", "conditions_and_limits", "takeaway", "backup_qa", "qa")
        parts: List[str] = []
        seen: set = set()
        for k in order:
            if k in raw_notes and raw_notes[k]:
                seen.add(k)
                val_s = _format_notes_value(raw_notes[k])
                if val_s:
                    parts.append(val_s)
        for k, v in raw_notes.items():
            if k in seen or not v:
                continue
            val_s = _format_notes_value(v)
            if val_s:
                parts.append(val_s)
        return "\n".join(parts).strip()
    return str(raw_notes).strip()


def _load_plan(work_dir: Path, explicit_path: Optional[str]) -> Tuple[Dict[str, Any], Path]:
    if explicit_path:
        p = Path(explicit_path)
        if not p.exists():
            emit_error("PLAN_SCHEMA", f"Plan file not found: {p}", path=str(p))
        return read_json(p, {}), p

    main_p = work_dir / "adapt_plan.json"
    story_p = work_dir / "storyline.json"
    part_files = sorted(work_dir.glob("part*.json"), key=_part_sort_key)

    split_exists = story_p.exists() or bool(part_files)
    use_split = False
    if split_exists:
        if not main_p.exists():
            use_split = True
        else:
            split_mtime = max([story_p.stat().st_mtime if story_p.exists() else 0.0] + [pf.stat().st_mtime for pf in part_files])
            if split_mtime > main_p.stat().st_mtime:
                use_split = True

    if use_split:
        merged: Dict[str, Any] = read_json(story_p, {}) if story_p.exists() else {}
        slides = list(merged.get("slides") or [])
        for pf in part_files:
            pdata = read_json(pf, {})
            if isinstance(pdata, list):
                slides.extend(pdata)
            elif isinstance(pdata, dict):
                slides.extend(pdata.get("slides") or [])
                for k in ("backup_qa", "footer_text", "short_title", "mode", "uncertainty"):
                    if k in pdata and k not in merged:
                        merged[k] = pdata[k]
        merged["slides"] = slides
        return merged, (story_p if story_p.exists() else part_files[0])

    if main_p.exists():
        return read_json(main_p, {}), main_p

    alt_p = work_dir / "plan.json"
    if alt_p.exists():
        return read_json(alt_p, {}), alt_p

    emit_error("PLAN_SCHEMA", "No /app/work/adapt_plan.json found. Write adapt_plan.json before running build.py.", path=str(main_p))
    raise SystemExit(1)


def _to_int_or_none(v: Any) -> Optional[int]:
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, int):
        return v
    if isinstance(v, float) and v.is_integer():
        return int(v)
    if isinstance(v, str) and re.fullmatch(r"\s*-?\d+\s*", v):
        return int(v.strip())
    return None


def _normalize_plan(
    raw_plan: Dict[str, Any],
    mode: str,
    source_deck: Optional[Dict[str, Any]],
    figures_by_id: Dict[str, Dict[str, Any]],
    tables_by_id: Dict[str, Dict[str, Any]],
    paper_meta: Dict[str, Any],
) -> Tuple[Dict[str, Any], List[str]]:
    """Tolerantly normalize plan fields and collect all errors in one batch."""
    errors: List[str] = []
    if not isinstance(raw_plan, dict):
        return {}, ["plan root must be a JSON object"]

    plan = dict(raw_plan)
    raw_slides = plan.get("slides")
    if not isinstance(raw_slides, list) or not raw_slides:
        return plan, ["plan.slides must be a non-empty array"]

    src_slides_by_idx: Dict[int, Dict[str, Any]] = {}
    if source_deck and isinstance(source_deck.get("slides"), list):
        for s in source_deck["slides"]:
            src_slides_by_idx[int(s["slide_index"])] = s

    norm_slides: List[Dict[str, Any]] = []
    for i, raw_sl in enumerate(raw_slides, start=1):
        if not isinstance(raw_sl, dict):
            errors.append(f"slide[{i}]: must be an object")
            continue
        sl = dict(raw_sl)
        sl["slide_index"] = i

        # Normalize role
        role = str(sl.get("role") or ("title" if i == 1 else "content")).strip().lower()
        if role not in ALLOWED_ROLES:
            role = "content"
        sl["role"] = role

        # Covers list (for short talks / multi-role slides)
        covers = sl.get("covers")
        if isinstance(covers, str):
            sl["covers"] = [covers.strip().lower()] if covers.strip() else []
        elif isinstance(covers, list):
            sl["covers"] = [str(c).strip().lower() for c in covers if str(c).strip()]
        else:
            sl["covers"] = []

        # Layout index & source slide index
        sl["layout_index"] = _to_int_or_none(sl.get("layout_index"))
        sl["master_index"] = _to_int_or_none(sl.get("master_index"))
        src_idx = _to_int_or_none(sl.get("source_slide_index"))
        if src_idx is None and mode in ("migrate", "hybrid") and i in src_slides_by_idx:
            src_idx = i
        sl["source_slide_index"] = src_idx
        src_sl = src_slides_by_idx.get(src_idx) if src_idx is not None else None

        # Title & subtitle
        title = str(sl.get("title") or "").strip()
        if not title and src_sl:
            title = str(src_sl.get("title") or "").strip()
        if not title and i == 1 and paper_meta.get("inferred_title"):
            title = str(paper_meta["inferred_title"]).strip()
        if not title:
            errors.append(f"slide[{i}]: missing non-empty title")
        sl["title"] = title

        subtitle = str(sl.get("subtitle") or "").strip()
        if not subtitle and i == 1:
            if src_sl and src_sl.get("subtitle"):
                subtitle = str(src_sl["subtitle"]).strip()
            elif paper_meta:
                auth = str(paper_meta.get("authors") or "").strip()
                aff = str(paper_meta.get("affiliations") or "").strip()
                yr = str(paper_meta.get("year") or "").strip()
                parts = [p for p in (auth, aff) if p]
                if yr and yr not in " ".join(parts):
                    parts.append(yr)
                subtitle = "\n".join(parts)
        sl["subtitle"] = subtitle

        # Bullets & inline span_ids
        raw_bullets = sl.get("bullets")
        if raw_bullets is None and src_sl and not sl.get("drop_bullets"):
            raw_bullets = list(src_sl.get("bullets") or [])
        if isinstance(raw_bullets, str):
            raw_bullets = [ln.strip() for ln in raw_bullets.splitlines() if ln.strip()]
        bullets_out: List[str] = []
        collected_spans: List[str] = []
        if isinstance(raw_bullets, list):
            for b in raw_bullets:
                if isinstance(b, str) and b.strip():
                    bullets_out.append(b.strip())
                elif isinstance(b, dict):
                    bt = str(b.get("text") or b.get("claim") or "").strip()
                    if bt:
                        bullets_out.append(bt)
                    if b.get("span_id"):
                        collected_spans.append(str(b["span_id"]).strip())
                    for sp in b.get("span_ids") or []:
                        if str(sp).strip():
                            collected_spans.append(str(sp).strip())
        sl["bullets"] = bullets_out

        # Evidence span_ids
        raw_spans = sl.get("span_ids") or sl.get("evidence") or []
        if isinstance(raw_spans, str):
            raw_spans = [raw_spans]
        if isinstance(raw_spans, list):
            for sp in raw_spans:
                if isinstance(sp, str) and sp.strip():
                    collected_spans.append(sp.strip())
                elif isinstance(sp, dict) and sp.get("span_id"):
                    collected_spans.append(str(sp["span_id"]).strip())
        sl["span_ids"] = list(dict.fromkeys(collected_spans))

        # Figures normalization (accept figure:"F1", figures:{...}, figures:"F1", or figures:[...])
        raw_figs = sl.get("figures")
        if raw_figs is None and sl.get("figure") is not None:
            raw_figs = sl["figure"]
        if isinstance(raw_figs, (str, dict)):
            raw_figs = [raw_figs]
        if raw_figs is None and src_sl and src_sl.get("images") and not sl.get("drop_figures"):
            raw_figs = [{"id": im["id"], "caption": im.get("caption", "")} for im in src_sl["images"]]
        figs_out: List[Dict[str, Any]] = []
        if isinstance(raw_figs, list):
            for f in raw_figs:
                if isinstance(f, str) and f.strip():
                    fid = f.strip()
                    meta_f = figures_by_id.get(fid)
                    if not meta_f:
                        errors.append(f"slide[{i}]: unknown figure id '{fid}'")
                    else:
                        cap_s = str(meta_f.get("caption", "")).strip()
                        figs_out.append({
                            "id": fid,
                            "image_path": meta_f["image_path"],
                            "sha256": meta_f.get("sha256", ""),
                            "caption": "" if is_raw_filename_caption(cap_s) else cap_s,
                            "width_px": meta_f["width_px"],
                            "height_px": meta_f["height_px"],
                            "aspect_ratio": meta_f["aspect_ratio"],
                        })
                elif isinstance(f, dict):
                    fid = str(f.get("id") or f.get("figure_id") or "").strip()
                    meta_f = figures_by_id.get(fid) if fid else None
                    explicit_p = str(f.get("image_path") or "").strip()
                    if meta_f and explicit_p and Path(explicit_p).resolve() != Path(meta_f["image_path"]).resolve():
                        errors.append(f"slide[{i}]: figure '{fid}' image_path does not match extracted asset")
                        continue
                    img_p = explicit_p or (meta_f["image_path"] if meta_f else "")
                    if not img_p or not Path(img_p).exists():
                        errors.append(f"slide[{i}]: figure '{fid or img_p}' not found")
                    else:
                        w_px, h_px = read_image_size(Path(img_p))
                        if w_px <= 0 or h_px <= 0:
                            errors.append(f"slide[{i}]: figure '{fid or img_p}' has unreadable/corrupt image header")
                        else:
                            cap_s = str(f.get("caption") or (meta_f.get("caption", "") if meta_f else "")).strip()
                            figs_out.append(
                                {
                                    "id": fid or Path(img_p).stem,
                                    "image_path": img_p,
                                    "sha256": meta_f.get("sha256", "") if meta_f else "",
                                    "caption": "" if is_raw_filename_caption(cap_s) else cap_s,
                                    "width_px": w_px,
                                    "height_px": h_px,
                                    "aspect_ratio": round(w_px / max(1, h_px), 3),
                                }
                            )
        sl["figures"] = figs_out

        # Tables normalization (accept table:"T1", tables:{...}, tables:"T1", or tables:[...])
        raw_tbls = sl.get("tables")
        if raw_tbls is None and sl.get("table") is not None:
            raw_tbls = sl["table"]
        if isinstance(raw_tbls, (str, dict)):
            raw_tbls = [raw_tbls]
        if raw_tbls is None and src_sl and src_sl.get("tables") and not sl.get("drop_tables"):
            raw_tbls = [{"table_id": t["table_id"]} for t in src_sl["tables"]]
        tbls_out: List[Dict[str, Any]] = []
        if isinstance(raw_tbls, list):
            for tb in raw_tbls:
                if isinstance(tb, str) and tb.strip():
                    tid = tb.strip()
                    meta_t = tables_by_id.get(tid)
                    if not meta_t:
                        errors.append(f"slide[{i}]: unknown table_id '{tid}'")
                    else:
                        tbls_out.append({"table_id": tid, "headers": list(meta_t["headers"]), "rows": [list(r) for r in meta_t["rows"]], "highlight_row": None})
                elif isinstance(tb, dict):
                    tid = str(tb.get("table_id") or tb.get("id") or "").strip()
                    meta_t = tables_by_id.get(tid) if tid else None
                    headers = tb.get("headers") or (meta_t["headers"] if meta_t else [])
                    rows = tb.get("rows") if tb.get("rows") is not None else (meta_t["rows"] if meta_t else [])
                    if not headers or not isinstance(headers, list):
                        errors.append(f"slide[{i}]: table '{tid}' missing headers")
                    else:
                        tbls_out.append(
                            {
                                "table_id": tid or f"TBL_{i}_{len(tbls_out) + 1}",
                                "headers": [str(h) for h in headers],
                                "rows": [[str(c) for c in r] for r in (rows or [])],
                                "highlight_row": _to_int_or_none(tb.get("highlight_row")),
                            }
                        )
        # Preserve Mode A native source charts as editable native tables even when slide also has native tables
        if src_sl and src_sl.get("charts") and not any(t.get("from_chart") for t in tbls_out) and not sl.get("drop_tables"):
            for c_i, ch in enumerate(src_sl["charts"], start=1):
                cats = ch.get("categories") or []
                sers = ch.get("series") or []
                if sers:
                    ch_hdrs = [ch.get("title") or "Category"] + [s.get("name") or f"Series {k + 1}" for k, s in enumerate(sers)]
                    n_r = max([len(cats)] + [len(s.get("values") or []) for s in sers])
                    ch_rows = []
                    for r_i in range(n_r):
                        row = [cats[r_i] if r_i < len(cats) else f"Item {r_i + 1}"]
                        for s in sers:
                            vals = s.get("values") or []
                            row.append(vals[r_i] if r_i < len(vals) else "")
                        ch_rows.append(row)
                    tbls_out.append(
                        {
                            "table_id": f"MC{src_idx}_{c_i}",
                            "headers": ch_hdrs,
                            "rows": ch_rows,
                            "highlight_row": None,
                            "from_chart": True,
                        }
                    )
        sl["tables"] = tbls_out

        # Metrics KPI cards
        raw_metrics = sl.get("metrics") or []
        metrics_out: List[Dict[str, str]] = []
        if isinstance(raw_metrics, list):
            for m in raw_metrics[:4]:
                if isinstance(m, dict) and (m.get("value") is not None or m.get("label")):
                    metrics_out.append(
                        {
                            "label": str(m.get("label") or "").strip(),
                            "value": str(m.get("value") or "").strip(),
                            "delta": str(m.get("delta") or "").strip(),
                        }
                    )
        sl["metrics"] = metrics_out

        # Highlights (cover) & takeaway
        raw_hl = sl.get("highlights") or []
        sl["highlights"] = [str(x).strip() for x in raw_hl if str(x).strip()][:3] if isinstance(raw_hl, list) else []
        sl["takeaway"] = str(sl.get("takeaway") or "").strip()
        sl["eyebrow"] = str(sl.get("eyebrow") or "").strip()

        # Speaker notes (format dict/list cleanly — NEVER str(dict)! Auto-preserve in Mode A/C if omitted)
        raw_notes_val = sl.get("notes") if sl.get("notes") is not None else sl.get("speaker_notes")
        notes = _format_notes_value(raw_notes_val)
        if not notes and src_sl and src_sl.get("speaker_notes"):
            notes = str(src_sl["speaker_notes"]).strip()
        sl["notes"] = notes

        # Derivations & table_refs (tolerate single string table_refs or single dict derivation)
        raw_derivs = sl.get("derivations")
        if isinstance(raw_derivs, dict):
            raw_derivs = [raw_derivs]
        sl["derivations"] = raw_derivs if isinstance(raw_derivs, list) else []
        raw_trefs = sl.get("table_refs")
        if isinstance(raw_trefs, str):
            raw_trefs = [raw_trefs]
        sl["table_refs"] = [str(x).strip() for x in (raw_trefs or []) if str(x).strip()] if isinstance(raw_trefs, list) else []

        norm_slides.append(sl)

    plan["slides"] = norm_slides

    # Backup QA normalization
    bqa_out: List[Dict[str, Any]] = []
    for item in plan.get("backup_qa") or []:
        if isinstance(item, dict):
            sids = [str(s).strip() for s in (item.get("span_ids") or []) if str(s).strip()]
            if item.get("span_id"):
                sids.append(str(item["span_id"]).strip())
            bqa_out.append(
                {
                    "question": str(item.get("question") or "").strip(),
                    "answer": str(item.get("answer") or "").strip(),
                    "span_ids": list(dict.fromkeys(sids)),
                }
            )
    plan["backup_qa"] = bqa_out
    return plan, errors


def _select_layout(
    sl: Dict[str, Any],
    tpl_contract: Dict[str, Any],
) -> Dict[str, Any]:
    layouts = tpl_contract.get("layouts") or []
    rec = tpl_contract.get("recommended_layouts") or {}

    # 1. Explicit layout_index (global) or master_index + layout_name
    l_idx = sl.get("layout_index")
    m_idx = sl.get("master_index")
    l_name = str(sl.get("layout_name") or "").strip()

    if l_name:
        for lay in layouts:
            if lay["name"].lower() == l_name.lower() and (m_idx is None or lay["master_index"] == m_idx):
                return lay
    if l_idx is not None and 0 <= l_idx < len(layouts):
        return layouts[l_idx]
    if m_idx is not None:
        m_lays = [l for l in layouts if l["master_index"] == m_idx]
        if m_lays:
            want_kind = "title_cover" if sl["role"] == "title" else "title_and_content"
            for l in m_lays:
                if l["kind"] == want_kind:
                    return l
            return m_lays[0]

    # 2. Semantic selection by role
    role = sl["role"]
    if role == "title":
        idx = rec.get("title")
    elif role == "section":
        idx = rec.get("section")
    elif len(sl.get("figures") or []) >= 2:
        idx = rec.get("two_content")
    else:
        idx = rec.get("content")
    if not layouts:
        raise ValueError("TEMPLATE_INVALID: template contains 0 slideLayouts")
    if idx is not None and 0 <= idx < len(layouts):
        return layouts[idx]
    return layouts[0]


def _title_collides_with_decorations(title_box: Dict[str, float], decorations: List[Dict[str, Any]]) -> bool:
    for d in decorations:
        b = d["box_in"]
        x1 = max(title_box["left"], b["left"])
        y1 = max(title_box["top"], b["top"])
        x2 = min(title_box["left"] + title_box["width"], b["left"] + b["width"])
        y2 = min(title_box["top"] + title_box["height"], b["top"] + b["height"])
        if x2 > x1 and y2 > y1 and (x2 - x1) * (y2 - y1) > 0.005:
            return True
    return False


def _compute_slide_render_spec(
    sl: Dict[str, Any],
    layout_info: Dict[str, Any],
    tpl_contract: Dict[str, Any],
    policy: Dict[str, Any],
    footer_text: str,
    constraints: Dict[str, Any],
    max_slides_budget: Optional[int],
    total_slides: int,
) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    """Compute exact geometry, typography, theme scheme roles, and adaptation_report entry for one slide."""
    slide_w = tpl_contract["slide_size_in"]["width"]
    slide_h = tpl_contract["slide_size_in"]["height"]
    canvas_class = tpl_contract["slide_size_in"]["canvas_class"]
    c_pol = (policy.get("canvases") or {}).get(canvas_class) or {}
    t_pol = c_pol.get("title_pt") or {"cover_min": 28.0, "cover_max": 36.0, "content_min": 22.0, "content_target": 26.0}
    b_pol = c_pol.get("body_pt") or {"min": 13.0, "floor_hard": 12.0, "target": 16.0}
    tb_pol = c_pol.get("table_pt") or {"min": 11.5, "floor_hard": 11.0, "target": 13.0}

    palette = layout_info["palette_roles"]
    # Use this layout's OWN master font_resolution so heterogeneous multi-master templates keep their own fonts!
    font_res = layout_info.get("font_resolution") or tpl_contract["font_resolution"]
    latin_font = font_res["resolved_minor_latin"] if sl["role"] != "title" else font_res["resolved_major_latin"]
    cjk_font = font_res["cjk_font"]

    placeholders = layout_info.get("placeholders") or []
    decorations = layout_info.get("decorations") or []
    safe_title = dict(layout_info["safe_title_box_in"])
    safe_content = dict(layout_info["safe_content_box_in"])
    safe_bottom = round(safe_content["top"] + safe_content["height"], 3)

    is_cover = sl["role"] == "title"
    title_ph = next((p for p in placeholders if p["type"] in ("ctrTitle", "title")), None)
    sub_ph = next((p for p in placeholders if p["type"] == "subTitle"), None)
    body_ph = next((p for p in placeholders if p["type"] in ("body", "obj")), None)
    ftr_ph = next((p for p in placeholders if p["type"] == "ftr"), None)
    num_ph = next((p for p in placeholders if p["type"] == "sldNum"), None)

    overflow_action = "none"
    max_img_dist = 0.0

    # --- Title placement (preserve live master/layout inheritance when clean!) ---
    title_text = sl["title"]
    if title_ph and title_ph.get("box_in"):
        ph_box = dict(title_ph["box_in"])
        collides = _title_collides_with_decorations(ph_box, decorations)
        use_box = safe_title if collides else ph_box
        t_target = float(t_pol.get("cover_max" if is_cover else "content_target", 34.0 if is_cover else 26.0))
        t_min = float(t_pol.get("cover_min" if is_cover else "content_min", 26.0 if is_cover else 22.0))
        title_pt, t_fits = fit_font_size([title_text], use_box["width"], use_box["height"], t_target, t_min, is_bullet=False, line_spacing=1.15)
        box_override = None
        if collides:
            box_override = safe_title
        elif not t_fits:
            # Expand height gently while keeping top anchored cleanly
            extra_h = min(1.35 if not is_cover else 2.2, use_box["height"] + 0.30)
            box_override = {"left": use_box["left"], "top": use_box["top"], "width": use_box["width"], "height": round(extra_h, 3)}
            title_pt, _ = fit_font_size([title_text], box_override["width"], box_override["height"], title_pt, t_min, is_bullet=False, line_spacing=1.12)
            # Push safe_content below expanded title while NEVER piercing safe_bottom (footer/canvas bound)!
            new_c_top = box_override["top"] + box_override["height"] + 0.12
            if new_c_top > safe_content["top"]:
                safe_content["top"] = round(min(new_c_top, max(safe_content["top"], safe_bottom - 0.6)), 3)
                safe_content["height"] = round(max(0.5, safe_bottom - safe_content["top"]), 3)
        title_spec = {
            "use_placeholder": True,
            "ph_type": title_ph["type"],
            "ph_idx": title_ph["idx"],
            "text": title_text,
            "font_pt": title_pt,
            "box": box_override or ph_box,
            "box_override": box_override,
        }
    else:
        t_target = float(t_pol.get("cover_max" if is_cover else "content_target", 32.0 if is_cover else 26.0))
        t_min = float(t_pol.get("cover_min" if is_cover else "content_min", 24.0 if is_cover else 22.0))
        title_pt, _ = fit_font_size([title_text], safe_title["width"], safe_title["height"], t_target, t_min, is_bullet=False)
        title_spec = {
            "use_placeholder": False,
            "ph_type": "title",
            "ph_idx": None,
            "text": title_text,
            "font_pt": title_pt,
            "box": safe_title,
            "box_override": safe_title,
        }

    eyebrow_spec = None
    subtitle_spec = None
    cards_spec: List[Dict[str, Any]] = []
    body_spec = None
    tables_spec: List[Dict[str, Any]] = []
    figures_spec: List[Dict[str, Any]] = []
    takeaway_spec = None
    chosen_body_pt = float(b_pol.get("target", 16.0))

    # --- Cover Slide Layout ---
    if is_cover:
        eyebrow_txt = sl.get("eyebrow") or ""
        if not eyebrow_txt and constraints.get("audience"):
            dur_str = f" · {constraints['target_seconds']}s" if constraints.get("target_seconds") else ""
            eyebrow_txt = f"{constraints['audience']}{dur_str}"
        if eyebrow_txt:
            eb_top = max(0.30, title_spec["box"]["top"] - 0.42)
            # Ensure eyebrow does not collide with top decorations
            for d in decorations:
                if d["zone"] in ("top_bar", "top_left", "top_right"):
                    if eb_top < d["box_in"]["top"] + d["box_in"]["height"] + 0.08:
                        eb_top = d["box_in"]["top"] + d["box_in"]["height"] + 0.08
            if eb_top + 0.32 <= title_spec["box"]["top"] - 0.04:
                eyebrow_spec = {
                    "text": eyebrow_txt,
                    "font_pt": 12.5,
                    "box": {"left": title_spec["box"]["left"], "top": round(eb_top, 3), "width": round(min(title_spec["box"]["width"], slide_w - 1.5), 3), "height": 0.32},
                }

        sub_lines = [ln.strip() for ln in (sl.get("subtitle") or "").splitlines() if ln.strip()]
        cover_extra_bullets: List[str] = []
        if not sub_lines and sl.get("bullets"):
            sub_lines = sl["bullets"][:2]
            cover_extra_bullets = sl["bullets"][2:]
        elif sub_lines and sl.get("bullets"):
            # NEVER silently drop cover bullets when subtitle is also present!
            cover_extra_bullets = list(sl["bullets"])
        if sub_lines:
            if sub_ph and sub_ph.get("box_in"):
                sbox = dict(sub_ph["box_in"])
                sub_collides = _title_collides_with_decorations(sbox, decorations)
                if sub_collides:
                    sbox = {"left": safe_content["left"], "top": round(title_spec["box"]["top"] + title_spec["box"]["height"] + 0.18, 3), "width": safe_content["width"], "height": 1.15}
                sub_pt, _ = fit_font_size(sub_lines, sbox["width"], sbox["height"], 17.0, 13.0, is_bullet=False)
                subtitle_spec = {
                    "use_placeholder": True,
                    "ph_type": sub_ph["type"],
                    "ph_idx": sub_ph["idx"],
                    "lines": sub_lines,
                    "font_pt": sub_pt,
                    "box": sbox,
                    "box_override": sbox if sub_collides else None,
                }
            else:
                sbox = {"left": safe_content["left"], "top": round(title_spec["box"]["top"] + title_spec["box"]["height"] + 0.22, 3), "width": safe_content["width"], "height": 1.15}
                sub_pt, _ = fit_font_size(sub_lines, sbox["width"], sbox["height"], 17.0, 13.0, is_bullet=False)
                subtitle_spec = {
                    "use_placeholder": False,
                    "ph_type": "subTitle",
                    "ph_idx": None,
                    "lines": sub_lines,
                    "font_pt": sub_pt,
                    "box": sbox,
                    "box_override": sbox,
                }
            chosen_body_pt = subtitle_spec["font_pt"]

        # Preserve ALL cover-slide figures, tables, and extra bullets!
        if cover_extra_bullets and not sl.get("highlights"):
            # Place extra cover bullets cleanly below subtitle (clamping subtitle height if tall)
            if subtitle_spec and (subtitle_spec["box"]["top"] + subtitle_spec["box"]["height"]) > (safe_content["top"] + safe_content["height"] - 1.35):
                new_h = max(0.80, round((safe_content["top"] + safe_content["height"] - 1.40) - subtitle_spec["box"]["top"], 3))
                subtitle_spec["box"] = dict(subtitle_spec["box"], height=new_h)
                subtitle_spec["box_override"] = subtitle_spec["box"]
            cb_top = round((subtitle_spec["box"]["top"] + subtitle_spec["box"]["height"] + 0.16) if subtitle_spec else (title_spec["box"]["top"] + title_spec["box"]["height"] + 0.22), 3)
            cb_h = round(max(0.85, (safe_content["top"] + safe_content["height"]) - cb_top - (1.2 if (sl.get("figures") or sl.get("tables")) else 0.08)), 3)
            cb_pt, _ = fit_font_size(cover_extra_bullets, safe_content["width"], cb_h, 14.0, 12.0, is_bullet=True)
            body_spec = {"use_placeholder": False, "ph_type": "body", "ph_idx": None, "lines": cover_extra_bullets, "font_pt": cb_pt, "box": {"left": safe_content["left"], "top": cb_top, "width": safe_content["width"], "height": cb_h}}

        # Preserve ALL cover-slide figures and tables if present (e.g. Mode A cover with images/tables)
        if sl.get("figures") or sl.get("tables"):
            cover_figs = sl.get("figures") or []
            cover_tbls = sl.get("tables") or []
            f_top = round((subtitle_spec["box"]["top"] + subtitle_spec["box"]["height"] + 0.16) if subtitle_spec else (title_spec["box"]["top"] + title_spec["box"]["height"] + 0.20), 3)
            f_h = round(max(0.8, (safe_content["top"] + safe_content["height"]) - f_top - 0.10), 3)
            items_n = len(cover_figs) + len(cover_tbls)
            gap_cf = 0.20
            col_cf = (safe_content["width"] - gap_cf * (items_n - 1)) / max(1, items_n)
            slot_i = 0
            for tbl_c in cover_tbls:
                tx_c = safe_content["left"] + slot_i * (col_cf + gap_cf)
                tables_spec.append({"table_id": tbl_c["table_id"], "box": {"left": round(tx_c, 3), "top": f_top, "width": round(col_cf, 3), "height": f_h}, "headers": tbl_c["headers"], "rows": tbl_c["rows"], "font_pt": float(tb_pol.get("floor_hard", 11.0)), "highlight_row": tbl_c.get("highlight_row")})
                slot_i += 1
            for fig in cover_figs:
                fx = safe_content["left"] + slot_i * (col_cf + gap_cf)
                img_fit = fit_image_in_box(fig["width_px"], fig["height_px"], {"left": fx, "top": f_top, "width": col_cf, "height": f_h})
                figures_spec.append({"id": fig["id"], "image_path": fig["image_path"], "box": img_fit, "caption": fig.get("caption", ""), "caption_box": None, "caption_pt": 10.5})
                slot_i += 1

        # Optional cover highlights strip at bottom of safe_content
        highlights = sl.get("highlights") or []
        if highlights and not figures_spec:
            # Ensure subtitle box doesn't crowd out the highlights strip on templates with tall subTitle placeholders
            if subtitle_spec and len(subtitle_spec["lines"]) <= 3:
                max_sub_bottom = (safe_content["top"] + safe_content["height"]) - 1.32
                cur_sub_bottom = subtitle_spec["box"]["top"] + subtitle_spec["box"]["height"]
                if cur_sub_bottom > max_sub_bottom:
                    new_sub_h = max(0.85, round(max_sub_bottom - subtitle_spec["box"]["top"], 3))
                    subtitle_spec["box"] = dict(subtitle_spec["box"], height=new_sub_h)
                    subtitle_spec["box_override"] = subtitle_spec["box"]
            hl_top = round(max(safe_content["top"], (subtitle_spec["box"]["top"] + subtitle_spec["box"]["height"] + 0.24) if subtitle_spec else (title_spec["box"]["top"] + title_spec["box"]["height"] + 0.35)), 3)
            hl_h = round(min(1.22, (safe_content["top"] + safe_content["height"]) - hl_top - 0.06), 3)
            if hl_h >= 0.72:
                n_hl = len(highlights)
                gap = 0.20
                cw = (safe_content["width"] - gap * (n_hl - 1)) / n_hl
                for idx_h, hl_txt in enumerate(highlights):
                    cx = safe_content["left"] + idx_h * (cw + gap)
                    h_pt, _ = fit_font_size([hl_txt], cw - 0.16, hl_h - 0.10, 13.5, 12.0, is_bullet=False)
                    cards_spec.append(
                        {
                            "name": f"CoverHighlight_{idx_h + 1}",
                            "box": {"left": round(cx + 0.07, 3), "top": hl_top, "width": round(cw - 0.07, 3), "height": hl_h},
                            "bar_box": {"left": round(cx, 3), "top": hl_top, "width": 0.07, "height": hl_h},
                            "bar_fill": palette["accent_bar_1"],
                            "fill_cfg": palette["card_fill"],
                            "border_cfg": palette["border"],
                            "lines": [hl_txt],
                            "font_pt": h_pt,
                            "text_scheme": palette["body_text_scheme"],
                            "leadin_scheme": palette["leadin_scheme"],
                        }
                    )

    # --- Content Slide Layout ---
    else:
        cur_top = safe_content["top"]
        cur_bottom = safe_content["top"] + safe_content["height"]
        cur_left = safe_content["left"]
        cur_width = safe_content["width"]

        # 1. Optional KPI metric cards row at top
        metrics = sl.get("metrics") or []
        if metrics:
            kpi_h = 0.96
            n_m = len(metrics)
            gap = 0.18
            cw = (cur_width - gap * (n_m - 1)) / n_m
            for idx_m, m in enumerate(metrics):
                cx = cur_left + idx_m * (cw + gap)
                val_line = m["value"] + (f" ({m['delta']})" if m.get("delta") else "")
                cards_spec.append(
                    {
                        "name": f"KPI_Card_{idx_m + 1}",
                        "box": {"left": round(cx, 3), "top": round(cur_top + 0.06, 3), "width": round(cw, 3), "height": round(kpi_h - 0.06, 3)},
                        "bar_box": {"left": round(cx, 3), "top": round(cur_top, 3), "width": round(cw, 3), "height": 0.06},
                        "bar_fill": palette["accent_bar_1"],
                        "fill_cfg": palette["card_fill"],
                        "border_cfg": palette["border"],
                        "lines": [val_line, m["label"]] if m.get("label") else [val_line],
                        "font_pt": 15.0 if len(val_line) <= 18 else 13.5,
                        "bold": True,
                        "text_scheme": palette["kpi_val_scheme"],
                        "align": "ctr",
                    }
                )
            cur_top = round(cur_top + kpi_h + 0.16, 3)

        # 2. Optional bottom Takeaway bar
        takeaway = sl.get("takeaway") or ""
        if takeaway:
            tk_h = 0.58
            if cur_bottom - cur_top >= 2.2:
                tk_top = round(cur_bottom - tk_h, 3)
                tk_pt, _ = fit_font_size([takeaway], cur_width - 0.25, tk_h, 13.5, 12.0, is_bullet=False)
                takeaway_spec = {
                    "text": takeaway,
                    "font_pt": tk_pt,
                    "bar_box": {"left": round(cur_left, 3), "top": tk_top, "width": 0.08, "height": tk_h},
                    "box": {"left": round(cur_left + 0.08, 3), "top": tk_top, "width": round(cur_width - 0.08, 3), "height": tk_h},
                }
                cur_bottom = round(tk_top - 0.14, 3)

        # Clamp work_box strictly inside [cur_top, cur_bottom] — NEVER exceed safe_bottom/footer!
        work_h = round(max(0.45, cur_bottom - cur_top), 3)
        if cur_top + work_h > cur_bottom:
            work_h = round(max(0.25, cur_bottom - cur_top), 3)
        work_box = {"left": round(cur_left, 3), "top": round(cur_top, 3), "width": round(cur_width, 3), "height": work_h}
        work_bottom = round(work_box["top"] + work_box["height"], 3)
        bullets = sl.get("bullets") or []
        tables = sl.get("tables") or []
        figures = sl.get("figures") or []

        b_target = min(float(b_pol.get("target", 16.0)), title_spec["font_pt"] - 6.0)
        b_target = max(float(b_pol.get("min", 13.0)), b_target)
        b_min = float(b_pol.get("floor_hard", 12.0))

        # Case A: Tables (supports multi-table + multi-figure grids + bullets, strictly clamped to work_bottom!)
        if tables:
            has_bullets = bool(bullets)
            has_figs = bool(figures)
            n_tbls = len(tables)
            if n_tbls >= 2 and not has_figs:
                row_h = round(work_box["height"] * (0.62 if has_bullets else 1.0), 3)
                gap_t = 0.20
                max_fit_t = min(n_tbls, 3)
                each_w = (work_box["width"] - gap_t * (max_fit_t - 1)) / max(1, max_fit_t)
                for ti_idx, tbl_item in enumerate(tables[:max_fit_t]):
                    tx_l = work_box["left"] + ti_idx * (each_w + gap_t)
                    t_box_i = {"left": round(tx_l, 3), "top": work_box["top"], "width": round(each_w, 3), "height": row_h}
                    t_pt_i = float(tb_pol.get("min", 11.5)) if (len(tbl_item["rows"]) >= 6 or len(tbl_item["headers"]) >= 5) else float(tb_pol.get("target", 12.5))
                    tables_spec.append({"table_id": tbl_item["table_id"], "box": t_box_i, "headers": tbl_item["headers"], "rows": tbl_item["rows"], "font_pt": t_pt_i, "highlight_row": tbl_item.get("highlight_row")})
                if has_bullets:
                    b_top = round(work_box["top"] + row_h + 0.12, 3)
                    b_h = round(max(0.40, work_bottom - b_top), 3)
                    b_box = {"left": work_box["left"], "top": b_top, "width": work_box["width"], "height": b_h}
                    b_pt, b_fits = fit_font_size(bullets, b_box["width"], b_box["height"], min(b_target, 14.5), b_min, is_bullet=True)
                    if not b_fits:
                        overflow_action = "split_page" if (max_slides_budget is None or total_slides < max_slides_budget) else "shorten"
                    chosen_body_pt = b_pt
                    body_spec = {"use_placeholder": False, "ph_type": "body", "ph_idx": None, "lines": bullets, "font_pt": b_pt, "box": b_box}
                else:
                    chosen_body_pt = tables_spec[0]["font_pt"]
            elif has_figs:
                # Mixed tables + figures: place tables on left stack & ALL fitting figures on right grid (strictly inside work_bottom!)
                row_h = round(work_box["height"] * (0.64 if has_bullets else 1.0), 3)
                t_left_w = round(work_box["width"] * 0.55, 3)
                f_area_left = round(work_box["left"] + work_box["width"] * 0.58, 3)
                f_area_w = round(work_box["width"] * 0.42, 3)

                # Place up to 2 stacked tables (or 3 if tall enough); overflow tables remain unplaced and flagged
                max_t_stack = 3 if row_h >= 3.2 else (2 if row_h >= 1.8 else 1)
                t_count_place = min(n_tbls, max_t_stack)
                t_gap = 0.10
                t_each_h = round((row_h - t_gap * (t_count_place - 1)) / max(1, t_count_place), 3)
                for ti_idx, tbl_item in enumerate(tables[:t_count_place]):
                    t_top_i = round(work_box["top"] + ti_idx * (t_each_h + t_gap), 3)
                    t_box_i = {"left": work_box["left"], "top": t_top_i, "width": t_left_w, "height": round(min(t_each_h, work_box["top"] + row_h - t_top_i), 3)}
                    t_pt_i = float(tb_pol.get("floor_hard", 11.0)) if t_count_place >= 2 else float(tb_pol.get("min", 11.5))
                    tables_spec.append({"table_id": tbl_item["table_id"], "box": t_box_i, "headers": tbl_item["headers"], "rows": tbl_item["rows"], "font_pt": t_pt_i, "highlight_row": tbl_item.get("highlight_row")})

                # Place up to 4 figures in a 1x1, 2x1 stack, or 2x2 grid inside right area
                n_figs_in = len(figures)
                if n_figs_in == 1:
                    f_cols, f_rows, max_f_place = 1, 1, 1
                elif n_figs_in == 2:
                    f_cols, f_rows, max_f_place = (1, 2, 2) if row_h >= 2.0 else (2, 1, 2)
                else:
                    f_cols, f_rows, max_f_place = (2, 2, 4) if (row_h >= 2.0 and f_area_w >= 2.6) else (2, 1, 2)
                fg_gap = 0.10
                cell_w = round((f_area_w - fg_gap * (f_cols - 1)) / f_cols, 3)
                cell_h = round((row_h - fg_gap * (f_rows - 1)) / f_rows, 3)
                for fi_idx, fig in enumerate(figures[:max_f_place]):
                    fc = fi_idx % f_cols
                    fr = fi_idx // f_cols
                    cx_f = round(f_area_left + fc * (cell_w + fg_gap), 3)
                    cy_f = round(work_box["top"] + fr * (cell_h + fg_gap), 3)
                    avail_fh = round(min(cell_h, work_box["top"] + row_h - cy_f), 3)
                    if avail_fh < 0.45 or cell_w < 0.60:
                        continue
                    cap_h = 0.28 if (fig.get("caption") and avail_fh >= 1.1) else 0.0
                    img_fit = fit_image_in_box(fig["width_px"], fig["height_px"], {"left": cx_f, "top": cy_f, "width": cell_w, "height": max(0.35, avail_fh - cap_h)})
                    figures_spec.append(
                        {
                            "id": fig["id"],
                            "image_path": fig["image_path"],
                            "box": img_fit,
                            "caption": fig.get("caption", "") if cap_h else "",
                            "caption_box": {"left": cx_f, "top": round(min(cy_f + avail_fh - cap_h, img_fit["top"] + img_fit["height"] + 0.03), 3), "width": cell_w, "height": cap_h} if cap_h else None,
                            "caption_pt": 10.0,
                        }
                    )
                if has_bullets:
                    b_top = round(work_box["top"] + row_h + 0.12, 3)
                    b_h = round(max(0.40, work_bottom - b_top), 3)
                    b_box = {"left": work_box["left"], "top": b_top, "width": work_box["width"], "height": b_h}
                    b_pt, b_fits = fit_font_size(bullets, b_box["width"], b_box["height"], min(b_target, 14.5), b_min, is_bullet=True)
                    if not b_fits:
                        overflow_action = "split_page" if (max_slides_budget is None or total_slides < max_slides_budget) else "shorten"
                    chosen_body_pt = b_pt
                    body_spec = {"use_placeholder": False, "ph_type": "body", "ph_idx": None, "lines": bullets, "font_pt": b_pt, "box": b_box}
                else:
                    chosen_body_pt = tables_spec[0]["font_pt"] if tables_spec else b_min
            else:
                tbl = tables[0]
                if has_bullets:
                    n_r = len(tbl["rows"]) + 1
                    t_ratio = min(0.64, max(0.44, n_r * 0.11))
                    t_h = round(work_box["height"] * t_ratio, 3)
                    t_box = {"left": work_box["left"], "top": work_box["top"], "width": work_box["width"], "height": t_h}
                    b_top = round(work_box["top"] + t_h + 0.14, 3)
                    b_h = round(max(0.40, work_bottom - b_top), 3)
                    b_box = {"left": work_box["left"], "top": b_top, "width": work_box["width"], "height": b_h}
                    b_pt, b_fits = fit_font_size(bullets, b_box["width"], b_box["height"], min(b_target, 15.0), b_min, is_bullet=True)
                    if not b_fits:
                        overflow_action = "split_page" if (max_slides_budget is None or total_slides < max_slides_budget) else "shorten"
                    elif b_pt < b_target - 1.0:
                        overflow_action = "reduce_level"
                    chosen_body_pt = b_pt
                    body_spec = {"use_placeholder": False, "ph_type": "body", "ph_idx": None, "lines": bullets, "font_pt": b_pt, "box": b_box}
                else:
                    t_box = dict(work_box)

                n_rows_tot = len(tbl["rows"]) + 1
                t_pt = float(tb_pol.get("target", 13.0))
                if n_rows_tot >= 7 or len(tbl["headers"]) >= 6:
                    t_pt = float(tb_pol.get("min", 11.5))
                if n_rows_tot * 0.34 > t_box["height"] + 0.15:
                    t_pt = float(tb_pol.get("floor_hard", 11.0))
                    if overflow_action == "none":
                        overflow_action = "reduce_level"
                tables_spec.append(
                    {
                        "table_id": tbl["table_id"],
                        "box": t_box,
                        "headers": tbl["headers"],
                        "rows": tbl["rows"],
                        "font_pt": t_pt,
                        "highlight_row": tbl.get("highlight_row"),
                    }
                )
                if not body_spec:
                    chosen_body_pt = t_pt

        # Case B: Multiple figures side-by-side (strictly clamped inside work_bottom!)
        elif len(figures) >= 2:
            n_f = len(figures)
            has_b = bool(bullets)
            fig_area_h = round(work_box["height"] * (0.60 if has_b else 0.96), 3)
            gap = 0.18
            col_w = (work_box["width"] - gap * (n_f - 1)) / max(1, n_f)
            for idx_f, fig in enumerate(figures):
                fx = work_box["left"] + idx_f * (col_w + gap)
                cap_h = 0.32 if (fig.get("caption") and fig_area_h >= 1.1) else 0.0
                img_fit = fit_image_in_box(fig["width_px"], fig["height_px"], {"left": fx, "top": work_box["top"], "width": max(0.6, col_w), "height": max(0.4, fig_area_h - cap_h)})
                figures_spec.append(
                    {
                        "id": fig["id"],
                        "image_path": fig["image_path"],
                        "box": img_fit,
                        "caption": fig.get("caption", "") if cap_h else "",
                        "caption_box": {"left": round(fx, 3), "top": round(min(work_box["top"] + fig_area_h - cap_h, img_fit["top"] + img_fit["height"] + 0.04), 3), "width": round(max(0.6, col_w), 3), "height": cap_h} if cap_h else None,
                        "caption_pt": 10.5,
                    }
                )
            if has_b:
                b_top = round(work_box["top"] + fig_area_h + 0.12, 3)
                b_h = round(max(0.40, work_bottom - b_top), 3)
                b_box = {"left": work_box["left"], "top": b_top, "width": work_box["width"], "height": b_h}
                b_pt, b_fits = fit_font_size(bullets, b_box["width"], b_box["height"], min(b_target, 15.0), b_min, is_bullet=True)
                if not b_fits:
                    overflow_action = "split_page" if (max_slides_budget is None or total_slides < max_slides_budget) else "shorten"
                chosen_body_pt = b_pt
                body_spec = {"use_placeholder": False, "ph_type": "body", "ph_idx": None, "lines": bullets, "font_pt": b_pt, "box": b_box}

        # Case C: Single figure + optional bullets (adaptive wide top-bottom vs standard left-right, strictly clamped!)
        elif len(figures) == 1:
            fig = figures[0]
            wide_thresh = float((policy.get("visual_adaptation") or {}).get("wide_figure_aspect_threshold", 1.8))
            is_wide = float(fig["aspect_ratio"]) >= wide_thresh
            cap_h = 0.34 if (fig.get("caption") and work_box["height"] >= 1.2) else 0.0

            if not bullets:
                img_fit = fit_image_in_box(fig["width_px"], fig["height_px"], {"left": work_box["left"], "top": work_box["top"], "width": work_box["width"], "height": max(0.45, work_box["height"] - cap_h)})
                figures_spec.append(
                    {
                        "id": fig["id"],
                        "image_path": fig["image_path"],
                        "box": img_fit,
                        "caption": fig.get("caption", "") if cap_h else "",
                        "caption_box": {"left": work_box["left"], "top": round(min(work_bottom - cap_h, img_fit["top"] + img_fit["height"] + 0.04), 3), "width": work_box["width"], "height": cap_h} if cap_h else None,
                        "caption_pt": 11.0,
                    }
                )
            elif is_wide:
                top_h = round(work_box["height"] * 0.54, 3)
                img_fit = fit_image_in_box(fig["width_px"], fig["height_px"], {"left": work_box["left"], "top": work_box["top"], "width": work_box["width"], "height": max(0.45, top_h - cap_h)})
                figures_spec.append(
                    {
                        "id": fig["id"],
                        "image_path": fig["image_path"],
                        "box": img_fit,
                        "caption": fig.get("caption", "") if cap_h else "",
                        "caption_box": {"left": work_box["left"], "top": round(min(work_box["top"] + top_h - cap_h, img_fit["top"] + img_fit["height"] + 0.04), 3), "width": work_box["width"], "height": cap_h} if cap_h else None,
                        "caption_pt": 10.5,
                    }
                )
                b_top = round(min(work_bottom - 0.40, img_fit["top"] + img_fit["height"] + cap_h + 0.12), 3)
                b_box = {"left": work_box["left"], "top": b_top, "width": work_box["width"], "height": round(max(0.40, work_bottom - b_top), 3)}
                b_pt, b_fits = fit_font_size(bullets, b_box["width"], b_box["height"], min(b_target, 15.5), b_min, is_bullet=True)
                if not b_fits:
                    overflow_action = "split_page" if (max_slides_budget is None or total_slides < max_slides_budget) else "shorten"
                elif b_pt < b_target - 1.5:
                    overflow_action = "reduce_level"
                chosen_body_pt = b_pt
                body_spec = {"use_placeholder": False, "ph_type": "body", "ph_idx": None, "lines": bullets, "font_pt": b_pt, "box": b_box}
            else:
                gap = 0.25
                left_w = round((work_box["width"] - gap) * 0.50, 3)
                right_w = round(work_box["width"] - gap - left_w, 3)
                b_box = {"left": work_box["left"], "top": work_box["top"], "width": left_w, "height": work_box["height"]}
                f_box = {"left": round(work_box["left"] + left_w + gap, 3), "top": work_box["top"], "width": right_w, "height": max(0.45, work_box["height"] - cap_h)}
                img_fit = fit_image_in_box(fig["width_px"], fig["height_px"], f_box, align_v="center")
                figures_spec.append(
                    {
                        "id": fig["id"],
                        "image_path": fig["image_path"],
                        "box": img_fit,
                        "caption": fig.get("caption", "") if cap_h else "",
                        "caption_box": {"left": f_box["left"], "top": round(min(work_bottom - cap_h, img_fit["top"] + img_fit["height"] + 0.04), 3), "width": right_w, "height": cap_h} if cap_h else None,
                        "caption_pt": 10.5,
                    }
                )
                b_pt, b_fits = fit_font_size(bullets, b_box["width"], b_box["height"], b_target, b_min, is_bullet=True)
                if not b_fits:
                    overflow_action = "split_page" if (max_slides_budget is None or total_slides < max_slides_budget) else "shorten"
                elif b_pt < b_target - 1.5:
                    overflow_action = "reduce_level"
                chosen_body_pt = b_pt
                body_spec = {"use_placeholder": False, "ph_type": "body", "ph_idx": None, "lines": bullets, "font_pt": b_pt, "box": b_box}

        # Case D: Bullets only (use real body placeholder when available!)
        elif bullets:
            use_ph = body_ph is not None
            b_pt, b_fits = fit_font_size(bullets, work_box["width"], work_box["height"], b_target, b_min, is_bullet=True)
            if not b_fits:
                overflow_action = "split_page" if (max_slides_budget is None or total_slides < max_slides_budget) else "shorten"
            elif b_pt < b_target - 1.5:
                overflow_action = "reduce_level"
            chosen_body_pt = b_pt
            body_spec = {
                "use_placeholder": use_ph,
                "ph_type": body_ph["type"] if body_ph else "body",
                "ph_idx": body_ph["idx"] if body_ph else None,
                "lines": bullets,
                "font_pt": b_pt,
                "box": work_box,
            }

    # Check exact aspect distortion on planned figures
    for fsp in figures_spec:
        orig_fig = next((f for f in sl.get("figures", []) if f["id"] == fsp["id"]), None)
        if orig_fig:
            nat = orig_fig["width_px"] / max(1, orig_fig["height_px"])
            ren = fsp["box"]["width"] / max(1e-6, fsp["box"]["height"])
            max_img_dist = max(max_img_dist, abs(ren - nat) / max(1e-6, nat))

    # Footer / slide-number on content slides (preserve existing conference branding!)
    eff_footer = ""
    if not is_cover:
        existing_tpl_footers = tpl_contract.get("template_footer_texts") or []
        has_bottom_bar_text = any(d["zone"] == "bottom_bar" and d.get("text") for d in decorations)
        if ftr_ph is not None:
            ph_def = (ftr_ph.get("default_text") or "").strip()
            if ph_def and "footer" not in ph_def.lower():
                eff_footer = ph_def if (not footer_text or footer_text.lower() in ph_def.lower()) else f"{ph_def} | {footer_text}"
            elif existing_tpl_footers and not has_bottom_bar_text:
                base = existing_tpl_footers[0]
                eff_footer = base if (not footer_text or footer_text.lower() in base.lower()) else f"{base} | {footer_text}"
            else:
                eff_footer = footer_text
            if len(eff_footer) > 85:
                eff_footer = eff_footer[:85]

    render_spec = {
        "slide_index": sl["slide_index"],
        "role": sl["role"],
        "layout_info": layout_info,
        "palette": palette,
        "latin_font": latin_font,
        "cjk_font": cjk_font,
        "eyebrow": eyebrow_spec,
        "title_spec": title_spec,
        "subtitle_spec": subtitle_spec,
        "cards": cards_spec,
        "body_spec": body_spec,
        "tables": tables_spec,
        "figures": figures_spec,
        "takeaway_spec": takeaway_spec,
        "footer_ph": ftr_ph if (not is_cover and ftr_ph is not None and eff_footer) else None,
        "footer_text": eff_footer,
        "sldnum_ph": num_ph if (not is_cover and num_ph is not None) else None,
        "notes": sl.get("notes", ""),
    }

    unplaced_objects: List[str] = []
    if len(tables_spec) < len(sl.get("tables") or []):
        unplaced_objects.append(f"tables:{len(sl['tables']) - len(tables_spec)}")
    if len(figures_spec) < len(sl.get("figures") or []):
        unplaced_objects.append(f"figures:{len(sl['figures']) - len(figures_spec)}")
    if unplaced_objects and overflow_action == "none":
        overflow_action = "split_page" if (max_slides_budget is None or total_slides < max_slides_budget) else "shorten"

    report_entry = {
        "slide_index": sl["slide_index"],
        "role": sl["role"],
        "source_slide_index": sl.get("source_slide_index"),
        "layout_name": layout_info["name"],
        "master_index": layout_info["master_index"],
        "title_placeholder_idx": title_spec["ph_idx"],
        "title_geometry_inherited": title_spec["use_placeholder"] and (title_spec.get("box_override") is None),
        "title_font_pt": title_spec["font_pt"],
        "body_font_pt": chosen_body_pt,
        "overflow_action": overflow_action,
        "placed_tables": len(tables_spec),
        "placed_figures": len(figures_spec),
        "unplaced_objects": unplaced_objects,
        "min_color_contrast": min(
            palette["wcag_metrics"]["body_on_bg"],
            palette["wcag_metrics"]["body_on_card"],
            palette["wcag_metrics"]["header_on_accent1"],
        ),
        "max_image_aspect_distortion": round(max_img_dist, 4),
        "master_decoration_clear": True,
    }
    return render_spec, report_entry


def _write_styled_box_pptx(
    slide: Any,
    box: Dict[str, float],
    paragraphs: Sequence[str],
    font_pt: float,
    latin_font: Optional[str],
    cjk_font: Optional[str],
    text_scheme: str,
    fill_cfg: Optional[Dict[str, Any]] = None,
    border_cfg: Optional[Dict[str, Any]] = None,
    bold: bool = False,
    leadin_scheme: Optional[str] = None,
    bullet_char: Optional[str] = None,
    align: Optional[str] = None,
    name: Optional[str] = None,
) -> Any:
    from lxml import etree
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Inches, Pt

    sh = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(box["left"]),
        Inches(box["top"]),
        Inches(box["width"]),
        Inches(box["height"]),
    )
    if name:
        sh.name = name
    # Strip default PowerPoint rectangle drop-shadow & style so textboxes and flat cards render crisply
    sh.shadow.inherit = False
    style_el = sh._element.find(f"{{{P_NS}}}style")
    if style_el is not None:
        sh._element.remove(style_el)
    sp_pr = sh._element.spPr
    if fill_cfg is not None:
        apply_scheme_fill_lxml(sp_pr, fill_cfg)
    else:
        sh.fill.background()
    apply_scheme_line_lxml(sp_pr, border_cfg, width_pt=0.75)

    tf = sh.text_frame
    tf.clear()
    tf.word_wrap = True
    is_centered_card = (align == "ctr") or (name in ("TakeawayBox",)) or bool(name and (name.startswith("KPI_") or name.startswith("CoverHighlight_")))
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE if is_centered_card else MSO_ANCHOR.TOP
    tf.margin_left = Inches(0.08 if fill_cfg else 0.05)
    tf.margin_right = Inches(0.08 if fill_cfg else 0.05)
    tf.margin_top = Inches(0.05)
    tf.margin_bottom = Inches(0.05)
    enforce_no_autofit(tf._txBody)

    align_map = {"l": PP_ALIGN.LEFT, "ctr": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}
    for idx, line in enumerate(paragraphs):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.line_spacing = 1.18
        if idx < len(paragraphs) - 1:
            p.space_after = Pt(5.0)
        p.alignment = align_map.get(align or "l", PP_ALIGN.LEFT)
        if bullet_char:
            ppr = p._p.get_or_add_pPr()
            ppr.set("marL", "228600")
            ppr.set("indent", "-171450")
            etree.SubElement(ppr, f"{{{A_NS}}}buChar", {"char": bullet_char})

        lead, rest = split_bold_leadin(line) if (leadin_scheme and not bold) else (None, line)
        if lead:
            r1 = p.add_run()
            r1.text = lead + " "
            set_run_fonts(r1, latin_font, cjk_font, font_pt=font_pt, bold=True)
            apply_scheme_font_color_lxml(r1, leadin_scheme)
            r2 = p.add_run()
            r2.text = rest
            set_run_fonts(r2, latin_font, cjk_font, font_pt=font_pt, bold=False)
            apply_scheme_font_color_lxml(r2, text_scheme)
        else:
            r = p.add_run()
            r.text = line
            set_run_fonts(r, latin_font, cjk_font, font_pt=font_pt, bold=bold)
            apply_scheme_font_color_lxml(r, text_scheme)
    return sh


def _write_table_pptx(
    slide: Any,
    tbl_spec: Dict[str, Any],
    latin_font: Optional[str],
    cjk_font: Optional[str],
    palette: Dict[str, Any],
) -> None:
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Inches

    box = tbl_spec["box"]
    headers = tbl_spec["headers"]
    rows = tbl_spec["rows"]
    all_rows = [headers] + rows
    nrows = max(1, len(all_rows))
    ncols = max(1, len(headers))

    gf = slide.shapes.add_table(
        nrows,
        ncols,
        Inches(box["left"]),
        Inches(box["top"]),
        Inches(box["width"]),
        Inches(box["height"]),
    )
    tbl = gf.table
    col_ws = compute_table_col_widths(headers, rows, box["width"])
    for c_idx, cw in enumerate(col_ws):
        tbl.columns[c_idx].width = Inches(cw)

    hl_row = tbl_spec.get("highlight_row")
    font_pt = float(tbl_spec["font_pt"])

    for r_idx, row_vals in enumerate(all_rows):
        is_hdr = r_idx == 0
        is_hl = (not is_hdr) and (
            (hl_row is not None and (r_idx - 1) == hl_row)
            or (bool(row_vals) and any(k in str(row_vals[0]).lower() for k in ("ours", "本文", "proposed")))
        )
        for c_idx in range(ncols):
            cell = tbl.cell(r_idx, c_idx)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.06)
            cell.margin_right = Inches(0.06)
            cell.margin_top = Inches(0.04)
            cell.margin_bottom = Inches(0.04)
            tc_pr = cell._tc.get_or_add_tcPr()
            if is_hdr:
                apply_scheme_fill_lxml(tc_pr, palette["header_fill"])
            elif is_hl:
                apply_scheme_fill_lxml(tc_pr, palette["ours_fill"])
            elif r_idx % 2 == 0:
                apply_scheme_fill_lxml(tc_pr, palette["zebra_fill"])
            else:
                cell.fill.background()

            tf = cell.text_frame
            tf.clear()
            tf.word_wrap = True
            enforce_no_autofit(tf._txBody)
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if c_idx == 0 else PP_ALIGN.CENTER
            r = p.add_run()
            r.text = str(row_vals[c_idx]) if c_idx < len(row_vals) else ""
            set_run_fonts(
                r,
                latin_font,
                cjk_font,
                font_pt=(min(font_pt + 0.5, 14.0) if is_hdr else font_pt),
                bold=(is_hdr or is_hl),
            )
            apply_scheme_font_color_lxml(r, palette["header_text_scheme"] if is_hdr else palette["body_text_scheme"])


def build_pptx_python_pptx(
    template_path: Path,
    rendered_slides: List[Dict[str, Any]],
    out_path: Path,
) -> None:
    from lxml import etree
    from pptx.util import Inches, Pt

    prs = open_pptx_or_potx(template_path)
    delete_all_slides_clean(prs)

    for spec in rendered_slides:
        lay_info = spec["layout_info"]
        lay_obj = get_python_pptx_layout(prs, lay_info)
        slide = prs.slides.add_slide(lay_obj)
        palette = spec["palette"]
        lat_font = spec["latin_font"]
        cjk_font = spec["cjk_font"]

        # Map slide placeholders by idx
        ph_shapes_by_idx: Dict[int, Any] = {}
        for sh in slide.placeholders:
            try:
                ph_shapes_by_idx[int(sh.placeholder_format.idx)] = sh
            except Exception:
                pass
        used_ph_idxs: set = set()

        # 1. Eyebrow
        if spec.get("eyebrow"):
            eb = spec["eyebrow"]
            _write_styled_box_pptx(
                slide, eb["box"], [eb["text"]], eb["font_pt"], lat_font, cjk_font,
                palette["kpi_val_scheme"], bold=True, align="l", name="Eyebrow",
            )

        # 2. Title placeholder (leave xfrm untouched when box_override is None for live master linkage!)
        t_spec = spec.get("title_spec")
        if t_spec:
            t_sh = ph_shapes_by_idx.get(t_spec["ph_idx"]) if t_spec.get("use_placeholder") and t_spec.get("ph_idx") is not None else None
            if t_sh is not None:
                used_ph_idxs.add(t_spec["ph_idx"])
                if t_spec.get("box_override") is not None:
                    ph_meta = next((p for p in lay_info["placeholders"] if p["idx"] == t_spec["ph_idx"]), {})
                    materialize_placeholder_geom(t_sh, ph_meta)
                    bo = t_spec["box_override"]
                    t_sh.left = Inches(bo["left"])
                    t_sh.top = Inches(bo["top"])
                    t_sh.width = Inches(bo["width"])
                    t_sh.height = Inches(bo["height"])
                tf = t_sh.text_frame
                tf.clear()
                tf.word_wrap = True
                enforce_no_autofit(tf._txBody)
                p = tf.paragraphs[0]
                r = p.add_run()
                r.text = t_spec["text"]
                set_run_fonts(r, lat_font, cjk_font, font_pt=t_spec["font_pt"], bold=True)
                apply_scheme_font_color_lxml(r, palette["title_scheme"])
            else:
                _write_styled_box_pptx(
                    slide, t_spec["box"], [t_spec["text"]], t_spec["font_pt"], lat_font, cjk_font,
                    palette["title_scheme"], bold=True, name="TitleBox",
                )

        # 3. Subtitle placeholder
        sub_spec = spec.get("subtitle_spec")
        if sub_spec:
            s_sh = ph_shapes_by_idx.get(sub_spec["ph_idx"]) if sub_spec.get("use_placeholder") and sub_spec.get("ph_idx") is not None else None
            if s_sh is not None:
                used_ph_idxs.add(sub_spec["ph_idx"])
                if sub_spec.get("box_override") is not None:
                    ph_meta = next((p for p in lay_info["placeholders"] if p["idx"] == sub_spec["ph_idx"]), {})
                    materialize_placeholder_geom(s_sh, ph_meta)
                    bo = sub_spec["box_override"]
                    s_sh.left = Inches(bo["left"])
                    s_sh.top = Inches(bo["top"])
                    s_sh.width = Inches(bo["width"])
                    s_sh.height = Inches(bo["height"])
                tf = s_sh.text_frame
                tf.clear()
                tf.word_wrap = True
                enforce_no_autofit(tf._txBody)
                for idx_l, line in enumerate(sub_spec["lines"]):
                    p = tf.paragraphs[0] if idx_l == 0 else tf.add_paragraph()
                    p.line_spacing = 1.2
                    r = p.add_run()
                    r.text = line
                    set_run_fonts(r, lat_font, cjk_font, font_pt=sub_spec["font_pt"])
                    apply_scheme_font_color_lxml(r, palette["body_text_scheme"])
            else:
                _write_styled_box_pptx(
                    slide, sub_spec["box"], sub_spec["lines"], sub_spec["font_pt"], lat_font, cjk_font,
                    palette["body_text_scheme"],
                )

        # 4. Cards (KPI / Cover highlights)
        for card in spec.get("cards", []):
            if card.get("bar_box"):
                _write_styled_box_pptx(
                    slide, card["bar_box"], [""], 8.0, lat_font, cjk_font,
                    palette["body_text_scheme"], fill_cfg=card.get("bar_fill") or palette["accent_bar_1"],
                    name="AccentBar",
                )
            _write_styled_box_pptx(
                slide, card["box"], card["lines"], card["font_pt"], lat_font, cjk_font,
                card.get("text_scheme") or palette["body_text_scheme"],
                fill_cfg=card.get("fill_cfg"),
                border_cfg=card.get("border_cfg"),
                bold=bool(card.get("bold", False)),
                leadin_scheme=card.get("leadin_scheme"),
                align=card.get("align"),
                name=card.get("name", "Card"),
            )

        # 5. Body bullets
        b_spec = spec.get("body_spec")
        if b_spec and b_spec.get("lines"):
            b_sh = ph_shapes_by_idx.get(b_spec["ph_idx"]) if b_spec.get("use_placeholder") and b_spec.get("ph_idx") is not None else None
            if b_sh is not None:
                used_ph_idxs.add(b_spec["ph_idx"])
                ph_meta = next((p for p in lay_info["placeholders"] if p["idx"] == b_spec["ph_idx"]), {})
                materialize_placeholder_geom(b_sh, ph_meta)
                bo = b_spec["box"]
                b_sh.left = Inches(bo["left"])
                b_sh.top = Inches(bo["top"])
                b_sh.width = Inches(bo["width"])
                b_sh.height = Inches(bo["height"])
                tf = b_sh.text_frame
                tf.clear()
                tf.word_wrap = True
                enforce_no_autofit(tf._txBody)
                for idx_b, line in enumerate(b_spec["lines"]):
                    p = tf.paragraphs[0] if idx_b == 0 else tf.add_paragraph()
                    p.line_spacing = 1.18
                    if idx_b < len(b_spec["lines"]) - 1:
                        p.space_after = Pt(5.0)
                    ppr = p._p.get_or_add_pPr()
                    ppr.set("marL", "228600")
                    ppr.set("indent", "-171450")
                    etree.SubElement(ppr, f"{{{A_NS}}}buChar", {"char": "•"})
                    lead, rest = split_bold_leadin(line)
                    if lead:
                        r1 = p.add_run()
                        r1.text = lead + " "
                        set_run_fonts(r1, lat_font, cjk_font, font_pt=b_spec["font_pt"], bold=True)
                        apply_scheme_font_color_lxml(r1, palette["leadin_scheme"])
                        r2 = p.add_run()
                        r2.text = rest
                        set_run_fonts(r2, lat_font, cjk_font, font_pt=b_spec["font_pt"], bold=False)
                        apply_scheme_font_color_lxml(r2, palette["body_text_scheme"])
                    else:
                        r = p.add_run()
                        r.text = line
                        set_run_fonts(r, lat_font, cjk_font, font_pt=b_spec["font_pt"], bold=False)
                        apply_scheme_font_color_lxml(r, palette["body_text_scheme"])
            else:
                _write_styled_box_pptx(
                    slide, b_spec["box"], b_spec["lines"], b_spec["font_pt"], lat_font, cjk_font,
                    palette["body_text_scheme"], leadin_scheme=palette["leadin_scheme"], bullet_char="•",
                )

        # Remove unused empty content placeholders so they don't render "Click to add text" boxes
        for pidx, sh in list(ph_shapes_by_idx.items()):
            if pidx in used_ph_idxs:
                continue
            try:
                ph_el = sh._element.find(f".//{{{P_NS}}}ph")
                ptype = ph_el.attrib.get("type", "body") if ph_el is not None else "body"
                if ptype in ("ftr", "sldNum", "dt"):
                    continue
                sh._element.getparent().remove(sh._element)
            except Exception:
                pass

        # 6. Native tables
        for tbl_spec in spec.get("tables", []):
            _write_table_pptx(slide, tbl_spec, lat_font, cjk_font, palette)

        # 7. Aspect-locked images + captions
        for fig_spec in spec.get("figures", []):
            img_p = Path(fig_spec["image_path"])
            if img_p.exists():
                fb = fig_spec["box"]
                slide.shapes.add_picture(
                    str(img_p),
                    Inches(fb["left"]),
                    Inches(fb["top"]),
                    width=Inches(fb["width"]),
                    height=Inches(fb["height"]),
                )
            if fig_spec.get("caption") and fig_spec.get("caption_box"):
                _write_styled_box_pptx(
                    slide, fig_spec["caption_box"], [fig_spec["caption"]],
                    fig_spec.get("caption_pt", 10.5), lat_font, cjk_font,
                    palette["muted_scheme"], align="ctr", name="FigCaption",
                )

        # 8. Takeaway strip
        tk = spec.get("takeaway_spec")
        if tk:
            if tk.get("bar_box"):
                _write_styled_box_pptx(
                    slide, tk["bar_box"], [""], 8.0, lat_font, cjk_font,
                    palette["body_text_scheme"], fill_cfg=palette["accent_bar_2"], name="TakeawayBar",
                )
            _write_styled_box_pptx(
                slide, tk["box"], [tk["text"]], tk["font_pt"], lat_font, cjk_font,
                palette["body_text_scheme"], fill_cfg=palette["card_fill_alt"], leadin_scheme=palette["leadin_scheme"],
                name="TakeawayBox",
            )

        # 9. Footer & Slide Number placeholders
        if spec.get("footer_ph") is not None and spec.get("footer_text"):
            instantiate_footer_or_sldnum_placeholder(
                slide, lay_info, "ftr", spec["footer_text"], lat_font, cjk_font, palette["muted_scheme"]
            )
        if spec.get("sldnum_ph") is not None:
            instantiate_footer_or_sldnum_placeholder(
                slide, lay_info, "sldNum", str(spec["slide_index"]), lat_font, cjk_font, palette["muted_scheme"]
            )

        # 10. Speaker notes
        notes_text = (spec.get("notes") or "").strip()
        if notes_text:
            ns = slide.notes_slide
            ns.notes_text_frame.text = notes_text

    atomic_save_pptx(prs, out_path)


def main() -> None:
    parser = argparse.ArgumentParser(description="Build template-adapted academic PPTX from adapt_plan.json")
    parser.add_argument("--plan", default=None, help="Optional explicit path to adapt_plan.json")
    args = parser.parse_args()

    paths = default_paths()
    work_dir = paths["work_dir"]
    output_dir = paths["output_dir"]

    prep_state = read_json(work_dir / "prepare_state.json")
    tpl_contract = read_json(work_dir / "template_contract.json")
    if not prep_state or not tpl_contract:
        emit_error("ENV_MISSING", "prepare_state.json or template_contract.json missing. Run prepare.py first.")
        return

    mode = prep_state["mode"]
    template_path = Path(prep_state["template_path"])
    contract_info = prep_state["contract_info"]
    constraints = contract_info["constraints"]
    policy = load_policy()

    source_deck = read_json(work_dir / "source_deck_extract.json")
    figures_list = read_json(work_dir / "figures.json", []) or []
    tables_list = read_json(work_dir / "tables.json", []) or []
    spans_map = load_spans(work_dir)
    figures_by_id = {f["id"]: f for f in figures_list if isinstance(f, dict) and f.get("id")}
    tables_by_id = {t["table_id"]: t for t in tables_list if isinstance(t, dict) and t.get("table_id")}

    raw_plan, plan_path = _load_plan(work_dir, args.plan)
    plan, errs = _normalize_plan(raw_plan, mode, source_deck, figures_by_id, tables_by_id, prep_state.get("paper_meta") or {})
    if errs:
        emit_error("PLAN_SCHEMA", f"Plan validation failed with {len(errs)} error(s).", path=str(plan_path), extra={"errors": errs})
        return

    slides = plan["slides"]
    # Slide count checks against constraints
    min_s = constraints.get("min_slides")
    max_s = constraints.get("max_slides")
    exact_s = constraints.get("exact_slides")
    if exact_s is not None and len(slides) != exact_s:
        emit_error("PLAN_SLIDE_COUNT", f"Plan has {len(slides)} slides, but exact_slides={exact_s}.", path=str(plan_path))
        return
    if max_s is not None and len(slides) > max_s:
        emit_error("PLAN_SLIDE_COUNT", f"Plan has {len(slides)} slides, exceeding max_slides={max_s}.", path=str(plan_path))
        return
    if min_s is not None and len(slides) < min_s:
        emit_error("PLAN_SLIDE_COUNT", f"Plan has {len(slides)} slides, below min_slides={min_s}.", path=str(plan_path))
        return

    # Generate unique per-build build_id for strict prepare -> build -> render -> final state machine
    build_id = uuid.uuid4().hex[:12]

    # Save normalized plan back for full reproducibility
    atomic_write_json(work_dir / "adapt_plan.normalized.json", plan)

    short_title = str(plan.get("short_title") or plan.get("footer_text") or (slides[0]["title"][:42] if slides else "")).strip()
    rendered_specs: List[Dict[str, Any]] = []
    report_slides: List[Dict[str, Any]] = []

    if not (tpl_contract.get("layouts") or []):
        emit_error("TEMPLATE_INVALID", "template_contract.json contains 0 slideLayouts; cannot build deck.")
        return

    for sl in slides:
        lay_info = _select_layout(sl, tpl_contract)
        spec, rep = _compute_slide_render_spec(
            sl, lay_info, tpl_contract, policy, short_title, constraints, max_s or exact_s, len(slides)
        )
        rendered_specs.append(spec)
        report_slides.append(rep)

    pptx_rel = contract_info["pptx_rel"]
    pptx_out_path = output_dir / pptx_rel
    # Verify output path stays strictly inside output_dir
    if not pptx_out_path.resolve().is_relative_to(output_dir.resolve()):
        emit_error("PLAN_SCHEMA", f"Unsafe output pptx path escapes output_dir: {pptx_rel}")
        return
    backend = "python-pptx" if has_python_pptx() else "stdlib_ooxml"
    if backend == "python-pptx":
        build_pptx_python_pptx(template_path, rendered_specs, pptx_out_path)
    else:
        build_pptx_stdlib(template_path, rendered_specs, pptx_out_path)

    # Build expanded evidence_map.json
    evidence_slides: List[Dict[str, Any]] = []
    unresolved_spans: List[str] = []
    for sl in slides:
        expanded = []
        for sid in sl.get("span_ids") or []:
            ex = expand_span(sid, spans_map)
            if not ex.get("quote"):
                unresolved_spans.append(sid)
            expanded.append(ex)
        evidence_slides.append(
            {
                "slide_index": sl["slide_index"],
                "role": sl["role"],
                "title": sl["title"],
                "source_slide_index": sl.get("source_slide_index"),
                "spans": expanded,
                "figures": [{"id": f["id"], "caption": f.get("caption", "")} for f in sl.get("figures") or []],
                "tables": [t["table_id"] for t in sl.get("tables") or []],
                "table_refs": sl.get("table_refs") or [],
                "derivations": sl.get("derivations") or [],
            }
        )

    backup_qa_expanded = []
    for qa in plan.get("backup_qa") or []:
        qa_spans = []
        for sid in qa.get("span_ids") or []:
            ex = expand_span(sid, spans_map)
            if not ex.get("quote"):
                unresolved_spans.append(sid)
            qa_spans.append(ex)
        backup_qa_expanded.append({"question": qa["question"], "answer": qa["answer"], "spans": qa_spans})

    evidence_map = {
        "case_id": prep_state["case_id"],
        "build_id": build_id,
        "mode": mode,
        "slides": evidence_slides,
        "backup_qa": backup_qa_expanded,
        "unresolved_span_ids": sorted(set(unresolved_spans)),
    }
    atomic_write_json(output_dir / "evidence_map.json", evidence_map)

    # Adaptation report
    adaptation_report = {
        "case_id": prep_state["case_id"],
        "build_id": build_id,
        "mode": mode,
        "backend": backend,
        "target_template": tpl_contract["template_rel"],
        "target_canvas": tpl_contract["slide_size_in"],
        "slide_count": len(slides),
        "slides": report_slides,
    }
    atomic_write_json(output_dir / "adaptation_report.json", adaptation_report)

    # Mode A / C migration_diff.json (report ACTUAL placed tables/images — never lie about unplaced items!)
    migration_diff = None
    if source_deck:
        src_by_idx = {int(s["slide_index"]): s for s in source_deck["slides"]}
        mapped_src: set = set()
        diff_entries = []
        for sl, rep in zip(slides, report_slides):
            s_idx = sl.get("source_slide_index")
            if s_idx is not None and s_idx in src_by_idx:
                mapped_src.add(s_idx)
                orig = src_by_idx[s_idx]
                diff_entries.append(
                    {
                        "source_slide_index": s_idx,
                        "target_slide_index": sl["slide_index"],
                        "target_layout": rep["layout_name"],
                        "title_preserved": bool(sl["title"]),
                        "source_tables": len(orig["tables"]),
                        "target_tables": rep["placed_tables"],
                        "source_images": len(orig["images"]),
                        "target_images": rep["placed_figures"],
                        "unplaced_objects": rep["unplaced_objects"],
                        "source_has_notes": bool(orig["speaker_notes"]),
                        "target_has_notes": bool(sl["notes"]),
                    }
                )
        unmapped = sorted(set(src_by_idx.keys()) - mapped_src)
        migration_diff = {
            "source_deck": source_deck["source_deck_file"],
            "source_canvas": source_deck["slide_size_in"],
            "target_canvas": tpl_contract["slide_size_in"],
            "source_slide_count": source_deck["slide_count"],
            "target_slide_count": len(slides),
            "unmapped_source_slides": unmapped,
            "slides": diff_entries,
        }
        atomic_write_json(output_dir / "migration_diff.json", migration_diff)

    # Save deck_state.json for finish.py
    atomic_write_json(
        work_dir / "deck_state.json",
        {
            "case_id": prep_state["case_id"],
            "build_id": build_id,
            "mode": mode,
            "backend": backend,
            "pptx_rel": pptx_rel,
            "pptx_path": str(pptx_out_path),
            "slide_count": len(slides),
            "plan": plan,
            "adaptation_report": adaptation_report,
            "migration_diff": migration_diff,
        },
    )

    # Immediately mark result.json as incomplete/pending_verification so stale verified results never persist across rebuilds!
    serialize_contract_result(
        {
            "case_id": prep_state["case_id"],
            "status": "incomplete",
            "mode": mode,
            "pptx_path": pptx_rel,
            "pdf_path": None,
            "slide_count": len(slides),
            "artifacts": {"pptx": pptx_rel, "template_contract": "template_contract.json", "adaptation_report": "adaptation_report.json", "evidence_map": "evidence_map.json"},
            "sources": prep_state.get("source_files_used") or [],
            "uncertainty": [f"PPTX build {build_id} created; pending finish.py rendering and 7-dimension audit."],
            "change_records": [{"stage": "build", "build_id": build_id, "backend": backend, "slides": len(slides)}],
        },
        contract_info,
        output_dir,
        work_dir=work_dir,
    )

    overflow_slides = [r["slide_index"] for r in report_slides if r["overflow_action"] != "none"]
    emit_ok(
        {
            "case_id": prep_state["case_id"],
            "build_id": build_id,
            "mode": mode,
            "backend": backend,
            "pptx": pptx_rel,
            "slide_count": len(slides),
            "overflow_slides": overflow_slides,
            "unresolved_spans": len(set(unresolved_spans)),
            "adaptation_report": "adaptation_report.json",
            "evidence_map": "evidence_map.json",
            "migration_diff": "migration_diff.json" if migration_diff else None,
        }
    )


if __name__ == "__main__":
    main()
