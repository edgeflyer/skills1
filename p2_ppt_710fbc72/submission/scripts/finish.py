#!/usr/bin/env python3
"""Command 3: 150 dpi LibreOffice/pdftoppm rendering, 7-dimension template
fidelity & batch consistency audit, and strict output_contract result.json.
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
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from template_ooxml import (
    CORE_ROLES,
    METRIC_COMPATIBLE_PAIRS,
    MM_PER_INCH,
    atomic_write_json,
    clock_elapsed,
    compute_notes_overlap,
    default_paths,
    emit_error,
    emit_ok,
    estimate_speech_seconds,
    extract_header_unit,
    extract_numbers_from_text,
    is_raw_filename_caption,
    load_policy,
    load_spans,
    lookup_table_cell_ex,
    number_matches_text,
    numbers_equivalent,
    read_back_pptx_detailed,
    read_json,
    serialize_contract_result,
    sha256_bytes,
    verify_derivation,
)


def _render_pdf_and_pngs(
    pptx_path: Path,
    pdf_out_path: Path,
    previews_dir: Path,
    work_dir: Path,
    build_id: str = "",
) -> Dict[str, Any]:
    """Render PPTX -> PDF via LibreOffice (120s timeout) and PDF -> 150 dpi PNG via pdftoppm (or PyMuPDF/fitz fallback)."""
    info: Dict[str, Any] = {
        "pdf_rendered": False,
        "png_rendered": False,
        "png_backend": "",
        "pdf_path": str(pdf_out_path),
        "png_files": [],
        "errors": [],
        "warnings": [],
    }
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        info["errors"].append("soffice not installed")
        return info

    lo_profile = work_dir / "lo_profile"
    lo_profile.mkdir(parents=True, exist_ok=True)
    tmp_render_dir = work_dir / "render_tmp"
    if tmp_render_dir.exists():
        shutil.rmtree(tmp_render_dir, ignore_errors=True)
    tmp_render_dir.mkdir(parents=True, exist_ok=True)

    # Clear stale PNGs before rendering so old slide_*.png files can never leak forward
    if previews_dir.exists():
        for old_p in previews_dir.glob("*.png"):
            try:
                old_p.unlink()
            except OSError:
                pass

    try:
        cmd = [
            soffice,
            f"-env:UserInstallation=file://{lo_profile}",
            "--headless",
            "--norestore",
            "--convert-to",
            "pdf",
            "--outdir",
            str(tmp_render_dir),
            str(pptx_path),
        ]
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=120, check=False)
        gen_pdf = tmp_render_dir / (pptx_path.stem + ".pdf")
        if proc.returncode == 0 and gen_pdf.exists() and gen_pdf.stat().st_size > 100:
            pdf_out_path.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(gen_pdf, pdf_out_path)
            info["pdf_rendered"] = True
        else:
            info["errors"].append(f"soffice pdf render failed (rc={proc.returncode}): {(proc.stderr or proc.stdout)[:240]}")
            return info
    except subprocess.TimeoutExpired:
        info["errors"].append("RENDER_TIMEOUT: soffice exceeded 120s")
        return info
    except Exception as exc:
        info["errors"].append(f"soffice error: {exc}")
        return info

    previews_dir.mkdir(parents=True, exist_ok=True)
    pdftoppm = shutil.which("pdftoppm")
    if pdftoppm:
        prefix = previews_dir / "raw_page"
        try:
            proc2 = subprocess.run(
                [pdftoppm, "-png", "-r", "150", str(pdf_out_path), str(prefix)],
                capture_output=True,
                text=True,
                timeout=60,
                check=False,
            )
            raw_pngs = sorted(previews_dir.glob("raw_page-*.png"), key=lambda p: int(re.search(r"(\d+)$", p.stem).group(1)))
            if proc2.returncode == 0 and raw_pngs:
                final_pngs = []
                for idx, rp in enumerate(raw_pngs, start=1):
                    dst = previews_dir / f"slide_{idx:02d}.png"
                    rp.replace(dst)
                    final_pngs.append(dst.name)
                info["png_rendered"] = True
                info["png_backend"] = "pdftoppm"
                info["png_files"] = final_pngs
            else:
                info["warnings"].append(f"pdftoppm failed (rc={proc2.returncode}); trying PyMuPDF fallback")
        except subprocess.TimeoutExpired:
            info["warnings"].append("pdftoppm timed out after 60s; trying PyMuPDF fallback")
        except Exception as exc:
            info["warnings"].append(f"pdftoppm error: {exc}; trying PyMuPDF fallback")
    else:
        info["warnings"].append("pdftoppm not installed; using PyMuPDF (fitz) 150 dpi fallback for PNG previews")

    # Automatic 150 dpi PyMuPDF (fitz) fallback when pdftoppm is absent or failed
    if not info["png_rendered"]:
        try:
            import fitz  # type: ignore

            doc = fitz.open(str(pdf_out_path))
            mat = fitz.Matrix(150.0 / 72.0, 150.0 / 72.0)
            final_pngs = []
            for idx in range(len(doc)):
                pix = doc[idx].get_pixmap(matrix=mat, alpha=False)
                dst = previews_dir / f"slide_{idx + 1:02d}.png"
                pix.save(str(dst))
                final_pngs.append(dst.name)
            doc.close()
            if final_pngs:
                info["png_rendered"] = True
                info["png_backend"] = "fitz"
                info["png_files"] = final_pngs
        except Exception as exc:
            info["warnings"].append(f"PNG rendering unavailable (pdftoppm & fitz failed: {exc})")

    # Persist render freshness stamp with build_id and per-PNG SHA-256 hashes for --final validation
    try:
        png_hashes: Dict[str, str] = {}
        for fn in info["png_files"]:
            fp = previews_dir / fn
            if fp.exists():
                png_hashes[fn] = sha256_bytes(fp.read_bytes())
        atomic_write_json(
            work_dir / "render_stamp.json",
            {
                "build_id": build_id,
                "pptx_sha256": sha256_bytes(pptx_path.read_bytes()),
                "pdf_sha256": sha256_bytes(pdf_out_path.read_bytes()) if info["pdf_rendered"] and pdf_out_path.exists() else "",
                "pdf_rendered": info["pdf_rendered"],
                "png_rendered": info["png_rendered"],
                "png_backend": info["png_backend"],
                "png_count": len(info["png_files"]),
                "png_files": list(info["png_files"]),
                "png_hashes": png_hashes,
            },
        )
    except Exception:
        pass

    return info


def _inspect_existing_render(
    pptx_path: Path,
    pdf_out_path: Path,
    previews_dir: Path,
    work_dir: Path,
    expected_slides: int,
    build_id: str = "",
    require_fresh: bool = False,
) -> Dict[str, Any]:
    pngs = sorted(p.name for p in previews_dir.glob("slide_*.png")) if previews_dir.exists() else []
    expected_pngs = [f"slide_{i:02d}.png" for i in range(1, expected_slides + 1)]
    pdf_ok = pdf_out_path.exists() and pdf_out_path.stat().st_size > 100
    png_ok = (pngs == expected_pngs) and expected_slides > 0
    errors: List[str] = []
    warnings: List[str] = []
    if require_fresh and pdf_ok:
        stamp = read_json(work_dir / "render_stamp.json")
        if not stamp or not stamp.get("pptx_sha256"):
            errors.append("STALE_RENDER_ARTIFACTS: missing render_stamp.json; run finish.py without --final")
            pdf_ok = False
            png_ok = False
        else:
            cur_pptx_sha = sha256_bytes(pptx_path.read_bytes()) if pptx_path.exists() else ""
            cur_pdf_sha = sha256_bytes(pdf_out_path.read_bytes())
            if build_id and stamp.get("build_id") and stamp["build_id"] != build_id:
                errors.append("STALE_RENDER_ARTIFACTS: render_stamp build_id does not match current build; re-run finish.py without --final")
                pdf_ok = False
                png_ok = False
            elif stamp["pptx_sha256"] != cur_pptx_sha:
                errors.append("STALE_RENDER_ARTIFACTS: PPTX changed since last render; re-run finish.py without --final")
                pdf_ok = False
                png_ok = False
            elif stamp.get("pdf_sha256") and stamp["pdf_sha256"] != cur_pdf_sha:
                errors.append("STALE_RENDER_ARTIFACTS: PDF modified outside render pipeline")
                pdf_ok = False
                png_ok = False
            else:
                # Strict PNG sequence & per-file hash verification against render_stamp.json
                stamp_hashes = stamp.get("png_hashes") or {}
                if pngs != expected_pngs:
                    png_ok = False
                    if pngs:
                        warnings.append(f"STALE_OR_DISCONTINUOUS_PNGS: found {pngs} vs expected {expected_pngs}")
                elif not stamp.get("png_rendered") or sorted(stamp_hashes.keys()) != expected_pngs:
                    png_ok = False
                    warnings.append("STALE_PNG_MANIFEST: PNG previews not recorded in current render_stamp.json")
                else:
                    for fn in expected_pngs:
                        fp = previews_dir / fn
                        if not fp.exists() or sha256_bytes(fp.read_bytes()) != stamp_hashes.get(fn):
                            png_ok = False
                            warnings.append(f"STALE_PNG_HASH: {fn} hash differs from render_stamp.json")
                            break
    return {
        "pdf_rendered": pdf_ok,
        "png_rendered": png_ok,
        "pdf_path": str(pdf_out_path),
        "png_files": pngs if png_ok else [],
        "errors": errors,
        "warnings": warnings,
    }


def _extract_pdf_pages_text(pdf_path: Path) -> Tuple[int, List[str]]:
    if not pdf_path.exists():
        return 0, []
    try:
        import fitz

        doc = fitz.open(str(pdf_path))
        texts = [doc[i].get_text("text") or "" for i in range(len(doc))]
        n = len(doc)
        doc.close()
        return n, texts
    except Exception:
        pass
    exe = shutil.which("pdftotext")
    if exe:
        proc = subprocess.run([exe, str(pdf_path), "-"], capture_output=True, text=True, timeout=30, check=False)
        if proc.returncode == 0:
            raw_pages = proc.stdout.split("\f")
            if raw_pages and not raw_pages[-1].strip():
                raw_pages = raw_pages[:-1]
            return len(raw_pages), raw_pages
    return 0, []


def _audit_pdffonts(pdf_path: Path) -> Dict[str, Any]:
    out: Dict[str, Any] = {"available": False, "fonts": [], "type3_fonts": [], "unembedded_fonts": []}
    exe = shutil.which("pdffonts")
    if not exe or not pdf_path.exists():
        return out
    out["available"] = True
    try:
        proc = subprocess.run([exe, str(pdf_path)], capture_output=True, text=True, timeout=20, check=False)
        if proc.returncode != 0:
            return out
        lines = proc.stdout.splitlines()
        for ln in lines[2:]:
            if not ln.strip():
                continue
            parts = ln.split()
            if len(parts) < 5:
                continue
            fname = parts[0]
            # Handle multi-word types like "Type 3", "Type 1C", "CID TrueType"
            ftype = parts[1]
            if ftype in ("Type", "CID") and len(parts) >= 3:
                ftype = parts[1] + " " + parts[2]
            emb_flag = ""
            if len(parts) >= 6 and parts[-1].isdigit() and parts[-2].isdigit() and parts[-5] in ("yes", "no"):
                emb_flag = parts[-5]
            out["fonts"].append({"name": fname, "type": ftype, "embedded": emb_flag == "yes" if emb_flag else None, "raw": ln.strip()})
            if "type 3" in ftype.lower():
                out["type3_fonts"].append(fname)
            if emb_flag == "no":
                out["unembedded_fonts"].append(fname)
    except Exception:
        pass
    return out


def _normalize_for_substr(text: str) -> str:
    return re.sub(r"\s+", "", (text or "").lower())


_METRIC_STOPWORDS = {
    "dice", "psnr", "ssim", "vram", "acc", "accuracy", "top", "auc", "bleu", "rouge",
    "snr", "gpu", "cpu", "tpu", "llm", "vqa", "docqa", "table", "tab", "figure", "fig",
    "method", "methods", "results", "result", "conclusion", "limitations", "limitation",
    "goal", "summary", "takeaway", "key", "main", "our", "the", "and", "for", "with",
    "latency", "memory", "speedup", "gain", "score", "error", "loss", "benchmark",
    "imagenet", "scibench", "vqa-bench", "mri", "fps", "flops", "params", "bits",
}


def _detect_attribution_swap(claim_text: str, cited_quotes: Sequence[str]) -> Optional[str]:
    """Detect entity-number attribution swaps, including multi-entity sentences
    (e.g., 'Ours 88.1%, Baseline 94.2%.' vs source 'Ours 94.2%; Baseline 88.1%.').
    Handles parenthetical aliases like 'DarkLab (Ours)' and comparative 'vs'/'versus' splits.
    """
    claim_nums = extract_numbers_from_text(claim_text, apply_whitelist=True)
    if not claim_nums:
        return None
    combined_src = " ".join(cited_quotes)
    if not combined_src:
        return None

    ent_re = re.compile(
        r"\b(Ours|Our\s+(?:model|method|approach|system|framework)|The\s+proposed\s+(?:model|method)|"
        r"Baseline|Proposed|Dense|SlidingWin|AWQ|Transformer|ResNet|BERT|GPT|ViT|[A-Z][A-Za-z0-9\-]{2,18})\b"
        r"|(本文方法|本文|基线方法|基线|对照组)",
        re.IGNORECASE,
    )

    known_method_labels = {
        "ours", "baseline", "proposed", "dense", "slidingwin", "awq",
        "transformer", "resnet", "bert", "gpt", "vit",
        "本文方法", "本文", "基线方法", "基线", "对照组",
    }

    # Build alias map for parenthetical self-labels like "DarkLab (Ours)" or "MedLite (本文)"
    alias_to_ours: Set[str] = set()
    for txt_scan in (claim_text, combined_src):
        for am in re.finditer(r"\b([A-Z][A-Za-z0-9\-]{2,18})\s*[\(（]\s*(?:Ours|Proposed|本文|本文方法)\s*[\)）]", txt_scan, re.IGNORECASE):
            alias_to_ours.add(am.group(1).lower())

    def _canon_ent(raw_tok: str) -> Optional[str]:
        low = raw_tok.lower()
        if low.startswith(("our ", "the proposed ")) or low in ("ours", "proposed", "本文方法", "本文"):
            return "ours"
        if low in ("baseline", "基线方法", "基线", "对照组"):
            return "baseline"
        if low in alias_to_ours:
            return "ours"
        if low in known_method_labels:
            return low
        # Reject all-uppercase technical acronyms (e.g., OPC, KV, CT, VLM, MAE) unless explicitly known
        if raw_tok.isupper() and len(raw_tok) <= 5:
            return None
        if raw_tok[0].isupper() and low not in _METRIC_STOPWORDS:
            return low
        return None

    def _extract_entity_spans(clause: str) -> List[Tuple[str, int, int]]:
        cleaned_cl = re.sub(
            r"^(\s*(?:On|In|For|Across|Under)\s+[^,;；。\n]{2,36},\s*)",
            lambda m: " " * len(m.group(1)),
            clause,
        )
        found: List[Tuple[str, int, int]] = []
        for m in ent_re.finditer(cleaned_cl):
            raw_tok = (m.group(1) or m.group(2) or "").strip()
            if not raw_tok:
                continue
            canon = _canon_ent(raw_tok)
            if not canon:
                continue
            found.append((canon, m.start(), m.end()))
        return found

    def _bind_clause_pairs(clause: str) -> List[Tuple[str, str]]:
        ent_spans = _extract_entity_spans(clause)
        nums = extract_numbers_from_text(clause, apply_whitelist=True)
        if not ent_spans or not nums:
            return []
        distinct_ents = list(dict.fromkeys(e[0] for e in ent_spans))
        pairs: List[Tuple[str, str]] = []
        for n in nums:
            ns, ne = n["span"]
            prec = [e for e in ent_spans if e[2] <= ns]
            if prec:
                ent, _, ee = prec[-1]
                between = clause[ee:ns]
                if re.search(r"\b(?:vs\.?|versus|compared\s+to|over|than)\b|相比|对比", between, re.IGNORECASE):
                    continue
                pairs.append((ent, n["raw"]))
            elif len(distinct_ents) == 1:
                pairs.append((distinct_ents[0], n["raw"]))
        return pairs

    clause_split_re = re.compile(
        r"[;；。\n]|(?<!\d)\.(?!\d)|,\s*(?:while|whereas|compared to|vs\.?|versus)\s+|"
        r"\s+(?:while|whereas|versus|vs\.?)\s+|，(?:而|相比|对比)",
        re.IGNORECASE,
    )

    src_ent_nums: Dict[str, List[str]] = {}
    for cl in clause_split_re.split(combined_src):
        for ent, raw_n in _bind_clause_pairs(cl):
            src_ent_nums.setdefault(ent, []).append(raw_n)

    if not src_ent_nums:
        return None

    for c_cl in clause_split_re.split(claim_text):
        for ent, cn in _bind_clause_pairs(c_cl):
            if ent not in src_ent_nums and ent not in known_method_labels:
                continue
            own_nums = src_ent_nums.get(ent, [])
            other_nums = [num for k, v in src_ent_nums.items() if k != ent for num in v]
            if not other_nums:
                continue
            matches_own = any(numbers_equivalent(cn, on) for on in own_nums)
            matches_other = any(numbers_equivalent(cn, ot) for ot in other_nums)
            if (not matches_own) and matches_other:
                return f"attribution swap: '{c_cl.strip()[:90]}' assigns '{cn}' to '{ent}' (source binds '{cn}' to another entity)"
    return None


def main() -> None:
    parser = argparse.ArgumentParser(description="Render, audit 7 dimensions, and finalize result.json")
    parser.add_argument("--no-render", action="store_true", help="Skip LibreOffice/pdftoppm rendering for fast structural check")
    parser.add_argument("--final", action="store_true", help="Do not re-render; finalize result.json from verified on-disk artifacts")
    args = parser.parse_args()

    paths = default_paths()
    work_dir = paths["work_dir"]
    output_dir = paths["output_dir"]

    prep_state = read_json(work_dir / "prepare_state.json")
    deck_state = read_json(work_dir / "deck_state.json")
    tpl_contract = read_json(work_dir / "template_contract.json")
    if not prep_state or not deck_state or not tpl_contract:
        emit_error("ENV_MISSING", "Missing prepare_state.json, deck_state.json, or template_contract.json. Run prepare.py and build.py first.")
        return

    case_id = prep_state["case_id"]
    mode = prep_state["mode"]
    contract_info = prep_state["contract_info"]
    constraints = contract_info["constraints"]
    policy = load_policy()
    vis_pol = policy.get("visual_adaptation") or {}
    max_jitter_mm = float(vis_pol.get("max_title_jitter_mm", 2.0))
    max_img_dist = float(vis_pol.get("max_image_aspect_distortion_ratio", 0.02))
    max_notes_ov = float(vis_pol.get("max_notes_verbatim_overlap", 0.35))
    dur_min_r = float(vis_pol.get("speech_duration_min_ratio", 0.55))
    dur_max_r = float(vis_pol.get("speech_duration_max_ratio", 1.10))

    pptx_rel = contract_info["pptx_rel"]
    pdf_rel = contract_info["pdf_rel"]
    previews_rel = contract_info["previews_rel"]
    pptx_path = output_dir / pptx_rel
    pdf_path = output_dir / pdf_rel
    previews_dir = output_dir / previews_rel

    if not pptx_path.exists():
        emit_error("INPUT_UNREADABLE", f"Built PPTX not found at {pptx_path}")
        return

    # Rendering step (skipped on --no-render or --final!)
    expected_n = len(deck_state["plan"]["slides"])
    build_id = str(deck_state.get("build_id") or prep_state.get("build_id") or "")
    if args.no_render:
        render_info = {
            "pdf_rendered": False,
            "png_rendered": False,
            "png_backend": "",
            "pdf_path": str(pdf_path),
            "png_files": [],
            "errors": [],
            "warnings": [],
            "skipped_by_flag": True,
        }
    elif args.final:
        render_info = _inspect_existing_render(
            pptx_path, pdf_path, previews_dir, work_dir, expected_n, build_id=build_id, require_fresh=True
        )
    else:
        render_info = _render_pdf_and_pngs(pptx_path, pdf_path, previews_dir, work_dir, build_id=build_id)

    # Read back saved PPTX deeply
    rb = read_back_pptx_detailed(pptx_path)
    plan = deck_state["plan"]
    plan_slides = plan["slides"]
    plan_by_idx = {int(pl["slide_index"]): pl for pl in plan_slides}
    spans_map = load_spans(work_dir)
    figures_list = read_json(work_dir / "figures.json", []) or []
    tables_list = read_json(work_dir / "tables.json", []) or []
    source_deck = read_json(work_dir / "source_deck_extract.json")
    adaptation_report = deck_state.get("adaptation_report") or read_json(output_dir / "adaptation_report.json") or {}
    all_span_text_concat = "\n".join(str(s.get("text", "")) for s in spans_map.values())

    hard_fails: List[str] = []
    warnings: List[str] = list(prep_state.get("prepare_warnings") or [])
    warnings.extend(render_info.get("warnings") or [])
    for r_err in render_info.get("errors") or []:
        if "STALE_RENDER_ARTIFACTS" in r_err:
            hard_fails.append(r_err)
    if prep_state.get("missing_required_template"):
        hard_fails.append("REQUIRED_TEMPLATE_MISSING: task/case mandates a target template file; synthetic fallback cannot be completed")
    if source_deck:
        for deg in source_deck.get("degraded_objects") or []:
            warnings.append(f"DEGRADED_COMPLEX_OBJECT: slide {deg.get('slide_index')} {deg.get('type')} ({deg.get('detail', '')})")

    # ------------------------------------------------------------------
    # Dimension 1: Master & Theme True Inheritance + SHA-256 Fingerprints
    # ------------------------------------------------------------------
    tpl_fp = tpl_contract.get("fingerprints") or {}
    out_fp = rb.get("fingerprints") or {}
    master_canonical_matches = True
    master_raw_matches = True
    theme_canonical_matches = True
    theme_raw_matches = True
    fp_diffs: List[str] = []

    for mp, hdict in (tpl_fp.get("masters") or {}).items():
        oh = (out_fp.get("masters") or {}).get(mp)
        if not oh:
            master_canonical_matches = False
            master_raw_matches = False
            fp_diffs.append(f"missing master {mp}")
        else:
            if oh.get("canonical_sha256") != hdict.get("canonical_sha256"):
                master_canonical_matches = False
                fp_diffs.append(f"master canonical sha256 changed: {mp}")
            if oh.get("raw_sha256") != hdict.get("raw_sha256"):
                master_raw_matches = False

    for tp, hdict in (tpl_fp.get("themes") or {}).items():
        oh = (out_fp.get("themes") or {}).get(tp)
        if not oh:
            theme_canonical_matches = False
            theme_raw_matches = False
            fp_diffs.append(f"missing theme {tp}")
        else:
            if oh.get("canonical_sha256") != hdict.get("canonical_sha256"):
                theme_canonical_matches = False
                fp_diffs.append(f"theme canonical sha256 changed: {tp}")
            if hdict.get("master_path") and oh.get("master_path") and oh["master_path"] != hdict["master_path"]:
                theme_canonical_matches = False
                fp_diffs.append(f"theme {tp} master binding swapped ({oh['master_path']} vs {hdict['master_path']})")
            if oh.get("raw_sha256") != hdict.get("raw_sha256"):
                theme_raw_matches = False

    # Also verify every master's linked theme_path matches template_contract
    tpl_master_theme = {m["master_path"]: m.get("theme_path", "") for m in (tpl_contract.get("masters") or [])}
    for mp, expected_tp in tpl_master_theme.items():
        out_m = (out_fp.get("masters") or {}).get(mp) or {}
        if expected_tp and out_m.get("theme_path") and out_m["theme_path"] != expected_tp:
            theme_canonical_matches = False
            fp_diffs.append(f"master {mp} theme redirected to {out_m['theme_path']} (expected {expected_tp})")

    layout_canonical_matches = True
    used_layout_paths = {s["layout_path"] for s in rb["slides"] if s.get("layout_path")}
    for lp in sorted(used_layout_paths):
        th = (tpl_fp.get("layouts") or {}).get(lp)
        oh = (out_fp.get("layouts") or {}).get(lp)
        if th and (not oh or oh.get("canonical_sha256") != th.get("canonical_sha256")):
            layout_canonical_matches = False
            fp_diffs.append(f"layout canonical sha256 changed: {lp}")
        elif th and oh and th.get("master_path") and oh.get("master_path") and oh["master_path"] != th["master_path"]:
            layout_canonical_matches = False
            fp_diffs.append(f"layout {lp} redirected to master {oh['master_path']} (expected {th['master_path']})")

    if not rb["valid_zip"] or not rb["opc_ok"]:
        hard_fails.append(f"OPC_BROKEN: {rb['opc_errors']}")
    if not master_canonical_matches or not theme_canonical_matches or not layout_canonical_matches:
        hard_fails.append(f"MASTER_OR_THEME_TAMPERED: {fp_diffs}")
    if rb["slide_count"] != len(plan_slides):
        hard_fails.append(f"SLIDE_COUNT_MISMATCH: pptx={rb['slide_count']} vs plan={len(plan_slides)}")

    ph_bound_count = sum(1 for s in rb["slides"] if s["title_from_placeholder"])
    dim1 = {
        "passed": rb["opc_ok"] and master_canonical_matches and theme_canonical_matches and layout_canonical_matches and rb["slide_count"] == len(plan_slides),
        "opc_ok": rb["opc_ok"],
        "master_canonical_sha256_match": master_canonical_matches,
        "master_raw_sha256_match": master_raw_matches,
        "theme_canonical_sha256_match": theme_canonical_matches,
        "theme_raw_sha256_match": theme_raw_matches,
        "layout_canonical_sha256_match": layout_canonical_matches,
        "title_placeholder_bound_slides": ph_bound_count,
        "total_slides": rb["slide_count"],
        "fingerprint_diffs": fp_diffs,
    }

    # ------------------------------------------------------------------
    # Dimension 2: Whole-Deck Batch Consistency (1..N)
    # ------------------------------------------------------------------
    content_slides_rb = [s for s in rb["slides"] if s["slide_index"] >= 2]
    missing_title_geom = [s["slide_index"] for s in content_slides_rb if not s.get("title_box_in")]
    if missing_title_geom:
        hard_fails.append(f"TITLE_GEOMETRY_MISSING: slides {missing_title_geom}")

    # Group title position jitter by (layout_path, role_group) so section dividers or distinct dual-master layouts are not falsely penalized
    jitter_groups: Dict[str, List[Dict[str, float]]] = {}
    for s in content_slides_rb:
        if not s.get("title_box_in"):
            continue
        pl_s = plan_by_idx.get(s["slide_index"]) or {}
        role_grp = "section" if pl_s.get("role") in ("section", "divider", "agenda") else "content"
        gkey = f"{s.get('layout_path') or 'unknown'}::{role_grp}"
        jitter_groups.setdefault(gkey, []).append(s["title_box_in"])

    title_jitter_by_group: Dict[str, float] = {}
    max_group_jitter = 0.0
    for gkey, boxes in jitter_groups.items():
        if len(boxes) >= 2:
            gx = (max(b["left"] for b in boxes) - min(b["left"] for b in boxes)) * MM_PER_INCH
            gy = (max(b["top"] for b in boxes) - min(b["top"] for b in boxes)) * MM_PER_INCH
            gj = round(max(gx, gy), 3)
        else:
            gj = 0.0
        title_jitter_by_group[gkey] = gj
        max_group_jitter = max(max_group_jitter, gj)
    title_jitter_mm = round(max_group_jitter, 3)

    if title_jitter_mm > max_jitter_mm:
        hard_fails.append(f"TITLE_JITTER_EXCEEDED: {title_jitter_mm}mm > {max_jitter_mm}mm")

    total_cy_zero = sum(s["cy_zero_count"] for s in rb["slides"])
    if total_cy_zero > 0:
        hard_fails.append(f"CY_ZERO_COLLAPSE: {total_cy_zero} shape(s) collapsed")

    ellipsis_titles = [s["slide_index"] for s in rb["slides"] if s["title"].endswith("...") or s["title"].endswith("…")]
    if ellipsis_titles:
        hard_fails.append(f"TITLE_TRUNCATED_ELLIPSIS: slides {ellipsis_titles}")

    low_body_slides = [s["slide_index"] for s in rb["slides"] if s["min_body_font_pt"] is not None and s["min_body_font_pt"] < 12.0]
    if low_body_slides:
        hard_fails.append(f"BODY_FONT_BELOW_12PT: slides {low_body_slides}")

    hierarchy_fails = []
    for s in content_slides_rb:
        if s["title_font_pt"] is not None and s["min_body_font_pt"] is not None:
            if (s["title_font_pt"] - s["min_body_font_pt"]) < 5.5:
                hierarchy_fails.append(s["slide_index"])
    if hierarchy_fails:
        warnings.append(f"TITLE_BODY_DELTA_SMALL: slides {hierarchy_fails}")

    latin_sets = [tuple(s["latin_fonts"]) for s in content_slides_rb if s["latin_fonts"]]
    ea_sets = [tuple(s["ea_fonts"]) for s in rb["slides"] if s["ea_fonts"]]
    lay_by_path_tpl = {l["layout_path"]: l for l in tpl_contract.get("layouts") or []}
    eligible_ftr_slides = [s for s in content_slides_rb if any(p["type"] == "ftr" for p in (lay_by_path_tpl.get(s["layout_path"], {}).get("placeholders") or []))]
    eligible_num_slides = [s for s in content_slides_rb if any(p["type"] == "sldNum" for p in (lay_by_path_tpl.get(s["layout_path"], {}).get("placeholders") or []))]
    footer_cov = sum(1 for s in eligible_ftr_slides if s["has_footer_placeholder"])
    sldnum_cov = sum(1 for s in eligible_num_slides if s["has_sldnum_placeholder"])
    if eligible_num_slides and sldnum_cov < len(eligible_num_slides):
        warnings.append(f"SLIDE_NUMBER_INCOMPLETE: {sldnum_cov}/{len(eligible_num_slides)}")

    dim2 = {
        "passed": (not missing_title_geom) and title_jitter_mm <= max_jitter_mm and total_cy_zero == 0 and not ellipsis_titles and not low_body_slides,
        "title_jitter_mm": title_jitter_mm,
        "title_jitter_by_group": title_jitter_by_group,
        "max_allowed_jitter_mm": max_jitter_mm,
        "missing_title_geometry_slides": missing_title_geom,
        "cy_zero_count": total_cy_zero,
        "ellipsis_titles": ellipsis_titles,
        "body_below_12pt_slides": low_body_slides,
        "distinct_content_latin_font_sets": len(set(latin_sets)),
        "distinct_ea_font_sets": len(set(ea_sets)),
        "content_footer_ph_coverage": f"{footer_cov}/{len(eligible_ftr_slides)}",
        "content_sldnum_ph_coverage": f"{sldnum_cov}/{len(eligible_num_slides)}",
    }

    # ------------------------------------------------------------------
    # Dimension 3: WCAG 2.1 Contrast & Master Decoration Clearance
    # ------------------------------------------------------------------
    contrast_failures: List[Dict[str, Any]] = []
    deco_failures: List[Dict[str, Any]] = []
    all_min_contrasts: List[float] = []

    for s in rb["slides"]:
        if s["min_contrast"] is not None:
            all_min_contrasts.append(s["min_contrast"])
        for cc in s["contrast_checks"]:
            c_val = float(cc.get("contrast_raw", cc["contrast"]))
            if c_val < float(cc["min_req"]):
                contrast_failures.append({"slide_index": s["slide_index"], **cc})
        for dc in s["decoration_collisions"]:
            deco_failures.append({"slide_index": s["slide_index"], **dc})

    if contrast_failures:
        hard_fails.append(f"WCAG_CONTRAST_FAIL: {len(contrast_failures)} element(s) below threshold")
    if deco_failures:
        hard_fails.append(f"MASTER_DECORATION_COLLISION: {len(deco_failures)} overlap(s)")

    dim3 = {
        "passed": len(contrast_failures) == 0 and len(deco_failures) == 0,
        "min_observed_contrast": min(all_min_contrasts) if all_min_contrasts else None,
        "contrast_failures": contrast_failures[:12],
        "decoration_collisions": deco_failures[:12],
    }

    # ------------------------------------------------------------------
    # Dimension 4: Figure Zero-Distortion & Reference Integrity
    # ------------------------------------------------------------------
    distorted_imgs: List[Dict[str, Any]] = []
    max_obs_dist = 0.0
    total_imgs_checked = 0
    for s in rb["slides"]:
        for im in s["images"]:
            total_imgs_checked += 1
            d = float(im["aspect_distortion"])
            max_obs_dist = max(max_obs_dist, d)
            if d > max_img_dist:
                distorted_imgs.append({"slide_index": s["slide_index"], "name": im["name"], "distortion": d})

    if distorted_imgs:
        hard_fails.append(f"IMAGE_ASPECT_DISTORTION: {len(distorted_imgs)} image(s) exceed {max_img_dist * 100:.1f}%")

    # Figure/Table number reference integrity
    known_fig_nums = {re.sub(r"^[A-Za-z_]+", "", str(f.get("id", ""))).lower() for f in figures_list}
    known_tbl_nums = {re.sub(r"^[A-Za-z_]+", "", str(t.get("table_id", ""))).lower() for t in tables_list}
    fabricated_refs: List[str] = []
    soft_unresolved_refs: List[str] = []
    for s in rb["slides"]:
        for m in re.finditer(r"\b(?:Fig(?:ure)?\.?|图)\s*(\d+[A-Za-z]?)\b", s["all_text"], re.IGNORECASE):
            num = m.group(1).lower()
            if num not in known_fig_nums:
                if re.search(rf"(?:Fig(?:ure)?\.?|图)\s*{re.escape(num)}\b", all_span_text_concat, re.IGNORECASE):
                    soft_unresolved_refs.append(f"slide {s['slide_index']}: Fig {num}")
                elif spans_map:
                    fabricated_refs.append(f"slide {s['slide_index']}: Fig {num}")
        for m in re.finditer(r"\b(?:Tab(?:le)?\.?|表)\s*(\d+[A-Za-z]?)\b", s["all_text"], re.IGNORECASE):
            num = m.group(1).lower()
            if num not in known_tbl_nums:
                if re.search(rf"(?:Tab(?:le)?\.?|表)\s*{re.escape(num)}\b", all_span_text_concat, re.IGNORECASE):
                    soft_unresolved_refs.append(f"slide {s['slide_index']}: Table {num}")
                elif spans_map:
                    fabricated_refs.append(f"slide {s['slide_index']}: Table {num}")

    raw_filename_captions: List[str] = []
    for s in rb["slides"]:
        for ln in (s.get("body_text") or "").splitlines():
            st = ln.strip()
            if st and is_raw_filename_caption(st):
                raw_filename_captions.append(f"slide {s['slide_index']}: {st}")
    if raw_filename_captions:
        warnings.append(f"RAW_FILENAME_CAPTION: {raw_filename_captions[:6]}")

    if fabricated_refs:
        hard_fails.append(f"FABRICATED_REFERENCE: {fabricated_refs[:6]}")
    if soft_unresolved_refs:
        warnings.append(f"source_ref_unresolved: {sorted(set(soft_unresolved_refs))[:6]}")

    dim4 = {
        "passed": len(distorted_imgs) == 0 and len(fabricated_refs) == 0,
        "images_checked": total_imgs_checked,
        "max_aspect_distortion": round(max_obs_dist, 4),
        "distorted_images": distorted_imgs,
        "fabricated_references": fabricated_refs,
        "source_ref_unresolved": sorted(set(soft_unresolved_refs)),
        "raw_filename_captions": raw_filename_captions,
    }

    # ------------------------------------------------------------------
    # Dimension 5: Content Fidelity, Dimensional Units & Evidence Map
    # ------------------------------------------------------------------
    def _token_overlap(a: str, b: str) -> float:
        ta = set(re.findall(r"[a-z0-9]{2,}|[\u4e00-\u9fff]", (a or "").lower()))
        tb = set(re.findall(r"[a-z0-9]{2,}|[\u4e00-\u9fff]", (b or "").lower()))
        if not ta:
            return 1.0
        return len(ta & tb) / max(1, len(ta))

    source_content_losses: List[str] = []
    unplaced_slide_objects: List[str] = []
    rep_by_idx = {int(r["slide_index"]): r for r in (adaptation_report.get("slides") or []) if "slide_index" in r}
    for pl in plan_slides:
        t_idx = pl["slide_index"]
        rep_sl = rep_by_idx.get(t_idx) or {}
        if rep_sl.get("unplaced_objects"):
            unplaced_slide_objects.append(f"slide {t_idx}: unplaced objects {rep_sl['unplaced_objects']}")
    if unplaced_slide_objects:
        if mode in ("migrate", "hybrid"):
            source_content_losses.extend(unplaced_slide_objects)
        else:
            hard_fails.append(f"UNPLACED_SLIDE_OBJECTS: {unplaced_slide_objects[:6]}")

    if mode in ("migrate", "hybrid") and source_deck:
        rb_by_idx = {s["slide_index"]: s for s in rb["slides"]}
        src_by_idx = {int(s["slide_index"]): s for s in source_deck["slides"]}
        mapped_src: Set[int] = set()
        for pl in plan_slides:
            s_idx = pl.get("source_slide_index")
            t_idx = pl["slide_index"]
            rb_sl = rb_by_idx.get(t_idx)
            if s_idx in src_by_idx and rb_sl:
                mapped_src.add(s_idx)
                orig = src_by_idx[s_idx]
                if orig["title"]:
                    if not rb_sl["title"]:
                        source_content_losses.append(f"src slide {s_idx}: missing title")
                    elif min(_token_overlap(orig["title"], rb_sl["title"]), _token_overlap(rb_sl["title"], orig["title"])) < 0.45:
                        source_content_losses.append(f"src slide {s_idx}: title replaced without preserving source meaning")

                # Verify source body bullets were NOT silently dropped or emptied
                orig_bullets_txt = " ".join(str(b).strip() for b in (orig.get("bullets") or []) if str(b).strip())
                if len(re.sub(r"\s+", "", orig_bullets_txt)) >= 6:
                    rb_body_combined = (rb_sl.get("body_text") or "").strip()
                    rb_tbl_txt = " ".join(c for tb in rb_sl.get("tables") or [] for r in tb.get("rows") or [] for c in r)
                    visible_non_title = f"{rb_body_combined} {rb_tbl_txt}".strip()
                    if not visible_non_title:
                        source_content_losses.append(f"src slide {s_idx}: body bullets completely lost/emptied during migration")
                    elif mode == "migrate" and _token_overlap(orig_bullets_txt, visible_non_title) < 0.40:
                        source_content_losses.append(f"src slide {s_idx}: body bullets content heavily lost during migration")

                expected_tables = len(orig["tables"]) + len(orig.get("charts") or [])
                if expected_tables > len(rb_sl["tables"]) and not pl.get("drop_tables"):
                    source_content_losses.append(f"src slide {s_idx}: lost table/chart ({len(rb_sl['tables'])}/{expected_tables})")
                for ti, otb in enumerate(orig["tables"]):
                    if ti < len(rb_sl["tables"]):
                        orig_all_rows = [otb["headers"]] + otb["rows"]
                        got_all_rows = rb_sl["tables"][ti]["rows"]
                        orig_rows = len(orig_all_rows)
                        orig_cols = len(otb["headers"])
                        got_rows = rb_sl["tables"][ti]["row_count"]
                        got_cols = rb_sl["tables"][ti]["col_count"]
                        if got_rows < orig_rows or got_cols < orig_cols:
                            source_content_losses.append(f"src slide {s_idx}: table {ti + 1} truncated ({got_rows}x{got_cols} vs {orig_rows}x{orig_cols})")
                        elif mode == "migrate":
                            norm_orig = [[re.sub(r"\s+", " ", str(c)).strip() for c in r] for r in orig_all_rows]
                            norm_got = [[re.sub(r"\s+", " ", str(c)).strip() for c in r] for r in got_all_rows]
                            if norm_orig != norm_got:
                                source_content_losses.append(f"src slide {s_idx}: table {ti + 1} cell values altered or rows modified during migration")

                if len(orig["images"]) > len(rb_sl["images"]) and not pl.get("drop_figures"):
                    source_content_losses.append(f"src slide {s_idx}: lost image ({len(rb_sl['images'])}/{len(orig['images'])})")
                elif orig["images"] and not pl.get("drop_figures"):
                    # Verify image identity by SHA-256 hash
                    out_hashes = {im.get("sha256") for im in rb_sl["images"] if im.get("sha256")}
                    for im_i, oim in enumerate(orig["images"], start=1):
                        osha = oim.get("sha256")
                        if osha and out_hashes and osha not in out_hashes:
                            source_content_losses.append(f"src slide {s_idx}: image {im_i} content hash does not match source image")

                if orig["speaker_notes"]:
                    if not rb_sl["notes"]:
                        source_content_losses.append(f"src slide {s_idx}: lost speaker notes")
                    elif mode == "migrate" and min(_token_overlap(orig["speaker_notes"], rb_sl["notes"]), _token_overlap(rb_sl["notes"], orig["speaker_notes"])) < 0.45:
                        source_content_losses.append(f"src slide {s_idx}: speaker notes content diverged sharply from source")
        unmapped = sorted(set(src_by_idx.keys()) - mapped_src)
        if unmapped:
            source_content_losses.append(f"unmapped source slides: {unmapped}")

    if source_content_losses:
        hard_fails.append(f"SOURCE_CONTENT_LOSS: {source_content_losses[:6]}")

    # Span resolution, derivations, numeric grounding & attribution swap check
    unresolved_spans: List[str] = []
    derivation_errors: List[str] = []
    numeric_errors: List[str] = []
    uncited_paper_numbers: List[str] = []
    attribution_errors: List[str] = []
    source_deck_rel = prep_state.get("source_deck_rel") or ""
    # In Mode B/C, paper spans & paper tables form the primary scientific evidence pool
    paper_spans_map = {k: v for k, v in spans_map.items() if str(v.get("source_file", "")) != source_deck_rel} if mode == "hybrid" else spans_map
    paper_tables_list = [t for t in tables_list if str(t.get("source_file", "")) != source_deck_rel] if mode == "hybrid" else tables_list
    full_paper_text = "\n".join(str(s.get("text", "")) for s in paper_spans_map.values())
    all_paper_table_cells: List[Tuple[str, str]] = []
    for ptb in paper_tables_list:
        phdrs = ptb.get("headers") or []
        for prow in ptb.get("rows") or []:
            for ci, val in enumerate(prow):
                hu = extract_header_unit(phdrs[ci]) if ci < len(phdrs) else ""
                all_paper_table_cells.append((str(val), hu))
    src_deck_by_idx = {int(s["slide_index"]): s for s in (source_deck.get("slides") or [])} if source_deck else {}

    for pl in plan_slides:
        s_idx = pl["slide_index"]
        cited_quotes: List[str] = []
        for sid in pl.get("span_ids") or []:
            sp = spans_map.get(sid)
            if not sp:
                unresolved_spans.append(f"slide {s_idx}:{sid}")
            elif sid in paper_spans_map:
                cited_quotes.append(str(sp.get("text", "")))

        verified_deriv_results: List[str] = []
        for dv in pl.get("derivations") or []:
            ok_d, msg_d = verify_derivation(dv, paper_spans_map, paper_tables_list)
            if not ok_d:
                derivation_errors.append(f"slide {s_idx}: {msg_d}")
            else:
                verified_deriv_results.append(str(dv.get("result") or dv.get("value") or ""))

        # Gather allowed extracted table cell values ONLY from source paper tables
        table_texts: List[Tuple[str, str]] = []
        for tref in pl.get("table_refs") or []:
            ct, hu, _ = lookup_table_cell_ex(tref, paper_tables_list)
            if ct is not None:
                table_texts.append((ct, hu))
        for tb in pl.get("tables") or []:
            tid = tb.get("table_id")
            src_tb = next((t for t in paper_tables_list if t.get("table_id") == tid), None)
            if src_tb:
                hdrs = src_tb.get("headers") or []
                for row in src_tb.get("rows") or []:
                    for ci, val in enumerate(row):
                        hu = extract_header_unit(hdrs[ci]) if ci < len(hdrs) else ""
                        table_texts.append((str(val), hu))

        # In Mode C (hybrid), collect corresponding source_deck slide text/tables/charts for legitimately migrated numbers
        src_slide_concat = ""
        src_slide_table_cells: List[Tuple[str, str]] = []
        if mode == "hybrid" and pl.get("source_slide_index") in src_deck_by_idx:
            osrc = src_deck_by_idx[pl["source_slide_index"]]
            parts_src = [osrc.get("title") or "", osrc.get("speaker_notes") or ""] + list(osrc.get("bullets") or [])
            for och in osrc.get("charts") or []:
                if och.get("title"):
                    parts_src.append(str(och["title"]))
                ch_hdrs = och.get("headers") or []
                for ch_row in och.get("rows") or []:
                    for ci, val in enumerate(ch_row):
                        hu = extract_header_unit(ch_hdrs[ci]) if ci < len(ch_hdrs) else ""
                        src_slide_table_cells.append((str(val), hu))
                        parts_src.append(str(val))
                for sr in och.get("series") or []:
                    if sr.get("name"):
                        parts_src.append(str(sr["name"]))
                    for sv in sr.get("values") or []:
                        src_slide_table_cells.append((str(sv), ""))
                        parts_src.append(str(sv))
            src_slide_concat = "\n".join(str(x) for x in parts_src if x)
            for otb in osrc.get("tables") or []:
                ohdrs = otb.get("headers") or []
                for orow in otb.get("rows") or []:
                    for ci, val in enumerate(orow):
                        hu = extract_header_unit(ohdrs[ci]) if ci < len(ohdrs) else ""
                        src_slide_table_cells.append((str(val), hu))

        # Ground quantitative numbers on Mode B/C slides (including Slide 1 highlights/metrics/takeaway, captions, tables & notes!)
        if mode in ("paper_to_template", "hybrid"):
            claim_lines: List[str] = []
            if s_idx == 1:
                claim_lines.extend(list(pl.get("highlights") or []))
                if pl.get("takeaway"):
                    claim_lines.append(pl["takeaway"])
                for m in pl.get("metrics") or []:
                    claim_lines.append(f"{m.get('label', '')}: {m.get('value', '')} {m.get('delta', '')}")
            else:
                claim_lines.extend(list(pl.get("bullets") or []))
                if pl.get("title"):
                    claim_lines.append(pl["title"])
                if pl.get("takeaway"):
                    claim_lines.append(pl["takeaway"])
                for m in pl.get("metrics") or []:
                    claim_lines.append(f"{m.get('label', '')}: {m.get('value', '')} {m.get('delta', '')}")
                for fg in pl.get("figures") or []:
                    cap = str(fg.get("caption") or "").strip()
                    if cap:
                        claim_lines.append(cap)
                if pl.get("notes"):
                    claim_lines.append(str(pl["notes"]))
                # Check ALL plan tables (even if table_id matches an extracted table — modified cells are NEVER exempt!)
                for tb in pl.get("tables") or []:
                    tid = tb.get("table_id")
                    src_tb = next((t for t in paper_tables_list if t.get("table_id") == tid), None)
                    hdrs = tb.get("headers") or []
                    if src_tb is not None:
                        src_norm_rows = [
                            [re.sub(r"\s+", " ", str(c)).strip() for c in r]
                            for r in ([src_tb.get("headers") or []] + (src_tb.get("rows") or []))
                        ]
                        plan_norm_rows = [
                            [re.sub(r"\s+", " ", str(c)).strip() for c in r]
                            for r in ([hdrs] + (tb.get("rows") or []))
                        ]
                        if plan_norm_rows == src_norm_rows:
                            continue  # Exact unmodified copy of extracted paper table
                        # Modified table_id table: validate every cell that changed vs source table!
                        for ri, row in enumerate(tb.get("rows") or []):
                            label = str(row[0]) if row else ""
                            src_row = (src_tb.get("rows") or [])[ri] if ri < len(src_tb.get("rows") or []) else []
                            for ci, val in enumerate(row):
                                s_val = src_row[ci] if ci < len(src_row) else None
                                if s_val is not None and re.sub(r"\s+", " ", str(val)).strip() == re.sub(r"\s+", " ", str(s_val)).strip():
                                    continue
                                hu = extract_header_unit(hdrs[ci]) if ci < len(hdrs) else ""
                                claim_lines.append(f"{label} {val} {hu}".strip())
                    else:
                        for row in tb.get("rows") or []:
                            label = str(row[0]) if row else ""
                            for ci, val in enumerate(row[1:], start=1):
                                hu = extract_header_unit(hdrs[ci]) if ci < len(hdrs) else ""
                                claim_lines.append(f"{label} {val} {hu}".strip())

            cited_concat = "\n".join(cited_quotes)
            for line in claim_lines:
                if cited_quotes:
                    swap_msg = _detect_attribution_swap(line, cited_quotes)
                    if swap_msg:
                        attribution_errors.append(f"slide {s_idx}: {swap_msg}")
                for num in extract_numbers_from_text(line, apply_whitelist=True):
                    raw_n = num["raw"]
                    if cited_concat and number_matches_text(raw_n, cited_concat):
                        continue
                    if any(number_matches_text(raw_n, ct, header_unit=hu) for ct, hu in table_texts):
                        continue
                    if any(numbers_equivalent(raw_n, dr) for dr in verified_deriv_results):
                        continue
                    if mode == "hybrid" and (
                        (src_slide_concat and number_matches_text(raw_n, src_slide_concat))
                        or any(number_matches_text(raw_n, ct, header_unit=hu) for ct, hu in src_slide_table_cells)
                    ):
                        continue
                    # Soft warning if number genuinely exists elsewhere in the paper (needs span_id citation), hard_fail only if fabricated/absent everywhere!
                    if (full_paper_text and number_matches_text(raw_n, full_paper_text)) or any(
                        number_matches_text(raw_n, ct, header_unit=hu) for ct, hu in all_paper_table_cells
                    ):
                        uncited_paper_numbers.append(f"slide {s_idx}: '{raw_n}' exists in paper but missing slide span_id/table_ref")
                        continue
                    numeric_errors.append(f"slide {s_idx}: ungrounded number '{raw_n}' in '{line[:70]}'")

    for qa in plan.get("backup_qa") or []:
        for sid in qa.get("span_ids") or []:
            if sid not in spans_map:
                unresolved_spans.append(f"backup_qa:{sid}")

    if unresolved_spans:
        hard_fails.append(f"SPAN_NOT_FOUND: {unresolved_spans[:6]}")
    if derivation_errors:
        hard_fails.append(f"DERIVATION_INVALID: {derivation_errors[:6]}")
    if attribution_errors:
        hard_fails.append(f"ATTRIBUTION_SWAP: {attribution_errors[:6]}")
    if numeric_errors:
        hard_fails.append(f"UNGROUNDED_NUMBERS: {numeric_errors[:6]}")
    if uncited_paper_numbers:
        warnings.append(f"UNCITED_PAPER_NUMBER: {uncited_paper_numbers[:6]}")

    dim5 = {
        "passed": not (source_content_losses or unplaced_slide_objects or unresolved_spans or derivation_errors or attribution_errors or numeric_errors),
        "source_content_losses": source_content_losses,
        "unplaced_slide_objects": unplaced_slide_objects,
        "unresolved_spans": unresolved_spans,
        "derivation_errors": derivation_errors,
        "attribution_errors": attribution_errors,
        "numeric_errors": numeric_errors,
        "uncited_paper_numbers": uncited_paper_numbers,
    }

    # ------------------------------------------------------------------
    # Dimension 6: Export Rendering Fidelity (PDF + PNG + pdffonts)
    # ------------------------------------------------------------------
    pdf_pages_n, pdf_texts = _extract_pdf_pages_text(pdf_path) if render_info["pdf_rendered"] else (0, [])
    pdffonts_info = _audit_pdffonts(pdf_path) if render_info["pdf_rendered"] else {"available": False, "fonts": [], "type3_fonts": []}
    blank_pdf_pages: List[int] = []
    missing_pdf_titles: List[int] = []
    missing_pdf_tables: List[int] = []
    oob_slides = [s["slide_index"] for s in rb["slides"] if s["out_of_bounds_shapes"]]

    if render_info["pdf_rendered"]:
        if pdf_pages_n != rb["slide_count"]:
            hard_fails.append(f"PDF_PAGE_COUNT_MISMATCH: pdf={pdf_pages_n} vs pptx={rb['slide_count']}")
        for idx, rb_sl in enumerate(rb["slides"]):
            ptxt = pdf_texts[idx] if idx < len(pdf_texts) else ""
            norm_p = _normalize_for_substr(ptxt)
            if len(norm_p) < 4 and not rb_sl["images"]:
                blank_pdf_pages.append(rb_sl["slide_index"])
            # Title visibility check (check first 14 non-space chars of title)
            t_norm = _normalize_for_substr(rb_sl["title"])
            if len(t_norm) >= 6 and t_norm[:12] not in norm_p:
                missing_pdf_titles.append(rb_sl["slide_index"])
            # Table key cell visibility check
            for tb in rb_sl["tables"]:
                if tb["rows"] and tb["rows"][0]:
                    key_cell = _normalize_for_substr(tb["rows"][0][0])
                    if len(key_cell) >= 3 and key_cell[:8] not in norm_p:
                        missing_pdf_tables.append(rb_sl["slide_index"])

        if blank_pdf_pages:
            hard_fails.append(f"BLANK_PDF_PAGES: {blank_pdf_pages}")
        if missing_pdf_titles:
            warnings.append(f"PDF_TITLE_TEXT_MISMATCH: slides {missing_pdf_titles}")
        if missing_pdf_tables:
            warnings.append(f"PDF_TABLE_CELL_MISMATCH: slides {missing_pdf_tables}")
        if pdffonts_info.get("type3_fonts"):
            hard_fails.append(f"TYPE3_BITMAP_FONTS: {pdffonts_info['type3_fonts']}")
    elif not args.no_render:
        warnings.append(f"PDF_NOT_RENDERED: {render_info['errors']}")

    if oob_slides:
        hard_fails.append(f"OUT_OF_BOUNDS_SHAPES: slides {oob_slides}")

    dim6 = {
        "passed": (
            len(oob_slides) == 0
            and (
                (not render_info["pdf_rendered"] and args.no_render)
                or (
                    render_info["pdf_rendered"]
                    and pdf_pages_n == rb["slide_count"]
                    and not blank_pdf_pages
                    and not pdffonts_info.get("type3_fonts")
                )
            )
        ),
        "pdf_rendered": render_info["pdf_rendered"],
        "png_rendered": render_info["png_rendered"],
        "png_backend": render_info.get("png_backend", ""),
        "pdf_page_count": pdf_pages_n,
        "png_count": len(render_info["png_files"]),
        "blank_pdf_pages": blank_pdf_pages,
        "missing_pdf_titles": missing_pdf_titles,
        "missing_pdf_tables": missing_pdf_tables,
        "out_of_bounds_slides": oob_slides,
        "pdffonts_count": len(pdffonts_info.get("fonts") or []),
        "type3_fonts": pdffonts_info.get("type3_fonts") or [],
        "unembedded_fonts": pdffonts_info.get("unembedded_fonts") or [],
    }

    # ------------------------------------------------------------------
    # Dimension 7: Speaker Notes, Storyline & Output Contract
    # ------------------------------------------------------------------
    high_overlap_slides: List[Dict[str, Any]] = []
    total_speech_sec = 0.0
    for rb_sl in rb["slides"]:
        if rb_sl["notes"]:
            ov = compute_notes_overlap(rb_sl["all_text"], rb_sl["notes"])
            if ov["max_overlap"] > max_notes_ov:
                high_overlap_slides.append({"slide_index": rb_sl["slide_index"], "overlap": ov["max_overlap"]})
            total_speech_sec += estimate_speech_seconds(rb_sl["notes"])["est_seconds"]

    if high_overlap_slides:
        warnings.append(f"NOTES_HIGH_VERBATIM_OVERLAP: {high_overlap_slides}")

    target_sec = constraints.get("target_seconds")
    duration_status = "not_constrained"
    if target_sec and total_speech_sec > 0:
        ratio = total_speech_sec / float(target_sec)
        if ratio > dur_max_r:
            duration_status = "too_long"
            warnings.append(f"SPEECH_TOO_LONG: {total_speech_sec:.0f}s vs target {target_sec}s ({ratio:.2f}x)")
        elif ratio < dur_min_r:
            duration_status = "too_short"
            warnings.append(f"SPEECH_TOO_SHORT: {total_speech_sec:.0f}s vs target {target_sec}s ({ratio:.2f}x)")
        else:
            duration_status = "ok"

    # Storyline role coverage in Mode B (respecting covers[] for short talks!)
    missing_core_roles: List[str] = []
    if mode == "paper_to_template":
        covered: Set[str] = set()
        for pl in plan_slides:
            covered.add(pl["role"])
            for c in pl.get("covers") or []:
                covered.add(c)
        missing_core_roles = [r for r in CORE_ROLES if r not in covered]
        if missing_core_roles:
            warnings.append(f"MISSING_CORE_ROLES: {missing_core_roles}")

    dim7 = {
        "passed": len(high_overlap_slides) == 0 and duration_status in ("ok", "not_constrained"),
        "high_overlap_slides": high_overlap_slides,
        "estimated_speech_seconds": round(total_speech_sec, 1),
        "target_seconds": target_sec,
        "duration_status": duration_status,
        "missing_core_roles": missing_core_roles,
    }

    # Verify ALL required_files declared in output_contract exist as real files on disk (except result.json written below)
    missing_req_files: List[str] = []
    for rf in contract_info.get("required_files") or []:
        if rf == "result.json":
            continue
        if not (output_dir / rf).is_file():
            if not args.no_render or not rf.endswith(".pdf"):
                missing_req_files.append(rf)
    if missing_req_files:
        hard_fails.append(f"MISSING_REQUIRED_ARTIFACT: {missing_req_files}")

    # Overall status decision (strict honesty — dim7 failure cannot claim completed!)
    if hard_fails:
        overall_status = "partial" if rb["valid_zip"] and rb["slide_count"] > 0 else "failed"
    elif args.no_render:
        overall_status = "incomplete"
    elif (not render_info["pdf_rendered"]) or (not render_info["png_rendered"]):
        overall_status = "partial"
    elif not dim7["passed"]:
        overall_status = "partial"
    elif prep_state.get("blocked_sources") and not spans_map:
        overall_status = "blocked"
    else:
        overall_status = "completed"

    audit_doc = {
        "case_id": case_id,
        "build_id": build_id,
        "mode": mode,
        "backend": deck_state["backend"],
        "status": overall_status,
        "elapsed_seconds": clock_elapsed(work_dir),
        "hard_fails": hard_fails,
        "warnings": warnings,
        "dimensions": {
            "1_master_inheritance": dim1,
            "2_batch_consistency": dim2,
            "3_contrast_and_decorations": dim3,
            "4_figure_and_table_adaptation": dim4,
            "5_content_fidelity_and_evidence": dim5,
            "6_export_rendering": dim6,
            "7_notes_storyline_and_contract": dim7,
        },
        "repair_suggestions": [f"Fix {hf}" for hf in hard_fails] + [f"Review {w}" for w in warnings[:4]],
    }

    # Assemble contract result.json (only claim artifacts that truly exist on disk!)
    artifacts: Dict[str, Any] = {
        "pptx": pptx_rel,
        "template_contract": "template_contract.json",
        "adaptation_report": "adaptation_report.json",
        "template_fidelity_audit": "template_fidelity_audit.json",
        "evidence_map": "evidence_map.json",
    }
    if (output_dir / "migration_diff.json").exists():
        artifacts["migration_diff"] = "migration_diff.json"
    if render_info["pdf_rendered"]:
        artifacts["pdf"] = pdf_rel
    if render_info["png_rendered"]:
        artifacts["previews"] = [f"{previews_rel}/{fn}" for fn in render_info["png_files"]]

    uncertainty: List[str] = list(plan.get("uncertainty") or [])
    for b in prep_state.get("blocked_sources") or []:
        uncertainty.append(f"Unreadable/encrypted source skipped: {b['source_file']} ({b['reason']})")
    for w in warnings:
        uncertainty.append(w)
    for hf in hard_fails:
        uncertainty.append(f"Unresolved audit failure: {hf}")

    full_result: Dict[str, Any] = {
        "case_id": case_id,
        "status": overall_status,
        "mode": mode,
        "pptx_path": pptx_rel,
        "pdf_path": pdf_rel if render_info["pdf_rendered"] else None,
        "slide_count": rb["slide_count"],
        "artifacts": artifacts,
        "sources": prep_state.get("source_files_used") or [],
        "evidence_map": "evidence_map.json",
        "template_fidelity": {
            "master_sha256_match": master_canonical_matches,
            "theme_sha256_match": theme_canonical_matches,
            "layout_sha256_match": layout_canonical_matches,
            "title_jitter_mm": title_jitter_mm,
            "max_image_aspect_distortion": round(max_obs_dist, 4),
            "decoration_collisions": len(deco_failures),
            "wcag_contrast_failures": len(contrast_failures),
            "pdf_rendered": render_info["pdf_rendered"],
            "png_rendered": render_info["png_rendered"],
        },
        "uncertainty": uncertainty,
        "change_records": [
            {"stage": "prepare", "build_id": prep_state["build_id"], "template": prep_state["template_rel"]},
            {"stage": "build", "build_id": build_id, "backend": deck_state["backend"], "slides": rb["slide_count"], "pptx": pptx_rel},
            {"stage": "finish", "build_id": build_id, "status": overall_status, "pdf_rendered": render_info["pdf_rendered"], "png_rendered": render_info["png_rendered"]},
        ],
    }

    _, schema_errs = serialize_contract_result(full_result, contract_info, output_dir, work_dir=work_dir)
    if schema_errs:
        hard_fails.append(f"CONTRACT_SCHEMA_FAIL: {schema_errs}")
        overall_status = "failed"
        full_result["status"] = "failed"
        serialize_contract_result(full_result, contract_info, output_dir, work_dir=work_dir)
        audit_doc["status"] = "failed"
        audit_doc["hard_fails"] = hard_fails
        audit_doc["schema_errors"] = schema_errs

    atomic_write_json(output_dir / "template_fidelity_audit.json", audit_doc)
    atomic_write_json(output_dir / "verification.json", audit_doc)

    if schema_errs:
        emit_error(
            "CONTRACT_SCHEMA_FAIL",
            f"result.json failed output_contract validation: {schema_errs[:3]}",
            path=str(output_dir / "result.json"),
            extra={"schema_errors": schema_errs, "status": "failed"},
        )
        return

    audit_passed = (len(hard_fails) == 0) and (overall_status == "completed" or (args.no_render and overall_status == "incomplete"))
    if hard_fails:
        next_action = "repair_plan_and_rebuild"
    elif args.no_render:
        next_action = "run_finish_with_render"
    elif overall_status != "completed":
        next_action = "review_warnings_and_improve_or_finalize"
    else:
        next_action = "done"

    payload = {
        "ok": len(hard_fails) == 0,
        "audit_passed": audit_passed,
        "next": next_action,
        "case_id": case_id,
        "build_id": build_id,
        "status": overall_status,
        "mode": mode,
        "backend": deck_state["backend"],
        "slides": rb["slide_count"],
        "pdf_rendered": render_info["pdf_rendered"],
        "png_rendered": render_info["png_rendered"],
        "png_backend": render_info.get("png_backend", ""),
        "title_jitter_mm": title_jitter_mm,
        "max_aspect_distortion": round(max_obs_dist, 4),
        "hard_fails": hard_fails,
        "warnings": warnings,
        "schema_errors": schema_errs,
        "result_json": str(output_dir / "result.json"),
        "audit_json": str(output_dir / "template_fidelity_audit.json"),
    }
    sys.stdout.write(json.dumps(payload, ensure_ascii=False) + "\n")
    sys.stdout.flush()


if __name__ == "__main__":
    main()
