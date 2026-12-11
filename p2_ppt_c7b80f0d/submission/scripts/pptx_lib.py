#!/usr/bin/env python3
"""Shared utilities for the paper-to-academic-PPT skill (v3.0).

Not intended to be invoked directly as a CLI step. Used by prepare.py,
build.py, and finish.py for multi-master OOXML parsing & theme/contrast
resolution, font mapping, sentence segmentation, dimensional number &
derivation verification, post-save PPTX read-back, contract schema
validation, and both python-pptx and pure-stdlib OOXML backends.
"""

from __future__ import annotations

import hashlib
import io
import json
import math
import os
import posixpath
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import time
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

# ---------------------------------------------------------------------------
# Constants & Error Codes
# ---------------------------------------------------------------------------

ERROR_CODES = {
    "ENV_MISSING",
    "INPUT_UNREADABLE",
    "PDF_ENCRYPTED",
    "PLAN_SCHEMA",
    "PLAN_SLIDE_COUNT",
    "SPAN_NOT_FOUND",
    "FIG_NOT_FOUND",
    "LAYOUT_MISSING",
    "RENDER_TIMEOUT",
}

ALLOWED_ROLES = {
    "title",
    "problem",
    "method",
    "result",
    "limitation",
    "conclusion",
    "section",
    "references",
    "backup",
}

CORE_ROLES = ["problem", "method", "result", "limitation", "conclusion"]

ALLOWED_DERIVATION_OPS = {"ratio", "diff", "pct_change", "sum", "mean"}

FONT_MIN_PT = {
    "title": 20.0,
    "body": 12.0,
    "footnote": 10.0,
    "table": 11.0,
}

METRIC_FONT_MAP: Dict[str, List[str]] = {
    "calibri": ["Carlito", "Liberation Sans", "DejaVu Sans"],
    "cambria": ["Caladea", "Liberation Serif", "DejaVu Serif"],
    "arial": ["Liberation Sans", "Arimo", "DejaVu Sans", "Helvetica"],
    "times new roman": ["Liberation Serif", "Tinos", "DejaVu Serif", "Times"],
    "courier new": ["Liberation Mono", "Cousine", "DejaVu Sans Mono"],
    "helvetica": ["Liberation Sans", "Arimo", "DejaVu Sans"],
    "helvetica neue": ["Liberation Sans", "Arimo", "DejaVu Sans"],
    "segoe ui": ["Liberation Sans", "Carlito", "DejaVu Sans"],
    "georgia": ["Caladea", "Liberation Serif", "DejaVu Serif"],
    "tahoma": ["Liberation Sans", "DejaVu Sans"],
    "verdana": ["DejaVu Sans", "Liberation Sans"],
}

METRIC_COMPATIBLE_PAIRS: Set[Tuple[str, str]] = {
    ("calibri", "carlito"),
    ("cambria", "caladea"),
    ("arial", "liberation sans"),
    ("arial", "arimo"),
    ("times new roman", "liberation serif"),
    ("times new roman", "tinos"),
    ("courier new", "liberation mono"),
    ("courier new", "cousine"),
    ("helvetica", "liberation sans"),
    ("helvetica", "arimo"),
}

CJK_FONT_PREFERENCE: List[str] = [
    "Noto Sans CJK SC",
    "Noto Sans SC",
    "Source Han Sans SC",
    "Source Han Sans CN",
    "WenQuanYi Micro Hei",
    "WenQuanYi Zen Hei",
    "PingFang SC",
    "Heiti SC",
    "Noto Serif CJK SC",
    "Microsoft YaHei",
    "SimHei",
    "Songti SC",
    "STHeiti",
    "STSong",
    "Droid Sans Fallback",
    "Arial Unicode MS",
]

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

RELTYPE_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
RELTYPE_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
RELTYPE_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
RELTYPE_THEME = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
RELTYPE_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
RELTYPE_NOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"
RELTYPE_NOTES_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster"

ET.register_namespace("a", A_NS)
ET.register_namespace("p", P_NS)
ET.register_namespace("r", R_NS)

EMU_PER_INCH = 914400.0
EMU_PER_PT = 12700.0


def has_python_pptx() -> bool:
    if os.environ.get("PPT_FORCE_STDLIB") == "1":
        return False
    try:
        __import__("pptx")
        return True
    except Exception:
        return False


def read_png_size(path: Path) -> Tuple[int, int]:
    """Read PNG (width, height) from IHDR header using pure stdlib (no Pillow)."""
    try:
        with path.open("rb") as f:
            header = f.read(24)
        if len(header) >= 24 and header[:8] == b"\x89PNG\r\n\x1a\n":
            w, h = struct.unpack(">II", header[16:24])
            if w > 0 and h > 0:
                return int(w), int(h)
    except Exception:
        pass
    return 800, 600


# ---------------------------------------------------------------------------
# Path & CLI Helpers
# ---------------------------------------------------------------------------


def default_paths() -> Dict[str, Path]:
    return {
        "input_dir": Path(os.environ.get("PPT_INPUT_DIR", "/input")),
        "work_dir": Path(os.environ.get("PPT_WORK_DIR", "/app/work")),
        "output_dir": Path(os.environ.get("PPT_OUTPUT_DIR", "/app/output")),
        "resources_dir": Path(__file__).resolve().parent.parent / "resources",
    }


def emit_ok(payload: Dict[str, Any]) -> None:
    out = {"ok": True}
    out.update(payload)
    sys.stdout.write(json.dumps(out, ensure_ascii=False, separators=(",", ":")) + "\n")
    sys.stdout.flush()


def emit_error(
    error_code: str,
    hint: str,
    path: Optional[str] = None,
    exit_code: int = 1,
    extra: Optional[Dict[str, Any]] = None,
) -> None:
    out: Dict[str, Any] = {
        "ok": False,
        "error_code": error_code if error_code in ERROR_CODES else error_code,
        "hint": hint,
    }
    if path is not None:
        out["path"] = path
    if extra:
        out.update(extra)
    sys.stdout.write(json.dumps(out, ensure_ascii=False, separators=(",", ":")) + "\n")
    sys.stdout.flush()
    sys.exit(exit_code)


def atomic_write_bytes(target: Path, data: bytes) -> None:
    target.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=".tmp_", dir=str(target.parent))
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(data)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp_name, target)
    except Exception:
        try:
            os.unlink(tmp_name)
        except OSError:
            pass
        raise


def atomic_write_text(target: Path, text: str) -> None:
    atomic_write_bytes(target, text.encode("utf-8"))


def atomic_write_json(target: Path, obj: Any, indent: Optional[int] = 2) -> None:
    if indent is None:
        text = json.dumps(obj, ensure_ascii=False, separators=(",", ":")) + "\n"
    else:
        text = json.dumps(obj, ensure_ascii=False, indent=indent) + "\n"
    atomic_write_text(target, text)


def read_json(path: Path, default: Any = None) -> Any:
    if not path.exists():
        return default
    with path.open("r", encoding="utf-8") as f:
        return json.load(f)


def clock_elapsed(work_dir: Path) -> int:
    clk = read_json(work_dir / "clock.json", {})
    start = clk.get("start_epoch")
    if isinstance(start, (int, float)):
        return max(0, int(round(time.time() - start)))
    return 0


# ---------------------------------------------------------------------------
# Color, Luminance, Contrast & Theme Scheme Helpers
# ---------------------------------------------------------------------------


def hex_to_rgb(hex_str: Optional[str], default: Tuple[int, int, int] = (255, 255, 255)) -> Tuple[int, int, int]:
    if not hex_str:
        return default
    s = str(hex_str).strip().lstrip("#")
    if len(s) == 6:
        try:
            return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)
        except ValueError:
            pass
    return default


def relative_luminance(rgb: Tuple[int, int, int]) -> float:
    def _lin(c: int) -> float:
        v = max(0.0, min(1.0, c / 255.0))
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4

    r, g, b = rgb
    return 0.2126 * _lin(r) + 0.7152 * _lin(g) + 0.0722 * _lin(b)


def contrast_ratio(rgb1: Tuple[int, int, int], rgb2: Tuple[int, int, int]) -> float:
    l1 = relative_luminance(rgb1)
    l2 = relative_luminance(rgb2)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def compute_theme_palette_roles(
    theme: Dict[str, Any],
    clr_map: Optional[Dict[str, str]] = None,
    bg_hex_override: Optional[str] = None,
) -> Dict[str, Any]:
    """Compute contrast-safe schemeClr roles for light and dark templates (0 hardcoded RGB)."""
    colors = (theme or {}).get("colors") or {}
    cmap = dict(clr_map or {})
    defaults_map = {
        "bg1": "lt1",
        "tx1": "dk1",
        "bg2": "lt2",
        "tx2": "dk2",
        "accent1": "accent1",
        "accent2": "accent2",
        "accent3": "accent3",
        "accent4": "accent4",
        "accent5": "accent5",
        "accent6": "accent6",
    }
    for k, v in defaults_map.items():
        cmap.setdefault(k, v)

    def _resolve_hex(role: str, fallback: str) -> str:
        mapped = cmap.get(role, role)
        return colors.get(mapped) or colors.get(role) or fallback

    bg_hex = bg_hex_override or _resolve_hex("bg1", "#FFFFFF")
    tx_hex = _resolve_hex("tx1", "#111827")
    lt1_hex = colors.get("lt1", "#FFFFFF")
    dk1_hex = colors.get("dk1", "#111827")
    acc1_hex = _resolve_hex("accent1", "#1D4ED8")
    acc2_hex = _resolve_hex("accent2", "#047857")

    bg_rgb = hex_to_rgb(bg_hex, (255, 255, 255))
    is_dark = relative_luminance(bg_rgb) < 0.42

    acc1_rgb = hex_to_rgb(acc1_hex, (29, 78, 216))
    lt1_rgb = hex_to_rgb(lt1_hex, (255, 255, 255))
    dk1_rgb = hex_to_rgb(dk1_hex, (17, 24, 39))

    # Choose header text schemeClr on top of accent1 for max WCAG contrast
    header_text_scheme = "lt1" if contrast_ratio(acc1_rgb, lt1_rgb) >= contrast_ratio(acc1_rgb, dk1_rgb) else "dk1"

    # Choose body/card text schemeClr against canvas bg
    tx_rgb = hex_to_rgb(tx_hex, (17, 24, 39))
    if contrast_ratio(bg_rgb, tx_rgb) >= 4.0:
        body_text_scheme = "tx1"
    else:
        body_text_scheme = "lt1" if contrast_ratio(bg_rgb, lt1_rgb) >= contrast_ratio(bg_rgb, dk1_rgb) else "dk1"

    # Choose muted text modifiers
    if is_dark:
        card_fill = {"scheme": "accent1", "lumMod": 22000, "lumOff": 12000}
        card_fill_alt = {"scheme": "accent2", "lumMod": 24000, "lumOff": 12000}
        zebra_fill = {"scheme": "bg2", "lumMod": 100000, "lumOff": 0} if relative_luminance(hex_to_rgb(_resolve_hex("bg2", "#1F2937"))) < 0.35 else {"scheme": "accent1", "lumMod": 16000, "lumOff": 8000}
        ours_fill = {"scheme": "accent2", "lumMod": 30000, "lumOff": 14000}
        border_cfg = {"scheme": "accent1", "lumMod": 65000, "lumOff": 20000}
        kpi_val_scheme = "accent1" if contrast_ratio(acc1_rgb, bg_rgb) >= 3.2 else body_text_scheme
        leadin_scheme = "accent1" if contrast_ratio(acc1_rgb, bg_rgb) >= 3.2 else body_text_scheme
    else:
        card_fill = {"scheme": "accent1", "lumMod": 10000, "lumOff": 90000}
        card_fill_alt = {"scheme": "accent2", "lumMod": 12000, "lumOff": 88000}
        zebra_fill = {"scheme": "accent1", "lumMod": 6000, "lumOff": 94000}
        ours_fill = {"scheme": "accent2", "lumMod": 16000, "lumOff": 84000}
        border_cfg = {"scheme": "accent1", "lumMod": 30000, "lumOff": 70000}
        kpi_val_scheme = "accent1" if contrast_ratio(acc1_rgb, bg_rgb) >= 3.0 else body_text_scheme
        leadin_scheme = "accent1" if contrast_ratio(acc1_rgb, bg_rgb) >= 3.0 else body_text_scheme

    return {
        "is_dark_bg": is_dark,
        "bg_hex": bg_hex,
        "tx_hex": tx_hex,
        "accent1_hex": acc1_hex,
        "accent2_hex": acc2_hex,
        "header_fill": {"scheme": "accent1"},
        "header_text_scheme": header_text_scheme,
        "body_text_scheme": body_text_scheme,
        "title_scheme": body_text_scheme,
        "muted_scheme": body_text_scheme,
        "card_fill": card_fill,
        "card_fill_alt": card_fill_alt,
        "zebra_fill": zebra_fill,
        "ours_fill": ours_fill,
        "border": border_cfg,
        "accent_bar_1": {"scheme": "accent1"},
        "accent_bar_2": {"scheme": "accent2"},
        "kpi_val_scheme": kpi_val_scheme,
        "leadin_scheme": leadin_scheme,
    }


def _append_scheme_clr_children(parent_el: Any, scheme_cfg: Dict[str, Any], ns_factory: Any) -> Any:
    sclr = ns_factory("schemeClr", {"val": str(scheme_cfg["scheme"])})
    parent_el.append(sclr)
    if scheme_cfg.get("lumMod"):
        sclr.append(ns_factory("lumMod", {"val": str(int(scheme_cfg["lumMod"]))}))
    if scheme_cfg.get("lumOff"):
        sclr.append(ns_factory("lumOff", {"val": str(int(scheme_cfg["lumOff"]))}))
    if scheme_cfg.get("tint"):
        sclr.append(ns_factory("tint", {"val": str(int(scheme_cfg["tint"]))}))
    if scheme_cfg.get("shade"):
        sclr.append(ns_factory("shade", {"val": str(int(scheme_cfg["shade"]))}))
    return sclr


def apply_scheme_fill_lxml(parent_pr: Any, scheme_cfg: Dict[str, Any]) -> None:
    """Write <a:solidFill><a:schemeClr .../></a:solidFill> on an lxml spPr or tcPr element."""
    from lxml import etree

    q = lambda t: f"{{{A_NS}}}{t}"
    for tag in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"):
        old = parent_pr.find(q(tag))
        if old is not None:
            parent_pr.remove(old)
    sf = etree.Element(q("solidFill"))
    _append_scheme_clr_children(sf, scheme_cfg, lambda t, a: etree.Element(q(t), a))
    # Insert before ln / effectLst in spPr or before extLst in tcPr
    after = {q("ln"), q("effectLst"), q("effectDag"), q("scene3d"), q("sp3d"), q("extLst")}
    idx = next((i for i, c in enumerate(list(parent_pr)) if c.tag in after), len(parent_pr))
    parent_pr.insert(idx, sf)


def apply_scheme_line_lxml(sp_pr: Any, scheme_cfg: Optional[Dict[str, Any]], width_pt: float = 0.75) -> None:
    """Write <a:ln> with schemeClr or noFill on an lxml spPr element."""
    from lxml import etree

    q = lambda t: f"{{{A_NS}}}{t}"
    old = sp_pr.find(q("ln"))
    if old is not None:
        sp_pr.remove(old)
    ln = etree.Element(q("ln"), {"w": str(int(round(width_pt * EMU_PER_PT)))})
    if scheme_cfg is None:
        ln.append(etree.Element(q("noFill")))
    else:
        sf = etree.Element(q("solidFill"))
        _append_scheme_clr_children(sf, scheme_cfg, lambda t, a: etree.Element(q(t), a))
        ln.append(sf)
    after = {q("effectLst"), q("effectDag"), q("scene3d"), q("sp3d"), q("extLst")}
    idx = next((i for i, c in enumerate(list(sp_pr)) if c.tag in after), len(sp_pr))
    sp_pr.insert(idx, ln)


def apply_scheme_font_color_lxml(run: Any, scheme_name: str, lum_mod: Optional[int] = None, lum_off: Optional[int] = None) -> None:
    """Set run font color to <a:solidFill><a:schemeClr val="..."/></a:solidFill> in ECMA-376 order."""
    from lxml import etree

    q = lambda t: f"{{{A_NS}}}{t}"
    r_pr = run._r.get_or_add_rPr()
    for tag in ("noFill", "solidFill", "gradFill"):
        old = r_pr.find(q(tag))
        if old is not None:
            r_pr.remove(old)
    sf = etree.Element(q("solidFill"))
    cfg: Dict[str, Any] = {"scheme": scheme_name}
    if lum_mod:
        cfg["lumMod"] = lum_mod
    if lum_off:
        cfg["lumOff"] = lum_off
    _append_scheme_clr_children(sf, cfg, lambda t, a: etree.Element(q(t), a))
    # In rPr: ln -> fill -> effect -> highlight -> ... -> latin -> ea -> cs
    after = {
        q("effectLst"), q("effectDag"), q("highlight"), q("uLnTx"), q("uLn"),
        q("uFillTx"), q("uFill"), q("latin"), q("ea"), q("cs"), q("sym"),
        q("hlinkClick"), q("hlinkMouseOver"), q("rtl"), q("extLst"),
    }
    idx = next((i for i, c in enumerate(list(r_pr)) if c.tag in after), len(r_pr))
    r_pr.insert(idx, sf)


def make_scheme_fill_et(scheme_cfg: Dict[str, Any]) -> ET.Element:
    q = lambda t: f"{{{A_NS}}}{t}"
    sf = ET.Element(q("solidFill"))
    _append_scheme_clr_children(sf, scheme_cfg, lambda t, a: ET.Element(q(t), a))
    return sf


def make_scheme_line_et(scheme_cfg: Optional[Dict[str, Any]], width_pt: float = 0.75) -> ET.Element:
    q = lambda t: f"{{{A_NS}}}{t}"
    ln = ET.Element(q("ln"), {"w": str(int(round(width_pt * EMU_PER_PT)))})
    if scheme_cfg is None:
        ET.SubElement(ln, q("noFill"))
    else:
        ln.append(make_scheme_fill_et(scheme_cfg))
    return ln


# ---------------------------------------------------------------------------
# Font Discovery & Mapping
# ---------------------------------------------------------------------------


def discover_fonts() -> Dict[str, Any]:
    """Return installed font families from fc-list and selected CJK font."""
    fc = shutil.which("fc-list")
    families: Set[str] = set()
    if fc:
        try:
            proc = subprocess.run(
                [fc, ":", "family"],
                capture_output=True,
                text=True,
                timeout=10,
                check=False,
            )
            if proc.returncode == 0:
                for line in proc.stdout.splitlines():
                    for fam in line.split(","):
                        fam = fam.strip()
                        if fam:
                            families.add(fam)
        except Exception:
            pass

    lower_map = {f.lower(): f for f in families}
    cjk_font: Optional[str] = None
    for cand in CJK_FONT_PREFERENCE:
        if cand.lower() in lower_map:
            cjk_font = lower_map[cand.lower()]
            break
    if cjk_font is None:
        for f in sorted(families):
            fl = f.lower()
            if any(k in fl for k in ("cjk", "noto sans sc", "han sans", "pingfang", "heiti", "song", "wqy", "yahei")):
                cjk_font = f
                break

    return {
        "fc_list_available": bool(fc),
        "installed_count": len(families),
        "families_lower": sorted(lower_map.keys()),
        "lower_to_exact": lower_map,
        "cjk_font": cjk_font,
    }


def resolve_latin_font(requested: Optional[str], font_info: Dict[str, Any]) -> Tuple[Optional[str], bool, bool]:
    """Resolve a requested Latin font against installed fonts.

    Returns (resolved_font_or_None_if_keep, substituted, metric_compatible).
    """
    if not requested:
        return None, False, True
    req_clean = requested.strip()
    if not req_clean or req_clean.startswith("+"):
        return None, False, True
    lower_to_exact = font_info.get("lower_to_exact") or {}
    req_low = req_clean.lower()
    if req_low in lower_to_exact:
        return None, False, True

    cands = METRIC_FONT_MAP.get(req_low, ["Liberation Sans", "Carlito", "DejaVu Sans"])
    for idx, cand in enumerate(cands):
        if cand.lower() in lower_to_exact:
            exact = lower_to_exact[cand.lower()]
            metric_ok = (req_low, cand.lower()) in METRIC_COMPATIBLE_PAIRS or (idx == 0 and req_low in METRIC_FONT_MAP)
            return exact, True, metric_ok
    return None, False, False


def contains_cjk(text: str) -> bool:
    return bool(re.search(r"[\u4e00-\u9fff\u3400-\u4dbf\uf900-\ufaff]", text or ""))


# ---------------------------------------------------------------------------
# Sentence Segmentation & Span Helpers
# ---------------------------------------------------------------------------

_ABBREV_PATTERN = re.compile(
    r"\b(Fig|Figs|Tab|Tabs|Eq|Eqs|Sec|Secs|Ref|Refs|Ch|App|Alg|Prop|Thm|Def|Lem|"
    r"Dr|Prof|Mr|Mrs|Ms|Jr|Sr|No|Vol|pp|approx|resp|cf|vs|etc|al|e\.g|i\.e|w\.r\.t|a\.k\.a)\.",
    re.IGNORECASE,
)


def clean_pdf_text(text: str) -> str:
    if not text:
        return ""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"([A-Za-z])-\n([a-z])", r"\1\2", text)
    text = re.sub(r"[ \t]+\n", "\n", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def segment_sentences(page_text: str) -> List[str]:
    """Segment one page/document into clean sentences protecting abbreviations & decimals."""
    cleaned = clean_pdf_text(page_text)
    if not cleaned:
        return []

    DOT_PH = "\uE000"
    paragraphs = [p.strip() for p in re.split(r"\n\s*\n", cleaned) if p.strip()]
    sentences: List[str] = []

    for para in paragraphs:
        p = re.sub(r"\s*\n\s*", " ", para)
        p = re.sub(r"\s+", " ", p).strip()
        if not p:
            continue

        masked = re.sub(r"\be\.g\.", f"e{DOT_PH}g{DOT_PH}", p, flags=re.IGNORECASE)
        masked = re.sub(r"\bi\.e\.", f"i{DOT_PH}e{DOT_PH}", masked, flags=re.IGNORECASE)
        masked = re.sub(r"\bw\.r\.t\.", f"w{DOT_PH}r{DOT_PH}t{DOT_PH}", masked, flags=re.IGNORECASE)
        masked = re.sub(r"\ba\.k\.a\.", f"a{DOT_PH}k{DOT_PH}a{DOT_PH}", masked, flags=re.IGNORECASE)
        masked = re.sub(r"\bU\.S\.", f"U{DOT_PH}S{DOT_PH}", masked)
        masked = re.sub(r"\bU\.K\.", f"U{DOT_PH}K{DOT_PH}", masked)
        masked = _ABBREV_PATTERN.sub(lambda m: m.group(1) + DOT_PH, masked)
        masked = re.sub(r"(\d)\.(\d)", rf"\1{DOT_PH}\2", masked)
        masked = re.sub(r"\b([A-Z])\.(?=\s+[A-Z])", rf"\1{DOT_PH}", masked)
        masked = re.sub(r"^(\d{1,2})\.(?=\s+)", rf"\1{DOT_PH}", masked)

        parts = re.split(
            r"(?<=[。！？；])|(?<=[.!?])(?=\s+(?:[A-Z0-9\[\"(\u4e00-\u9fff]|$))",
            masked,
        )
        for part in parts:
            restored = part.replace(DOT_PH, ".").strip()
            if not restored:
                continue
            if sentences and len(restored) < 10 and not re.match(r"^(?:Table|Fig|Figure|图|表|\d+\.)", restored):
                sentences[-1] = (sentences[-1] + " " + restored).strip()
            else:
                sentences.append(restored)

    return sentences


def parse_span_source_page(span_id: str) -> Optional[int]:
    m = re.match(r"^(?:[A-Za-z0-9_]+-)?p(\d+)-s\d+$", (span_id or "").strip())
    if m:
        return int(m.group(1))
    return None


def load_spans(work_dir: Path) -> Dict[str, Dict[str, Any]]:
    spans_path = work_dir / "spans.jsonl"
    out: Dict[str, Dict[str, Any]] = {}
    if not spans_path.exists():
        return out
    with spans_path.open("r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            rec = json.loads(line)
            sid = rec.get("span_id")
            if sid:
                out[sid] = rec
    return out


def expand_span(span_id: str, spans_map: Dict[str, Dict[str, Any]]) -> Dict[str, Any]:
    """Expand a span_id preserving source_file, source_page, section, quote, and is_ocr."""
    rec = spans_map.get(span_id)
    if rec is None:
        return {
            "span_id": span_id,
            "source_file": "",
            "source_page": parse_span_source_page(span_id),
            "quote": "",
        }
    out: Dict[str, Any] = {
        "span_id": span_id,
        "source_file": str(rec.get("source_file") or ""),
        "source_page": int(rec.get("source_page") or 0),
        "quote": str(rec.get("text", "")),
    }
    if rec.get("section"):
        out["section"] = str(rec["section"])
    if rec.get("is_ocr") or rec.get("ocr"):
        out["is_ocr"] = True
    return out


# ---------------------------------------------------------------------------
# Dimensional Number Normalization, Extraction & Derivation Verification
# ---------------------------------------------------------------------------

_NUM_TOKEN_RE = re.compile(
    r"(?<![A-Za-z0-9_])"
    r"([+\-−–]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?(?:[eE][+\-]?\d+)?)"
    r"(\s*(?:%|pp|pts|个百分点|百分点|×|x|X|倍|ms|us|μs|ns|sec|s|min|hr|h|GB|MB|KB|TB|GHz|MHz|kHz|Hz|mm|cm|km|px|pt|dB|°C|tok/s|tokens/s|M|B|K))?"
    r"(?![A-Za-z0-9_])"
)

_UNIT_CANON = {
    "%": "%",
    "pp": "pp",
    "pts": "pp",
    "百分点": "pp",
    "个百分点": "pp",
    "×": "x",
    "x": "x",
    "X": "x",
    "倍": "x",
    "-fold": "x",
    "fold": "x",
    "ns": "ns",
    "us": "us",
    "μs": "us",
    "ms": "ms",
    "s": "s",
    "sec": "s",
    "secs": "s",
    "min": "min",
    "mins": "min",
    "h": "h",
    "hr": "h",
    "b": "bytes",
    "kb": "kb",
    "mb": "mb",
    "gb": "gb",
    "tb": "tb",
    "hz": "hz",
    "khz": "khz",
    "mhz": "mhz",
    "ghz": "ghz",
    "mm": "mm",
    "cm": "cm",
    "m": "m",
    "km": "km",
    "px": "px",
    "pt": "pt",
    "db": "db",
    "°c": "c",
    "tok/s": "tok/s",
    "tokens/s": "tok/s",
    "k": "k",
    "m_mag": "m_mag",
    "b_mag": "b_mag",
}

# Physical dimension -> canonical conversion factor to dimension base unit
_UNIT_DIM_FACTOR: Dict[str, Tuple[str, float]] = {
    # Time -> seconds
    "ns": ("time", 1e-9),
    "us": ("time", 1e-6),
    "ms": ("time", 1e-3),
    "s": ("time", 1.0),
    "min": ("time", 60.0),
    "h": ("time", 3600.0),
    # Memory -> bytes (binary 1024-step)
    "bytes": ("memory", 1.0),
    "kb": ("memory", 1024.0),
    "mb": ("memory", 1024.0 ** 2),
    "gb": ("memory", 1024.0 ** 3),
    "tb": ("memory", 1024.0 ** 4),
    # Frequency -> Hz
    "hz": ("freq", 1.0),
    "khz": ("freq", 1e3),
    "mhz": ("freq", 1e6),
    "ghz": ("freq", 1e9),
    # Length -> meters
    "mm": ("length", 1e-3),
    "cm": ("length", 1e-2),
    "m": ("length", 1.0),
    "km": ("length", 1e3),
    # Throughput -> tok/s
    "tok/s": ("throughput", 1.0),
    # Percentage / percentage points
    "%": ("percent", 1.0),
    "pp": ("percent_diff", 1.0),
    # Multiplier
    "x": ("multiplier", 1.0),
    # Other distinct units
    "db": ("db", 1.0),
    "c": ("temp_c", 1.0),
    "px": ("px", 1.0),
    "pt": ("pt", 1.0),
    # Dimensionless magnitude suffixes
    "k": ("count", 1e3),
    "m_mag": ("count", 1e6),
    "b_mag": ("count", 1e9),
}


def canonicalize_unit(raw_unit: str) -> str:
    s = (raw_unit or "").strip()
    if not s:
        return ""
    # Case-sensitive distinction for K/M/B magnitude vs m (meters) / b (bytes)
    if s == "M":
        return "m_mag"
    if s == "B":
        return "b_mag"
    if s == "K":
        return "k"
    if s in _UNIT_CANON:
        return _UNIT_CANON[s]
    return _UNIT_CANON.get(s.lower(), s.lower())


def unit_dimension_and_factor(unit: str) -> Tuple[str, float]:
    """Return (dimension_name, factor_to_base_unit). Unitless -> ('', 1.0)."""
    u = canonicalize_unit(unit)
    if not u:
        return "", 1.0
    if u in _UNIT_DIM_FACTOR:
        return _UNIT_DIM_FACTOR[u]
    return f"custom:{u}", 1.0


def convert_unit_value(val: float, from_unit: str, to_unit: str) -> Optional[float]:
    """Convert value between two compatible units; return None if dimensions differ."""
    fu = canonicalize_unit(from_unit)
    tu = canonicalize_unit(to_unit)
    if fu == tu:
        return val
    d1, f1 = unit_dimension_and_factor(fu)
    d2, f2 = unit_dimension_and_factor(tu)
    if d1 and d1 == d2:
        return val * (f1 / f2)
    return None


_WHITELIST_CONTEXT_PATTERNS = [
    re.compile(
        r"(?:Fig(?:ure)?s?\.?|Tab(?:le)?s?\.?|Sec(?:tion)?s?\.?|Eq(?:uation)?s?\.?|"
        r"Alg(?:orithm)?\.?|Appendix|App\.?|Slide|Page|Part|Step|Phase|Stage|Tier|Layer|Level|"
        r"图|表|节|式|章|页|第)\s*\d+(?:\.\d+)*[a-zA-Z]?",
        re.IGNORECASE,
    ),
    re.compile(
        r"\b(?:Top-\d+|top-\d+|\d+-shot|\d+-way|\d+-gram|\d+[Dd]|L[012]|"
        r"(?:FP|BF|INT|NF)\d+|"
        r"[A-Za-z]+\d*(?:\.\d+)*(?:[-_/][A-Za-z]*\d+(?:\.\d+)*[A-Za-z]?)+|"
        r"[A-Za-z]+\d+(?:\.\d+)*[A-Za-z]?)\b"
    ),
    re.compile(r"\[\s*\d+(?:\s*[,–\-]\s*\d+)*\s*\]"),
    re.compile(r"\b(?:19|20)\d{2}[a-z]?\b"),
    re.compile(r"\b(?:[A-Za-z0-9_]+-)?p\d+-s\d+\b"),
    re.compile(r"(?:^|\n)\s*\(?\d{1,2}[\.\)]\s+"),
]


def normalize_num_str(raw: str, strip_trailing_zero: bool = False) -> str:
    if raw is None:
        return ""
    s = str(raw).strip()
    s = s.replace("\u2212", "-").replace("\u2013", "-").replace("\u2014", "-")
    s = s.replace("\u00a0", " ").replace("\u2009", "").replace("\u202f", "")
    s = s.replace("×", "x").replace("✕", "x").replace("✖", "x")
    s = re.sub(r"\s+", "", s)
    s = re.sub(r"(?<=\d),(?=\d{3}(?:\D|$))", "", s)
    if strip_trailing_zero:
        s = re.sub(r"(\d)\.0+(?=\D|$)", r"\1", s)
    if s.startswith("+"):
        s = s[1:]
    return s


def parse_number_value(raw: str) -> Tuple[Optional[float], str, int]:
    """Parse number string into (float_val, canonical_unit, decimal_places).

    Preserves trailing .0 precision (e.g. '4.0' -> decimals=1, NOT 0) and exact
    physical/semantic unit ('%', 'pp', 'x', 'ms', 's', 'gb', etc.).
    """
    norm = normalize_num_str(raw, strip_trailing_zero=False)
    if not norm:
        return None, "", 0
    m = re.match(r"^([+\-]?\d+(?:\.\d+)?(?:[eE][+\-]?\d+)?)(.*)$", norm)
    if not m:
        return None, "", 0
    core = m.group(1)
    suffix = m.group(2).strip()
    try:
        val = float(core)
    except ValueError:
        return None, "", 0
    unit = canonicalize_unit(suffix)
    mantissa = core.split("e")[0].split("E")[0]
    dec = len(mantissa.split(".")[1]) if "." in mantissa else 0
    return val, unit, dec


def extract_numbers_from_text(text: str, apply_whitelist: bool = False) -> List[Dict[str, Any]]:
    """Extract numeric tokens with sign & unit, optionally masking whitelisted structural numbers."""
    if not text:
        return []
    work = text
    if apply_whitelist:
        for pat in _WHITELIST_CONTEXT_PATTERNS:
            work = pat.sub(lambda m: " " * len(m.group(0)), work)

    found: List[Dict[str, Any]] = []
    for m in _NUM_TOKEN_RE.finditer(work):
        num_part = m.group(1)
        unit_part = (m.group(2) or "").strip()
        raw = f"{num_part} {unit_part}".strip() if (unit_part and unit_part[0].isalpha()) else f"{num_part}{unit_part}"
        val, unit, dec = parse_number_value(raw)
        if val is None:
            continue
        found.append(
            {
                "raw": raw,
                "norm": normalize_num_str(raw, strip_trailing_zero=False),
                "value": val,
                "unit": unit,
                "decimals": dec,
                "start": m.start(),
                "end": m.end(),
            }
        )
    return found


def numbers_equivalent(raw_a: str, raw_b: str, header_unit: str = "") -> bool:
    """Strict sign- and dimension-aware numeric equivalence comparator.

    - Supports valid physical unit conversions (e.g. 20 ms == 0.02 s, 1000 ms == 1 s).
    - Supports percentage-point ('pp') equivalence with unitless/percent deltas.
    - Supports header-implied table units (e.g. cell '98.1' under header 'Acc (%)' == '98.1%').
    - Strictly rejects cross-dimension or sign mismatches (e.g. 98 ms vs 98 s, 20 ms vs 20 GB, 5 vs -5).
    """
    va, ua, _ = parse_number_value(raw_a)
    vb, ub, _ = parse_number_value(raw_b)
    if va is None or vb is None:
        return normalize_num_str(raw_a, True).lower() == normalize_num_str(raw_b, True).lower()

    hu = canonicalize_unit(header_unit)
    if ub == "" and hu:
        ub = hu

    # Signs must strictly match (0.0 == -0.0)
    if (va < 0) != (vb < 0) and not (abs(va) < 1e-12 and abs(vb) < 1e-12):
        return False

    # Same unit (including both unitless)
    if ua == ub:
        return math.isclose(va, vb, rel_tol=1e-5, abs_tol=1e-5)

    # Same physical dimension conversion (e.g. 20 ms <-> 0.02 s, 1500 mm <-> 1.5 m)
    da, fa = unit_dimension_and_factor(ua)
    db, fb = unit_dimension_and_factor(ub)
    if da and da == db:
        return math.isclose(va * fa, vb * fb, rel_tol=1e-4, abs_tol=1e-6)

    # Count suffix vs plain number (e.g. 16K <-> 16000)
    if (da == "count" and ub == "") or (db == "count" and ua == ""):
        return math.isclose(va * fa, vb * fb, rel_tol=1e-4, abs_tol=1e-4)

    # Dimensionless vs multiplier ('4.1' vs '4.1x')
    if {ua, ub} == {"", "x"}:
        return math.isclose(va, vb, rel_tol=1e-5, abs_tol=1e-5)

    # Percentage points ('10 pp') vs unitless ('10') ONLY (never equate '10 pp' with relative '10%'!)
    if {ua, ub} == {"pp", ""}:
        return math.isclose(va, vb, rel_tol=1e-4, abs_tol=1e-4)

    # Same-span percent <-> decimal equivalence: 98% <-> 0.98
    if ua == "%" and ub == "" and 0.0 <= abs(vb) <= 1.0:
        if math.isclose(va, vb * 100.0, rel_tol=1e-4, abs_tol=1e-4):
            return True
    if ub == "%" and ua == "" and 0.0 <= abs(va) <= 1.0:
        if math.isclose(va * 100.0, vb, rel_tol=1e-4, abs_tol=1e-4):
            return True

    # Allow declared unitless value (e.g. '34.2' from '34.2 tok/s' or table cell '98.1' from '98.1%')
    # ONLY when declared side (ua) is unitless and source side (ub) has a unit!
    if ua == "" and ub != "" and math.isclose(va, vb, rel_tol=1e-5, abs_tol=1e-5):
        return True

    return False


_STRUCTURAL_REF_PATTERNS = [
    re.compile(
        r"(?:Fig(?:ure)?s?\.?|Tab(?:le)?s?\.?|Sec(?:tion)?s?\.?|Eq(?:uation)?s?\.?|"
        r"Alg(?:orithm)?\.?|Appendix|App\.?|Slide|Page|图|表|节|式|章)\s*\d+(?:\.\d+)*[a-zA-Z]?",
        re.IGNORECASE,
    ),
    re.compile(r"\[\s*\d+(?:\s*[,–\-]\s*\d+)*\s*\]"),
]


def number_matches_text(target_raw: str, source_text: str, header_unit: str = "") -> bool:
    """Check whether target_raw matches any number in source_text with strict unit & sign checks."""
    if not target_raw or not source_text:
        return False
    t_val, _, _ = parse_number_value(target_raw)
    if t_val is None:
        return normalize_num_str(target_raw, True).lower() in normalize_num_str(source_text, True).lower()

    masked_src = source_text
    for pat in _STRUCTURAL_REF_PATTERNS:
        masked_src = pat.sub(lambda m: " " * len(m.group(0)), masked_src)

    candidates = extract_numbers_from_text(masked_src, apply_whitelist=False)
    for c in candidates:
        if numbers_equivalent(target_raw, c["raw"], header_unit=header_unit):
            return True
    return False


def _match_number_and_source_unit(target_raw: str, source_text: str, header_unit: str = "") -> Tuple[bool, str]:
    """Match target_raw in source_text and return (matched, effective_source_unit)."""
    if not target_raw or not source_text:
        return False, ""
    masked_src = source_text
    for pat in _STRUCTURAL_REF_PATTERNS:
        masked_src = pat.sub(lambda m: " " * len(m.group(0)), masked_src)
    t_val, t_unit, _ = parse_number_value(target_raw)
    if t_val is None:
        return False, ""
    candidates = extract_numbers_from_text(masked_src, apply_whitelist=False)
    hu = canonicalize_unit(header_unit)
    for c in candidates:
        if numbers_equivalent(target_raw, c["raw"], header_unit=hu):
            eff_u = t_unit or c["unit"] or hu
            return True, eff_u
    return False, ""


def extract_header_unit(header_text: str) -> str:
    """Extract implied measurement unit from a column header like 'Acc (%)' or 'Latency (ms)'."""
    if not header_text:
        return ""
    m = re.search(r"[\(（\[]\s*([^)）\]]+)\s*[\)）\]]", header_text)
    if m:
        inner = m.group(1).strip()
        u = canonicalize_unit(inner)
        if u in _UNIT_DIM_FACTOR:
            return u
    if "%" in header_text:
        return "%"
    for tok in ("tok/s", "tokens/s", "ms", "us", "ns", "GB", "MB", "KB", "TB", "GHz", "MHz", "dB", "pp"):
        if re.search(rf"(?<![A-Za-z]){re.escape(tok)}(?![A-Za-z])", header_text):
            return canonicalize_unit(tok)
    return ""


def lookup_table_cell_ex(
    tables_map: Dict[str, Any],
    table_id: str,
    row_spec: Any,
    col_spec: Any,
) -> Tuple[bool, Optional[str], str, str]:
    """Look up a cell in tables.json with unique-match enforcement and header unit extraction.

    Returns (ok, cell_text, header_unit, msg).
    """
    tbl = tables_map.get(table_id)
    if not tbl:
        return False, None, "", f"Table {table_id} not found in tables.json"
    headers: List[str] = [str(h or "").strip() for h in (tbl.get("headers") or [])]
    col_ids: List[str] = [str(c) for c in (tbl.get("col_ids") or [])]
    row_ids: List[str] = [str(r) for r in (tbl.get("row_ids") or [])]
    header_units: List[str] = [str(u or "") for u in (tbl.get("header_units") or [])]
    rows: List[List[str]] = tbl.get("rows") or []
    if not rows:
        return False, None, "", f"Table {table_id} has no extracted rows"

    # Resolve column index uniquely
    col_idx: Optional[int] = None
    if isinstance(col_spec, int) and not isinstance(col_spec, bool):
        n_cols = len(headers) or len(rows[0])
        if 0 <= col_spec < n_cols:
            col_idx = col_spec
        elif 1 <= col_spec <= n_cols:
            col_idx = col_spec - 1
    else:
        col_s = str(col_spec or "").strip()
        col_low = col_s.lower()
        if col_s in col_ids:
            col_idx = col_ids.index(col_s)
        else:
            exact_hits = [i for i, h in enumerate(headers) if h.lower() == col_low]
            if len(exact_hits) == 1:
                col_idx = exact_hits[0]
            elif len(exact_hits) > 1:
                return False, None, "", f"Ambiguous column '{col_spec}' matches multiple columns in {table_id}"
            else:
                # Try matching stripped of parenthetical unit, e.g. 'Acc' matches 'Acc (%)'
                base_hits = [
                    i
                    for i, h in enumerate(headers)
                    if re.sub(r"\s*[\(（\[][^)）\]]*[\)）\]]", "", h).strip().lower() == col_low
                ]
                if len(base_hits) == 1:
                    col_idx = base_hits[0]
                else:
                    sub_hits = [i for i, h in enumerate(headers) if col_low and col_low in h.lower()]
                    if len(sub_hits) == 1:
                        col_idx = sub_hits[0]
                    elif len(sub_hits) > 1:
                        return False, None, "", f"Ambiguous column '{col_spec}' matches {[headers[i] for i in sub_hits]} in {table_id}"
                    elif col_low.isdigit():
                        ci = int(col_low)
                        if 0 <= ci < len(rows[0]):
                            col_idx = ci

    if col_idx is None:
        return False, None, "", f"Column '{col_spec}' not found in {table_id} headers={headers}"

    # Resolve row index uniquely (1-based data row index, row_id, or unique row label)
    row_idx: Optional[int] = None
    if isinstance(row_spec, int) and not isinstance(row_spec, bool):
        if row_spec == 0 and len(rows) > 0:
            row_idx = 0
        elif 1 <= row_spec <= len(rows):
            row_idx = row_spec - 1
    else:
        rs = str(row_spec or "").strip()
        rs_low = rs.lower()
        if rs in row_ids:
            row_idx = row_ids.index(rs)
        elif rs_low.isdigit():
            ri = int(rs_low)
            if 1 <= ri <= len(rows):
                row_idx = ri - 1
        else:
            exact_r = [i for i, r in enumerate(rows) if r and str(r[0]).strip().lower() == rs_low]
            if len(exact_r) == 1:
                row_idx = exact_r[0]
            elif len(exact_r) > 1:
                return False, None, "", f"Ambiguous row '{row_spec}' in {table_id}"
            else:
                sub_r = [i for i, r in enumerate(rows) if r and rs_low and rs_low in str(r[0]).strip().lower()]
                if len(sub_r) == 1:
                    row_idx = sub_r[0]
                elif len(sub_r) > 1:
                    return False, None, "", f"Ambiguous row '{row_spec}' matches {[rows[i][0] for i in sub_r]} in {table_id}"

    if row_idx is None or row_idx < 0 or row_idx >= len(rows):
        return False, None, "", f"Row '{row_spec}' out of range in {table_id} (rows={len(rows)})"

    row_vals = rows[row_idx]
    if col_idx >= len(row_vals):
        return False, None, "", f"Column index {col_idx} out of range for row {row_spec} in {table_id}"

    h_unit = ""
    if col_idx < len(header_units) and header_units[col_idx]:
        h_unit = header_units[col_idx]
    elif col_idx < len(headers):
        h_unit = extract_header_unit(headers[col_idx])

    return True, str(row_vals[col_idx]).strip(), h_unit, "ok"


def lookup_table_cell(
    tables_map: Dict[str, Any],
    table_id: str,
    row_spec: Any,
    col_spec: Any,
) -> Tuple[bool, Optional[str], str]:
    ok, cell, _, msg = lookup_table_cell_ex(tables_map, table_id, row_spec, col_spec)
    return ok, cell, msg


def verify_derivation(
    declared_raw: str,
    derivation: Dict[str, Any],
    spans_map: Dict[str, Dict[str, Any]],
    tables_map: Dict[str, Any],
) -> Tuple[bool, str, Optional[float]]:
    """Verify a declared derived number with strict dimensional analysis & unit conversion.

    - Converts compatible physical units before computing (e.g. 20 ms vs 10 s -> 0.02 s vs 10 s).
    - Rejects dimensionally illegal operations (e.g. 20 ms / 10 s = 2x, 20 ms - 10 s = 10 GB).
    - Uses display-precision rounding tolerance without stripping trailing '.0'.
    """
    op = str(derivation.get("op", "")).strip()
    if op not in ALLOWED_DERIVATION_OPS:
        return False, f"Unsupported derivation op '{op}'; move to uncertainty", None

    inputs = derivation.get("inputs") or []
    if not isinstance(inputs, list) or len(inputs) < 2:
        return False, f"Derivation '{op}' requires at least 2 inputs", None
    if op in ("ratio", "diff", "pct_change") and len(inputs) != 2:
        return False, f"Derivation '{op}' requires exactly 2 inputs (got {len(inputs)})", None

    vals: List[float] = []
    units: List[str] = []
    dims: List[str] = []
    factors: List[float] = []

    for idx, inp in enumerate(inputs):
        if not isinstance(inp, dict):
            return False, f"Derivation input[{idx}] must be an object", None
        iv_raw = str(inp.get("value", "")).strip()
        iv, iu, _ = parse_number_value(iv_raw)
        if iv is None:
            return False, f"Derivation input[{idx}] value '{iv_raw}' is not numeric", None

        eff_unit = iu
        if inp.get("span_id"):
            sid = str(inp["span_id"]).strip()
            rec = spans_map.get(sid)
            if not rec:
                return False, f"Derivation input[{idx}] span_id '{sid}' not found", None
            ok_m, src_u = _match_number_and_source_unit(iv_raw, rec.get("text", ""))
            if not ok_m:
                return False, f"Derivation input[{idx}] value '{iv_raw}' not found in {sid}", None
            eff_unit = iu or src_u
        elif inp.get("table"):
            ok_cell, cell_text, h_unit, msg = lookup_table_cell_ex(
                tables_map, str(inp["table"]).strip(), inp.get("row"), inp.get("col")
            )
            if not ok_cell:
                return False, f"Derivation input[{idx}] table mismatch: {msg}", None
            ok_m, src_u = _match_number_and_source_unit(iv_raw, cell_text or "", header_unit=h_unit)
            if not ok_m:
                return False, f"Derivation input[{idx}] value '{iv_raw}' mismatch with table cell '{cell_text}' (header unit '{h_unit}')", None
            eff_unit = iu or src_u
        else:
            return False, f"Derivation input[{idx}] missing span_id or table reference", None

        dim, fac = unit_dimension_and_factor(eff_unit)
        vals.append(iv)
        units.append(eff_unit)
        dims.append(dim)
        factors.append(fac)

    dec_val, dec_unit, dec_places = parse_number_value(declared_raw)
    if dec_val is None:
        return False, f"Declared derived value '{declared_raw}' is not numeric", None
    dec_dim, dec_fac = unit_dimension_and_factor(dec_unit)

    # Check dimensional compatibility across inputs
    non_empty_dims = [d for d in dims if d]
    unique_dims = set(non_empty_dims)
    if len(unique_dims) > 1:
        return (
            False,
            f"Dimensional mismatch across inputs for '{op}': units={units} (dimensions={sorted(unique_dims)})",
            None,
        )
    common_dim = next(iter(unique_dims), "")

    # Convert inputs to common base unit when dimensional units are present (e.g. ms & s -> seconds)
    if common_dim:
        if any(d == "" for d in dims):
            # One input had an explicit physical unit and another had none -> unsafe for physical dims
            if common_dim not in ("percent", "percent_diff", "multiplier", "count"):
                return (
                    False,
                    f"Unit mismatch across inputs for '{op}': mixing dimensional and unitless operands {units}",
                    None,
                )
            base_vals = list(vals)
        else:
            base_vals = [v * f for v, f in zip(vals, factors)]
    else:
        base_vals = list(vals)

    # Compute in base units
    if op == "ratio":
        if abs(base_vals[1]) < 1e-12:
            return False, "Division by zero in ratio derivation", None
        computed = base_vals[0] / base_vals[1]
        if dec_unit in ("", "x"):
            target_comp = computed
        elif dec_unit == "%":
            target_comp = computed * 100.0
        else:
            return False, f"Invalid output unit '{dec_unit}' for dimensionless ratio '{declared_raw}'", computed
        if abs(dec_val) < 1e-12 and abs(target_comp) > 1e-6:
            return (
                False,
                f"Invalid zero ratio '{declared_raw}' for nonzero computed ratio {target_comp:.4g}",
                target_comp,
            )
    elif op == "pct_change":
        if abs(base_vals[1]) < 1e-12:
            return False, "Division by zero in pct_change derivation", None
        computed = ((base_vals[0] - base_vals[1]) / base_vals[1]) * 100.0
        if dec_unit in ("%", ""):
            target_comp = computed
        else:
            return False, f"Invalid output unit '{dec_unit}' for relative pct_change '{declared_raw}' (use '%', not '{dec_unit}')", computed
    elif op in ("diff", "sum", "mean"):
        if op == "diff":
            comp_base = base_vals[0] - base_vals[1]
        elif op == "sum":
            comp_base = sum(base_vals)
        else:
            comp_base = sum(base_vals) / len(base_vals)

        # Validate output unit against input dimension
        if common_dim == "percent":
            if dec_unit not in ("%", "pp", ""):
                return False, f"Dimensional mismatch: {op} of percent inputs cannot have unit '{dec_unit}'", comp_base
            target_comp = comp_base
        elif common_dim:
            if dec_dim == "":
                # Declared unitless -> compare in first input's unit
                target_comp = comp_base / factors[0]
            elif dec_dim == common_dim:
                # Convert result to declared output unit (e.g. 20 ms - 10 ms = 0.01 s)
                target_comp = comp_base / dec_fac
            else:
                return (
                    False,
                    f"Dimensional mismatch: {op} of '{common_dim}' inputs {units} cannot produce '{dec_unit}' ({dec_dim})",
                    comp_base,
                )
        else:
            if dec_dim and dec_dim not in ("percent", "percent_diff", "multiplier", "count"):
                return (
                    False,
                    f"Dimensional mismatch: {op} of unitless inputs cannot invent physical unit '{dec_unit}'",
                    comp_base,
                )
            target_comp = comp_base
        computed = target_comp
    else:
        return False, f"Unknown op '{op}'", None

    # Tight display-precision tolerance: half-ULP at declared decimal places (no blind trailing-.0 stripping!)
    half_ulp = 0.505 * (10.0 ** (-dec_places))
    tol = max(half_ulp, 0.0025 * abs(target_comp), 1e-5)

    matched = abs(target_comp - dec_val) <= tol
    if op == "pct_change" and dec_unit == "" and not matched:
        frac_comp = target_comp / 100.0
        matched = abs(frac_comp - dec_val) <= max(half_ulp, 0.0025 * abs(frac_comp), 1e-5)

    if matched:
        return True, f"Verified {op}={target_comp:.4g} ~= {declared_raw}", target_comp
    return (
        False,
        f"Derivation mismatch: {op} computed {target_comp:.4g} (inputs={units}) vs declared '{declared_raw}' (tol={tol:.4g})",
        target_comp,
    )


# ---------------------------------------------------------------------------
# N-gram Overlap & Bilingual Speech Rate
# ---------------------------------------------------------------------------


def _zh_ngrams(text: str, n: int = 4) -> Set[str]:
    chars = re.findall(r"[\u4e00-\u9fff]", text or "")
    if len(chars) < n:
        return set()
    return {"".join(chars[i : i + n]) for i in range(len(chars) - n + 1)}


def _en_ngrams(text: str, n: int = 3) -> Set[str]:
    tokens = re.findall(r"[a-z0-9]+", (text or "").lower())
    if len(tokens) < n:
        return set()
    return {" ".join(tokens[i : i + n]) for i in range(len(tokens) - n + 1)}


def compute_notes_overlap(slide_text: str, notes_text: str) -> Dict[str, Any]:
    """Compute Chinese 4-gram and English 3-gram overlap between slide and notes."""
    s_zh = _zh_ngrams(slide_text, 4)
    n_zh = _zh_ngrams(notes_text, 4)
    zh_ratio = 0.0
    if len(s_zh) >= 3 and len(n_zh) >= 3:
        zh_ratio = len(s_zh & n_zh) / max(1, min(len(s_zh), len(n_zh)))

    s_en = _en_ngrams(slide_text, 3)
    n_en = _en_ngrams(notes_text, 3)
    en_ratio = 0.0
    if len(s_en) >= 3 and len(n_en) >= 3:
        en_ratio = len(s_en & n_en) / max(1, min(len(s_en), len(n_en)))

    return {
        "zh_4gram_overlap": round(zh_ratio, 4),
        "en_3gram_overlap": round(en_ratio, 4),
        "max_overlap": round(max(zh_ratio, en_ratio), 4),
    }


def estimate_speech_seconds(notes_text: str) -> Dict[str, Any]:
    """Estimate speaking duration: Chinese 4.5 chars/s + English 2.2 words/s."""
    zh_chars = len(re.findall(r"[\u4e00-\u9fff]", notes_text or ""))
    non_cjk = re.sub(r"[\u4e00-\u9fff]", " ", notes_text or "")
    en_words = len(re.findall(r"[A-Za-z0-9]+(?:['\-][A-Za-z0-9]+)*", non_cjk))
    sec = zh_chars / 4.5 + en_words / 2.2
    return {
        "zh_chars": zh_chars,
        "en_words": en_words,
        "estimated_seconds": round(sec, 1),
    }


# ---------------------------------------------------------------------------
# OOXML & Multi-Master Template / Theme Parsing
# ---------------------------------------------------------------------------

_OOXML_PH_TYPE_MAP = {
    "title": "TITLE",
    "ctrTitle": "CENTER_TITLE",
    "subTitle": "SUBTITLE",
    "body": "BODY",
    "obj": "OBJECT",
    "pic": "PICTURE",
    "ftr": "FOOTER",
    "sldNum": "SLIDE_NUMBER",
    "dt": "DATE",
    "chart": "CHART",
    "tbl": "TABLE",
    "dgm": "DIAGRAM",
    "clipArt": "CLIP_ART",
    "media": "MEDIA",
    "hdr": "HEADER",
    "sldImg": "SLIDE_IMAGE",
    None: "OBJECT",
}

_PH_TYPE_TO_OOXML = {
    "TITLE": "title",
    "CENTER_TITLE": "ctrTitle",
    "SUBTITLE": "subTitle",
    "BODY": "body",
    "OBJECT": None,
    "PICTURE": "pic",
    "FOOTER": "ftr",
    "SLIDE_NUMBER": "sldNum",
    "DATE": "dt",
    "CHART": "chart",
    "TABLE": "tbl",
    "DIAGRAM": "dgm",
    "CLIP_ART": "clipArt",
    "MEDIA": "media",
    "HEADER": "hdr",
}


def _rels_path_for(part_path: str) -> str:
    d, base = posixpath.split(part_path)
    return posixpath.join(d, "_rels", f"{base}.rels") if d else f"_rels/{base}.rels"


def _resolve_rel_target(source_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    src_dir = posixpath.dirname(source_part)
    return posixpath.normpath(posixpath.join(src_dir, target))


def _read_rels_map(zf: zipfile.ZipFile, part_path: str) -> Dict[str, Tuple[str, str]]:
    rp = _rels_path_for(part_path)
    if rp not in zf.namelist():
        return {}
    root = ET.fromstring(zf.read(rp))
    out: Dict[str, Tuple[str, str]] = {}
    for rel in root:
        if rel.tag.endswith("Relationship"):
            if (rel.get("TargetMode") or "").lower() == "external":
                continue
            rid = rel.get("Id")
            rtype = rel.get("Type") or ""
            tgt = rel.get("Target") or ""
            if rid:
                out[rid] = (rtype, _resolve_rel_target(part_path, tgt))
    return out


def _extract_def_rpr_sz(el: Any) -> Optional[float]:
    if el is None:
        return None
    q = lambda tag: f"{{{A_NS}}}{tag}"
    for tag in ("lvl1pPr", "defPPr"):
        ppr = el.find(q(tag))
        if ppr is not None:
            rpr = ppr.find(q("defRPr"))
            if rpr is not None and rpr.get("sz"):
                try:
                    return int(rpr.get("sz")) / 100.0
                except ValueError:
                    pass
    return None


def _has_autofit_tag(tx_body: Any) -> Optional[str]:
    if tx_body is None:
        return None
    q = lambda tag: f"{{{A_NS}}}{tag}"
    bpr = tx_body.find(q("bodyPr"))
    if bpr is None:
        return None
    for tag in ("normAutofit", "spAutoFit", "noAutofit"):
        if bpr.find(q(tag)) is not None:
            return tag
    return None


def _parse_theme_xml(xml_bytes: bytes) -> Dict[str, Any]:
    root = ET.fromstring(xml_bytes)
    q = lambda tag: f"{{{A_NS}}}{tag}"
    theme_info: Dict[str, Any] = {
        "major_latin": None,
        "major_ea": None,
        "minor_latin": None,
        "minor_ea": None,
        "colors": {},
    }
    for fam_tag, prefix in (("majorFont", "major"), ("minorFont", "minor")):
        fam = root.find(f".//{q(fam_tag)}")
        if fam is not None:
            lat = fam.find(q("latin"))
            ea = fam.find(q("ea"))
            if lat is not None and lat.get("typeface"):
                theme_info[f"{prefix}_latin"] = lat.get("typeface")
            if ea is not None and ea.get("typeface"):
                theme_info[f"{prefix}_ea"] = ea.get("typeface")
    clr = root.find(f".//{q('clrScheme')}")
    if clr is not None:
        for ch in list(clr):
            cname = ch.tag.split("}")[-1]
            srgb = ch.find(q("srgbClr"))
            sysc = ch.find(q("sysClr"))
            if srgb is not None and srgb.get("val"):
                theme_info["colors"][cname] = "#" + srgb.get("val")
            elif sysc is not None and sysc.get("lastClr"):
                theme_info["colors"][cname] = "#" + sysc.get("lastClr")
    return theme_info


def _parse_clr_map(el: Optional[ET.Element]) -> Dict[str, str]:
    if el is None:
        return {}
    out: Dict[str, str] = {}
    for k in ("bg1", "tx1", "bg2", "tx2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"):
        if el.get(k):
            out[k] = str(el.get(k))
    return out


def _resolve_bg_hex_from_csld(csld: Optional[ET.Element], theme_colors: Dict[str, str], clr_map: Dict[str, str]) -> Optional[str]:
    if csld is None:
        return None
    bg = csld.find(f"{{{P_NS}}}bg")
    if bg is None:
        return None
    q = lambda t: f"{{{A_NS}}}{t}"
    # Check <p:bgPr><a:solidFill> or <p:bgRef>
    bg_pr = bg.find(f"{{{P_NS}}}bgPr")
    if bg_pr is not None:
        sf = bg_pr.find(q("solidFill"))
        if sf is not None:
            srgb = sf.find(q("srgbClr"))
            if srgb is not None and srgb.get("val"):
                return "#" + srgb.get("val")
            sclr = sf.find(q("schemeClr"))
            if sclr is not None and sclr.get("val"):
                sv = sclr.get("val")
                mapped = clr_map.get(sv, sv)
                return theme_colors.get(mapped) or theme_colors.get(sv)
        gf = bg_pr.find(q("gradFill"))
        if gf is not None:
            gs = gf.find(f".//{q('gs')}")
            if gs is not None:
                srgb = gs.find(q("srgbClr"))
                if srgb is not None and srgb.get("val"):
                    return "#" + srgb.get("val")
                sclr = gs.find(q("schemeClr"))
                if sclr is not None and sclr.get("val"):
                    sv = sclr.get("val")
                    mapped = clr_map.get(sv, sv)
                    return theme_colors.get(mapped) or theme_colors.get(sv)
    bg_ref = bg.find(f"{{{P_NS}}}bgRef")
    if bg_ref is not None:
        srgb = bg_ref.find(q("srgbClr"))
        if srgb is not None and srgb.get("val"):
            return "#" + srgb.get("val")
        sclr = bg_ref.find(q("schemeClr"))
        if sclr is not None and sclr.get("val"):
            sv = sclr.get("val")
            mapped = clr_map.get(sv, sv)
            return theme_colors.get(mapped) or theme_colors.get(sv)
    return None


def _et_xfrm_inches(sp_el: ET.Element) -> Tuple[Optional[float], Optional[float], Optional[float], Optional[float]]:
    xfrm = sp_el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
    if xfrm is None:
        return None, None, None, None
    off = xfrm.find(f"{{{A_NS}}}off")
    ext = xfrm.find(f"{{{A_NS}}}ext")
    l = int(off.get("x")) / EMU_PER_INCH if off is not None and off.get("x") else None
    t = int(off.get("y")) / EMU_PER_INCH if off is not None and off.get("y") else None
    w = int(ext.get("cx")) / EMU_PER_INCH if ext is not None and ext.get("cx") else None
    h = int(ext.get("cy")) / EMU_PER_INCH if ext is not None and ext.get("cy") else None
    return l, t, w, h


def _extract_placeholder_default_text(sp_el: ET.Element) -> str:
    tx_b = sp_el.find(f"{{{P_NS}}}txBody")
    if tx_b is None:
        return ""
    texts = ["".join(t.text or "" for t in p.findall(f".//{{{A_NS}}}t")).strip() for p in tx_b.findall(f"{{{A_NS}}}p")]
    joined = " ".join(t for t in texts if t).strip()
    low = joined.lower()
    if any(b in low for b in ("click to edit", "click to add", "master title", "master text", "单击此处")):
        return ""
    return joined


def parse_template_map_stdlib(template_path: Path) -> Dict[str, Any]:
    """Multi-master OOXML template parser (zipfile + ET) walking ALL slideMasters -> layouts -> themes.

    Accurately parses:
    - All slideMasters and their individual themes, clrMap, clrMapOvr, and background darkness;
    - Real canvas dimensions (4:3, 16:9, custom);
    - ECMA-376 placeholder idx default (0 when omitted) and full placeholder types;
    - Existing master/layout footer boilerplate text for preservation.
    """
    with zipfile.ZipFile(template_path, "r") as zf:
        names = set(zf.namelist())
        pres_root = ET.fromstring(zf.read("ppt/presentation.xml"))
        sld_sz = pres_root.find(f"{{{P_NS}}}sldSz")
        slide_w_in = round(int(sld_sz.get("cx", "12192000")) / EMU_PER_INCH, 3) if sld_sz is not None else 13.333
        slide_h_in = round(int(sld_sz.get("cy", "6858000")) / EMU_PER_INCH, 3) if sld_sz is not None else 7.5
        aspect_ratio = round(slide_w_in / max(0.1, slide_h_in), 3)

        sld_id_lst = pres_root.find(f"{{{P_NS}}}sldIdLst")
        sample_slides = len(list(sld_id_lst)) if sld_id_lst is not None else 0

        pres_rels = _read_rels_map(zf, "ppt/presentation.xml")
        master_parts: List[str] = []
        sld_master_lst = pres_root.find(f"{{{P_NS}}}sldMasterIdLst")
        if sld_master_lst is not None:
            for mid in sld_master_lst:
                rid = mid.get(f"{{{R_NS}}}id")
                if rid and rid in pres_rels and pres_rels[rid][1] in names:
                    master_parts.append(pres_rels[rid][1])
        if not master_parts:
            master_parts = sorted(n for n in names if re.match(r"^ppt/slideMasters/slideMaster\d+\.xml$", n))
        if not master_parts:
            master_parts = ["ppt/slideMasters/slideMaster1.xml"]

        masters_out: List[Dict[str, Any]] = []
        layouts_out: List[Dict[str, Any]] = []
        flat_layout_idx = 0

        for m_idx, master_part in enumerate(master_parts):
            if master_part not in names:
                continue
            master_rels = _read_rels_map(zf, master_part)
            theme_part = next((tgt for _, (rt, tgt) in master_rels.items() if rt == RELTYPE_THEME), None)
            theme_info: Dict[str, Any] = {
                "major_latin": None,
                "major_ea": None,
                "minor_latin": None,
                "minor_ea": None,
                "colors": {},
            }
            if theme_part and theme_part in names:
                theme_info = _parse_theme_xml(zf.read(theme_part))

            mroot = ET.fromstring(zf.read(master_part))
            clr_map = _parse_clr_map(mroot.find(f"{{{P_NS}}}clrMap"))
            m_csld = mroot.find(f"{{{P_NS}}}cSld")
            m_bg_hex = _resolve_bg_hex_from_csld(m_csld, theme_info["colors"], clr_map)
            m_palette = compute_theme_palette_roles(theme_info, clr_map, m_bg_hex)

            master_sizes = {"title": 32.0, "body": 18.0, "other": 14.0}
            tx_styles = mroot.find(f"{{{P_NS}}}txStyles")
            if tx_styles is not None:
                for key, tag in (("title", "titleStyle"), ("body", "bodyStyle"), ("other", "otherStyle")):
                    sz = _extract_def_rpr_sz(tx_styles.find(f"{{{P_NS}}}{tag}"))
                    if sz is not None:
                        master_sizes[key] = sz

            master_geom_by_idx: Dict[int, Tuple[Optional[float], Optional[float], Optional[float], Optional[float]]] = {}
            master_geom_by_type: Dict[str, Tuple[Optional[float], Optional[float], Optional[float], Optional[float]]] = {}
            master_ph_sizes: Dict[str, float] = {}
            master_ph_af: Dict[str, str] = {}
            master_footer_text = ""

            for sp in mroot.findall(f".//{{{P_NS}}}spTree/{{{P_NS}}}sp"):
                ph = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
                if ph is None:
                    continue
                raw_type = ph.get("type")
                ptype = _OOXML_PH_TYPE_MAP.get(raw_type, (raw_type or "OBJECT").upper())
                raw_idx = ph.get("idx")
                # ECMA-376: omitted idx defaults to 0!
                idx_val = int(raw_idx) if (raw_idx is not None and raw_idx.isdigit()) else 0
                geom = _et_xfrm_inches(sp)
                master_geom_by_type.setdefault(ptype, geom)
                master_geom_by_idx[idx_val] = geom
                if ptype == "FOOTER":
                    ft_txt = _extract_placeholder_default_text(sp)
                    if ft_txt:
                        master_footer_text = ft_txt
                tx_b = sp.find(f"{{{P_NS}}}txBody")
                if tx_b is not None:
                    sz = _extract_def_rpr_sz(tx_b.find(f"{{{A_NS}}}lstStyle"))
                    if sz is not None:
                        master_ph_sizes[ptype] = sz
                    af = _has_autofit_tag(tx_b)
                    if af:
                        master_ph_af[ptype] = af

            masters_out.append(
                {
                    "master_index": m_idx,
                    "master_part": master_part,
                    "theme_part": theme_part,
                    "theme": theme_info,
                    "clr_map": clr_map,
                    "palette": m_palette,
                    "is_dark_bg": m_palette["is_dark_bg"],
                    "bg_hex": m_palette["bg_hex"],
                    "master_default_sizes_pt": master_sizes,
                    "footer_text": master_footer_text,
                }
            )

            layout_parts: List[str] = []
            sld_lo_lst = mroot.find(f"{{{P_NS}}}sldLayoutIdLst")
            if sld_lo_lst is not None:
                for lo_id in sld_lo_lst:
                    rid = lo_id.get(f"{{{R_NS}}}id")
                    if rid and rid in master_rels:
                        layout_parts.append(master_rels[rid][1])
            if not layout_parts and m_idx == 0:
                layout_parts = sorted(n for n in names if re.match(r"^ppt/slideLayouts/slideLayout\d+\.xml$", n))

            for ml_idx, lpart in enumerate(layout_parts):
                if lpart not in names:
                    continue
                lroot = ET.fromstring(zf.read(lpart))
                csld = lroot.find(f"{{{P_NS}}}cSld")
                lname = (csld.get("name") if csld is not None else None) or f"Layout_{flat_layout_idx}"

                # Layout-level clrMapOvr and background override
                lo_clr_map = dict(clr_map)
                ovr = lroot.find(f"{{{P_NS}}}clrMapOvr/{{{A_NS}}}overrideClrMapping")
                if ovr is not None:
                    lo_clr_map.update(_parse_clr_map(ovr))
                lo_bg_hex = _resolve_bg_hex_from_csld(csld, theme_info["colors"], lo_clr_map) or m_bg_hex
                lo_palette = compute_theme_palette_roles(theme_info, lo_clr_map, lo_bg_hex)

                phs_out: List[Dict[str, Any]] = []
                for sp in lroot.findall(f".//{{{P_NS}}}spTree/{{{P_NS}}}sp"):
                    ph = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
                    if ph is None:
                        continue
                    cnv = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr")
                    ph_name = (cnv.get("name") if cnv is not None else None) or "Placeholder"
                    raw_type = ph.get("type")
                    ptype = _OOXML_PH_TYPE_MAP.get(raw_type, (raw_type or "OBJECT").upper())
                    raw_idx = ph.get("idx")
                    # ECMA-376: omitted idx defaults to 0!
                    idx_val = int(raw_idx) if (raw_idx is not None and raw_idx.isdigit()) else 0

                    l_in, t_in, w_in, h_in = _et_xfrm_inches(sp)
                    zero_extent = (w_in == 0) or (h_in == 0)
                    inherited_geom = False
                    if w_in is None or h_in is None or w_in == 0 or h_in == 0:
                        inherited_geom = True
                        mg = (
                            master_geom_by_idx.get(idx_val)
                            or master_geom_by_type.get(ptype)
                            or (0.5, 0.5, slide_w_in - 1.0, 1.0)
                        )
                        l_in = l_in if l_in is not None else (mg[0] if mg[0] is not None else 0.5)
                        t_in = t_in if t_in is not None else (mg[1] if mg[1] is not None else 0.5)
                        w_in = w_in if (w_in is not None and w_in > 0) else (mg[2] if mg[2] else (slide_w_in - 1.0))
                        h_in = h_in if (h_in is not None and h_in > 0) else (mg[3] if mg[3] else 1.0)
                    else:
                        l_in = l_in if l_in is not None else 0.0
                        t_in = t_in if t_in is not None else 0.0

                    tx_b = sp.find(f"{{{P_NS}}}txBody")
                    lst_sz = _extract_def_rpr_sz(tx_b.find(f"{{{A_NS}}}lstStyle")) if tx_b is not None else None
                    af = _has_autofit_tag(tx_b) if tx_b is not None else None
                    existing_text = _extract_placeholder_default_text(sp) if ptype == "FOOTER" else ""
                    if ptype == "FOOTER" and not existing_text and master_footer_text:
                        existing_text = master_footer_text

                    is_title = ptype in ("TITLE", "CENTER_TITLE")
                    is_footer = ptype in ("FOOTER", "SLIDE_NUMBER", "DATE")
                    default_pt = (
                        lst_sz
                        or master_ph_sizes.get(ptype)
                        or (master_sizes["title"] if is_title else (11.0 if is_footer else master_sizes["body"]))
                    )
                    phs_out.append(
                        {
                            "idx": idx_val,
                            "idx_explicit": raw_idx is not None,
                            "type": ptype,
                            "ooxml_type": raw_type,
                            "name": ph_name,
                            "left_in": round(float(l_in or 0.0), 3),
                            "top_in": round(float(t_in or 0.0), 3),
                            "width_in": round(float(w_in or 0.0), 3),
                            "height_in": round(float(h_in or 0.0), 3),
                            "inherited_geom": inherited_geom,
                            "zero_extent": zero_extent,
                            "default_font_pt": round(float(default_pt), 1),
                            "autofit": af or master_ph_af.get(ptype),
                            "existing_text": existing_text,
                        }
                    )
                layouts_out.append(
                    {
                        "layout_index": flat_layout_idx,
                        "master_index": m_idx,
                        "master_layout_index": ml_idx,
                        "name": lname,
                        "layout_part": lpart,
                        "is_dark_bg": lo_palette["is_dark_bg"],
                        "bg_hex": lo_palette["bg_hex"],
                        "palette": lo_palette,
                        "placeholders": phs_out,
                    }
                )
                flat_layout_idx += 1

        primary_master = masters_out[0] if masters_out else {
            "theme": {"major_latin": None, "major_ea": None, "minor_latin": None, "minor_ea": None, "colors": {}},
            "palette": compute_theme_palette_roles({}, {}),
            "is_dark_bg": False,
            "bg_hex": "#FFFFFF",
            "master_default_sizes_pt": {"title": 32.0, "body": 18.0, "other": 14.0},
        }
        return {
            "template_file": template_path.name,
            "slide_width_in": slide_w_in,
            "slide_height_in": slide_h_in,
            "aspect_ratio": aspect_ratio,
            "is_4_3": aspect_ratio < 1.5,
            "existing_sample_slides": sample_slides,
            "master_count": len(masters_out),
            "masters": masters_out,
            "theme": primary_master["theme"],
            "palette": primary_master["palette"],
            "is_dark_bg": primary_master["is_dark_bg"],
            "master_default_sizes_pt": primary_master["master_default_sizes_pt"],
            "layouts": layouts_out,
        }


# Use the multi-master XML parser as the single authoritative source of truth for BOTH backends!
# It handles multi-master, clrMapOvr, dark bg, and exact ECMA-376 idx=0 uniformly across python-pptx & stdlib.
parse_template_map = parse_template_map_stdlib


def open_pptx_or_potx(path: Path) -> Any:
    """Open a .pptx or .potx file with python-pptx (UTF-8 & UTF-16 OPC safe)."""
    from pptx import Presentation

    with zipfile.ZipFile(path, "r") as zin:
        ct_raw = zin.read("[Content_Types].xml")
        ct_root = ET.fromstring(ct_raw)
        needs_patch = False
        for ch in list(ct_root):
            ctype = ch.get("ContentType") or ""
            if "presentationml.template.main+xml" in ctype or "presentationml.slideshow.main+xml" in ctype:
                ch.set(
                    "ContentType",
                    ctype.replace(
                        "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml",
                        "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
                    ).replace(
                        "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml",
                        "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
                    ),
                )
                needs_patch = True
        if not needs_patch:
            return Presentation(str(path))

        patched_ct = _serialize_ct_root(ct_root)
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "[Content_Types].xml":
                    zout.writestr(item, patched_ct)
                else:
                    zout.writestr(item, zin.read(item.filename))
        buf.seek(0)
        return Presentation(buf)


def get_python_pptx_layout(prs: Any, layout_info: Dict[str, Any]) -> Any:
    """Resolve exact SlideLayout across multiple slideMasters in python-pptx."""
    m_idx = int(layout_info.get("master_index", 0))
    ml_idx = int(layout_info.get("master_layout_index", layout_info.get("layout_index", 0)))
    target_part = "/" + str(layout_info.get("layout_part") or "").lstrip("/")
    for master in prs.slide_masters:
        for lo in master.slide_layouts:
            if str(lo.part.partname) == target_part:
                return lo
    if 0 <= m_idx < len(prs.slide_masters):
        mlos = prs.slide_masters[m_idx].slide_layouts
        if 0 <= ml_idx < len(mlos):
            return mlos[ml_idx]
    return prs.slide_layouts[min(int(layout_info.get("layout_index", 0)), len(prs.slide_layouts) - 1)]


def delete_slide_clean(prs: Any, slide_idx: int) -> None:
    """Cleanly delete a slide from a python-pptx Presentation (sldId + rel)."""
    sld_id_lst = prs.slides._sldIdLst
    sld_id = sld_id_lst[slide_idx]
    r_id = sld_id.rId
    prs.part.drop_rel(r_id)
    sld_id_lst.remove(sld_id)


def delete_all_slides_clean(prs: Any) -> int:
    count = len(prs.slides)
    for idx in range(count - 1, -1, -1):
        delete_slide_clean(prs, idx)
    return count


def atomic_save_pptx(prs: Any, target: Path) -> None:
    target.parent.mkdir(parents=True, exist_ok=True)
    buf = io.BytesIO()
    prs.save(buf)
    atomic_write_bytes(target, buf.getvalue())


def materialize_placeholder_geom(shape: Any, ph_info: Dict[str, Any]) -> None:
    """Explicitly materialize ALL four xfrm coordinates (left, top, width, height) before editing any dimension.

    Prevents python-pptx from emitting cy="0" when only .width or .left is modified on an inherited placeholder!
    """
    from pptx.util import Inches

    l_in = float(ph_info.get("left_in", 0.5))
    t_in = float(ph_info.get("top_in", 1.3))
    w_in = max(0.5, float(ph_info.get("width_in", 8.0)))
    h_in = max(0.3, float(ph_info.get("height_in", 4.0)))
    shape.left = Inches(l_in)
    shape.top = Inches(t_in)
    shape.width = Inches(w_in)
    shape.height = Inches(h_in)


def instantiate_footer_or_sldnum_placeholder(
    slide: Any,
    ph_type: str,
    ph_idx: int,
    name: str,
    text: str,
    font_pt: float,
    latin_sub: Optional[str],
    ea_font: Optional[str],
) -> bool:
    """Instantiate a REAL slide placeholder (<p:ph type="ftr"|"sldNum" idx="..."/>) with empty <p:spPr/>."""
    try:
        from lxml import etree

        ooxml_type = _PH_TYPE_TO_OOXML.get(ph_type)
        if not ooxml_type:
            return False
        sp_tree = slide.shapes._spTree
        max_id = 10
        for el in sp_tree.iter():
            if el.tag.endswith("cNvPr") and (el.get("id") or "").isdigit():
                max_id = max(max_id, int(el.get("id")))

        qp = lambda t: f"{{{P_NS}}}{t}"
        qa = lambda t: f"{{{A_NS}}}{t}"

        sp = etree.Element(qp("sp"))
        nv = etree.SubElement(sp, qp("nvSpPr"))
        etree.SubElement(nv, qp("cNvPr"), {"id": str(max_id + 1), "name": name})
        cnv_sp = etree.SubElement(nv, qp("cNvSpPr"))
        etree.SubElement(cnv_sp, qa("spLocks"), {"noGrp": "1"})
        nv_pr = etree.SubElement(nv, qp("nvPr"))
        ph_attrs = {"type": ooxml_type}
        if ph_idx != 0:
            ph_attrs["idx"] = str(ph_idx)
        etree.SubElement(nv_pr, qp("ph"), ph_attrs)
        etree.SubElement(sp, qp("spPr"))

        tx_body = etree.SubElement(sp, qp("txBody"))
        body_pr = etree.SubElement(tx_body, qa("bodyPr"), {"wrap": "square"})
        etree.SubElement(body_pr, qa("noAutofit"))
        etree.SubElement(tx_body, qa("lstStyle"))

        p_el = etree.SubElement(tx_body, qa("p"))
        r_el = etree.SubElement(p_el, qa("r"))
        r_pr = etree.SubElement(
            r_el,
            qa("rPr"),
            {
                "lang": "zh-CN" if contains_cjk(text) else "en-US",
                "sz": str(int(round(font_pt * 100))),
                "dirty": "0",
            },
        )
        if latin_sub:
            etree.SubElement(r_pr, qa("latin"), {"typeface": latin_sub})
        if ea_font and contains_cjk(text):
            etree.SubElement(r_pr, qa("ea"), {"typeface": ea_font})
        t_el = etree.SubElement(r_el, qa("t"))
        t_el.text = text

        sp_tree.append(sp)
        return True
    except Exception:
        return False


def enforce_no_autofit(tx_body: Any) -> None:
    """Set <a:noAutofit/> inside slide-level <a:bodyPr> in strict ECMA-376 order."""
    from lxml import etree

    q = lambda tag: f"{{{A_NS}}}{tag}"
    body_pr = tx_body.find(q("bodyPr"))
    if body_pr is None:
        body_pr = etree.Element(q("bodyPr"))
        tx_body.insert(0, body_pr)

    autofit_tags = {q("noAutofit"), q("normAutofit"), q("spAutoFit")}
    for ch in list(body_pr):
        if ch.tag in autofit_tags:
            body_pr.remove(ch)

    no_af = etree.Element(q("noAutofit"))
    children = list(body_pr)
    after_tags = {q("scene3d"), q("sp3d"), q("flatTx"), q("extLst")}
    insert_idx: Optional[int] = None
    for i, ch in enumerate(children):
        if ch.tag == q("prstTxWarp"):
            insert_idx = i + 1
            break
    if insert_idx is None:
        for i, ch in enumerate(children):
            if ch.tag in after_tags:
                insert_idx = i
                break
    if insert_idx is None:
        body_pr.append(no_af)
    else:
        body_pr.insert(insert_idx, no_af)


def set_run_fonts(
    run: Any,
    latin_font: Optional[str] = None,
    ea_font: Optional[str] = None,
) -> None:
    """Set <a:latin> (only when substituting missing font) and <a:ea> on run rPr."""
    from lxml import etree

    q = lambda tag: f"{{{A_NS}}}{tag}"
    r_pr = run._r.get_or_add_rPr()

    after_latin = {q("ea"), q("cs"), q("sym"), q("hlinkClick"), q("hlinkMouseOver"), q("rtl"), q("extLst")}
    after_ea = {q("cs"), q("sym"), q("hlinkClick"), q("hlinkMouseOver"), q("rtl"), q("extLst")}

    if latin_font:
        el = r_pr.find(q("latin"))
        if el is None:
            el = etree.Element(q("latin"))
            idx = next((i for i, c in enumerate(list(r_pr)) if c.tag in after_latin), len(r_pr))
            r_pr.insert(idx, el)
        el.set("typeface", latin_font)

    if ea_font:
        r_pr.set("lang", "zh-CN")
        el = r_pr.find(q("ea"))
        if el is None:
            el = etree.Element(q("ea"))
            idx = next((i for i, c in enumerate(list(r_pr)) if c.tag in after_ea), len(r_pr))
            r_pr.insert(idx, el)
        el.set("typeface", ea_font)


# ---------------------------------------------------------------------------
# Starting Deck Inventory (Stable slide_id + shape_id) & Post-Save Read-Back
# ---------------------------------------------------------------------------


def inspect_starting_deck_stdlib(deck_path: Path) -> Dict[str, Any]:
    """Pure stdlib element inventory with stable slide_id, shape_id, tables, pictures, and notes."""
    slides_inv: List[Dict[str, Any]] = []
    with zipfile.ZipFile(deck_path, "r") as zf:
        names = set(zf.namelist())
        pres_root = ET.fromstring(zf.read("ppt/presentation.xml"))
        pres_rels = _read_rels_map(zf, "ppt/presentation.xml")
        sld_id_lst = pres_root.find(f"{{{P_NS}}}sldIdLst")
        sld_entries: List[Tuple[str, str]] = []
        if sld_id_lst is not None:
            for sid in sld_id_lst:
                rid = sid.get(f"{{{R_NS}}}id")
                sld_id_attr = str(sid.get("id") or "")
                if rid and rid in pres_rels:
                    sld_entries.append((sld_id_attr, pres_rels[rid][1]))

        for s_idx, (slide_id, spart) in enumerate(sld_entries, start=1):
            if spart not in names:
                continue
            sroot = ET.fromstring(zf.read(spart))
            srels = _read_rels_map(zf, spart)
            lpart = next((tgt for _, (rt, tgt) in srels.items() if rt == RELTYPE_LAYOUT), None)
            lname = ""
            if lpart and lpart in names:
                lroot = ET.fromstring(zf.read(lpart))
                csld = lroot.find(f"{{{P_NS}}}cSld")
                lname = (csld.get("name") if csld is not None else "") or ""

            title_text = ""
            elements: List[Dict[str, Any]] = []
            sp_tree = sroot.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")

            def _walk_sp_container(container: ET.Element, in_group: bool = False) -> None:
                nonlocal title_text
                for ch in list(container):
                    tag = ch.tag.split("}")[-1]
                    if tag == "grpSp":
                        _walk_sp_container(ch, in_group=True)
                    elif tag == "sp":
                        cnv = ch.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr")
                        ph = ch.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
                        tx_b = ch.find(f"{{{P_NS}}}txBody")
                        sid_num = int(cnv.get("id")) if (cnv is not None and (cnv.get("id") or "").isdigit()) else None
                        l_i, t_i, w_i, h_i = _et_xfrm_inches(ch)
                        info: Dict[str, Any] = {
                            "shape_id": sid_num,
                            "name": (cnv.get("name") if cnv is not None else "") or "Shape",
                            "is_placeholder": ph is not None,
                            "has_text": tx_b is not None,
                            "shape_type": "PLACEHOLDER" if ph is not None else "AUTO_SHAPE",
                            "in_group": in_group,
                        }
                        if l_i is not None and w_i is not None:
                            info["box_in"] = [round(l_i, 3), round(t_i or 0.0, 3), round(w_i, 3), round(h_i or 0.0, 3)]
                        if ph is not None:
                            raw_type = ph.get("type")
                            ptype = _OOXML_PH_TYPE_MAP.get(raw_type, (raw_type or "OBJECT").upper())
                            raw_idx = ph.get("idx")
                            info["placeholder_idx"] = int(raw_idx) if (raw_idx and raw_idx.isdigit()) else 0
                            info["placeholder_type"] = ptype
                        if tx_b is not None:
                            texts = ["".join(t.text or "" for t in p.findall(f".//{{{A_NS}}}t")).strip() for p in tx_b.findall(f"{{{A_NS}}}p")]
                            joined = "\n".join(t for t in texts if t)
                            info["text_preview"] = joined[:300]
                            info["full_text"] = joined
                            if ph is not None and info.get("placeholder_type") in ("TITLE", "CENTER_TITLE") and not title_text:
                                title_text = joined
                        elements.append(info)
                    elif tag == "pic":
                        cnv = ch.find(f"{{{P_NS}}}nvPicPr/{{{P_NS}}}cNvPr")
                        ph = ch.find(f"{{{P_NS}}}nvPicPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
                        blip = ch.find(f".//{{{A_NS}}}blip")
                        embed_rid = blip.get(f"{{{R_NS}}}embed") if blip is not None else ""
                        img_target = srels[embed_rid][1] if (embed_rid and embed_rid in srels) else ""
                        img_sha = hashlib.sha256(zf.read(img_target)).hexdigest()[:16] if (img_target and img_target in names) else ""
                        sid_num = int(cnv.get("id")) if (cnv is not None and (cnv.get("id") or "").isdigit()) else None
                        l_i, t_i, w_i, h_i = _et_xfrm_inches(ch)
                        info = {
                            "shape_id": sid_num,
                            "name": (cnv.get("name") if cnv is not None else "") or "Picture",
                            "is_placeholder": ph is not None,
                            "has_text": False,
                            "shape_type": "PICTURE",
                            "in_group": in_group,
                            "image_target": img_target,
                            "image_sha": img_sha,
                        }
                        if l_i is not None and w_i is not None:
                            info["box_in"] = [round(l_i, 3), round(t_i or 0.0, 3), round(w_i, 3), round(h_i or 0.0, 3)]
                        elements.append(info)
                    elif tag == "graphicFrame":
                        cnv = ch.find(f"{{{P_NS}}}nvGraphicFramePr/{{{P_NS}}}cNvPr")
                        sid_num = int(cnv.get("id")) if (cnv is not None and (cnv.get("id") or "").isdigit()) else None
                        gf_xfrm = ch.find(f"{{{P_NS}}}xfrm")
                        l_i, t_i, w_i, h_i = (None, None, None, None)
                        if gf_xfrm is not None:
                            off = gf_xfrm.find(f"{{{A_NS}}}off")
                            ext = gf_xfrm.find(f"{{{A_NS}}}ext")
                            if off is not None and ext is not None:
                                try:
                                    l_i = int(off.get("x") or "0") / EMU_PER_INCH
                                    t_i = int(off.get("y") or "0") / EMU_PER_INCH
                                    w_i = int(ext.get("cx") or "0") / EMU_PER_INCH
                                    h_i = int(ext.get("cy") or "0") / EMU_PER_INCH
                                except ValueError:
                                    pass
                        tbl = ch.find(f".//{{{A_NS}}}tbl")
                        table_rows: List[List[str]] = []
                        if tbl is not None:
                            for tr in tbl.findall(f"{{{A_NS}}}tr"):
                                row_c = []
                                for tc in tr.findall(f"{{{A_NS}}}tc"):
                                    txt = " ".join(
                                        "".join(t.text or "" for t in p.findall(f".//{{{A_NS}}}t")).strip()
                                        for p in tc.findall(f".//{{{A_NS}}}p")
                                    ).strip()
                                    row_c.append(txt)
                                table_rows.append(row_c)
                        info = {
                            "shape_id": sid_num,
                            "name": (cnv.get("name") if cnv is not None else "") or "GraphicFrame",
                            "is_placeholder": False,
                            "has_text": bool(table_rows),
                            "shape_type": "TABLE" if tbl is not None else "GRAPHIC_FRAME",
                            "in_group": in_group,
                        }
                        if l_i is not None and w_i is not None:
                            info["box_in"] = [round(l_i, 3), round(t_i or 0.0, 3), round(w_i, 3), round(h_i or 0.0, 3)]
                        if table_rows:
                            info["table_rows"] = table_rows
                            info["text_preview"] = " | ".join(" / ".join(r) for r in table_rows)[:300]
                        elements.append(info)

            if sp_tree is not None:
                _walk_sp_container(sp_tree, in_group=False)

            notes_txt = ""
            npart = next((tgt for _, (rt, tgt) in srels.items() if rt == RELTYPE_NOTES), None)
            if npart and npart in names:
                nroot = ET.fromstring(zf.read(npart))
                notes_txt = "\n".join(
                    "".join(t.text or "" for t in p.findall(f".//{{{A_NS}}}t")).strip()
                    for p in nroot.findall(f".//{{{A_NS}}}p")
                ).strip()

            slides_inv.append(
                {
                    "slide_index": s_idx,
                    "slide_id": slide_id,
                    "slide_part": spart,
                    "layout_name": lname,
                    "layout_part": lpart or "",
                    "title": title_text,
                    "notes_preview": notes_txt[:240],
                    "notes_full": notes_txt,
                    "elements": elements,
                }
            )

    return {
        "starting_deck_file": deck_path.name,
        "slide_count": len(slides_inv),
        "slides": slides_inv,
    }


inspect_starting_deck = inspect_starting_deck_stdlib


def read_back_pptx_slides(pptx_path: Path) -> List[Dict[str, Any]]:
    """Read actual visible content per slide directly from the saved PPTX XML archive."""
    inv = inspect_starting_deck_stdlib(pptx_path)
    out: List[Dict[str, Any]] = []
    for sl in inv.get("slides") or []:
        title = sl.get("title") or ""
        body_texts: List[str] = []
        table_texts: List[List[List[str]]] = []
        kpi_texts: List[str] = []
        takeaway_texts: List[str] = []
        caption_texts: List[str] = []
        footer_texts: List[str] = []
        other_texts: List[str] = []

        for el in sl.get("elements") or []:
            nm = str(el.get("name") or "")
            nm_low = nm.lower()
            ptype = el.get("placeholder_type") or ""
            txt = str(el.get("full_text") or el.get("text_preview") or "").strip()
            if el.get("table_rows"):
                table_texts.append(el["table_rows"])
                continue
            if not txt:
                continue
            if ptype in ("TITLE", "CENTER_TITLE"):
                if not title:
                    title = txt
            elif ptype in ("FOOTER", "SLIDE_NUMBER", "DATE") or "footnote" in nm_low or "source footer" in nm_low:
                footer_texts.append(txt)
            elif "kpi" in nm_low or "metric" in nm_low:
                kpi_texts.append(txt)
            elif "takeaway" in nm_low:
                takeaway_texts.append(txt)
            elif "caption" in nm_low:
                caption_texts.append(txt)
            elif ptype in ("BODY", "OBJECT", "SUBTITLE") or "card" in nm_low or "highlight" in nm_low or "body" in nm_low:
                body_texts.append(txt)
            else:
                other_texts.append(txt)

        all_visible_parts = [title] + body_texts + kpi_texts + takeaway_texts + caption_texts + other_texts
        for tbl in table_texts:
            for r in tbl:
                all_visible_parts.append(" ".join(r))

        out.append(
            {
                "slide_index": sl["slide_index"],
                "slide_id": sl["slide_id"],
                "layout_name": sl["layout_name"],
                "title": title,
                "body_texts": body_texts,
                "tables": table_texts,
                "kpi_texts": kpi_texts,
                "takeaway_texts": takeaway_texts,
                "caption_texts": caption_texts,
                "footer_texts": footer_texts,
                "other_texts": other_texts,
                "all_visible_text": "\n".join(p for p in all_visible_parts if p).strip(),
                "notes": sl.get("notes_full") or "",
                "has_picture": any(el.get("shape_type") == "PICTURE" for el in (sl.get("elements") or [])),
                "has_table": bool(table_texts),
            }
        )
    return out


def inspect_pptx_slide_count(pptx_path: Path) -> Tuple[bool, int, str]:
    """Validate PPTX readability, zip uniqueness, & slide count (works with or without python-pptx)."""
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            infolist = zf.infolist()
            names_list = [i.filename for i in infolist]
            if len(names_list) != len(set(names_list)):
                return False, 0, f"Duplicate ZIP entry detected in {pptx_path.name}"
            names = set(names_list)
            for req in ("[Content_Types].xml", "ppt/presentation.xml", "ppt/_rels/presentation.xml.rels"):
                if req not in names:
                    return False, 0, f"Missing required OOXML part: {req}"
            pres_root = ET.fromstring(zf.read("ppt/presentation.xml"))
            pres_rels = _read_rels_map(zf, "ppt/presentation.xml")
            sld_id_lst = pres_root.find(f"{{{P_NS}}}sldIdLst")
            count = 0
            if sld_id_lst is not None:
                for sid in sld_id_lst:
                    rid = sid.get(f"{{{R_NS}}}id")
                    if not rid or rid not in pres_rels:
                        return False, 0, f"Broken slide relationship rId={rid}"
                    tgt = pres_rels[rid][1]
                    if tgt not in names:
                        return False, 0, f"Missing slide part: {tgt}"
                    ET.fromstring(zf.read(tgt))
                    # Check slide rels integrity
                    srels = _read_rels_map(zf, tgt)
                    for _, (_, stgt) in srels.items():
                        if stgt and stgt not in names and not stgt.startswith(("http://", "https://")):
                            return False, 0, f"Broken relationship target '{stgt}' in {tgt}"
                    count += 1
    except Exception as exc:
        return False, 0, f"OOXML validation failed on {pptx_path.name}: {exc}"

    if has_python_pptx():
        try:
            prs = open_pptx_or_potx(pptx_path)
            return True, len(prs.slides), "ok (python-pptx)"
        except Exception as exc:
            return False, 0, f"python-pptx failed to open {pptx_path.name}: {exc}"
    return True, count, "ok (stdlib OOXML)"


# ---------------------------------------------------------------------------
# Text Capacity & Font Fit Estimator
# ---------------------------------------------------------------------------


def _visual_em_width(text: str) -> float:
    w = 0.0
    for ch in text:
        if "\u4e00" <= ch <= "\u9fff" or "\u3000" <= ch <= "\u303f" or "\uff00" <= ch <= "\uffef":
            w += 1.02
        elif ch.isupper():
            w += 0.66
        elif ch.isspace():
            w += 0.30
        else:
            w += 0.54
    return w


def estimate_lines(paragraphs: Sequence[str], width_in: float, font_pt: float, is_bullet: bool = False) -> int:
    usable_pt = max(36.0, width_in * 72.0 - (24.0 if is_bullet else 14.0))
    total_lines = 0
    for p in paragraphs:
        if not p.strip():
            continue
        em_w = _visual_em_width(p.strip())
        line_w_pt = em_w * font_pt
        lines = max(1, int(math.ceil(line_w_pt / usable_pt)))
        total_lines += lines
    return max(1, total_lines)


def fit_font_size(
    paragraphs: Sequence[str],
    width_in: float,
    height_in: float,
    template_pt: float,
    min_pt: float,
    is_bullet: bool = False,
    max_lines: Optional[int] = None,
) -> Tuple[float, bool, str]:
    """Compute actual_pt = max(min_pt, min(template_pt, capacity_pt))."""
    usable_h_pt = max(18.0, height_in * 72.0 - 10.0)
    non_empty = [p for p in paragraphs if p.strip()]
    if not non_empty:
        return max(min_pt, template_pt), False, ""

    start_pt = max(min_pt, float(template_pt))
    step_pts: List[float] = []
    cur = start_pt
    while cur > min_pt + 0.01:
        step_pts.append(round(cur, 1))
        cur -= 1.0
    step_pts.append(round(min_pt, 1))

    line_mult = 1.24 if is_bullet else 1.18
    para_gap_mult = 0.36 if is_bullet else 0.15

    for pt in step_pts:
        lines = estimate_lines(non_empty, width_in, pt, is_bullet=is_bullet)
        if max_lines is not None and lines > max_lines:
            continue
        needed_h = lines * pt * line_mult + max(0, len(non_empty) - 1) * pt * para_gap_mult
        if needed_h <= usable_h_pt * 0.94:
            return pt, False, ""

    pt = round(min_pt, 1)
    lines = estimate_lines(non_empty, width_in, pt, is_bullet=is_bullet)
    needed_h = lines * pt * line_mult + max(0, len(non_empty) - 1) * pt * para_gap_mult
    excess_ratio = max(0.08, (needed_h - usable_h_pt * 0.94) / max(1.0, needed_h))
    total_chars = sum(len(p.strip()) for p in non_empty)
    if is_bullet:
        excess_lines = max(1, int(math.ceil((needed_h - usable_h_pt * 0.94) / max(1.0, pt * line_mult))))
        hint = f"正文超出约 {excess_lines} 行（建议精简约 {max(8, int(total_chars * excess_ratio))} 字）"
    else:
        excess_chars = max(3, int(math.ceil(total_chars * excess_ratio)))
        hint = f"标题超出约 {excess_chars} 个字（或超过 {max_lines or 2} 行），请语义精简"
    return pt, True, hint


# ---------------------------------------------------------------------------
# Output Contract Registry & Strict JSON Schema Validation
# ---------------------------------------------------------------------------


_CONTRACT_META_KEYS = {
    "result_json",
    "result_schema",
    "result",
    "required_fields",
    "required",
    "fields",
    "properties",
    "additionalProperties",
    "forbid_extra_fields",
    "status_values",
    "status_key",
    "inline_fields",
    "type",
    "title",
    "description",
    "$schema",
    "version",
}

_FILE_EXT_RE = re.compile(r"\.(?:pptx|potx|pdf|png|jpg|jpeg|json|md|txt|csv|tsv|yaml|yml)$", re.IGNORECASE)


def sanitize_rel_output_path(raw: str, default_name: str = "") -> str:
    """Preserve safe relative subpaths (e.g. 'exports/talk.pptx') while blocking traversal."""
    s = (raw or "").strip().replace("\\", "/")
    if not s:
        return default_name
    for prefix in ("/app/output/", "output/", "./"):
        if s.startswith(prefix):
            s = s[len(prefix) :]
    s = s.lstrip("/")
    norm = posixpath.normpath(s)
    if norm in ("", ".", "..") or norm.startswith("../") or "/../" in norm:
        return Path(s).name or default_name
    return norm


def parse_output_contract(case_data: Dict[str, Any], task_text: str) -> Dict[str, Any]:
    """Extract output_contract relative paths, full property schemas, required keys, and status enum."""
    raw_orig = (
        case_data.get("output_contract")
        if "output_contract" in case_data
        else (case_data.get("contract") if "contract" in case_data else case_data.get("expected_outputs"))
    )

    pptx_name = "presentation.pptx"
    pdf_name: Optional[str] = None
    result_name = "result.json"
    required_fields: List[str] = []
    inline_fields: List[str] = []
    field_descriptions: Dict[str, str] = {}
    status_values: Optional[List[str]] = None
    status_key = "status"
    forbid_extra = False
    file_registry: Dict[str, str] = {}

    raw_contract: Dict[str, Any] = {}
    if isinstance(raw_orig, list):
        file_items: List[Any] = []
        for item in raw_orig:
            if isinstance(item, str):
                s = item.strip()
                if not s:
                    continue
                if _FILE_EXT_RE.search(s):
                    file_items.append(s)
                else:
                    required_fields.append(s)
                    inline_fields.append(s)
            elif isinstance(item, dict):
                fname = item.get("path") or item.get("filename")
                if isinstance(fname, str) and _FILE_EXT_RE.search(fname):
                    file_items.append(item)
                elif isinstance(item.get("name"), str):
                    nm = item["name"].strip()
                    if _FILE_EXT_RE.search(nm):
                        file_items.append(item)
                    else:
                        required_fields.append(nm)
                        inline_fields.append(nm)
                        if isinstance(item.get("description"), str):
                            field_descriptions[nm] = item["description"]
        raw_contract = {"files": file_items}
    elif isinstance(raw_orig, dict):
        raw_contract = raw_orig
    else:
        raw_contract = {}

    # Preserve safe relative subpaths for pptx & pdf!
    for k in ("pptx", "pptx_file", "pptx_filename", "pptx_path", "deck", "deck_file", "presentation", "slides_pptx"):
        v = raw_contract.get(k) or case_data.get(k)
        if isinstance(v, str) and v.lower().endswith(".pptx"):
            pptx_name = sanitize_rel_output_path(v, "presentation.pptx")
            file_registry["pptx"] = pptx_name
            break

    for k in ("pdf", "pdf_file", "pdf_filename", "pdf_path", "review_pdf"):
        v = raw_contract.get(k) or case_data.get(k)
        if isinstance(v, str) and v.lower().endswith(".pdf"):
            pdf_name = sanitize_rel_output_path(v)
            file_registry["pdf"] = pdf_name
            break

    for k in ("result_file", "result_filename", "result_path"):
        v = raw_contract.get(k) or case_data.get(k)
        if isinstance(v, str) and v.lower().endswith(".json"):
            result_name = sanitize_rel_output_path(v, "result.json")
            file_registry["result"] = result_name
            break

    files_list = raw_contract.get("files") or raw_contract.get("artifacts") or []
    if isinstance(files_list, list):
        for item in files_list:
            fname = item if isinstance(item, str) else (item.get("path") or item.get("filename") or item.get("name") or "")
            frole = str(item.get("role") or item.get("kind") or "").lower() if isinstance(item, dict) else ""
            if isinstance(fname, str) and fname.strip():
                safe = sanitize_rel_output_path(fname)
                if safe.lower().endswith(".pptx"):
                    pptx_name = safe
                    file_registry["pptx"] = safe
                elif safe.lower().endswith(".pdf"):
                    pdf_name = safe
                    file_registry["pdf"] = safe
                elif frole in ("result", "result_json", "summary") or safe.lower().endswith("result.json") or (
                    safe.lower().endswith(".json") and "result" in Path(safe).stem.lower()
                ):
                    result_name = safe
                    file_registry["result"] = safe
    elif isinstance(files_list, dict):
        for fk, fname in files_list.items():
            if isinstance(fname, str) and fname.strip():
                safe = sanitize_rel_output_path(fname)
                fk_s = str(fk)
                file_registry[fk_s] = safe
                if safe.lower().endswith(".pptx"):
                    pptx_name = safe
                elif safe.lower().endswith(".pdf"):
                    pdf_name = safe
                elif fk_s.lower() in ("result", "result_json", "result_file", "summary_json") or (
                    safe.lower().endswith(".json") and "result" in fk_s.lower()
                ):
                    result_name = safe
                    file_registry["result"] = safe

    if pptx_name == "presentation.pptx" and task_text:
        m = re.search(r"/app/output/([A-Za-z0-9_\-/]+\.pptx)\b", task_text)
        if m:
            pptx_name = sanitize_rel_output_path(m.group(1), "presentation.pptx")
    if not pdf_name and task_text:
        m_pdf = re.search(r"/app/output/([A-Za-z0-9_\-/]+\.pdf)\b", task_text)
        if m_pdf:
            pdf_name = sanitize_rel_output_path(m_pdf.group(1))

    if not pdf_name:
        p_obj = Path(pptx_name)
        pdf_name = str(p_obj.with_suffix(".pdf")).replace("\\", "/")

    file_registry.setdefault("pptx", pptx_name)
    file_registry.setdefault("pdf", pdf_name)
    file_registry.setdefault("result", result_name)

    allowed_properties: List[str] = []
    property_types: Dict[str, str] = {}
    property_schemas: Dict[str, Dict[str, Any]] = {}
    res_schema = (
        raw_contract.get("result_json")
        or raw_contract.get("result_schema")
        or raw_contract.get("result")
        or raw_contract
    )
    if isinstance(res_schema, dict):
        if res_schema.get("additionalProperties") is False or raw_contract.get("forbid_extra_fields") is True:
            forbid_extra = True
        for rk in ("required_fields", "required", "fields"):
            rv = res_schema.get(rk)
            if isinstance(rv, list):
                required_fields.extend(str(x) for x in rv)
        props = res_schema.get("properties")
        if isinstance(props, dict):
            for pk, pspec in props.items():
                allowed_properties.append(str(pk))
                if isinstance(pspec, dict):
                    property_schemas[str(pk)] = dict(pspec)
                    ptype = pspec.get("type")
                    if isinstance(ptype, list):
                        non_null = [t for t in ptype if t != "null"]
                        property_types[str(pk)] = non_null[0] if non_null else "null"
                    elif isinstance(ptype, str):
                        property_types[str(pk)] = ptype
                    if isinstance(pspec.get("description"), str):
                        field_descriptions[str(pk)] = pspec["description"]
                    if pspec.get("required") is True and pk not in required_fields:
                        required_fields.append(str(pk))
                    if pk in ("status", "case_status") and isinstance(pspec.get("enum"), list):
                        status_key = str(pk)
                        status_values = [str(x) for x in pspec["enum"]]
        if isinstance(res_schema.get("status_values"), list):
            status_values = [str(x) for x in res_schema["status_values"]]
        if isinstance(raw_contract.get("status_values"), list):
            status_values = [str(x) for x in raw_contract["status_values"]]
        if isinstance(raw_contract.get("status_key"), str):
            status_key = raw_contract["status_key"]
        if isinstance(res_schema.get("inline_fields"), list):
            inline_fields.extend(str(x) for x in res_schema["inline_fields"])
        if isinstance(raw_contract.get("inline_fields"), list):
            inline_fields.extend(str(x) for x in raw_contract["inline_fields"])

    has_explicit_schema = bool(
        required_fields
        or allowed_properties
        or forbid_extra
        or (
            isinstance(raw_orig, dict)
            and any(k in raw_orig for k in ("result_json", "result_schema", "required_fields", "required", "fields", "properties"))
        )
    )
    if isinstance(raw_orig, dict) and not has_explicit_schema:
        for k, v in raw_orig.items():
            ks = str(k).strip()
            if not ks or ks in _CONTRACT_META_KEYS:
                continue
            if isinstance(v, str):
                if v.lower().endswith(".pptx") and pptx_name == "presentation.pptx":
                    pptx_name = sanitize_rel_output_path(v, "presentation.pptx")
                    file_registry["pptx"] = pptx_name
                    if not raw_contract.get("pdf") and not raw_contract.get("pdf_filename"):
                        pdf_name = str(Path(pptx_name).with_suffix(".pdf")).replace("\\", "/")
                        file_registry["pdf"] = pdf_name
                elif v.lower().endswith(".pdf"):
                    pdf_name = sanitize_rel_output_path(v)
                    file_registry["pdf"] = pdf_name
                field_descriptions[ks] = v
            elif isinstance(v, dict) and isinstance(v.get("description"), str):
                field_descriptions[ks] = v["description"]
            required_fields.append(ks)
            inline_fields.append(ks)

    return {
        "pptx_filename": pptx_name,
        "pdf_filename": pdf_name,
        "result_filename": result_name,
        "file_registry": file_registry,
        "required_fields": list(dict.fromkeys(required_fields)),
        "allowed_properties": list(dict.fromkeys(allowed_properties)),
        "property_types": property_types,
        "property_schemas": property_schemas,
        "field_descriptions": field_descriptions,
        "inline_fields": list(dict.fromkeys(inline_fields)),
        "status_key": status_key,
        "status_values": status_values or ["complete", "incomplete", "blocked", "failed"],
        "forbid_extra_fields": forbid_extra,
        "raw": raw_orig if raw_orig is not None else {},
    }


def map_contract_status(internal_status: str, allowed_values: Sequence[str]) -> str:
    """Map internal status (complete|incomplete|blocked|failed) honestly to contract enum."""
    allowed = [str(x) for x in (allowed_values or [])]
    if not allowed or internal_status in allowed:
        return internal_status

    success_words = {"complete", "completed", "ok", "success", "passed", "done"}
    synonyms = {
        "complete": ["complete", "completed", "ok", "success", "passed", "done"],
        "incomplete": ["incomplete", "partial", "in_progress", "draft", "needs_repair", "failed", "error", "fail"],
        "blocked": ["blocked", "unreadable", "missing_input", "skipped", "incomplete", "partial", "failed", "error"],
        "failed": ["failed", "error", "fail", "incomplete", "partial"],
    }
    for cand in synonyms.get(internal_status, []):
        for a in allowed:
            if a.lower() == cand:
                return a
    if internal_status != "complete":
        for a in allowed:
            if a.lower() not in success_words:
                return a
        return internal_status
    return allowed[0]


def _json_strict_equal(a: Any, b: Any) -> bool:
    """Strict JSON equality where booleans never equal integers (False != 0, True != 1)."""
    if isinstance(a, bool) != isinstance(b, bool):
        return False
    if isinstance(a, list) and isinstance(b, list):
        return len(a) == len(b) and all(_json_strict_equal(x, y) for x, y in zip(a, b))
    if isinstance(a, dict) and isinstance(b, dict):
        return a.keys() == b.keys() and all(_json_strict_equal(a[k], b[k]) for k in a)
    return a == b


def validate_schema_value(field_name: str, val: Any, schema: Dict[str, Any]) -> List[str]:
    """Recursively validate a value against JSON Schema type, nullable, enum, const, object, and array rules."""
    errs: List[str] = []
    if not isinstance(schema, dict):
        return errs

    if "const" in schema and not _json_strict_equal(val, schema["const"]):
        errs.append(f"Field '{field_name}' value {val!r} != const {schema['const']!r}")
    if "enum" in schema and isinstance(schema["enum"], list):
        if not any(_json_strict_equal(val, ev) for ev in schema["enum"]):
            errs.append(f"Field '{field_name}' value {val!r} not in enum {schema['enum']}")

    exp_type = schema.get("type")
    if exp_type is not None:
        types = exp_type if isinstance(exp_type, list) else [exp_type]
        if schema.get("nullable") is True and "null" not in types:
            types = list(types) + ["null"]

        def _matches_one(v: Any, t: str) -> bool:
            if t == "null":
                return v is None
            if t == "string":
                return isinstance(v, str)
            if t == "array":
                return isinstance(v, list)
            if t == "object":
                return isinstance(v, dict)
            if t == "integer":
                return isinstance(v, int) and not isinstance(v, bool)
            if t == "number":
                return isinstance(v, (int, float)) and not isinstance(v, bool)
            if t == "boolean":
                return isinstance(v, bool)
            return True

        if not any(_matches_one(val, str(t)) for t in types):
            errs.append(f"Field '{field_name}' violates schema type {exp_type!r} (got {type(val).__name__})")
            return errs

    # String constraints
    if isinstance(val, str):
        if isinstance(schema.get("minLength"), int) and len(val) < schema["minLength"]:
            errs.append(f"Field '{field_name}' length {len(val)} < minLength {schema['minLength']}")
        if isinstance(schema.get("maxLength"), int) and len(val) > schema["maxLength"]:
            errs.append(f"Field '{field_name}' length {len(val)} > maxLength {schema['maxLength']}")

    # Numeric constraints
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        if isinstance(schema.get("minimum"), (int, float)) and val < schema["minimum"]:
            errs.append(f"Field '{field_name}' value {val} < minimum {schema['minimum']}")
        if isinstance(schema.get("maximum"), (int, float)) and val > schema["maximum"]:
            errs.append(f"Field '{field_name}' value {val} > maximum {schema['maximum']}")

    # Recursive array validation
    if isinstance(val, list):
        if isinstance(schema.get("minItems"), int) and len(val) < schema["minItems"]:
            errs.append(f"Field '{field_name}' has {len(val)} items < minItems {schema['minItems']}")
        if isinstance(schema.get("maxItems"), int) and len(val) > schema["maxItems"]:
            errs.append(f"Field '{field_name}' has {len(val)} items > maxItems {schema['maxItems']}")
        item_schema = schema.get("items")
        if isinstance(item_schema, dict):
            for idx, item in enumerate(val):
                errs.extend(validate_schema_value(f"{field_name}[{idx}]", item, item_schema))
        elif isinstance(item_schema, list):
            for idx, (item, sub_s) in enumerate(zip(val, item_schema)):
                if isinstance(sub_s, dict):
                    errs.extend(validate_schema_value(f"{field_name}[{idx}]", item, sub_s))

    # Recursive object validation
    if isinstance(val, dict):
        sub_req = schema.get("required")
        if isinstance(sub_req, list):
            for rk in sub_req:
                if str(rk) not in val:
                    errs.append(f"Field '{field_name}.{rk}' is required by schema")
        sub_props = schema.get("properties") if isinstance(schema.get("properties"), dict) else {}
        addl = schema.get("additionalProperties", True)
        for k, v in val.items():
            if k in sub_props and isinstance(sub_props[k], dict):
                errs.extend(validate_schema_value(f"{field_name}.{k}", v, sub_props[k]))
            elif addl is False:
                errs.append(f"Field '{field_name}.{k}' is disallowed by additionalProperties: false")
            elif isinstance(addl, dict):
                errs.extend(validate_schema_value(f"{field_name}.{k}", v, addl))

    return errs


def serialize_contract_result(
    full_result: Dict[str, Any],
    contract: Dict[str, Any],
) -> Tuple[Dict[str, Any], Optional[Dict[str, Any]], List[str]]:
    """Strict contract-compliant serializer for prepare.py and finish.py.

    - Validates type / enum / const / nested object & array schemas / additionalProperties;
    - Allows legal empty arrays [] and explicitly nullable null values;
    - NEVER fabricates 0 / 0.0 for unknown numeric required fields!
    """
    issues: List[str] = []
    prop_schemas = contract.get("property_schemas") or {}
    req_fields = contract.get("required_fields") or []
    allowed_props = contract.get("allowed_properties") or []

    enriched = dict(full_result)
    for rf in req_fields:
        pspec = prop_schemas.get(rf) or {}
        if rf not in enriched:
            # Only auto-fill const or explicitly nullable fields; NEVER fabricate numeric 0!
            if "const" in pspec:
                enriched[rf] = pspec["const"]
            elif pspec.get("type") == "null" or (isinstance(pspec.get("type"), list) and "null" in pspec["type"]):
                enriched[rf] = None
            elif pspec.get("type") == "array" and rf in ("changes", "warnings", "errors", "sources", "previews"):
                enriched[rf] = []
            # Otherwise leave absent so finish.py honestly reports CONTRACT_FIELD_MISSING!

    if contract.get("forbid_extra_fields"):
        allowed = set(req_fields) | set(allowed_props)
        out_obj = {k: v for k, v in enriched.items() if k in allowed}
        audit_obj: Optional[Dict[str, Any]] = enriched
    else:
        out_obj = enriched
        audit_obj = None

    # Validate root required fields & every present property recursively against its JSON Schema spec
    for rf in req_fields:
        if rf not in out_obj:
            issues.append(f"Required contract field '{rf}' is missing")
    if contract.get("forbid_extra_fields"):
        allowed = set(req_fields) | set(allowed_props)
        for k in out_obj:
            if k not in allowed:
                issues.append(f"Field '{k}' is disallowed by additionalProperties: false")
    for k, v in out_obj.items():
        if k in prop_schemas:
            issues.extend(validate_schema_value(k, v, prop_schemas[k]))

    return out_obj, audit_obj, issues


# ---------------------------------------------------------------------------
# Pure Python Standard Library OOXML Backend (zipfile + ElementTree)
# Full feature parity: native tables, KPI cards, takeaway bars, cover strip,
# bold lead-ins, schemeClr theme linkage, stable slide_id editing & diff!
# ---------------------------------------------------------------------------


def create_minimal_template_zip_stdlib(out_path: Path) -> None:
    """Create a clean 16:9 OOXML template .pptx using pure stdlib."""
    out_path.parent.mkdir(parents=True, exist_ok=True)
    files: Dict[str, str] = {
        "[Content_Types].xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Default Extension="png" ContentType="image/png"/>'
            '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
            '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
            '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
            '<Override PartName="/ppt/slideLayouts/slideLayout2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
            '<Override PartName="/ppt/slideLayouts/slideLayout3.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
            '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
            "</Types>"
        ),
        "_rels/.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
            "</Relationships>"
        ),
        "ppt/presentation.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
            "<p:sldIdLst/>"
            '<p:sldSz cx="12192000" cy="6858000" type="screen16x9"/>'
            '<p:notesSz cx="6858000" cy="9144000"/>'
            "</p:presentation>"
        ),
        "ppt/_rels/presentation.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>'
            "</Relationships>"
        ),
        "ppt/theme/theme1.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Academic">'
            "<a:themeElements>"
            '<a:clrScheme name="Academic">'
            '<a:dk1><a:srgbClr val="111827"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
            '<a:dk2><a:srgbClr val="1E3A8A"/></a:dk2><a:lt2><a:srgbClr val="F3F4F6"/></a:lt2>'
            '<a:accent1><a:srgbClr val="1D4ED8"/></a:accent1><a:accent2><a:srgbClr val="047857"/></a:accent2>'
            '<a:accent3><a:srgbClr val="B45309"/></a:accent3><a:accent4><a:srgbClr val="6D28D9"/></a:accent4>'
            '<a:accent5><a:srgbClr val="0E7490"/></a:accent5><a:accent6><a:srgbClr val="BE123C"/></a:accent6>'
            '<a:hlink><a:srgbClr val="1D4ED8"/></a:hlink><a:folHlink><a:srgbClr val="6D28D9"/></a:folHlink>'
            "</a:clrScheme>"
            '<a:fontScheme name="Academic">'
            '<a:majorFont><a:latin typeface="Liberation Sans"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>'
            '<a:minorFont><a:latin typeface="Liberation Sans"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>'
            "</a:fontScheme>"
            '<a:fmtScheme name="Academic">'
            '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
            '<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="38100"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
            '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
            '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>'
            "</a:fmtScheme>"
            "</a:themeElements></a:theme>"
        ),
        "ppt/slideMasters/slideMaster1.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            '<p:cSld><p:bg><p:bgPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
            '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>'
            '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
            '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/><p:sldLayoutId id="2147483650" r:id="rId2"/><p:sldLayoutId id="2147483651" r:id="rId3"/></p:sldLayoutIdLst>'
            '<p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="2800" b="1"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:defRPr></a:lvl1pPr></p:titleStyle>'
            '<p:bodyStyle><a:lvl1pPr><a:defRPr sz="1800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:defRPr></a:lvl1pPr></p:bodyStyle>'
            '<p:otherStyle><a:defPPr><a:defRPr sz="1100"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:defRPr></a:defPPr></p:otherStyle></p:txStyles>'
            "</p:sldMaster>"
        ),
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout2.xml"/>'
            '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout3.xml"/>'
            '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
            "</Relationships>"
        ),
        "ppt/slideLayouts/slideLayout1.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="title">'
            '<p:cSld name="Title Slide"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="ctrTitle"/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="914400" y="1645920"/><a:ext cx="10363200" cy="1463040"/></a:xfrm></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="3600" b="1"/></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
            '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Subtitle 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="subTitle" idx="1"/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="1371600" y="3383280"/><a:ext cx="9448800" cy="1097280"/></a:xfrm></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="2000"/></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
            "</p:spTree></p:cSld></p:sldLayout>"
        ),
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
            "</Relationships>"
        ),
        "ppt/slideLayouts/slideLayout2.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="obj">'
            '<p:cSld name="Title and Content"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="548640" y="274320"/><a:ext cx="11094720" cy="914400"/></a:xfrm></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="2600" b="1"/></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
            '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Content Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="548640" y="1325880"/><a:ext cx="11094720" cy="4846320"/></a:xfrm></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="1700"/></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
            '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Footer Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="ftr" idx="10"/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="548640" y="6355080"/><a:ext cx="9601200" cy="320040"/></a:xfrm></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="1000"/></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
            '<p:sp><p:nvSpPr><p:cNvPr id="5" name="Slide Number Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldNum" idx="11"/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="10515600" y="6355080"/><a:ext cx="1127760" cy="320040"/></a:xfrm></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr algn="r"><a:defRPr sz="1000"/></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
            "</p:spTree></p:cSld></p:sldLayout>"
        ),
        "ppt/slideLayouts/_rels/slideLayout2.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
            "</Relationships>"
        ),
        "ppt/slideLayouts/slideLayout3.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="twoObj">'
            '<p:cSld name="Two Content"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="548640" y="274320"/><a:ext cx="11094720" cy="914400"/></a:xfrm></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="2600" b="1"/></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
            '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Content Left"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="548640" y="1325880"/><a:ext cx="5394960" cy="4846320"/></a:xfrm></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="1700"/></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
            '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Content Right"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph idx="2"/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="6248400" y="1325880"/><a:ext cx="5394960" cy="4846320"/></a:xfrm></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="1700"/></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
            '<p:sp><p:nvSpPr><p:cNvPr id="5" name="Footer Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="ftr" idx="10"/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="548640" y="6355080"/><a:ext cx="9601200" cy="320040"/></a:xfrm></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="1000"/></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
            '<p:sp><p:nvSpPr><p:cNvPr id="6" name="Slide Number Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldNum" idx="11"/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="10515600" y="6355080"/><a:ext cx="1127760" cy="320040"/></a:xfrm></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr algn="r"><a:defRPr sz="1000"/></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
            "</p:spTree></p:cSld></p:sldLayout>"
        ),
        "ppt/slideLayouts/_rels/slideLayout3.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
            "</Relationships>"
        ),
    }
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for fname, content in files.items():
            zout.writestr(fname, content.encode("utf-8"))
    atomic_write_bytes(out_path, buf.getvalue())


def _et_xml_bytes(root: ET.Element) -> bytes:
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def split_bold_leadin(text: str) -> Tuple[Optional[str], str]:
    """Detect a concise lead-in phrase before ':' or '：' for visual hierarchy."""
    s = (text or "").strip()
    if not s:
        return None, ""
    m = re.match(r"^([^:：]{2,42}[:：])\s*(.+)$", s)
    if m:
        lead = m.group(1)
        rest = m.group(2)
        # Avoid splitting URLs (http:) or time stamps (10:30)
        if not re.search(r"(?:https?|ftp|\d)$", lead[:-1], re.IGNORECASE):
            return lead, rest
    return None, s


def _make_stdlib_rpr(
    font_pt: float,
    text: str,
    latin_sub: Optional[str],
    ea_font: Optional[str],
    bold: bool = False,
    scheme_color: Optional[str] = None,
) -> ET.Element:
    attrs = {
        "lang": "zh-CN" if contains_cjk(text) else "en-US",
        "sz": str(int(round(font_pt * 100))),
        "dirty": "0",
    }
    if bold:
        attrs["b"] = "1"
    r_pr = ET.Element(f"{{{A_NS}}}rPr", attrs)
    if scheme_color:
        r_pr.append(make_scheme_fill_et({"scheme": scheme_color}))
    if latin_sub:
        ET.SubElement(r_pr, f"{{{A_NS}}}latin", {"typeface": latin_sub})
    if ea_font and contains_cjk(text):
        ET.SubElement(r_pr, f"{{{A_NS}}}ea", {"typeface": ea_font})
    return r_pr


def _make_stdlib_txbody(
    paragraphs: Sequence[str],
    font_pt: float,
    latin_sub: Optional[str],
    ea_font: Optional[str],
    is_bullet: bool = False,
    bold: bool = False,
    align: Optional[str] = None,
    scheme_color: Optional[str] = None,
    leadin_scheme: Optional[str] = None,
    anchor: Optional[str] = None,
    inset_in: Optional[Tuple[float, float, float, float]] = None,
) -> ET.Element:
    """Create <p:txBody> with <a:noAutofit/>, bold lead-in support, and clean spacing."""
    tx_body = ET.Element(f"{{{P_NS}}}txBody")
    bpr_attrs: Dict[str, str] = {"wrap": "square"}
    if anchor:
        bpr_attrs["anchor"] = anchor
    if inset_in:
        l_in, t_in, r_in, b_in = inset_in
        bpr_attrs["lIns"] = str(int(l_in * EMU_PER_INCH))
        bpr_attrs["tIns"] = str(int(t_in * EMU_PER_INCH))
        bpr_attrs["rIns"] = str(int(r_in * EMU_PER_INCH))
        bpr_attrs["bIns"] = str(int(b_in * EMU_PER_INCH))
    body_pr = ET.SubElement(tx_body, f"{{{A_NS}}}bodyPr", bpr_attrs)
    ET.SubElement(body_pr, f"{{{A_NS}}}noAutofit")
    ET.SubElement(tx_body, f"{{{A_NS}}}lstStyle")

    sz_100 = str(int(round(font_pt * 100)))
    non_empty = [p.strip() for p in paragraphs if p and p.strip()] or [""]
    for p_idx, ptext in enumerate(non_empty):
        p_el = ET.SubElement(tx_body, f"{{{A_NS}}}p")
        ppr_attrs: Dict[str, str] = {"lvl": "0"}
        if align:
            ppr_attrs["algn"] = align
        ppr = ET.SubElement(p_el, f"{{{A_NS}}}pPr", ppr_attrs)
        if is_bullet and p_idx < len(non_empty) - 1:
            spc_aft = ET.SubElement(ppr, f"{{{A_NS}}}spcAft")
            ET.SubElement(spc_aft, f"{{{A_NS}}}spcPts", {"val": "700"})
        if ptext:
            lead, rest = split_bold_leadin(ptext) if is_bullet else (None, ptext)
            if lead:
                r1 = ET.SubElement(p_el, f"{{{A_NS}}}r")
                r1.append(_make_stdlib_rpr(font_pt, lead, latin_sub, ea_font, bold=True, scheme_color=leadin_scheme or scheme_color))
                t1 = ET.SubElement(r1, f"{{{A_NS}}}t")
                t1.text = lead + " "
                r2 = ET.SubElement(p_el, f"{{{A_NS}}}r")
                r2.append(_make_stdlib_rpr(font_pt, rest, latin_sub, ea_font, bold=bold, scheme_color=scheme_color))
                t2 = ET.SubElement(r2, f"{{{A_NS}}}t")
                t2.text = rest
            else:
                r_el = ET.SubElement(p_el, f"{{{A_NS}}}r")
                r_el.append(_make_stdlib_rpr(font_pt, ptext, latin_sub, ea_font, bold=bold, scheme_color=scheme_color))
                t_el = ET.SubElement(r_el, f"{{{A_NS}}}t")
                t_el.text = ptext
        else:
            ET.SubElement(p_el, f"{{{A_NS}}}endParaRPr", {"lang": "en-US", "sz": sz_100})
    return tx_body


def _make_stdlib_placeholder_sp(
    shape_id: int,
    name: str,
    ph_type: str,
    ph_idx: int,
    paragraphs: Sequence[str],
    font_pt: float,
    latin_sub: Optional[str],
    ea_font: Optional[str],
    override_box_in: Optional[Tuple[float, float, float, float]] = None,
    is_bullet: bool = False,
    bold: bool = False,
    leadin_scheme: Optional[str] = None,
    idx_explicit: bool = True,
) -> ET.Element:
    """Create a real slide placeholder <p:sp>. Leaves <p:spPr/> empty unless override_box_in is given."""
    sp = ET.Element(f"{{{P_NS}}}sp")
    nv = ET.SubElement(sp, f"{{{P_NS}}}nvSpPr")
    ET.SubElement(nv, f"{{{P_NS}}}cNvPr", {"id": str(shape_id), "name": name})
    cnv_sp = ET.SubElement(nv, f"{{{P_NS}}}cNvSpPr")
    ET.SubElement(cnv_sp, f"{{{A_NS}}}spLocks", {"noGrp": "1"})
    nv_pr = ET.SubElement(nv, f"{{{P_NS}}}nvPr")
    ph_attrs: Dict[str, str] = {}
    ooxml_type = _PH_TYPE_TO_OOXML.get(ph_type)
    if ooxml_type:
        ph_attrs["type"] = ooxml_type
    if idx_explicit and (ph_idx != 0 or ooxml_type not in ("title", "ctrTitle")):
        ph_attrs["idx"] = str(ph_idx)
    ET.SubElement(nv_pr, f"{{{P_NS}}}ph", ph_attrs)

    sp_pr = ET.SubElement(sp, f"{{{P_NS}}}spPr")
    if override_box_in is not None:
        lx, ty, wx, hy = override_box_in
        xfrm = ET.SubElement(sp_pr, f"{{{A_NS}}}xfrm")
        ET.SubElement(xfrm, f"{{{A_NS}}}off", {"x": str(int(lx * EMU_PER_INCH)), "y": str(int(ty * EMU_PER_INCH))})
        ET.SubElement(xfrm, f"{{{A_NS}}}ext", {"cx": str(int(wx * EMU_PER_INCH)), "cy": str(int(hy * EMU_PER_INCH))})

    sp.append(
        _make_stdlib_txbody(
            paragraphs,
            font_pt,
            latin_sub,
            ea_font,
            is_bullet=is_bullet,
            bold=bold,
            leadin_scheme=leadin_scheme,
        )
    )
    return sp


def _make_stdlib_styled_box(
    shape_id: int,
    name: str,
    box_in: Tuple[float, float, float, float],
    runs_paragraphs: List[List[Dict[str, Any]]],
    fill_cfg: Optional[Dict[str, Any]] = None,
    border_cfg: Optional[Dict[str, Any]] = None,
    border_pt: float = 0.75,
    prst: str = "roundRect",
    anchor: str = "ctr",
    inset_in: Tuple[float, float, float, float] = (0.14, 0.08, 0.12, 0.08),
) -> ET.Element:
    """Create a theme-linked styled rectangle/card shape using schemeClr (0 hardcoded RGB)."""
    lx, ty, wx, hy = box_in
    sp = ET.Element(f"{{{P_NS}}}sp")
    nv = ET.SubElement(sp, f"{{{P_NS}}}nvSpPr")
    ET.SubElement(nv, f"{{{P_NS}}}cNvPr", {"id": str(shape_id), "name": name})
    ET.SubElement(nv, f"{{{P_NS}}}cNvSpPr")
    ET.SubElement(nv, f"{{{P_NS}}}nvPr")
    sp_pr = ET.SubElement(sp, f"{{{P_NS}}}spPr")
    xfrm = ET.SubElement(sp_pr, f"{{{A_NS}}}xfrm")
    ET.SubElement(xfrm, f"{{{A_NS}}}off", {"x": str(int(lx * EMU_PER_INCH)), "y": str(int(ty * EMU_PER_INCH))})
    ET.SubElement(xfrm, f"{{{A_NS}}}ext", {"cx": str(int(wx * EMU_PER_INCH)), "cy": str(int(hy * EMU_PER_INCH))})
    pg = ET.SubElement(sp_pr, f"{{{A_NS}}}prstGeom", {"prst": prst})
    av = ET.SubElement(pg, f"{{{A_NS}}}avLst")
    if prst == "roundRect":
        ET.SubElement(av, f"{{{A_NS}}}gd", {"name": "adj", "fmla": "val 5000"})
    if fill_cfg is not None:
        sp_pr.append(make_scheme_fill_et(fill_cfg))
    else:
        ET.SubElement(sp_pr, f"{{{A_NS}}}noFill")
    sp_pr.append(make_scheme_line_et(border_cfg, width_pt=border_pt))

    tx_body = ET.SubElement(sp, f"{{{P_NS}}}txBody")
    l_i, t_i, r_i, b_i = inset_in
    bpr = ET.SubElement(
        tx_body,
        f"{{{A_NS}}}bodyPr",
        {
            "wrap": "square",
            "anchor": anchor,
            "lIns": str(int(l_i * EMU_PER_INCH)),
            "tIns": str(int(t_i * EMU_PER_INCH)),
            "rIns": str(int(r_i * EMU_PER_INCH)),
            "bIns": str(int(b_i * EMU_PER_INCH)),
        },
    )
    ET.SubElement(bpr, f"{{{A_NS}}}noAutofit")
    ET.SubElement(tx_body, f"{{{A_NS}}}lstStyle")

    for para_runs in runs_paragraphs:
        p_el = ET.SubElement(tx_body, f"{{{A_NS}}}p")
        algn = para_runs[0].get("align") if para_runs else None
        ppr = ET.SubElement(p_el, f"{{{A_NS}}}pPr", {"algn": algn} if algn else {})
        spc_after = para_runs[0].get("space_after_pt") if para_runs else None
        if spc_after:
            sa = ET.SubElement(ppr, f"{{{A_NS}}}spcAft")
            ET.SubElement(sa, f"{{{A_NS}}}spcPts", {"val": str(int(round(spc_after * 100)))})
        for rspec in para_runs:
            txt = str(rspec.get("text") or "")
            if not txt:
                continue
            r_el = ET.SubElement(p_el, f"{{{A_NS}}}r")
            r_el.append(
                _make_stdlib_rpr(
                    font_pt=float(rspec.get("font_pt", 13.0)),
                    text=txt,
                    latin_sub=rspec.get("latin_sub"),
                    ea_font=rspec.get("ea_font"),
                    bold=bool(rspec.get("bold", False)),
                    scheme_color=rspec.get("scheme_color"),
                )
            )
            t_el = ET.SubElement(r_el, f"{{{A_NS}}}t")
            t_el.text = txt
    return sp


def _make_stdlib_textbox_sp(
    shape_id: int,
    name: str,
    box_in: Tuple[float, float, float, float],
    text: str,
    font_pt: float,
    latin_sub: Optional[str],
    ea_font: Optional[str],
    scheme_color: Optional[str] = None,
    bold: bool = False,
    align: Optional[str] = None,
) -> ET.Element:
    lx, ty, wx, hy = box_in
    sp = ET.Element(f"{{{P_NS}}}sp")
    nv = ET.SubElement(sp, f"{{{P_NS}}}nvSpPr")
    ET.SubElement(nv, f"{{{P_NS}}}cNvPr", {"id": str(shape_id), "name": name})
    ET.SubElement(nv, f"{{{P_NS}}}cNvSpPr", {"txBox": "1"})
    ET.SubElement(nv, f"{{{P_NS}}}nvPr")
    sp_pr = ET.SubElement(sp, f"{{{P_NS}}}spPr")
    xfrm = ET.SubElement(sp_pr, f"{{{A_NS}}}xfrm")
    ET.SubElement(xfrm, f"{{{A_NS}}}off", {"x": str(int(lx * EMU_PER_INCH)), "y": str(int(ty * EMU_PER_INCH))})
    ET.SubElement(xfrm, f"{{{A_NS}}}ext", {"cx": str(int(wx * EMU_PER_INCH)), "cy": str(int(hy * EMU_PER_INCH))})
    prst = ET.SubElement(sp_pr, f"{{{A_NS}}}prstGeom", {"prst": "rect"})
    ET.SubElement(prst, f"{{{A_NS}}}avLst")
    ET.SubElement(sp_pr, f"{{{A_NS}}}noFill")
    sp.append(
        _make_stdlib_txbody(
            [text],
            font_pt,
            latin_sub,
            ea_font,
            bold=bold,
            align=align,
            scheme_color=scheme_color,
        )
    )
    return sp


def _make_stdlib_table(
    shape_id: int,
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
) -> ET.Element:
    """Create a native editable PowerPoint <a:tbl> inside <p:graphicFrame> with schemeClr styling."""
    lx, ty, wx, hy = box_in
    gf = ET.Element(f"{{{P_NS}}}graphicFrame")
    nv = ET.SubElement(gf, f"{{{P_NS}}}nvGraphicFramePr")
    ET.SubElement(nv, f"{{{P_NS}}}cNvPr", {"id": str(shape_id), "name": name})
    cnv_gf = ET.SubElement(nv, f"{{{P_NS}}}cNvGraphicFramePr")
    ET.SubElement(cnv_gf, f"{{{A_NS}}}graphicFrameLocks", {"noGrp": "1"})
    ET.SubElement(nv, f"{{{P_NS}}}nvPr")

    xfrm = ET.SubElement(gf, f"{{{P_NS}}}xfrm")
    ET.SubElement(xfrm, f"{{{A_NS}}}off", {"x": str(int(lx * EMU_PER_INCH)), "y": str(int(ty * EMU_PER_INCH))})
    ET.SubElement(xfrm, f"{{{A_NS}}}ext", {"cx": str(int(wx * EMU_PER_INCH)), "cy": str(int(hy * EMU_PER_INCH))})

    graphic = ET.SubElement(gf, f"{{{A_NS}}}graphic")
    gdata = ET.SubElement(graphic, f"{{{A_NS}}}graphicData", {"uri": "http://schemas.openxmlformats.org/drawingml/2006/table"})
    tbl = ET.SubElement(gdata, f"{{{A_NS}}}tbl")
    ET.SubElement(tbl, f"{{{A_NS}}}tblPr", {"firstRow": "1", "bandRow": "1"})

    grid = ET.SubElement(tbl, f"{{{A_NS}}}tblGrid")
    for cw in col_widths_in:
        ET.SubElement(grid, f"{{{A_NS}}}gridCol", {"w": str(int(round(cw * EMU_PER_INCH)))})

    all_grid = [headers] + rows
    row_h_emu = str(int(round((hy / max(1, len(all_grid))) * EMU_PER_INCH)))
    border_cfg = palette["border"]

    for r_i, row_vals in enumerate(all_grid):
        tr = ET.SubElement(tbl, f"{{{A_NS}}}tr", {"h": row_h_emu})
        is_hdr = r_i == 0
        is_ours = (highlight_row_idx is not None) and ((r_i - 1) == highlight_row_idx)
        for c_i, val in enumerate(row_vals):
            tc = ET.SubElement(tr, f"{{{A_NS}}}tc")
            txt = str(val or "").strip()
            algn = "l" if c_i == 0 else "ctr"
            if is_hdr:
                txt_scheme = palette["header_text_scheme"]
                fill_cfg = palette["header_fill"]
                is_bold = True
            elif is_ours:
                txt_scheme = palette["body_text_scheme"]
                fill_cfg = palette["ours_fill"]
                is_bold = True
            else:
                txt_scheme = palette["body_text_scheme"]
                fill_cfg = palette["zebra_fill"] if (r_i % 2 == 0) else None
                is_bold = False

            tx_b = ET.SubElement(tc, f"{{{A_NS}}}txBody")
            bpr = ET.SubElement(tx_b, f"{{{A_NS}}}bodyPr", {"wrap": "square"})
            ET.SubElement(bpr, f"{{{A_NS}}}noAutofit")
            ET.SubElement(tx_b, f"{{{A_NS}}}lstStyle")
            p_el = ET.SubElement(tx_b, f"{{{A_NS}}}p")
            ET.SubElement(p_el, f"{{{A_NS}}}pPr", {"algn": algn})
            r_el = ET.SubElement(p_el, f"{{{A_NS}}}r")
            r_el.append(
                _make_stdlib_rpr(
                    font_pt=font_pt if not is_hdr else min(font_pt + 0.5, 14.0),
                    text=txt or " ",
                    latin_sub=latin_sub,
                    ea_font=ea_font,
                    bold=is_bold,
                    scheme_color=txt_scheme,
                )
            )
            t_el = ET.SubElement(r_el, f"{{{A_NS}}}t")
            t_el.text = txt

            tc_pr = ET.SubElement(
                tc,
                f"{{{A_NS}}}tcPr",
                {
                    "marL": "91440",
                    "marR": "91440",
                    "marT": "45720",
                    "marB": "45720",
                    "anchor": "ctr",
                },
            )
            for btag in ("lnL", "lnR", "lnT", "lnB"):
                ln = ET.SubElement(tc_pr, f"{{{A_NS}}}{btag}", {"w": "6350"})
                if btag in ("lnT", "lnB"):
                    ln.append(make_scheme_fill_et(border_cfg))
                else:
                    ET.SubElement(ln, f"{{{A_NS}}}noFill")
            if fill_cfg is not None:
                tc_pr.append(make_scheme_fill_et(fill_cfg))
            else:
                ET.SubElement(tc_pr, f"{{{A_NS}}}noFill")
    return gf


def _make_stdlib_pic(
    shape_id: int,
    name: str,
    rel_id: str,
    box_in: Tuple[float, float, float, float],
) -> ET.Element:
    lx, ty, wx, hy = box_in
    pic = ET.Element(f"{{{P_NS}}}pic")
    nv = ET.SubElement(pic, f"{{{P_NS}}}nvPicPr")
    ET.SubElement(nv, f"{{{P_NS}}}cNvPr", {"id": str(shape_id), "name": name})
    cnv_p = ET.SubElement(nv, f"{{{P_NS}}}cNvPicPr")
    ET.SubElement(cnv_p, f"{{{A_NS}}}picLocks", {"noChangeAspect": "1"})
    ET.SubElement(nv, f"{{{P_NS}}}nvPr")
    blip_fill = ET.SubElement(pic, f"{{{P_NS}}}blipFill")
    ET.SubElement(blip_fill, f"{{{A_NS}}}blip", {f"{{{R_NS}}}embed": rel_id})
    stretch = ET.SubElement(blip_fill, f"{{{A_NS}}}stretch")
    ET.SubElement(stretch, f"{{{A_NS}}}fillRect")
    sp_pr = ET.SubElement(pic, f"{{{P_NS}}}spPr")
    xfrm = ET.SubElement(sp_pr, f"{{{A_NS}}}xfrm")
    ET.SubElement(xfrm, f"{{{A_NS}}}off", {"x": str(int(lx * EMU_PER_INCH)), "y": str(int(ty * EMU_PER_INCH))})
    ET.SubElement(xfrm, f"{{{A_NS}}}ext", {"cx": str(int(wx * EMU_PER_INCH)), "cy": str(int(hy * EMU_PER_INCH))})
    prst = ET.SubElement(sp_pr, f"{{{A_NS}}}prstGeom", {"prst": "rect"})
    ET.SubElement(prst, f"{{{A_NS}}}avLst")
    return pic


def _make_stdlib_notes_xml(notes_text: str) -> bytes:
    root = ET.Element(f"{{{P_NS}}}notes")
    csld = ET.SubElement(root, f"{{{P_NS}}}cSld")
    sp_tree = ET.SubElement(csld, f"{{{P_NS}}}spTree")
    nvg = ET.SubElement(sp_tree, f"{{{P_NS}}}nvGrpSpPr")
    ET.SubElement(nvg, f"{{{P_NS}}}cNvPr", {"id": "1", "name": ""})
    ET.SubElement(nvg, f"{{{P_NS}}}cNvGrpSpPr")
    ET.SubElement(nvg, f"{{{P_NS}}}nvPr")
    ET.SubElement(sp_tree, f"{{{P_NS}}}grpSpPr")

    sp = ET.SubElement(sp_tree, f"{{{P_NS}}}sp")
    nv = ET.SubElement(sp, f"{{{P_NS}}}nvSpPr")
    ET.SubElement(nv, f"{{{P_NS}}}cNvPr", {"id": "2", "name": "Notes Placeholder 1"})
    cnv_sp = ET.SubElement(nv, f"{{{P_NS}}}cNvSpPr")
    ET.SubElement(cnv_sp, f"{{{A_NS}}}spLocks", {"noGrp": "1"})
    nv_pr = ET.SubElement(nv, f"{{{P_NS}}}nvPr")
    ET.SubElement(nv_pr, f"{{{P_NS}}}ph", {"type": "body", "idx": "1"})
    ET.SubElement(sp, f"{{{P_NS}}}spPr")

    tx_body = ET.SubElement(sp, f"{{{P_NS}}}txBody")
    ET.SubElement(tx_body, f"{{{A_NS}}}bodyPr")
    ET.SubElement(tx_body, f"{{{A_NS}}}lstStyle")
    for line in (notes_text or "").splitlines() or [""]:
        p_el = ET.SubElement(tx_body, f"{{{A_NS}}}p")
        r_el = ET.SubElement(p_el, f"{{{A_NS}}}r")
        ET.SubElement(r_el, f"{{{A_NS}}}rPr", {"lang": "zh-CN" if contains_cjk(line) else "en-US", "dirty": "0"})
        t_el = ET.SubElement(r_el, f"{{{A_NS}}}t")
        t_el.text = line
    return _et_xml_bytes(root)


def _xml_escape_attr(val: str) -> str:
    return (
        val.replace("&", "&amp;")
        .replace('"', "&quot;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )


def _make_rels_xml(rels: List[Tuple[Any, ...]]) -> bytes:
    parts = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        f'<Relationships xmlns="{REL_NS}">',
    ]
    for item in rels:
        rid, rtype, target = item[0], item[1], item[2]
        tmode = item[3] if len(item) >= 4 else ""
        tm_attr = f' TargetMode="{_xml_escape_attr(str(tmode))}"' if tmode else ""
        parts.append(
            f'<Relationship Id="{_xml_escape_attr(str(rid))}" Type="{_xml_escape_attr(str(rtype))}" Target="{_xml_escape_attr(str(target))}"{tm_attr}/>'
        )
    parts.append("</Relationships>")
    return "".join(parts).encode("utf-8")


def _serialize_rels_root(rels_root: ET.Element) -> bytes:
    rels: List[Tuple[str, str, str, str]] = []
    for ch in list(rels_root):
        if ch.tag.endswith("Relationship"):
            rels.append((ch.get("Id") or "", ch.get("Type") or "", ch.get("Target") or "", ch.get("TargetMode") or ""))
    return _make_rels_xml(rels)


def _serialize_ct_root(ct_root: ET.Element) -> bytes:
    parts = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        f'<Types xmlns="{CT_NS}">',
    ]
    for ch in list(ct_root):
        tag = ch.tag.split("}")[-1]
        if tag == "Default":
            parts.append(
                f'<Default Extension="{_xml_escape_attr(ch.get("Extension") or "")}" '
                f'ContentType="{_xml_escape_attr(ch.get("ContentType") or "")}"/>'
            )
        elif tag == "Override":
            parts.append(
                f'<Override PartName="{_xml_escape_attr(ch.get("PartName") or "")}" '
                f'ContentType="{_xml_escape_attr(ch.get("ContentType") or "")}"/>'
            )
    parts.append("</Types>")
    return "".join(parts).encode("utf-8")


def _insert_sld_id_lst_canonical(pres_root: ET.Element) -> ET.Element:
    existing = pres_root.find(f"{{{P_NS}}}sldIdLst")
    if existing is not None:
        return existing
    sld_id_lst = ET.Element(f"{{{P_NS}}}sldIdLst")
    before_tags = {
        f"{{{P_NS}}}sldMasterIdLst",
        f"{{{P_NS}}}notesMasterIdLst",
        f"{{{P_NS}}}handoutMasterIdLst",
    }
    after_tags = {
        f"{{{P_NS}}}sldSz",
        f"{{{P_NS}}}notesSz",
        f"{{{P_NS}}}smartTags",
        f"{{{P_NS}}}embeddedFontLst",
        f"{{{P_NS}}}custShowLst",
        f"{{{P_NS}}}photoAlbum",
        f"{{{P_NS}}}custDataLst",
        f"{{{P_NS}}}kinsoku",
        f"{{{P_NS}}}defaultTextStyle",
        f"{{{P_NS}}}modifyVerifier",
        f"{{{P_NS}}}extLst",
    }
    children = list(pres_root)
    last_before = [i for i, c in enumerate(children) if c.tag in before_tags]
    if last_before:
        idx = max(last_before) + 1
    else:
        idx = next((i for i, c in enumerate(children) if c.tag in after_tags), len(children))
    pres_root.insert(idx, sld_id_lst)
    return sld_id_lst


def _ensure_notes_master_stdlib(
    parts: Dict[str, bytes],
    pres_root: ET.Element,
    pres_rels_root: ET.Element,
    ct_root: ET.Element,
    max_rid: int,
) -> Tuple[str, int]:
    """Ensure a minimal ECMA-376 notesMaster exists when adding notes slides in stdlib backend."""
    existing = next((n for n in sorted(parts) if re.match(r"^ppt/notesMasters/notesMaster\d+\.xml$", n)), None)
    if existing:
        return existing, max_rid
    nm_part = "ppt/notesMasters/notesMaster1.xml"
    nm_rels = "ppt/notesMasters/_rels/notesMaster1.xml.rels"
    theme_part = next((n for n in sorted(parts) if re.match(r"^ppt/theme/theme\d+\.xml$", n)), None)
    nm_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<p:notesMaster xmlns:a="{A_NS}" xmlns:r="{R_NS}" xmlns:p="{P_NS}">'
        '<p:cSld><p:spTree>'
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr/>'
        '</p:spTree></p:cSld>'
        '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
        'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
        '</p:notesMaster>'
    ).encode("utf-8")
    parts[nm_part] = nm_xml
    if theme_part:
        parts[nm_rels] = _make_rels_xml(
            [("rId1", RELTYPE_THEME, posixpath.relpath(theme_part, "ppt/notesMasters"))]
        )
    max_rid += 1
    nm_rid = f"rId{max_rid}"
    ET.SubElement(
        pres_rels_root,
        f"{{{REL_NS}}}Relationship",
        {"Id": nm_rid, "Type": RELTYPE_NOTES_MASTER, "Target": "notesMasters/notesMaster1.xml"},
    )
    nm_lst = pres_root.find(f"{{{P_NS}}}notesMasterIdLst")
    if nm_lst is None:
        nm_lst = ET.Element(f"{{{P_NS}}}notesMasterIdLst")
        children = list(pres_root)
        idx = next((i + 1 for i, c in enumerate(children) if c.tag == f"{{{P_NS}}}sldMasterIdLst"), 0)
        pres_root.insert(idx, nm_lst)
    ET.SubElement(nm_lst, f"{{{P_NS}}}notesMasterId", {f"{{{R_NS}}}id": nm_rid})
    existing_pn = {ch.get("PartName") for ch in list(ct_root) if ch.tag.endswith("Override")}
    if f"/{nm_part}" not in existing_pn:
        ET.SubElement(
            ct_root,
            f"{{{CT_NS}}}Override",
            {
                "PartName": f"/{nm_part}",
                "ContentType": "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml",
            },
        )
    return nm_part, max_rid


def _collect_referenced_parts(parts: Dict[str, bytes]) -> Set[str]:
    reachable: Set[str] = {"[Content_Types].xml", "_rels/.rels"}
    queue: List[str] = ["_rels/.rels"]
    visited_rels: Set[str] = set()

    def _enqueue_rels(rels_part: str, base_part: str) -> None:
        if rels_part in visited_rels or rels_part not in parts:
            return
        visited_rels.add(rels_part)
        reachable.add(rels_part)
        try:
            rroot = ET.fromstring(parts[rels_part])
        except Exception:
            return
        for ch in list(rroot):
            if ch.tag.endswith("Relationship"):
                if (ch.get("TargetMode") or "").lower() == "external":
                    continue
                tgt = ch.get("Target") or ""
                if not tgt:
                    continue
                resolved = _resolve_rel_target(base_part, tgt)
                if resolved in parts and resolved not in reachable:
                    reachable.add(resolved)
                    queue.append(resolved)

    while queue:
        cur = queue.pop(0)
        if cur == "_rels/.rels":
            _enqueue_rels("_rels/.rels", "")
        else:
            _enqueue_rels(_rels_path_for(cur), cur)
    return reachable


def _allocate_next_notes_num(parts: Dict[str, bytes]) -> int:
    nums = [
        int(m.group(1))
        for n in parts
        for m in [re.match(r"^ppt/notesSlides/notesSlide(\d+)\.xml$", n)]
        if m
    ]
    return (max(nums) + 1) if nums else 1


def _append_extra_elements_stdlib(
    sp_tree: ET.Element,
    srels_root: Optional[ET.Element],
    slide_rels_list: Optional[List[Tuple[str, str, str]]],
    spec: Dict[str, Any],
    parts: Dict[str, bytes],
    slide_tag: str,
    shape_id: int,
    next_s_rid: int,
) -> Tuple[int, int]:
    """Append native table, styled cards/strips, textboxes, and picture+caption in stdlib backend."""
    # Styled boxes (eyebrow, cover highlights, KPI cards, mechanism cards, takeaway strip, accent bars)
    for sb in spec.get("styled_boxes") or []:
        shape_id += 1
        sp_tree.append(
            _make_stdlib_styled_box(
                shape_id=shape_id,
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
        )

    # Native editable table
    if spec.get("native_table"):
        nt = spec["native_table"]
        shape_id += 1
        sp_tree.append(
            _make_stdlib_table(
                shape_id=shape_id,
                name=nt.get("name", "Data Table"),
                box_in=nt["box_in"],
                headers=nt["headers"],
                rows=nt["rows"],
                col_widths_in=nt["col_widths_in"],
                highlight_row_idx=nt.get("highlight_row_idx"),
                font_pt=float(nt.get("font_pt", 12.0)),
                latin_sub=nt.get("latin_sub"),
                ea_font=nt.get("ea_font"),
                palette=nt["palette"],
            )
        )
        if nt.get("caption_box"):
            cb = nt["caption_box"]
            shape_id += 1
            sp_tree.append(
                _make_stdlib_textbox_sp(
                    shape_id=shape_id,
                    name=cb.get("name", "Table Caption"),
                    box_in=cb["box_in"],
                    text=cb["text"],
                    font_pt=float(cb["font_pt"]),
                    latin_sub=cb.get("latin_sub"),
                    ea_font=cb.get("ea_font"),
                    scheme_color=cb.get("scheme_color"),
                    bold=bool(cb.get("bold", False)),
                )
            )

    # Picture + caption
    if spec.get("picture"):
        pic = spec["picture"]
        img_path = Path(pic["img_path"])
        if img_path.exists():
            media_name = f"fig_{slide_tag}_{pic['fig_id']}.png"
            parts[f"ppt/media/{media_name}"] = img_path.read_bytes()
            next_s_rid += 1
            img_rid = f"rId{next_s_rid}"
            if srels_root is not None:
                ET.SubElement(
                    srels_root,
                    f"{{{REL_NS}}}Relationship",
                    {"Id": img_rid, "Type": RELTYPE_IMAGE, "Target": f"../media/{media_name}"},
                )
            elif slide_rels_list is not None:
                slide_rels_list.append((img_rid, RELTYPE_IMAGE, f"../media/{media_name}"))
            shape_id += 1
            sp_tree.append(_make_stdlib_pic(shape_id=shape_id, name=f"Figure {pic['fig_id']}", rel_id=img_rid, box_in=pic["box_in"]))
            if pic.get("caption_box"):
                cb = pic["caption_box"]
                shape_id += 1
                sp_tree.append(
                    _make_stdlib_textbox_sp(
                        shape_id=shape_id,
                        name=f"Figure Caption {pic['fig_id']}",
                        box_in=cb["box_in"],
                        text=cb["text"],
                        font_pt=float(cb["font_pt"]),
                        latin_sub=cb.get("latin_sub"),
                        ea_font=cb.get("ea_font"),
                        scheme_color=cb.get("scheme_color"),
                        align=cb.get("align"),
                    )
                )

    if spec.get("footnote_box"):
        fb = spec["footnote_box"]
        shape_id += 1
        sp_tree.append(
            _make_stdlib_textbox_sp(
                shape_id=shape_id,
                name="Source Footnote",
                box_in=fb["box_in"],
                text=fb["text"],
                font_pt=float(fb["font_pt"]),
                latin_sub=fb.get("latin_sub"),
                ea_font=fb.get("ea_font"),
                scheme_color=fb.get("scheme_color"),
            )
        )

    return shape_id, next_s_rid


def _update_existing_slide_in_place_stdlib(
    sld_root: ET.Element,
    srels_root: ET.Element,
    spart: str,
    spec: Dict[str, Any],
    parts: Dict[str, bytes],
    notes_master_part: Optional[str],
    ct_root: ET.Element,
) -> None:
    """Modify existing slide XML in-place preserving untouched shapes, logos, charts, and links."""
    csld = sld_root.find(f"{{{P_NS}}}cSld")
    if csld is None:
        return
    sp_tree = csld.find(f"{{{P_NS}}}spTree")
    if sp_tree is None:
        return

    max_id = 10
    for el in sp_tree.iter():
        if el.tag.endswith("cNvPr") and (el.get("id") or "").isdigit():
            max_id = max(max_id, int(el.get("id")))

    existing_by_idx: Dict[int, ET.Element] = {}
    existing_by_type: Dict[str, ET.Element] = {}
    remove_idxs: Set[int] = {int(x) for x in (spec.get("remove_ph_idxs") or []) if isinstance(x, int)}
    for sp in list(sp_tree.findall(f"{{{P_NS}}}sp")):
        ph = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
        if ph is None:
            continue
        raw_type = ph.get("type")
        ptype = _OOXML_PH_TYPE_MAP.get(raw_type, (raw_type or "OBJECT").upper())
        raw_idx = ph.get("idx")
        idx_val = int(raw_idx) if (raw_idx and raw_idx.isdigit()) else 0
        if idx_val in remove_idxs:
            sp_tree.remove(sp)
            continue
        existing_by_idx[idx_val] = sp
        existing_by_type.setdefault(ptype, sp)

    # When replacing a slide with newly authored tables/cards/figures, remove old authored content tables/cards
    # while strictly preserving non-placeholder logos/brand badges!
    if spec.get("native_table"):
        for gf in list(sp_tree.findall(f"{{{P_NS}}}graphicFrame")):
            if gf.find(f".//{{{A_NS}}}tbl") is not None:
                sp_tree.remove(gf)

    for ph_item in spec["placeholders"]:
        target_sp = existing_by_idx.get(ph_item["idx"]) or existing_by_type.get(ph_item["type"])
        if target_sp is not None:
            # Consume override_box_in if requested!
            if ph_item.get("override_box_in") is not None:
                lx, ty, wx, hy = ph_item["override_box_in"]
                sp_pr = target_sp.find(f"{{{P_NS}}}spPr")
                if sp_pr is None:
                    sp_pr = ET.Element(f"{{{P_NS}}}spPr")
                    target_sp.insert(1, sp_pr)
                old_x = sp_pr.find(f"{{{A_NS}}}xfrm")
                if old_x is not None:
                    sp_pr.remove(old_x)
                xfrm = ET.Element(f"{{{A_NS}}}xfrm")
                ET.SubElement(xfrm, f"{{{A_NS}}}off", {"x": str(int(lx * EMU_PER_INCH)), "y": str(int(ty * EMU_PER_INCH))})
                ET.SubElement(xfrm, f"{{{A_NS}}}ext", {"cx": str(int(wx * EMU_PER_INCH)), "cy": str(int(hy * EMU_PER_INCH))})
                sp_pr.insert(0, xfrm)
            old_tx = target_sp.find(f"{{{P_NS}}}txBody")
            if old_tx is not None:
                target_sp.remove(old_tx)
            target_sp.append(
                _make_stdlib_txbody(
                    ph_item["paragraphs"],
                    ph_item["font_pt"],
                    ph_item["latin_sub"],
                    ph_item["ea_font"],
                    is_bullet=bool(ph_item.get("is_bullet", False)),
                    bold=bool(ph_item.get("bold", False)),
                    leadin_scheme=ph_item.get("leadin_scheme"),
                )
            )
        else:
            max_id += 1
            sp_tree.append(
                _make_stdlib_placeholder_sp(
                    shape_id=max_id,
                    name=ph_item["name"],
                    ph_type=ph_item["type"],
                    ph_idx=ph_item["idx"],
                    paragraphs=ph_item["paragraphs"],
                    font_pt=ph_item["font_pt"],
                    latin_sub=ph_item["latin_sub"],
                    ea_font=ph_item["ea_font"],
                    override_box_in=ph_item.get("override_box_in"),
                    is_bullet=bool(ph_item.get("is_bullet", False)),
                    bold=bool(ph_item.get("bold", False)),
                    leadin_scheme=ph_item.get("leadin_scheme"),
                    idx_explicit=bool(ph_item.get("idx_explicit", True)),
                )
            )

    max_s_rid = 5
    existing_notes_rel = None
    for r in list(srels_root):
        if r.tag.endswith("Relationship"):
            m = re.match(r"^rId(\d+)$", r.get("Id") or "")
            if m:
                max_s_rid = max(max_s_rid, int(m.group(1)))
            if r.get("Type") == RELTYPE_NOTES:
                existing_notes_rel = r

    slide_tag = posixpath.basename(spart).replace(".xml", "")
    max_id, max_s_rid = _append_extra_elements_stdlib(
        sp_tree=sp_tree,
        srels_root=srels_root,
        slide_rels_list=None,
        spec=spec,
        parts=parts,
        slide_tag=slide_tag,
        shape_id=max_id,
        next_s_rid=max_s_rid,
    )

    if spec.get("notes_text"):
        if existing_notes_rel is not None:
            npart = _resolve_rel_target(spart, existing_notes_rel.get("Target") or "")
            parts[npart] = _make_stdlib_notes_xml(spec["notes_text"])
        else:
            # Allocate guaranteed unique notesSlideN.xml & back-link to ACTUAL slide part filename!
            n_num = _allocate_next_notes_num(parts)
            npart = f"ppt/notesSlides/notesSlide{n_num}.xml"
            nrp = f"ppt/notesSlides/_rels/notesSlide{n_num}.xml.rels"
            max_s_rid += 1
            n_rid = f"rId{max_s_rid}"
            ET.SubElement(
                srels_root,
                f"{{{REL_NS}}}Relationship",
                {"Id": n_rid, "Type": RELTYPE_NOTES, "Target": f"../notesSlides/notesSlide{n_num}.xml"},
            )
            parts[npart] = _make_stdlib_notes_xml(spec["notes_text"])
            n_rels: List[Tuple[str, str, str]] = [("rId1", RELTYPE_SLIDE, f"../slides/{posixpath.basename(spart)}")]
            if notes_master_part:
                n_rels.append(("rId2", RELTYPE_NOTES_MASTER, posixpath.relpath(notes_master_part, "ppt/notesSlides")))
            parts[nrp] = _make_rels_xml(n_rels)
            existing_pn = {ch.get("PartName") for ch in list(ct_root) if ch.tag.endswith("Override")}
            if f"/{npart}" not in existing_pn:
                ET.SubElement(
                    ct_root,
                    f"{{{CT_NS}}}Override",
                    {
                        "PartName": f"/{npart}",
                        "ContentType": "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml",
                    },
                )


def build_pptx_stdlib(
    source_zip_path: Path,
    pptx_out: Path,
    slides_spec: List[Dict[str, Any]],
    edit_mode: bool,
    changes: List[str],
) -> None:
    """Build or targeted-edit PPTX using pure stdlib zipfile + ElementTree.

    In edit_mode=True, each entry in slides_spec can specify:
      - edit_action: 'keep' (untouched original slide), 'modify' (in-place update by slide_id),
        or 'add' (new slide). Original slides omitted from slides_spec are cleanly deleted!
    """
    with zipfile.ZipFile(source_zip_path, "r") as zin:
        parts: Dict[str, bytes] = {item.filename: zin.read(item.filename) for item in zin.infolist()}

    ct_root = ET.fromstring(parts["[Content_Types].xml"])
    for ch in list(ct_root):
        ctype = ch.get("ContentType") or ""
        if "presentationml.template.main+xml" in ctype or "presentationml.slideshow.main+xml" in ctype:
            ch.set(
                "ContentType",
                ctype.replace(
                    "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml",
                    "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
                ).replace(
                    "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml",
                    "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
                ),
            )

    has_png_def = any(
        ch.tag.endswith("Default") and (ch.get("Extension") or "").lower() == "png" for ch in list(ct_root)
    )
    if not has_png_def:
        ET.SubElement(ct_root, f"{{{CT_NS}}}Default", {"Extension": "png", "ContentType": "image/png"})

    pres_root = ET.fromstring(parts["ppt/presentation.xml"])
    pres_rels_root = ET.fromstring(parts["ppt/_rels/presentation.xml.rels"])
    notes_master_part = next((n for n in parts if re.match(r"^ppt/notesMasters/notesMaster\d+\.xml$", n)), None)

    rid_to_target: Dict[str, str] = {}
    for rel in list(pres_rels_root):
        if rel.tag.endswith("Relationship"):
            if (rel.get("TargetMode") or "").lower() == "external":
                continue
            rid = rel.get("Id") or ""
            tgt = _resolve_rel_target("ppt/presentation.xml", rel.get("Target") or "")
            rid_to_target[rid] = tgt

    max_rid = 10
    for rel in list(pres_rels_root):
        m = re.match(r"^rId(\d+)$", rel.get("Id") or "")
        if m:
            max_rid = max(max_rid, int(m.group(1)))

    if any(spec.get("notes_text") for spec in slides_spec) and not notes_master_part:
        notes_master_part, max_rid = _ensure_notes_master_stdlib(parts, pres_root, pres_rels_root, ct_root, max_rid)

    sld_id_lst = _insert_sld_id_lst_canonical(pres_root)
    old_entries: List[Tuple[str, ET.Element, str, str]] = []
    old_by_id: Dict[str, Tuple[ET.Element, str, str]] = {}
    for sid in list(sld_id_lst):
        rid = sid.get(f"{{{R_NS}}}id") or ""
        spart = rid_to_target.get(rid, "")
        sid_val = str(sid.get("id") or "")
        old_entries.append((sid_val, sid, rid, spart))
        if sid_val:
            old_by_id[sid_val] = (sid, rid, spart)

    max_sld_id = 256
    for sid_val, _, _, _ in old_entries:
        if sid_val.isdigit():
            max_sld_id = max(max_sld_id, int(sid_val))

    existing_slide_nums = {
        int(m.group(1))
        for n in parts
        for m in [re.match(r"^ppt/slides/slide(\d+)\.xml$", n)]
        if m
    }
    next_slide_num = (max(existing_slide_nums) + 1) if (edit_mode and existing_slide_nums) else 1
    existing_ct_pn = {ch.get("PartName") for ch in list(ct_root) if ch.tag.endswith("Override")}

    def _create_new_slide(spec: Dict[str, Any]) -> Tuple[ET.Element, str]:
        nonlocal next_slide_num, max_rid, max_sld_id
        k = next_slide_num
        next_slide_num += 1
        spart = f"ppt/slides/slide{k}.xml"
        srp = f"ppt/slides/_rels/slide{k}.xml.rels"

        lpart = spec["layout_part"]
        if not lpart or lpart not in parts:
            lpart = next((n for n in sorted(parts) if n.startswith("ppt/slideLayouts/slideLayout") and n.endswith(".xml")), "ppt/slideLayouts/slideLayout1.xml")
        rel_layout_target = posixpath.relpath(lpart, "ppt/slides")

        sld_root = ET.Element(f"{{{P_NS}}}sld")
        csld = ET.SubElement(sld_root, f"{{{P_NS}}}cSld")
        sp_tree = ET.SubElement(csld, f"{{{P_NS}}}spTree")
        nvg = ET.SubElement(sp_tree, f"{{{P_NS}}}nvGrpSpPr")
        ET.SubElement(nvg, f"{{{P_NS}}}cNvPr", {"id": "1", "name": ""})
        ET.SubElement(nvg, f"{{{P_NS}}}cNvGrpSpPr")
        ET.SubElement(nvg, f"{{{P_NS}}}nvPr")
        ET.SubElement(sp_tree, f"{{{P_NS}}}grpSpPr")

        shape_id = 2
        for ph_item in spec["placeholders"]:
            sp_tree.append(
                _make_stdlib_placeholder_sp(
                    shape_id=shape_id,
                    name=ph_item["name"],
                    ph_type=ph_item["type"],
                    ph_idx=ph_item["idx"],
                    paragraphs=ph_item["paragraphs"],
                    font_pt=ph_item["font_pt"],
                    latin_sub=ph_item["latin_sub"],
                    ea_font=ph_item["ea_font"],
                    override_box_in=ph_item.get("override_box_in"),
                    is_bullet=bool(ph_item.get("is_bullet", False)),
                    bold=bool(ph_item.get("bold", False)),
                    leadin_scheme=ph_item.get("leadin_scheme"),
                    idx_explicit=bool(ph_item.get("idx_explicit", True)),
                )
            )
            shape_id += 1

        slide_rels: List[Tuple[str, str, str]] = [("rId1", RELTYPE_LAYOUT, rel_layout_target)]
        next_s_rid = 1

        shape_id, next_s_rid = _append_extra_elements_stdlib(
            sp_tree=sp_tree,
            srels_root=None,
            slide_rels_list=slide_rels,
            spec=spec,
            parts=parts,
            slide_tag=f"s{k}",
            shape_id=shape_id,
            next_s_rid=next_s_rid,
        )

        if spec.get("notes_text"):
            n_num = _allocate_next_notes_num(parts)
            npart = f"ppt/notesSlides/notesSlide{n_num}.xml"
            nrp = f"ppt/notesSlides/_rels/notesSlide{n_num}.xml.rels"
            next_s_rid += 1
            n_rid = f"rId{next_s_rid}"
            slide_rels.append((n_rid, RELTYPE_NOTES, f"../notesSlides/notesSlide{n_num}.xml"))
            parts[npart] = _make_stdlib_notes_xml(spec["notes_text"])
            n_rels: List[Tuple[str, str, str]] = [("rId1", RELTYPE_SLIDE, f"../slides/slide{k}.xml")]
            if notes_master_part:
                n_rels.append(("rId2", RELTYPE_NOTES_MASTER, posixpath.relpath(notes_master_part, "ppt/notesSlides")))
            parts[nrp] = _make_rels_xml(n_rels)
            if f"/{npart}" not in existing_ct_pn:
                ET.SubElement(
                    ct_root,
                    f"{{{CT_NS}}}Override",
                    {
                        "PartName": f"/{npart}",
                        "ContentType": "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml",
                    },
                )
                existing_ct_pn.add(f"/{npart}")

        parts[spart] = _et_xml_bytes(sld_root)
        parts[srp] = _make_rels_xml(slide_rels)
        if f"/{spart}" not in existing_ct_pn:
            ET.SubElement(
                ct_root,
                f"{{{CT_NS}}}Override",
                {
                    "PartName": f"/{spart}",
                    "ContentType": "application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
                },
            )
            existing_ct_pn.add(f"/{spart}")

        max_rid += 1
        max_sld_id += 1
        pres_rid = f"rId{max_rid}"
        ET.SubElement(
            pres_rels_root,
            f"{{{REL_NS}}}Relationship",
            {"Id": pres_rid, "Type": RELTYPE_SLIDE, "Target": f"slides/slide{k}.xml"},
        )
        new_sid = ET.Element(f"{{{P_NS}}}sldId", {"id": str(max_sld_id), f"{{{R_NS}}}id": pres_rid})
        return new_sid, pres_rid

    if not edit_mode:
        cust_show = pres_root.find(f"{{{P_NS}}}custShowLst")
        if cust_show is not None:
            pres_root.remove(cust_show)
        for _, sid, _, _ in old_entries:
            sld_id_lst.remove(sid)
        old_rids = {rid for _, _, rid, _ in old_entries}
        for rel in list(pres_rels_root):
            if rel.get("Id") in old_rids or rel.get("Type") == RELTYPE_SLIDE:
                pres_rels_root.remove(rel)
        if old_entries:
            changes.append(f"Deleted {len(old_entries)} template sample slide(s) cleanly via stdlib OOXML.")
        for spec in slides_spec:
            new_sid, _ = _create_new_slide(spec)
            sld_id_lst.append(new_sid)
    else:
        # Rebuild sldIdLst in exact target order, preserving untouched slides and updating modified ones in-place!
        for _, sid, _, _ in old_entries:
            sld_id_lst.remove(sid)

        kept_rids: Set[str] = set()
        used_src_ids: Set[str] = set()
        for spec in slides_spec:
            action = spec.get("edit_action", "add")
            src_id = str(spec.get("source_slide_id") or "")
            if action in ("keep", "modify") and src_id in old_by_id:
                if src_id in used_src_ids:
                    raise ValueError(f"Duplicate targeting of source_slide_id '{src_id}' in edit_mode")
                used_src_ids.add(src_id)
                orig_sid, orig_rid, orig_spart = old_by_id[src_id]
                kept_rids.add(orig_rid)
                sld_id_lst.append(orig_sid)
                if action == "modify" and orig_spart in parts:
                    sroot = ET.fromstring(parts[orig_spart])
                    srp = _rels_path_for(orig_spart)
                    srels_root = ET.fromstring(parts[srp]) if srp in parts else ET.Element(f"{{{REL_NS}}}Relationships")
                    _update_existing_slide_in_place_stdlib(
                        sld_root=sroot,
                        srels_root=srels_root,
                        spart=orig_spart,
                        spec=spec,
                        parts=parts,
                        notes_master_part=notes_master_part,
                        ct_root=ct_root,
                    )
                    parts[orig_spart] = _et_xml_bytes(sroot)
                    parts[srp] = _serialize_rels_root(srels_root)
            else:
                new_sid, new_rid = _create_new_slide(spec)
                kept_rids.add(new_rid)
                sld_id_lst.append(new_sid)

        # Drop pres_rels for deleted original slides
        dropped_count = 0
        for _, _, orig_rid, _ in old_entries:
            if orig_rid not in kept_rids:
                dropped_count += 1
                for rel in list(pres_rels_root):
                    if rel.get("Id") == orig_rid:
                        pres_rels_root.remove(rel)
        if dropped_count:
            changes.append(f"Deleted {dropped_count} targeted slide(s) from starting deck via stdlib OOXML.")

    parts["ppt/presentation.xml"] = _et_xml_bytes(pres_root)
    parts["ppt/_rels/presentation.xml.rels"] = _serialize_rels_root(pres_rels_root)

    reachable = _collect_referenced_parts(parts)
    for fname in list(parts.keys()):
        if fname not in reachable:
            if fname.startswith(("docProps/", "ppt/presProps", "ppt/viewProps", "ppt/tableStyles")):
                continue
            parts.pop(fname, None)

    valid_partnames = {"/" + n.lstrip("/") for n in parts.keys()}
    for ch in list(ct_root):
        if ch.tag.endswith("Override") and ch.get("PartName") not in valid_partnames:
            ct_root.remove(ch)

    parts["[Content_Types].xml"] = _serialize_ct_root(ct_root)

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for fname, data in parts.items():
            zout.writestr(fname, data)
    atomic_write_bytes(pptx_out, buf.getvalue())
