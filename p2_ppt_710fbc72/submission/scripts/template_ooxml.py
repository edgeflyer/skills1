#!/usr/bin/env python3
"""Shared OOXML, template-contract, dual-backend, verification & contract engine
for the Academic PPT Template & Layout Adaptation skill (Challenge ppt-710fbc72).

Standalone, zero cross-directory dependencies, pure-Python stdlib fallback
(no hard dependency on python-pptx or Pillow).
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
# Constants, Namespaces & Policy
# ---------------------------------------------------------------------------

ERROR_CODES = {
    "ENV_MISSING",
    "INPUT_UNREADABLE",
    "PDF_ENCRYPTED",
    "TEMPLATE_INVALID",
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
    "content",
}

CORE_ROLES = ["problem", "method", "result", "limitation", "conclusion"]
ALLOWED_DERIVATION_OPS = {"ratio", "diff", "pct_change", "sum", "mean"}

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
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"

RELTYPE_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
RELTYPE_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
RELTYPE_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
RELTYPE_THEME = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
RELTYPE_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
RELTYPE_NOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"
RELTYPE_NOTES_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster"
RELTYPE_CHART = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"

ET.register_namespace("a", A_NS)
ET.register_namespace("p", P_NS)
ET.register_namespace("r", R_NS)

EMU_PER_INCH = 914400.0
EMU_PER_PT = 12700.0
MM_PER_INCH = 25.4


def has_python_pptx() -> bool:
    if os.environ.get("PPT_FORCE_STDLIB") == "1":
        return False
    try:
        __import__("pptx")
        return True
    except Exception:
        return False


def default_paths() -> Dict[str, Path]:
    return {
        "input_dir": Path(os.environ.get("PPT_INPUT_DIR", "/input")),
        "work_dir": Path(os.environ.get("PPT_WORK_DIR", "/app/work")),
        "output_dir": Path(os.environ.get("PPT_OUTPUT_DIR", "/app/output")),
        "resources_dir": Path(__file__).resolve().parent.parent / "resources",
    }


def load_policy() -> Dict[str, Any]:
    p = default_paths()["resources_dir"] / "typography_layout_policy.json"
    if p.exists():
        try:
            return json.loads(p.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {}


# ---------------------------------------------------------------------------
# Pure-Stdlib Image Dimension Reader (PNG / JPEG / GIF / BMP — no Pillow)
# ---------------------------------------------------------------------------


def read_image_size(path: Path) -> Tuple[int, int]:
    """Read (width, height) in pixels using pure stdlib header parsing. Returns (0, 0) if invalid."""
    try:
        data = path.read_bytes()
    except Exception:
        return 0, 0
    return read_image_size_bytes(data)


def read_image_size_bytes(data: bytes) -> Tuple[int, int]:
    if not data or len(data) < 16:
        return 0, 0
    # PNG
    if len(data) >= 24 and data[:8] == b"\x89PNG\r\n\x1a\n":
        w, h = struct.unpack(">II", data[16:24])
        if w > 0 and h > 0:
            return int(w), int(h)
    # GIF
    if len(data) >= 10 and data[:6] in (b"GIF87a", b"GIF89a"):
        w, h = struct.unpack("<HH", data[6:10])
        if w > 0 and h > 0:
            return int(w), int(h)
    # BMP
    if len(data) >= 26 and data[:2] == b"BM":
        w, h = struct.unpack("<ii", data[18:26])
        if w > 0 and abs(h) > 0:
            return int(w), int(abs(h))
    # JPEG
    if data[:2] == b"\xff\xd8":
        i = 2
        n = len(data)
        while i + 4 < n:
            if data[i] != 0xFF:
                i += 1
                continue
            while i < n and data[i] == 0xFF:
                i += 1
            if i >= n:
                break
            marker = data[i]
            i += 1
            if marker in (0xD8, 0xD9, 0x01) or (0xD0 <= marker <= 0xD7):
                continue
            if i + 2 > n:
                break
            seg_len = struct.unpack(">H", data[i : i + 2])[0]
            if seg_len < 2:
                break
            if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                if i + 7 <= n:
                    h, w = struct.unpack(">HH", data[i + 3 : i + 7])
                    if w > 0 and h > 0:
                        return int(w), int(h)
                break
            i += seg_len
    return 0, 0


def image_content_type(ext: str) -> str:
    e = ext.lower().lstrip(".")
    return {
        "png": "image/png",
        "jpg": "image/jpeg",
        "jpeg": "image/jpeg",
        "gif": "image/gif",
        "bmp": "image/bmp",
        "tif": "image/tiff",
        "tiff": "image/tiff",
        "webp": "image/webp",
    }.get(e, "image/png")


# ---------------------------------------------------------------------------
# Atomic I/O & CLI Output Helpers
# ---------------------------------------------------------------------------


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
        "error_code": error_code,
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


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def canonical_xml_sha256(data: bytes) -> str:
    """Compute canonical XML SHA-256 ignoring formatting-only indentation whitespace."""
    try:
        root = ET.fromstring(data)
        for el in root.iter():
            if el.text is not None and not el.text.strip():
                el.text = None
            if el.tail is not None and not el.tail.strip():
                el.tail = None
        c14n = ET.canonicalize(xml_data=ET.tostring(root, encoding="unicode"), strip_text=False)
        return hashlib.sha256(c14n.encode("utf-8")).hexdigest()
    except Exception:
        return sha256_bytes(data)


# ---------------------------------------------------------------------------
# Color, WCAG 2.1 Luminance/Contrast & Theme Scheme Palette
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


def rgb_to_hex(rgb: Tuple[int, int, int]) -> str:
    r, g, b = [max(0, min(255, int(round(c)))) for c in rgb]
    return f"#{r:02X}{g:02X}{b:02X}"


def _rgb_to_hls(rgb: Tuple[int, int, int]) -> Tuple[float, float, float]:
    import colorsys

    r, g, b = rgb[0] / 255.0, rgb[1] / 255.0, rgb[2] / 255.0
    return colorsys.rgb_to_hls(r, g, b)


def _hls_to_rgb(h: float, l: float, s: float) -> Tuple[int, int, int]:
    import colorsys

    r, g, b = colorsys.hls_to_rgb(h, max(0.0, min(1.0, l)), max(0.0, min(1.0, s)))
    return int(round(r * 255)), int(round(g * 255)), int(round(b * 255))


def apply_ooxml_color_mods(
    rgb: Tuple[int, int, int],
    lum_mod: Optional[int] = None,
    lum_off: Optional[int] = None,
    tint: Optional[int] = None,
    shade: Optional[int] = None,
) -> Tuple[int, int, int]:
    """Approximate ECMA-376 lumMod/lumOff/tint/shade color transforms for WCAG auditing."""
    r, g, b = rgb
    if tint is not None:
        t = max(0.0, min(1.0, tint / 100000.0))
        r = int(round(r * t + 255.0 * (1.0 - t)))
        g = int(round(g * t + 255.0 * (1.0 - t)))
        b = int(round(b * t + 255.0 * (1.0 - t)))
    if shade is not None:
        sh = max(0.0, min(1.0, shade / 100000.0))
        r = int(round(r * sh))
        g = int(round(g * sh))
        b = int(round(b * sh))
    if lum_mod is not None or lum_off is not None:
        h, l, s = _rgb_to_hls((r, g, b))
        if lum_mod is not None:
            l = l * (lum_mod / 100000.0)
        if lum_off is not None:
            l = l + (lum_off / 100000.0)
        r, g, b = _hls_to_rgb(h, l, s)
    return (max(0, min(255, r)), max(0, min(255, g)), max(0, min(255, b)))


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


def resolve_scheme_cfg_rgb(
    scheme_cfg: Dict[str, Any],
    theme_colors: Dict[str, str],
    clr_map: Optional[Dict[str, str]] = None,
) -> Tuple[int, int, int]:
    cmap = dict(clr_map or {})
    cmap.setdefault("bg1", "lt1")
    cmap.setdefault("tx1", "dk1")
    cmap.setdefault("bg2", "lt2")
    cmap.setdefault("tx2", "dk2")
    key = str(scheme_cfg.get("scheme") or "tx1")
    mapped = cmap.get(key, key)
    raw_hex = theme_colors.get(mapped) or theme_colors.get(key) or "#111827"
    base = hex_to_rgb(raw_hex, (17, 24, 39))
    return apply_ooxml_color_mods(
        base,
        lum_mod=scheme_cfg.get("lumMod"),
        lum_off=scheme_cfg.get("lumOff"),
        tint=scheme_cfg.get("tint"),
        shade=scheme_cfg.get("shade"),
    )


def compute_theme_palette_roles(
    theme: Dict[str, Any],
    clr_map: Optional[Dict[str, str]] = None,
    bg_hex_override: Optional[str] = None,
) -> Dict[str, Any]:
    """Compute WCAG-safe schemeClr roles for light and dark templates (0 hardcoded RGB)."""
    colors = (theme or {}).get("colors") or {}
    cmap = dict(clr_map or {})
    for k, v in (
        ("bg1", "lt1"),
        ("tx1", "dk1"),
        ("bg2", "lt2"),
        ("tx2", "dk2"),
        ("accent1", "accent1"),
        ("accent2", "accent2"),
        ("accent3", "accent3"),
        ("accent4", "accent4"),
        ("accent5", "accent5"),
        ("accent6", "accent6"),
    ):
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
    acc2_rgb = hex_to_rgb(acc2_hex, (4, 120, 87))
    lt1_rgb = hex_to_rgb(lt1_hex, (255, 255, 255))
    dk1_rgb = hex_to_rgb(dk1_hex, (17, 24, 39))
    tx_rgb = hex_to_rgb(tx_hex, (17, 24, 39))

    # Choose header text on top of accent1 for >= 4.5:1 WCAG AA contrast (safe even for <14pt bold headers!)
    c_acc1_lt1 = contrast_ratio(acc1_rgb, lt1_rgb)
    c_acc1_dk1 = contrast_ratio(acc1_rgb, dk1_rgb)
    if max(c_acc1_lt1, c_acc1_dk1) >= 4.5:
        header_fill = {"scheme": "accent1"}
        header_text_scheme = "lt1" if c_acc1_lt1 >= c_acc1_dk1 else "dk1"
        header_contrast = max(c_acc1_lt1, c_acc1_dk1)
    else:
        # Try progressively darker shade or lighter tint via schemeClr modifiers to guarantee >= 4.5:1
        best_cfg = {"scheme": "accent1", "shade": 55000}
        best_txt = "lt1"
        best_cr = 0.0
        for cand_cfg in (
            {"scheme": "accent1", "shade": 65000},
            {"scheme": "accent1", "shade": 50000},
            {"scheme": "accent1", "shade": 35000},
            {"scheme": "accent1", "tint": 30000},
            {"scheme": "dk1"} if not is_dark else {"scheme": "lt1"},
        ):
            cr_rgb = resolve_scheme_cfg_rgb(cand_cfg, colors, cmap)
            cl = contrast_ratio(cr_rgb, lt1_rgb)
            cd = contrast_ratio(cr_rgb, dk1_rgb)
            c_top = max(cl, cd)
            t_top = "lt1" if cl >= cd else "dk1"
            if c_top > best_cr:
                best_cr = c_top
                best_cfg = cand_cfg
                best_txt = t_top
            if c_top >= 4.5:
                break
        header_fill = best_cfg
        header_text_scheme = best_txt
        header_contrast = best_cr

    # Body text scheme against canvas bg (require >= 4.5:1 if possible)
    if contrast_ratio(bg_rgb, tx_rgb) >= 4.5:
        body_text_scheme = "tx1"
        body_rgb = tx_rgb
    else:
        if contrast_ratio(bg_rgb, lt1_rgb) >= contrast_ratio(bg_rgb, dk1_rgb):
            body_text_scheme = "lt1"
            body_rgb = lt1_rgb
        else:
            body_text_scheme = "dk1"
            body_rgb = dk1_rgb

    if is_dark:
        card_fill = {"scheme": "accent1", "lumMod": 15000, "lumOff": 6000}
        card_fill_alt = {"scheme": "accent2", "lumMod": 16000, "lumOff": 6000}
        bg2_rgb = hex_to_rgb(_resolve_hex("bg2", "#1F2937"))
        if relative_luminance(bg2_rgb) < 0.25 and contrast_ratio(bg2_rgb, body_rgb) >= 4.5:
            zebra_fill = {"scheme": "bg2"}
        else:
            zebra_fill = {"scheme": "accent1", "lumMod": 14000, "lumOff": 6000}
        ours_fill = {"scheme": "accent2", "lumMod": 22000, "lumOff": 8000}
        border_cfg = {"scheme": "accent1", "lumMod": 65000, "lumOff": 20000}
    else:
        card_fill = {"scheme": "accent1", "lumMod": 10000, "lumOff": 90000}
        card_fill_alt = {"scheme": "accent2", "lumMod": 12000, "lumOff": 88000}
        zebra_fill = {"scheme": "accent1", "lumMod": 6000, "lumOff": 94000}
        ours_fill = {"scheme": "accent2", "lumMod": 15000, "lumOff": 85000}
        border_cfg = {"scheme": "accent1", "lumMod": 30000, "lumOff": 70000}

    # Verify KPI value and lead-in accent contrast against canvas, card_fill, AND card_fill_alt (>= 4.6:1)
    card_rgb = resolve_scheme_cfg_rgb(card_fill, colors, cmap)
    card_alt_rgb = resolve_scheme_cfg_rgb(card_fill_alt, colors, cmap)
    acc1_min_c = min(
        contrast_ratio(acc1_rgb, bg_rgb),
        contrast_ratio(acc1_rgb, card_rgb),
        contrast_ratio(acc1_rgb, card_alt_rgb),
    )
    kpi_val_scheme = "accent1" if acc1_min_c >= 4.6 else body_text_scheme
    leadin_scheme = "accent1" if acc1_min_c >= 4.6 else body_text_scheme

    return {
        "is_dark_bg": is_dark,
        "bg_hex": bg_hex,
        "tx_hex": tx_hex,
        "accent1_hex": acc1_hex,
        "accent2_hex": acc2_hex,
        "header_fill": header_fill,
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
        "wcag_metrics": {
            "body_on_bg": round(contrast_ratio(body_rgb, bg_rgb), 2),
            "body_on_card": round(contrast_ratio(body_rgb, card_rgb), 2),
            "header_on_accent1": round(header_contrast, 2),
            "accent1_on_bg": round(contrast_ratio(acc1_rgb, bg_rgb), 2),
            "accent2_on_bg": round(contrast_ratio(acc2_rgb, bg_rgb), 2),
        },
    }


def _append_scheme_clr_children(parent_el: Any, scheme_cfg: Dict[str, Any], ns_factory: Any) -> Any:
    sclr = ns_factory("schemeClr", {"val": str(scheme_cfg["scheme"])})
    parent_el.append(sclr)
    for mod in ("lumMod", "lumOff", "tint", "shade"):
        if scheme_cfg.get(mod) is not None:
            sclr.append(ns_factory(mod, {"val": str(int(scheme_cfg[mod]))}))
    return sclr


def apply_scheme_fill_lxml(parent_pr: Any, scheme_cfg: Dict[str, Any]) -> None:
    from lxml import etree

    q = lambda t: f"{{{A_NS}}}{t}"
    for tag in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"):
        old = parent_pr.find(q(tag))
        if old is not None:
            parent_pr.remove(old)
    sf = etree.Element(q("solidFill"))
    _append_scheme_clr_children(sf, scheme_cfg, lambda t, a: etree.Element(q(t), a))
    after = {q("ln"), q("effectLst"), q("effectDag"), q("scene3d"), q("sp3d"), q("extLst")}
    idx = next((i for i, c in enumerate(list(parent_pr)) if c.tag in after), len(parent_pr))
    parent_pr.insert(idx, sf)


def apply_scheme_line_lxml(sp_pr: Any, scheme_cfg: Optional[Dict[str, Any]], width_pt: float = 0.75) -> None:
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


def apply_scheme_font_color_lxml(
    run: Any,
    scheme_name: str,
    lum_mod: Optional[int] = None,
    lum_off: Optional[int] = None,
) -> None:
    from lxml import etree

    q = lambda t: f"{{{A_NS}}}{t}"
    r_pr = run._r.get_or_add_rPr()
    for tag in ("noFill", "solidFill", "gradFill"):
        old = r_pr.find(q(tag))
        if old is not None:
            r_pr.remove(old)
    sf = etree.Element(q("solidFill"))
    cfg: Dict[str, Any] = {"scheme": scheme_name}
    if lum_mod is not None:
        cfg["lumMod"] = lum_mod
    if lum_off is not None:
        cfg["lumOff"] = lum_off
    _append_scheme_clr_children(sf, cfg, lambda t, a: etree.Element(q(t), a))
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
# Font Discovery & Metric Mapping
# ---------------------------------------------------------------------------


def discover_fonts() -> Dict[str, Any]:
    fc = shutil.which("fc-list")
    families: Set[str] = set()
    if fc:
        try:
            proc = subprocess.run([fc, ":", "family"], capture_output=True, text=True, timeout=10, check=False)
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
        "lower_to_exact": lower_map,
        "cjk_font": cjk_font,
    }


def resolve_latin_font(requested: Optional[str], font_info: Dict[str, Any]) -> Tuple[Optional[str], bool, bool]:
    """Return (resolved_font_or_None_if_installed, substituted, metric_compatible)."""
    if not requested:
        return None, False, True
    req_clean = requested.strip()
    if not req_clean or req_clean.startswith("+"):
        return None, False, True
    lower_to_exact = font_info.get("lower_to_exact") or {}
    req_low = req_clean.lower()
    if req_low in lower_to_exact:
        return lower_to_exact[req_low], False, True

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


def parse_span_source_page(span_id: str) -> int:
    m = re.match(r"^(?:[A-Za-z0-9_]+-)?[ps](\d+)-s\d+$", (span_id or "").strip())
    if m:
        return max(1, int(m.group(1)))
    return 1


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
    rec = spans_map.get(span_id)
    if rec is None:
        return {
            "span_id": span_id,
            "source_file": "",
            "source_page": parse_span_source_page(span_id),
            "quote": "",
        }
    sp = int(rec.get("source_page") or 0)
    if sp < 1:
        sp = parse_span_source_page(span_id)
    out: Dict[str, Any] = {
        "span_id": span_id,
        "source_file": str(rec.get("source_file") or ""),
        "source_page": sp,
        "quote": str(rec.get("text", "")),
    }
    if rec.get("section"):
        out["section"] = str(rec["section"])
    if rec.get("is_ocr"):
        out["is_ocr"] = True
    return out


# ---------------------------------------------------------------------------
# Dimensional Number Normalization, Extraction & Derivation Verification
# ---------------------------------------------------------------------------

_NUM_TOKEN_RE = re.compile(
    r"(?<![A-Za-z0-9_.])"
    r"([+\-−–]?(?:(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?|\.\d+)(?:[eE][+\-]?\d+)?)"
    r"(\s*(?:%|pp|pts|个百分点|百分点|×|x|X|倍|ms|us|μs|ns|sec|s|min|hr|h|GB|MB|KB|TB|GHz|MHz|kHz|Hz|mm|cm|km|m|kg|mg|g|mL|L|mW|kW|W|mV|V|mA|A|Pa|px|pt|dB|db|°C|tok/s|tokens/s|M|B|K))?"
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

_UNIT_DIM_FACTOR: Dict[str, Tuple[str, float]] = {
    "ns": ("time", 1e-9),
    "us": ("time", 1e-6),
    "ms": ("time", 1e-3),
    "s": ("time", 1.0),
    "min": ("time", 60.0),
    "h": ("time", 3600.0),
    "bytes": ("memory", 1.0),
    "kb": ("memory", 1024.0),
    "mb": ("memory", 1024.0**2),
    "gb": ("memory", 1024.0**3),
    "tb": ("memory", 1024.0**4),
    "hz": ("freq", 1.0),
    "khz": ("freq", 1e3),
    "mhz": ("freq", 1e6),
    "ghz": ("freq", 1e9),
    # Length -> meters
    "mm": ("length", 1e-3),
    "cm": ("length", 1e-2),
    "m": ("length", 1.0),
    "km": ("length", 1e3),
    # Mass -> grams
    "mg": ("mass", 1e-3),
    "g": ("mass", 1.0),
    "kg": ("mass", 1e3),
    # Volume -> liters
    "ml": ("volume", 1e-3),
    "l": ("volume", 1.0),
    # Power -> watts
    "mw": ("power", 1e-3),
    "w": ("power", 1.0),
    "kw": ("power", 1e3),
    # Electrical
    "mv": ("voltage", 1e-3),
    "v": ("voltage", 1.0),
    "ma": ("current", 1e-3),
    "a": ("current", 1.0),
    "pa": ("pressure", 1.0),
    "tok/s": ("throughput", 1.0),
    "%": ("percent", 1.0),
    "pp": ("percent_diff", 1.0),
    "x": ("multiplier", 1.0),
    "db": ("db", 1.0),
    "c": ("temp_c", 1.0),
    "px": ("px", 1.0),
    "pt": ("pt", 1.0),
    "k": ("count", 1e3),
    "m_mag": ("count", 1e6),
    "b_mag": ("count", 1e9),
}


def canonicalize_unit(raw_unit: str) -> str:
    s = (raw_unit or "").strip()
    if not s:
        return ""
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
    u = canonicalize_unit(unit)
    if not u:
        return "", 1.0
    if u in _UNIT_DIM_FACTOR:
        return _UNIT_DIM_FACTOR[u]
    return f"custom:{u}", 1.0


def convert_unit_value(val: float, from_unit: str, to_unit: str) -> Optional[float]:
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
        r"Master|Layout|Theme|Track|Group|Block|Branch|"
        r"图|表|第|页|节|步|阶段|公式|算法)\s*$",
        re.IGNORECASE,
    ),
    re.compile(r"(?:19\d\d|20[0-3]\d)$"),
    re.compile(r"(?:v|ver\.?)\s*$", re.IGNORECASE),
]


_ASPECT_RATIO_RE = re.compile(r"\b(?:16:9|4:3|3:2|16:10|21:9|1:1)\b")
_HYPHEN_MODIFIER_RE = re.compile(
    r"^-(?:stage|stages|bit|bits|layer|layers|step|steps|way|shot|shots|fold|head|heads|class|classes|dim|gpu|gpus|token|tokens|slide|slides|page|pages|column|columns|col|cols|row|rows|master|masters|line|lines|minute|minutes|second|seconds)\b",
    re.IGNORECASE,
)


def parse_number_value(raw: str) -> Tuple[Optional[float], str, int]:
    s = (raw or "").strip().replace("−", "-").replace("–", "-")
    m = _NUM_TOKEN_RE.search(s)
    if not m:
        return None, "", 0
    num_s = m.group(1).replace(",", "")
    unit = canonicalize_unit(m.group(2) or "")
    try:
        val = float(num_s)
    except ValueError:
        return None, unit, 0
    if not math.isfinite(val):
        return None, unit, 0
    if "e" in num_s.lower():
        # Scientific notation: encode precision from magnitude so 1e-5 != 2e-5
        decimals = max(6, int(abs(math.floor(math.log10(abs(val))))) + 2) if val != 0 else 6
    else:
        decimals = len(num_s.split(".", 1)[1]) if "." in num_s else 0
    return val, unit, decimals


def extract_numbers_from_text(text: str, apply_whitelist: bool = False) -> List[Dict[str, Any]]:
    out: List[Dict[str, Any]] = []
    if not text:
        return out
    aspect_spans = [(am.start(), am.end()) for am in _ASPECT_RATIO_RE.finditer(text)]
    for m in _NUM_TOKEN_RE.finditer(text):
        num_part = m.group(1)
        unit_part = (m.group(2) or "").strip()
        raw = (num_part + (" " + unit_part if unit_part else "")).strip()
        start, end = m.start(), m.end()
        prefix = text[max(0, start - 20) : start]
        suffix = text[end : min(len(text), end + 16)]

        if apply_whitelist:
            if not unit_part and re.fullmatch(r"(?:19\d\d|20[0-3]\d)", num_part):
                continue
            if not unit_part and any(p.search(prefix) for p in _WHITELIST_CONTEXT_PATTERNS):
                continue
            if not unit_part and re.match(r"^\s*(?:页|节|章|步|项|类|个|种|分钟|秒|(?:slides?|pages?|minutes?|seconds?|parts?|sections?|steps?|stages?|layers?)\b)", suffix, re.IGNORECASE):
                continue
            if not unit_part and re.match(r"^\s*[\)\.]\s+", suffix) and len(num_part) <= 2:
                continue
            if not unit_part and _HYPHEN_MODIFIER_RE.match(suffix):
                continue
            # Ignore ONLY true aspect ratios (16:9, 4:3, etc.), NEVER swallow sample sizes like n:128!
            if not unit_part and any(a0 <= start and end <= a1 for a0, a1 in aspect_spans):
                continue

        val, unit, decimals = parse_number_value(raw)
        if val is not None:
            out.append({"raw": raw, "value": val, "unit": unit, "decimals": decimals, "span": (start, end)})
    return out


def extract_header_unit(header_text: str) -> str:
    if not header_text:
        return ""
    m = re.search(r"\(([^)]{1,16})\)", header_text)
    if m:
        u = canonicalize_unit(m.group(1).strip())
        if u in _UNIT_DIM_FACTOR:
            return u
    for tok in re.split(r"[\s/]+", header_text):
        u = canonicalize_unit(tok.strip("()[]"))
        if u in _UNIT_DIM_FACTOR:
            return u
    return ""


def numbers_equivalent(raw_a: str, raw_b: str, header_unit: str = "") -> bool:
    va, ua, da = parse_number_value(raw_a)
    vb, ub, db = parse_number_value(raw_b)
    if va is None or vb is None:
        return False
    if not ub and header_unit:
        ub = canonicalize_unit(header_unit)
    if not ua and header_unit and ub == canonicalize_unit(header_unit):
        ua = ub

    if ua == ub:
        mag = max(abs(va), abs(vb))
        if mag == 0.0:
            return True
        # Scale-aware tolerance so 1e-5 != 2e-5 while 94.2 == 94.20 and 0.02 == .02
        if mag < 1e-2:
            return abs(va - vb) <= 1e-3 * mag
        dec_tol = 0.5 * (10 ** (-min(da, db))) if min(da, db) > 0 else 1e-4
        tol = min(dec_tol, 0.01 * mag) if mag < 0.2 else dec_tol
        if abs(va - vb) <= max(1e-9, tol):
            return True
        if abs(va - vb) / mag <= 1e-4:
            return True
        return False

    # Percentage vs decimal fraction (only when one is % and the other is unitless)
    if ua == "%" and not ub and abs(vb) <= 1.0:
        if abs(va - vb * 100.0) <= 0.05:
            return True
    if ub == "%" and not ua and abs(va) <= 1.0:
        if abs(va * 100.0 - vb) <= 0.05:
            return True

    # Unitless vs magnitude suffix (e.g. 1.2K vs 1200)
    if not ua and ub in ("k", "m_mag", "b_mag"):
        _, f = unit_dimension_and_factor(ub)
        if abs(va - vb * f) <= max(1.0, 1e-3 * abs(vb * f)):
            return True
    if not ub and ua in ("k", "m_mag", "b_mag"):
        _, f = unit_dimension_and_factor(ua)
        if abs(va * f - vb) <= max(1.0, 1e-3 * abs(va * f)):
            return True

    # Same physical dimension conversion (e.g. 20 ms == 0.02 s, 1024 MB == 1 GB)
    conv = convert_unit_value(vb, ub, ua)
    if conv is not None:
        tol = max(1e-6, 0.5 * (10 ** (-max(da, 2))), 1e-4 * abs(conv))
        if abs(va - conv) <= tol:
            return True

    return False


def number_matches_text(target_raw: str, source_text: str, header_unit: str = "") -> bool:
    for cand in extract_numbers_from_text(source_text, apply_whitelist=False):
        if numbers_equivalent(target_raw, cand["raw"], header_unit=header_unit):
            return True
    return False


def lookup_table_cell_ex(
    table_ref: str,
    tables_index: List[Dict[str, Any]],
) -> Tuple[Optional[str], str, Optional[Dict[str, Any]]]:
    """Lookup table cell by 'table_id:row_id:col_id' (or 'table_id[r,c]') returning (cell_text, header_unit, meta)."""
    ref_s = str(table_ref or "").strip()
    m_br = re.fullmatch(r"([A-Za-z0-9_\-]+)\[\s*([^,\]]+)\s*,\s*([^\]]+)\s*\]", ref_s)
    if m_br:
        tid, rid, cid = m_br.group(1).strip(), m_br.group(2).strip(), m_br.group(3).strip()
    else:
        parts = [p.strip() for p in ref_s.split(":")]
        if len(parts) < 3:
            return None, "", None
        tid, rid, cid = parts[0], parts[1], parts[2]
    for tb in tables_index:
        if str(tb.get("table_id") or tb.get("id") or "") != tid:
            continue
        headers = tb.get("headers") or []
        col_ids = tb.get("col_ids") or [f"c{i}" for i in range(len(headers))]
        rows = tb.get("rows") or []
        row_ids = tb.get("row_ids") or [f"r{i}" for i in range(len(rows))]
        # Resolve col index
        c_idx = None
        for idx, cname in enumerate(col_ids):
            if str(cname) == cid:
                c_idx = idx
                break
        if c_idx is None:
            for idx, hname in enumerate(headers):
                if str(hname).strip().lower() == cid.lower():
                    c_idx = idx
                    break
        if c_idx is None and cid.isdigit():
            c_idx = int(cid)
        # Resolve row index
        r_idx = None
        for idx, rname in enumerate(row_ids):
            if str(rname) == rid:
                r_idx = idx
                break
        if r_idx is None:
            for idx, row in enumerate(rows):
                if row and str(row[0]).strip().lower() == rid.lower():
                    r_idx = idx
                    break
        if r_idx is None and rid.isdigit():
            r_idx = int(rid)
        if r_idx is not None and c_idx is not None and 0 <= r_idx < len(rows) and 0 <= c_idx < len(rows[r_idx]):
            cell_text = str(rows[r_idx][c_idx])
            hdr = str(headers[c_idx]) if c_idx < len(headers) else ""
            return cell_text, extract_header_unit(hdr), {"table_id": tid, "row": r_idx, "col": c_idx, "header": hdr}
    return None, "", None


def verify_derivation(
    deriv: Dict[str, Any],
    spans_map: Dict[str, Dict[str, Any]],
    tables_index: List[Dict[str, Any]],
) -> Tuple[bool, str]:
    """Verify dimensional consistency and numeric value of a declared derivation."""
    op = str(deriv.get("op") or "").strip().lower()
    if op not in ALLOWED_DERIVATION_OPS:
        return False, f"unsupported derivation op '{op}'"

    # Preserve numeric 0 (never treat 0 as missing!)
    raw_res_val = deriv.get("result") if deriv.get("result") is not None else deriv.get("value")
    if raw_res_val is None or str(raw_res_val).strip() == "":
        return False, "missing derivation result"
    result_raw = str(raw_res_val).strip()
    r_val, r_unit, r_dec = parse_number_value(result_raw)
    if r_val is None:
        return False, f"unparseable derivation result '{result_raw}'"

    raw_inputs = deriv.get("inputs")
    if not isinstance(raw_inputs, list) or len(raw_inputs) < 2:
        return False, "derivation requires at least 2 inputs"
    if op in ("ratio", "diff", "pct_change") and len(raw_inputs) != 2:
        return False, f"binary op '{op}' requires exactly 2 inputs, got {len(raw_inputs)}"

    vals: List[float] = []
    units: List[str] = []
    for inp in raw_inputs:
        if isinstance(inp, dict):
            raw_iv = inp.get("value")
            if raw_iv is None or str(raw_iv).strip() == "":
                return False, "derivation input missing value"
            iv_raw = str(raw_iv).strip()
            sid = str(inp.get("span_id") or "").strip()
            tref = str(inp.get("table_ref") or "").strip()
            h_unit = ""
            if sid:
                sp = spans_map.get(sid)
                if not sp or not number_matches_text(iv_raw, str(sp.get("text", ""))):
                    return False, f"derivation input '{iv_raw}' not grounded in span '{sid}'"
            elif tref:
                ctext, h_unit, _ = lookup_table_cell_ex(tref, tables_index)
                if ctext is None or not number_matches_text(iv_raw, ctext, header_unit=h_unit):
                    return False, f"derivation input '{iv_raw}' not grounded in table_ref '{tref}'"
            else:
                return False, f"derivation input '{iv_raw}' missing span_id/table_ref"
            v, u, _ = parse_number_value(iv_raw)
            if v is None:
                return False, f"unparseable derivation input '{iv_raw}'"
            if not u and h_unit:
                u = h_unit
            vals.append(v)
            units.append(u)
        else:
            return False, "derivation inputs must be objects with value + span_id/table_ref"

    # Dimensional compatibility check across inputs (reject mixing unit-bearing with unitless!)
    dims = [unit_dimension_and_factor(u) for u in units]
    non_empty_dims = {d for d, _ in dims if d}
    has_empty_dim = any(not d for d, _ in dims)
    if len(non_empty_dims) > 1 or (non_empty_dims and has_empty_dim):
        return False, f"incompatible dimensions in derivation inputs: {units}"

    # Convert all inputs to base unit of shared dimension
    base_vals = [v * f for v, (_, f) in zip(vals, dims)]
    shared_dim = next(iter(non_empty_dims), "")
    first_unit = next((u for u in units if u), "")

    if op == "ratio":
        if abs(base_vals[1]) < 1e-12:
            return False, "division by zero in ratio"
        computed = base_vals[0] / base_vals[1]
        if r_unit and r_unit not in ("x", "%", ""):
            return False, f"ratio result has invalid unit '{r_unit}'"
        target = r_val / 100.0 if r_unit == "%" else r_val
        round_tol = 0.5 * (10 ** (-max(r_dec, 1))) if abs(computed) >= 0.1 else 0.0
        tol = max(1e-6, 0.015 * abs(computed), min(round_tol, 0.05 * abs(computed)))
        if abs(computed - target) <= tol:
            return True, "ok"
        return False, f"ratio mismatch: expected {computed:.4g} (after unit conversion), got {result_raw}"

    if op == "diff":
        computed_base = base_vals[0] - base_vals[1]
        if abs(computed_base) > 1e-9 and abs(r_val) > 1e-9 and (computed_base > 0) != (r_val > 0):
            return False, f"diff sign mismatch: expected {computed_base:+.4g}, got {result_raw}"
        if shared_dim == "percent":
            # Percentage point difference MUST use 'pp' (reject misleading '%'!)
            if r_unit != "pp":
                return False, f"percent diff must use 'pp' (percentage points), got '{r_unit or 'unitless'}'"
            tol = max(0.05, 0.5 * (10 ** (-max(r_dec, 1))))
            if abs(computed_base - r_val) <= tol:
                return True, "ok"
            return False, f"diff mismatch: expected {computed_base:+.4g} pp, got {result_raw}"
        if shared_dim and not r_unit:
            return False, f"diff result missing unit for dimension '{shared_dim}'"
        r_dim, r_fac = unit_dimension_and_factor(r_unit or first_unit)
        if shared_dim and r_dim and shared_dim != r_dim:
            return False, f"diff result dimension '{r_dim}' != input dimension '{shared_dim}'"
        computed_in_r = computed_base / r_fac
        scale = abs(computed_in_r)
        tol = max(1e-9, 0.015 * scale) if scale < 0.05 else max(1e-6, 0.015 * scale, min(0.5 * (10 ** (-max(r_dec, 1))), 0.05 * scale))
        if abs(computed_in_r - r_val) <= tol:
            return True, "ok"
        return False, f"diff mismatch: expected {computed_in_r:+.4g}, got {result_raw}"

    if op == "pct_change":
        if abs(base_vals[1]) < 1e-12:
            return False, "division by zero in pct_change"
        computed = (base_vals[0] - base_vals[1]) / base_vals[1] * 100.0
        if abs(computed) > 1e-9 and abs(r_val) > 1e-9 and (computed > 0) != (r_val > 0):
            return False, f"pct_change sign mismatch: expected {computed:+.3g}%, got {result_raw}"
        if r_unit != "%":
            return False, f"pct_change result must be %, got '{r_unit or 'unitless'}'"
        tol = max(0.1, 0.015 * abs(computed))
        if abs(computed - r_val) <= tol:
            return True, "ok"
        return False, f"pct_change mismatch: expected {computed:+.3g}%, got {result_raw}"

    if op in ("sum", "mean"):
        computed_base = sum(base_vals) if op == "sum" else sum(base_vals) / len(base_vals)
        if shared_dim and not r_unit:
            return False, f"{op} result missing unit for dimension '{shared_dim}'"
        r_dim, r_fac = unit_dimension_and_factor(r_unit or first_unit)
        if shared_dim and r_dim and shared_dim != r_dim:
            return False, f"{op} result dimension '{r_dim}' != input dimension '{shared_dim}'"
        computed_in_r = computed_base / r_fac
        scale = abs(computed_in_r)
        # Scale-aware tolerance: catches 0.001 s + 0.001 s = 0.02 s!
        if scale < 0.05:
            tol = max(1e-9, 0.015 * scale)
        else:
            tol = max(1e-6, 0.015 * scale, min(0.5 * (10 ** (-max(r_dec, 1))), 0.05 * scale))
        if abs(computed_in_r - r_val) <= tol:
            return True, "ok"
        return False, f"{op} mismatch: expected {computed_in_r:.4g}, got {result_raw}"

    return False, f"unhandled op {op}"


# ---------------------------------------------------------------------------
# Speaker Notes Overlap & Speech Duration
# ---------------------------------------------------------------------------


def _zh_ngrams(text: str, n: int = 4) -> Set[str]:
    chars = "".join(re.findall(r"[\u4e00-\u9fff]", text or ""))
    if len(chars) < n:
        return {chars} if chars else set()
    return {chars[i : i + n] for i in range(len(chars) - n + 1)}


def _en_ngrams(text: str, n: int = 3) -> Set[str]:
    words = re.findall(r"[a-z0-9]+", (text or "").lower())
    if len(words) < n:
        return {" ".join(words)} if words else set()
    return {" ".join(words[i : i + n]) for i in range(len(words) - n + 1)}


def compute_notes_overlap(slide_text: str, notes_text: str) -> Dict[str, Any]:
    zh_s, zh_n = _zh_ngrams(slide_text, 4), _zh_ngrams(notes_text, 4)
    en_s, en_n = _en_ngrams(slide_text, 3), _en_ngrams(notes_text, 3)
    zh_ov = len(zh_s & zh_n) / max(1, len(zh_n)) if zh_n else 0.0
    en_ov = len(en_s & en_n) / max(1, len(en_n)) if en_n else 0.0
    max_ov = max(zh_ov, en_ov)
    return {"zh_4gram_overlap": round(zh_ov, 4), "en_3gram_overlap": round(en_ov, 4), "max_overlap": round(max_ov, 4)}


def estimate_speech_seconds(notes_text: str) -> Dict[str, Any]:
    zh_chars = len(re.findall(r"[\u4e00-\u9fff]", notes_text or ""))
    en_words = len(re.findall(r"[A-Za-z0-9]+(?:['\-][A-Za-z0-9]+)*", notes_text or ""))
    # Standard academic speaking pace: ~210 Chinese chars/min, ~135 English words/min
    sec = (zh_chars / 3.5) + (en_words / 2.25)
    return {"zh_chars": zh_chars, "en_words": en_words, "est_seconds": round(sec, 1)}


# ---------------------------------------------------------------------------
# OOXML Relationship & Template Contract Parsing (Multi-Master + Decorations)
# ---------------------------------------------------------------------------


def _rels_path_for(part_path: str) -> str:
    d, b = posixpath.split(part_path)
    return posixpath.join(d, "_rels", b + ".rels") if d else posixpath.join("_rels", b + ".rels")


def _resolve_rel_target(source_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    base = posixpath.dirname(source_part)
    return posixpath.normpath(posixpath.join(base, target))


def _read_rels_map(zf: zipfile.ZipFile, part_path: str) -> Dict[str, Tuple[str, str]]:
    rpath = _rels_path_for(part_path)
    if rpath not in zf.namelist():
        return {}
    out: Dict[str, Tuple[str, str]] = {}
    try:
        root = ET.fromstring(zf.read(rpath))
        for rel in root.findall(f"{{{REL_NS}}}Relationship"):
            rid = rel.attrib.get("Id", "")
            rtype = rel.attrib.get("Type", "")
            tgt = rel.attrib.get("Target", "")
            tmode = rel.attrib.get("TargetMode", "")
            if rid and tgt and tmode.lower() != "external":
                out[rid] = (rtype, _resolve_rel_target(part_path, tgt))
    except Exception:
        pass
    return out


def _extract_def_rpr_sz(el: Any) -> Optional[float]:
    for tag in (f".//{{{A_NS}}}lvl1pPr/{{{A_NS}}}defRPr", f".//{{{A_NS}}}defRPr", f".//{{{A_NS}}}rPr"):
        node = el.find(tag)
        if node is not None and "sz" in node.attrib:
            try:
                return int(node.attrib["sz"]) / 100.0
            except ValueError:
                pass
    return None


def _has_autofit_tag(tx_body: Any) -> Optional[str]:
    if tx_body is None:
        return None
    bp = tx_body.find(f"{{{A_NS}}}bodyPr")
    if bp is None:
        return None
    for tag in ("noAutofit", "normAutofit", "spAutoFit"):
        if bp.find(f"{{{A_NS}}}{tag}") is not None:
            return tag
    return None


def _parse_theme_xml(xml_bytes: bytes) -> Dict[str, Any]:
    colors: Dict[str, str] = {}
    major_latin = ""
    minor_latin = ""
    major_ea = ""
    minor_ea = ""
    name = ""
    try:
        root = ET.fromstring(xml_bytes)
        name = root.attrib.get("name", "")
        cs = root.find(f".//{{{A_NS}}}clrScheme")
        if cs is not None:
            for child in cs:
                local = child.tag.split("}", 1)[-1]
                srgb = child.find(f"{{{A_NS}}}srgbClr")
                sysc = child.find(f"{{{A_NS}}}sysClr")
                if srgb is not None and srgb.attrib.get("val"):
                    colors[local] = "#" + srgb.attrib["val"].upper()
                elif sysc is not None:
                    val = sysc.attrib.get("lastClr") or sysc.attrib.get("val") or ""
                    if len(val) == 6:
                        colors[local] = "#" + val.upper()
        fs = root.find(f".//{{{A_NS}}}fontScheme")
        if fs is not None:
            maj = fs.find(f"{{{A_NS}}}majorFont")
            if maj is not None:
                lt = maj.find(f"{{{A_NS}}}latin")
                ea = maj.find(f"{{{A_NS}}}ea")
                if lt is not None:
                    major_latin = lt.attrib.get("typeface", "")
                if ea is not None:
                    major_ea = ea.attrib.get("typeface", "")
            mn = fs.find(f"{{{A_NS}}}minorFont")
            if mn is not None:
                lt = mn.find(f"{{{A_NS}}}latin")
                ea = mn.find(f"{{{A_NS}}}ea")
                if lt is not None:
                    minor_latin = lt.attrib.get("typeface", "")
                if ea is not None:
                    minor_ea = ea.attrib.get("typeface", "")
    except Exception:
        pass
    return {
        "name": name,
        "colors": colors,
        "major_latin": major_latin,
        "minor_latin": minor_latin,
        "major_ea": major_ea,
        "minor_ea": minor_ea,
    }


def _parse_clr_map(el: Optional[ET.Element]) -> Dict[str, str]:
    if el is None:
        return {}
    keys = ("bg1", "tx1", "bg2", "tx2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink")
    return {k: el.attrib[k] for k in keys if k in el.attrib}


def _resolve_color_el_hex(el: Optional[ET.Element], theme_colors: Dict[str, str], clr_map: Dict[str, str]) -> Optional[str]:
    if el is None:
        return None
    srgb = el.find(f"{{{A_NS}}}srgbClr")
    if srgb is not None and srgb.attrib.get("val"):
        rgb = hex_to_rgb(srgb.attrib["val"])
        lm = srgb.find(f"{{{A_NS}}}lumMod")
        lo = srgb.find(f"{{{A_NS}}}lumOff")
        tn = srgb.find(f"{{{A_NS}}}tint")
        sh = srgb.find(f"{{{A_NS}}}shade")
        rgb = apply_ooxml_color_mods(
            rgb,
            int(lm.attrib["val"]) if lm is not None and "val" in lm.attrib else None,
            int(lo.attrib["val"]) if lo is not None and "val" in lo.attrib else None,
            int(tn.attrib["val"]) if tn is not None and "val" in tn.attrib else None,
            int(sh.attrib["val"]) if sh is not None and "val" in sh.attrib else None,
        )
        return rgb_to_hex(rgb)
    sc = el.find(f"{{{A_NS}}}schemeClr")
    if sc is not None and sc.attrib.get("val"):
        cfg: Dict[str, Any] = {"scheme": sc.attrib["val"]}
        for mod in ("lumMod", "lumOff", "tint", "shade"):
            m_el = sc.find(f"{{{A_NS}}}{mod}")
            if m_el is not None and "val" in m_el.attrib:
                cfg[mod] = int(m_el.attrib["val"])
        return rgb_to_hex(resolve_scheme_cfg_rgb(cfg, theme_colors, clr_map))
    return None


def _resolve_bg_hex_from_csld(
    csld: Optional[ET.Element],
    theme_colors: Dict[str, str],
    clr_map: Dict[str, str],
) -> Optional[str]:
    if csld is None:
        return None
    bg = csld.find(f"{{{P_NS}}}bg")
    if bg is None:
        return None
    bg_pr = bg.find(f"{{{P_NS}}}bgPr")
    if bg_pr is not None:
        sf = bg_pr.find(f"{{{A_NS}}}solidFill")
        if sf is not None:
            hx = _resolve_color_el_hex(sf, theme_colors, clr_map)
            if hx:
                return hx
        gf = bg_pr.find(f"{{{A_NS}}}gradFill")
        if gf is not None:
            gs = gf.find(f".//{{{A_NS}}}gs")
            hx = _resolve_color_el_hex(gs, theme_colors, clr_map)
            if hx:
                return hx
    bg_ref = bg.find(f"{{{P_NS}}}bgRef")
    if bg_ref is not None:
        hx = _resolve_color_el_hex(bg_ref, theme_colors, clr_map)
        if hx:
            return hx
    return None


def _et_xfrm_inches(el: ET.Element) -> Tuple[Optional[float], Optional[float], Optional[float], Optional[float]]:
    xfrm = el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
    if xfrm is None:
        xfrm = el.find(f"{{{P_NS}}}xfrm")
    if xfrm is None:
        xfrm = el.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
    if xfrm is None:
        return None, None, None, None
    off = xfrm.find(f"{{{A_NS}}}off")
    ext = xfrm.find(f"{{{A_NS}}}ext")
    if off is None or ext is None:
        return None, None, None, None
    try:
        x = int(off.attrib.get("x", "0")) / EMU_PER_INCH
        y = int(off.attrib.get("y", "0")) / EMU_PER_INCH
        cx = int(ext.attrib.get("cx", "0")) / EMU_PER_INCH
        cy = int(ext.attrib.get("cy", "0")) / EMU_PER_INCH
        return round(x, 4), round(y, 4), round(cx, 4), round(cy, 4)
    except ValueError:
        return None, None, None, None


def _extract_all_text_et(el: ET.Element) -> str:
    paras = []
    for p in el.findall(f".//{{{A_NS}}}p"):
        runs = [t.text for t in p.findall(f".//{{{A_NS}}}t") if t.text]
        line = "".join(runs).strip()
        if line:
            paras.append(line)
    return "\n".join(paras).strip()


def _box_intersection_area(a: Dict[str, float], b: Dict[str, float]) -> float:
    x1 = max(a["left"], b["left"])
    y1 = max(a["top"], b["top"])
    x2 = min(a["left"] + a["width"], b["left"] + b["width"])
    y2 = min(a["top"] + a["height"], b["top"] + b["height"])
    if x2 <= x1 or y2 <= y1:
        return 0.0
    return (x2 - x1) * (y2 - y1)


def _classify_decoration_zone(box: Dict[str, float], slide_w: float, slide_h: float) -> str:
    l, t, w, h = box["left"], box["top"], box["width"], box["height"]
    cx = l + w / 2.0
    cy = t + h / 2.0
    if t + h <= slide_h * 0.22 and w >= slide_w * 0.45:
        return "top_bar"
    if t >= slide_h * 0.78 and w >= slide_w * 0.45:
        return "bottom_bar"
    if l + w <= slide_w * 0.18 and h >= slide_h * 0.45:
        return "left_bar"
    if l >= slide_w * 0.82 and h >= slide_h * 0.45:
        return "right_bar"
    if cy < slide_h * 0.35:
        return "top_left" if cx < slide_w * 0.5 else "top_right"
    if cy > slide_h * 0.65:
        return "bottom_left" if cx < slide_w * 0.5 else "bottom_right"
    return "mid_decoration"


def _extract_decorations_from_sptree(
    sp_tree: Optional[ET.Element],
    slide_w: float,
    slide_h: float,
    source_layer: str,
) -> List[Dict[str, Any]]:
    """Detect fixed logos, header bars, footer strips, and decorative shapes on master/layout."""
    if sp_tree is None:
        return []
    out: List[Dict[str, Any]] = []
    for child in list(sp_tree):
        tag = child.tag.split("}", 1)[-1]
        if tag not in ("sp", "pic", "grpSp"):
            continue
        # Skip placeholders
        ph = child.find(f".//{{{P_NS}}}ph")
        if ph is not None:
            continue
        x, y, w, h = _et_xfrm_inches(child)
        if x is None or w is None or h is None or w <= 0.01 or h <= 0.01:
            continue
        # Ignore full-canvas background rectangles
        if w >= slide_w * 0.88 and h >= slide_h * 0.88:
            continue
        c_nv = child.find(f".//{{{P_NS}}}cNvPr")
        name = c_nv.attrib.get("name", tag) if c_nv is not None else tag
        text = _extract_all_text_et(child)
        box = {"left": round(x, 3), "top": round(y, 3), "width": round(w, 3), "height": round(h, 3)}
        zone = _classify_decoration_zone(box, slide_w, slide_h)
        out.append(
            {
                "source_layer": source_layer,
                "kind": "image" if tag == "pic" else ("group" if tag == "grpSp" else "shape"),
                "name": name,
                "zone": zone,
                "text": text[:120],
                "box_in": box,
            }
        )
    return out


def _compute_safe_boxes(
    slide_w: float,
    slide_h: float,
    placeholders: List[Dict[str, Any]],
    decorations: List[Dict[str, Any]],
) -> Tuple[Dict[str, float], Dict[str, float]]:
    """Compute decoration-free safe_title_box_in and safe_content_box_in for a layout."""
    is_4_3 = (slide_w / max(0.1, slide_h)) < 1.55
    ml = 0.48 if is_4_3 else 0.55
    mr = 0.48 if is_4_3 else 0.55
    mt = 0.42 if is_4_3 else 0.45
    mb = 0.50 if is_4_3 else 0.52
    clr = 0.10

    # Baseline title box from title placeholder if available
    title_ph = next((p for p in placeholders if p["type"] in ("title", "ctrTitle")), None)
    if title_ph and title_ph.get("box_in"):
        tb = dict(title_ph["box_in"])
    else:
        tb = {"left": ml, "top": mt, "width": round(slide_w - ml - mr, 3), "height": 0.90}

    # Content box bounds
    c_left = ml
    c_right = slide_w - mr
    c_top = max(mt, tb["top"] + tb["height"] + 0.14) if title_ph else mt + 1.05
    c_bottom = slide_h - mb

    # Reserve space for footer/slide-number/date placeholders at bottom (NEVER let safe_content pierce footer!)
    for ph in placeholders:
        if ph["type"] in ("ftr", "sldNum", "dt") and ph.get("box_in"):
            b = ph["box_in"]
            if b["top"] >= slide_h * 0.72:
                c_bottom = min(c_bottom, b["top"] - clr)

    # Avoid all master/layout decorations
    t_left = tb["left"]
    t_right = tb["left"] + tb["width"]
    t_top = tb["top"]
    t_bottom = tb["top"] + tb["height"]

    for deco in decorations:
        b = deco["box_in"]
        z = deco["zone"]
        if z == "top_bar":
            t_top = max(t_top, b["top"] + b["height"] + clr)
            c_top = max(c_top, b["top"] + b["height"] + clr)
        elif z == "bottom_bar":
            c_bottom = min(c_bottom, b["top"] - clr)
        elif z == "left_bar":
            t_left = max(t_left, b["left"] + b["width"] + clr)
            c_left = max(c_left, b["left"] + b["width"] + clr)
        elif z == "right_bar":
            t_right = min(t_right, b["left"] - clr)
            c_right = min(c_right, b["left"] - clr)
        elif z == "top_right":
            if b["top"] < t_bottom and (b["top"] + b["height"]) > t_top:
                t_right = min(t_right, b["left"] - clr - 0.05)
            if (b["top"] + b["height"]) > c_top and (b["top"] + b["height"]) <= slide_h * 0.30:
                c_top = max(c_top, b["top"] + b["height"] + clr)
        elif z == "top_left":
            if b["top"] < t_bottom and (b["top"] + b["height"]) > t_top:
                t_left = max(t_left, b["left"] + b["width"] + clr + 0.05)
            if (b["top"] + b["height"]) > c_top and (b["top"] + b["height"]) <= slide_h * 0.30:
                c_top = max(c_top, b["top"] + b["height"] + clr)
        elif z in ("bottom_right", "bottom_left"):
            if b["top"] >= slide_h * 0.72:
                c_bottom = min(c_bottom, b["top"] - clr)

    # Ensure title box stays well-formed without exceeding right clearance
    t_w = max(2.5, t_right - t_left)
    t_h = max(0.60, tb["height"])
    top_clear_y = mt
    for deco in decorations:
        b = deco["box_in"]
        z = deco["zone"]
        if z == "top_bar" or (z in ("top_left", "top_right") and (b["top"] + b["height"]) <= slide_h * 0.30):
            top_clear_y = max(top_clear_y, b["top"] + b["height"] + clr)

    # If title placeholder sits in the lower half (e.g. Picture with Caption layout), place content ABOVE title!
    if title_ph and t_top > slide_h * 0.50 and (t_top - 0.12 - top_clear_y) >= 1.5:
        c_top = top_clear_y
        c_bottom = min(c_bottom, t_top - 0.12)
    else:
        if c_top < t_top + t_h + 0.12:
            c_top = t_top + t_h + 0.12
        # Never let safe_content pierce c_bottom (footer / bottom_bar)!
        if c_bottom - c_top < 0.8:
            c_top = max(top_clear_y, c_bottom - 0.8)

    safe_c_w = max(2.5, c_right - c_left)
    safe_c_h = max(0.4, round(c_bottom - c_top, 3))
    if c_top + safe_c_h > c_bottom:
        safe_c_h = max(0.2, c_bottom - c_top)

    safe_title = {
        "left": round(t_left, 3),
        "top": round(t_top, 3),
        "width": round(t_w, 3),
        "height": round(t_h, 3),
    }
    safe_content = {
        "left": round(c_left, 3),
        "top": round(c_top, 3),
        "width": round(safe_c_w, 3),
        "height": round(safe_c_h, 3),
    }
    return safe_title, safe_content


def parse_template_contract_stdlib(template_path: Path) -> Dict[str, Any]:
    """Parse full target template contract: multi-master, themes, SHA-256 fingerprints,
    clrMap/clrMapOvr, dark/light canvas, decorations, safe boxes, placeholders, WCAG & fonts."""
    font_info = discover_fonts()
    with zipfile.ZipFile(template_path, "r") as zf:
        names = set(zf.namelist())
        pres_path = "ppt/presentation.xml"
        pres_root = ET.fromstring(zf.read(pres_path))
        pres_rels = _read_rels_map(zf, pres_path)

        # Slide dimensions
        sld_sz = pres_root.find(f"{{{P_NS}}}sldSz")
        cx = int(sld_sz.attrib.get("cx", str(int(13.333 * EMU_PER_INCH)))) if sld_sz is not None else int(13.333 * EMU_PER_INCH)
        cy = int(sld_sz.attrib.get("cy", str(int(7.5 * EMU_PER_INCH)))) if sld_sz is not None else int(7.5 * EMU_PER_INCH)
        slide_w = round(cx / EMU_PER_INCH, 3)
        slide_h = round(cy / EMU_PER_INCH, 3)
        aspect = round(slide_w / max(0.1, slide_h), 3)
        canvas_class = "4:3" if aspect < 1.55 else "16:9"

        # Existing sample slides count
        sld_id_lst = pres_root.find(f"{{{P_NS}}}sldIdLst")
        sample_slide_count = len(list(sld_id_lst)) if sld_id_lst is not None else 0

        # Master order from sldMasterIdLst
        master_parts: List[str] = []
        m_lst = pres_root.find(f"{{{P_NS}}}sldMasterIdLst")
        if m_lst is not None:
            for mid in m_lst.findall(f"{{{P_NS}}}sldMasterId"):
                rid = mid.attrib.get(f"{{{R_NS}}}id", "")
                if rid in pres_rels:
                    master_parts.append(pres_rels[rid][1])
        if not master_parts:
            master_parts = sorted(p for p in names if re.match(r"ppt/slideMasters/slideMaster\d+\.xml$", p))

        masters_out: List[Dict[str, Any]] = []
        layouts_out: List[Dict[str, Any]] = []
        fingerprints: Dict[str, Dict[str, Any]] = {"masters": {}, "themes": {}, "layouts": {}}
        template_footer_texts: List[str] = []

        for m_idx, m_path in enumerate(master_parts):
            if m_path not in names:
                continue
            m_bytes = zf.read(m_path)
            fingerprints["masters"][m_path] = {
                "raw_sha256": sha256_bytes(m_bytes),
                "canonical_sha256": canonical_xml_sha256(m_bytes),
            }
            m_root = ET.fromstring(m_bytes)
            m_rels = _read_rels_map(zf, m_path)

            # Theme for this master
            theme_path = ""
            theme_info: Dict[str, Any] = {"name": "", "colors": {}, "major_latin": "", "minor_latin": "", "major_ea": "", "minor_ea": ""}
            for _, (rtype, tgt) in m_rels.items():
                if rtype == RELTYPE_THEME and tgt in names:
                    theme_path = tgt
                    t_bytes = zf.read(tgt)
                    fingerprints["themes"][tgt] = {
                        "raw_sha256": sha256_bytes(t_bytes),
                        "canonical_sha256": canonical_xml_sha256(t_bytes),
                        "master_path": m_path,
                    }
                    theme_info = _parse_theme_xml(t_bytes)
                    break

            clr_map = _parse_clr_map(m_root.find(f"{{{P_NS}}}clrMap"))
            m_csld = m_root.find(f"{{{P_NS}}}cSld")
            m_bg_hex = _resolve_bg_hex_from_csld(m_csld, theme_info["colors"], clr_map)
            m_palette = compute_theme_palette_roles(theme_info, clr_map, bg_hex_override=m_bg_hex)

            # Master placeholder defaults (by type and idx)
            m_ph_by_type: Dict[str, Dict[str, Any]] = {}
            m_ph_by_idx: Dict[int, Dict[str, Any]] = {}
            m_sp_tree = m_csld.find(f"{{{P_NS}}}spTree") if m_csld is not None else None
            m_decorations = _extract_decorations_from_sptree(m_sp_tree, slide_w, slide_h, f"master:{m_idx}")

            for deco in m_decorations:
                if deco["zone"] == "bottom_bar" and deco["text"]:
                    template_footer_texts.append(deco["text"])

            if m_sp_tree is not None:
                for sp in m_sp_tree.findall(f"{{{P_NS}}}sp"):
                    ph = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
                    if ph is None:
                        continue
                    ptype = ph.attrib.get("type", "obj")
                    pidx = int(ph.attrib.get("idx", "0")) if str(ph.attrib.get("idx", "")).isdigit() else 0
                    x, y, w, h = _et_xfrm_inches(sp)
                    box = {"left": x, "top": y, "width": w, "height": h} if x is not None and w is not None and w > 0 and h > 0 else None
                    def_text = _extract_all_text_et(sp)
                    if ptype == "ftr" and def_text and "footer" not in def_text.lower():
                        template_footer_texts.append(def_text)
                    rec = {
                        "type": ptype,
                        "idx": pidx,
                        "box_in": box,
                        "default_font_pt": _extract_def_rpr_sz(sp),
                        "default_text": def_text,
                        "autofit": _has_autofit_tag(sp.find(f"{{{P_NS}}}txBody")),
                    }
                    m_ph_by_type.setdefault(ptype, rec)
                    m_ph_by_idx.setdefault(pidx, rec)

            # Layout list in master order
            l_parts: List[str] = []
            l_id_lst = m_root.find(f"{{{P_NS}}}sldLayoutIdLst")
            if l_id_lst is not None:
                for lid in l_id_lst.findall(f"{{{P_NS}}}sldLayoutId"):
                    rid = lid.attrib.get(f"{{{R_NS}}}id", "")
                    if rid in m_rels:
                        l_parts.append(m_rels[rid][1])
            if not l_parts:
                l_parts = sorted(tgt for _, (rt, tgt) in m_rels.items() if rt == RELTYPE_LAYOUT)

            # Per-master font resolution so multi-master templates preserve each master's own typography!
            m_maj_lat = theme_info.get("major_latin") or "Calibri"
            m_min_lat = theme_info.get("minor_latin") or m_maj_lat
            m_maj_res, m_maj_sub, m_maj_met = resolve_latin_font(m_maj_lat, font_info)
            m_min_res, m_min_sub, m_min_met = resolve_latin_font(m_min_lat, font_info)
            m_font_res = {
                "theme_major_latin": m_maj_lat,
                "resolved_major_latin": m_maj_res or m_maj_lat,
                "major_substituted": m_maj_sub,
                "major_metric_compatible": m_maj_met,
                "theme_minor_latin": m_min_lat,
                "resolved_minor_latin": m_min_res or m_min_lat,
                "minor_substituted": m_min_sub,
                "minor_metric_compatible": m_min_met,
                "cjk_font": font_info.get("cjk_font") or "Noto Sans CJK SC",
                "fc_list_available": font_info.get("fc_list_available", False),
            }

            masters_out.append(
                {
                    "master_index": m_idx,
                    "master_path": m_path,
                    "theme_path": theme_path,
                    "theme": theme_info,
                    "font_resolution": m_font_res,
                    "clr_map": clr_map,
                    "effective_bg_hex": m_palette["bg_hex"],
                    "is_dark_bg": m_palette["is_dark_bg"],
                    "palette_roles": m_palette,
                    "decorations": m_decorations,
                    "layout_count": len(l_parts),
                }
            )

            for l_local_idx, l_path in enumerate(l_parts):
                if l_path not in names:
                    continue
                l_bytes = zf.read(l_path)
                l_own_rels = _read_rels_map(zf, l_path)
                l_own_master = next((tgt for _, (rt, tgt) in l_own_rels.items() if rt == RELTYPE_MASTER), m_path)
                fingerprints["layouts"][l_path] = {
                    "raw_sha256": sha256_bytes(l_bytes),
                    "canonical_sha256": canonical_xml_sha256(l_bytes),
                    "master_path": l_own_master,
                }
                l_root = ET.fromstring(l_bytes)
                l_csld = l_root.find(f"{{{P_NS}}}cSld")
                l_name = (l_csld.attrib.get("name", "") if l_csld is not None else "") or posixpath.basename(l_path)
                l_type_attr = l_root.attrib.get("type", "")

                # Color map override on layout
                eff_clr_map = dict(clr_map)
                ovr = l_root.find(f"{{{P_NS}}}clrMapOvr/{{{A_NS}}}overrideClrMapping")
                if ovr is not None:
                    eff_clr_map.update(_parse_clr_map(ovr))

                l_bg_hex = _resolve_bg_hex_from_csld(l_csld, theme_info["colors"], eff_clr_map) or m_bg_hex
                l_palette = compute_theme_palette_roles(theme_info, eff_clr_map, bg_hex_override=l_bg_hex)
                l_sp_tree = l_csld.find(f"{{{P_NS}}}spTree") if l_csld is not None else None
                show_master_sp = l_root.attrib.get("showMasterSp", "1") != "0"
                l_own_decorations = _extract_decorations_from_sptree(l_sp_tree, slide_w, slide_h, f"layout:{l_name}")
                l_decorations = (m_decorations if show_master_sp else []) + l_own_decorations

                for deco in l_decorations:
                    if deco["zone"] == "bottom_bar" and deco["text"] and deco["text"] not in template_footer_texts:
                        template_footer_texts.append(deco["text"])

                placeholders: List[Dict[str, Any]] = []
                if l_sp_tree is not None:
                    for sp in l_sp_tree.findall(f"{{{P_NS}}}sp"):
                        ph = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
                        if ph is None:
                            continue
                        ptype = ph.attrib.get("type", "obj")
                        # ECMA-376: omitted idx defaults to 0
                        raw_idx = ph.attrib.get("idx")
                        pidx = int(raw_idx) if (raw_idx is not None and str(raw_idx).isdigit()) else 0
                        c_nv = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr")
                        pname = c_nv.attrib.get("name", ptype) if c_nv is not None else ptype
                        x, y, w, h = _et_xfrm_inches(sp)
                        box = {"left": x, "top": y, "width": w, "height": h} if (x is not None and w is not None and w > 0.01 and h > 0.01) else None
                        # Inherit geometry from master by idx first, then type (ECMA-376)
                        inherited_m = m_ph_by_idx.get(pidx) or m_ph_by_type.get(ptype)
                        if box is None and inherited_m and inherited_m.get("box_in"):
                            box = dict(inherited_m["box_in"])
                        def_pt = _extract_def_rpr_sz(sp) or (inherited_m.get("default_font_pt") if inherited_m else None)
                        def_text = _extract_all_text_et(sp)
                        if ptype == "ftr" and def_text and "footer" not in def_text.lower() and def_text not in template_footer_texts:
                            template_footer_texts.append(def_text)
                        placeholders.append(
                            {
                                "idx": pidx,
                                "type": ptype,
                                "name": pname,
                                "box_in": box,
                                "default_font_pt": def_pt,
                                "default_text": def_text,
                                "autofit": _has_autofit_tag(sp.find(f"{{{P_NS}}}txBody")) or (inherited_m.get("autofit") if inherited_m else None),
                            }
                        )

                safe_title, safe_content = _compute_safe_boxes(slide_w, slide_h, placeholders, l_decorations)
                # Classify layout role suitability
                ph_types = {p["type"] for p in placeholders}
                body_phs = [p for p in placeholders if p["type"] in ("body", "obj", "pic", "tbl", "chart")]
                if l_type_attr == "title" or "ctrTitle" in ph_types or "title slide" in l_name.lower() or "cover" in l_name.lower():
                    kind = "title_cover"
                elif l_type_attr in ("secHead",) or "section" in l_name.lower():
                    kind = "section"
                elif len(body_phs) >= 2 and ("title" in ph_types):
                    kind = "two_content"
                elif ("title" in ph_types) and len(body_phs) >= 1:
                    kind = "title_and_content"
                elif "title" in ph_types:
                    kind = "title_only"
                else:
                    kind = "blank"

                layouts_out.append(
                    {
                        "global_index": len(layouts_out),
                        "master_index": m_idx,
                        "layout_index_in_master": l_local_idx,
                        "layout_path": l_path,
                        "name": l_name,
                        "ooxml_type": l_type_attr,
                        "kind": kind,
                        "show_master_sp": show_master_sp,
                        "font_resolution": m_font_res,
                        "effective_bg_hex": l_palette["bg_hex"],
                        "is_dark_bg": l_palette["is_dark_bg"],
                        "clr_map": eff_clr_map,
                        "palette_roles": l_palette,
                        "placeholders": placeholders,
                        "decorations": l_decorations,
                        "safe_title_box_in": safe_title,
                        "safe_content_box_in": safe_content,
                    }
                )

    # Font resolution summary based on primary master theme
    primary_theme = masters_out[0]["theme"] if masters_out else {}
    maj_lat = primary_theme.get("major_latin") or "Calibri"
    min_lat = primary_theme.get("minor_latin") or maj_lat
    maj_res, maj_sub, maj_metric = resolve_latin_font(maj_lat, font_info)
    min_res, min_sub, min_metric = resolve_latin_font(min_lat, font_info)

    # Pick default recommended layout indices by semantic kind
    def _pick_layout(preferred_kinds: Sequence[str]) -> Optional[int]:
        for k in preferred_kinds:
            for lay in layouts_out:
                if lay["kind"] == k:
                    return lay["global_index"]
        return layouts_out[0]["global_index"] if layouts_out else None

    recommended_layouts = {
        "title": _pick_layout(["title_cover", "title_only", "title_and_content"]),
        "content": _pick_layout(["title_and_content", "title_only", "two_content", "blank"]),
        "two_content": _pick_layout(["two_content", "title_and_content", "title_only"]),
        "section": _pick_layout(["section", "title_cover", "title_only", "title_and_content"]),
        "blank": _pick_layout(["title_only", "blank", "title_and_content"]),
    }

    tpl_name = template_path.name if isinstance(template_path, Path) else str(getattr(template_path, "name", "in_memory.pptx"))
    tpl_str = str(template_path) if isinstance(template_path, (str, Path)) else tpl_name
    tpl_is_potx = tpl_name.lower().endswith(".potx")

    return {
        "schema_version": "1.0",
        "template_file": tpl_name,
        "template_path": tpl_str,
        "is_potx": tpl_is_potx,
        "slide_size_in": {"width": slide_w, "height": slide_h, "aspect_ratio": aspect, "canvas_class": canvas_class},
        "sample_slide_count": sample_slide_count,
        "master_count": len(masters_out),
        "layout_count": len(layouts_out),
        "fingerprints": fingerprints,
        "template_footer_texts": list(dict.fromkeys(template_footer_texts)),
        "font_resolution": {
            "theme_major_latin": maj_lat,
            "resolved_major_latin": maj_res or maj_lat,
            "major_substituted": maj_sub,
            "major_metric_compatible": maj_metric,
            "theme_minor_latin": min_lat,
            "resolved_minor_latin": min_res or min_lat,
            "minor_substituted": min_sub,
            "minor_metric_compatible": min_metric,
            "cjk_font": font_info.get("cjk_font") or "Noto Sans CJK SC",
            "fc_list_available": font_info.get("fc_list_available", False),
        },
        "recommended_layouts": recommended_layouts,
        "masters": masters_out,
        "layouts": layouts_out,
    }


# ---------------------------------------------------------------------------
# Mode A Lossless Source Deck Extractor (Pure Stdlib)
# ---------------------------------------------------------------------------


MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
DGM_NS = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"

_RAW_FILENAME_CAPTION_RE = re.compile(
    r"^(?:(?:picture|image|img|photo|graphic|object|shape|content\s+placeholder)\s*\d*|"
    r"[A-Za-z0-9_\-\.]+\.(?:png|jpe?g|gif|bmp|svg|tiff?|webp))$",
    re.IGNORECASE,
)


def is_raw_filename_caption(text: str) -> bool:
    s = (text or "").strip()
    if not s:
        return True
    return bool(_RAW_FILENAME_CAPTION_RE.match(s))


def _iter_slide_elements_recursive(container: ET.Element) -> List[Tuple[str, ET.Element]]:
    """Recursively yield (local_tag, element) unfolding p:grpSp and mc:AlternateContent."""
    out: List[Tuple[str, ET.Element]] = []
    for child in list(container):
        local = child.tag.split("}", 1)[-1]
        if local == "grpSp":
            out.extend(_iter_slide_elements_recursive(child))
        elif local == "AlternateContent":
            chosen = child.find(f"{{{MC_NS}}}Choice")
            if chosen is None:
                chosen = child.find(f"{{{MC_NS}}}Fallback")
            if chosen is not None:
                out.extend(_iter_slide_elements_recursive(chosen))
        elif local in ("sp", "pic", "graphicFrame", "cxnSp"):
            out.append((local, child))
    return out


def _extract_cell_text_clean(tc: ET.Element) -> str:
    """Concatenate runs cleanly within each paragraph without inserting spurious spaces inside words."""
    paras: List[str] = []
    for p_el in tc.findall(f".//{{{A_NS}}}p"):
        line = "".join(t.text for t in p_el.findall(f".//{{{A_NS}}}t") if t.text)
        if line.strip():
            paras.append(line.strip())
    return "\n".join(paras)


def _extract_chart_summary(zf: zipfile.ZipFile, chart_path: str) -> Dict[str, Any]:
    out: Dict[str, Any] = {
        "chart_path": chart_path,
        "title": "",
        "chart_types": [],
        "degraded": False,
        "degraded_reason": "",
        "series": [],
        "categories": [],
    }
    if chart_path not in zf.namelist():
        return out
    try:
        root = ET.fromstring(zf.read(chart_path))
        t_el = root.find(f".//{{{C_NS}}}title")
        if t_el is not None:
            out["title"] = "".join(t.text for t in t_el.findall(f".//{{{A_NS}}}t") if t.text).strip()
        plot = root.find(f".//{{{C_NS}}}plotArea")
        ctypes: List[str] = []
        if plot is not None:
            for ch in list(plot):
                loc = ch.tag.split("}", 1)[-1]
                if loc.endswith("Chart"):
                    ctypes.append(loc)
        out["chart_types"] = ctypes
        if len(ctypes) > 1 or any(ct in ("scatterChart", "bubbleChart", "surfaceChart", "surface3DChart", "radarChart", "stockChart") for ct in ctypes):
            out["degraded"] = True
            out["degraded_reason"] = f"complex_chart_types:{','.join(ctypes)}"
        for ser in root.findall(f".//{{{C_NS}}}ser"):
            s_name = "".join(t.text for t in ser.findall(f".//{{{C_NS}}}tx//{{{C_NS}}}v") if t.text).strip()
            vals = [v.text.strip() for v in ser.findall(f".//{{{C_NS}}}val//{{{C_NS}}}v") if v.text and v.text.strip()]
            if not vals:
                vals = [v.text.strip() for v in ser.findall(f".//{{{C_NS}}}yVal//{{{C_NS}}}v") if v.text and v.text.strip()]
            cats = [v.text.strip() for v in ser.findall(f".//{{{C_NS}}}cat//{{{C_NS}}}v") if v.text and v.text.strip()]
            if not cats:
                cats = [v.text.strip() for v in ser.findall(f".//{{{C_NS}}}xVal//{{{C_NS}}}v") if v.text and v.text.strip()]
            if cats and not out["categories"]:
                out["categories"] = cats
            out["series"].append({"name": s_name, "values": vals})
    except Exception:
        pass
    return out


def extract_source_deck_full(
    deck_path: Path,
    img_out_dir: Path,
    source_rel_name: Optional[str] = None,
) -> Dict[str, Any]:
    """Losslessly extract ALL slides 1..N from a source .pptx deck including grouped shapes,
    mc:AlternateContent, merged table topology, blank table rows, image srcRect + sha256,
    charts, degraded complex objects, speaker notes, and footers."""
    img_out_dir.mkdir(parents=True, exist_ok=True)
    rel_label = source_rel_name or (deck_path.name if isinstance(deck_path, Path) else str(getattr(deck_path, "name", "source.pptx")))
    slides_out: List[Dict[str, Any]] = []
    all_images: List[Dict[str, Any]] = []
    all_tables: List[Dict[str, Any]] = []
    all_degraded: List[Dict[str, Any]] = []

    with zipfile.ZipFile(deck_path, "r") as zf:
        names = set(zf.namelist())
        pres_path = "ppt/presentation.xml"
        pres_root = ET.fromstring(zf.read(pres_path))
        pres_rels = _read_rels_map(zf, pres_path)

        sld_sz = pres_root.find(f"{{{P_NS}}}sldSz")
        cx = int(sld_sz.attrib.get("cx", str(int(10 * EMU_PER_INCH)))) if sld_sz is not None else int(10 * EMU_PER_INCH)
        cy = int(sld_sz.attrib.get("cy", str(int(7.5 * EMU_PER_INCH)))) if sld_sz is not None else int(7.5 * EMU_PER_INCH)
        src_w = round(cx / EMU_PER_INCH, 3)
        src_h = round(cy / EMU_PER_INCH, 3)

        sld_parts: List[Tuple[str, str]] = []
        sld_id_lst = pres_root.find(f"{{{P_NS}}}sldIdLst")
        if sld_id_lst is not None:
            for sid in sld_id_lst.findall(f"{{{P_NS}}}sldId"):
                rid = sid.attrib.get(f"{{{R_NS}}}id", "")
                if rid in pres_rels:
                    sld_parts.append((sid.attrib.get("id", ""), pres_rels[rid][1]))

        for s_num, (sld_id, s_path) in enumerate(sld_parts, start=1):
            if s_path not in names:
                continue
            s_root = ET.fromstring(zf.read(s_path))
            s_rels = _read_rels_map(zf, s_path)

            layout_name = ""
            for _, (rt, tgt) in s_rels.items():
                if rt == RELTYPE_LAYOUT and tgt in names:
                    try:
                        lr = ET.fromstring(zf.read(tgt))
                        cs = lr.find(f"{{{P_NS}}}cSld")
                        layout_name = cs.attrib.get("name", "") if cs is not None else ""
                    except Exception:
                        pass
                    break

            title = ""
            subtitle = ""
            footer_text = ""
            text_blocks: List[Tuple[float, float, List[str]]] = []
            slide_tables: List[Dict[str, Any]] = []
            slide_images: List[Dict[str, Any]] = []
            slide_charts: List[Dict[str, Any]] = []
            slide_degraded: List[Dict[str, Any]] = []

            sp_tree = s_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
            if sp_tree is not None:
                elems = _iter_slide_elements_recursive(sp_tree)
                pic_seq = 0
                for tag_kind, el in elems:
                    if tag_kind == "sp":
                        # Detect OMML equations inside shape
                        if el.find(f".//{{{M_NS}}}oMath") is not None or el.find(f".//{{{M_NS}}}oMathPara") is not None:
                            eq_txt = "".join(t.text for t in el.findall(f".//{{{M_NS}}}t") if t.text).strip()
                            d_rec = {"slide_index": s_num, "kind": "omml_equation", "degraded": True, "summary": eq_txt[:120]}
                            slide_degraded.append(d_rec)
                            all_degraded.append(d_rec)
                        ph = el.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
                        ptype = ph.attrib.get("type", "") if ph is not None else ""
                        paras = []
                        for p_el in el.findall(f".//{{{A_NS}}}p"):
                            if p_el.find(f".//{{{A_NS}}}fld[@type='slidenum']") is not None:
                                continue
                            line = "".join(t.text for t in p_el.findall(f".//{{{A_NS}}}t") if t.text).strip()
                            if not line:
                                line = "".join(t.text for t in p_el.findall(f".//{{{M_NS}}}t") if t.text).strip()
                            if line:
                                paras.append(line)
                        if not paras:
                            continue
                        if ptype in ("title", "ctrTitle") and not title:
                            title = " ".join(paras)
                        elif ptype == "subTitle" and not subtitle:
                            subtitle = "\n".join(paras)
                        elif ptype in ("ftr", "dt", "sldNum"):
                            if ptype == "ftr":
                                footer_text = " ".join(paras)
                        else:
                            x, y, _, _ = _et_xfrm_inches(el)
                            text_blocks.append((y if y is not None else 9.9, x if x is not None else 0.0, paras))

                    elif tag_kind == "graphicFrame":
                        # SmartArt detection
                        if el.find(f".//{{{DGM_NS}}}relIds") is not None:
                            d_rec = {"slide_index": s_num, "kind": "smartart", "degraded": True, "summary": "Embedded SmartArt diagram cannot be natively reconstructed"}
                            slide_degraded.append(d_rec)
                            all_degraded.append(d_rec)
                        tbl = el.find(f".//{{{A_NS}}}tbl")
                        if tbl is not None:
                            raw_rows: List[List[str]] = []
                            merges: List[Dict[str, Any]] = []
                            for r_i, tr in enumerate(tbl.findall(f"{{{A_NS}}}tr")):
                                row_cells = []
                                for c_i, tc in enumerate(tr.findall(f"{{{A_NS}}}tc")):
                                    row_cells.append(_extract_cell_text_clean(tc))
                                    m_info: Dict[str, Any] = {}
                                    for ma in ("gridSpan", "rowSpan", "hMerge", "vMerge"):
                                        if ma in tc.attrib:
                                            m_info[ma] = tc.attrib[ma]
                                    if m_info:
                                        merges.append({"row": r_i, "col": c_i, **m_info})
                                # Preserve blank rows (do NOT drop empty rows inside a non-empty table!)
                                raw_rows.append(row_cells)
                            if raw_rows and any(any(c for c in r) for r in raw_rows):
                                tid = f"MT{s_num}_{len(slide_tables) + 1}"
                                headers = raw_rows[0]
                                body_rows = raw_rows[1:] if len(raw_rows) > 1 else []
                                t_rec: Dict[str, Any] = {
                                    "table_id": tid,
                                    "source_slide": s_num,
                                    "source_file": rel_label,
                                    "headers": headers,
                                    "rows": body_rows,
                                    "col_ids": [f"c{i}" for i in range(len(headers))],
                                    "row_ids": [f"r{i}" for i in range(len(body_rows))],
                                    "merges": merges,
                                }
                                slide_tables.append(t_rec)
                                all_tables.append(t_rec)

                        chart_el = el.find(f".//{{{C_NS}}}chart")
                        if chart_el is not None:
                            crid = chart_el.attrib.get(f"{{{R_NS}}}id", "")
                            if crid in s_rels:
                                csum = _extract_chart_summary(zf, s_rels[crid][1])
                                slide_charts.append(csum)
                                if csum.get("degraded"):
                                    d_rec = {"slide_index": s_num, "kind": "complex_chart", "degraded": True, "summary": csum.get("degraded_reason", "")}
                                    slide_degraded.append(d_rec)
                                    all_degraded.append(d_rec)

                    elif tag_kind == "pic":
                        pic_seq += 1
                        blip = el.find(f".//{{{A_NS}}}blip")
                        if blip is None:
                            continue
                        rid = blip.attrib.get(f"{{{R_NS}}}embed", "")
                        if rid not in s_rels:
                            continue
                        media_path = s_rels[rid][1]
                        if media_path not in names:
                            continue
                        img_bytes = zf.read(media_path)
                        ext = posixpath.splitext(media_path)[1].lower() or ".png"
                        if ext not in (".png", ".jpg", ".jpeg", ".gif", ".bmp"):
                            continue
                        w_px, h_px = read_image_size_bytes(img_bytes)
                        if w_px <= 0 or h_px <= 0:
                            continue
                        # Preserve srcRect crop metadata (1/100000 units)
                        src_rect_el = el.find(f".//{{{A_NS}}}srcRect")
                        src_rect: Dict[str, int] = {}
                        if src_rect_el is not None:
                            for side in ("l", "t", "r", "b"):
                                if side in src_rect_el.attrib and str(src_rect_el.attrib[side]).lstrip("-").isdigit():
                                    src_rect[side] = int(src_rect_el.attrib[side])
                        eff_w = max(1.0, w_px * (1.0 - (src_rect.get("l", 0) + src_rect.get("r", 0)) / 100000.0))
                        eff_h = max(1.0, h_px * (1.0 - (src_rect.get("t", 0) + src_rect.get("b", 0)) / 100000.0))
                        fig_id = f"MF{s_num}_{pic_seq}"
                        out_file = img_out_dir / f"s{s_num:02d}_img{pic_seq}{ext}"
                        atomic_write_bytes(out_file, img_bytes)
                        c_nv = el.find(f"{{{P_NS}}}nvPicPr/{{{P_NS}}}cNvPr")
                        raw_descr = ""
                        if c_nv is not None:
                            raw_descr = (c_nv.attrib.get("descr") or c_nv.attrib.get("name") or "").strip()
                        # Filter out raw filenames like 'src_wide.jpg' or 'Picture 3' from visible captions!
                        clean_cap = "" if is_raw_filename_caption(raw_descr) else raw_descr
                        img_rec: Dict[str, Any] = {
                            "id": fig_id,
                            "source_slide": s_num,
                            "source_file": rel_label,
                            "media_part": media_path,
                            "image_path": str(out_file),
                            "sha256": sha256_bytes(img_bytes),
                            "width_px": w_px,
                            "height_px": h_px,
                            "aspect_ratio": round(eff_w / eff_h, 3),
                            "src_rect": src_rect,
                            "caption": clean_cap,
                        }
                        slide_images.append(img_rec)
                        all_images.append(img_rec)

                text_blocks.sort(key=lambda t: (round(t[0], 1), round(t[1], 1)))
                bullets: List[str] = []
                for idx_b, (by, _, paras) in enumerate(text_blocks):
                    if not title and idx_b == 0 and by < 1.8 and len(paras) == 1 and len(paras[0]) <= 120:
                        title = paras[0]
                    else:
                        bullets.extend(paras)
            else:
                bullets = []

            # 4. Speaker notes
            notes_text = ""
            for _, (rt, tgt) in s_rels.items():
                if rt == RELTYPE_NOTES and tgt in names:
                    try:
                        nr = ET.fromstring(zf.read(tgt))
                        n_paras = []
                        for sp in nr.findall(f".//{{{P_NS}}}sp"):
                            ph = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
                            ptype = ph.attrib.get("type", "") if ph is not None else ""
                            if ptype in ("sldImg", "sldNum", "hdr", "ftr", "dt"):
                                continue
                            txt = _extract_all_text_et(sp)
                            if txt:
                                n_paras.append(txt)
                        notes_text = "\n".join(n_paras).strip()
                    except Exception:
                        pass
                    break

            is_title = (s_num == 1) and (
                "title slide" in layout_name.lower()
                or bool(subtitle)
                or (not slide_tables and not slide_images and len(bullets) <= 2)
            )
            slides_out.append(
                {
                    "slide_index": s_num,
                    "source_slide_id": sld_id,
                    "layout_name": layout_name,
                    "is_title_slide": is_title,
                    "title": title,
                    "subtitle": subtitle,
                    "bullets": bullets,
                    "tables": slide_tables,
                    "images": slide_images,
                    "charts": slide_charts,
                    "degraded_objects": slide_degraded,
                    "speaker_notes": notes_text,
                    "footer_text": footer_text,
                }
            )

    return {
        "source_deck_file": rel_label,
        "source_deck_path": str(deck_path),
        "slide_size_in": {"width": src_w, "height": src_h, "aspect_ratio": round(src_w / max(0.1, src_h), 3)},
        "slide_count": len(slides_out),
        "total_tables": len(all_tables),
        "total_images": len(all_images),
        "degraded_objects": all_degraded,
        "slides": slides_out,
        "images": all_images,
        "tables": all_tables,
    }


# ---------------------------------------------------------------------------
# python-pptx Helpers (Safe .potx, Clean Delete, Safe Geometry, ECMA-376)
# ---------------------------------------------------------------------------


def open_pptx_or_potx(path: Path) -> Any:
    """Open .pptx or .potx with python-pptx cleanly (rewrites .potx Content_Types in memory)."""
    from pptx import Presentation

    if path.suffix.lower() != ".potx":
        return Presentation(str(path))
    buf = io.BytesIO()
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                ct_r = ET.fromstring(data)
                for ov in ct_r.findall(f"{{{CT_NS}}}Override"):
                    if ov.attrib.get("ContentType", "").endswith(".template.main+xml"):
                        ov.attrib["ContentType"] = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
                data = _serialize_ct_root_clean(ct_r)
            zout.writestr(item, data)
    buf.seek(0)
    return Presentation(buf)


def get_python_pptx_layout(prs: Any, layout_info: Dict[str, Any]) -> Any:
    """Locate exact layout across multi-master presentations by master_index + layout_index_in_master."""
    m_idx = int(layout_info.get("master_index", 0))
    l_idx = int(layout_info.get("layout_index_in_master", 0))
    try:
        master = prs.slide_masters[m_idx]
        if 0 <= l_idx < len(master.slide_layouts):
            return master.slide_layouts[l_idx]
    except Exception:
        pass
    name = layout_info.get("name", "")
    for m in prs.slide_masters:
        for lay in m.slide_layouts:
            if lay.name == name:
                return lay
    return prs.slide_layouts[0]


def delete_all_slides_clean(prs: Any) -> int:
    """Delete all template sample slides including relationships, custShowLst, and p14:sectionLst refs."""
    sld_id_lst = prs.slides._sldIdLst
    count = 0
    for sld_id in list(sld_id_lst):
        r_id = sld_id.rId
        try:
            prs.part.drop_rel(r_id)
        except Exception:
            pass
        sld_id_lst.remove(sld_id)
        count += 1
    # Prune stale custom show & PowerPoint 2010 section slide-ID references
    pres_el = prs._element
    cust = pres_el.find(f"{{{P_NS}}}custShowLst")
    if cust is not None:
        pres_el.remove(cust)
    for ext_lst in list(pres_el.findall(f"{{{P_NS}}}extLst")):
        for ext in list(ext_lst):
            if ext.find(f".//{{{P14_NS}}}sectionLst") is not None:
                ext_lst.remove(ext)
    return count


def atomic_save_pptx(prs: Any, target: Path) -> None:
    buf = io.BytesIO()
    prs.save(buf)
    atomic_write_bytes(target, buf.getvalue())


def materialize_placeholder_geom(shape: Any, ph_info: Dict[str, Any]) -> None:
    """Explicitly materialize left/top/width/height before any resize to prevent cy=0 collapse."""
    from pptx.util import Inches

    box = ph_info.get("box_in") or {}
    if not box:
        return
    shape.left = Inches(float(box["left"]))
    shape.top = Inches(float(box["top"]))
    shape.width = Inches(float(box["width"]))
    shape.height = Inches(float(box["height"]))


def enforce_no_autofit(tx_body: Any) -> None:
    """Write slide-level <a:noAutofit/> in ECMA-376 canonical position inside <a:bodyPr>."""
    from lxml import etree

    q = lambda t: f"{{{A_NS}}}{t}"
    bp = tx_body.find(q("bodyPr"))
    if bp is None:
        return
    for tag in ("noAutofit", "normAutofit", "spAutoFit"):
        old = bp.find(q(tag))
        if old is not None:
            bp.remove(old)
    # ECMA-376 order: prstTxWarp -> (noAutofit|normAutofit|spAutoFit) -> scene3d -> sp3d -> flatTx -> extLst
    after = {q("scene3d"), q("sp3d"), q("flatTx"), q("extLst")}
    idx = next((i for i, c in enumerate(list(bp)) if c.tag in after), len(bp))
    bp.insert(idx, etree.Element(q("noAutofit")))


def set_run_fonts(
    run: Any,
    latin_font: Optional[str],
    cjk_font: Optional[str],
    font_pt: Optional[float] = None,
    bold: Optional[bool] = None,
) -> None:
    from lxml import etree
    from pptx.util import Pt

    if font_pt is not None:
        run.font.size = Pt(float(font_pt))
    if bold is not None:
        run.font.bold = bool(bold)
    r_pr = run._r.get_or_add_rPr()
    q = lambda t: f"{{{A_NS}}}{t}"
    after_latin = {q("ea"), q("cs"), q("sym"), q("hlinkClick"), q("hlinkMouseOver"), q("rtl"), q("extLst")}
    after_ea = {q("cs"), q("sym"), q("hlinkClick"), q("hlinkMouseOver"), q("rtl"), q("extLst")}

    if latin_font:
        old = r_pr.find(q("latin"))
        if old is not None:
            r_pr.remove(old)
        el = etree.Element(q("latin"), {"typeface": str(latin_font)})
        idx = next((i for i, c in enumerate(list(r_pr)) if c.tag in after_latin), len(r_pr))
        r_pr.insert(idx, el)
    if cjk_font:
        old = r_pr.find(q("ea"))
        if old is not None:
            r_pr.remove(old)
        el = etree.Element(q("ea"), {"typeface": str(cjk_font)})
        idx = next((i for i, c in enumerate(list(r_pr)) if c.tag in after_ea), len(r_pr))
        r_pr.insert(idx, el)


def instantiate_footer_or_sldnum_placeholder(
    slide: Any,
    layout_info: Dict[str, Any],
    kind: str,
    text: str,
    latin_font: Optional[str],
    cjk_font: Optional[str],
    text_scheme: str,
) -> bool:
    """Instantiate real ftr or sldNum placeholder on slide without duplicating or clobbering."""
    from lxml import etree

    target_type = "ftr" if kind == "ftr" else "sldNum"
    ph_info = next((p for p in layout_info.get("placeholders", []) if p["type"] == target_type), None)
    if ph_info is None:
        return False

    # Try existing placeholder on slide first
    target_shape = None
    for sh in slide.placeholders:
        try:
            if sh.placeholder_format.idx == ph_info["idx"]:
                target_shape = sh
                break
        except Exception:
            continue

    if target_shape is None:
        # Clone minimal placeholder <p:sp> into slide spTree so it inherits master/layout geometry!
        sp_tree = slide.shapes._spTree
        max_id = 100
        for cnv in sp_tree.findall(f".//{{{P_NS}}}cNvPr"):
            try:
                max_id = max(max_id, int(cnv.attrib.get("id", "0")))
            except ValueError:
                pass
        sp = etree.Element(f"{{{P_NS}}}sp")
        nv = etree.SubElement(sp, f"{{{P_NS}}}nvSpPr")
        etree.SubElement(nv, f"{{{P_NS}}}cNvPr", {"id": str(max_id + 1), "name": f"{target_type}_{ph_info['idx']}"})
        c_sp = etree.SubElement(nv, f"{{{P_NS}}}cNvSpPr")
        etree.SubElement(c_sp, f"{{{A_NS}}}spLocks", {"noGrp": "1"})
        nv_pr = etree.SubElement(nv, f"{{{P_NS}}}nvPr")
        etree.SubElement(nv_pr, f"{{{P_NS}}}ph", {"type": target_type, "idx": str(ph_info["idx"])})
        etree.SubElement(sp, f"{{{P_NS}}}spPr")
        tx = etree.SubElement(sp, f"{{{P_NS}}}txBody")
        bp = etree.SubElement(tx, f"{{{A_NS}}}bodyPr")
        etree.SubElement(bp, f"{{{A_NS}}}noAutofit")
        etree.SubElement(tx, f"{{{A_NS}}}lstStyle")
        p = etree.SubElement(tx, f"{{{A_NS}}}p")
        if target_type == "sldNum":
            fld = etree.SubElement(p, f"{{{A_NS}}}fld", {"id": "{B6F15528-F159-4107-2D24-4B48C1718F1F}", "type": "slidenum"})
            rpr = etree.SubElement(fld, f"{{{A_NS}}}rPr", {"lang": "en-US", "sz": "1000"})
            sf = etree.SubElement(rpr, f"{{{A_NS}}}solidFill")
            etree.SubElement(sf, f"{{{A_NS}}}schemeClr", {"val": text_scheme})
            if latin_font:
                etree.SubElement(rpr, f"{{{A_NS}}}latin", {"typeface": latin_font})
            if cjk_font:
                etree.SubElement(rpr, f"{{{A_NS}}}ea", {"typeface": cjk_font})
            t_el = etree.SubElement(fld, f"{{{A_NS}}}t")
            t_el.text = text or "1"
        else:
            r = etree.SubElement(p, f"{{{A_NS}}}r")
            rpr = etree.SubElement(r, f"{{{A_NS}}}rPr", {"lang": "en-US", "sz": "1000"})
            sf = etree.SubElement(rpr, f"{{{A_NS}}}solidFill")
            etree.SubElement(sf, f"{{{A_NS}}}schemeClr", {"val": text_scheme})
            if latin_font:
                etree.SubElement(rpr, f"{{{A_NS}}}latin", {"typeface": latin_font})
            if cjk_font:
                etree.SubElement(rpr, f"{{{A_NS}}}ea", {"typeface": cjk_font})
            t_el = etree.SubElement(r, f"{{{A_NS}}}t")
            t_el.text = text
        sp_tree.append(sp)
        return True

    # Populate existing placeholder
    tf = target_shape.text_frame
    tf.clear()
    enforce_no_autofit(tf._txBody)
    p = tf.paragraphs[0]
    if target_type == "sldNum":
        fld = etree.SubElement(p._p, f"{{{A_NS}}}fld", {"id": "{B6F15528-F159-4107-2D24-4B48C1718F1F}", "type": "slidenum"})
        rpr = etree.SubElement(fld, f"{{{A_NS}}}rPr", {"lang": "en-US", "sz": "1000"})
        sf = etree.SubElement(rpr, f"{{{A_NS}}}solidFill")
        etree.SubElement(sf, f"{{{A_NS}}}schemeClr", {"val": text_scheme})
        if latin_font:
            etree.SubElement(rpr, f"{{{A_NS}}}latin", {"typeface": latin_font})
        if cjk_font:
            etree.SubElement(rpr, f"{{{A_NS}}}ea", {"typeface": cjk_font})
        t_el = etree.SubElement(fld, f"{{{A_NS}}}t")
        t_el.text = text or "1"
    else:
        run = p.add_run()
        run.text = text
        set_run_fonts(run, latin_font, cjk_font, font_pt=10.0)
        apply_scheme_font_color_lxml(run, text_scheme)
    return True


# ---------------------------------------------------------------------------
# Typography Sizing & Wrapping Estimation
# ---------------------------------------------------------------------------


def _visual_em_width(text: str) -> float:
    w = 0.0
    for ch in text or "":
        if "\u4e00" <= ch <= "\u9fff" or "\u3000" <= ch <= "\u303f" or "\uff00" <= ch <= "\uffef":
            w += 1.02
        elif ch.isupper():
            w += 0.65
        elif ch.isspace():
            w += 0.28
        else:
            w += 0.54
    return w


def estimate_lines(paragraphs: Sequence[str], width_in: float, font_pt: float, is_bullet: bool = False) -> int:
    usable_w_pt = max(72.0, (width_in - (0.35 if is_bullet else 0.16)) * 72.0)
    chars_per_line_em = max(4.0, usable_w_pt / max(8.0, font_pt))
    total = 0
    for p in paragraphs:
        if not p:
            continue
        em = _visual_em_width(p)
        total += max(1, int(math.ceil(em / chars_per_line_em)))
    return max(1, total)


def fit_font_size(
    paragraphs: Sequence[str],
    width_in: float,
    height_in: float,
    target_pt: float,
    min_pt: float,
    is_bullet: bool = False,
    line_spacing: float = 1.18,
    para_gap_pt: float = 5.0,
) -> Tuple[float, bool]:
    """Return (chosen_font_pt, fits_within_box)."""
    avail_pt = max(24.0, (height_in - 0.10) * 72.0)
    pt = float(target_pt)
    n_paras = max(1, sum(1 for p in paragraphs if p))
    while pt >= min_pt - 1e-6:
        lines = estimate_lines(paragraphs, width_in, pt, is_bullet=is_bullet)
        needed = lines * pt * line_spacing + max(0, n_paras - 1) * para_gap_pt
        if needed <= avail_pt:
            return round(pt, 1), True
        pt -= 0.5
    return round(min_pt, 1), False


def split_bold_leadin(text: str) -> Tuple[Optional[str], str]:
    """Split 'Key Lead-In: rest of bullet' or '关键结论：后续内容' for visual hierarchy."""
    s = (text or "").strip()
    m = re.match(r"^([^:：\n]{2,42}[:：])\s*(.+)$", s)
    if m and not re.match(r"^https?:", s, re.IGNORECASE):
        return m.group(1), m.group(2)
    return None, s


def fit_image_in_box(
    img_w_px: int,
    img_h_px: int,
    box: Dict[str, float],
    align_v: str = "center",
) -> Dict[str, float]:
    """Strictly aspect-preserving fit inside box (aspect distortion < 0.05%)."""
    iw = max(1, int(img_w_px))
    ih = max(1, int(img_h_px))
    bw = max(0.5, float(box["width"]))
    bh = max(0.5, float(box["height"]))
    scale = min(bw / iw, bh / ih)
    dw = iw * scale
    dh = ih * scale
    dx = float(box["left"]) + (bw - dw) / 2.0
    if align_v == "top":
        dy = float(box["top"])
    else:
        dy = float(box["top"]) + (bh - dh) / 2.0
    return {"left": round(dx, 4), "top": round(dy, 4), "width": round(dw, 4), "height": round(dh, 4)}


def compute_table_col_widths(headers: Sequence[str], rows: Sequence[Sequence[str]], total_w: float) -> List[float]:
    ncols = max(1, len(headers))
    weights: List[float] = []
    for c in range(ncols):
        max_em = _visual_em_width(str(headers[c])) if c < len(headers) else 4.0
        for row in rows:
            if c < len(row):
                max_em = max(max_em, _visual_em_width(str(row[c])))
        # Give first label column a gentle floor, clamp extremes
        w_score = max(4.5, min(28.0, max_em + 1.5))
        if c == 0:
            w_score = max(w_score, 8.5)
        weights.append(w_score)
    s = sum(weights) or 1.0
    widths = [total_w * (w / s) for w in weights]
    return widths


# ---------------------------------------------------------------------------
# Pure-Stdlib Minimal Template Creator & OOXML PPTX Builder (Zero python-pptx)
# ---------------------------------------------------------------------------


def _et_xml_bytes(root: ET.Element) -> bytes:
    return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + ET.tostring(root, encoding="utf-8")


def _xml_attr_esc(v: str) -> str:
    return (
        str(v)
        .replace("&", "&amp;")
        .replace('"', "&quot;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )


def _serialize_rels_root_clean(rels_root: ET.Element) -> bytes:
    """Serialize Relationships with default unprefixed xmlns required by LibreOffice & PowerPoint."""
    lines = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', f'<Relationships xmlns="{REL_NS}">']
    for rel in rels_root.findall(f"{{{REL_NS}}}Relationship"):
        attrs = " ".join(f'{k}="{_xml_attr_esc(v)}"' for k, v in rel.attrib.items())
        lines.append(f"  <Relationship {attrs}/>")
    lines.append("</Relationships>")
    return "\n".join(lines).encode("utf-8")


def _serialize_ct_root_clean(ct_root: ET.Element) -> bytes:
    """Serialize [Content_Types].xml with default unprefixed xmlns required by LibreOffice & PowerPoint."""
    lines = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', f'<Types xmlns="{CT_NS}">']
    for child in list(ct_root):
        local = child.tag.split("}", 1)[-1]
        if local in ("Default", "Override"):
            attrs = " ".join(f'{k}="{_xml_attr_esc(v)}"' for k, v in child.attrib.items())
            lines.append(f"  <{local} {attrs}/>")
    lines.append("</Types>")
    return "\n".join(lines).encode("utf-8")


def _make_rels_xml(rels: List[Tuple[str, str, str]]) -> bytes:
    lines = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>']
    lines.append(f'<Relationships xmlns="{REL_NS}">')
    for rid, rtype, tgt in rels:
        lines.append(f'  <Relationship Id="{_xml_attr_esc(rid)}" Type="{_xml_attr_esc(rtype)}" Target="{_xml_attr_esc(tgt)}"/>')
    lines.append("</Relationships>")
    return "\n".join(lines).encode("utf-8")


def create_minimal_template_zip_stdlib(out_path: Path) -> None:
    """Create a clean 16:9 OOXML master/layout template when no external template is provided."""
    ct_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="{CT_NS}">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="jpeg" ContentType="image/jpeg"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
</Types>'''
    root_rels = _make_rels_xml([("rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument", "ppt/presentation.xml")])
    pres_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="{A_NS}" xmlns:r="{R_NS}" xmlns:p="{P_NS}">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst/>
  <p:sldSz cx="12192000" cy="6858000"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>'''
    pres_rels = _make_rels_xml([("rId1", RELTYPE_MASTER, "slideMasters/slideMaster1.xml")])
    theme_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="{A_NS}" name="AcademicClean">
  <a:themeElements>
    <a:clrScheme name="AcademicBlue">
      <a:dk1><a:srgbClr val="111827"/></a:dk1>
      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1F2937"/></a:dk2>
      <a:lt2><a:srgbClr val="F3F4F6"/></a:lt2>
      <a:accent1><a:srgbClr val="1D4ED8"/></a:accent1>
      <a:accent2><a:srgbClr val="047857"/></a:accent2>
      <a:accent3><a:srgbClr val="B45309"/></a:accent3>
      <a:accent4><a:srgbClr val="7C3AED"/></a:accent4>
      <a:accent5><a:srgbClr val="0E7490"/></a:accent5>
      <a:accent6><a:srgbClr val="BE123C"/></a:accent6>
      <a:hlink><a:srgbClr val="1D4ED8"/></a:hlink>
      <a:folHlink><a:srgbClr val="6D28D9"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="CleanSans">
      <a:majorFont><a:latin typeface="Liberation Sans"/><a:ea typeface="Noto Sans CJK SC"/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Liberation Sans"/><a:ea typeface="Noto Sans CJK SC"/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Default">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>'''
    master_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="{A_NS}" xmlns:r="{R_NS}" xmlns:p="{P_NS}">
  <p:cSld>
    <p:bg><p:bgPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="502920" y="365760"/><a:ext cx="11186160" cy="822960"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="2600" b="1"/><a:t>Title</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Content Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="502920" y="1325880"/><a:ext cx="11186160" cy="4846320"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1600"/><a:t>Body</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="4" name="Footer Placeholder 3"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="ftr" idx="10"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="502920" y="6355080"/><a:ext cx="8686800" cy="320040"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1000"/><a:t/></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="5" name="Slide Number Placeholder 4"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldNum" idx="11"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="10515600" y="6355080"/><a:ext cx="1173480" cy="320040"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr algn="r"/><a:r><a:rPr lang="en-US" sz="1000"/><a:t>1</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst>
    <p:sldLayoutId id="2147483649" r:id="rId1"/>
    <p:sldLayoutId id="2147483650" r:id="rId2"/>
  </p:sldLayoutIdLst>
</p:sldMaster>'''
    master_rels = _make_rels_xml([
        ("rId1", RELTYPE_LAYOUT, "../slideLayouts/slideLayout1.xml"),
        ("rId2", RELTYPE_LAYOUT, "../slideLayouts/slideLayout2.xml"),
        ("rId3", RELTYPE_THEME, "../theme/theme1.xml"),
    ])
    lay1_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="{A_NS}" xmlns:r="{R_NS}" xmlns:p="{P_NS}" type="title">
  <p:cSld name="Title Slide">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="ctrTitle"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="685800" y="1371600"/><a:ext cx="10820400" cy="1828800"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="3400" b="1"/><a:t/></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Subtitle 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="subTitle" idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="685800" y="3383280"/><a:ext cx="10820400" cy="1188720"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t/></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sldLayout>'''
    lay2_xml = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="{A_NS}" xmlns:r="{R_NS}" xmlns:p="{P_NS}" type="obj">
  <p:cSld name="Title and Content">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody><a:bodyPr><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p/></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Content Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody><a:bodyPr><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p/></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="4" name="Footer Placeholder 3"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="ftr" idx="10"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody><a:bodyPr><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p/></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="5" name="Slide Number Placeholder 4"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldNum" idx="11"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody><a:bodyPr><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p/></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sldLayout>'''
    lay_rels = _make_rels_xml([("rId1", RELTYPE_MASTER, "../slideMasters/slideMaster1.xml")])

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", ct_xml.encode("utf-8"))
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("ppt/presentation.xml", pres_xml.encode("utf-8"))
        zf.writestr("ppt/_rels/presentation.xml.rels", pres_rels)
        zf.writestr("ppt/theme/theme1.xml", theme_xml.encode("utf-8"))
        zf.writestr("ppt/slideMasters/slideMaster1.xml", master_xml.encode("utf-8"))
        zf.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", master_rels)
        zf.writestr("ppt/slideLayouts/slideLayout1.xml", lay1_xml.encode("utf-8"))
        zf.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", lay_rels)
        zf.writestr("ppt/slideLayouts/slideLayout2.xml", lay2_xml.encode("utf-8"))
        zf.writestr("ppt/slideLayouts/_rels/slideLayout2.xml.rels", lay_rels)
    atomic_write_bytes(out_path, buf.getvalue())


def _make_stdlib_rpr(
    font_pt: float,
    latin_font: Optional[str],
    cjk_font: Optional[str],
    scheme_name: Optional[str] = None,
    bold: bool = False,
    italic: bool = False,
) -> ET.Element:
    q = lambda t: f"{{{A_NS}}}{t}"
    attrs: Dict[str, str] = {"lang": "en-US", "sz": str(int(round(font_pt * 100))), "dirty": "0"}
    if bold:
        attrs["b"] = "1"
    if italic:
        attrs["i"] = "1"
    rpr = ET.Element(q("rPr"), attrs)
    if scheme_name:
        rpr.append(make_scheme_fill_et({"scheme": scheme_name}))
    if latin_font:
        ET.SubElement(rpr, q("latin"), {"typeface": str(latin_font)})
    if cjk_font:
        ET.SubElement(rpr, q("ea"), {"typeface": str(cjk_font)})
    return rpr


def _make_stdlib_txbody(
    paragraphs: Sequence[str],
    font_pt: float,
    latin_font: Optional[str],
    cjk_font: Optional[str],
    text_scheme: str,
    bold: bool = False,
    leadin_scheme: Optional[str] = None,
    bullet_char: Optional[str] = None,
    align: Optional[str] = None,
    space_after_pt: float = 5.0,
    line_spacing_pct: int = 118000,
    margin_in: float = 0.06,
) -> ET.Element:
    q = lambda t: f"{{{A_NS}}}{t}"
    m_emu = str(int(round(margin_in * EMU_PER_INCH)))
    tx = ET.Element(q("txBody"))
    bp = ET.SubElement(tx, q("bodyPr"), {"wrap": "square", "lIns": m_emu, "rIns": m_emu, "tIns": m_emu, "bIns": m_emu})
    ET.SubElement(bp, q("noAutofit"))
    ET.SubElement(tx, q("lstStyle"))
    for idx, line in enumerate(paragraphs):
        p = ET.SubElement(tx, q("p"))
        ppr_attrs: Dict[str, str] = {}
        if align:
            ppr_attrs["algn"] = align
        if bullet_char:
            ppr_attrs["marL"] = "228600"
            ppr_attrs["indent"] = "-171450"
        ppr = ET.SubElement(p, q("pPr"), ppr_attrs)
        ln_spc = ET.SubElement(ppr, q("lnSpc"))
        ET.SubElement(ln_spc, q("spcPct"), {"val": str(line_spacing_pct)})
        if space_after_pt > 0 and idx < len(paragraphs) - 1:
            spc_aft = ET.SubElement(ppr, q("spcAft"))
            ET.SubElement(spc_aft, q("spcPts"), {"val": str(int(round(space_after_pt * 100)))})
        if bullet_char:
            ET.SubElement(ppr, q("buChar"), {"char": bullet_char})
        else:
            ET.SubElement(ppr, q("buNone"))

        lead, rest = split_bold_leadin(line) if (leadin_scheme and not bold) else (None, line)
        if lead:
            r1 = ET.SubElement(p, q("r"))
            r1.append(_make_stdlib_rpr(font_pt, latin_font, cjk_font, leadin_scheme, bold=True))
            t1 = ET.SubElement(r1, q("t"))
            t1.text = lead + " "
            r2 = ET.SubElement(p, q("r"))
            r2.append(_make_stdlib_rpr(font_pt, latin_font, cjk_font, text_scheme, bold=False))
            t2 = ET.SubElement(r2, q("t"))
            t2.text = rest
        else:
            r = ET.SubElement(p, q("r"))
            r.append(_make_stdlib_rpr(font_pt, latin_font, cjk_font, text_scheme, bold=bold))
            t = ET.SubElement(r, q("t"))
            t.text = line
    return tx


def _make_stdlib_xfrm(box: Dict[str, float]) -> ET.Element:
    q = lambda t: f"{{{A_NS}}}{t}"
    xfrm = ET.Element(q("xfrm"))
    ET.SubElement(xfrm, q("off"), {"x": str(int(round(box["left"] * EMU_PER_INCH))), "y": str(int(round(box["top"] * EMU_PER_INCH)))})
    ET.SubElement(xfrm, q("ext"), {"cx": str(int(round(box["width"] * EMU_PER_INCH))), "cy": str(int(round(box["height"] * EMU_PER_INCH)))})
    return xfrm


def _make_stdlib_placeholder_sp(
    shape_id: int,
    ph_type: str,
    ph_idx: Optional[int],
    paragraphs: Sequence[str],
    font_pt: float,
    latin_font: Optional[str],
    cjk_font: Optional[str],
    text_scheme: str,
    box_override: Optional[Dict[str, float]] = None,
    bold: bool = False,
    leadin_scheme: Optional[str] = None,
    bullet_char: Optional[str] = None,
    is_slidenum: bool = False,
) -> ET.Element:
    qp = lambda t: f"{{{P_NS}}}{t}"
    qa = lambda t: f"{{{A_NS}}}{t}"
    sp = ET.Element(qp("sp"))
    nv = ET.SubElement(sp, qp("nvSpPr"))
    ET.SubElement(nv, qp("cNvPr"), {"id": str(shape_id), "name": f"PH_{ph_type}_{ph_idx or 0}"})
    c_sp = ET.SubElement(nv, qp("cNvSpPr"))
    ET.SubElement(c_sp, qa("spLocks"), {"noGrp": "1"})
    nv_pr = ET.SubElement(nv, qp("nvPr"))
    ph_attrs: Dict[str, str] = {}
    if ph_type and ph_type != "obj":
        ph_attrs["type"] = ph_type
    if ph_idx is not None and (ph_idx != 0 or ph_type not in ("title", "ctrTitle")):
        ph_attrs["idx"] = str(ph_idx)
    ET.SubElement(nv_pr, qp("ph"), ph_attrs)

    sp_pr = ET.SubElement(sp, qp("spPr"))
    # Omit <a:xfrm> when box_override is None so geometry inherits LIVE from master/layout!
    if box_override is not None:
        sp_pr.append(_make_stdlib_xfrm(box_override))

    if is_slidenum:
        tx = ET.SubElement(sp, qp("txBody"))
        bp = ET.SubElement(tx, qa("bodyPr"))
        ET.SubElement(bp, qa("noAutofit"))
        ET.SubElement(tx, qa("lstStyle"))
        p = ET.SubElement(tx, qa("p"))
        ET.SubElement(p, qa("pPr"), {"algn": "r"})
        fld = ET.SubElement(p, qa("fld"), {"id": "{B6F15528-F159-4107-2D24-4B48C1718F1F}", "type": "slidenum"})
        fld.append(_make_stdlib_rpr(font_pt, latin_font, cjk_font, text_scheme))
        t = ET.SubElement(fld, qa("t"))
        t.text = paragraphs[0] if paragraphs else "1"
    else:
        tx = _make_stdlib_txbody(
            paragraphs,
            font_pt=font_pt,
            latin_font=latin_font,
            cjk_font=cjk_font,
            text_scheme=text_scheme,
            bold=bold,
            leadin_scheme=leadin_scheme,
            bullet_char=bullet_char,
        )
        tx.tag = qp("txBody")
        sp.append(tx)
    return sp


def _make_stdlib_styled_box(
    shape_id: int,
    name: str,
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
    geom: str = "rect",
) -> ET.Element:
    qp = lambda t: f"{{{P_NS}}}{t}"
    qa = lambda t: f"{{{A_NS}}}{t}"
    sp = ET.Element(qp("sp"))
    nv = ET.SubElement(sp, qp("nvSpPr"))
    ET.SubElement(nv, qp("cNvPr"), {"id": str(shape_id), "name": name})
    ET.SubElement(nv, qp("cNvSpPr"))
    ET.SubElement(nv, qp("nvPr"))
    sp_pr = ET.SubElement(sp, qp("spPr"))
    sp_pr.append(_make_stdlib_xfrm(box))
    prst = ET.SubElement(sp_pr, qa("prstGeom"), {"prst": geom})
    ET.SubElement(prst, qa("avLst"))
    if fill_cfg is not None:
        sp_pr.append(make_scheme_fill_et(fill_cfg))
    else:
        ET.SubElement(sp_pr, qa("noFill"))
    sp_pr.append(make_scheme_line_et(border_cfg, width_pt=0.75))
    tx = _make_stdlib_txbody(
        paragraphs,
        font_pt=font_pt,
        latin_font=latin_font,
        cjk_font=cjk_font,
        text_scheme=text_scheme,
        bold=bold,
        leadin_scheme=leadin_scheme,
        bullet_char=bullet_char,
        align=align,
    )
    tx.tag = qp("txBody")
    sp.append(tx)
    return sp


def _make_stdlib_table(
    shape_id: int,
    box: Dict[str, float],
    headers: Sequence[str],
    rows: Sequence[Sequence[str]],
    font_pt: float,
    latin_font: Optional[str],
    cjk_font: Optional[str],
    palette: Dict[str, Any],
    highlight_row: Optional[int] = None,
) -> ET.Element:
    qp = lambda t: f"{{{P_NS}}}{t}"
    qa = lambda t: f"{{{A_NS}}}{t}"
    gf = ET.Element(qp("graphicFrame"))
    nv = ET.SubElement(gf, qp("nvGraphicFramePr"))
    ET.SubElement(nv, qp("cNvPr"), {"id": str(shape_id), "name": f"Table_{shape_id}"})
    c_gf = ET.SubElement(nv, qp("cNvGraphicFramePr"))
    ET.SubElement(c_gf, qa("graphicFrameLocks"), {"noGrp": "1"})
    ET.SubElement(nv, qp("nvPr"))
    xfrm = _make_stdlib_xfrm(box)
    xfrm.tag = qp("xfrm")
    gf.append(xfrm)

    graphic = ET.SubElement(gf, qa("graphic"))
    gd = ET.SubElement(graphic, qa("graphicData"), {"uri": "http://schemas.openxmlformats.org/drawingml/2006/table"})
    tbl = ET.SubElement(gd, qa("tbl"))
    ET.SubElement(tbl, qa("tblPr"), {"firstRow": "1", "bandRow": "1"})

    col_widths = compute_table_col_widths(headers, rows, box["width"])
    grid = ET.SubElement(tbl, qa("tblGrid"))
    for cw in col_widths:
        ET.SubElement(grid, qa("gridCol"), {"w": str(int(round(cw * EMU_PER_INCH)))})

    all_rows = [list(headers)] + [list(r) for r in rows]
    n_rows = max(1, len(all_rows))
    # Respect container box height cleanly (do NOT force 0.32 in minimum that overflows compact boxes!)
    row_h_emu = max(int(0.18 * EMU_PER_INCH), int(round((box["height"] / n_rows) * EMU_PER_INCH)))

    for r_idx, row_vals in enumerate(all_rows):
        is_hdr = r_idx == 0
        is_hl = (not is_hdr) and (
            (highlight_row is not None and (r_idx - 1) == highlight_row)
            or (bool(row_vals) and any(k in str(row_vals[0]).lower() for k in ("ours", "本文", "proposed")))
        )
        tr = ET.SubElement(tbl, qa("tr"), {"h": str(row_h_emu)})
        for c_idx in range(len(headers)):
            val = str(row_vals[c_idx]) if c_idx < len(row_vals) else ""
            tc = ET.SubElement(tr, qa("tc"))
            tx = _make_stdlib_txbody(
                [val],
                font_pt=font_pt if not is_hdr else min(font_pt + 0.5, 14.0),
                latin_font=latin_font,
                cjk_font=cjk_font,
                text_scheme=palette["header_text_scheme"] if is_hdr else palette["body_text_scheme"],
                bold=(is_hdr or is_hl),
                align="l" if c_idx == 0 else "ctr",
                space_after_pt=0.0,
                line_spacing_pct=110000,
                margin_in=0.05,
            )
            tc.append(tx)
            tc_pr = ET.SubElement(tc, qa("tcPr"), {"marL": "54864", "marR": "54864", "marT": "36576", "marB": "36576", "anchor": "ctr"})
            for side in ("lnL", "lnR", "lnT", "lnB"):
                ln = make_scheme_line_et(palette["border"], width_pt=0.5)
                ln.tag = qa(side)
                tc_pr.append(ln)
            if is_hdr:
                tc_pr.append(make_scheme_fill_et(palette["header_fill"]))
            elif is_hl:
                tc_pr.append(make_scheme_fill_et(palette["ours_fill"]))
            elif r_idx % 2 == 0:
                tc_pr.append(make_scheme_fill_et(palette["zebra_fill"]))
            else:
                ET.SubElement(tc_pr, qa("noFill"))
    return gf


def _make_stdlib_pic(shape_id: int, r_id: str, box: Dict[str, float], name: str = "Picture") -> ET.Element:
    qp = lambda t: f"{{{P_NS}}}{t}"
    qa = lambda t: f"{{{A_NS}}}{t}"
    pic = ET.Element(qp("pic"))
    nv = ET.SubElement(pic, qp("nvPicPr"))
    ET.SubElement(nv, qp("cNvPr"), {"id": str(shape_id), "name": name})
    c_pic = ET.SubElement(nv, qp("cNvPicPr"))
    ET.SubElement(c_pic, qa("picLocks"), {"noChangeAspect": "1"})
    ET.SubElement(nv, qp("nvPr"))
    bf = ET.SubElement(pic, qp("blipFill"))
    ET.SubElement(bf, qa("blip"), {f"{{{R_NS}}}embed": r_id})
    st = ET.SubElement(bf, qa("stretch"))
    ET.SubElement(st, qa("fillRect"))
    sp_pr = ET.SubElement(pic, qp("spPr"))
    sp_pr.append(_make_stdlib_xfrm(box))
    prst = ET.SubElement(sp_pr, qa("prstGeom"), {"prst": "rect"})
    ET.SubElement(prst, qa("avLst"))
    return pic


def _make_stdlib_notes_xml(notes_text: str) -> bytes:
    qp = lambda t: f"{{{P_NS}}}{t}"
    qa = lambda t: f"{{{A_NS}}}{t}"
    root = ET.Element(qp("notes"))
    csld = ET.SubElement(root, qp("cSld"))
    st = ET.SubElement(csld, qp("spTree"))
    nvg = ET.SubElement(st, qp("nvGrpSpPr"))
    ET.SubElement(nvg, qp("cNvPr"), {"id": "1", "name": ""})
    ET.SubElement(nvg, qp("cNvGrpSpPr"))
    ET.SubElement(nvg, qp("nvPr"))
    ET.SubElement(st, qp("grpSpPr"))
    sp = ET.SubElement(st, qp("sp"))
    nv = ET.SubElement(sp, qp("nvSpPr"))
    ET.SubElement(nv, qp("cNvPr"), {"id": "2", "name": "Notes Placeholder 2"})
    ET.SubElement(nv, qp("cNvSpPr"))
    nv_pr = ET.SubElement(nv, qp("nvPr"))
    ET.SubElement(nv_pr, qp("ph"), {"type": "body", "idx": "1"})
    ET.SubElement(sp, qp("spPr"))
    tx = ET.SubElement(sp, qp("txBody"))
    ET.SubElement(tx, qa("bodyPr"))
    ET.SubElement(tx, qa("lstStyle"))
    for line in (notes_text or "").splitlines() or [""]:
        p = ET.SubElement(tx, qa("p"))
        r = ET.SubElement(p, qa("r"))
        ET.SubElement(r, qa("rPr"), {"lang": "en-US", "dirty": "0"})
        t = ET.SubElement(r, qa("t"))
        t.text = line
    return _et_xml_bytes(root)


def _collect_reachable_parts(parts: Dict[str, bytes]) -> Set[str]:
    """OPC reachability BFS from _rels/.rels to prune orphan template sample slides & media."""
    reachable: Set[str] = {"[Content_Types].xml", "_rels/.rels"}
    queue: List[str] = []

    def _enqueue_rels(source_part: str) -> None:
        rpath = "_rels/.rels" if not source_part else _rels_path_for(source_part)
        if rpath not in parts:
            return
        reachable.add(rpath)
        try:
            root = ET.fromstring(parts[rpath])
            for rel in root.findall(f"{{{REL_NS}}}Relationship"):
                tgt = rel.attrib.get("Target", "")
                tmode = rel.attrib.get("TargetMode", "")
                if not tgt or tmode.lower() == "external":
                    continue
                resolved = _resolve_rel_target(source_part, tgt) if source_part else tgt.lstrip("/")
                if resolved in parts and resolved not in reachable:
                    reachable.add(resolved)
                    queue.append(resolved)
        except Exception:
            pass

    _enqueue_rels("")
    while queue:
        cur = queue.pop(0)
        _enqueue_rels(cur)
    return reachable


def build_pptx_stdlib(
    template_path: Path,
    rendered_slides: List[Dict[str, Any]],
    out_path: Path,
) -> None:
    """Build a valid OOXML PPTX using pure stdlib while preserving target slideMasters & themes byte-for-byte."""
    parts: Dict[str, bytes] = {}
    with zipfile.ZipFile(template_path, "r") as zf:
        for name in zf.namelist():
            parts[name] = zf.read(name)

    # Rewrite .potx Content-Type if needed
    ct_root = ET.fromstring(parts["[Content_Types].xml"])
    for ov in ct_root.findall(f"{{{CT_NS}}}Override"):
        if ov.attrib.get("ContentType", "").endswith(".template.main+xml"):
            ov.attrib["ContentType"] = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"

    # Ensure common image Default extensions exist in [Content_Types].xml
    existing_exts = {d.attrib.get("Extension", "").lower() for d in ct_root.findall(f"{{{CT_NS}}}Default")}
    for ext, ctype in (("png", "image/png"), ("jpg", "image/jpeg"), ("jpeg", "image/jpeg"), ("gif", "image/gif"), ("bmp", "image/bmp")):
        if ext not in existing_exts:
            ET.SubElement(ct_root, f"{{{CT_NS}}}Default", {"Extension": ext, "ContentType": ctype})

    pres_path = "ppt/presentation.xml"
    pres_rels_path = _rels_path_for(pres_path)
    pres_root = ET.fromstring(parts[pres_path])
    # Remove orphaned mc:Ignorable attributes whose prefixes ElementTree does not declare on re-serialization
    for attr_k in list(pres_root.attrib.keys()):
        if attr_k.endswith("}Ignorable") or attr_k == "Ignorable":
            del pres_root.attrib[attr_k]
    pres_rels_root = ET.fromstring(parts[pres_rels_path])

    # Detect existing notesMaster if present in target template for ECMA-376 notesSlide linkage
    existing_notes_master: Optional[str] = None
    for rel in pres_rels_root.findall(f"{{{REL_NS}}}Relationship"):
        if rel.attrib.get("Type") == RELTYPE_NOTES_MASTER:
            nm_tgt = _resolve_rel_target(pres_path, rel.attrib.get("Target", ""))
            if nm_tgt in parts:
                existing_notes_master = nm_tgt
                break

    # Remove old sample slide relationships & sldIdLst entries
    old_slide_rids: Set[str] = set()
    sld_id_lst = pres_root.find(f"{{{P_NS}}}sldIdLst")
    if sld_id_lst is not None:
        for sid in list(sld_id_lst):
            rid = sid.attrib.get(f"{{{R_NS}}}id", "")
            if rid:
                old_slide_rids.add(rid)
            sld_id_lst.remove(sid)
    else:
        # Insert sldIdLst in canonical position (after sldMasterIdLst / notesMasterIdLst / handoutMasterIdLst)
        sld_id_lst = ET.Element(f"{{{P_NS}}}sldIdLst")
        before_tags = {f"{{{P_NS}}}sldSz", f"{{{P_NS}}}notesSz", f"{{{P_NS}}}defaultTextStyle", f"{{{P_NS}}}extLst"}
        idx = next((i for i, c in enumerate(list(pres_root)) if c.tag in before_tags), len(pres_root))
        pres_root.insert(idx, sld_id_lst)

    # Prune stale custShowLst & p14:sectionLst references to removed sample slides
    cust = pres_root.find(f"{{{P_NS}}}custShowLst")
    if cust is not None:
        pres_root.remove(cust)
    for ext_lst in list(pres_root.findall(f"{{{P_NS}}}extLst")):
        for ext in list(ext_lst):
            if ext.find(f".//{{{P14_NS}}}sectionLst") is not None:
                ext_lst.remove(ext)

    for rel in list(pres_rels_root.findall(f"{{{REL_NS}}}Relationship")):
        if rel.attrib.get("Id") in old_slide_rids or rel.attrib.get("Type") == RELTYPE_SLIDE:
            pres_rels_root.remove(rel)

    # Remove old slide override entries from Content_Types
    for ov in list(ct_root.findall(f"{{{CT_NS}}}Override")):
        pn = ov.attrib.get("PartName", "")
        if re.match(r"^/ppt/slides/slide\d+\.xml$", pn) or re.match(r"^/ppt/notesSlides/notesSlide\d+\.xml$", pn):
            ct_root.remove(ov)

    # Compute next safe rId in presentation.xml.rels
    used_rids = {rel.attrib.get("Id", "") for rel in pres_rels_root.findall(f"{{{REL_NS}}}Relationship")}
    rid_counter = 1
    def _next_pres_rid() -> str:
        nonlocal rid_counter
        while f"rId{rid_counter}" in used_rids:
            rid_counter += 1
        r = f"rId{rid_counter}"
        used_rids.add(r)
        return r

    media_counter = 1
    existing_media = {p for p in parts if p.startswith("ppt/media/")}

    for s_idx, spec in enumerate(rendered_slides, start=1):
        slide_part = f"ppt/slides/slide{s_idx}.xml"
        layout_path = spec["layout_info"]["layout_path"]
        rel_to_layout = posixpath.relpath(layout_path, "ppt/slides")
        slide_rels: List[Tuple[str, str, str]] = [("rId1", RELTYPE_LAYOUT, rel_to_layout)]
        s_rid_num = 2

        qp = lambda t: f"{{{P_NS}}}{t}"
        sld_root = ET.Element(qp("sld"))
        csld = ET.SubElement(sld_root, qp("cSld"))
        sp_tree = ET.SubElement(csld, qp("spTree"))
        nvg = ET.SubElement(sp_tree, qp("nvGrpSpPr"))
        ET.SubElement(nvg, qp("cNvPr"), {"id": "1", "name": ""})
        ET.SubElement(nvg, qp("cNvGrpSpPr"))
        ET.SubElement(nvg, qp("nvPr"))
        ET.SubElement(sp_tree, qp("grpSpPr"))

        shape_id = 10
        palette = spec["palette"]
        lat_font = spec["latin_font"]
        cjk_font = spec["cjk_font"]

        # 1. Eyebrow (optional, on cover)
        if spec.get("eyebrow"):
            eb = spec["eyebrow"]
            sp_tree.append(
                _make_stdlib_styled_box(
                    shape_id, "Eyebrow", eb["box"], [eb["text"]],
                    font_pt=eb["font_pt"], latin_font=lat_font, cjk_font=cjk_font,
                    text_scheme=palette["kpi_val_scheme"], bold=True, align="l",
                )
            )
            shape_id += 1

        # 2. Title placeholder (leave box_override=None when clean for live master linkage!)
        t_spec = spec.get("title_spec")
        if t_spec:
            if t_spec.get("use_placeholder"):
                sp_tree.append(
                    _make_stdlib_placeholder_sp(
                        shape_id,
                        ph_type=t_spec["ph_type"],
                        ph_idx=t_spec["ph_idx"],
                        paragraphs=[t_spec["text"]],
                        font_pt=t_spec["font_pt"],
                        latin_font=lat_font,
                        cjk_font=cjk_font,
                        text_scheme=palette["title_scheme"],
                        box_override=t_spec.get("box_override"),
                        bold=True,
                    )
                )
            else:
                sp_tree.append(
                    _make_stdlib_styled_box(
                        shape_id, "TitleBox", t_spec["box"], [t_spec["text"]],
                        font_pt=t_spec["font_pt"], latin_font=lat_font, cjk_font=cjk_font,
                        text_scheme=palette["title_scheme"], bold=True,
                    )
                )
            shape_id += 1

        # 3. Subtitle (cover)
        sub_spec = spec.get("subtitle_spec")
        if sub_spec:
            if sub_spec.get("use_placeholder"):
                sp_tree.append(
                    _make_stdlib_placeholder_sp(
                        shape_id,
                        ph_type=sub_spec["ph_type"],
                        ph_idx=sub_spec["ph_idx"],
                        paragraphs=sub_spec["lines"],
                        font_pt=sub_spec["font_pt"],
                        latin_font=lat_font,
                        cjk_font=cjk_font,
                        text_scheme=palette["body_text_scheme"],
                        box_override=sub_spec.get("box_override"),
                    )
                )
            else:
                sp_tree.append(
                    _make_stdlib_styled_box(
                        shape_id, "SubtitleBox", sub_spec["box"], sub_spec["lines"],
                        font_pt=sub_spec["font_pt"], latin_font=lat_font, cjk_font=cjk_font,
                        text_scheme=palette["body_text_scheme"],
                    )
                )
            shape_id += 1

        # 4. Cover highlights / KPI metric cards / accent bars
        for card in spec.get("cards", []):
            if card.get("bar_box"):
                sp_tree.append(
                    _make_stdlib_styled_box(
                        shape_id, "AccentBar", card["bar_box"], [""],
                        font_pt=8.0, latin_font=lat_font, cjk_font=cjk_font,
                        text_scheme=palette["body_text_scheme"],
                        fill_cfg=card.get("bar_fill") or palette["accent_bar_1"],
                    )
                )
                shape_id += 1
            sp_tree.append(
                _make_stdlib_styled_box(
                    shape_id, card.get("name", "Card"), card["box"], card["lines"],
                    font_pt=card["font_pt"], latin_font=lat_font, cjk_font=cjk_font,
                    text_scheme=card.get("text_scheme") or palette["body_text_scheme"],
                    fill_cfg=card.get("fill_cfg"),
                    border_cfg=card.get("border_cfg"),
                    bold=bool(card.get("bold", False)),
                    leadin_scheme=card.get("leadin_scheme"),
                    align=card.get("align"),
                )
            )
            shape_id += 1

        # 5. Main body bullets (use body placeholder when appropriate)
        b_spec = spec.get("body_spec")
        if b_spec and b_spec.get("lines"):
            if b_spec.get("use_placeholder"):
                sp_tree.append(
                    _make_stdlib_placeholder_sp(
                        shape_id,
                        ph_type=b_spec["ph_type"],
                        ph_idx=b_spec["ph_idx"],
                        paragraphs=b_spec["lines"],
                        font_pt=b_spec["font_pt"],
                        latin_font=lat_font,
                        cjk_font=cjk_font,
                        text_scheme=palette["body_text_scheme"],
                        box_override=b_spec.get("box"),
                        leadin_scheme=palette["leadin_scheme"],
                        bullet_char="•",
                    )
                )
            else:
                sp_tree.append(
                    _make_stdlib_styled_box(
                        shape_id, "BodyBox", b_spec["box"], b_spec["lines"],
                        font_pt=b_spec["font_pt"], latin_font=lat_font, cjk_font=cjk_font,
                        text_scheme=palette["body_text_scheme"],
                        leadin_scheme=palette["leadin_scheme"],
                        bullet_char="•",
                    )
                )
            shape_id += 1

        # 6. Native tables
        for tbl_spec in spec.get("tables", []):
            sp_tree.append(
                _make_stdlib_table(
                    shape_id,
                    box=tbl_spec["box"],
                    headers=tbl_spec["headers"],
                    rows=tbl_spec["rows"],
                    font_pt=tbl_spec["font_pt"],
                    latin_font=lat_font,
                    cjk_font=cjk_font,
                    palette=palette,
                    highlight_row=tbl_spec.get("highlight_row"),
                )
            )
            shape_id += 1

        # 7. Aspect-locked images + captions
        for fig_spec in spec.get("figures", []):
            img_path = Path(fig_spec["image_path"])
            if img_path.exists():
                ext = img_path.suffix.lower() or ".png"
                while f"ppt/media/adapt_img_{media_counter}{ext}" in existing_media:
                    media_counter += 1
                media_part = f"ppt/media/adapt_img_{media_counter}{ext}"
                existing_media.add(media_part)
                media_counter += 1
                parts[media_part] = img_path.read_bytes()
                r_id = f"rId{s_rid_num}"
                s_rid_num += 1
                slide_rels.append((r_id, RELTYPE_IMAGE, posixpath.relpath(media_part, "ppt/slides")))
                sp_tree.append(_make_stdlib_pic(shape_id, r_id, fig_spec["box"], name=fig_spec.get("id", "Figure")))
                shape_id += 1
            if fig_spec.get("caption") and fig_spec.get("caption_box"):
                sp_tree.append(
                    _make_stdlib_styled_box(
                        shape_id, "FigCaption", fig_spec["caption_box"], [fig_spec["caption"]],
                        font_pt=fig_spec.get("caption_pt", 11.0), latin_font=lat_font, cjk_font=cjk_font,
                        text_scheme=palette["muted_scheme"], align="ctr",
                    )
                )
                shape_id += 1

        # 8. Takeaway strip
        tk = spec.get("takeaway_spec")
        if tk:
            if tk.get("bar_box"):
                sp_tree.append(
                    _make_stdlib_styled_box(
                        shape_id, "TakeawayBar", tk["bar_box"], [""],
                        font_pt=8.0, latin_font=lat_font, cjk_font=cjk_font,
                        text_scheme=palette["body_text_scheme"],
                        fill_cfg=palette["accent_bar_2"],
                    )
                )
                shape_id += 1
            sp_tree.append(
                _make_stdlib_styled_box(
                    shape_id, "TakeawayBox", tk["box"], [tk["text"]],
                    font_pt=tk["font_pt"], latin_font=lat_font, cjk_font=cjk_font,
                    text_scheme=palette["body_text_scheme"],
                    fill_cfg=palette["card_fill_alt"],
                    leadin_scheme=palette["leadin_scheme"],
                )
            )
            shape_id += 1

        # 9. Footer & Slide Number placeholders (content slides)
        if spec.get("footer_ph") is not None and spec.get("footer_text"):
            fph = spec["footer_ph"]
            sp_tree.append(
                _make_stdlib_placeholder_sp(
                    shape_id, "ftr", fph["idx"], [spec["footer_text"]],
                    font_pt=10.0, latin_font=lat_font, cjk_font=cjk_font,
                    text_scheme=palette["muted_scheme"],
                )
            )
            shape_id += 1
        if spec.get("sldnum_ph") is not None:
            nph = spec["sldnum_ph"]
            sp_tree.append(
                _make_stdlib_placeholder_sp(
                    shape_id, "sldNum", nph["idx"], [str(s_idx)],
                    font_pt=10.0, latin_font=lat_font, cjk_font=cjk_font,
                    text_scheme=palette["muted_scheme"],
                    is_slidenum=True,
                )
            )
            shape_id += 1

        # 10. Speaker notes
        notes_text = (spec.get("notes") or "").strip()
        if notes_text:
            notes_part = f"ppt/notesSlides/notesSlide{s_idx}.xml"
            parts[notes_part] = _make_stdlib_notes_xml(notes_text)
            n_rels_list = [("rId1", RELTYPE_SLIDE, posixpath.relpath(slide_part, "ppt/notesSlides"))]
            if existing_notes_master:
                n_rels_list.append(("rId2", RELTYPE_NOTES_MASTER, posixpath.relpath(existing_notes_master, "ppt/notesSlides")))
            parts[_rels_path_for(notes_part)] = _make_rels_xml(n_rels_list)
            nr_id = f"rId{s_rid_num}"
            s_rid_num += 1
            slide_rels.append((nr_id, RELTYPE_NOTES, posixpath.relpath(notes_part, "ppt/slides")))
            ET.SubElement(
                ct_root,
                f"{{{CT_NS}}}Override",
                {"PartName": "/" + notes_part, "ContentType": "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"},
            )

        parts[slide_part] = _et_xml_bytes(sld_root)
        parts[_rels_path_for(slide_part)] = _make_rels_xml(slide_rels)

        # Register slide in presentation.xml + rels + Content_Types
        p_rid = _next_pres_rid()
        ET.SubElement(pres_rels_root, f"{{{REL_NS}}}Relationship", {"Id": p_rid, "Type": RELTYPE_SLIDE, "Target": f"slides/slide{s_idx}.xml"})
        ET.SubElement(sld_id_lst, f"{{{P_NS}}}sldId", {"id": str(255 + s_idx), f"{{{R_NS}}}id": p_rid})
        ET.SubElement(
            ct_root,
            f"{{{CT_NS}}}Override",
            {"PartName": "/" + slide_part, "ContentType": "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"},
        )

    parts[pres_path] = _et_xml_bytes(pres_root)
    parts[pres_rels_path] = _serialize_rels_root_clean(pres_rels_root)

    # Prune unreachable sample slide parts & clean stale Content_Types overrides
    reachable = _collect_reachable_parts(parts)
    for ov in list(ct_root.findall(f"{{{CT_NS}}}Override")):
        pn = ov.attrib.get("PartName", "").lstrip("/")
        if pn and pn not in reachable:
            ct_root.remove(ov)
    parts["[Content_Types].xml"] = _serialize_ct_root_clean(ct_root)

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for k in sorted(parts.keys()):
            if k in reachable or k == "[Content_Types].xml":
                zout.writestr(k, parts[k])
    atomic_write_bytes(out_path, buf.getvalue())


# ---------------------------------------------------------------------------
# Post-Save PPTX Deep Read-Back Auditor (Pure Stdlib)
# ---------------------------------------------------------------------------


def read_back_pptx_detailed(pptx_path: Path) -> Dict[str, Any]:
    """Read back saved PPTX from disk via pure stdlib to audit masters, themes,
    placeholders, boxes, fonts, contrast, images, tables, notes, and cy=0 collapses."""
    result: Dict[str, Any] = {
        "valid_zip": False,
        "opc_ok": False,
        "opc_errors": [],
        "slide_size_in": {},
        "fingerprints": {"masters": {}, "themes": {}},
        "slide_count": 0,
        "slides": [],
    }
    try:
        zf = zipfile.ZipFile(pptx_path, "r")
    except Exception as exc:
        result["opc_errors"].append(f"invalid zip: {exc}")
        return result

    with zf:
        result["valid_zip"] = True
        names = set(zf.namelist())
        # Strict OPC package manifest & root rels verification
        if "[Content_Types].xml" not in names:
            result["opc_errors"].append("missing [Content_Types].xml")
        else:
            try:
                ET.fromstring(zf.read("[Content_Types].xml"))
            except Exception as exc:
                result["opc_errors"].append(f"invalid [Content_Types].xml: {exc}")

        if "_rels/.rels" not in names:
            result["opc_errors"].append("missing _rels/.rels")
        else:
            try:
                root_rels = _read_rels_map(zf, "")
                has_office_doc = any(
                    rt.endswith("/officeDocument") and tgt in names
                    for _, (rt, tgt) in root_rels.items()
                )
                if not has_office_doc:
                    result["opc_errors"].append("_rels/.rels missing valid officeDocument target")
            except Exception as exc:
                result["opc_errors"].append(f"invalid _rels/.rels: {exc}")

        # Verify ALL internal .rels targets exist in zip
        for part_n in sorted(names):
            if part_n.endswith(".rels"):
                src_p = "" if part_n == "_rels/.rels" else posixpath.normpath(posixpath.join(posixpath.dirname(posixpath.dirname(part_n)), posixpath.basename(part_n)[:-5]))
                try:
                    rroot = ET.fromstring(zf.read(part_n))
                    for rel in rroot.findall(f"{{{REL_NS}}}Relationship"):
                        if rel.attrib.get("TargetMode", "").lower() == "external":
                            continue
                        rtgt = rel.attrib.get("Target", "")
                        if not rtgt:
                            continue
                        resolved = rtgt.lstrip("/") if not src_p else _resolve_rel_target(src_p, rtgt)
                        if resolved not in names:
                            result["opc_errors"].append(f"dangling rel in {part_n}: {rtgt} -> {resolved}")
                except Exception as exc:
                    result["opc_errors"].append(f"invalid rels XML {part_n}: {exc}")

        if "ppt/presentation.xml" not in names:
            result["opc_errors"].append("missing ppt/presentation.xml")
            return result

        # Parse masters & themes fingerprints
        contract = parse_template_contract_stdlib(pptx_path)
        result["fingerprints"] = contract["fingerprints"]
        for m_info_r in contract["masters"]:
            mp_r = m_info_r["master_path"]
            if mp_r in result["fingerprints"]["masters"]:
                result["fingerprints"]["masters"][mp_r]["theme_path"] = m_info_r.get("theme_path", "")
        result["slide_size_in"] = contract["slide_size_in"]
        layout_by_path = {lay["layout_path"]: lay for lay in contract["layouts"]}

        pres_path = "ppt/presentation.xml"
        pres_root = ET.fromstring(zf.read(pres_path))
        pres_rels = _read_rels_map(zf, pres_path)

        sld_parts: List[str] = []
        sld_id_lst = pres_root.find(f"{{{P_NS}}}sldIdLst")
        if sld_id_lst is not None:
            for sid in sld_id_lst.findall(f"{{{P_NS}}}sldId"):
                rid = sid.attrib.get(f"{{{R_NS}}}id", "")
                if rid in pres_rels:
                    tgt = pres_rels[rid][1]
                    if tgt in names:
                        sld_parts.append(tgt)
                    else:
                        result["opc_errors"].append(f"missing slide part {tgt}")
                else:
                    result["opc_errors"].append(f"dangling slide rId {rid}")

        result["slide_count"] = len(sld_parts)
        for s_num, s_path in enumerate(sld_parts, start=1):
            s_root = ET.fromstring(zf.read(s_path))
            s_rels = _read_rels_map(zf, s_path)

            # Resolve layout -> master -> theme inheritance chain strictly
            layout_path = ""
            for _, (rt, tgt) in s_rels.items():
                if rt == RELTYPE_LAYOUT:
                    layout_path = tgt
                    if tgt not in names:
                        result["opc_errors"].append(f"slide {s_num} dangling layout {tgt}")
                    break
            if not layout_path:
                result["opc_errors"].append(f"slide {s_num} missing slideLayout relationship")
            lay_info = layout_by_path.get(layout_path) or {}
            if layout_path and not lay_info:
                result["opc_errors"].append(f"slide {s_num} layout {layout_path} not linked to any slideMaster")
            else:
                # Verify layout -> master -> theme chain
                if layout_path:
                    l_rels = _read_rels_map(zf, layout_path)
                    m_tgt = next((tgt for _, (rt, tgt) in l_rels.items() if rt == RELTYPE_MASTER), "")
                    if not m_tgt or m_tgt not in names:
                        result["opc_errors"].append(f"slide {s_num} layout {layout_path} missing valid slideMaster link")
                    else:
                        m_rels = _read_rels_map(zf, m_tgt)
                        t_tgt = next((tgt for _, (rt, tgt) in m_rels.items() if rt == RELTYPE_THEME), "")
                        if not t_tgt or t_tgt not in names:
                            result["opc_errors"].append(f"slide {s_num} master {m_tgt} missing valid theme link")
            ph_by_idx = {p["idx"]: p for p in lay_info.get("placeholders", [])}
            ph_by_type = {p["type"]: p for p in lay_info.get("placeholders", [])}
            master_info = next((m for m in contract["masters"] if m["master_index"] == lay_info.get("master_index", 0)), {})
            theme_colors = (master_info.get("theme") or {}).get("colors") or {}
            clr_map = lay_info.get("clr_map") or master_info.get("clr_map") or {}
            bg_rgb = hex_to_rgb(lay_info.get("effective_bg_hex") or "#FFFFFF")

            sp_tree = s_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
            title_text = ""
            title_box: Optional[Dict[str, float]] = None
            title_from_ph = False
            title_ph_idx: Optional[int] = None
            title_fonts: List[float] = []
            body_fonts: List[float] = []
            all_latin_fonts: Set[str] = set()
            all_ea_fonts: Set[str] = set()
            cy_zero_count = 0
            has_footer_ph = False
            has_sldnum_ph = False
            content_boxes: List[Dict[str, Any]] = []
            images_out: List[Dict[str, Any]] = []
            tables_out: List[Dict[str, Any]] = []
            contrast_checks: List[Dict[str, Any]] = []
            all_texts: List[str] = []
            body_texts: List[str] = []
            slide_show_master_sp = s_root.attrib.get("showMasterSp", "1") != "0"

            if sp_tree is not None:
                for sp in sp_tree.findall(f"{{{P_NS}}}sp"):
                    ph = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
                    has_explicit_idx = (ph is not None) and (ph.attrib.get("idx") is not None)
                    ptype = ph.attrib.get("type", "obj") if ph is not None else ""
                    pidx = int(ph.attrib.get("idx", "0")) if (ph is not None and str(ph.attrib.get("idx", "")).isdigit()) else (0 if ph is not None else None)
                    c_nv = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr")
                    sname = c_nv.attrib.get("name", "") if c_nv is not None else ""

                    # Check raw xfrm for cy=0 collapse (NEVER inherit geometry for an explicit cy=0 xfrm!)
                    xfrm = sp.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
                    x, y, w, h = _et_xfrm_inches(sp)
                    is_collapsed_xfrm = xfrm is not None and (w is None or h is None or w <= 0.001 or h <= 0.001)
                    if is_collapsed_xfrm:
                        cy_zero_count += 1
                    box = {"left": x, "top": y, "width": w, "height": h} if (x is not None and w is not None and w > 0.001 and h > 0.001) else None
                    # Inherit geometry from layout strictly: explicit idx must match ph_by_idx!
                    if box is None and ph is not None and xfrm is None:
                        inherited = ph_by_idx.get(pidx) if has_explicit_idx else (ph_by_idx.get(pidx) or ph_by_type.get(ptype))
                        if inherited and inherited.get("box_in"):
                            box = dict(inherited["box_in"])

                    txt = _extract_all_text_et(sp)
                    if txt:
                        all_texts.append(txt)
                        if ptype not in ("title", "ctrTitle", "ftr", "sldNum", "dt") and sname not in ("TitleBox", "Eyebrow", "AccentBar", "TakeawayBar"):
                            body_texts.append(txt)

                    if ph is not None and ptype == "ftr":
                        has_footer_ph = True
                    if ph is not None and ptype == "sldNum":
                        has_sldnum_ph = True

                    # Shape fill for effective contrast background
                    sp_fill_rgb = bg_rgb
                    sp_sf = sp.find(f"{{{P_NS}}}spPr/{{{A_NS}}}solidFill")
                    if sp_sf is not None:
                        hx = _resolve_color_el_hex(sp_sf, theme_colors, clr_map)
                        if hx:
                            sp_fill_rgb = hex_to_rgb(hx, bg_rgb)

                    # Inspect runs
                    for r in sp.findall(f".//{{{A_NS}}}r"):
                        rpr = r.find(f"{{{A_NS}}}rPr")
                        rt = "".join(t.text for t in r.findall(f"{{{A_NS}}}t") if t.text).strip()
                        if not rt:
                            continue
                        sz_pt = None
                        if rpr is not None:
                            if "sz" in rpr.attrib:
                                try:
                                    sz_pt = int(rpr.attrib["sz"]) / 100.0
                                except ValueError:
                                    pass
                            lt = rpr.find(f"{{{A_NS}}}latin")
                            ea = rpr.find(f"{{{A_NS}}}ea")
                            if lt is not None and lt.attrib.get("typeface"):
                                all_latin_fonts.add(lt.attrib["typeface"])
                            if ea is not None and ea.attrib.get("typeface"):
                                all_ea_fonts.add(ea.attrib["typeface"])
                            rsf = rpr.find(f"{{{A_NS}}}solidFill")
                            if rsf is not None:
                                fg_hx = _resolve_color_el_hex(rsf, theme_colors, clr_map)
                                if fg_hx:
                                    cr = contrast_ratio(hex_to_rgb(fg_hx), sp_fill_rgb)
                                    is_bold = rpr.attrib.get("b") == "1"
                                    eff_sz = sz_pt or 14.0
                                    # WCAG 2.1 Large Text: >= 18pt regular OR >= 14pt bold
                                    is_large = (eff_sz >= 18.0) or (is_bold and eff_sz >= 14.0)
                                    contrast_checks.append(
                                        {
                                            "shape": sname or ptype,
                                            "contrast_raw": cr,
                                            "contrast": round(cr, 2),
                                            "min_req": 3.0 if is_large else 4.5,
                                            "fg_hex": fg_hx,
                                            "bg_hex": rgb_to_hex(sp_fill_rgb),
                                        }
                                    )
                        if sz_pt is not None:
                            if ptype in ("title", "ctrTitle") or sname == "TitleBox":
                                title_fonts.append(sz_pt)
                            elif ptype not in ("ftr", "sldNum", "dt") and sname not in ("FigCaption", "Eyebrow", "AccentBar", "TakeawayBar"):
                                body_fonts.append(sz_pt)

                    if ptype in ("title", "ctrTitle") or (sname == "TitleBox" and not title_text):
                        if txt:
                            title_text = txt.replace("\n", " ")
                            title_box = box
                            # Strict placeholder binding: explicit idx (e.g. idx=999) MUST exist in layout ph_by_idx!
                            if not lay_info or ph is None:
                                matched_lay_ph = False
                            elif has_explicit_idx:
                                matched_lay_ph = pidx in ph_by_idx
                            else:
                                matched_lay_ph = (pidx in ph_by_idx) or (ptype in ph_by_type)
                            title_from_ph = matched_lay_ph
                            title_ph_idx = pidx
                    elif box is not None and ptype not in ("ftr", "sldNum", "dt") and sname not in ("AccentBar", "TakeawayBar"):
                        content_boxes.append({"name": sname or ptype, "box_in": box, "has_text": bool(txt)})

                # Images
                for pic in sp_tree.findall(f"{{{P_NS}}}pic"):
                    x, y, w, h = _et_xfrm_inches(pic)
                    if w is None or h is None or w <= 0.001 or h <= 0.001:
                        cy_zero_count += 1
                    blip = pic.find(f".//{{{A_NS}}}blip")
                    rid = blip.attrib.get(f"{{{R_NS}}}embed", "") if blip is not None else ""
                    w_px, h_px = 0, 0
                    distortion = 0.0
                    img_sha = ""
                    if rid in s_rels and s_rels[rid][1] in names:
                        img_raw = zf.read(s_rels[rid][1])
                        img_sha = sha256_bytes(img_raw)
                        w_px, h_px = read_image_size_bytes(img_raw)
                        if w_px <= 0 or h_px <= 0:
                            result["opc_errors"].append(f"slide {s_num} corrupt/unreadable image header for rId {rid}")
                        elif w and h and w > 0.001 and h > 0.001:
                            nat_ar = w_px / h_px
                            ren_ar = w / h
                            distortion = abs(ren_ar - nat_ar) / max(1e-6, nat_ar)
                        else:
                            distortion = 1.0
                    else:
                        result["opc_errors"].append(f"slide {s_num} broken image rId {rid}")
                    c_nv = pic.find(f"{{{P_NS}}}nvPicPr/{{{P_NS}}}cNvPr")
                    pname = c_nv.attrib.get("name", "pic") if c_nv is not None else "pic"
                    ibox = {"left": x or 0.0, "top": y or 0.0, "width": w or 0.0, "height": h or 0.0}
                    images_out.append(
                        {
                            "name": pname,
                            "sha256": img_sha,
                            "box_in": ibox,
                            "native_px": [w_px, h_px],
                            "aspect_distortion": round(distortion, 4),
                        }
                    )
                    if w and h:
                        content_boxes.append({"name": f"pic:{pname}", "box_in": ibox, "is_image": True})

                # Tables
                for gf in sp_tree.findall(f"{{{P_NS}}}graphicFrame"):
                    tbl = gf.find(f".//{{{A_NS}}}tbl")
                    if tbl is None:
                        continue
                    x, y, w, h = _et_xfrm_inches(gf)
                    if w is None or h is None or w <= 0.001 or h <= 0.001:
                        cy_zero_count += 1
                    t_rows: List[List[str]] = []
                    for r_idx, tr in enumerate(tbl.findall(f"{{{A_NS}}}tr")):
                        row_vals = []
                        for tc in tr.findall(f"{{{A_NS}}}tc"):
                            cell_txt = _extract_cell_text_clean(tc)
                            row_vals.append(cell_txt)
                            tc_bg = bg_rgb
                            tc_sf = tc.find(f"{{{A_NS}}}tcPr/{{{A_NS}}}solidFill")
                            if tc_sf is not None:
                                hx = _resolve_color_el_hex(tc_sf, theme_colors, clr_map)
                                if hx:
                                    tc_bg = hex_to_rgb(hx, bg_rgb)
                            if cell_txt:
                                rpr = tc.find(f".//{{{A_NS}}}rPr")
                                if rpr is not None:
                                    rsf = rpr.find(f"{{{A_NS}}}solidFill")
                                    if rsf is not None:
                                        fg_hx = _resolve_color_el_hex(rsf, theme_colors, clr_map)
                                        if fg_hx:
                                            cr = contrast_ratio(hex_to_rgb(fg_hx), tc_bg)
                                            sz_val = int(rpr.attrib.get("sz", "1300")) / 100.0 if str(rpr.attrib.get("sz", "")).isdigit() else 13.0
                                            is_bold = rpr.attrib.get("b") == "1"
                                            is_large = (sz_val >= 18.0) or (is_bold and sz_val >= 14.0)
                                            contrast_checks.append(
                                                {
                                                    "shape": f"table_r{r_idx}",
                                                    "contrast_raw": cr,
                                                    "contrast": round(cr, 2),
                                                    "min_req": 3.0 if is_large else 4.5,
                                                    "fg_hex": fg_hx,
                                                    "bg_hex": rgb_to_hex(tc_bg),
                                                }
                                            )
                        t_rows.append(row_vals)
                    tbox = {"left": x or 0.0, "top": y or 0.0, "width": w or 0.0, "height": h or 0.0}
                    tables_out.append({"box_in": tbox, "rows": t_rows, "row_count": len(t_rows), "col_count": len(t_rows[0]) if t_rows else 0})
                    if w and h:
                        content_boxes.append({"name": "table", "box_in": tbox, "is_table": True})

            # Notes
            notes_text = ""
            for _, (rt, tgt) in s_rels.items():
                if rt == RELTYPE_NOTES and tgt in names:
                    try:
                        nr = ET.fromstring(zf.read(tgt))
                        n_parts = []
                        for sp in nr.findall(f".//{{{P_NS}}}sp"):
                            ph = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
                            if ph is not None and ph.attrib.get("type", "") in ("sldImg", "sldNum", "hdr", "ftr", "dt"):
                                continue
                            txt = _extract_all_text_et(sp)
                            if txt:
                                n_parts.append(txt)
                        notes_text = "\n".join(n_parts).strip()
                    except Exception:
                        pass
                    break

            # Master decoration clearance check (skip master decorations if showMasterSp="0" on slide!)
            deco_collisions: List[Dict[str, Any]] = []
            raw_decos = lay_info.get("decorations") or []
            decos = [d for d in raw_decos if slide_show_master_sp or not str(d.get("source_layer", "")).startswith("master:")]
            check_boxes = list(content_boxes)
            if title_box:
                check_boxes.append({"name": "title", "box_in": title_box})
            for cb in check_boxes:
                for deco in decos:
                    area = _box_intersection_area(cb["box_in"], deco["box_in"])
                    if area > 0.001:
                        deco_collisions.append(
                            {
                                "shape": cb["name"],
                                "decoration": deco["name"],
                                "zone": deco["zone"],
                                "overlap_sq_in": round(area, 4),
                            }
                        )

            # Out-of-bounds check
            sw = result["slide_size_in"].get("width", 13.333)
            sh = result["slide_size_in"].get("height", 7.5)
            oob: List[str] = []
            for cb in check_boxes:
                b = cb["box_in"]
                if b["left"] < -0.05 or b["top"] < -0.05 or (b["left"] + b["width"]) > sw + 0.08 or (b["top"] + b["height"]) > sh + 0.08:
                    oob.append(cb["name"])

            result["slides"].append(
                {
                    "slide_index": s_num,
                    "layout_path": layout_path,
                    "layout_name": lay_info.get("name", ""),
                    "layout_kind": lay_info.get("kind", ""),
                    "title": title_text,
                    "title_box_in": title_box,
                    "title_from_placeholder": title_from_ph,
                    "title_placeholder_idx": title_ph_idx,
                    "title_font_pt": min(title_fonts) if title_fonts else None,
                    "min_body_font_pt": min(body_fonts) if body_fonts else None,
                    "latin_fonts": sorted(all_latin_fonts),
                    "ea_fonts": sorted(all_ea_fonts),
                    "cy_zero_count": cy_zero_count,
                    "has_footer_placeholder": has_footer_ph,
                    "has_sldnum_placeholder": has_sldnum_ph,
                    "images": images_out,
                    "tables": tables_out,
                    "notes": notes_text,
                    "body_text": "\n".join(body_texts),
                    "all_text": "\n".join(all_texts),
                    "contrast_checks": contrast_checks,
                    "min_contrast": min((c["contrast"] for c in contrast_checks), default=None),
                    "decoration_collisions": deco_collisions,
                    "out_of_bounds_shapes": oob,
                }
            )

        result["opc_ok"] = len(result["opc_errors"]) == 0
    return result


# ---------------------------------------------------------------------------
# Output Contract Parsing & Strict JSON Schema Validation
# ---------------------------------------------------------------------------


def sanitize_rel_output_path(raw: str, default_name: str = "") -> str:
    """Normalize a relative output path inside /app/output; preserve Unicode & multi-dot names; block escapes."""
    s = str(raw or "").strip().replace("\\", "/")
    if not s:
        return default_name
    # Explicitly reject paths clearly pointing to /input or /app/work
    if s.startswith(("/input/", "input/", "/app/work/", "app/work/")):
        return default_name
    for prefix in ("/app/output/", "app/output/", "./output/", "output/", "./"):
        if s.startswith(prefix):
            s = s[len(prefix) :]
            break
    if s.startswith("/"):
        return default_name
    norm = posixpath.normpath(s)
    if norm in ("", ".", "..") or norm.startswith("../") or "/../" in norm:
        return default_name
    return norm


def parse_output_contract(case_data: Dict[str, Any], task_text: str) -> Dict[str, Any]:
    """Extract output_contract, required paths, JSON schema, and slide/duration constraints."""
    oc = case_data.get("output_contract") or case_data.get("output_schema") or {}
    schema = oc.get("result_schema") or oc.get("schema") or (oc if isinstance(oc, dict) and "properties" in oc else {})
    props = schema.get("properties") if isinstance(schema, dict) else {}
    required_fields = list(schema.get("required") or []) if isinstance(schema, dict) else []
    additional_allowed = schema.get("additionalProperties", True) if isinstance(schema, dict) else True

    status_enum: List[str] = []
    if isinstance(props, dict) and isinstance(props.get("status"), dict):
        if isinstance(props["status"].get("enum"), list):
            status_enum = [str(x) for x in props["status"]["enum"]]

    pptx_rel = "presentation.pptx"
    pdf_rel = "presentation.pdf"
    previews_rel = "previews"
    explicit_pptx = False
    explicit_pdf = False

    candidates: List[str] = []
    if isinstance(oc, dict):
        for k in ("pptx_path", "presentation_path", "deck_path", "output_pptx", "deliverable_pptx"):
            if isinstance(oc.get(k), str) and oc[k].strip():
                clean = sanitize_rel_output_path(oc[k])
                if clean:
                    pptx_rel = clean
                    explicit_pptx = True
        for k in ("pdf_path", "preview_pdf", "output_pdf", "render_pdf"):
            if isinstance(oc.get(k), str) and oc[k].strip():
                clean = sanitize_rel_output_path(oc[k])
                if clean:
                    pdf_rel = clean
                    explicit_pdf = True
        for k in ("previews_dir", "png_dir"):
            if isinstance(oc.get(k), str) and oc[k].strip():
                clean = sanitize_rel_output_path(oc[k])
                if clean:
                    previews_rel = clean
        for req_f in oc.get("required_files") or oc.get("expected_files") or []:
            if isinstance(req_f, str):
                candidates.append(req_f)
            elif isinstance(req_f, dict) and isinstance(req_f.get("path"), str):
                candidates.append(req_f["path"])

    # Only scan task_text lines with EXPLICIT output context (never misread "Read /input/paper.pdf" as output!)
    out_ctx_re = re.compile(
        r"(?:/app/output/|output/|save(?:\s+[\w\-]+){0,4}\s+(?:to|as|at|into)|write(?:\s+[\w\-]+){0,4}\s+(?:to|as|at|into)|"
        r"export(?:\s+[\w\-]+){0,4}\s+(?:to|as|at|into)|output(?:\s+[\w\-]+){0,4}\s+(?:to|as|at)|"
        r"deliver(?:able)?|generate(?:\s+[\w\-]+){0,4}\s+(?:at|as|to)|输出|保存|导出|交付|生成)",
        re.IGNORECASE,
    )
    path_tok_re = re.compile(r"(?:/app/output/|output/)?([^\s\"'`<>|*?()\[\],;；。]+\.(?:pptx|pdf))", re.IGNORECASE)
    for line in (task_text or "").splitlines():
        if not out_ctx_re.search(line):
            continue
        for m in path_tok_re.finditer(line):
            raw_cand = m.group(0)
            if raw_cand.startswith(("/input/", "input/")):
                continue
            cand = m.group(1)
            if "template" not in cand.lower() and "source" not in cand.lower():
                candidates.append(cand)

    for c in candidates:
        clean = sanitize_rel_output_path(c)
        if not clean:
            continue
        if clean.lower().endswith(".pptx") and not explicit_pptx:
            pptx_rel = clean
            explicit_pptx = True
        elif clean.lower().endswith(".pdf") and not explicit_pdf:
            pdf_rel = clean
            explicit_pdf = True

    # Slide count & duration constraints from case_data + task_text (comprehensive EN & ZH patterns)
    constraints = case_data.get("constraints") or {}
    min_slides = constraints.get("min_slides")
    max_slides = constraints.get("max_slides")
    exact_slides = constraints.get("slide_count") or constraints.get("exact_slides")
    target_seconds = constraints.get("duration_seconds") or constraints.get("target_seconds")
    if target_seconds is None and constraints.get("duration_minutes") is not None:
        target_seconds = int(round(float(constraints["duration_minutes"]) * 60))

    combined = task_text or ""
    if exact_slides is None and max_slides is None:
        m_rng = re.search(r"(\d{1,2})\s*[-–~到至]\s*(\d{1,2})\s*(?:slides?|pages?|页)", combined, re.IGNORECASE)
        m_max = re.search(r"(?:no more than|at most|up to|不要超过|不超过|最多)\s*(\d{1,2})\s*(?:slides?|pages?|页)", combined, re.IGNORECASE)
        m_min = re.search(r"(?:at least|不少于|至少)\s*(\d{1,2})\s*(?:slides?|pages?|页)", combined, re.IGNORECASE)
        m_exact = re.search(
            r"(?:(?:exactly|恰好|正好)\s*(\d{1,2})\s*(?:slides?|pages?|页)|"
            r"\b(?:a|an)\s+(\d{1,2})[- ]slide\s+(?:presentation|deck|talk)|"
            r"(?:请用|使用|共|制作|做)\s*(\d{1,2})\s*页)",
            combined,
            re.IGNORECASE,
        )
        if m_rng:
            min_slides = int(m_rng.group(1))
            max_slides = int(m_rng.group(2))
        else:
            if m_max:
                max_slides = int(m_max.group(1))
            if m_min:
                min_slides = int(m_min.group(1))
            if m_exact and max_slides is None and min_slides is None:
                val_ex = next(g for g in m_exact.groups() if g is not None)
                exact_slides = int(val_ex)

    if target_seconds is None:
        m_sec = re.search(r"(\d{2,4})\s*[- ]?(?:seconds?|secs?|秒)", combined, re.IGNORECASE)
        m_min_t = re.search(r"(\d{1,2}(?:\.\d+)?)\s*[- ]?(?:minutes?|mins?|分钟)", combined, re.IGNORECASE)
        if m_sec:
            target_seconds = int(m_sec.group(1))
        elif m_min_t:
            target_seconds = int(round(float(m_min_t.group(1)) * 60))

    # Detect whether task/case explicitly mandates a target template (including nested inputs/files/materials!)
    tpl_keys = ("target_template", "template", "template_path", "style_template", "target_template_path")
    has_case_tpl_decl = any(case_data.get(k) for k in tpl_keys)
    if not has_case_tpl_decl:
        for container_k in ("inputs", "files", "materials", "artifacts"):
            cont = case_data.get(container_k)
            if isinstance(cont, dict):
                if any(cont.get(k) for k in tpl_keys):
                    has_case_tpl_decl = True
                    break
            elif isinstance(cont, list):
                for item in cont:
                    if isinstance(item, dict):
                        rl = str(item.get("role") or item.get("type") or item.get("kind") or "").lower()
                        if rl in ("target_template", "template", "style_template") and (item.get("path") or item.get("file") or item.get("name")):
                            has_case_tpl_decl = True
                            break
                if has_case_tpl_decl:
                    break

    requires_tpl = bool(
        has_case_tpl_decl
        or bool(re.search(r"(?:specified|target|provided|required|official|conference)\s+template|using\s+the\s+[A-Za-z0-9_\- ]{0,24}template|必须使用.*模板|指定模板|套用.*模板", combined, re.IGNORECASE))
    )

    declared_required_files: List[str] = []
    if isinstance(oc, dict):
        for req_f in oc.get("required_files") or oc.get("expected_files") or []:
            raw_rf = req_f if isinstance(req_f, str) else (req_f.get("path") if isinstance(req_f, dict) else "")
            clean_rf = sanitize_rel_output_path(raw_rf)
            if clean_rf:
                declared_required_files.append(clean_rf)

    return {
        "raw_contract": oc,
        "schema": schema if isinstance(schema, dict) else {},
        "required_fields": required_fields,
        "required_files": list(dict.fromkeys(declared_required_files)),
        "additional_properties": additional_allowed,
        "status_enum": status_enum,
        "pptx_rel": pptx_rel,
        "pdf_rel": pdf_rel,
        "previews_rel": previews_rel,
        "requires_target_template": requires_tpl,
        "constraints": {
            "min_slides": int(min_slides) if min_slides is not None else None,
            "max_slides": int(max_slides) if max_slides is not None else None,
            "exact_slides": int(exact_slides) if exact_slides is not None else None,
            "target_seconds": int(target_seconds) if target_seconds is not None else None,
            "audience": str(constraints.get("audience") or case_data.get("audience") or ""),
            "language": str(constraints.get("language") or case_data.get("language") or ""),
        },
    }


_KNOWN_NON_POSITIVE_STATUSES = {
    "partial", "incomplete", "blocked", "failed", "error", "warn", "warning",
    "degraded", "needs_review", "in_progress", "pending", "aborted", "timeout",
}


def map_contract_status(internal_status: str, allowed_values: Sequence[str]) -> str:
    if not allowed_values:
        return internal_status
    if internal_status in allowed_values:
        return internal_status
    mapping = {
        "completed": ["ok", "success", "done", "passed", "complete"],
        "partial": ["incomplete", "warn", "warning", "degraded", "needs_review", "failed", "error"],
        "incomplete": ["partial", "in_progress", "pending", "failed", "error"],
        "blocked": ["failed", "error", "incomplete", "partial"],
        "failed": ["error", "incomplete", "blocked", "partial"],
    }
    for cand in mapping.get(internal_status, []):
        if cand in allowed_values:
            return cand
    # Never map a non-completed status to a positive OR unknown enum token!
    if internal_status != "completed":
        for v in allowed_values:
            if str(v).lower() in _KNOWN_NON_POSITIVE_STATUSES:
                return str(v)
        return internal_status
    return str(allowed_values[0])


def _json_strict_equal(a: Any, b: Any) -> bool:
    if isinstance(a, bool) != isinstance(b, bool):
        return False
    return a == b


def validate_schema_value(field_name: str, val: Any, schema: Dict[str, Any]) -> List[str]:
    errs: List[str] = []
    if not isinstance(schema, dict):
        return errs
    if "const" in schema and not _json_strict_equal(val, schema["const"]):
        errs.append(f"{field_name}: must equal const {schema['const']!r}, got {val!r}")
    if "enum" in schema and not any(_json_strict_equal(val, e) for e in schema["enum"]):
        errs.append(f"{field_name}: value {val!r} not in enum {schema['enum']!r}")
    expected_t = schema.get("type")
    if expected_t:
        types = expected_t if isinstance(expected_t, list) else [expected_t]
        ok_t = False
        for t in types:
            if t == "string" and isinstance(val, str):
                ok_t = True
            elif t == "integer" and not isinstance(val, bool) and (isinstance(val, int) or (isinstance(val, float) and val.is_integer())):
                ok_t = True
            elif t == "number" and isinstance(val, (int, float)) and not isinstance(val, bool):
                ok_t = True
            elif t == "boolean" and isinstance(val, bool):
                ok_t = True
            elif t == "array" and isinstance(val, list):
                ok_t = True
            elif t == "object" and isinstance(val, dict):
                ok_t = True
            elif t == "null" and val is None:
                ok_t = True
        if not ok_t:
            errs.append(f"{field_name}: expected type {expected_t}, got {type(val).__name__}")
            return errs
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        if "minimum" in schema and val < schema["minimum"]:
            errs.append(f"{field_name}: {val} < minimum {schema['minimum']}")
        if "maximum" in schema and val > schema["maximum"]:
            errs.append(f"{field_name}: {val} > maximum {schema['maximum']}")
    if isinstance(val, str):
        if "minLength" in schema and len(val) < int(schema["minLength"]):
            errs.append(f"{field_name}: len({len(val)}) < minLength {schema['minLength']}")
        if "maxLength" in schema and len(val) > int(schema["maxLength"]):
            errs.append(f"{field_name}: len({len(val)}) > maxLength {schema['maxLength']}")
    if isinstance(val, list):
        if "minItems" in schema and len(val) < int(schema["minItems"]):
            errs.append(f"{field_name}: len({len(val)}) < minItems {schema['minItems']}")
        if "maxItems" in schema and len(val) > int(schema["maxItems"]):
            errs.append(f"{field_name}: len({len(val)}) > maxItems {schema['maxItems']}")
    if isinstance(val, dict):
        for req in schema.get("required") or []:
            if req not in val:
                errs.append(f"{field_name}.{req}: missing required field")
        props = schema.get("properties") or {}
        if schema.get("additionalProperties") is False:
            for k in val:
                if k not in props:
                    errs.append(f"{field_name}.{k}: additionalProperty not allowed")
        for k, sub_s in props.items():
            if k in val:
                errs.extend(validate_schema_value(f"{field_name}.{k}", val[k], sub_s))
    elif isinstance(val, list) and isinstance(schema.get("items"), dict):
        for idx, item in enumerate(val):
            errs.extend(validate_schema_value(f"{field_name}[{idx}]", item, schema["items"]))
    return errs


def _prune_nested_additional(val: Any, schema: Dict[str, Any]) -> Any:
    """Recursively prune disallowed additionalProperties on nested objects for schema compliance."""
    if not isinstance(schema, dict):
        return val
    if isinstance(val, dict):
        props = schema.get("properties") or {}
        out = {}
        for k, v in val.items():
            if schema.get("additionalProperties") is False and k not in props:
                continue
            out[k] = _prune_nested_additional(v, props.get(k, {})) if k in props else v
        return out
    if isinstance(val, list) and isinstance(schema.get("items"), dict):
        return [_prune_nested_additional(item, schema["items"]) for item in val]
    return val


def serialize_contract_result(
    full_payload: Dict[str, Any],
    contract_info: Dict[str, Any],
    output_dir: Path,
    work_dir: Optional[Path] = None,
) -> Tuple[Dict[str, Any], List[str]]:
    """Build contract-compliant result.json; merge optional work/result_extra.json safely
    (protecting core keys), handle nested additionalProperties:false, nullable required fields,
    and spill extra diagnostics to audit.json."""
    schema = contract_info.get("schema") or {}
    props = schema.get("properties") if isinstance(schema, dict) else {}
    addl = contract_info.get("additional_properties", True)

    payload = dict(full_payload)
    # Optional Agent-supplied extra contract fields from /app/work/result_extra.json
    wdir = work_dir or default_paths()["work_dir"]
    extra_p = wdir / "result_extra.json"
    protected_keys = {"case_id", "status", "pptx_path", "pdf_path", "slide_count", "artifacts"}
    if extra_p.exists():
        try:
            extra_obj = read_json(extra_p, {})
            if isinstance(extra_obj, dict):
                for ek, ev in extra_obj.items():
                    if ek not in protected_keys:
                        payload[ek] = ev
        except Exception:
            pass

    payload["status"] = map_contract_status(str(payload.get("status") or "incomplete"), contract_info.get("status_enum") or [])

    if isinstance(props, dict) and props:
        for k, pschema in props.items():
            if k not in payload and k in (schema.get("required") or []):
                if "const" in pschema:
                    payload[k] = pschema["const"]
                else:
                    t_spec = pschema.get("type")
                    t_list = t_spec if isinstance(t_spec, list) else ([t_spec] if t_spec else [])
                    if "null" in t_list:
                        payload[k] = None
                    elif "string" in t_list:
                        payload[k] = ""
                    elif "array" in t_list:
                        payload[k] = []
                    elif "object" in t_list:
                        payload[k] = {}
                    elif "boolean" in t_list:
                        payload[k] = False
                    elif "integer" in t_list or "number" in t_list:
                        payload[k] = 0

    if addl is False and isinstance(props, dict) and props:
        extras = {k: v for k, v in payload.items() if k not in props}
        filtered = {k: v for k, v in payload.items() if k in props}
        if extras:
            atomic_write_json(output_dir / "audit.json", {"case_id": payload.get("case_id", ""), "diagnostics": extras})
        payload = filtered

    if schema:
        payload = _prune_nested_additional(payload, schema)

    errs = validate_schema_value("result", payload, schema) if schema else []
    atomic_write_json(output_dir / "result.json", payload)
    return payload, errs
