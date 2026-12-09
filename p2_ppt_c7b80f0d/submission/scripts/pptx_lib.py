#!/usr/bin/env python3
"""Shared utilities for the paper-to-academic-PPT skill.

Not intended to be invoked directly as a CLI step. Used by prepare.py,
build.py, and finish.py for OOXML manipulation, template/master parsing,
font mapping, sentence segmentation, number normalization/derivation,
n-gram overlap, and structured JSON/file I/O.
"""

from __future__ import annotations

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
        # Broad CJK family fallback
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
    If requested font is installed, returns (None, False, True) so theme
    inheritance stays untouched.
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
            metric_ok = (req_low, cand.lower()) in METRIC_COMPATIBLE_PAIRS or idx == 0 and req_low in METRIC_FONT_MAP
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
    # De-hyphenate line breaks like "opti-\nmization"
    text = re.sub(r"([A-Za-z])-\n([a-z])", r"\1\2", text)
    # Collapse single newlines inside paragraphs while preserving blank-line breaks
    text = re.sub(r"[ \t]+\n", "\n", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def segment_sentences(page_text: str) -> List[str]:
    """Segment one PDF page into clean sentences protecting abbreviations & decimals."""
    cleaned = clean_pdf_text(page_text)
    if not cleaned:
        return []

    DOT_PH = "\uE000"
    paragraphs = [p.strip() for p in re.split(r"\n\s*\n", cleaned) if p.strip()]
    sentences: List[str] = []

    for para in paragraphs:
        # Join internal newlines into spaces
        p = re.sub(r"\s*\n\s*", " ", para)
        p = re.sub(r"\s+", " ", p).strip()
        if not p:
            continue

        # Protect dotted abbreviations (e.g., i.e., et al., Fig., Eq., Sec.)
        masked = re.sub(r"\be\.g\.", f"e{DOT_PH}g{DOT_PH}", p, flags=re.IGNORECASE)
        masked = re.sub(r"\bi\.e\.", f"i{DOT_PH}e{DOT_PH}", masked, flags=re.IGNORECASE)
        masked = re.sub(r"\bw\.r\.t\.", f"w{DOT_PH}r{DOT_PH}t{DOT_PH}", masked, flags=re.IGNORECASE)
        masked = re.sub(r"\ba\.k\.a\.", f"a{DOT_PH}k{DOT_PH}a{DOT_PH}", masked, flags=re.IGNORECASE)
        masked = re.sub(r"\bU\.S\.", f"U{DOT_PH}S{DOT_PH}", masked)
        masked = re.sub(r"\bU\.K\.", f"U{DOT_PH}K{DOT_PH}", masked)
        masked = _ABBREV_PATTERN.sub(lambda m: m.group(1) + DOT_PH, masked)
        # Protect decimals and version numbers (3.14, 1.2.3)
        masked = re.sub(r"(\d)\.(\d)", rf"\1{DOT_PH}\2", masked)
        # Protect initials like "A. Smith"
        masked = re.sub(r"\b([A-Z])\.(?=\s+[A-Z])", rf"\1{DOT_PH}", masked)
        # Protect list/section lead numbers like "1. Introduction"
        masked = re.sub(r"^(\d{1,2})\.(?=\s+)", rf"\1{DOT_PH}", masked)

        # Split on Chinese sentence enders or English sentence enders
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
    m = re.match(r"^p(\d+)-s\d+$", (span_id or "").strip())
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
    rec = spans_map.get(span_id)
    if rec is None:
        return {
            "span_id": span_id,
            "source_page": parse_span_source_page(span_id),
            "quote": "",
        }
    return {
        "span_id": span_id,
        "source_page": int(rec["source_page"]),
        "quote": str(rec.get("text", "")),
    }


# ---------------------------------------------------------------------------
# Number Normalization, Extraction & Derivation Verification
# ---------------------------------------------------------------------------

_NUM_TOKEN_RE = re.compile(
    r"(?<![A-Za-z0-9_])"
    r"([+\-−–]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?(?:[eE][+\-]?\d+)?)"
    r"(\s*(?:%|×|x|X|倍|ms|us|μs|ns|s|GB|MB|KB|TB|GHz|MHz|kHz|Hz|mm|cm|km|px|pt|dB|°C|tok/s|tokens/s|M|B|K))?"
    r"(?![A-Za-z0-9_])"
)

_UNIT_CANON = {
    "%": "%",
    "×": "x",
    "x": "x",
    "X": "x",
    "倍": "x",
    "-fold": "x",
    "fold": "x",
    "ms": "ms",
    "us": "us",
    "μs": "us",
    "ns": "ns",
    "s": "s",
    "sec": "s",
    "gb": "gb",
    "mb": "mb",
    "kb": "kb",
    "tb": "tb",
    "ghz": "ghz",
    "mhz": "mhz",
    "khz": "khz",
    "hz": "hz",
    "mm": "mm",
    "cm": "cm",
    "km": "km",
    "px": "px",
    "pt": "pt",
    "db": "db",
    "°c": "c",
    "tok/s": "tok/s",
    "tokens/s": "tok/s",
    "k": "k",
    "m": "m_mag",
    "b": "b_mag",
}

_WHITELIST_CONTEXT_PATTERNS = [
    # Figure / Table / Section / Equation / Page / Slide / Algorithm refs
    re.compile(
        r"(?:Fig(?:ure)?s?\.?|Tab(?:le)?s?\.?|Sec(?:tion)?s?\.?|Eq(?:uation)?s?\.?|"
        r"Alg(?:orithm)?\.?|Appendix|App\.?|Slide|Page|Part|Step|Phase|Stage|Tier|Layer|Level|"
        r"图|表|节|式|章|页|第)\s*\d+(?:\.\d+)*[a-zA-Z]?",
        re.IGNORECASE,
    ),
    # Top-k, k-shot, N-gram, 1D/2D/3D, L1/L2, FP16/INT8/BF16, model names with digits
    re.compile(
        r"\b(?:Top-\d+|top-\d+|\d+-shot|\d+-way|\d+-gram|\d+[Dd]|L[012]|"
        r"(?:FP|BF|INT|NF)\d+|[A-Za-z]+[-_/]?\d+(?:\.\d+)*[A-Za-z]?)\b"
    ),
    # Bracket citations [1], [1, 2], [1-3]
    re.compile(r"\[\s*\d+(?:\s*[,–\-]\s*\d+)*\s*\]"),
    # Years (1900-2099)
    re.compile(r"\b(?:19|20)\d{2}[a-z]?\b"),
    # Span IDs and Fig/Table IDs
    re.compile(r"\bp\d+-s\d+\b"),
    # Leading list ordinals "1. ", "(1)", "1)"
    re.compile(r"(?:^|\n)\s*\(?\d{1,2}[\.\)]\s+"),
]


def normalize_num_str(raw: str) -> str:
    if raw is None:
        return ""
    s = str(raw).strip()
    s = s.replace("\u2212", "-").replace("\u2013", "-").replace("\u2014", "-")
    s = s.replace("\u00a0", " ").replace("\u2009", "").replace("\u202f", "")
    s = s.replace("×", "x").replace("✕", "x").replace("✖", "x")
    s = re.sub(r"\s+", "", s)
    # Remove thousands commas inside digits
    s = re.sub(r"(?<=\d),(?=\d{3}(?:\D|$))", "", s)
    # Strip trailing .0 (e.g. 98.0% -> 98%, 4.0x -> 4x, 10.0 -> 10)
    s = re.sub(r"(\d)\.0+(?=\D|$)", r"\1", s)
    if s.startswith("+"):
        s = s[1:]
    return s


def parse_number_value(raw: str) -> Tuple[Optional[float], str, int]:
    """Parse normalized number string into (float_val, canonical_unit, decimal_places).

    Preserves sign and exact physical/semantic unit (e.g. '%', 'x', 'ms', 's', 'gb', '').
    """
    norm = normalize_num_str(raw)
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
    unit = _UNIT_CANON.get(suffix, _UNIT_CANON.get(suffix.lower(), suffix.lower()))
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
        norm = normalize_num_str(raw)
        val, unit, dec = parse_number_value(norm)
        if val is None:
            continue
        found.append(
            {
                "raw": raw,
                "norm": norm,
                "value": val,
                "unit": unit,
                "decimals": dec,
                "start": m.start(),
                "end": m.end(),
            }
        )
    return found


def numbers_equivalent(raw_a: str, raw_b: str) -> bool:
    """Strict sign- and unit-aware numeric equivalence comparator.

    Rejects unit mismatches (e.g., 98 ms vs 98 s, 98% vs 98 ms) and sign
    mismatches (5 vs -5). Permits same-span percent <-> decimal (98% <-> 0.98)
    and dimensionless <-> multiplier only when unitless on one side.
    """
    va, ua, _ = parse_number_value(raw_a)
    vb, ub, _ = parse_number_value(raw_b)
    if va is None or vb is None:
        return normalize_num_str(raw_a).lower() == normalize_num_str(raw_b).lower()

    # Signs must strictly match (0.0 == -0.0)
    if (va < 0) != (vb < 0) and not (abs(va) < 1e-12 and abs(vb) < 1e-12):
        return False

    # Same unit (including both unitless)
    if ua == ub:
        return math.isclose(va, vb, rel_tol=1e-6, abs_tol=1e-6)

    # Dimensionless vs multiplier ('4.1' vs '4.1x')
    if {ua, ub} == {"", "x"}:
        return math.isclose(va, vb, rel_tol=1e-6, abs_tol=1e-6)

    # Dimensionless vs physical unit? Allow ONLY when one side has NO unit AND the other is NOT '%'
    # Wait: if target declares '20 s' and source says '20 ms', both have units -> rejected above!
    # If target declares '98.1' (table cell '98.1') and source says '98.1%'? Allow plain <-> percent ONLY via decimal OR exact table value with '%' in header.
    # For safety: NEVER allow '%' to match a physical unit like 'ms', and NEVER allow '98 ms' to match '98 s'.
    # Same-span percent <-> decimal equivalence: 98% <-> 0.98 (strictly unitless 0..1!)
    if ua == "%" and ub == "" and 0.0 <= abs(vb) <= 1.0:
        if math.isclose(va, vb * 100.0, rel_tol=1e-4, abs_tol=1e-4):
            return True
    if ub == "%" and ua == "" and 0.0 <= abs(va) <= 1.0:
        if math.isclose(va * 100.0, vb, rel_tol=1e-4, abs_tol=1e-4):
            return True
    # Allow unitless operand/value (e.g. '34.2' from '34.2 tok/s' or derivation input '86.4' from '86.4%')
    # while NEVER allowing conflicting units ('20 s' vs '20 ms', '98%' vs '98 ms') or sign mismatches!
    if ua == "" and ub != "" and math.isclose(va, vb, rel_tol=1e-6, abs_tol=1e-6):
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


def number_matches_text(target_raw: str, source_text: str) -> bool:
    """Check whether target_raw matches any number in source_text with strict unit & sign checks.

    Masks structural references (e.g. 'Table 2', 'Fig. 3', '[2]') in source_text so
    a declared numeric claim '2' cannot falsely match a figure/table/citation number.
    """
    if not target_raw or not source_text:
        return False
    t_val, t_unit, _ = parse_number_value(target_raw)
    if t_val is None:
        return normalize_num_str(target_raw).lower() in normalize_num_str(source_text).lower()

    masked_src = source_text
    for pat in _STRUCTURAL_REF_PATTERNS:
        masked_src = pat.sub(lambda m: " " * len(m.group(0)), masked_src)

    candidates = extract_numbers_from_text(masked_src, apply_whitelist=False)
    for c in candidates:
        if numbers_equivalent(target_raw, c["raw"]):
            return True
    return False


def lookup_table_cell(
    tables_map: Dict[str, Any],
    table_id: str,
    row_spec: Any,
    col_spec: Any,
) -> Tuple[bool, Optional[str], str]:
    """Look up a cell in tables.json by (table_id, row, col).

    Supports 1-based data row index (row=1 is first data row) or row label string,
    and column header name (substring/exact case-insensitive) or 0/1-based index.
    """
    tbl = tables_map.get(table_id)
    if not tbl:
        return False, None, f"Table {table_id} not found in tables.json"
    headers: List[str] = [str(h or "").strip() for h in (tbl.get("headers") or [])]
    rows: List[List[str]] = tbl.get("rows") or []
    if not rows:
        return False, None, f"Table {table_id} has no extracted rows"

    # Resolve column index
    col_idx: Optional[int] = None
    if isinstance(col_spec, int):
        if 0 <= col_spec < (len(headers) or len(rows[0])):
            col_idx = col_spec
        elif 1 <= col_spec <= (len(headers) or len(rows[0])):
            col_idx = col_spec - 1
    else:
        col_s = str(col_spec).strip().lower()
        for idx, h in enumerate(headers):
            if h.lower() == col_s:
                col_idx = idx
                break
        if col_idx is None:
            for idx, h in enumerate(headers):
                if col_s and col_s in h.lower():
                    col_idx = idx
                    break
        if col_idx is None and col_s.isdigit():
            ci = int(col_s)
            if 0 <= ci < len(rows[0]):
                col_idx = ci

    if col_idx is None:
        return False, None, f"Column '{col_spec}' not found in {table_id} headers={headers}"

    # Resolve row index (prefer 1-based data row per convention row=1..N; fallback 0-based if row==0)
    row_idx: Optional[int] = None
    if isinstance(row_spec, int):
        if row_spec == 0 and len(rows) > 0:
            row_idx = 0
        elif 1 <= row_spec <= len(rows):
            row_idx = row_spec - 1
    else:
        rs = str(row_spec).strip().lower()
        for idx, r in enumerate(rows):
            if r and rs in str(r[0]).strip().lower():
                row_idx = idx
                break
        if row_idx is None and rs.isdigit():
            ri = int(rs)
            if 1 <= ri <= len(rows):
                row_idx = ri - 1

    if row_idx is None or row_idx < 0 or row_idx >= len(rows):
        return False, None, f"Row '{row_spec}' out of range in {table_id} (rows={len(rows)})"

    row_vals = rows[row_idx]
    if col_idx >= len(row_vals):
        return False, None, f"Column index {col_idx} out of range for row {row_spec} in {table_id}"
    return True, str(row_vals[col_idx]).strip(), "ok"


def verify_derivation(
    declared_raw: str,
    derivation: Dict[str, Any],
    spans_map: Dict[str, Dict[str, Any]],
    tables_map: Dict[str, Any],
) -> Tuple[bool, str, Optional[float]]:
    """Verify a declared derived number against cited span/table inputs."""
    op = str(derivation.get("op", "")).strip()
    if op not in ALLOWED_DERIVATION_OPS:
        return False, f"Unsupported derivation op '{op}'; move to uncertainty", None

    inputs = derivation.get("inputs") or []
    if not isinstance(inputs, list) or len(inputs) < 2:
        return False, f"Derivation '{op}' requires at least 2 inputs", None
    if op in ("ratio", "diff", "pct_change") and len(inputs) != 2:
        return False, f"Derivation '{op}' requires exactly 2 inputs (got {len(inputs)})", None

    vals: List[float] = []
    for idx, inp in enumerate(inputs):
        if not isinstance(inp, dict):
            return False, f"Derivation input[{idx}] must be an object", None
        iv_raw = str(inp.get("value", "")).strip()
        iv, _, _ = parse_number_value(iv_raw)
        if iv is None:
            return False, f"Derivation input[{idx}] value '{iv_raw}' is not numeric", None

        # Verify input exists in its cited source
        if inp.get("span_id"):
            sid = inp["span_id"]
            rec = spans_map.get(sid)
            if not rec:
                return False, f"Derivation input[{idx}] span_id '{sid}' not found", None
            if not number_matches_text(iv_raw, rec.get("text", "")):
                return False, f"Derivation input[{idx}] value '{iv_raw}' not found in {sid}", None
        elif inp.get("table"):
            ok_cell, cell_text, msg = lookup_table_cell(
                tables_map, inp["table"], inp.get("row"), inp.get("col")
            )
            if not ok_cell or not number_matches_text(iv_raw, cell_text or ""):
                return False, f"Derivation input[{idx}] table mismatch: {msg}", None
        else:
            return False, f"Derivation input[{idx}] missing span_id or table reference", None

        vals.append(iv)

    if op == "ratio":
        if abs(vals[1]) < 1e-12:
            return False, "Division by zero in ratio derivation", None
        computed = vals[0] / vals[1]
    elif op == "diff":
        computed = vals[0] - vals[1]
    elif op == "pct_change":
        if abs(vals[1]) < 1e-12:
            return False, "Division by zero in pct_change derivation", None
        computed = ((vals[0] - vals[1]) / vals[1]) * 100.0
    elif op == "sum":
        computed = sum(vals)
    elif op == "mean":
        computed = sum(vals) / len(vals)
    else:
        return False, f"Unknown op '{op}'", None

    dec_val, dec_unit, dec_places = parse_number_value(declared_raw)
    if dec_val is None:
        return False, f"Declared derived value '{declared_raw}' is not numeric", computed

    # Rounding tolerance: half-ULP at declared precision + small relative slack
    half_ulp = 0.55 * (10.0 ** (-dec_places))
    tol = max(half_ulp, 0.01 * abs(computed), 1e-4)

    matched = False
    if op == "ratio":
        if dec_unit in ("", "x"):
            matched = abs(computed - dec_val) <= tol
        elif dec_unit == "%":
            # Ratio as percentage MUST be scaled by 100 (e.g., 5/10 = 50%, NOT 0.5%)
            pct_val = computed * 100.0
            matched = abs(pct_val - dec_val) <= max(half_ulp, 0.01 * abs(pct_val), 1e-4)
        else:
            return False, f"Invalid unit '{dec_unit}' for ratio derivation '{declared_raw}'", computed
    elif op == "pct_change":
        if dec_unit == "%":
            matched = abs(computed - dec_val) <= tol
        elif dec_unit == "":
            matched = (
                abs(computed - dec_val) <= tol
                or abs((computed / 100.0) - dec_val) <= max(half_ulp, 0.01 * abs(computed / 100.0), 1e-4)
            )
        else:
            return False, f"Invalid unit '{dec_unit}' for pct_change derivation '{declared_raw}'", computed
    else:
        matched = abs(computed - dec_val) <= tol

    if matched:
        return True, f"Verified {op}={computed:.4g} ~= {declared_raw}", computed
    return False, f"Derivation mismatch: {op} computed {computed:.4g} vs declared '{declared_raw}' (tol={tol:.4g})", computed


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
    # Remove CJK before counting English/Latin words
    non_cjk = re.sub(r"[\u4e00-\u9fff]", " ", notes_text or "")
    en_words = len(re.findall(r"[A-Za-z0-9]+(?:['\-][A-Za-z0-9]+)*", non_cjk))
    sec = zh_chars / 4.5 + en_words / 2.2
    return {
        "zh_chars": zh_chars,
        "en_words": en_words,
        "estimated_seconds": round(sec, 1),
    }


# ---------------------------------------------------------------------------
# OOXML & Template / Master Utilities
# ---------------------------------------------------------------------------


def open_pptx_or_potx(path: Path) -> Any:
    """Open a .pptx or .potx file with python-pptx (UTF-8 & UTF-16 OPC safe).

    For .potx/.ppsx archives, parses [Content_Types].xml from raw XML bytes and
    rewrites template/slideshow main MIME types to presentation main MIME type.
    """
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
    """Instantiate a REAL slide placeholder (<p:ph type="ftr"|"sldNum" idx="..."/>) with empty <p:spPr/>
    on a python-pptx slide so PowerPoint/LibreOffice inherit position, alignment, and theme color
    directly from the slideLayout / slideMaster (no fake ADDED_FOOTNOTE_TEXTBOX!)."""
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
        etree.SubElement(nv_pr, qp("ph"), {"type": ooxml_type, "idx": str(ph_idx)})
        # Empty <p:spPr/> ensures 100% real master/layout position & style inheritance!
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
    """Set <a:noAutofit/> inside slide-level <a:bodyPr> in strict ECMA-376 order.

    CT_TextBodyProperties child sequence:
      prstTxWarp -> (noAutofit | normAutofit | spAutoFit) -> scene3d -> (sp3d | flatTx) -> extLst
    """
    from lxml import etree

    q = lambda tag: f"{{{A_NS}}}{tag}"
    body_pr = tx_body.find(q("bodyPr"))
    if body_pr is None:
        body_pr = etree.Element(q("bodyPr"))
        tx_body.insert(0, body_pr)

    autofit_tags = {q("noAutofit"), q("normAutofit"), q("spAutoFit")}
    # Always remove all existing autofit nodes first, then re-insert in canonical ECMA-376 order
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

    # ECMA-376 rPr child order snippet: ln, fill..., effect..., highlight, uLnTx, uLn, uFillTx, uFill, latin, ea, cs, sym, hlinkClick, hlinkMouseOver, rtl, extLst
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


def _parse_theme(slide_master: Any) -> Dict[str, Any]:
    """Read major/minor fonts and color scheme from slide master's theme part."""
    from lxml import etree

    theme_info: Dict[str, Any] = {
        "major_latin": None,
        "major_ea": None,
        "minor_latin": None,
        "minor_ea": None,
        "colors": {},
    }
    try:
        for rel in slide_master.part.rels.values():
            if "theme" in rel.reltype:
                root = etree.fromstring(rel.target_part.blob)
                q = lambda tag: f"{{{A_NS}}}{tag}"
                for fam_tag, prefix in (("majorFont", "major"), ("minorFont", "minor")):
                    fam = root.find(f".//{q(fam_tag)}")
                    if fam is not None:
                        lat = fam.find(q("latin"))
                        ea = fam.find(q("ea"))
                        if lat is not None and lat.get("typeface"):
                            theme_info[f"{prefix}_latin"] = lat.get("typeface")
                        if ea is not None and ea.get("typeface"):
                            theme_info[f"{prefix}_ea"] = ea.get("typeface")
                clr_scheme = root.find(f".//{q('clrScheme')}")
                if clr_scheme is not None:
                    for ch in list(clr_scheme):
                        cname = ch.tag.split("}")[-1]
                        srgb = ch.find(q("srgbClr"))
                        sys_clr = ch.find(q("sysClr"))
                        if srgb is not None and srgb.get("val"):
                            theme_info["colors"][cname] = "#" + srgb.get("val")
                        elif sys_clr is not None and sys_clr.get("lastClr"):
                            theme_info["colors"][cname] = "#" + sys_clr.get("lastClr")
                break
    except Exception:
        pass
    return theme_info


def _resolve_placeholder_geom(ph: Any, master_ph_map: Dict[str, Any]) -> Tuple[float, float, float, float]:
    """Resolve effective placeholder box in inches, falling back to master placeholder."""
    left, top, width, height = ph.left, ph.top, ph.width, ph.height
    if (width is None or width == 0 or height is None or height == 0) and master_ph_map:
        ph_type = str(ph.placeholder_format.type).split("(")[0].strip()
        mph = master_ph_map.get(ph_type) or master_ph_map.get(str(ph.placeholder_format.idx))
        if mph is not None:
            left = left if left else mph.left
            top = top if top else mph.top
            width = width if width else mph.width
            height = height if height else mph.height
    return (
        round((left or 0) / EMU_PER_INCH, 3),
        round((top or 0) / EMU_PER_INCH, 3),
        round((width or 0) / EMU_PER_INCH, 3),
        round((height or 0) / EMU_PER_INCH, 3),
    )


def _parse_template_map_pptx(template_path: Path) -> Dict[str, Any]:
    """Walk slide_layout -> slide_master -> theme using python-pptx."""
    prs = open_pptx_or_potx(template_path)
    slide_w_in = round(prs.slide_width / EMU_PER_INCH, 3)
    slide_h_in = round(prs.slide_height / EMU_PER_INCH, 3)

    master = prs.slide_masters[0]
    theme = _parse_theme(master)

    # Master txStyles default sizes
    q_p = lambda tag: f"{{{P_NS}}}{tag}"
    tx_styles = master._element.find(q_p("txStyles"))
    master_sizes = {
        "title": 32.0,
        "body": 18.0,
        "other": 14.0,
    }
    if tx_styles is not None:
        for key, tag in (("title", "titleStyle"), ("body", "bodyStyle"), ("other", "otherStyle")):
            sz = _extract_def_rpr_sz(tx_styles.find(q_p(tag)))
            if sz is not None:
                master_sizes[key] = sz

    # Master placeholders for inheritance
    master_ph_map: Dict[str, Any] = {}
    master_ph_sizes: Dict[str, float] = {}
    master_ph_autofit: Dict[str, str] = {}
    for mph in master.placeholders:
        ptype = str(mph.placeholder_format.type).split("(")[0].strip()
        master_ph_map[ptype] = mph
        master_ph_map[str(mph.placeholder_format.idx)] = mph
        tx_b = mph._element.find(f"{{{P_NS}}}txBody")
        if tx_b is not None:
            lst = tx_b.find(f"{{{A_NS}}}lstStyle")
            sz = _extract_def_rpr_sz(lst)
            if sz is not None:
                master_ph_sizes[ptype] = sz
            af = _has_autofit_tag(tx_b)
            if af:
                master_ph_autofit[ptype] = af

    layouts_out: List[Dict[str, Any]] = []
    for l_idx, layout in enumerate(prs.slide_layouts):
        phs_out: List[Dict[str, Any]] = []
        for ph in layout.placeholders:
            pf = ph.placeholder_format
            ptype = str(pf.type).split("(")[0].strip()
            l_in, t_in, w_in, h_in = _resolve_placeholder_geom(ph, master_ph_map)
            tx_b = ph._element.find(f"{{{P_NS}}}txBody")
            lst_sz = None
            af = None
            if tx_b is not None:
                lst_sz = _extract_def_rpr_sz(tx_b.find(f"{{{A_NS}}}lstStyle"))
                af = _has_autofit_tag(tx_b)

            is_title = ptype in ("TITLE", "CENTER_TITLE")
            is_footer = ptype in ("FOOTER", "SLIDE_NUMBER", "DATE")
            default_pt = (
                lst_sz
                or master_ph_sizes.get(ptype)
                or (master_sizes["title"] if is_title else (11.0 if is_footer else master_sizes["body"]))
            )
            inherited_af = af or master_ph_autofit.get(ptype)
            phs_out.append(
                {
                    "idx": int(pf.idx),
                    "type": ptype,
                    "name": ph.name,
                    "left_in": l_in,
                    "top_in": t_in,
                    "width_in": w_in,
                    "height_in": h_in,
                    "default_font_pt": round(float(default_pt), 1),
                    "autofit": inherited_af,
                }
            )
        layouts_out.append(
            {
                "layout_index": l_idx,
                "name": layout.name or f"Layout_{l_idx}",
                "layout_part": str(layout.part.partname).lstrip("/"),
                "placeholders": phs_out,
            }
        )

    return {
        "template_file": template_path.name,
        "slide_width_in": slide_w_in,
        "slide_height_in": slide_h_in,
        "existing_sample_slides": len(prs.slides),
        "theme": theme,
        "master_default_sizes_pt": master_sizes,
        "layouts": layouts_out,
    }


def _parse_template_map_dispatch(template_path: Path) -> Dict[str, Any]:
    if has_python_pptx():
        return _parse_template_map_pptx(template_path)
    return parse_template_map_stdlib(template_path)


def inspect_starting_deck(deck_path: Path) -> Dict[str, Any]:
    """Build per-slide element inventory for a starting deck (python-pptx or stdlib)."""
    if not has_python_pptx():
        return inspect_starting_deck_stdlib(deck_path)
    prs = open_pptx_or_potx(deck_path)
    slides_inv: List[Dict[str, Any]] = []
    for s_idx, slide in enumerate(prs.slides, start=1):
        title_text = ""
        elements: List[Dict[str, Any]] = []
        for shape in slide.shapes:
            info: Dict[str, Any] = {
                "name": shape.name,
                "is_placeholder": bool(shape.is_placeholder),
                "has_text": bool(shape.has_text_frame),
                "shape_type": str(shape.shape_type).split("(")[0].strip(),
            }
            if shape.is_placeholder:
                info["placeholder_idx"] = int(shape.placeholder_format.idx)
                info["placeholder_type"] = str(shape.placeholder_format.type).split("(")[0].strip()
            if shape.has_text_frame:
                txt = "\n".join(p.text.strip() for p in shape.text_frame.paragraphs if p.text.strip())
                info["text_preview"] = txt[:200]
                if shape.is_placeholder and info.get("placeholder_type") in ("TITLE", "CENTER_TITLE") and not title_text:
                    title_text = txt
            elements.append(info)
        notes_txt = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes_txt = slide.notes_slide.notes_text_frame.text.strip()
        slides_inv.append(
            {
                "slide_index": s_idx,
                "layout_name": slide.slide_layout.name if slide.slide_layout else "",
                "title": title_text,
                "notes_preview": notes_txt[:200],
                "elements": elements,
            }
        )
    return {
        "starting_deck_file": deck_path.name,
        "slide_count": len(slides_inv),
        "slides": slides_inv,
    }


# ---------------------------------------------------------------------------
# Text Capacity & Font Fit Estimator
# ---------------------------------------------------------------------------


def _visual_em_width(text: str) -> float:
    """Approximate visual width in em units (CJK ~ 1.02 em, Latin ~ 0.56 em)."""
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
) -> Tuple[float, bool, str]:
    """Compute actual_pt = max(min_pt, min(template_pt, capacity_pt)).

    Returns (chosen_pt, overflowed, hint_if_overflowed).
    """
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
    para_gap_mult = 0.32 if is_bullet else 0.15

    for pt in step_pts:
        lines = estimate_lines(non_empty, width_in, pt, is_bullet=is_bullet)
        needed_h = lines * pt * line_mult + max(0, len(non_empty) - 1) * pt * para_gap_mult
        if needed_h <= usable_h_pt * 0.94:
            return pt, False, ""

    # Even at min_pt it overflows -> compute concrete shortening hint
    pt = round(min_pt, 1)
    lines = estimate_lines(non_empty, width_in, pt, is_bullet=is_bullet)
    needed_h = lines * pt * line_mult + max(0, len(non_empty) - 1) * pt * para_gap_mult
    excess_ratio = max(0.05, (needed_h - usable_h_pt * 0.94) / max(1.0, needed_h))
    total_chars = sum(len(p.strip()) for p in non_empty)
    if is_bullet:
        excess_lines = max(1, int(math.ceil((needed_h - usable_h_pt * 0.94) / (pt * line_mult))))
        hint = f"正文超出约 {excess_lines} 行（建议精简约 {max(8, int(total_chars * excess_ratio))} 字）"
    else:
        excess_chars = max(3, int(math.ceil(total_chars * excess_ratio)))
        hint = f"标题超出约 {excess_chars} 个字"
    return pt, True, hint


# ---------------------------------------------------------------------------
# Output Contract Extraction Helper
# ---------------------------------------------------------------------------


_CONTRACT_META_KEYS = {
    # Pure JSON-Schema / wrapper metadata keys ONLY (NEVER skip deliverable keys like pptx_filename, files, artifacts!)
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


def parse_output_contract(case_data: Dict[str, Any], task_text: str) -> Dict[str, Any]:
    """Extract output_contract filenames, required keys (JSON Schema, plain dict, or list), inline fields, and status enum."""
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

    raw_contract: Dict[str, Any] = {}
    if isinstance(raw_orig, list):
        # List can contain filenames (e.g. "presentation.pptx") and/or result field names (e.g. ["可编辑演示文件", "页级证据映射", "渲染与版本记录"])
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

    # Inspect explicit pptx / file declarations
    for k in ("pptx", "pptx_file", "pptx_filename", "deck", "deck_file", "presentation", "slides_pptx"):
        v = raw_contract.get(k) or case_data.get(k)
        if isinstance(v, str) and v.lower().endswith(".pptx"):
            pptx_name = Path(v).name
            break

    files_list = raw_contract.get("files") or raw_contract.get("artifacts") or []
    if isinstance(files_list, list):
        for item in files_list:
            fname = item if isinstance(item, str) else (item.get("path") or item.get("filename") or item.get("name") or "")
            if isinstance(fname, str):
                if fname.lower().endswith(".pptx"):
                    pptx_name = Path(fname).name
                elif fname.lower().endswith(".pdf"):
                    pdf_name = Path(fname).name
    elif isinstance(files_list, dict):
        for _, fname in files_list.items():
            if isinstance(fname, str):
                if fname.lower().endswith(".pptx"):
                    pptx_name = Path(fname).name
                elif fname.lower().endswith(".pdf"):
                    pdf_name = Path(fname).name

    # Also check task.md for an explicit .pptx output filename like /app/output/foo.pptx
    if pptx_name == "presentation.pptx" and task_text:
        m = re.search(r"/app/output/([A-Za-z0-9_\-]+\.pptx)\b", task_text)
        if m:
            pptx_name = m.group(1)

    if not pdf_name:
        pdf_name = Path(pptx_name).stem + ".pdf"

    # Inspect result.json schema / required fields (keep required separate from optional allowed properties)
    allowed_properties: List[str] = []
    property_types: Dict[str, str] = {}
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
                    ptype = pspec.get("type")
                    if isinstance(ptype, list):
                        ptype = next((t for t in ptype if t != "null"), ptype[0] if ptype else "string")
                    if isinstance(ptype, str):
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

    # Handle plain dict style: {"pptx_filename": "...", "editable_presentation": "...", "slide_evidence_map": "...", ...}
    # Only promote plain-dict keys when the contract did NOT already declare an explicit schema (required_fields/properties/forbid_extra_fields)!
    has_explicit_schema = bool(
        required_fields
        or allowed_properties
        or forbid_extra
        or (isinstance(raw_orig, dict) and any(k in raw_orig for k in ("result_json", "result_schema", "required_fields", "required", "fields", "properties")))
    )
    if isinstance(raw_orig, dict) and not has_explicit_schema:
        for k, v in raw_orig.items():
            ks = str(k).strip()
            if not ks or ks in _CONTRACT_META_KEYS:
                continue
            if isinstance(v, str):
                if v.lower().endswith(".pptx") and pptx_name == "presentation.pptx":
                    pptx_name = Path(v).name
                    pdf_name = Path(pptx_name).stem + ".pdf"
                field_descriptions[ks] = v
            elif isinstance(v, dict) and isinstance(v.get("description"), str):
                field_descriptions[ks] = v["description"]
            required_fields.append(ks)
            inline_fields.append(ks)

    dedup_rf = list(dict.fromkeys(required_fields))
    dedup_ap = list(dict.fromkeys(allowed_properties))

    return {
        "pptx_filename": pptx_name,
        "pdf_filename": pdf_name,
        "result_filename": result_name,
        "required_fields": dedup_rf,
        "allowed_properties": dedup_ap,
        "property_types": property_types,
        "field_descriptions": field_descriptions,
        "inline_fields": list(dict.fromkeys(inline_fields)),
        "status_key": status_key,
        "status_values": status_values or ["complete", "incomplete", "blocked", "failed"],
        "forbid_extra_fields": forbid_extra,
        "raw": raw_orig if raw_orig is not None else {},
    }


def map_contract_status(internal_status: str, allowed_values: Sequence[str]) -> str:
    """Map internal status (complete|incomplete|blocked|failed) honestly to contract enum.

    NEVER maps a non-complete internal status to a success value like 'complete'/'ok'/'done'.
    """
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
    # If internal_status is NOT complete, pick the first non-success enum value
    if internal_status != "complete":
        for a in allowed:
            if a.lower() not in success_words:
                return a
        return internal_status
    return allowed[0]


def _default_for_schema_type(field_name: str, prop_types: Dict[str, str], default_pptx: str = "") -> Any:
    t = prop_types.get(field_name)
    if t == "object":
        return {}
    if t == "array":
        return []
    if t == "integer":
        return 0
    if t == "number":
        return 0.0
    if t == "boolean":
        return False
    if t == "string":
        if "pptx" in field_name or "deck" in field_name:
            return default_pptx
        return ""
    # Heuristic fallback when schema omits type
    if field_name.endswith(("_path", "_file", "_id", "_status", "summary")):
        return default_pptx if ("pptx" in field_name) else ""
    if field_name in ("artifacts", "uncertainty", "status_detail", "deck_summary", "verification", "layout_report", "evidence_map"):
        return {}
    return []


def serialize_contract_result(
    full_result: Dict[str, Any],
    contract: Dict[str, Any],
) -> Tuple[Dict[str, Any], Optional[Dict[str, Any]], List[str]]:
    """Shared contract-compliant serializer for prepare.py and finish.py.

    Ensures all contract required_fields exist with schema-compatible types,
    honors forbid_extra_fields / additionalProperties:false cleanly (emitting
    audit_obj for extra diagnostics), and returns (result_obj, audit_obj, issues).
    """
    issues: List[str] = []
    prop_types = contract.get("property_types") or {}
    req_fields = contract.get("required_fields") or []
    allowed_props = contract.get("allowed_properties") or []
    status_key = contract.get("status_key") or "status"
    pptx_name = contract.get("pptx_filename") or "presentation.pptx"

    enriched = dict(full_result)
    for rf in req_fields:
        if rf not in enriched or enriched[rf] is None:
            enriched[rf] = _default_for_schema_type(rf, prop_types, default_pptx=pptx_name)

    if contract.get("forbid_extra_fields") and (req_fields or allowed_props):
        allowed = set(req_fields) | set(allowed_props) | {"case_id", status_key}
        strict_obj = {k: v for k, v in enriched.items() if k in allowed}
        return strict_obj, enriched, issues

    return enriched, None, issues


# ---------------------------------------------------------------------------
# Pure Python Standard Library OOXML Backend (zipfile + xml.etree.ElementTree)
# Used automatically whenever python-pptx is not installed at runtime.
# ---------------------------------------------------------------------------

parse_template_map = _parse_template_map_dispatch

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
    """Return {rId: (reltype, resolved_target_part)} for a part."""
    rp = _rels_path_for(part_path)
    if rp not in zf.namelist():
        return {}
    root = ET.fromstring(zf.read(rp))
    out: Dict[str, Tuple[str, str]] = {}
    for rel in root:
        if rel.tag.endswith("Relationship"):
            rid = rel.get("Id")
            rtype = rel.get("Type") or ""
            tgt = rel.get("Target") or ""
            if rid:
                out[rid] = (rtype, _resolve_rel_target(part_path, tgt))
    return out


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


def parse_template_map_stdlib(template_path: Path) -> Dict[str, Any]:
    """Pure stdlib (zipfile + ET) parser walking layout -> master -> theme."""
    with zipfile.ZipFile(template_path, "r") as zf:
        names = set(zf.namelist())
        pres_root = ET.fromstring(zf.read("ppt/presentation.xml"))
        sld_sz = pres_root.find(f"{{{P_NS}}}sldSz")
        slide_w_in = round(int(sld_sz.get("cx", "12192000")) / EMU_PER_INCH, 3) if sld_sz is not None else 13.333
        slide_h_in = round(int(sld_sz.get("cy", "6858000")) / EMU_PER_INCH, 3) if sld_sz is not None else 7.5

        sld_id_lst = pres_root.find(f"{{{P_NS}}}sldIdLst")
        sample_slides = len(list(sld_id_lst)) if sld_id_lst is not None else 0

        pres_rels = _read_rels_map(zf, "ppt/presentation.xml")
        master_part = next((tgt for _, (rt, tgt) in pres_rels.items() if rt == RELTYPE_MASTER), "ppt/slideMasters/slideMaster1.xml")

        # Theme parsing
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
            troot = ET.fromstring(zf.read(theme_part))
            q = lambda tag: f"{{{A_NS}}}{tag}"
            for fam_tag, prefix in (("majorFont", "major"), ("minorFont", "minor")):
                fam = troot.find(f".//{q(fam_tag)}")
                if fam is not None:
                    lat = fam.find(q("latin"))
                    ea = fam.find(q("ea"))
                    if lat is not None and lat.get("typeface"):
                        theme_info[f"{prefix}_latin"] = lat.get("typeface")
                    if ea is not None and ea.get("typeface"):
                        theme_info[f"{prefix}_ea"] = ea.get("typeface")
            clr = troot.find(f".//{q('clrScheme')}")
            if clr is not None:
                for ch in list(clr):
                    cname = ch.tag.split("}")[-1]
                    srgb = ch.find(q("srgbClr"))
                    sysc = ch.find(q("sysClr"))
                    if srgb is not None and srgb.get("val"):
                        theme_info["colors"][cname] = "#" + srgb.get("val")
                    elif sysc is not None and sysc.get("lastClr"):
                        theme_info["colors"][cname] = "#" + sysc.get("lastClr")

        # Master txStyles & placeholders
        mroot = ET.fromstring(zf.read(master_part))
        master_sizes = {"title": 32.0, "body": 18.0, "other": 14.0}
        tx_styles = mroot.find(f"{{{P_NS}}}txStyles")
        if tx_styles is not None:
            for key, tag in (("title", "titleStyle"), ("body", "bodyStyle"), ("other", "otherStyle")):
                sz = _extract_def_rpr_sz(tx_styles.find(f"{{{P_NS}}}{tag}"))
                if sz is not None:
                    master_sizes[key] = sz

        master_geom: Dict[str, Tuple[Optional[float], Optional[float], Optional[float], Optional[float]]] = {}
        master_ph_sizes: Dict[str, float] = {}
        master_ph_af: Dict[str, str] = {}
        for sp in mroot.findall(f".//{{{P_NS}}}spTree/{{{P_NS}}}sp"):
            ph = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
            if ph is None:
                continue
            ptype = _OOXML_PH_TYPE_MAP.get(ph.get("type"), "OBJECT")
            idx_s = ph.get("idx") or "0"
            geom = _et_xfrm_inches(sp)
            master_geom[ptype] = geom
            master_geom[idx_s] = geom
            tx_b = sp.find(f"{{{P_NS}}}txBody")
            if tx_b is not None:
                sz = _extract_def_rpr_sz(tx_b.find(f"{{{A_NS}}}lstStyle"))
                if sz is not None:
                    master_ph_sizes[ptype] = sz
                af = _has_autofit_tag(tx_b)
                if af:
                    master_ph_af[ptype] = af

        # Slide layouts in master sldLayoutIdLst order
        layout_parts: List[str] = []
        sld_lo_lst = mroot.find(f"{{{P_NS}}}sldLayoutIdLst")
        if sld_lo_lst is not None:
            for lo_id in sld_lo_lst:
                rid = lo_id.get(f"{{{R_NS}}}id")
                if rid and rid in master_rels:
                    layout_parts.append(master_rels[rid][1])
        if not layout_parts:
            layout_parts = sorted(n for n in names if re.match(r"^ppt/slideLayouts/slideLayout\d+\.xml$", n))

        layouts_out: List[Dict[str, Any]] = []
        for l_idx, lpart in enumerate(layout_parts):
            if lpart not in names:
                continue
            lroot = ET.fromstring(zf.read(lpart))
            csld = lroot.find(f"{{{P_NS}}}cSld")
            lname = (csld.get("name") if csld is not None else None) or f"Layout_{l_idx}"
            phs_out: List[Dict[str, Any]] = []
            for sp in lroot.findall(f".//{{{P_NS}}}spTree/{{{P_NS}}}sp"):
                ph = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
                if ph is None:
                    continue
                cnv = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr")
                ph_name = (cnv.get("name") if cnv is not None else None) or "Placeholder"
                ptype = _OOXML_PH_TYPE_MAP.get(ph.get("type"), "OBJECT")
                raw_idx = ph.get("idx")
                idx_val = int(raw_idx) if (raw_idx is not None and raw_idx.isdigit()) else (0 if ptype in ("TITLE", "CENTER_TITLE") else 1)

                l_in, t_in, w_in, h_in = _et_xfrm_inches(sp)
                if w_in is None or h_in is None or w_in == 0 or h_in == 0:
                    mg = master_geom.get(ptype) or master_geom.get(str(idx_val)) or (0.5, 0.5, slide_w_in - 1.0, 1.0)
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
                        "type": ptype,
                        "name": ph_name,
                        "left_in": round(float(l_in or 0.0), 3),
                        "top_in": round(float(t_in or 0.0), 3),
                        "width_in": round(float(w_in or 0.0), 3),
                        "height_in": round(float(h_in or 0.0), 3),
                        "default_font_pt": round(float(default_pt), 1),
                        "autofit": af or master_ph_af.get(ptype),
                    }
                )
            layouts_out.append(
                {
                    "layout_index": l_idx,
                    "name": lname,
                    "layout_part": lpart,
                    "placeholders": phs_out,
                }
            )

        return {
            "template_file": template_path.name,
            "slide_width_in": slide_w_in,
            "slide_height_in": slide_h_in,
            "existing_sample_slides": sample_slides,
            "theme": theme_info,
            "master_default_sizes_pt": master_sizes,
            "layouts": layouts_out,
        }


def inspect_starting_deck_stdlib(deck_path: Path) -> Dict[str, Any]:
    """Pure stdlib element inventory for a starting deck."""
    slides_inv: List[Dict[str, Any]] = []
    with zipfile.ZipFile(deck_path, "r") as zf:
        names = set(zf.namelist())
        pres_root = ET.fromstring(zf.read("ppt/presentation.xml"))
        pres_rels = _read_rels_map(zf, "ppt/presentation.xml")
        sld_id_lst = pres_root.find(f"{{{P_NS}}}sldIdLst")
        sld_parts: List[str] = []
        if sld_id_lst is not None:
            for sid in sld_id_lst:
                rid = sid.get(f"{{{R_NS}}}id")
                if rid and rid in pres_rels:
                    sld_parts.append(pres_rels[rid][1])

        for s_idx, spart in enumerate(sld_parts, start=1):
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
            for sp in sroot.findall(f".//{{{P_NS}}}spTree/{{{P_NS}}}sp"):
                cnv = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr")
                ph = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
                tx_b = sp.find(f"{{{P_NS}}}txBody")
                info: Dict[str, Any] = {
                    "name": (cnv.get("name") if cnv is not None else "") or "Shape",
                    "is_placeholder": ph is not None,
                    "has_text": tx_b is not None,
                    "shape_type": "PLACEHOLDER" if ph is not None else "AUTO_SHAPE",
                }
                if ph is not None:
                    ptype = _OOXML_PH_TYPE_MAP.get(ph.get("type"), "OBJECT")
                    raw_idx = ph.get("idx")
                    info["placeholder_idx"] = int(raw_idx) if (raw_idx and raw_idx.isdigit()) else (0 if ptype in ("TITLE", "CENTER_TITLE") else 1)
                    info["placeholder_type"] = ptype
                if tx_b is not None:
                    texts = ["".join(t.text or "" for t in p.findall(f".//{{{A_NS}}}t")).strip() for p in tx_b.findall(f"{{{A_NS}}}p")]
                    joined = "\n".join(t for t in texts if t)
                    info["text_preview"] = joined[:200]
                    if ph is not None and info.get("placeholder_type") in ("TITLE", "CENTER_TITLE") and not title_text:
                        title_text = joined
                elements.append(info)

            notes_txt = ""
            npart = next((tgt for _, (rt, tgt) in srels.items() if rt == RELTYPE_NOTES), None)
            if npart and npart in names:
                nroot = ET.fromstring(zf.read(npart))
                notes_txt = " ".join((t.text or "") for t in nroot.findall(f".//{{{A_NS}}}t")).strip()

            slides_inv.append(
                {
                    "slide_index": s_idx,
                    "layout_name": lname,
                    "title": title_text,
                    "notes_preview": notes_txt[:200],
                    "elements": elements,
                }
            )

    return {
        "starting_deck_file": deck_path.name,
        "slide_count": len(slides_inv),
        "slides": slides_inv,
    }


def inspect_pptx_slide_count(pptx_path: Path) -> Tuple[bool, int, str]:
    """Validate PPTX readability & slide count (works with or without python-pptx)."""
    if has_python_pptx():
        try:
            prs = open_pptx_or_potx(pptx_path)
            return True, len(prs.slides), "ok (python-pptx)"
        except Exception as exc:
            return False, 0, f"python-pptx failed to open {pptx_path.name}: {exc}"

    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            names = set(zf.namelist())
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
                    count += 1
            return True, count, "ok (stdlib OOXML)"
    except Exception as exc:
        return False, 0, f"stdlib OOXML validation failed on {pptx_path.name}: {exc}"


def create_minimal_template_zip_stdlib(out_path: Path) -> None:
    """Create a minimal valid 16:9 OOXML template .pptx using pure stdlib."""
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
            '<p:otherStyle><a:defPPr><a:defRPr sz="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:defRPr></a:defPPr></p:otherStyle></p:txStyles>'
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
        # Layout 1: Title Slide
        "ppt/slideLayouts/slideLayout1.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="title">'
            '<p:cSld name="Title Slide"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="ctrTitle"/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="914400" y="1828800"/><a:ext cx="10363200" cy="1463040"/></a:xfrm></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="3600" b="1"/></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
            '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Subtitle 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="subTitle" idx="1"/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="1371600" y="3657600"/><a:ext cx="9448800" cy="1280160"/></a:xfrm></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="2000"/></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
            "</p:spTree></p:cSld></p:sldLayout>"
        ),
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
            "</Relationships>"
        ),
        # Layout 2: Title and Content
        "ppt/slideLayouts/slideLayout2.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="obj">'
            '<p:cSld name="Title and Content"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="548640" y="320040"/><a:ext cx="11094720" cy="868680"/></a:xfrm></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="2600" b="1"/></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
            '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Content Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="548640" y="1371600"/><a:ext cx="11094720" cy="4663440"/></a:xfrm></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
            "</p:spTree></p:cSld></p:sldLayout>"
        ),
        "ppt/slideLayouts/_rels/slideLayout2.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
            "</Relationships>"
        ),
        # Layout 3: Two Content
        "ppt/slideLayouts/slideLayout3.xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="twoObj">'
            '<p:cSld name="Two Content"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="548640" y="320040"/><a:ext cx="11094720" cy="868680"/></a:xfrm></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="2600" b="1"/></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
            '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Content Left"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="548640" y="1371600"/><a:ext cx="5394960" cy="4663440"/></a:xfrm></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
            '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Content Right"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph idx="2"/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="6248400" y="1371600"/><a:ext cx="5394960" cy="4663440"/></a:xfrm></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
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


def _make_stdlib_txbody(
    paragraphs: Sequence[str],
    font_pt: float,
    latin_sub: Optional[str],
    ea_font: Optional[str],
) -> ET.Element:
    """Create <p:txBody> with <a:bodyPr wrap="square"><a:noAutofit/></a:bodyPr> in strict ECMA-376 order."""
    tx_body = ET.Element(f"{{{P_NS}}}txBody")
    body_pr = ET.SubElement(tx_body, f"{{{A_NS}}}bodyPr", {"wrap": "square"})
    ET.SubElement(body_pr, f"{{{A_NS}}}noAutofit")
    ET.SubElement(tx_body, f"{{{A_NS}}}lstStyle")

    sz_100 = str(int(round(font_pt * 100)))
    non_empty = [p.strip() for p in paragraphs if p and p.strip()] or [""]
    for ptext in non_empty:
        p_el = ET.SubElement(tx_body, f"{{{A_NS}}}p")
        ET.SubElement(p_el, f"{{{A_NS}}}pPr", {"lvl": "0"})
        if ptext:
            r_el = ET.SubElement(p_el, f"{{{A_NS}}}r")
            r_pr = ET.SubElement(r_el, f"{{{A_NS}}}rPr", {"lang": "zh-CN" if contains_cjk(ptext) else "en-US", "sz": sz_100, "dirty": "0"})
            if latin_sub:
                ET.SubElement(r_pr, f"{{{A_NS}}}latin", {"typeface": latin_sub})
            if ea_font and contains_cjk(ptext):
                ET.SubElement(r_pr, f"{{{A_NS}}}ea", {"typeface": ea_font})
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
) -> ET.Element:
    """Create a slide placeholder <p:sp>. Leaves <p:spPr/> empty for true layout/master inheritance unless override_box_in is given."""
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
    if ph_idx != 0 or ooxml_type not in ("title", "ctrTitle"):
        ph_attrs["idx"] = str(ph_idx)
    ET.SubElement(nv_pr, f"{{{P_NS}}}ph", ph_attrs)

    sp_pr = ET.SubElement(sp, f"{{{P_NS}}}spPr")
    if override_box_in is not None:
        lx, ty, wx, hy = override_box_in
        xfrm = ET.SubElement(sp_pr, f"{{{A_NS}}}xfrm")
        ET.SubElement(xfrm, f"{{{A_NS}}}off", {"x": str(int(lx * EMU_PER_INCH)), "y": str(int(ty * EMU_PER_INCH))})
        ET.SubElement(xfrm, f"{{{A_NS}}}ext", {"cx": str(int(wx * EMU_PER_INCH)), "cy": str(int(hy * EMU_PER_INCH))})

    sp.append(_make_stdlib_txbody(paragraphs, font_pt, latin_sub, ea_font))
    return sp


def _make_stdlib_textbox_sp(
    shape_id: int,
    name: str,
    box_in: Tuple[float, float, float, float],
    text: str,
    font_pt: float,
    latin_sub: Optional[str],
    ea_font: Optional[str],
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
    sp.append(_make_stdlib_txbody([text], font_pt, latin_sub, ea_font))
    return sp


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
        ET.SubElement(r_el, f"{{{A_NS}}}rPr", {"lang": "en-US", "dirty": "0"})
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


def _make_rels_xml(rels: List[Tuple[str, str, str]]) -> bytes:
    parts = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        f'<Relationships xmlns="{REL_NS}">',
    ]
    for rid, rtype, target in rels:
        parts.append(
            f'<Relationship Id="{_xml_escape_attr(rid)}" Type="{_xml_escape_attr(rtype)}" Target="{_xml_escape_attr(target)}"/>'
        )
    parts.append("</Relationships>")
    return "".join(parts).encode("utf-8")


def _serialize_rels_root(rels_root: ET.Element) -> bytes:
    rels: List[Tuple[str, str, str]] = []
    for ch in list(rels_root):
        if ch.tag.endswith("Relationship"):
            rels.append((ch.get("Id") or "", ch.get("Type") or "", ch.get("Target") or ""))
    return _make_rels_xml(rels)


def _serialize_ct_root(ct_root: ET.Element) -> bytes:
    parts = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        f'<Types xmlns="{CT_NS}">',
    ]
    for ch in list(ct_root):
        tag = ch.tag.split("}")[-1]
        if tag == "Default":
            ext = _xml_escape_attr(ch.get("Extension") or "")
            ctype = _xml_escape_attr(ch.get("ContentType") or "")
            parts.append(f'<Default Extension="{ext}" ContentType="{ctype}"/>')
        elif tag == "Override":
            pn = _xml_escape_attr(ch.get("PartName") or "")
            ctype = _xml_escape_attr(ch.get("ContentType") or "")
            parts.append(f'<Override PartName="{pn}" ContentType="{ctype}"/>')
    parts.append("</Types>")
    return "".join(parts).encode("utf-8")


def _insert_sld_id_lst_canonical(pres_root: ET.Element) -> ET.Element:
    """Insert <p:sldIdLst> in strict ECMA-376 <p:presentation> child sequence."""
    sld_id_lst = pres_root.find(f"{{{P_NS}}}sldIdLst")
    if sld_id_lst is not None:
        return sld_id_lst
    sld_id_lst = ET.Element(f"{{{P_NS}}}sldIdLst")
    after_tags = {
        f"{{{P_NS}}}notesMasterIdLst",
        f"{{{P_NS}}}handoutMasterIdLst",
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
    idx = next((i + 1 for i, c in enumerate(children) if c.tag == f"{{{P_NS}}}sldMasterIdLst"), None)
    if idx is None:
        idx = next((i for i, c in enumerate(children) if c.tag in after_tags), len(children))
    pres_root.insert(idx, sld_id_lst)
    return sld_id_lst


def _collect_referenced_parts(parts: Dict[str, bytes]) -> Set[str]:
    """Compute OPC part reachability starting from _rels/.rels so orphaned sample media are dropped."""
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


def _update_existing_slide_in_place_stdlib(
    sld_root: ET.Element,
    srels_root: ET.Element,
    spec: Dict[str, Any],
    parts: Dict[str, bytes],
    slide_k: int,
    notes_master_part: Optional[str],
    ct_root: ET.Element,
) -> None:
    """Modify existing slide XML in-place: update matching placeholders & notes while keeping non-placeholder shapes, charts, and links intact."""
    csld = sld_root.find(f"{{{P_NS}}}cSld")
    if csld is None:
        return
    sp_tree = csld.find(f"{{{P_NS}}}spTree")
    if sp_tree is None:
        return

    # Find highest existing cNvPr/@id to allocate unique shape IDs
    max_id = 10
    for el in sp_tree.iter():
        if el.tag.endswith("cNvPr") and (el.get("id") or "").isdigit():
            max_id = max(max_id, int(el.get("id")))

    # Index existing placeholder <p:sp> by (idx) and by (type)
    existing_by_idx: Dict[int, ET.Element] = {}
    existing_by_type: Dict[str, ET.Element] = {}
    for sp in sp_tree.findall(f"{{{P_NS}}}sp"):
        ph = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
        if ph is None:
            continue
        ptype = _OOXML_PH_TYPE_MAP.get(ph.get("type"), "OBJECT")
        raw_idx = ph.get("idx")
        idx_val = int(raw_idx) if (raw_idx and raw_idx.isdigit()) else (0 if ptype in ("TITLE", "CENTER_TITLE") else 1)
        existing_by_idx[idx_val] = sp
        existing_by_type.setdefault(ptype, sp)

    for ph_item in spec["placeholders"]:
        target_sp = existing_by_idx.get(ph_item["idx"]) or existing_by_type.get(ph_item["type"])
        if target_sp is not None:
            old_tx = target_sp.find(f"{{{P_NS}}}txBody")
            if old_tx is not None:
                target_sp.remove(old_tx)
            target_sp.append(
                _make_stdlib_txbody(ph_item["paragraphs"], ph_item["font_pt"], ph_item["latin_sub"], ph_item["ea_font"])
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
                )
            )

    if spec.get("footnote_box"):
        fb = spec["footnote_box"]
        max_id += 1
        sp_tree.append(
            _make_stdlib_textbox_sp(
                shape_id=max_id,
                name="Source Footnote",
                box_in=fb["box_in"],
                text=fb["text"],
                font_pt=fb["font_pt"],
                latin_sub=fb["latin_sub"],
                ea_font=fb["ea_font"],
            )
        )

    # Determine next available rId on slide rels
    max_s_rid = 5
    existing_notes_rel = None
    for r in list(srels_root):
        if r.tag.endswith("Relationship"):
            m = re.match(r"^rId(\d+)$", r.get("Id") or "")
            if m:
                max_s_rid = max(max_s_rid, int(m.group(1)))
            if r.get("Type") == RELTYPE_NOTES:
                existing_notes_rel = r

    if spec.get("picture"):
        pic = spec["picture"]
        img_path = Path(pic["img_path"])
        if img_path.exists():
            media_name = f"fig_s{slide_k}_{pic['fig_id']}.png"
            parts[f"ppt/media/{media_name}"] = img_path.read_bytes()
            max_s_rid += 1
            img_rid = f"rId{max_s_rid}"
            ET.SubElement(
                srels_root,
                f"{{{REL_NS}}}Relationship",
                {"Id": img_rid, "Type": RELTYPE_IMAGE, "Target": f"../media/{media_name}"},
            )
            max_id += 1
            sp_tree.append(_make_stdlib_pic(shape_id=max_id, name=f"Figure {pic['fig_id']}", rel_id=img_rid, box_in=pic["box_in"]))

    if spec.get("notes_text"):
        if existing_notes_rel is not None:
            npart = _resolve_rel_target(f"ppt/slides/slide{slide_k}.xml", existing_notes_rel.get("Target") or "")
            parts[npart] = _make_stdlib_notes_xml(spec["notes_text"])
        else:
            npart = f"ppt/notesSlides/notesSlide{slide_k}.xml"
            nrp = f"ppt/notesSlides/_rels/notesSlide{slide_k}.xml.rels"
            max_s_rid += 1
            n_rid = f"rId{max_s_rid}"
            ET.SubElement(
                srels_root,
                f"{{{REL_NS}}}Relationship",
                {"Id": n_rid, "Type": RELTYPE_NOTES, "Target": f"../notesSlides/notesSlide{slide_k}.xml"},
            )
            parts[npart] = _make_stdlib_notes_xml(spec["notes_text"])
            n_rels: List[Tuple[str, str, str]] = [("rId1", RELTYPE_SLIDE, f"../slides/slide{slide_k}.xml")]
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
    """Build or edit PPTX using pure stdlib zipfile + ElementTree.

    - Supports UTF-8 & UTF-16 [Content_Types].xml and .potx/.ppsx templates.
    - Inserts <p:sldIdLst> in canonical ECMA-376 order even on 0-slide templates.
    - In edit_mode=True, edits existing slides IN-PLACE preserving non-placeholder
      shapes, charts, hyperlinks, and animations.
    - Cleans up orphaned sample slide parts & exclusive media via OPC reachability.
    """
    with zipfile.ZipFile(source_zip_path, "r") as zin:
        parts: Dict[str, bytes] = {item.filename: zin.read(item.filename) for item in zin.infolist()}

    # Parse [Content_Types].xml directly from raw XML bytes (UTF-8 & UTF-16 safe)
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

    notes_master_part = next(
        (n for n in parts if re.match(r"^ppt/notesMasters/notesMaster\d+\.xml$", n)),
        None,
    )

    rid_to_target: Dict[str, str] = {}
    for rel in list(pres_rels_root):
        if rel.tag.endswith("Relationship"):
            rid = rel.get("Id") or ""
            tgt = _resolve_rel_target("ppt/presentation.xml", rel.get("Target") or "")
            rid_to_target[rid] = tgt

    sld_id_lst = _insert_sld_id_lst_canonical(pres_root)
    old_entries: List[Tuple[ET.Element, str, str]] = []
    for sid in list(sld_id_lst):
        rid = sid.get(f"{{{R_NS}}}id") or ""
        spart = rid_to_target.get(rid, "")
        old_entries.append((sid, rid, spart))

    max_rid = 10
    for rel in list(pres_rels_root):
        m = re.match(r"^rId(\d+)$", rel.get("Id") or "")
        if m:
            max_rid = max(max_rid, int(m.group(1)))

    max_sld_id = 256
    for sid, _, _ in old_entries:
        if (sid.get("id") or "").isdigit():
            max_sld_id = max(max_sld_id, int(sid.get("id")))

    if not edit_mode:
        # Remove all sample slides cleanly (plus any custShowLst referencing deleted sample rIds)
        cust_show = pres_root.find(f"{{{P_NS}}}custShowLst")
        if cust_show is not None:
            pres_root.remove(cust_show)
        for sid, rid, _ in old_entries:
            sld_id_lst.remove(sid)
        old_rids = {rid for _, rid, _ in old_entries}
        for rel in list(pres_rels_root):
            if rel.get("Id") in old_rids or rel.get("Type") == RELTYPE_SLIDE:
                pres_rels_root.remove(rel)
        if old_entries:
            changes.append(f"Deleted {len(old_entries)} template sample slide(s) cleanly via stdlib OOXML (sldId + rels + reachability cleanup).")
        kept_count = 0
    else:
        # TRUE IN-PLACE EDIT: keep up to min(len(old_entries), len(slides_spec)) existing slides
        kept_count = min(len(old_entries), len(slides_spec))
        # Drop excess trailing slides if target < orig
        if len(old_entries) > len(slides_spec):
            drop_rids = set()
            for sid, rid, _ in old_entries[len(slides_spec) :]:
                sld_id_lst.remove(sid)
                drop_rids.add(rid)
            for rel in list(pres_rels_root):
                if rel.get("Id") in drop_rids:
                    pres_rels_root.remove(rel)
            changes.append(f"Removed {len(old_entries) - len(slides_spec)} trailing slide(s) from starting deck via stdlib OOXML.")

        for idx_0 in range(kept_count):
            _, _, spart = old_entries[idx_0]
            if spart not in parts:
                continue
            sroot = ET.fromstring(parts[spart])
            srp = _rels_path_for(spart)
            srels_root = ET.fromstring(parts[srp]) if srp in parts else ET.Element(f"{{{REL_NS}}}Relationships")
            _update_existing_slide_in_place_stdlib(
                sld_root=sroot,
                srels_root=srels_root,
                spec=slides_spec[idx_0],
                parts=parts,
                slide_k=idx_0 + 1,
                notes_master_part=notes_master_part,
                ct_root=ct_root,
            )
            parts[spart] = _et_xml_bytes(sroot)
            parts[srp] = _serialize_rels_root(srels_root)

    # Create brand-new slides for normal mode (0..N) or newly added slides in edit_mode (kept_count..N)
    existing_slide_nums = {
        int(m.group(1))
        for n in parts
        for m in [re.match(r"^ppt/slides/slide(\d+)\.xml$", n)]
        if m
    }
    next_slide_num = (max(existing_slide_nums) + 1) if (edit_mode and existing_slide_nums) else 1
    existing_ct_pn = {ch.get("PartName") for ch in list(ct_root) if ch.tag.endswith("Override")}

    for idx_0 in range(kept_count, len(slides_spec)):
        spec = slides_spec[idx_0]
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
                )
            )
            shape_id += 1

        if spec.get("footnote_box"):
            fb = spec["footnote_box"]
            sp_tree.append(
                _make_stdlib_textbox_sp(
                    shape_id=shape_id,
                    name="Source Footnote",
                    box_in=fb["box_in"],
                    text=fb["text"],
                    font_pt=fb["font_pt"],
                    latin_sub=fb["latin_sub"],
                    ea_font=fb["ea_font"],
                )
            )
            shape_id += 1

        slide_rels: List[Tuple[str, str, str]] = [("rId1", RELTYPE_LAYOUT, rel_layout_target)]
        next_s_rid = 2

        if spec.get("picture"):
            pic = spec["picture"]
            img_path = Path(pic["img_path"])
            if img_path.exists():
                media_name = f"fig_s{k}_{pic['fig_id']}.png"
                media_part = f"ppt/media/{media_name}"
                parts[media_part] = img_path.read_bytes()
                img_rid = f"rId{next_s_rid}"
                next_s_rid += 1
                slide_rels.append((img_rid, RELTYPE_IMAGE, f"../media/{media_name}"))
                sp_tree.append(_make_stdlib_pic(shape_id=shape_id, name=f"Figure {pic['fig_id']}", rel_id=img_rid, box_in=pic["box_in"]))
                shape_id += 1
                if pic.get("caption_box"):
                    cb = pic["caption_box"]
                    sp_tree.append(
                        _make_stdlib_textbox_sp(
                            shape_id=shape_id,
                            name=f"Figure Caption {pic['fig_id']}",
                            box_in=cb["box_in"],
                            text=cb["text"],
                            font_pt=cb["font_pt"],
                            latin_sub=cb["latin_sub"],
                            ea_font=cb["ea_font"],
                        )
                    )
                    shape_id += 1

        if spec.get("notes_text"):
            npart = f"ppt/notesSlides/notesSlide{k}.xml"
            nrp = f"ppt/notesSlides/_rels/notesSlide{k}.xml.rels"
            n_rid = f"rId{next_s_rid}"
            next_s_rid += 1
            slide_rels.append((n_rid, RELTYPE_NOTES, f"../notesSlides/notesSlide{k}.xml"))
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
        ET.SubElement(sld_id_lst, f"{{{P_NS}}}sldId", {"id": str(max_sld_id), f"{{{R_NS}}}id": pres_rid})

    parts["ppt/presentation.xml"] = _et_xml_bytes(pres_root)
    parts["ppt/_rels/presentation.xml.rels"] = _serialize_rels_root(pres_rels_root)

    # OPC reachability cleanup: drop unreachable orphaned slides, notesSlides, and sample-only media!
    reachable = _collect_referenced_parts(parts)
    for fname in list(parts.keys()):
        if fname not in reachable:
            # Preserve docProps/* and ppt/presProps.xml/viewProps.xml/tableStyles.xml if present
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
