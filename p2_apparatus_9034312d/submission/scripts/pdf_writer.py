#!/usr/bin/env python3
"""Standard-library SVG -> vector PDF writer: the last-resort exporter when no Chromium, cairosvg,
rsvg, Inkscape or PyMuPDF is available.

Covers the SVG this skill generates (rect, circle, polygon, path M/L/Q/Z, text + tspan) and the common
parts of third-party SVGs (g/svg/use, transforms, inline style, line, polyline, ellipse, path C/S/Q/T/A,
markers, dashes, opacity). Text stays real text: a TrueType font found on the machine is embedded
(Type0 / Identity-H with a ToUnicode map, so the PDF text is searchable and CJK works when a CJK TrueType
font exists); with no font file at all the standard Helvetica / STSong-Light fonts are referenced.

usage: write_pdf(svg_path, pdf_path) -> {"tool", "fonts", "embedded", "cjk", "page_pt"}
"""
from __future__ import annotations

import math
import re
import struct
import subprocess
import shutil
import zlib
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

NUM = r"[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?"
SKIP = {"defs", "title", "desc", "metadata", "marker", "clipPath", "mask", "pattern", "linearGradient",
        "radialGradient", "symbol", "style", "script", "filter", "foreignObject"}
NAMED = {"black": (0, 0, 0), "white": (255, 255, 255), "red": (255, 0, 0), "green": (0, 128, 0), "blue": (0, 0, 255),
         "gray": (128, 128, 128), "grey": (128, 128, 128), "orange": (255, 165, 0), "yellow": (255, 255, 0),
         "purple": (128, 0, 128), "navy": (0, 0, 128), "teal": (0, 128, 128), "silver": (192, 192, 192),
         "maroon": (128, 0, 0), "lightgray": (211, 211, 211), "lightgrey": (211, 211, 211), "darkgray": (169, 169, 169),
         "darkgrey": (169, 169, 169), "lime": (0, 255, 0), "aqua": (0, 255, 255), "cyan": (0, 255, 255),
         "magenta": (255, 0, 255), "fuchsia": (255, 0, 255), "olive": (128, 128, 0), "brown": (165, 42, 42),
         "darkblue": (0, 0, 139), "darkred": (139, 0, 0), "darkgreen": (0, 100, 0), "steelblue": (70, 130, 180)}
INHERITED = ("fill", "stroke", "stroke-width", "stroke-dasharray", "stroke-dashoffset", "stroke-linecap", "stroke-linejoin",
             "stroke-miterlimit", "fill-opacity", "stroke-opacity", "fill-rule", "font-size", "font-weight", "font-family",
             "text-anchor", "visibility", "dominant-baseline", "font-style", "marker-start", "marker-end", "marker-mid")
# Helvetica / Helvetica-Bold advance widths for ASCII 32..126 (Adobe AFM, 1000 units)
_HELV = [278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278] + [556] * 10 + \
        [278, 278, 584, 584, 584, 556, 1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778,
         667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556, 333, 556, 556, 500, 556, 556,
         278, 556, 556, 222, 222, 500, 222, 833, 556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334,
         260, 334, 584]
_HELVB = [278, 333, 474, 556, 556, 889, 722, 238, 333, 333, 389, 584, 278, 333, 278, 278] + [556] * 10 + \
         [333, 333, 584, 584, 584, 611, 975, 722, 722, 722, 722, 667, 611, 778, 722, 278, 556, 722, 611, 833, 722, 778,
          667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 333, 278, 333, 584, 556, 333, 556, 611, 556, 611, 556,
          333, 611, 611, 278, 278, 556, 278, 889, 611, 611, 611, 611, 389, 556, 333, 611, 556, 778, 556, 556, 500, 389,
          280, 389, 584]
TRANSLIT = {"≥": ">=", "≤": "<=", "→": "->", "←": "<-", "↔": "<->", "−": "-", "₂": "2", "₃": "3", "₄": "4",
            "⁺": "+", "⁻": "-", "×": "x", "·": "\u00b7", "–": "-", "—": "-", "\u2009": " ", "\u00a0": " ", "≈": "~"}


def _is_cjk(ch: str) -> bool:
    o = ord(ch)
    return 0x2E80 <= o <= 0x9FFF or 0xF900 <= o <= 0xFAFF or 0xFF00 <= o <= 0xFFEF or 0x3000 <= o <= 0x303F


# --------------------------------------------------------------------------- TrueType
class TTF:
    """Minimal TrueType reader: metrics, cmap, PostScript name; TTC faces are extracted to a standalone sfnt."""

    def __init__(self, path: str) -> None:
        data = Path(path).read_bytes()
        if data[:4] == b"ttcf":
            data = self._extract(data, struct.unpack(">I", data[12:16])[0])
        self.path, self.data = path, data
        n = struct.unpack(">H", data[4:6])[0]
        self.tables: Dict[str, Tuple[int, int]] = {}
        for i in range(n):
            tag, _cs, off, ln = struct.unpack(">4sIII", data[12 + 16 * i:28 + 16 * i])
            self.tables[tag.decode("latin-1")] = (off, ln)
        for need in ("glyf", "loca", "maxp", "cmap", "hmtx", "head", "hhea"):
            if need not in self.tables:
                raise ValueError(f"{Path(path).name}: no {need} table (only TrueType outlines can be embedded)")
        h = self.tables["head"][0]
        self.upm = struct.unpack(">H", data[h + 18:h + 20])[0] or 1000
        self.bbox = struct.unpack(">hhhh", data[h + 36:h + 44])
        hh = self.tables["hhea"][0]
        self.ascent, self.descent = struct.unpack(">hh", data[hh + 4:hh + 8])
        nhm = struct.unpack(">H", data[hh + 34:hh + 36])[0]
        hm = self.tables["hmtx"][0]
        self.adv = [struct.unpack(">H", data[hm + 4 * i:hm + 4 * i + 2])[0] for i in range(nhm)]
        self.cap = self.ascent * 0.7
        if "OS/2" in self.tables:
            o, ln = self.tables["OS/2"]
            if struct.unpack(">H", data[o:o + 2])[0] >= 2 and ln >= 90:
                self.cap = struct.unpack(">h", data[o + 88:o + 90])[0] or self.cap
        self.italic = 0.0
        if "post" in self.tables:
            o = self.tables["post"][0]
            self.italic = struct.unpack(">i", data[o + 4:o + 8])[0] / 65536.0
        self.name = self._ps_name() or re.sub(r"[^A-Za-z0-9-]", "", Path(path).stem) or "EmbeddedFont"
        self.cmap = self._cmap()

    @staticmethod
    def _extract(data: bytes, off: int) -> bytes:
        n = struct.unpack(">H", data[off + 4:off + 6])[0]
        recs = [struct.unpack(">4sIII", data[off + 12 + 16 * i:off + 28 + 16 * i]) for i in range(n)]
        head = bytearray(data[off:off + 12])
        body = bytearray()
        pos = 12 + 16 * n
        table_recs = bytearray()
        for tag, cs, o, ln in recs:
            chunk = data[o:o + ln]
            table_recs += struct.pack(">4sIII", tag, cs, pos + len(body), ln)
            body += chunk + b"\0" * ((4 - ln % 4) % 4)
        return bytes(head + table_recs + body)

    def _ps_name(self) -> Optional[str]:
        if "name" not in self.tables:
            return None
        o = self.tables["name"][0]
        d = self.data
        count, soff = struct.unpack(">HH", d[o + 2:o + 6])
        for i in range(count):
            pid, eid, _lid, nid, ln, so = struct.unpack(">HHHHHH", d[o + 6 + 12 * i:o + 18 + 12 * i])
            if nid != 6:
                continue
            raw = d[o + soff + so:o + soff + so + ln]
            try:
                s = raw.decode("utf-16-be") if pid in (0, 3) else raw.decode("latin-1")
            except UnicodeDecodeError:
                continue
            s = re.sub(r"[^A-Za-z0-9+_-]", "", s)
            if s:
                return s[:60]
        return None

    def _cmap(self) -> Dict[int, int]:
        d = self.data
        o = self.tables["cmap"][0]
        n = struct.unpack(">H", d[o + 2:o + 4])[0]
        subs = {}
        for i in range(n):
            pid, eid, so = struct.unpack(">HHI", d[o + 4 + 8 * i:o + 12 + 8 * i])
            fmt = struct.unpack(">H", d[o + so:o + so + 2])[0]
            subs[(pid, eid, fmt)] = o + so
        for key in ((3, 10, 12), (0, 4, 12), (0, 6, 12), (3, 1, 4), (0, 3, 4), (0, 4, 4), (0, 1, 4), (0, 0, 4)):
            if key in subs:
                return self._fmt12(subs[key]) if key[2] == 12 else self._fmt4(subs[key])
        for (pid, eid, fmt), so in subs.items():
            if fmt == 4:
                return self._fmt4(so)
        raise ValueError("no usable cmap")

    def _fmt4(self, so: int) -> Dict[int, int]:
        d = self.data
        seg = struct.unpack(">H", d[so + 6:so + 8])[0] // 2
        ends = struct.unpack(f">{seg}H", d[so + 14:so + 14 + 2 * seg])
        starts = struct.unpack(f">{seg}H", d[so + 16 + 2 * seg:so + 16 + 4 * seg])
        deltas = struct.unpack(f">{seg}h", d[so + 16 + 4 * seg:so + 16 + 6 * seg])
        ro_pos = so + 16 + 6 * seg
        ros = struct.unpack(f">{seg}H", d[ro_pos:ro_pos + 2 * seg])
        out: Dict[int, int] = {}
        for i in range(seg):
            s, e, de, ro = starts[i], ends[i], deltas[i], ros[i]
            if s == 0xFFFF:
                continue
            for c in range(s, e + 1):
                if ro == 0:
                    g = (c + de) & 0xFFFF
                else:
                    a = ro_pos + 2 * i + ro + 2 * (c - s)
                    g = struct.unpack(">H", d[a:a + 2])[0] if a + 2 <= len(d) else 0
                    g = (g + de) & 0xFFFF if g else 0
                if g:
                    out[c] = g
        return out

    def _fmt12(self, so: int) -> Dict[int, int]:
        d = self.data
        n = struct.unpack(">I", d[so + 12:so + 16])[0]
        out: Dict[int, int] = {}
        for i in range(n):
            s, e, g = struct.unpack(">III", d[so + 16 + 12 * i:so + 28 + 12 * i])
            if e - s > 70000:
                continue
            for k in range(e - s + 1):
                out[s + k] = g + k
        return out

    def gid(self, ch: str) -> int:
        return self.cmap.get(ord(ch), 0)

    def width(self, gid: int) -> float:
        a = self.adv[gid] if gid < len(self.adv) else (self.adv[-1] if self.adv else self.upm // 2)
        return a * 1000.0 / self.upm


KEEP_TABLES = ("head", "hhea", "hmtx", "maxp", "cmap", "OS/2", "cvt ", "fpgm", "prep")


def subset_ttf(f: TTF, used: set) -> bytes:
    """Glyph subset that keeps glyph ids: unused glyph outlines are emptied, composite components are kept,
    loca is rewritten in long format and layout/naming tables are dropped. Valid for CIDToGIDMap /Identity."""
    d = f.data
    try:
        h = f.tables["head"][0]
        long_loca = struct.unpack(">h", d[h + 50:h + 52])[0] == 1
        n = struct.unpack(">H", d[f.tables["maxp"][0] + 4:f.tables["maxp"][0] + 6])[0]
        lo = f.tables["loca"][0]
        if long_loca:
            loca = list(struct.unpack(f">{n + 1}I", d[lo:lo + 4 * (n + 1)]))
        else:
            loca = [2 * v for v in struct.unpack(f">{n + 1}H", d[lo:lo + 2 * (n + 1)])]
        go = f.tables["glyf"][0]
    except Exception:
        return d
    keep, todo = {0}, [g for g in used if 0 <= g < n]
    while todo:
        g = todo.pop()
        if g in keep and g != 0:
            continue
        keep.add(g)
        a, b = go + loca[g], go + loca[g + 1]
        if b - a < 10 or struct.unpack(">h", d[a:a + 2])[0] >= 0:
            continue
        pos = a + 10
        while pos + 4 <= b:                      # composite glyph: follow its components
            flags, comp = struct.unpack(">HH", d[pos:pos + 4])
            pos += 4 + (4 if flags & 0x0001 else 2)
            pos += 2 if flags & 0x0008 else (4 if flags & 0x0040 else (8 if flags & 0x0080 else 0))
            if comp < n and comp not in keep:
                todo.append(comp)
            if not flags & 0x0020:
                break
    glyf, newloca = bytearray(), []
    for g in range(n):
        newloca.append(len(glyf))
        if g in keep:
            chunk = d[go + loca[g]:go + loca[g + 1]]
            glyf += chunk + b"\0" * ((4 - len(chunk) % 4) % 4)
    newloca.append(len(glyf))
    tables: Dict[str, bytes] = {}
    for tag in KEEP_TABLES:
        if tag in f.tables:
            o, ln = f.tables[tag]
            tables[tag] = d[o:o + ln]
    head = bytearray(tables["head"])
    head[8:12] = b"\0\0\0\0"
    head[50:52] = struct.pack(">h", 1)
    tables["head"] = bytes(head)
    tables["loca"] = struct.pack(f">{len(newloca)}I", *newloca)
    tables["glyf"] = bytes(glyf)
    tags = sorted(tables)
    out = bytearray(struct.pack(">IHHHH", 0x00010000, len(tags), 0, 0, 0))
    pos = 12 + 16 * len(tags)
    recs, body = bytearray(), bytearray()
    for tag in tags:
        t = tables[tag]
        cs = sum(struct.unpack(f">{(len(t) + 3) // 4}I", t + b"\0" * ((4 - len(t) % 4) % 4))) & 0xFFFFFFFF
        recs += struct.pack(">4sIII", tag.encode("latin-1"), cs, pos + len(body), len(t))
        body += t + b"\0" * ((4 - len(t) % 4) % 4)
    return bytes(out + recs + body)


def _fc_match(pattern: str) -> Optional[str]:
    fc = shutil.which("fc-match")
    if not fc:
        return None
    try:
        r = subprocess.run([fc, "-f", "%{file}", pattern], capture_output=True, text=True, timeout=8)
        f = (r.stdout or "").strip()
        return f if f and Path(f).is_file() else None
    except Exception:
        return None


REGULAR = ["/System/Library/Fonts/Supplemental/Arial.ttf", "/Library/Fonts/Arial.ttf",
           "/usr/share/fonts/truetype/msttcorefonts/Arial.ttf", "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
           "/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf", "/usr/share/fonts/liberation-sans/LiberationSans-Regular.ttf",
           "/usr/share/fonts/liberation/LiberationSans-Regular.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
           "/usr/share/fonts/dejavu/DejaVuSans.ttf", "/usr/share/fonts/TTF/DejaVuSans.ttf", "/usr/share/fonts/dejavu-sans-fonts/DejaVuSans.ttf",
           "/usr/share/fonts/truetype/freefont/FreeSans.ttf", "/usr/share/fonts/truetype/noto/NotoSans-Regular.ttf",
           "C:/Windows/Fonts/arial.ttf"]
BOLD = ["/System/Library/Fonts/Supplemental/Arial Bold.ttf", "/Library/Fonts/Arial Bold.ttf",
        "/usr/share/fonts/truetype/msttcorefonts/Arial_Bold.ttf", "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
        "/usr/share/fonts/truetype/liberation2/LiberationSans-Bold.ttf", "/usr/share/fonts/liberation-sans/LiberationSans-Bold.ttf",
        "/usr/share/fonts/liberation/LiberationSans-Bold.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "/usr/share/fonts/dejavu/DejaVuSans-Bold.ttf", "/usr/share/fonts/TTF/DejaVuSans-Bold.ttf",
        "/usr/share/fonts/dejavu-sans-fonts/DejaVuSans-Bold.ttf", "/usr/share/fonts/truetype/freefont/FreeSansBold.ttf",
        "/usr/share/fonts/truetype/noto/NotoSans-Bold.ttf", "C:/Windows/Fonts/arialbd.ttf"]
CJK = ["/System/Library/Fonts/Supplemental/Arial Unicode.ttf", "/Library/Fonts/Arial Unicode.ttf",
       "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", "/usr/share/fonts/wqy-microhei/wqy-microhei.ttc",
       "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc", "/usr/share/fonts/wqy-zenhei/wqy-zenhei.ttc",
       "/usr/share/fonts/truetype/arphic/uming.ttc", "/usr/share/fonts/truetype/arphic/ukai.ttc",
       "/usr/share/fonts/truetype/droid/DroidSansFallbackFull.ttf", "/usr/share/fonts/truetype/droid/DroidSansFallback.ttf",
       "/System/Library/Fonts/STHeiti Medium.ttc", "/System/Library/Fonts/STHeiti Light.ttc", "C:/Windows/Fonts/simhei.ttf",
       "C:/Windows/Fonts/msyh.ttc"]


_SCAN: Optional[List[str]] = None


def _scanned(kind: str) -> List[str]:
    """TrueType files found on this machine outside the fixed lists: font folders (bounded walk) and fonts that
    Python packages ship (matplotlib's DejaVu Sans, reportlab's Vera), so a bare container still embeds a font."""
    global _SCAN
    if _SCAN is None:
        import os
        import sys
        found: List[str] = []
        for sp in sys.path:
            for rel in ("matplotlib/mpl-data/fonts/ttf", "reportlab/fonts"):
                d = Path(sp or ".") / rel
                if d.is_dir():
                    found += [str(x) for x in sorted(d.glob("*.ttf"))]
        n = 0
        for root in ("/usr/share/fonts", "/usr/local/share/fonts", os.path.expanduser("~/.fonts"),
                     os.path.expanduser("~/.local/share/fonts"), "/Library/Fonts", "C:/Windows/Fonts"):
            if not os.path.isdir(root):
                continue
            for dp, _, fs in os.walk(root):
                for f in fs:
                    n += 1
                    if f.lower().endswith((".ttf", ".ttc")):
                        found.append(os.path.join(dp, f))
                if n > 6000:
                    break
        _SCAN = found
    low = [(f, Path(f).name.lower()) for f in _SCAN]
    styled = ("italic", "oblique", "light", "thin", "condensed", "mono", "serif", "black", "narrow")
    if kind == "bold":
        pick = [f for f, nm in low if "bold" in nm and not any(t in nm for t in styled)]
    elif kind == "cjk":
        pick = [f for f, nm in low if any(t in nm for t in ("cjk", "wqy", "droid", "hei", "song", "ming", "kai", "noto", "unifont"))]
    else:
        pick = [f for f, nm in low if "bold" not in nm and not any(t in nm for t in styled)]
    return sorted(pick, key=lambda f: (0 if "sans" in f.lower() or "arial" in f.lower() else 1, len(f)))[:40]


def _load_first(cands: List[str], probe: str = "A") -> Optional[TTF]:
    for c in cands:
        if c and Path(c).is_file():
            try:
                f = TTF(c)
                if all(f.gid(ch) for ch in probe):
                    return f
            except Exception:
                continue
    return None


class Fonts:
    """Embedded faces when TrueType files exist, else base-14 Helvetica + STSong-Light (not embedded)."""

    def __init__(self, need_cjk: bool) -> None:
        self.regular = _load_first(REGULAR + [_fc_match("Arial"), _fc_match("sans-serif")]) or _load_first(_scanned("regular"))
        self.bold = (_load_first(BOLD + [_fc_match("Arial:bold"), _fc_match("sans-serif:bold")]) or _load_first(_scanned("bold"))) \
            if self.regular else None
        self.cjk = (_load_first(CJK + [_fc_match(":lang=zh-cn"), _fc_match(":lang=zh")], probe="中")
                    or _load_first(_scanned("cjk"), probe="中")) if need_cjk else None
        self.used: Dict[str, Dict[int, str]] = {}   # font key -> gid -> char
        self.missing: set = set()                     # characters drawn as "?" (no font had them)

    def faces(self, bold: bool) -> List[Tuple[str, Any]]:
        out = []
        if bold and self.bold:
            out.append(("B", self.bold))
        if self.regular:
            out.append(("R", self.regular))
        if self.cjk:
            out.append(("C", self.cjk))
        return out

    def layout(self, text: str, bold: bool) -> List[Tuple[str, str, float, bool]]:
        """-> [(font key, encoded hex, width in 1000-units, faux_bold)]"""
        segs: List[List[Any]] = []
        faces = self.faces(bold)
        for ch in text:
            key, code, w, fb = None, "", 0.0, False
            for k, f in faces:
                g = f.gid(ch)
                if g:
                    key, code, w = k, f"{g:04X}", f.width(g)
                    fb = bold and k != "B"
                    self.used.setdefault(k, {})[g] = ch
                    break
            if key is None and not faces:              # base-14 fallback
                if _is_cjk(ch):
                    key, code, w = "S", f"{ord(ch):04X}", 1000.0
                    self.used.setdefault("S", {})[ord(ch)] = ch
                else:
                    c2 = TRANSLIT.get(ch, ch)
                    try:
                        bs = c2.encode("cp1252")
                    except UnicodeEncodeError:
                        bs = b"?"
                        self.missing.add(ch)
                    key = "HB" if bold else "H"
                    self.used.setdefault(key, {})
                    tab = _HELVB if bold else _HELV
                    code = bs.hex().upper()
                    w = sum(tab[b - 32] if 32 <= b <= 126 else 556 for b in bs)
            if key is None:                            # glyph in none of the faces
                c2 = TRANSLIT.get(ch, "?")
                if c2 == "?" and not ch.isspace():
                    self.missing.add(ch)
                k, f = faces[0]
                code = ""
                for c3 in c2:
                    g = f.gid(c3) or f.gid("?")
                    self.used.setdefault(k, {})[g] = c3
                    code += f"{g:04X}"
                    w += f.width(g)
                key = k
            if segs and segs[-1][0] == key and segs[-1][3] == fb:
                segs[-1][1] += code
                segs[-1][2] += w
            else:
                segs.append([key, code, w, fb])
        return [tuple(s) for s in segs]  # type: ignore


# --------------------------------------------------------------------------- geometry helpers
def _num(v: Any, default: float = 0.0) -> float:
    if v is None:
        return default
    m = re.match(r"\s*(" + NUM + r")\s*(px|pt|mm|cm|in|em|%)?", str(v))
    if not m:
        return default
    x = float(m.group(1))
    u = m.group(2) or ""
    return x * {"pt": 96 / 72, "mm": 96 / 25.4, "cm": 96 / 2.54, "in": 96.0, "em": 16.0}.get(u, 1.0)


def _color(v: Optional[str]) -> Optional[Tuple[float, float, float]]:
    if v is None:
        return None
    v = v.strip().lower()
    if v in ("none", "transparent", ""):
        return None
    if v.startswith("url("):
        return (0.6, 0.6, 0.6)
    if v.startswith("#"):
        h = v[1:]
        if len(h) in (3, 4):
            h = "".join(c * 2 for c in h[:3])
        try:
            return (int(h[0:2], 16) / 255, int(h[2:4], 16) / 255, int(h[4:6], 16) / 255)
        except ValueError:
            return (0, 0, 0)
    m = re.match(r"rgba?\(([^)]*)\)", v)
    if m:
        parts = [p.strip() for p in m.group(1).split(",")][:3]
        vals = []
        for p in parts:
            vals.append(float(p[:-1]) / 100 if p.endswith("%") else _num(p) / 255)
        while len(vals) < 3:
            vals.append(0.0)
        return tuple(max(0.0, min(1.0, x)) for x in vals)  # type: ignore
    if v == "currentcolor":
        return (0, 0, 0)
    c = NAMED.get(v)
    return tuple(x / 255 for x in c) if c else (0, 0, 0)  # type: ignore


def _mul(m: List[float], n: List[float]) -> List[float]:
    a, b, c, d, e, f = m
    A, B, C, D, E, F = n
    return [a * A + c * B, b * A + d * B, a * C + c * D, b * C + d * D, a * E + c * F + e, b * E + d * F + f]


def _transform(s: Optional[str]) -> Optional[List[float]]:
    if not s:
        return None
    m = [1.0, 0.0, 0.0, 1.0, 0.0, 0.0]
    for name, args in re.findall(r"(matrix|translate|scale|rotate|skewX|skewY)\s*\(([^)]*)\)", s):
        a = [float(x) for x in re.findall(NUM, args)]
        if name == "matrix" and len(a) == 6:
            t = a
        elif name == "translate" and a:
            t = [1, 0, 0, 1, a[0], a[1] if len(a) > 1 else 0]
        elif name == "scale" and a:
            t = [a[0], 0, 0, a[1] if len(a) > 1 else a[0], 0, 0]
        elif name == "rotate" and a:
            r = math.radians(a[0])
            t = [math.cos(r), math.sin(r), -math.sin(r), math.cos(r), 0, 0]
            if len(a) == 3:
                t = _mul(_mul([1, 0, 0, 1, a[1], a[2]], t), [1, 0, 0, 1, -a[1], -a[2]])
        elif name == "skewX" and a:
            t = [1, 0, math.tan(math.radians(a[0])), 1, 0, 0]
        elif name == "skewY" and a:
            t = [1, math.tan(math.radians(a[0])), 0, 1, 0, 0]
        else:
            continue
        m = _mul(m, [float(x) for x in t])
    return m


def _arc(x1: float, y1: float, rx: float, ry: float, phi: float, fa: int, fs: int, x2: float, y2: float) -> List[List[float]]:
    """SVG elliptical arc -> cubic segments [[c1x,c1y,c2x,c2y,x,y], ...] (SVG spec F.6.5)."""
    if rx == 0 or ry == 0:
        return [[x1, y1, x2, y2, x2, y2]]
    rx, ry = abs(rx), abs(ry)
    cp, sp = math.cos(math.radians(phi)), math.sin(math.radians(phi))
    dx, dy = (x1 - x2) / 2, (y1 - y2) / 2
    x1p, y1p = cp * dx + sp * dy, -sp * dx + cp * dy
    lam = (x1p / rx) ** 2 + (y1p / ry) ** 2
    if lam > 1:
        rx, ry = rx * math.sqrt(lam), ry * math.sqrt(lam)
    num = rx * rx * ry * ry - rx * rx * y1p * y1p - ry * ry * x1p * x1p
    den = rx * rx * y1p * y1p + ry * ry * x1p * x1p
    co = math.sqrt(max(0.0, num / den)) if den else 0.0
    if fa == fs:
        co = -co
    cxp, cyp = co * rx * y1p / ry, -co * ry * x1p / rx
    cx, cy = cp * cxp - sp * cyp + (x1 + x2) / 2, sp * cxp + cp * cyp + (y1 + y2) / 2

    def ang(ux: float, uy: float, vx: float, vy: float) -> float:
        a = math.atan2(ux * vy - uy * vx, ux * vx + uy * vy)
        return a

    t1 = ang(1, 0, (x1p - cxp) / rx, (y1p - cyp) / ry)
    dt = ang((x1p - cxp) / rx, (y1p - cyp) / ry, (-x1p - cxp) / rx, (-y1p - cyp) / ry)
    if not fs and dt > 0:
        dt -= 2 * math.pi
    elif fs and dt < 0:
        dt += 2 * math.pi
    n = max(1, int(math.ceil(abs(dt) / (math.pi / 2) - 1e-9)))
    d = dt / n
    k = 4 / 3 * math.tan(d / 4)
    out = []
    t = t1
    for _ in range(n):
        c1, s1, c2, s2 = math.cos(t), math.sin(t), math.cos(t + d), math.sin(t + d)
        p1 = (c1 - k * s1, s1 + k * c1)
        p2 = (c2 + k * s2, s2 - k * c2)
        p3 = (c2, s2)
        seg = []
        for (ux, uy) in (p1, p2, p3):
            X, Y = ux * rx, uy * ry
            seg += [cp * X - sp * Y + cx, sp * X + cp * Y + cy]
        out.append(seg)
        t += d
    return out


def _path(d: str) -> Tuple[List[str], List[Tuple[float, float]]]:
    """SVG path data -> PDF path operators + the vertex list (for marker directions)."""
    toks = re.findall(r"[A-Za-z]|" + NUM, d or "")
    ops: List[str] = []
    pts: List[Tuple[float, float]] = []
    i, cmd = 0, ""
    cx = cy = sx = sy = 0.0
    lcx = lcy = None  # last control point (for S/T)
    last = ""

    def nums(k: int) -> Optional[List[float]]:
        nonlocal i
        if i + k > len(toks) or any(re.match(r"[A-Za-z]", t) for t in toks[i:i + k]):
            return None
        v = [float(t) for t in toks[i:i + k]]
        i += k
        return v

    while i < len(toks):
        t = toks[i]
        if re.match(r"[A-Za-z]", t):
            cmd = t
            i += 1
            if cmd in "Zz":
                ops.append("h")
                cx, cy = sx, sy
                pts.append((cx, cy))
                last = "Z"
                continue
        if not cmd:
            break
        rel = cmd.islower()
        C = cmd.upper()
        if C == "M":
            v = nums(2)
            if v is None:
                break
            x, y = (v[0] + cx, v[1] + cy) if rel else (v[0], v[1])
            ops.append(f"{x:.3f} {y:.3f} m")
            cx, cy, sx, sy = x, y, x, y
            pts.append((x, y))
            cmd = "l" if rel else "L"
            lcx = lcy = None
        elif C in "LHV":
            v = nums(1 if C in "HV" else 2)
            if v is None:
                break
            if C == "L":
                x, y = (v[0] + cx, v[1] + cy) if rel else (v[0], v[1])
            elif C == "H":
                x, y = (v[0] + cx if rel else v[0]), cy
            else:
                x, y = cx, (v[0] + cy if rel else v[0])
            ops.append(f"{x:.3f} {y:.3f} l")
            cx, cy = x, y
            pts.append((x, y))
            lcx = lcy = None
        elif C in "CS":
            v = nums(6 if C == "C" else 4)
            if v is None:
                break
            if rel:
                v = [v[j] + (cx if j % 2 == 0 else cy) for j in range(len(v))]
            if C == "S":
                x1, y1 = (2 * cx - lcx, 2 * cy - lcy) if lcx is not None and last in "CS" else (cx, cy)
                v = [x1, y1] + v
            ops.append(" ".join(f"{q:.3f}" for q in v) + " c")
            pts += [(v[2], v[3]), (v[4], v[5])]
            lcx, lcy = v[2], v[3]
            cx, cy = v[4], v[5]
        elif C in "QT":
            v = nums(4 if C == "Q" else 2)
            if v is None:
                break
            if rel:
                v = [v[j] + (cx if j % 2 == 0 else cy) for j in range(len(v))]
            if C == "T":
                qx, qy = (2 * cx - lcx, 2 * cy - lcy) if lcx is not None and last in "QT" else (cx, cy)
                v = [qx, qy] + v
            qx, qy, x, y = v
            c1 = (cx + 2 / 3 * (qx - cx), cy + 2 / 3 * (qy - cy))
            c2 = (x + 2 / 3 * (qx - x), y + 2 / 3 * (qy - y))
            ops.append(f"{c1[0]:.3f} {c1[1]:.3f} {c2[0]:.3f} {c2[1]:.3f} {x:.3f} {y:.3f} c")
            pts += [(qx, qy), (x, y)]
            lcx, lcy = qx, qy
            cx, cy = x, y
        elif C == "A":
            v = nums(7)
            if v is None:
                break
            x, y = (v[5] + cx, v[6] + cy) if rel else (v[5], v[6])
            for seg in _arc(cx, cy, v[0], v[1], v[2], int(v[3]), int(v[4]), x, y):
                ops.append(" ".join(f"{q:.3f}" for q in seg) + " c")
                pts += [(seg[2], seg[3]), (seg[4], seg[5])]
            cx, cy = x, y
            lcx = lcy = None
        else:
            i += 1
        last = C
    return ops, pts


def _ellipse_ops(cx: float, cy: float, rx: float, ry: float) -> List[str]:
    k = 0.5522847498
    return [f"{cx + rx:.3f} {cy:.3f} m",
            f"{cx + rx:.3f} {cy + k * ry:.3f} {cx + k * rx:.3f} {cy + ry:.3f} {cx:.3f} {cy + ry:.3f} c",
            f"{cx - k * rx:.3f} {cy + ry:.3f} {cx - rx:.3f} {cy + k * ry:.3f} {cx - rx:.3f} {cy:.3f} c",
            f"{cx - rx:.3f} {cy - k * ry:.3f} {cx - k * rx:.3f} {cy - ry:.3f} {cx:.3f} {cy - ry:.3f} c",
            f"{cx + k * rx:.3f} {cy - ry:.3f} {cx + rx:.3f} {cy - k * ry:.3f} {cx + rx:.3f} {cy:.3f} c", "h"]


def _rect_ops(x: float, y: float, w: float, h: float, rx: float, ry: float) -> List[str]:
    if w <= 0 or h <= 0:
        return []
    rx, ry = min(rx, w / 2), min(ry, h / 2)
    if rx <= 0 or ry <= 0:
        return [f"{x:.3f} {y:.3f} {w:.3f} {h:.3f} re"]
    k = 0.5522847498
    return [f"{x + rx:.3f} {y:.3f} m", f"{x + w - rx:.3f} {y:.3f} l",
            f"{x + w - rx + k * rx:.3f} {y:.3f} {x + w:.3f} {y + ry - k * ry:.3f} {x + w:.3f} {y + ry:.3f} c",
            f"{x + w:.3f} {y + h - ry:.3f} l",
            f"{x + w:.3f} {y + h - ry + k * ry:.3f} {x + w - rx + k * rx:.3f} {y + h:.3f} {x + w - rx:.3f} {y + h:.3f} c",
            f"{x + rx:.3f} {y + h:.3f} l",
            f"{x + rx - k * rx:.3f} {y + h:.3f} {x:.3f} {y + h - ry + k * ry:.3f} {x:.3f} {y + h - ry:.3f} c",
            f"{x:.3f} {y + ry:.3f} l",
            f"{x:.3f} {y + ry - k * ry:.3f} {x + rx - k * rx:.3f} {y:.3f} {x + rx:.3f} {y:.3f} c", "h"]


# --------------------------------------------------------------------------- renderer
def _decode_image(data: bytes) -> Optional[Dict[str, Any]]:
    if data[:2] == b"\xff\xd8":   # JPEG: find the frame header for size and components
        i = 2
        while i + 9 < len(data):
            if data[i] != 0xFF:
                i += 1
                continue
            mk = data[i + 1]
            if mk in (0xC0, 0xC1, 0xC2):
                h, w = struct.unpack(">HH", data[i + 5:i + 9])
                n = data[i + 9]
                return {"kind": "jpeg", "w": w, "h": h, "n": n, "data": data}
            if mk in (0xD8, 0x01) or 0xD0 <= mk <= 0xD7:
                i += 2
                continue
            i += 2 + struct.unpack(">H", data[i + 2:i + 4])[0]
        return None
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        return _decode_png(data)
    return None


def _unfilter(raw: bytes, k: int, rows: int, stride: int, bpp: int) -> Tuple[List[bytearray], int]:
    out: List[bytearray] = []
    prev = bytearray(stride)
    for _ in range(rows):
        ft = raw[k]
        line = bytearray(raw[k + 1:k + 1 + stride])
        k += 1 + stride
        if len(line) < stride:
            raise ValueError("truncated PNG data")
        for x in range(stride):
            a = line[x - bpp] if x >= bpp else 0
            b = prev[x]
            if ft == 1:
                line[x] = (line[x] + a) & 255
            elif ft == 2:
                line[x] = (line[x] + b) & 255
            elif ft == 3:
                line[x] = (line[x] + ((a + b) >> 1)) & 255
            elif ft == 4:
                c = prev[x - bpp] if x >= bpp else 0
                pp = a + b - c
                pa, pb, pc = abs(pp - a), abs(pp - b), abs(pp - c)
                line[x] = (line[x] + (a if pa <= pb and pa <= pc else (b if pb <= pc else c))) & 255
        out.append(line)
        prev = line
    return out, k


def _samples(line: bytearray, n: int, depth: int) -> List[int]:
    """n samples of `depth` bits (1/2/4/8/16) from one unfiltered scanline; 16-bit keeps the high byte."""
    if depth == 8:
        return list(line[:n])
    if depth == 16:
        return [(line[2 * i] << 8) | line[2 * i + 1] for i in range(n)]
    per, mask = 8 // depth, (1 << depth) - 1
    return [(line[i // per] >> (8 - depth * (i % per + 1))) & mask for i in range(n)]


def _decode_png(data: bytes) -> Optional[Dict[str, Any]]:
    """Any standard PNG: bit depth 1-16, grey / RGB / palette / alpha, Adam7 interlace, tRNS."""
    pos, idat, w, h, ctype, depth, inter, plte, trns = 8, b"", 0, 0, 2, 8, 0, b"", b""
    while pos + 8 <= len(data):
        ln = struct.unpack(">I", data[pos:pos + 4])[0]
        typ, body = data[pos + 4:pos + 8], data[pos + 8:pos + 8 + ln]
        if typ == b"IHDR":
            w, h = struct.unpack(">II", body[:8])
            depth, ctype, inter = body[8], body[9], body[12]
        elif typ == b"PLTE":
            plte = body
        elif typ == b"tRNS":
            trns = body
        elif typ == b"IDAT":
            idat += body
        elif typ == b"IEND":
            break
        pos += 12 + ln
    if ctype not in (0, 2, 3, 4, 6) or depth not in (1, 2, 4, 8, 16) or not w or not h or w * h > 40_000_000:
        return None
    ch = {0: 1, 2: 3, 3: 1, 4: 2, 6: 4}[ctype]
    raw = zlib.decompress(idat)
    bpp = max(1, ch * depth // 8)
    px: List[List[int]] = [[0] * (w * ch) for _ in range(h)]   # one sample list per row
    passes = ([(0, 0, 8, 8), (4, 0, 8, 8), (0, 4, 4, 8), (2, 0, 4, 4), (0, 2, 2, 4), (1, 0, 2, 2), (0, 1, 1, 2)]
              if inter else [(0, 0, 1, 1)])
    k = 0
    for x0, y0, dx, dy in passes:
        pw, ph = (w - x0 + dx - 1) // dx, (h - y0 + dy - 1) // dy
        if pw <= 0 or ph <= 0:
            continue
        stride = (pw * ch * depth + 7) // 8
        rows, k = _unfilter(raw, k, ph, stride, bpp)
        for j, line in enumerate(rows):
            smp = _samples(line, pw * ch, depth)
            row = px[y0 + j * dy]
            for i in range(pw):
                xx = (x0 + i * dx) * ch
                row[xx:xx + ch] = smp[i * ch:(i + 1) * ch]
    scale = 255 // ((1 << depth) - 1) if depth < 8 and ctype != 3 else 1

    def to8(v: int) -> int:
        return v >> 8 if depth == 16 else v * scale
    col, alpha = bytearray(), bytearray()
    has_alpha = ctype in (4, 6) or bool(trns)
    tkey = None
    if trns and ctype in (0, 2):   # tRNS: one 16-bit big-endian sample value per channel, compared with raw samples
        tkey = tuple(int.from_bytes(trns[j:j + 2], "big") for j in range(0, len(trns) - 1, 2))
    for row in px:
        if ctype == 3:
            for v in row:
                col += plte[3 * v:3 * v + 3] or b"\x00\x00\x00"
                alpha.append(trns[v] if v < len(trns) else 255)
            continue
        n = 1 if ctype in (0, 4) else 3
        for i in range(0, len(row), ch):
            col += bytes(to8(v) for v in row[i:i + n])
            if ctype in (4, 6):
                alpha.append(row[i + n] >> 8 if depth == 16 else row[i + n])
            elif tkey is not None:
                alpha.append(0 if tuple(row[i:i + n]) == tkey else 255)
    n = 3 if ctype in (2, 3, 6) else 1
    return {"kind": "raw", "w": w, "h": h, "n": n, "data": bytes(col),
            "alpha": bytes(alpha) if has_alpha and alpha else None}


def _css_rules(root: Any) -> List[Tuple[Tuple[int, int, int, int], str, str, List[str], Dict[str, str]]]:
    """Rules of the SVG's <style> sheets with simple selectors (tag, .class, #id, combined; comma lists).
    Selectors with combinators or pseudo-classes are skipped."""
    text = "".join((el.text or "") for el in root.iter() if isinstance(el.tag, str) and el.tag.rsplit("}", 1)[-1] == "style")
    text = re.sub(r"/\*.*?\*/", "", text, flags=re.S)
    text = re.sub(r"@[a-zA-Z-]+[^{;]*;", "", text)
    out = []
    order = 0
    for m in re.finditer(r"([^{}]+)\{([^{}]*)\}", text):
        decls: Dict[str, str] = {}
        for d in m.group(2).split(";"):
            if ":" in d:
                k, v = d.split(":", 1)
                decls[k.strip().lower()] = re.sub(r"\s*!important\s*$", "", v.strip())
        for sel in m.group(1).split(","):
            sel = sel.strip()
            mm = re.fullmatch(r"([A-Za-z][\w-]*|\*)?((?:[.#][\w-]+)*)", sel)
            if not sel or not mm:
                continue
            tag = mm.group(1) or "*"
            ids = re.findall(r"#([\w-]+)", mm.group(2))
            classes = re.findall(r"\.([\w-]+)", mm.group(2))
            order += 1
            out.append(((len(ids), len(classes), 0 if tag == "*" else 1, order), tag, ids[0] if ids else "", classes, decls))
    out.sort(key=lambda r: r[0])
    return out


def _css_for(rules: List[Any], el: Any) -> Dict[str, str]:
    if not rules or not isinstance(el.tag, str):
        return {}
    tag = el.tag.rsplit("}", 1)[-1]
    cls = set((el.get("class") or "").split())
    res: Dict[str, str] = {}
    for _, t, i, classes, decls in rules:
        if (t == "*" or t == tag) and (not i or el.get("id") == i) and all(c in cls for c in classes):
            res.update(decls)
    return res


class _Writer:
    def __init__(self, root: Any, fonts: Fonts, base_dir: Optional[Path] = None) -> None:
        self.root, self.fonts = root, fonts
        self.out: List[str] = []
        self.gs: Dict[Tuple[float, float], str] = {}
        self.ids = {el.get("id"): el for el in root.iter() if el.get("id")}
        self.base_dir = base_dir
        self.images: List[Dict[str, Any]] = []
        self.images_skipped = 0
        self.unclipped = 0
        self.css = _css_rules(root)

    def _image(self, el: Any) -> None:
        """<image>: JPEG passes through (DCTDecode); 8-bit PNG is re-encoded (alpha -> SMask)."""
        href = el.get("{http://www.w3.org/1999/xlink}href") or el.get("href") or ""
        data = b""
        try:
            if href.startswith("data:"):
                import base64
                head, _, body = href.partition(",")
                data = base64.b64decode(body) if ";base64" in head else body.encode("latin-1")
            elif href and self.base_dir is not None and not re.match(r"^[A-Za-z][A-Za-z0-9+.-]*:", href):
                f = (self.base_dir / href).resolve()
                if f.is_file():
                    data = f.read_bytes()
        except Exception:
            data = b""
        img = _decode_image(data) if data else None
        if img is None:
            self.images_skipped += 1
            return
        x, y = _num(el.get("x")), _num(el.get("y"))
        w = _num(el.get("width"), img["w"])
        h = _num(el.get("height"), img["h"])
        if w <= 0 or h <= 0:
            return
        par = (el.get("preserveAspectRatio") or "xMidYMid meet").strip()
        if not par.startswith("none"):
            sc = min(w / img["w"], h / img["h"])
            dw, dh = img["w"] * sc, img["h"] * sc
            x, y, w, h = x + (w - dw) / 2, y + (h - dh) / 2, dw, dh
        img["name"] = f"Im{len(self.images)}"
        self.images.append(img)
        self.out.append(f"q {w:.3f} 0 0 {-h:.3f} {x:.3f} {y + h:.3f} cm /{img['name']} Do Q")

    def _style(self, parent: Dict[str, str], el: Any) -> Dict[str, str]:
        st = {k: v for k, v in parent.items() if k in INHERITED}
        for k, v in el.attrib.items():
            k = k.rsplit("}", 1)[-1]
            if k != "style":
                st[k] = v
        st.update(_css_for(self.css, el))     # stylesheet beats presentation attributes, inline style beats both
        for decl in (el.get("style") or "").split(";"):
            if ":" in decl:
                k, v = decl.split(":", 1)
                st[k.strip()] = v.strip()
        op = parent.get("_opacity", "1")
        st["_opacity"] = str(_num(op, 1.0) * _num(el.get("opacity") or _inline(el, "opacity") or "1", 1.0))
        return st

    def _alpha(self, fa: float, sa: float) -> None:
        fa, sa = round(max(0.0, min(1.0, fa)), 3), round(max(0.0, min(1.0, sa)), 3)
        if fa >= 0.999 and sa >= 0.999 and not self.gs:
            return
        key = (fa, sa)
        if key not in self.gs:
            self.gs[key] = f"GS{len(self.gs) + 1}"
        self.out.append(f"/{self.gs[key]} gs")

    def _paint(self, ops: List[str], st: Dict[str, str], closed_default_fill: bool = True) -> None:
        if not ops:
            return
        fill = _color(st.get("fill", "black" if closed_default_fill else "none"))
        stroke = _color(st.get("stroke", "none"))
        sw = _num(st.get("stroke-width"), 1.0)
        if stroke is not None and sw <= 0:
            stroke = None
        if fill is None and stroke is None:
            return
        op = _num(st.get("_opacity"), 1.0)
        self.out.append("q")
        self._alpha(op * _num(st.get("fill-opacity"), 1.0), op * _num(st.get("stroke-opacity"), 1.0))
        if fill is not None:
            self.out.append("%.4f %.4f %.4f rg" % fill)
        if stroke is not None:
            self.out.append("%.4f %.4f %.4f RG" % stroke)
            self.out.append(f"{sw:.3f} w")
            self.out.append(f"{ {'round': 1, 'square': 2}.get(st.get('stroke-linecap', ''), 0)} J")
            self.out.append(f"{ {'round': 1, 'bevel': 2}.get(st.get('stroke-linejoin', ''), 0)} j")
            self.out.append(f"{_num(st.get('stroke-miterlimit'), 4.0):.2f} M")
            da = st.get("stroke-dasharray", "none")
            vals = [abs(float(x)) for x in re.findall(NUM, da)] if da and da != "none" else []
            if vals and sum(vals) > 0:
                if len(vals) % 2:
                    vals = vals * 2
                self.out.append("[" + " ".join(f"{v:.3f}" for v in vals) + f"] {_num(st.get('stroke-dashoffset'), 0):.3f} d")
        self.out += ops
        eo = "*" if st.get("fill-rule") == "evenodd" else ""
        self.out.append(("B" + eo) if fill is not None and stroke is not None else (("f" + eo) if fill is not None else "S"))
        self.out.append("Q")

    def _markers(self, st: Dict[str, str], pts: List[Tuple[float, float]]) -> None:
        if len(pts) < 2:
            return
        sw = _num(st.get("stroke-width"), 1.0)
        for which in ("marker-start", "marker-end"):
            ref = st.get(which)
            m = re.match(r"url\(\s*#([^)]+)\)", ref or "")
            if not m or m.group(1).strip() not in self.ids:
                continue
            mk = self.ids[m.group(1).strip()]
            if which == "marker-end":
                (x0, y0), (x1, y1) = next(((pts[k - 1], pts[-1]) for k in range(len(pts) - 1, 0, -1) if pts[k - 1] != pts[-1]),
                                          (pts[-2], pts[-1]))
                P, ang = (x1, y1), math.atan2(y1 - y0, x1 - x0)
            else:
                (x0, y0), (x1, y1) = pts[0], next((p for p in pts[1:] if p != pts[0]), pts[1])
                P, ang = (x0, y0), math.atan2(y1 - y0, x1 - x0)
            orient = mk.get("orient", "0")
            if orient == "auto-start-reverse" and which == "marker-start":
                ang += math.pi
            elif orient not in ("auto", "auto-start-reverse"):
                ang = math.radians(_num(orient, 0.0))
            k = sw if mk.get("markerUnits", "strokeWidth") == "strokeWidth" else 1.0
            mw, mh = _num(mk.get("markerWidth"), 3.0), _num(mk.get("markerHeight"), 3.0)
            vb = [float(x) for x in re.findall(NUM, mk.get("viewBox") or "")]
            s = min(mw / vb[2], mh / vb[3]) if len(vb) == 4 and vb[2] and vb[3] else 1.0
            M = [1, 0, 0, 1, P[0], P[1]]
            M = _mul(M, [math.cos(ang), math.sin(ang), -math.sin(ang), math.cos(ang), 0, 0])
            M = _mul(M, [k * s, 0, 0, k * s, 0, 0])
            M = _mul(M, [1, 0, 0, 1, -_num(mk.get("refX"), 0.0), -_num(mk.get("refY"), 0.0)])
            self.out.append("q " + " ".join(f"{v:.5f}" for v in M) + " cm")
            mst = self._style({"fill": "black"}, mk)
            for ch in mk:
                self.render(ch, mst)
            self.out.append("Q")

    def _text(self, el: Any, st: Dict[str, str]) -> None:
        fill = _color(st.get("fill", "black"))
        if fill is None:
            return
        size = _num(st.get("font-size"), 16.0)
        x, y = _num(el.get("x")), _num(el.get("y"))
        chunks: List[List[Any]] = [[x, y, [(el.text or "", st)]]]
        for c in el:
            if c.tag.rsplit("}", 1)[-1] != "tspan":
                if c.tail:
                    chunks[-1][2].append((c.tail, st))
                continue
            cst = self._style(st, c)
            nx = _num(c.get("x")) if c.get("x") is not None else None
            ny = _num(c.get("y")) if c.get("y") is not None else None
            dy = _num(c.get("dy"), 0.0) if c.get("dy") is not None else 0.0
            dx = _num(c.get("dx"), 0.0) if c.get("dx") is not None else 0.0
            if nx is not None or ny is not None or dy:
                cx = nx if nx is not None else chunks[-1][0] + dx
                cy = (ny if ny is not None else chunks[-1][1]) + dy
                chunks.append([cx, cy, []])
            chunks[-1][2].append(("".join(c.itertext()), cst))
            if c.tail:
                chunks[-1][2].append((c.tail, st))
        for cx, cy, runs in chunks:
            laid = []
            total = 0.0
            for txt, rst in runs:
                txt = re.sub(r"\s+", " ", txt)
                if not txt:
                    continue
                rsize = _num(rst.get("font-size"), size)
                bold = str(rst.get("font-weight", "normal")).lower() in ("bold", "bolder") or \
                    (str(rst.get("font-weight", "")).isdigit() and int(rst.get("font-weight")) >= 600)
                segs = self.fonts.layout(txt, bold)
                w = sum(s[2] for s in segs) * rsize / 1000.0
                laid.append((segs, rsize, rst, w))
                total += w
            if not laid:
                continue
            if laid[0][0] and laid[0][0][0]:
                pass
            anchor = (laid[0][2].get("text-anchor") or st.get("text-anchor") or "start").strip()
            px = cx - (total / 2 if anchor == "middle" else (total if anchor == "end" else 0.0))
            base = st.get("dominant-baseline", "")
            py = cy + (0.35 * size if base in ("middle", "central") else (0.8 * size if base in ("hanging", "text-before-edge") else 0.0))
            for segs, rsize, rst, w in laid:
                col = _color(rst.get("fill", "black")) or fill
                op = _num(rst.get("_opacity"), 1.0) * _num(rst.get("fill-opacity"), 1.0)
                self.out.append("q")
                self._alpha(op, 1.0)
                self.out.append("%.4f %.4f %.4f rg" % col)
                self.out.append("BT")
                for key, hexs, wu, faux in segs:
                    if faux:
                        self.out.append("%.4f %.4f %.4f RG 2 Tr %.3f w" % (col + (rsize * 0.035,)))
                    else:
                        self.out.append("0 Tr")
                    self.out.append(f"/F{key} 1 Tf {rsize:.3f} 0 0 {-rsize:.3f} {px:.3f} {py:.3f} Tm <{hexs}> Tj")
                    px += wu * rsize / 1000.0
                self.out.append("ET Q")

    def render(self, el: Any, parent: Dict[str, str]) -> None:
        tag = el.tag.rsplit("}", 1)[-1] if isinstance(el.tag, str) else ""
        if not tag or tag in SKIP:
            return
        st = self._style(parent, el)
        if st.get("display") == "none" or st.get("visibility") in ("hidden", "collapse"):
            return
        tf = _transform(el.get("transform"))
        if tag == "svg" and el is not self.root:
            off = [1, 0, 0, 1, _num(el.get("x")), _num(el.get("y"))]
            tf = _mul(tf, off) if tf else off
        if tf:
            self.out.append("q " + " ".join(f"{v:.5f}" for v in tf) + " cm")
        clip = self._clip_ops(el)
        if clip:
            self.out.append("q")
            self.out.extend(clip)
        if tag in ("svg", "g", "a", "switch"):
            for ch in el:
                self.render(ch, st)
        elif tag == "use":
            href = el.get("{http://www.w3.org/1999/xlink}href") or el.get("href") or ""
            tgt = self.ids.get(href.lstrip("#"))
            if tgt is not None and tgt is not el:
                self.out.append(f"q 1 0 0 1 {_num(el.get('x')):.3f} {_num(el.get('y')):.3f} cm")
                if tgt.tag.rsplit("}", 1)[-1] == "symbol":
                    for ch in tgt:
                        self.render(ch, st)
                else:
                    self.render(tgt, st)
                self.out.append("Q")
        elif tag == "rect":
            rx = el.get("rx") if el.get("rx") is not None else el.get("ry")
            ry = el.get("ry") if el.get("ry") is not None else el.get("rx")
            self._paint(_rect_ops(_num(el.get("x")), _num(el.get("y")), _num(el.get("width")), _num(el.get("height")),
                                  _num(rx), _num(ry)), st)
        elif tag in ("circle", "ellipse"):
            rx = _num(el.get("r")) if tag == "circle" else _num(el.get("rx"))
            ry = _num(el.get("r")) if tag == "circle" else _num(el.get("ry"))
            if rx > 0 and ry > 0:
                self._paint(_ellipse_ops(_num(el.get("cx")), _num(el.get("cy")), rx, ry), st)
        elif tag == "line":
            x1, y1, x2, y2 = (_num(el.get(k)) for k in ("x1", "y1", "x2", "y2"))
            self._paint([f"{x1:.3f} {y1:.3f} m", f"{x2:.3f} {y2:.3f} l"], dict(st, fill="none"))
            self._markers(st, [(x1, y1), (x2, y2)])
        elif tag in ("polyline", "polygon"):
            v = [float(x) for x in re.findall(NUM, el.get("points") or "")]
            pts = list(zip(v[0::2], v[1::2]))
            if len(pts) >= 2:
                ops = [f"{pts[0][0]:.3f} {pts[0][1]:.3f} m"] + [f"{x:.3f} {y:.3f} l" for x, y in pts[1:]]
                if tag == "polygon":
                    ops.append("h")
                self._paint(ops, st)
                self._markers(st, pts)
        elif tag == "path":
            ops, pts = _path(el.get("d") or "")
            self._paint(ops, st)
            self._markers(st, pts)
        elif tag == "text":
            self._text(el, st)
        elif tag == "image":
            self._image(el)
        if clip:
            self.out.append("Q")
        if tf:
            self.out.append("Q")

    def _clip_ops(self, el: Any) -> List[str]:
        """clip-path="url(#c)" with a user-space <clipPath> of rect / circle / ellipse / polygon / path children:
        the PDF clips the same region the SVG does (objectBoundingBox clips are left unclipped and counted)."""
        ref = _inline(el, "clip-path") or el.get("clip-path") or ""
        m = re.search(r"url\(\s*['\"]?#([^'\")\s]+)", ref)
        if not m:
            return []
        cp = self.ids.get(m.group(1))
        if cp is None or cp.tag.rsplit("}", 1)[-1] != "clipPath":
            return []
        if (cp.get("clipPathUnits") or "").strip() == "objectBoundingBox":
            self.unclipped += 1
            return []
        ops: List[str] = []
        for ch in cp.iter():
            t = ch.tag.rsplit("}", 1)[-1] if isinstance(ch.tag, str) else ""
            sub: List[str] = []
            if t == "rect":
                sub = _rect_ops(_num(ch.get("x")), _num(ch.get("y")), _num(ch.get("width")), _num(ch.get("height")),
                                _num(ch.get("rx") or ch.get("ry")), _num(ch.get("ry") or ch.get("rx")))
            elif t in ("circle", "ellipse"):
                rx = _num(ch.get("r")) if t == "circle" else _num(ch.get("rx"))
                ry = _num(ch.get("r")) if t == "circle" else _num(ch.get("ry"))
                if rx > 0 and ry > 0:
                    sub = _ellipse_ops(_num(ch.get("cx")), _num(ch.get("cy")), rx, ry)
            elif t in ("polygon", "polyline"):
                v = [float(x) for x in re.findall(NUM, ch.get("points") or "")]
                pts = list(zip(v[0::2], v[1::2]))
                if len(pts) >= 3:
                    sub = [f"{pts[0][0]:.3f} {pts[0][1]:.3f} m"] + [f"{x:.3f} {y:.3f} l" for x, y in pts[1:]] + ["h"]
            elif t == "path":
                sub = _path(ch.get("d") or "")[0]
            if sub and ch.get("transform"):
                tf_c = _transform(ch.get("transform"))
                if tf_c:   # PDF paths are built in the current CTM: apply the child transform point by point
                    sub = _xform_ops(sub, tf_c)
            ops += sub
        if not ops:
            return ["0 0 m", "h", "W n"]   # an empty clip path hides the element, as in SVG
        return ops + ["W n"]


def _xform_ops(ops: List[str], m: List[float]) -> List[str]:
    out = []
    for op in ops:
        parts = op.split()
        nums_, k = parts[:-1], parts[-1]
        try:
            v = [float(x) for x in nums_]
        except ValueError:
            out.append(op)
            continue
        if k == "re" and len(v) == 4:      # a rectangle under a rotation/skew is four lines, not x y w h
            x, y, w_, h_ = v
            out += _xform_ops([f"{x} {y} m", f"{x + w_} {y} l", f"{x + w_} {y + h_} l", f"{x} {y + h_} l", "h"], m)
            continue
        pts = [(m[0] * v[i] + m[2] * v[i + 1] + m[4], m[1] * v[i] + m[3] * v[i + 1] + m[5]) for i in range(0, len(v) - 1, 2)]
        out.append(" ".join(f"{x:.3f} {y:.3f}" for x, y in pts) + (" " if pts else "") + k)
    return out


def _inline(el: Any, prop: str) -> Optional[str]:
    for decl in (el.get("style") or "").split(";"):
        if ":" in decl:
            k, v = decl.split(":", 1)
            if k.strip() == prop:
                return v.strip()
    return None


# --------------------------------------------------------------------------- PDF assembly
def _tounicode(pairs: Dict[int, str], two_byte: bool = True) -> bytes:
    lines = ["/CIDInit /ProcSet findresource begin", "12 dict begin", "begincmap",
             "/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def", "/CMapName /Adobe-Identity-UCS def",
             "/CMapType 2 def", "1 begincodespacerange", "<0000> <FFFF>", "endcodespacerange"]
    items = sorted(pairs.items())
    for k in range(0, len(items), 100):
        chunk = items[k:k + 100]
        lines.append(f"{len(chunk)} beginbfchar")
        for code, ch in chunk:
            lines.append(f"<{code:04X}> <{ch.encode('utf-16-be').hex().upper()}>")
        lines.append("endbfchar")
    lines += ["endcmap", "CMapName currentdict /CMap defineresource pop", "end", "end"]
    return "\n".join(lines).encode("ascii")


def write_pdf(svg_path: Path, pdf_path: Path) -> Dict[str, Any]:
    root = ET.parse(str(svg_path)).getroot()
    vb = [float(x) for x in re.findall(NUM, root.get("viewBox") or "")]
    wpx = _num(root.get("width"), vb[2] if len(vb) == 4 else 800.0) if not str(root.get("width") or "").endswith("%") else (vb[2] if len(vb) == 4 else 800.0)
    hpx = _num(root.get("height"), vb[3] if len(vb) == 4 else 600.0) if not str(root.get("height") or "").endswith("%") else (vb[3] if len(vb) == 4 else 600.0)
    if len(vb) != 4 or vb[2] <= 0 or vb[3] <= 0:
        vb = [0.0, 0.0, wpx, hpx]
    k = 0.75                                  # 96 px per inch -> 72 pt per inch
    Wpt, Hpt = wpx * k, hpx * k
    sx, sy = wpx / vb[2], hpx / vb[3]
    alltext = "".join(t for el in root.iter() if isinstance(el.tag, str) and el.tag.rsplit("}", 1)[-1] in ("text", "tspan")
                      for t in [el.text or ""])
    fonts = Fonts(need_cjk=any(_is_cjk(c) for c in alltext))
    w = _Writer(root, fonts, Path(svg_path).resolve().parent)
    w.out.append(f"{k * sx:.6f} 0 0 {-k * sy:.6f} {-k * sx * vb[0]:.4f} {Hpt + k * sy * vb[1]:.4f} cm")
    root_st = w._style({"fill": "black"}, root)     # presentation attributes / style on <svg> are inherited
    for ch in root:
        w.render(ch, root_st)
    content = "\n".join(w.out).encode("latin-1", errors="replace")

    objs: List[bytes] = []

    def add(b: bytes) -> int:
        objs.append(b)
        return len(objs)

    def stream(dic: str, data: bytes, compress: bool = True, extra: str = "") -> bytes:
        if compress:
            data = zlib.compress(data, 6)
            dic = dic + " /Filter /FlateDecode"
        return f"<< {dic} /Length {len(data)}{extra} >>\nstream\n".encode("latin-1") + data + b"\nendstream"

    font_refs: Dict[str, int] = {}
    names, embedded = [], True
    face_map = {"R": fonts.regular, "B": fonts.bold, "C": fonts.cjk}
    for key, used in fonts.used.items():
        f = face_map.get(key)
        if f is not None:
            data = subset_ttf(f, set(used))
            ff = add(stream(f"/Length1 {len(data)}", data))
            fd = add((f"<< /Type /FontDescriptor /FontName /{f.name} /Flags 32 /FontBBox [{' '.join(str(int(v * 1000 / f.upm)) for v in f.bbox)}] "
                      f"/ItalicAngle {f.italic:.1f} /Ascent {int(f.ascent * 1000 / f.upm)} /Descent {int(f.descent * 1000 / f.upm)} "
                      f"/CapHeight {int(f.cap * 1000 / f.upm)} /StemV 80 /FontFile2 {ff} 0 R >>").encode("latin-1"))
            widths = " ".join(f"{g} [{f.width(g):.0f}]" for g in sorted(used))
            cid = add((f"<< /Type /Font /Subtype /CIDFontType2 /BaseFont /{f.name} /CIDSystemInfo << /Registry (Adobe) "
                       f"/Ordering (Identity) /Supplement 0 >> /FontDescriptor {fd} 0 R /DW 1000 /W [{widths}] /CIDToGIDMap /Identity >>").encode("latin-1"))
            tu = add(stream("", _tounicode(used)))
            font_refs[key] = add((f"<< /Type /Font /Subtype /Type0 /BaseFont /{f.name} /Encoding /Identity-H "
                                  f"/DescendantFonts [{cid} 0 R] /ToUnicode {tu} 0 R >>").encode("latin-1"))
            names.append(f.name + f" (embedded from {Path(f.path).name})")
        elif key in ("H", "HB"):
            embedded = False
            bf = "Helvetica-Bold" if key == "HB" else "Helvetica"
            font_refs[key] = add(f"<< /Type /Font /Subtype /Type1 /BaseFont /{bf} /Encoding /WinAnsiEncoding >>".encode("latin-1"))
            names.append(bf + " (standard, not embedded)")
        elif key == "S":
            embedded = False
            fd = add(b"<< /Type /FontDescriptor /FontName /STSong-Light /Flags 4 /FontBBox [-25 -254 1000 880] /ItalicAngle 0 "
                     b"/Ascent 880 /Descent -120 /CapHeight 880 /StemV 80 >>")
            cid = add((f"<< /Type /Font /Subtype /CIDFontType0 /BaseFont /STSong-Light /CIDSystemInfo << /Registry (Adobe) "
                       f"/Ordering (GB1) /Supplement 2 >> /FontDescriptor {fd} 0 R /DW 1000 >>").encode("latin-1"))
            tu = add(stream("", _tounicode(used)))
            font_refs[key] = add((f"<< /Type /Font /Subtype /Type0 /BaseFont /STSong-Light /Encoding /UniGB-UCS2-H "
                                  f"/DescendantFonts [{cid} 0 R] /ToUnicode {tu} 0 R >>").encode("latin-1"))
            names.append("STSong-Light (standard CJK, not embedded)")
    xo = []
    for im in w.images:
        cs = {1: "/DeviceGray", 3: "/DeviceRGB", 4: "/DeviceCMYK"}.get(im["n"], "/DeviceRGB")
        if im["kind"] == "jpeg":
            ref = add(f"<< /Type /XObject /Subtype /Image /Width {im['w']} /Height {im['h']} /ColorSpace {cs} "
                      f"/BitsPerComponent 8 /Filter /DCTDecode /Length {len(im['data'])} >>\nstream\n".encode("latin-1")
                      + im["data"] + b"\nendstream")
        else:
            sm = ""
            if im.get("alpha"):
                sid = add(stream(f"/Type /XObject /Subtype /Image /Width {im['w']} /Height {im['h']} /ColorSpace /DeviceGray "
                                 f"/BitsPerComponent 8", im["alpha"]))
                sm = f" /SMask {sid} 0 R"
            ref = add(stream(f"/Type /XObject /Subtype /Image /Width {im['w']} /Height {im['h']} /ColorSpace {cs} "
                             f"/BitsPerComponent 8{sm}", im["data"]))
        xo.append(f"/{im['name']} {ref} 0 R")
    gs = " ".join(f"/{n} << /Type /ExtGState /ca {fa} /CA {sa} >>" for (fa, sa), n in w.gs.items())
    fdict = " ".join(f"/F{k_} {v} 0 R" for k_, v in font_refs.items())
    cont = add(stream("", content))
    pages_id = len(objs) + 2
    page = add((f"<< /Type /Page /Parent {pages_id} 0 R /MediaBox [0 0 {Wpt:.3f} {Hpt:.3f}] /Contents {cont} 0 R "
                f"/Resources << /Font << {fdict} >> /ExtGState << {gs} >> /XObject << {' '.join(xo)} >> "
                f"/ProcSet [/PDF /Text /ImageB /ImageC] >> >>").encode("latin-1"))
    add(f"<< /Type /Pages /Kids [{page} 0 R] /Count 1 >>".encode("latin-1"))
    title = (root.findtext("{http://www.w3.org/2000/svg}title") or root.findtext("title") or "figure").strip()[:200]
    info = add(("<< /Producer (apparatus-route-figure stdlib pdf_writer) /Title <FEFF"
                + title.encode("utf-16-be").hex().upper() + "> >>").encode("latin-1"))
    catalog = add(f"<< /Type /Catalog /Pages {pages_id} 0 R >>".encode("latin-1"))
    buf = bytearray(b"%PDF-1.5\n%\xe2\xe3\xcf\xd3\n")
    offsets = []
    for i, b in enumerate(objs, start=1):
        offsets.append(len(buf))
        buf += f"{i} 0 obj\n".encode("latin-1") + b + b"\nendobj\n"
    xref = len(buf)
    buf += f"xref\n0 {len(objs) + 1}\n0000000000 65535 f \n".encode("latin-1")
    for o in offsets:
        buf += f"{o:010d} 00000 n \n".encode("latin-1")
    buf += f"trailer\n<< /Size {len(objs) + 1} /Root {catalog} 0 R /Info {info} 0 R >>\nstartxref\n{xref}\n%%EOF\n".encode("latin-1")
    Path(pdf_path).write_bytes(bytes(buf))
    return {"tool": "stdlib pdf_writer", "fonts": names, "embedded": bool(names) and embedded,
            "cjk": "C" in fonts.used or "S" in fonts.used, "page_pt": [round(Wpt, 2), round(Hpt, 2)],
            "missing_glyphs": "".join(sorted(fonts.missing)), "images": len(w.images), "images_skipped": w.images_skipped}


if __name__ == "__main__":
    import json
    import sys
    print(json.dumps(write_pdf(Path(sys.argv[1]), Path(sys.argv[2]))))
