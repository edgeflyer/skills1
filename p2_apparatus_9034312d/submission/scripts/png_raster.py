"""Standard-library PNG rasteriser: draws one vector PDF page into a PNG.

Last-resort PNG renderer for hosts without pdftoppm, PyMuPDF, cairosvg, rsvg, Inkscape, Chromium or
PIL. It reads the PDF that pdf_writer.py (or any simple PDF) produced: paths (m l c v y h re), fill /
stroke with nonzero or even-odd rules, line width / caps / joins / dashes, RGB / gray / CMYK colours,
ExtGState opacity, rectangular clips, form XObjects, and text in embedded TrueType fonts (glyph
outlines come from the font program inside the PDF; Type0 Identity-H and simple TrueType fonts).
8-bit images (Flate, with soft masks) are drawn; JPEG needs PIL, Type3 glyphs are not drawn (both are counted).
Edges are anti-aliased: four sub-scanlines per pixel row with exact horizontal coverage at span ends.
"""
from __future__ import annotations

import math
import struct
import zlib
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import pdf_text as PT

Mat = Tuple[float, float, float, float, float, float]
Pt = Tuple[float, float]


def _mul(a: Mat, b: Mat) -> Mat:
    """a then b (PDF row-vector convention: p' = p * a * b)."""
    return (a[0] * b[0] + a[1] * b[2], a[0] * b[1] + a[1] * b[3],
            a[2] * b[0] + a[3] * b[2], a[2] * b[1] + a[3] * b[3],
            a[4] * b[0] + a[5] * b[2] + b[4], a[4] * b[1] + a[5] * b[3] + b[5])


def _ap(m: Mat, x: float, y: float) -> Pt:
    return (x * m[0] + y * m[2] + m[4], x * m[1] + y * m[3] + m[5])


# --------------------------------------------------------------------------- TrueType outlines
class Glyphs:
    def __init__(self, data: bytes) -> None:
        self.data = data
        n = struct.unpack(">H", data[4:6])[0]
        self.t: Dict[str, Tuple[int, int]] = {}
        for i in range(n):
            tag, _, off, ln = struct.unpack(">4sIII", data[12 + 16 * i:28 + 16 * i])
            self.t[tag.decode("latin-1")] = (off, ln)
        h = self.t["head"][0]
        self.upem = struct.unpack(">H", data[h + 18:h + 20])[0] or 1000
        fmt = struct.unpack(">h", data[h + 50:h + 52])[0]
        ng = struct.unpack(">H", data[self.t["maxp"][0] + 4:self.t["maxp"][0] + 6])[0]
        lo = self.t["loca"][0]
        if fmt == 0:
            self.loca = [2 * x for x in struct.unpack(">%dH" % (ng + 1), data[lo:lo + 2 * (ng + 1)])]
        else:
            self.loca = list(struct.unpack(">%dI" % (ng + 1), data[lo:lo + 4 * (ng + 1)]))
        self.glyf = self.t["glyf"][0]
        self.cache: Dict[int, List[List[Pt]]] = {}
        self.cmap: Dict[int, int] = {}
        try:
            self._read_cmap()
        except Exception:
            pass

    def _read_cmap(self) -> None:
        d = self.data
        c0 = self.t["cmap"][0]
        n = struct.unpack(">H", d[c0 + 2:c0 + 4])[0]
        for i in range(n):
            pid, eid, off = struct.unpack(">HHI", d[c0 + 4 + 8 * i:c0 + 12 + 8 * i])
            o = c0 + off
            if struct.unpack(">H", d[o:o + 2])[0] != 4:
                continue
            segx2 = struct.unpack(">H", d[o + 6:o + 8])[0]
            seg = segx2 // 2
            ends = struct.unpack(">%dH" % seg, d[o + 14:o + 14 + segx2])
            starts = struct.unpack(">%dH" % seg, d[o + 16 + segx2:o + 16 + 2 * segx2])
            deltas = struct.unpack(">%dh" % seg, d[o + 16 + 2 * segx2:o + 16 + 3 * segx2])
            ro = o + 16 + 3 * segx2
            ranges = struct.unpack(">%dH" % seg, d[ro:ro + segx2])
            for k in range(seg):
                if ends[k] - starts[k] > 4096:
                    continue
                for c in range(starts[k], ends[k] + 1):
                    if ranges[k] == 0:
                        g = (c + deltas[k]) & 0xFFFF
                    else:
                        a = ro + 2 * k + ranges[k] + 2 * (c - starts[k])
                        g = struct.unpack(">H", d[a:a + 2])[0]
                        g = (g + deltas[k]) & 0xFFFF if g else 0
                    if g:
                        self.cmap.setdefault(c, g)
            if pid == 3:
                break

    def outline(self, gid: int, depth: int = 0) -> List[List[Pt]]:
        if gid in self.cache:
            return self.cache[gid]
        res: List[List[Pt]] = []
        if 0 <= gid < len(self.loca) - 1 and depth < 8:
            a, b = self.glyf + self.loca[gid], self.glyf + self.loca[gid + 1]
            if b - a >= 10:
                try:
                    res = self._parse(a, depth)
                except Exception:
                    res = []
        self.cache[gid] = res
        return res

    def _parse(self, g: int, depth: int) -> List[List[Pt]]:
        d = self.data
        nc = struct.unpack(">h", d[g:g + 2])[0]
        p = g + 10
        if nc < 0:  # composite
            out: List[List[Pt]] = []
            while True:
                flags, gi = struct.unpack(">HH", d[p:p + 4])
                p += 4
                if flags & 1:
                    a1, a2 = struct.unpack(">hh", d[p:p + 4])
                    p += 4
                else:
                    a1, a2 = struct.unpack(">bb", d[p:p + 2])
                    p += 2
                sa, sb, sc, sd = 1.0, 0.0, 0.0, 1.0
                if flags & 8:
                    sa = sd = struct.unpack(">h", d[p:p + 2])[0] / 16384.0
                    p += 2
                elif flags & 0x40:
                    sa, sd = (v / 16384.0 for v in struct.unpack(">hh", d[p:p + 4]))
                    p += 4
                elif flags & 0x80:
                    sa, sb, sc, sd = (v / 16384.0 for v in struct.unpack(">hhhh", d[p:p + 8]))
                    p += 8
                dx, dy = (float(a1), float(a2)) if flags & 2 else (0.0, 0.0)
                for cont in self.outline(gi, depth + 1):
                    out.append([(x * sa + y * sc + dx, x * sb + y * sd + dy) for x, y in cont])
                if not flags & 0x20:
                    break
            return out
        ends = struct.unpack(">%dH" % nc, d[p:p + 2 * nc])
        p += 2 * nc
        ilen = struct.unpack(">H", d[p:p + 2])[0]
        p += 2 + ilen
        npts = (ends[-1] + 1) if nc else 0
        flags: List[int] = []
        while len(flags) < npts:
            f = d[p]
            p += 1
            flags.append(f)
            if f & 8:
                r = d[p]
                p += 1
                flags.extend([f] * r)
        flags = flags[:npts]
        xs: List[int] = []
        v = 0
        for f in flags:
            if f & 2:
                dv = d[p]
                p += 1
                v += dv if f & 16 else -dv
            elif not f & 16:
                v += struct.unpack(">h", d[p:p + 2])[0]
                p += 2
            xs.append(v)
        ys: List[int] = []
        v = 0
        for f in flags:
            if f & 4:
                dv = d[p]
                p += 1
                v += dv if f & 32 else -dv
            elif not f & 32:
                v += struct.unpack(">h", d[p:p + 2])[0]
                p += 2
            ys.append(v)
        out = []
        s = 0
        for e in ends:
            pts = [(float(xs[k]), float(ys[k]), bool(flags[k] & 1)) for k in range(s, e + 1)]
            s = e + 1
            if len(pts) >= 2:
                out.append(_flatten_quad(pts))
        return out


def _flatten_quad(pts: List[Tuple[float, float, bool]]) -> List[Pt]:
    # start from an on-curve point (or an implied midpoint)
    n = len(pts)
    k0 = next((k for k in range(n) if pts[k][2]), None)
    if k0 is None:
        a, b = pts[0], pts[1]
        start = ((a[0] + b[0]) / 2, (a[1] + b[1]) / 2, True)
        seq = pts + [pts[0]]
    else:
        start = pts[k0]
        seq = pts[k0 + 1:] + pts[:k0 + 1]
    out: List[Pt] = [(start[0], start[1])]
    cur = (start[0], start[1])
    ctrl: Optional[Pt] = None
    for x, y, on in seq:
        if on:
            if ctrl is None:
                out.append((x, y))
            else:
                _quad(out, cur, ctrl, (x, y))
                ctrl = None
            cur = (x, y)
        else:
            if ctrl is not None:
                mid = ((ctrl[0] + x) / 2, (ctrl[1] + y) / 2)
                _quad(out, cur, ctrl, mid)
                cur = mid
            ctrl = (x, y)
    if ctrl is not None:
        _quad(out, cur, ctrl, (start[0], start[1]))
    return out


def _quad(out: List[Pt], p0: Pt, p1: Pt, p2: Pt, n: int = 4) -> None:
    for i in range(1, n + 1):
        t = i / n
        u = 1 - t
        out.append((u * u * p0[0] + 2 * u * t * p1[0] + t * t * p2[0], u * u * p0[1] + 2 * u * t * p1[1] + t * t * p2[1]))


# --------------------------------------------------------------------------- canvas
class Canvas:
    def __init__(self, w: int, h: int) -> None:
        self.w, self.h = w, h
        self.rows = [bytearray(b"\xff" * (3 * w)) for _ in range(h)]
        self.clip = (0, 0, w, h)

    SUB = 4   # sub-scanlines per pixel row; horizontal coverage at span ends is exact -> anti-aliased edges

    def fill(self, polys: List[List[Pt]], rgb: Tuple[int, int, int], alpha: float = 1.0, evenodd: bool = False) -> None:
        edges = []
        ymin, ymax = float("inf"), float("-inf")
        for poly in polys:
            m = len(poly)
            if m < 2:
                continue
            for i in range(m):
                x0, y0 = poly[i]
                x1, y1 = poly[(i + 1) % m]
                if y0 == y1:
                    continue
                if y0 < y1:
                    edges.append((y0, y1, x0, (x1 - x0) / (y1 - y0), 1))
                else:
                    edges.append((y1, y0, x1, (x0 - x1) / (y0 - y1), -1))
                ymin = min(ymin, y0, y1)
                ymax = max(ymax, y0, y1)
        if not edges:
            return
        cx0, cy0, cx1, cy1 = self.clip
        r0 = max(cy0, int(math.floor(ymin)))
        r1 = min(cy1 - 1, int(math.ceil(ymax)))
        if r1 < r0:
            return
        edges.sort()
        col = bytes(rgb)
        S = self.SUB
        inv = 1.0 / S
        active: List[Tuple[float, float, float, float, int]] = []
        ei = 0
        ne = len(edges)
        for r in range(r0, r1 + 1):
            events: Dict[int, int] = {}        # full-pixel coverage counts (difference form)
            part: Dict[int, float] = {}        # fractional coverage of span-end pixels
            for j in range(S):
                yc = r + (j + 0.5) * inv
                while ei < ne and edges[ei][0] <= yc:
                    active.append(edges[ei])
                    ei += 1
                active = [e for e in active if e[1] > yc]
                if not active:
                    continue
                xs = sorted(((e[2] + (yc - e[0]) * e[3]), e[4]) for e in active if e[0] <= yc)
                wind = 0
                for k in range(len(xs) - 1):
                    wind = (wind + 1) % 2 if evenodd else wind + xs[k][1]
                    if wind == 0:
                        continue
                    xa, xb = max(float(cx0), xs[k][0]), min(float(cx1), xs[k + 1][0])
                    if xb <= xa:
                        continue
                    ia, ib = int(math.ceil(xa)), int(math.floor(xb))
                    if ib < ia:                                  # span inside one pixel
                        px = ia - 1
                        part[px] = part.get(px, 0.0) + (xb - xa) * inv
                        continue
                    if ia - xa > 1e-9:
                        part[ia - 1] = part.get(ia - 1, 0.0) + (ia - xa) * inv
                    if xb - ib > 1e-9 and ib < cx1:
                        part[ib] = part.get(ib, 0.0) + (xb - ib) * inv
                    if ib > ia:
                        events[ia] = events.get(ia, 0) + 1
                        events[ib] = events.get(ib, 0) - 1
            if not events and not part:
                continue
            row = self.rows[r]
            cov: Dict[int, float] = dict(part)
            if events:
                c = 0
                keys = sorted(events)
                for t in range(len(keys) - 1):
                    c += events[keys[t]]
                    a, b = keys[t], keys[t + 1]
                    if c <= 0 or b <= a:
                        continue
                    if c >= S:
                        if alpha >= 0.999:   # solid run: no blending needed, except where an end fraction also lands
                            row[3 * a:3 * b] = col * (b - a)
                            for x in range(a, b):
                                cov.pop(x, None)
                        else:
                            for x in range(a, b):
                                cov[x] = 1.0
                    else:
                        f = c * inv
                        for x in range(a, b):
                            cov[x] = cov.get(x, 0.0) + f
            for x, f in cov.items():
                if x < cx0 or x >= cx1:
                    continue
                a_ = min(1.0, f) * alpha
                if a_ <= 0.004:
                    continue
                o = 3 * x
                ia_ = 1.0 - a_
                row[o] = int(row[o] * ia_ + col[0] * a_ + 0.5)
                row[o + 1] = int(row[o + 1] * ia_ + col[1] * a_ + 0.5)
                row[o + 2] = int(row[o + 2] * ia_ + col[2] * a_ + 0.5)

    def image(self, img: Dict[str, Any], m: Mat) -> None:
        """Draw decoded image samples (RGB or gray, optional 8-bit alpha) through the matrix that maps the
        unit square onto the page; nearest-neighbour sampling, clipped to the current clip box."""
        iw, ih, n, data, sm = img["w"], img["h"], img["n"], img["data"], img.get("alpha")
        det = m[0] * m[3] - m[1] * m[2]
        if abs(det) < 1e-12 or iw <= 0 or ih <= 0:
            return
        inv = (m[3] / det, -m[1] / det, -m[2] / det, m[0] / det,
               (m[2] * m[5] - m[3] * m[4]) / det, (m[1] * m[4] - m[0] * m[5]) / det)
        corners = [_ap(m, u, v) for u, v in ((0, 0), (1, 0), (0, 1), (1, 1))]
        cx0, cy0, cx1, cy1 = self.clip
        x0 = max(cx0, int(math.floor(min(c[0] for c in corners))))
        x1 = min(cx1, int(math.ceil(max(c[0] for c in corners))))
        y0 = max(cy0, int(math.floor(min(c[1] for c in corners))))
        y1 = min(cy1, int(math.ceil(max(c[1] for c in corners))))
        for y in range(y0, y1):
            row = self.rows[y]
            yc = y + 0.5
            for x in range(x0, x1):
                u, v = _ap(inv, x + 0.5, yc)
                if not (0.0 <= u < 1.0 and 0.0 <= v < 1.0):
                    continue
                sx, sy = int(u * iw), int((1.0 - v) * ih)   # image row 0 is the top (v = 1)
                if sy >= ih:
                    sy = ih - 1
                k = sy * iw + sx
                a_ = (sm[k] / 255.0) if sm else 1.0
                if a_ <= 0.004:
                    continue
                if n >= 3:
                    rgb = data[3 * k:3 * k + 3]
                else:
                    g = data[k]
                    rgb = bytes((g, g, g))
                o = 3 * x
                if a_ >= 0.999:
                    row[o:o + 3] = rgb
                else:
                    for t in range(3):
                        row[o + t] = int(row[o + t] * (1 - a_) + rgb[t] * a_ + 0.5)

    def png(self, path: Path, dpi: int) -> None:
        raw = b"".join(b"\x00" + bytes(r) for r in self.rows)

        def chunk(t: bytes, d: bytes) -> bytes:
            return struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d) & 0xFFFFFFFF)
        ppm = int(round(dpi / 0.0254))
        Path(path).write_bytes(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", self.w, self.h, 8, 2, 0, 0, 0))
                               + chunk(b"pHYs", struct.pack(">IIB", ppm, ppm, 1))
                               + chunk(b"IDAT", zlib.compress(raw, 6)) + chunk(b"IEND", b""))


# --------------------------------------------------------------------------- strokes
def _orient(poly: List[Pt]) -> List[Pt]:
    a = sum(poly[i][0] * poly[(i + 1) % len(poly)][1] - poly[(i + 1) % len(poly)][0] * poly[i][1] for i in range(len(poly)))
    return poly if a >= 0 else poly[::-1]


def _disc(c: Pt, r: float, n: int = 10) -> List[Pt]:
    return [(c[0] + r * math.cos(2 * math.pi * k / n), c[1] + r * math.sin(2 * math.pi * k / n)) for k in range(n)]


def _dash(line: List[Pt], pattern: List[float], phase: float) -> List[List[Pt]]:
    if not pattern or sum(pattern) <= 0:
        return [line]
    out: List[List[Pt]] = []
    k, left, on = 0, pattern[0], True
    ph = phase % sum(pattern)
    while ph > 0:   # consume the phase
        step = min(ph, left)
        ph -= step
        left -= step
        if left <= 1e-9:
            k = (k + 1) % len(pattern)
            left = pattern[k]
            on = not on
    cur: List[Pt] = [line[0]] if on else []
    for i in range(len(line) - 1):
        (x0, y0), (x1, y1) = line[i], line[i + 1]
        seg = math.hypot(x1 - x0, y1 - y0)
        pos = 0.0
        while seg - pos > 1e-9:
            step = min(left, seg - pos)
            pos += step
            left -= step
            t = pos / seg
            p = (x0 + (x1 - x0) * t, y0 + (y1 - y0) * t)
            if on:
                cur.append(p)
            if left <= 1e-9:
                if on and cur:
                    out.append(cur if len(cur) >= 2 else [cur[0], cur[0]])   # a zero-length dash is a dot (caps draw it)
                on = not on
                k = (k + 1) % len(pattern)
                left = pattern[k]
                cur = [p] if on else []
                guard = 0
                while left <= 1e-9 and guard < 2 * len(pattern):        # consecutive zero entries
                    if on:
                        out.append([p, p])
                    on = not on
                    k = (k + 1) % len(pattern)
                    left = pattern[k]
                    cur = [p] if on else []
                    guard += 1
    if on and cur:
        out.append(cur if len(cur) >= 2 else [cur[0], cur[0]])
    return out


def _stroke_polys(lines: List[Tuple[List[Pt], bool]], hw: float, cap: int, join: int) -> List[List[Pt]]:
    polys: List[List[Pt]] = []
    for line, closed in lines:
        pts = [line[0]] + [p for i, p in enumerate(line[1:], 1) if abs(p[0] - line[i - 1][0]) + abs(p[1] - line[i - 1][1]) > 1e-6]
        if closed and len(pts) > 2 and pts[0] != pts[-1]:
            pts.append(pts[0])
        if len(pts) < 2:
            if cap == 1:                      # zero-length subpath: round cap = dot
                polys.append(_orient(_disc(pts[0], hw, 12)))
            elif cap == 2:
                x, y = pts[0]
                polys.append(_orient([(x - hw, y - hw), (x + hw, y - hw), (x + hw, y + hw), (x - hw, y + hw)]))
            continue
        for i in range(len(pts) - 1):
            (x0, y0), (x1, y1) = pts[i], pts[i + 1]
            L = math.hypot(x1 - x0, y1 - y0)
            if L < 1e-9:
                continue
            nx, ny = -(y1 - y0) / L * hw, (x1 - x0) / L * hw
            ex, ey = (x1 - x0) / L * hw, (y1 - y0) / L * hw
            sx0, sy0, sx1, sy1 = 0.0, 0.0, 0.0, 0.0
            if cap == 2 and not closed:
                if i == 0:
                    sx0, sy0 = -ex, -ey
                if i == len(pts) - 2:
                    sx1, sy1 = ex, ey
            polys.append(_orient([(x0 + nx + sx0, y0 + ny + sy0), (x1 + nx + sx1, y1 + ny + sy1),
                                  (x1 - nx + sx1, y1 - ny + sy1), (x0 - nx + sx0, y0 - ny + sy0)]))
        if hw > 0.8:   # joins (and round caps) as small discs: closes the wedge gaps at corners
            inner = pts[1:-1] if not closed else pts[:-1]
            for p in inner:
                polys.append(_orient(_disc(p, hw)))
        if cap == 1 and not closed:
            polys.append(_orient(_disc(pts[0], hw, 12)))
            polys.append(_orient(_disc(pts[-1], hw, 12)))
    return polys


# --------------------------------------------------------------------------- page interpreter
class _Font:
    def __init__(self, doc: Any, fd: Any) -> None:
        self.meta = PT._Font(doc, fd)
        fd = doc.get(fd) or {}
        self.glyphs: Optional[Glyphs] = None
        self.cid2gid: Optional[bytes] = None
        desc = fd
        if fd.get("Subtype") == "Type0":
            dl = doc.get(fd.get("DescendantFonts"))
            desc = doc.get(dl[0]) if isinstance(dl, list) and dl else {}
            m = (desc or {}).get("CIDToGIDMap")
            if isinstance(m, PT._Ref):
                self.cid2gid = doc.stream_of(m)
        fdesc = doc.get((desc or {}).get("FontDescriptor"))
        if isinstance(fdesc, dict) and isinstance(fdesc.get("FontFile2"), PT._Ref):
            try:
                self.glyphs = Glyphs(doc.stream_of(fdesc["FontFile2"]))
            except Exception:
                self.glyphs = None

    def gid(self, code: int) -> int:
        if self.meta.two:
            if self.cid2gid and 2 * code + 1 < len(self.cid2gid):
                return (self.cid2gid[2 * code] << 8) | self.cid2gid[2 * code + 1]
            return code
        if self.glyphs is None:
            return 0
        ch = self.meta.text(bytes([code]))
        g = self.glyphs.cmap.get(ord(ch)) if len(ch) == 1 else None
        return g or self.glyphs.cmap.get(0xF000 + code, 0) or self.glyphs.cmap.get(code, 0)


def rasterize_pdf(pdf_path: Path, png_path: Path, dpi: int = 300, max_px: int = 9000) -> Dict[str, Any]:
    doc = PT._Doc(Path(pdf_path).read_bytes())
    pages = doc.pages()
    if not pages:
        raise ValueError("no page")
    pg = pages[0]
    mb = [float(doc.get(v)) for v in (doc.get(pg.get("MediaBox")) or [0, 0, 612, 792])]
    wpt, hpt = mb[2] - mb[0], mb[3] - mb[1]
    s = dpi / 72.0
    if max(wpt, hpt) * s > max_px:
        s = max_px / max(wpt, hpt)
    W, H = max(1, int(round(wpt * s))), max(1, int(round(hpt * s)))
    cv = Canvas(W, H)
    base: Mat = (s, 0.0, 0.0, -s, -mb[0] * s, mb[3] * s)
    stats = {"glyphs": 0, "glyphs_missing": 0, "fills": 0, "strokes": 0, "images_skipped": 0, "text_not_drawn": 0}
    fonts_cache: Dict[int, _Font] = {}
    _run(doc, pg, _content(doc, pg.get("Contents")), base, cv, fonts_cache, stats, 0)
    cv.png(png_path, int(round(s * 72)))
    return {"tool": "built-in stdlib png_raster", "width_px": W, "height_px": H, "dpi": int(round(s * 72)), **stats}


def _decode_image(doc: Any, xo: Dict[str, Any], raw: Optional[bytes]) -> Optional[Dict[str, Any]]:
    """8-bit Flate/raw images (RGB, gray, ICC with 1/3 components, optional SMask); JPEG only through PIL."""
    if raw is None:
        return None
    try:
        w, h = int(doc.get(xo.get("Width"))), int(doc.get(xo.get("Height")))
        flt = doc.get(xo.get("Filter"))
        flts = [doc.get(f) for f in (flt if isinstance(flt, list) else [flt] if flt else [])]
        cs = doc.get(xo.get("ColorSpace"))
        n = 3
        if cs in ("DeviceGray", "CalGray", "G"):
            n = 1
        elif isinstance(cs, list) and cs and cs[0] == "ICCBased":
            n = int((doc.get(cs[1]) or {}).get("N", 3)) if isinstance(doc.get(cs[1]), dict) else 3
        elif cs in ("DeviceCMYK", "CMYK"):
            n = 4
        if any(f in ("DCTDecode", "DCT") for f in flts):
            try:
                import io
                from PIL import Image   # optional; without PIL a JPEG is reported, not drawn
                im = Image.open(io.BytesIO(raw)).convert("RGB")
                data, n = im.tobytes(), 3
                w, h = im.size
            except Exception:
                return None
        else:
            if int(doc.get(xo.get("BitsPerComponent")) or 8) != 8 or n not in (1, 3, 4):
                return None
            data = doc.decode(xo, raw)
            if len(data) < w * h * n:
                return None
            if n == 4:
                rgb = bytearray()
                for k in range(w * h):
                    c, m_, y, kk = (v / 255.0 for v in data[4 * k:4 * k + 4])
                    rgb += bytes((int(255 * (1 - c) * (1 - kk)), int(255 * (1 - m_) * (1 - kk)), int(255 * (1 - y) * (1 - kk))))
                data, n = bytes(rgb), 3
        alpha = None
        smr = xo.get("SMask")
        if isinstance(smr, PT._Ref):
            sd, sraw = doc.objs.get(smr.num, (None, None))
            if isinstance(sd, dict) and sraw is not None and int(doc.get(sd.get("Width")) or 0) == w \
                    and int(doc.get(sd.get("Height")) or 0) == h:
                a = doc.decode(sd, sraw)
                alpha = a if len(a) >= w * h else None
        return {"w": w, "h": h, "n": n, "data": data, "alpha": alpha}
    except Exception:
        return None


def _content(doc: Any, cont: Any) -> bytes:
    refs = doc.get(cont) if isinstance(doc.get(cont), list) else [cont]
    return b"\n".join(doc.stream_of(r) for r in refs if isinstance(r, PT._Ref))


def _rgb(vals: List[float]) -> Tuple[int, int, int]:
    v = [max(0.0, min(1.0, float(x))) for x in vals]
    if len(v) == 1:
        g = int(v[0] * 255 + 0.5)
        return (g, g, g)
    if len(v) == 4:
        c, m, y, k = v
        return (int(255 * (1 - c) * (1 - k) + 0.5), int(255 * (1 - m) * (1 - k) + 0.5), int(255 * (1 - y) * (1 - k) + 0.5))
    if len(v) >= 3:
        return (int(v[0] * 255 + 0.5), int(v[1] * 255 + 0.5), int(v[2] * 255 + 0.5))
    return (0, 0, 0)


def _bez(out: List[Pt], p0: Pt, p1: Pt, p2: Pt, p3: Pt, m: Mat) -> None:
    d0, d3 = _ap(m, *p0), _ap(m, *p3)
    n = max(2, min(24, int(math.hypot(d3[0] - d0[0], d3[1] - d0[1]) / 3) + 2))
    for i in range(1, n + 1):
        t = i / n
        u = 1 - t
        x = u * u * u * p0[0] + 3 * u * u * t * p1[0] + 3 * u * t * t * p2[0] + t * t * t * p3[0]
        y = u * u * u * p0[1] + 3 * u * u * t * p1[1] + 3 * u * t * t * p2[1] + t * t * t * p3[1]
        out.append((x, y))


def _run(doc: Any, owner: Dict[str, Any], data: bytes, ctm0: Mat, cv: Canvas, fcache: Dict[int, _Font],
         stats: Dict[str, int], depth: int) -> None:
    res = doc.get(owner.get("Resources")) or {}
    fdict = doc.get(res.get("Font")) or {}
    gsd = doc.get(res.get("ExtGState")) or {}
    xod = doc.get(res.get("XObject")) or {}
    st: Dict[str, Any] = {"ctm": ctm0, "fill": (0, 0, 0), "stroke": (0, 0, 0), "lw": 1.0, "cap": 0, "join": 0,
                          "dash": ([], 0.0), "fa": 1.0, "sa": 1.0, "clip": cv.clip, "font": None, "size": 10.0,
                          "tc": 0.0, "tw": 0.0, "tz": 1.0, "tl": 0.0, "tr": 0, "rise": 0.0}
    stack: List[Dict[str, Any]] = []
    path: List[Tuple[List[Pt], bool]] = []
    cur: List[Pt] = []
    pending_clip = False
    tm: Mat = (1, 0, 0, 1, 0, 0)
    tlm: Mat = (1, 0, 0, 1, 0, 0)
    ops: List[Any] = []
    i, n = 0, len(data)

    def close_cur() -> None:
        nonlocal cur
        if len(cur) >= 2:
            path.append((cur, False))
        cur = []

    def dev(lines: List[Tuple[List[Pt], bool]]) -> List[Tuple[List[Pt], bool]]:
        m = st["ctm"]
        return [([_ap(m, x, y) for x, y in ln], cl) for ln, cl in lines]

    def do_fill(lines: List[Tuple[List[Pt], bool]], eo: bool) -> None:
        cv.clip = st["clip"]
        cv.fill([ln for ln, _ in dev(lines)], st["fill"], st["fa"], eo)
        stats["fills"] += 1

    def do_stroke(lines: List[Tuple[List[Pt], bool]]) -> None:
        m = st["ctm"]
        sc = math.sqrt(abs(m[0] * m[3] - m[1] * m[2])) or 1.0
        hw = max(0.5, st["lw"] * sc / 2.0)
        pat, ph = st["dash"]
        dl: List[Tuple[List[Pt], bool]] = []
        for ln, cl in dev(lines):
            if cl and len(ln) > 2:
                ln = ln + [ln[0]]
            if pat:
                dl += [(d_, False) for d_ in _dash(ln, [p * sc for p in pat], ph * sc)]
            else:
                dl.append((ln, cl and not pat))
        cv.clip = st["clip"]
        cv.fill(_stroke_polys(dl, hw, st["cap"], st["join"]), st["stroke"], st["sa"], False)
        stats["strokes"] += 1

    def show(b: bytes) -> None:
        nonlocal tm
        f: Optional[_Font] = st["font"]
        if f is None:
            return
        size, tz = st["size"], st["tz"]
        for code in f.meta.codes(b):
            w = f.meta.widths.get(code, f.meta.dw) * f.meta.scale
            if f.glyphs is not None and st["tr"] != 3:
                g = f.gid(code)
                cont = f.glyphs.outline(g)
                if cont:
                    up = float(f.glyphs.upem)
                    trm = _mul(_mul((size * tz / up, 0, 0, size / up, 0, st["rise"]), tm), st["ctm"])
                    polys = [[_ap(trm, x, y) for x, y in c] for c in cont]
                    cv.clip = st["clip"]
                    if st["tr"] in (0, 2, 4, 6):
                        cv.fill(polys, st["fill"], st["fa"], False)
                    if st["tr"] in (1, 2, 5, 6):
                        sc = math.sqrt(abs(st["ctm"][0] * st["ctm"][3] - st["ctm"][1] * st["ctm"][2])) or 1.0
                        cv.fill(_stroke_polys([(p, True) for p in polys], max(0.5, st["lw"] * sc / 2), 0, 1),
                                st["stroke"] if st["tr"] != 0 else st["fill"], st["sa"], False)
                    stats["glyphs"] += 1
                elif g == 0 and code not in (32, 3):
                    stats["glyphs_missing"] += 1   # .notdef: the font had no glyph for this character
            elif f.glyphs is None and st["tr"] != 3 and f.meta.text(bytes([code]) if not f.meta.two
                                                                   else bytes([code >> 8, code & 255])).strip():
                stats["text_not_drawn"] += 1       # Type3 / CFF / non-embedded font: no outlines to draw
            tx = (w * size + st["tc"] + (st["tw"] if (not f.meta.two and code == 32) else 0.0)) * tz
            tm = _mul((1, 0, 0, 1, tx, 0), tm)

    while i < n:
        c = data[i:i + 1]
        if c in (b" ", b"\t", b"\r", b"\n", b"\x0c", b"\x00"):
            i += 1
            continue
        if c == b"%":
            while i < n and data[i:i + 1] not in (b"\r", b"\n"):
                i += 1
            continue
        if c in (b"(", b"<", b"[", b"/") or c.isdigit() or c in (b"-", b"+", b"."):
            v, i2 = PT._parse(data, i)
            i = max(i2, i + 1)
            ops.append(v)
            continue
        j = i
        while j < n and data[j:j + 1] not in PT._WS and data[j:j + 1] not in PT._DELIM:
            j += 1
        op = data[i:j].decode("latin-1")
        i = max(j, i + 1)
        a = [float(x) for x in ops if isinstance(x, (int, float)) and not isinstance(x, bool)]
        try:
            if op == "q":
                stack.append(dict(st))
            elif op == "Q":
                if stack:
                    st = stack.pop()
            elif op == "cm" and len(a) >= 6:
                st["ctm"] = _mul(tuple(a[-6:]), st["ctm"])  # type: ignore[arg-type]
            elif op == "m" and len(a) >= 2:
                close_cur()
                cur = [(a[-2], a[-1])]
            elif op == "l" and len(a) >= 2:
                cur.append((a[-2], a[-1]))
            elif op in ("c", "v", "y") and cur:
                p0 = cur[-1]
                if op == "c" and len(a) >= 6:
                    _bez(cur, p0, (a[-6], a[-5]), (a[-4], a[-3]), (a[-2], a[-1]), st["ctm"])
                elif op == "v" and len(a) >= 4:
                    _bez(cur, p0, p0, (a[-4], a[-3]), (a[-2], a[-1]), st["ctm"])
                elif op == "y" and len(a) >= 4:
                    _bez(cur, p0, (a[-4], a[-3]), (a[-2], a[-1]), (a[-2], a[-1]), st["ctm"])
            elif op == "h":
                if len(cur) >= 2:
                    path.append((cur, True))
                    cur = [cur[0]]
            elif op == "re" and len(a) >= 4:
                close_cur()
                x, y, w, h = a[-4:]
                path.append(([(x, y), (x + w, y), (x + w, y + h), (x, y + h)], True))
            elif op in ("f", "F", "f*", "B", "B*", "b", "b*", "S", "s", "n"):
                if op in ("b", "b*", "s") and len(cur) >= 2:
                    path.append((cur, True))
                    cur = []
                close_cur()
                if op in ("f", "F", "f*", "B", "B*", "b", "b*"):
                    do_fill(path, op.endswith("*"))
                if op in ("B", "B*", "b", "b*", "S", "s"):
                    do_stroke(path)
                if pending_clip:
                    pts = [p for ln, _ in dev(path) for p in ln]
                    if pts:
                        x0 = max(st["clip"][0], int(math.floor(min(p[0] for p in pts))))
                        y0 = max(st["clip"][1], int(math.floor(min(p[1] for p in pts))))
                        x1 = min(st["clip"][2], int(math.ceil(max(p[0] for p in pts))))
                        y1 = min(st["clip"][3], int(math.ceil(max(p[1] for p in pts))))
                        st["clip"] = (x0, y0, max(x0, x1), max(y0, y1))
                    pending_clip = False
                path = []
            elif op in ("W", "W*"):
                pending_clip = True
            elif op == "w" and a:
                st["lw"] = a[-1]
            elif op == "J" and a:
                st["cap"] = int(a[-1])
            elif op == "j" and a:
                st["join"] = int(a[-1])
            elif op == "d" and ops:
                arr = ops[-2] if len(ops) >= 2 and isinstance(ops[-2], list) else []
                st["dash"] = ([float(x) for x in arr if isinstance(x, (int, float))], a[-1] if a else 0.0)
            elif op in ("rg", "g", "k", "sc", "scn") and a:
                st["fill"] = _rgb(a[-3:] if op in ("rg", "sc", "scn") and len(a) >= 3 else (a[-4:] if op == "k" else a[-1:]))
            elif op in ("RG", "G", "K", "SC", "SCN") and a:
                st["stroke"] = _rgb(a[-3:] if op in ("RG", "SC", "SCN") and len(a) >= 3 else (a[-4:] if op == "K" else a[-1:]))
            elif op == "gs" and ops:
                g = doc.get(gsd.get(str(ops[-1]))) if isinstance(gsd, dict) else None
                if isinstance(g, dict):
                    if isinstance(g.get("ca"), (int, float)):
                        st["fa"] = float(g["ca"])
                    if isinstance(g.get("CA"), (int, float)):
                        st["sa"] = float(g["CA"])
                    if isinstance(g.get("LW"), (int, float)):
                        st["lw"] = float(g["LW"])
            elif op == "BT":
                tm = tlm = (1, 0, 0, 1, 0, 0)
            elif op == "Tf" and len(ops) >= 2:
                ref = fdict.get(str(ops[-2])) if isinstance(fdict, dict) else None
                key = ref.num if isinstance(ref, PT._Ref) else id(ref)
                if ref is not None and key not in fcache:
                    fcache[key] = _Font(doc, ref)
                st["font"] = fcache.get(key)
                if a:
                    st["size"] = a[-1]
            elif op == "Tc" and a:
                st["tc"] = a[-1]
            elif op == "Tw" and a:
                st["tw"] = a[-1]
            elif op == "Tz" and a:
                st["tz"] = a[-1] / 100.0
            elif op == "TL" and a:
                st["tl"] = a[-1]
            elif op == "Tr" and a:
                st["tr"] = int(a[-1])
            elif op == "Ts" and a:
                st["rise"] = a[-1]
            elif op in ("Td", "TD") and len(a) >= 2:
                if op == "TD":
                    st["tl"] = -a[-1]
                tlm = _mul((1, 0, 0, 1, a[-2], a[-1]), tlm)
                tm = tlm
            elif op == "Tm" and len(a) >= 6:
                tlm = tm = tuple(a[-6:])  # type: ignore[assignment]
            elif op in ("T*", "'", '"'):
                tlm = _mul((1, 0, 0, 1, 0, -st["tl"]), tlm)
                tm = tlm
                if op == '"' and len(a) >= 2:
                    st["tw"], st["tc"] = a[0], a[1]
                if op != "T*" and ops and isinstance(ops[-1], bytes):
                    show(ops[-1])
            elif op == "Tj" and ops and isinstance(ops[-1], bytes):
                show(ops[-1])
            elif op == "TJ" and ops and isinstance(ops[-1], list):
                for it in ops[-1]:
                    if isinstance(it, bytes):
                        show(it)
                    elif isinstance(it, (int, float)):
                        tm = _mul((1, 0, 0, 1, -float(it) / 1000.0 * st["size"] * st["tz"], 0), tm)
            elif op == "Do" and ops and depth < 6 and isinstance(xod, dict):
                ref = xod.get(str(ops[-1]))
                if isinstance(ref, PT._Ref):
                    xo, raw = doc.objs.get(ref.num, (None, None))
                    if isinstance(xo, dict) and xo.get("Subtype") == "Image":
                        img = _decode_image(doc, xo, raw)
                        if img is None:
                            stats["images_skipped"] = stats.get("images_skipped", 0) + 1
                        else:
                            cv.clip = st["clip"]
                            cv.image(img, st["ctm"])
                            stats["images"] = stats.get("images", 0) + 1
                    if isinstance(xo, dict) and xo.get("Subtype") == "Form" and raw is not None:
                        mx = doc.get(xo.get("Matrix"))
                        fm: Mat = tuple(float(v) for v in mx) if isinstance(mx, list) and len(mx) == 6 else (1, 0, 0, 1, 0, 0)  # type: ignore
                        sub = dict(xo)
                        if "Resources" not in sub:
                            sub["Resources"] = owner.get("Resources")
                        _run(doc, sub, doc.decode(xo, raw), _mul(fm, st["ctm"]), cv, fcache, stats, depth + 1)
                        cv.clip = st["clip"]
            elif op == "BI":
                e = data.find(b"EI", i)
                i = e + 2 if e > 0 else n
        except Exception:
            pass
        ops = []
