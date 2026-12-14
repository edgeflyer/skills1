"""Standard-library PDF text extraction, used only when neither PyMuPDF nor pdftotext exists.

Handles classic and compressed (object-stream) PDFs, FlateDecode content streams, page-tree
order with inherited resources, simple fonts (WinAnsi / Differences) and composite fonts through
their ToUnicode CMap. Text is emitted in content-stream order with line breaks on vertical moves.
It is a fallback: scanned pages, Type3 fonts without ToUnicode and encrypted files give no text.
"""
from __future__ import annotations

import re
import zlib
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

_WS = b" \t\r\n\x0c\x00"
_DELIM = b"()<>[]{}/%"


class _Ref:
    __slots__ = ("num",)

    def __init__(self, num: int) -> None:
        self.num = num


class _Name(str):
    pass


def _parse(data: bytes, i: int = 0) -> Tuple[Any, int]:
    """Parse one PDF object starting at i; returns (value, next index)."""
    n = len(data)
    while i < n:
        c = data[i:i + 1]
        if c in (b" ", b"\t", b"\r", b"\n", b"\x0c", b"\x00"):
            i += 1
        elif c == b"%":
            while i < n and data[i:i + 1] not in (b"\r", b"\n"):
                i += 1
        else:
            break
    if i >= n:
        return None, n
    c = data[i:i + 1]
    if data.startswith(b"<<", i):
        i += 2
        d: Dict[str, Any] = {}
        while True:
            while i < n and data[i:i + 1] in (b" ", b"\t", b"\r", b"\n", b"\x0c", b"\x00"):
                i += 1
            if data.startswith(b">>", i) or i >= n:
                return d, i + 2
            k, i = _parse(data, i)
            v, i = _parse(data, i)
            if isinstance(k, str):
                d[str(k)] = v
    if c == b"[":
        i += 1
        arr: List[Any] = []
        while True:
            while i < n and data[i:i + 1] in (b" ", b"\t", b"\r", b"\n", b"\x0c", b"\x00"):
                i += 1
            if i >= n or data[i:i + 1] == b"]":
                return arr, i + 1
            v, i = _parse(data, i)
            arr.append(v)
            # collapse "n g R" into a reference
            if len(arr) >= 3 and arr[-1] == "R" and isinstance(arr[-2], int) and isinstance(arr[-3], int):
                del arr[-2:]
                arr[-1] = _Ref(arr[-1])
    if c == b"/":
        j = i + 1
        while j < n and data[j:j + 1] not in _WS and data[j:j + 1] not in _DELIM:
            j += 1
        name = re.sub(rb"#([0-9A-Fa-f]{2})", lambda m: bytes([int(m.group(1), 16)]), data[i + 1:j])
        return _Name(name.decode("latin-1")), j
    if c == b"(":
        return _literal(data, i)
    if c == b"<":
        j = data.find(b">", i)
        if j < 0:              # unterminated hex string: take the rest, always move forward
            j = n
        hx = re.sub(rb"[^0-9A-Fa-f]", b"", data[i + 1:j])
        if len(hx) % 2:
            hx += b"0"
        return bytes.fromhex(hx.decode()), max(j + 1, i + 1)
    j = i
    while j < n and data[j:j + 1] not in _WS and data[j:j + 1] not in _DELIM:
        j += 1
    tok = data[i:j]
    if not tok:
        return None, i + 1
    try:
        if re.fullmatch(rb"[+-]?\d+", tok):
            num = int(tok)
            # look ahead for "g R"
            m = re.match(rb"\s+(\d+)\s+R(?![A-Za-z])", data[j:j + 24])
            if m:
                return _Ref(num), j + m.end()
            return num, j
        if re.fullmatch(rb"[+-]?(\d+\.?\d*|\.\d+)", tok):
            return float(tok), j
    except ValueError:
        pass
    return tok.decode("latin-1"), j


def _literal(data: bytes, i: int) -> Tuple[bytes, int]:
    out = bytearray()
    depth = 0
    i += 1
    n = len(data)
    while i < n:
        b = data[i]
        if b == 0x5C:  # backslash
            i += 1
            if i >= n:
                break
            e = data[i:i + 1]
            esc = {b"n": b"\n", b"r": b"\r", b"t": b"\t", b"b": b"\b", b"f": b"\f", b"(": b"(", b")": b")", b"\\": b"\\"}
            if e in esc:
                out += esc[e]
                i += 1
            elif e in b"01234567":
                m = re.match(rb"[0-7]{1,3}", data[i:i + 3])
                out.append(int(m.group(0), 8) & 0xFF)
                i += len(m.group(0))
            elif e in (b"\r", b"\n"):
                i += 1
                if e == b"\r" and data[i:i + 1] == b"\n":
                    i += 1
            else:
                out += e
                i += 1
            continue
        if b == 0x28:
            depth += 1
        elif b == 0x29:
            if depth == 0:
                return bytes(out), i + 1
            depth -= 1
        out.append(b)
        i += 1
    return bytes(out), i


class _Doc:
    def __init__(self, data: bytes) -> None:
        self.data = data
        self.objs: Dict[int, Tuple[Any, Optional[bytes]]] = {}
        for m in re.finditer(rb"(?<![0-9])(\d+)\s+(\d+)\s+obj\b", data):
            num = int(m.group(1))
            try:
                val, j = _parse(data, m.end())
            except Exception:
                continue
            stream = None
            k = j
            while k < len(data) and data[k:k + 1] in _WS:
                k += 1
            if data.startswith(b"stream", k) and isinstance(val, dict):
                s0 = k + 6
                if data[s0:s0 + 2] == b"\r\n":
                    s0 += 2
                elif data[s0:s0 + 1] in (b"\n", b"\r"):
                    s0 += 1
                ln = val.get("Length")
                if isinstance(ln, int) and 0 <= ln and data[s0 + ln:s0 + ln + 30].lstrip().startswith(b"endstream"):
                    stream = data[s0:s0 + ln]
                else:
                    e = data.find(b"endstream", s0)
                    stream = data[s0:e].rstrip(b"\r\n") if e > 0 else b""
            self.objs[num] = (val, stream)
        # compressed object streams
        for num, (val, stream) in list(self.objs.items()):
            if isinstance(val, dict) and val.get("Type") == "ObjStm" and stream is not None:
                try:
                    raw = self.decode(val, stream)
                    first, cnt = int(val.get("First", 0)), int(val.get("N", 0))
                    hdr = [int(x) for x in raw[:first].split()]
                    for t in range(min(cnt, len(hdr) // 2)):
                        onum, off = hdr[2 * t], hdr[2 * t + 1]
                        if onum not in self.objs:
                            o, _ = _parse(raw, first + off)
                            self.objs[onum] = (o, None)
                except Exception:
                    continue

    def get(self, v: Any) -> Any:
        seen = 0
        while isinstance(v, _Ref) and seen < 16:
            v = self.objs.get(v.num, (None, None))[0]
            seen += 1
        return v

    def stream_of(self, v: Any) -> bytes:
        if isinstance(v, _Ref):
            val, st = self.objs.get(v.num, (None, None))
            if st is None:
                return b""
            return self.decode(val, st)
        return b""

    def decode(self, d: Dict[str, Any], st: bytes) -> bytes:
        flt = self.get(d.get("Filter"))
        flts = flt if isinstance(flt, list) else ([flt] if flt else [])
        out = st
        all_parms = self.get(d.get("DecodeParms"))
        for fi, f in enumerate(flts):
            f = self.get(f)
            if f in ("ASCII85Decode", "A85"):
                try:
                    import base64
                    body = re.sub(rb"\s", b"", out)
                    body = body[2:] if body.startswith(b"<~") else body
                    body = body.split(b"~>")[0]
                    out = base64.a85decode(body)
                except Exception:
                    return b""
                continue
            if f in ("RunLengthDecode", "RL"):
                out = _runlength(out)
                continue
            if f in ("LZWDecode", "LZW"):
                pa = all_parms[fi] if isinstance(all_parms, list) and fi < len(all_parms) else all_parms
                pa = self.get(pa)
                try:
                    ec = int(self.get(pa.get("EarlyChange"))) if isinstance(pa, dict) and pa.get("EarlyChange") is not None else 1
                    out = _lzw(out, 0 if ec == 0 else 1)
                except Exception:
                    return b""
                if isinstance(pa, dict) and int(self.get(pa.get("Predictor")) or 1) >= 10:
                    out = _png_unpredict(out, int(self.get(pa.get("Columns")) or 1))
                continue
            if f in ("FlateDecode", "Fl"):
                try:
                    out = zlib.decompress(out)
                except zlib.error:
                    try:
                        out = zlib.decompressobj().decompress(out)
                    except Exception:
                        return b""
                parms = all_parms
                if isinstance(parms, list):
                    parms = self.get(parms[fi]) if fi < len(parms) else None
                if isinstance(parms, dict) and int(self.get(parms.get("Predictor")) or 1) >= 10:
                    out = _png_unpredict(out, int(self.get(parms.get("Columns")) or 1))
            elif f in ("ASCIIHexDecode", "AHx"):
                hx = re.sub(rb"[^0-9A-Fa-f]", b"", out.split(b">")[0])
                out = bytes.fromhex((hx + (b"0" if len(hx) % 2 else b"")).decode())
            else:
                return b""  # images and exotic filters carry no text
        return out

    def pages(self) -> List[Dict[str, Any]]:
        root = None
        m = None
        for m in re.finditer(rb"/Root\s+(\d+)\s+\d+\s+R", self.data):
            pass
        if m:
            root = self.get(_Ref(int(m.group(1))))
        if not isinstance(root, dict):
            for val, _ in self.objs.values():
                if isinstance(val, dict) and val.get("Type") == "Catalog":
                    root = val
        out: List[Dict[str, Any]] = []

        def walk(node: Any, inherited: Dict[str, Any], depth: int) -> None:
            node = self.get(node)
            if not isinstance(node, dict) or depth > 40:
                return
            inh = dict(inherited)
            for key in ("Resources", "MediaBox", "CropBox", "Rotate"):   # inheritable page attributes
                if key in node:
                    inh[key] = node[key]
            if node.get("Type") == "Pages" or "Kids" in node:
                for k in self.get(node.get("Kids")) or []:
                    walk(k, inh, depth + 1)
            else:
                pg = dict(node)
                for key, val in inh.items():
                    if pg.get(key) is None:
                        pg[key] = val
                out.append(pg)

        if isinstance(root, dict):
            walk(root.get("Pages"), {}, 0)
        return out


def _runlength(data: bytes) -> bytes:
    out, i = bytearray(), 0
    while i < len(data):
        n = data[i]
        if n == 128:
            break
        if n < 128:
            out += data[i + 1:i + 2 + n]
            i += 2 + n
        else:
            out += data[i + 1:i + 2] * (257 - n)
            i += 2
    return bytes(out)


def _lzw(data: bytes, early: int = 1) -> bytes:
    """PDF LZWDecode; EarlyChange 1 (the default) widens codes one entry early."""
    out = bytearray()
    table = [bytes([i]) for i in range(256)] + [b"", b""]
    width, buf, nbits, prev = 9, 0, 0, b""
    for byte in data:
        buf = (buf << 8) | byte
        nbits += 8
        while nbits >= width:
            nbits -= width
            code = (buf >> nbits) & ((1 << width) - 1)
            buf &= (1 << nbits) - 1          # drop consumed bits: the buffer stays small on long streams
            if code == 256:
                table, width, prev = table[:258], 9, b""
                continue
            if code == 257:
                return bytes(out)
            if code < len(table):
                entry = table[code]
                if prev:
                    table.append(prev + entry[:1])
            elif prev:
                entry = prev + prev[:1]
                table.append(entry)
            else:
                continue
            out += entry
            prev = entry
            if len(table) + early >= (1 << width) and width < 12:
                width += 1
    return bytes(out)


def _png_unpredict(data: bytes, cols: int) -> bytes:
    row = cols + 1
    out = bytearray()
    prev = bytearray(cols)
    for r in range(len(data) // row):
        ft, line = data[r * row], bytearray(data[r * row + 1:(r + 1) * row])
        for x in range(cols):
            a = line[x - 1] if x else 0
            b = prev[x]
            c = prev[x - 1] if x else 0
            if ft == 1:
                line[x] = (line[x] + a) & 0xFF
            elif ft == 2:
                line[x] = (line[x] + b) & 0xFF
            elif ft == 3:
                line[x] = (line[x] + (a + b) // 2) & 0xFF
            elif ft == 4:
                p = a + b - c
                pa, pb, pc = abs(p - a), abs(p - b), abs(p - c)
                line[x] = (line[x] + (a if pa <= pb and pa <= pc else (b if pb <= pc else c))) & 0xFF
        out += line
        prev = line
    return bytes(out)


_WINANSI_HI = {0x80: "€", 0x82: "‚", 0x83: "ƒ", 0x84: "„", 0x85: "…", 0x86: "†", 0x87: "‡",
               0x88: "ˆ", 0x89: "‰", 0x8A: "Š", 0x8B: "‹", 0x8C: "Œ", 0x8E: "Ž", 0x91: "‘",
               0x92: "’", 0x93: "“", 0x94: "”", 0x95: "•", 0x96: "–", 0x97: "—", 0x98: "˜",
               0x99: "™", 0x9A: "š", 0x9B: "›", 0x9C: "œ", 0x9E: "ž", 0x9F: "Ÿ"}
_GLYPHS = {"space": " ", "hyphen": "-", "endash": "–", "emdash": "—", "quoteright": "’", "quoteleft": "‘",
           "quotedblleft": "“", "quotedblright": "”", "fi": "fi", "fl": "fl", "ff": "ff", "ffi": "ffi", "bullet": "•",
           "degree": "°", "mu": "µ", "plusminus": "±", "multiply": "×", "minus": "−", "period": ".",
           "comma": ",", "colon": ":", "semicolon": ";", "parenleft": "(", "parenright": ")", "percent": "%", "slash": "/",
           "zero": "0", "one": "1", "two": "2", "three": "3", "four": "4", "five": "5", "six": "6", "seven": "7", "eight": "8",
           "nine": "9", "equal": "=", "plus": "+", "less": "<", "greater": ">", "bracketleft": "[", "bracketright": "]"}


class _Font:
    def __init__(self, doc: _Doc, fd: Any) -> None:
        fd = doc.get(fd) or {}
        self.two = fd.get("Subtype") == "Type0"
        self.cmap: Dict[int, str] = {}
        self.enc: Dict[int, str] = {}
        self.utf16 = False
        self.widths: Dict[int, float] = {}
        self.dw = 1000.0 if self.two else 500.0
        self.scale = 0.001
        fm = doc.get(fd.get("FontMatrix"))
        if fd.get("Subtype") == "Type3" and isinstance(fm, list) and fm and isinstance(fm[0], (int, float)):
            self.scale = abs(float(fm[0])) or 0.001
        if self.two:
            ename = doc.get(fd.get("Encoding"))
            self.utf16 = isinstance(ename, str) and ("UTF16" in ename or "UCS2" in ename)
            desc = doc.get(fd.get("DescendantFonts"))
            df = doc.get(desc[0]) if isinstance(desc, list) and desc else {}
            if isinstance(df, dict):
                if isinstance(df.get("DW"), (int, float)):
                    self.dw = float(df["DW"])
                w = doc.get(df.get("W")) or []
                k = 0
                while k < len(w):
                    a = doc.get(w[k])
                    b = doc.get(w[k + 1]) if k + 1 < len(w) else None
                    if isinstance(b, list):
                        for t, ww in enumerate(b):
                            ww = doc.get(ww)
                            if isinstance(ww, (int, float)) and isinstance(a, int):
                                self.widths[a + t] = float(ww)
                        k += 2
                    elif k + 2 < len(w) and isinstance(a, int) and isinstance(b, int):
                        ww = doc.get(w[k + 2])
                        if isinstance(ww, (int, float)) and b - a < 70000:
                            for c in range(a, b + 1):
                                self.widths[c] = float(ww)
                        k += 3
                    else:
                        break
        else:
            fc = doc.get(fd.get("FirstChar"))
            ws = doc.get(fd.get("Widths"))
            if isinstance(fc, int) and isinstance(ws, list):
                for t, ww in enumerate(ws):
                    ww = doc.get(ww)
                    if isinstance(ww, (int, float)):
                        self.widths[fc + t] = float(ww)
        tu = fd.get("ToUnicode")
        if isinstance(tu, _Ref):
            self._read_cmap(doc.stream_of(tu))
        enc = doc.get(fd.get("Encoding"))
        if isinstance(enc, dict):
            code = 0
            for it in doc.get(enc.get("Differences")) or []:
                if isinstance(it, int):
                    code = it
                elif isinstance(it, str):
                    g = str(it)
                    ch = _GLYPHS.get(g) or (g if len(g) == 1 else "")
                    m = re.fullmatch(r"uni([0-9A-Fa-f]{4})", g)
                    if m:
                        ch = chr(int(m.group(1), 16))
                    if ch:
                        self.enc[code] = ch
                    code += 1

    def _read_cmap(self, s: bytes) -> None:
        txt = s.decode("latin-1", "ignore")

        def u(h: str) -> str:
            b = bytes.fromhex(h if len(h) % 2 == 0 else "0" + h)
            try:
                return b.decode("utf-16-be")
            except Exception:
                return ""
        for blk in re.findall(r"beginbfchar(.*?)endbfchar", txt, re.S):
            for a, b in re.findall(r"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]*)>", blk):
                self.cmap[int(a, 16)] = u(b)
        for blk in re.findall(r"beginbfrange(.*?)endbfrange", txt, re.S):
            for a, b, rest in re.findall(r"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*(\[[^\]]*\]|<[0-9A-Fa-f]*>)", blk):
                lo, hi = int(a, 16), int(b, 16)
                if hi - lo > 65535:
                    continue
                if rest.startswith("["):
                    for k, h in enumerate(re.findall(r"<([0-9A-Fa-f]*)>", rest)):
                        self.cmap[lo + k] = u(h)
                else:
                    h = rest[1:-1]
                    base = int(h, 16) if h else 0
                    width = len(h)
                    for k in range(hi - lo + 1):
                        self.cmap[lo + k] = u(format(base + k, "0%dX" % max(4, width)))

    def codes(self, b: bytes) -> List[int]:
        if self.two:
            return [(b[i] << 8) | b[i + 1] for i in range(0, len(b) - 1, 2)]
        return list(b)

    def advance(self, b: bytes) -> float:
        """Advance of the string in text-space units per unit font size."""
        return sum(self.widths.get(c, self.dw) for c in self.codes(b)) * self.scale

    def text(self, b: bytes) -> str:
        if self.two:
            if self.utf16 and not self.cmap:
                try:
                    return b.decode("utf-16-be", "ignore")
                except Exception:
                    return ""
            return "".join(self.cmap.get(c, "") for c in self.codes(b))
        out = []
        for c in b:
            if c in self.cmap:
                out.append(self.cmap[c])
            elif c in self.enc:
                out.append(self.enc[c])
            elif 0x80 <= c <= 0x9F:
                out.append(_WINANSI_HI.get(c, ""))
            elif c >= 0x20 or c in (9,):
                out.append(chr(c))
        return "".join(out)


def _fonts_of(doc: _Doc, res: Any) -> Dict[str, _Font]:
    res = doc.get(res) or {}
    fdict = doc.get(res.get("Font")) if isinstance(res, dict) else None
    return {str(k): _Font(doc, v) for k, v in fdict.items()} if isinstance(fdict, dict) else {}


def _content_text(doc: _Doc, data: bytes, fonts: Dict[str, _Font], res: Any = None, depth: int = 0) -> str:
    """Text in stream order; a space where the pen jumps forward by more than ~0.2 em, a newline
    where it moves to another line. Form XObjects drawn with Do are read in place."""
    out: List[str] = []
    stack: List[Any] = []
    font: Optional[_Font] = None
    size = 10.0
    tm = [1.0, 0.0, 0.0, 1.0, 0.0, 0.0]      # text matrix
    lm = [1.0, 0.0, 0.0, 1.0, 0.0, 0.0]      # line matrix
    pen: Optional[Tuple[float, float]] = None  # user-space end of the last shown text
    lead = 0.0
    i, n = 0, len(data)

    def sc() -> float:
        return max(1e-6, (tm[0] ** 2 + tm[1] ** 2) ** 0.5)

    def show(b: bytes) -> None:
        nonlocal pen
        if not font:
            out.append(b.decode("latin-1", "ignore"))
            return
        x, y = tm[4], tm[5]
        em = size * sc()
        if pen is not None:
            dy = y - pen[1]
            dx = x - pen[0]
            if abs(dy) > 0.5 * em:
                if out and not out[-1].endswith("\n"):
                    out.append("\n")
            elif dx > 0.2 * em and out and not out[-1].endswith((" ", "\n")):
                out.append(" ")
        t = font.text(b)
        out.append(t)
        adv = font.advance(b) * size
        tm[4] += adv * tm[0]
        tm[5] += adv * tm[1]
        pen = (tm[4], tm[5])

    def move(tx: float, ty: float) -> None:
        lm[4] += tx * lm[0] + ty * lm[2]
        lm[5] += tx * lm[1] + ty * lm[3]
        tm[:] = lm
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
            v, i2 = _parse(data, i)
            i = max(i2, i + 1)
            stack.append(v)
            continue
        j = i
        while j < n and data[j:j + 1] not in _WS and data[j:j + 1] not in _DELIM:
            j += 1
        op = data[i:j].decode("latin-1")
        i = max(j, i + 1)
        nums = [float(x) for x in stack if isinstance(x, (int, float))]
        try:
            if op == "BI":  # inline image: skip to EI
                e = data.find(b"EI", i)
                i = e + 2 if e > 0 else n
            elif op == "BT":
                tm[:] = [1.0, 0.0, 0.0, 1.0, 0.0, 0.0]
                lm[:] = tm
            elif op == "Tf" and len(stack) >= 2:
                font = fonts.get(str(stack[-2]))
                if isinstance(stack[-1], (int, float)):
                    size = abs(float(stack[-1])) or size
            elif op == "TL" and nums:
                lead = nums[-1]
            elif op in ("Td", "TD") and len(nums) >= 2:
                if op == "TD":
                    lead = -nums[-1]
                move(nums[-2], nums[-1])
            elif op == "Tm" and len(nums) >= 6:
                lm[:] = nums[-6:]
                tm[:] = lm
            elif op in ("T*", "'", '"'):
                move(0.0, -lead)
                if op != "T*" and stack and isinstance(stack[-1], bytes):
                    show(stack[-1])
            elif op == "Tj" and stack and isinstance(stack[-1], bytes):
                show(stack[-1])
            elif op == "TJ" and stack and isinstance(stack[-1], list):
                for it in stack[-1]:
                    if isinstance(it, bytes):
                        show(it)
                    elif isinstance(it, (int, float)):
                        adj = -float(it) / 1000.0 * size
                        tm[4] += adj * tm[0]
                        tm[5] += adj * tm[1]
            elif op == "ET":
                pass
            elif op == "Do" and stack and depth < 6:
                xobjs = doc.get((doc.get(res) or {}).get("XObject")) if isinstance(doc.get(res), dict) else None
                ref = xobjs.get(str(stack[-1])) if isinstance(xobjs, dict) else None
                xo = doc.get(ref)
                if isinstance(xo, dict) and xo.get("Subtype") == "Form" and isinstance(ref, _Ref):
                    sub_res = xo.get("Resources") or res
                    sub = _content_text(doc, doc.stream_of(ref), _fonts_of(doc, sub_res) or fonts, sub_res, depth + 1)
                    if sub.strip():
                        if out and not out[-1].endswith("\n"):
                            out.append("\n")
                        out.append(sub)
                        pen = None
        except Exception:
            pass
        stack = []
    return "".join(out)


def extract_pages(path: Path) -> List[str]:
    data = Path(path).read_bytes()
    if b"/Encrypt" in data[-4096:] or re.search(rb"/Encrypt\s+\d+\s+\d+\s+R", data):
        raise ValueError("encrypted")
    doc = _Doc(data)
    pages: List[str] = []
    for pg in doc.pages():
        res = pg.get("Resources")
        fonts = _fonts_of(doc, res)
        cont = pg.get("Contents")
        refs = doc.get(cont) if isinstance(doc.get(cont), list) else [cont]
        raw = b"\n".join(doc.stream_of(r) for r in refs if isinstance(r, _Ref))
        try:
            pages.append(_content_text(doc, raw, fonts, res))
        except Exception:
            pages.append("")
    return pages
