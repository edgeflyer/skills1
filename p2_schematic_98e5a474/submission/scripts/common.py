"""Shared paths, isolated writers, short evidence references. Python 3.9+."""

import csv, hashlib, io, json, os, re, shutil, subprocess, sys, tempfile
from pathlib import Path
from xml.etree import ElementTree as ET

ROOT = Path(os.environ.get("SCHEM_ROOT", "/app")).resolve()
IN = ROOT / "input" if "SCHEM_ROOT" in os.environ else Path("/input")
WORK, OUT = ROOT / "work", ROOT / "output"
HERE = Path(__file__).resolve().parent
SPEC, INDEX = WORK / "schematic_spec.json", WORK / "inventory.json"
VERSION = "1.0.0"
NS = "http://www.w3.org/2000/svg"
ET.register_namespace("", NS)
ET.register_namespace("xlink", "http://www.w3.org/1999/xlink")


def tag(e):
    return str(e.tag).split("}")[-1]


def read(p, default=None):
    return json.loads(p.read_text("utf-8-sig")) if p.exists() else default


def packed(v):
    return json.dumps(v, ensure_ascii=False, separators=(",", ":"), allow_nan=False)


def write(p, obj):
    p.parent.mkdir(parents=True, exist_ok=True)
    data = (
        obj
        if isinstance(obj, bytes)
        else (
            obj
            if isinstance(obj, str)
            else json.dumps(obj, ensure_ascii=False, indent=2, allow_nan=False) + "\n"
        ).encode()
    )
    with tempfile.NamedTemporaryFile(dir=p.parent, delete=False) as f:
        f.write(data)
    os.replace(f.name, p)


def sha(raw):
    return hashlib.sha256(raw).hexdigest()


def digest(p):
    h = hashlib.sha256()
    with p.open("rb") as stream:
        for data in iter(lambda: stream.read(262144), b""):
            h.update(data)
    return h.hexdigest()


def safe(name):
    s = str(name)
    if s.startswith("/app/output/"):
        s = s[12:]
    if s.startswith("output/"):
        s = s[7:]
    if (
        not s
        or Path(s).is_absolute()
        or any(x in ("", "..", ".") for x in s.split("/"))
        or re.search(r"[\\:\x00-\x1f]", s)
    ):
        fail("contract", name, "Use a relative file path like figures/main.svg")
    return s


def call(cmd, timeout=15, **kw):
    return subprocess.run(
        list(map(str, cmd)), check=True, capture_output=True, timeout=timeout, **kw
    ).stdout


class Problem(Exception):
    def __init__(self, category, where, hint):
        self.item = dict(category=category, where=str(where), hint=str(hint))
        super().__init__(packed(self.item))


def fail(category, where, hint):
    raise Problem(category, where, hint)


def issue(kind, where, detail):
    return {"category": kind, "where": str(where), "detail": str(detail)}


def emit(status, errors, action):
    print(
        packed(
            {
                "ok": status == "complete" and not errors,
                "status": status,
                "hard_fails": errors,
                "next": action,
            }
        ),
        flush=True,
    )


def col(n):
    word = ""
    while n:
        n, r = divmod(n - 1, 26)
        word = chr(65 + r) + word
    return word


def colnum(s):
    n = 0
    for c in s:
        n = n * 26 + ord(c) - 64
    return n


def refs(v):
    if isinstance(v, list):
        return list(dict.fromkeys(t for x in v for t in refs(x)))
    return [s for s in re.split(r"[,;\s]+", str(v or "")) if s]


def resolve(db, ids, where="src"):
    records = []
    for key in refs(ids):
        if key in db["spans"]:
            records.append(db["spans"][key])
            continue
        m = re.fullmatch(r"(S\d+)!([A-Za-z]+)(\d+)(?::([A-Za-z]+)(\d+))?", key)
        if m and m[1] in db["tables"]:
            table = db["tables"][m[1]]
            left, right = colnum(m[2].upper()), colnum((m[4] or m[2]).upper())
            top, bottom = int(m[3]), int(m[5] or m[3])
            if 1 <= left <= right <= table["width"] and 1 <= top <= bottom <= len(table["rows"]):
                rows = [r[left - 1 : right] for r in table["rows"][top - 1 : bottom]]
                headers = table["headers"][left - 1 : right]
                records.append(
                    dict(
                        cell_range=key,
                        source_file=table["source_file"],
                        sheet=table["sheet"],
                        sha256=table["sha256"],
                        headers=headers,
                        values=rows,
                        quote="\n".join(" | ".join(r) for r in [headers] + rows),
                    )
                )
                continue
        fail(
            "evidence",
            where,
            f"Unknown {key!r}. Copy exact span_id or S1!B2:B4 from prepare; check sheet bounds.",
        )
    if not records:
        fail("evidence", where, 'Supply "src":["p1-s01"] using actual prepare IDs.')
    return records


def cell(db, key):
    a = resolve(db, key, key)[0]
    if "values" not in a or len(a["values"]) != 1 or len(a["values"][0]) != 1:
        fail("evidence", key, "Use a single physical cell, e.g. S1!C2")
    return a["values"][0][0]


def svg_root(raw):
    if isinstance(raw, str):
        raw = raw.encode()
    if re.search(rb"<!ENTITY", raw, re.I):
        fail("artifact", "SVG", "Expand XML entities offline before editing")
    root = ET.fromstring(raw, parser=ET.XMLParser(target=ET.TreeBuilder(insert_comments=True)))
    if tag(root) != "svg":
        fail("artifact", "SVG", "Choose an SVG document")
    for e in root.iter():
        if tag(e) in ("script", "foreignObject") or any(
            tagname.lower().startswith("on")
            or (
                tagname.endswith("href")
                and tag(e) in ("image", "use")
                and not value.startswith(("#", "data:"))
            )
            for tagname, value in e.attrib.items()
        ):
            fail("artifact", tag(e), "Remove active/external content or supply a self-contained source.")
    return root
