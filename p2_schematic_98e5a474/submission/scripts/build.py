"""Build in isolation, validate on disk, then publish the entire verified bundle."""

import sys

sys.dont_write_bytecode = True
from common import *
from schematic_svg import generate, readback, STYLE, overlap, cross, pad, points
from finish import publish, seal, stop
import math, struct, zlib, time


def png_info(path, ppm=None):
    raw = path.read_bytes()
    if raw[:8] != b"\x89PNG\r\n\x1a\n":
        raise ValueError("invalid PNG signature")
    pos = 8
    parts = []
    pixels = []
    density = None
    while pos < len(raw):
        length = struct.unpack(">I", raw[pos : pos + 4])[0]
        body = raw[pos + 4 : pos + length + 8]
        if zlib.crc32(body) != struct.unpack(">I", raw[pos + 8 + length : pos + 12 + length])[0]:
            raise ValueError("PNG CRC")
        kind = body[:4]
        if kind == b"IHDR":
            w, h, depth, mode = struct.unpack(">IIBB", body[4:14])
        if kind == b"IDAT":
            pixels.append(body[4:])
        if kind == b"pHYs":
            density = struct.unpack(">IIB", body[4:])
        else:
            parts.append(raw[pos : pos + length + 12])
        pos += length + 12
    if kind != b"IEND" or not pixels or mode not in (2, 6) or not zlib.decompress(b"".join(pixels)):
        raise ValueError("missing RGB pixels")
    if ppm:
        body = b"pHYs" + struct.pack(">IIB", ppm, ppm, 1)
        parts.insert(1, struct.pack(">I", 9) + body + struct.pack(">I", zlib.crc32(body)))
        write(path, raw[:8] + b"".join(parts))
        return png_info(path)
    return dict(
        pixels=[w, h],
        color="RGB" if mode == 2 else "RGBA",
        bits=depth,
        dpi=round(density[0] * 0.0254, 3) if density and density[2] else None,
    )


def convert(backend, svg, pdf, png, dpi, timeout):
    if backend == "cairosvg":
        call(
            [
                sys.executable,
                "-B",
                "-c",
                "import cairosvg,sys;cairosvg.svg2pdf(url=sys.argv[1],write_to=sys.argv[2])",
                svg,
                pdf,
            ],
            timeout,
        )
    elif backend == "rsvg-convert":
        call([backend, "-f", "pdf", "-o", pdf, svg], timeout)
    elif backend == "inkscape":
        call([backend, svg, "--export-filename=" + str(pdf)], timeout)
    elif backend == "fitz":
        call(
            [
                sys.executable,
                "-B",
                "-c",
                "import fitz,sys,pathlib;d=fitz.open(sys.argv[1]);pathlib.Path(sys.argv[2]).write_bytes(d.convert_to_pdf())",
                svg,
                pdf,
            ],
            timeout,
        )
    elif backend == "soffice":
        call(
            [
                backend,
                "-env:UserInstallation=" + (WORK / "lo-profile").as_uri(),
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                pdf.parent,
                svg,
            ],
            timeout,
        )
    else:
        raise ValueError("unknown renderer")
    if not pdf.read_bytes().startswith(b"%PDF-"):
        raise ValueError("invalid PDF")
    try:
        import fitz
    except ImportError:
        info = call(["pdfinfo", pdf], timeout).decode()
        size = re.search(r"Page size:\s*([\d.]+) x ([\d.]+) pts", info)
        w, h = float(size[1]), float(size[2])
        lines = call(["pdffonts", pdf], timeout).decode().splitlines()[2:]
        fonts = [dict(name=t.split()[0], embedded=t.split()[-5] == "yes") for t in lines if t.strip()]
        call(["pdftoppm", "-singlefile", "-r", str(dpi), "-png", pdf, png.with_suffix("")], timeout)
        return w, h, fonts, None, [], None
    with fitz.open(str(pdf)) as doc:
        if len(doc) != 1:
            raise ValueError("expected one PDF page")
        page = doc[0]
        w, h = page.rect.width, page.rect.height
        if w * h * (dpi / 72) ** 2 > 95000000:
            raise ValueError("requested raster exceeds 95 MP; reduce dimensions")
        fonts = [
            dict(name=f[3], embedded=bool(f[0] and doc.extract_font(f[0])[-1])) for f in page.get_fonts()
        ]
        texts = page.get_text()
        glyphs = [
            dict(text=span["text"], bbox=list(span["bbox"]), pt=round(span["size"], 2))
            for block in page.get_text("dict", flags=0)["blocks"]
            for line in block.get("lines", [])
            for span in line["spans"]
        ]
        paths = page.get_drawings()
        vector = len(paths)
        if not paths and page.get_images() and not fonts:
            raise ValueError("image-only PDF")
    call(
        [
            sys.executable,
            "-B",
            "-c",
            "import fitz,sys;d=fitz.open(sys.argv[1]);d[0].get_pixmap(dpi=int(sys.argv[3]),alpha=False).save(sys.argv[2])",
            pdf,
            png,
            dpi,
        ],
        timeout,
    )
    return w, h, fonts, texts, glyphs, vector


def export(d, db, s, plan):
    dpi = max(300, int(s.get("dpi", STYLE["presets"].get(s.get("preset"), {}).get("dpi", 300))))
    limit = max(0.001, min(55, float(os.getenv("SCHEM_TIMEOUT", "22"))))
    svg, pdf, png = [d / ("schematic." + ext) for ext in ("svg", "pdf", "png")]
    backends = [
        key
        for key in ("rsvg-convert", "inkscape", "cairosvg", "fitz", "soffice")
        if key in db["environment"]["tools"]
    ]
    logs = []
    fallback = None
    root = svg_root(svg.read_bytes())
    labels = ["".join(e.itertext()) for e in root.iter() if tag(e) == "text"]
    cjk = set(re.findall(r"[\u3400-\u9fff]", "".join(labels)))
    for backend in backends:
        try:
            for path in (pdf, png):
                path.unlink(missing_ok=True)
            w, h, fonts, text, glyphs, vector = convert(backend, svg, pdf, png, dpi, limit)
            img = png_info(png, math.ceil(dpi / 0.0254))
            eff = [round(p * 72 / pt, 3) for p, pt in zip(img["pixels"], (w, h))]
            if min(eff) < dpi - 0.5:
                raise ValueError("raster density below requested resolution")
            if cjk and text is not None and not cjk.issubset(text):
                raise ValueError("unverified CJK glyphs: " + "".join(sorted(cjk - set(text)))[:20])
            if plan.get("width_mm") and abs(w * 25.4 / 72 - plan["width_mm"]) > 0.7:
                raise ValueError("page width differs from requested size")
            bad = [x["name"] for x in fonts if not x["embedded"]]
            warnings = []
            if not fonts or bad:
                warnings.append("PDF fonts missing or unembedded: " + str(bad))
            if text is not None:
                missing = [v for v in labels if re.sub(r"\s", "", v) not in re.sub(r"\s", "", text)]
                if missing:
                    warnings.append("Verify PDF extraction / font coverage: " + str(missing[:4]))
            outside = [
                g["text"]
                for g in glyphs
                if g["bbox"][0] < -2 or g["bbox"][1] < -2 or g["bbox"][2] > w + 2 or g["bbox"][3] > h + 2
            ]
            if outside:
                warnings.append("Review PDF edge clipping: " + str(outside[:5]))
            rec = dict(
                backend=backend,
                pdf_page_mm=[round(a * 25.4 / 72, 3) for a in (w, h)],
                pdf_fonts=fonts,
                all_fonts_embedded=bool(fonts) and not bad,
                vector_drawings=vector,
                pdf_text_boxes=glyphs,
                png=img,
                effective_dpi=eff,
                soft_warning=warnings,
                previous_attempts=list(logs),
            )
            if not warnings:
                return rec
            if not fallback:
                fallback = rec, pdf.read_bytes(), png.read_bytes()
        except Exception as ex:
            reason = (
                "timeout"
                if isinstance(ex, subprocess.TimeoutExpired)
                else (
                    ex.stderr.decode(errors="replace")[-200:]
                    if isinstance(ex, subprocess.CalledProcessError)
                    else str(ex)[:180]
                )
            )
            logs.append({"backend": backend, "error": reason})
    if fallback:
        rec, p, b = fallback
        write(pdf, p)
        write(png, b)
        return rec
    fail(
        "export",
        "PDF/PNG",
        "Check available renderers and fonts; retry with smaller width or finish --final. "
        + packed(logs)[:480],
    )


def audit_pdf(exports, plan, raw, report):
    """A second measurement in PDF points, including inherited SVG transforms."""
    rows = exports["pdf_text_boxes"]
    root = svg_root(raw)
    if not rows:
        report["soft_warning"].append("No PDF text boxes available. Inspect font substitution manually.")
        return

    def area(b):
        return (b[2] - b[0]) * (b[3] - b[1])

    rects = [g["bbox"] for g in rows]
    for j, a in enumerate(rects):
        for i in range(j):
            b = rects[i]
            if (
                overlap(a, b) > 0.52 * max(1, min(area(a), area(b)))
                and rows[i]["text"].strip()
                and rows[j]["text"].strip()
            ):
                fail(
                    "overlap",
                    rows[j]["text"] + " / " + rows[i]["text"],
                    "Separate overlapping rendered labels, reduce font size or use a shorter source label.",
                )
    if "geometry" not in plan:
        ratio = plan["width_mm"] * 72 / 25.4 / float(plan["viewBox"].split()[2])
        for e in root.iter():
            if e.get("data-role") == "edge" and tag(e) == "polyline":
                pts = [(x * ratio, y * ratio) for x, y in points(e)]
                for p, q in zip(pts, pts[1:]):
                    for j, a in enumerate(rects):
                        if cross(p, q, pad(a, -0.85)):
                            fail(
                                "overlap",
                                e.get("id"),
                                "Move edge away from rendered label " + rows[j]["text"][:60],
                            )
    report["pdf_min_text_pt"] = min(g["pt"] for g in rows)
    report["text_bounds"] = "SVG advance estimates plus measured PDF font boxes"
    if "geometry" not in plan:
        widths = [float(e.get("stroke-width")) * ratio for e in root.iter() if e.get("stroke-width")]
        report["stroke_pt"] = [round(min(widths), 3), round(max(widths), 3)]
    report["pdf_text_boxes_checked"] = len(rects)


def offline(d, s, db, raw):
    src = d / "source"
    for name in ("schematic_svg.py", "common.py", "prepare.py"):
        write(src / "scripts" / name, (HERE / name).read_bytes())
    write(
        src / "resources" / "schematic_styles.json",
        (HERE.parent / "resources" / "schematic_styles.json").read_bytes(),
    )
    write(src / "schematic_spec.json", s)
    data = {
        k: db[k]
        for k in ("files", "spans", "tables", "svg", "environment", "originals", "original_snippets")
    }
    write(src / "evidence.json", data)
    for t in db["tables"].values():
        name = t["source_file"]
        if not (src / "data" / name).exists():
            write(src / "data" / name, (IN / name).read_bytes())
    for path in db["originals"]:
        write(src / "original" / path, (IN / path).read_bytes())
    if s.get("mode") == "rebuild" or s.get("strategy") == "rebuild":
        path = s.get("source_svg", s.get("source"))
        if path:
            write(src / "original" / safe(path), (IN / safe(path)).read_bytes())
    write(
        src / "README.md",
        "Run python3 -B scripts/schematic_svg.py here to create replayed.svg offline. Edit schematic_spec.json or a bound cell in data/ to redraw. Original evidence is frozen in evidence.json. For audited exports run prepare and build again with the revised input.\n",
    )
    try:
        actual = (
            call([sys.executable, "-B", src / "scripts" / "schematic_svg.py"], 25, cwd=src)
            .decode()
            .strip()
        )
    except Exception as ex:
        fail("artifact", "source", f"Replay failed: {getattr(ex, 'stderr', str(ex))!s}"[-400:])
    if actual != sha(raw) or digest(src / "replayed.svg") != actual:
        fail("artifact", "source", "Recheck deterministic rendering and input changes.")
    (src / "replayed.svg").unlink()
    return actual


def build(db, s):
    stage = WORK / "staging"
    if stage.exists():
        shutil.rmtree(stage)
    stage.mkdir()
    db.update(originals={}, original_snippets={})
    for f in db["files"]:
        name = f["source_file"]
        if name == "@task.md":
            continue
        p = IN / name
        if not p.is_file() or digest(p) != f["sha256"]:
            fail("evidence", name, "Input changed. Run prepare.py and check src values.")
        if name == s.get("source_svg", s.get("source")) and name.endswith((".svg", ".SVG")):
            raw = p.read_text("utf-8-sig")
            db["originals"][name] = raw
            db["original_snippets"] = {
                str(j): ET.tostring(v, encoding="unicode")[:520]
                for j, v in enumerate(svg_root(raw).iter())
            }
    raw, plan = generate(s, db)
    svg = stage / "schematic.svg"
    write(svg, raw)
    report, mapping, reverse = readback(svg, plan, db, raw)
    exports = export(stage, db, s, plan)
    report, mapping, reverse = readback(svg, plan, db, raw)
    replay = offline(stage, s, db, raw)
    audit_pdf(exports, plan, raw, report)
    report.update(
        version=VERSION,
        case_id=db["case_id"],
        svg_sha256=digest(svg),
        replay_sha256=replay,
        exports=exports,
        hard_fails=[],
    )
    report["soft_warning"] += exports["soft_warning"]
    uncertainty = list(db["uncertainty"])
    for item in s.get("uncertainty", []):
        uncertainty.append(
            item
            if isinstance(item, dict)
            and item.get("category") in ("material_missing", "undeterminable", "runtime_failure")
            else issue("undeterminable", "spec", item)
        )
    for e in plan.get("edges", []):
        if e["type"] in ("unknown", "putative"):
            note = e.get("basis") or "Unconfirmed relationship, dashed and marked ?"
            if not any(
                x.get("detail") == note and (e["id"] == x.get("where") or x.get("where") in e["src"])
                for x in uncertainty
            ):
                uncertainty.append(issue("undeterminable", e["id"], note))
    if "diff" in plan:
        write(stage / "before_after_diff.json", plan["diff"])
    write(stage / "element_map.json", mapping)
    write(stage / "source_to_elements.json", reverse)
    buf = io.StringIO()
    keys = list(dict.fromkeys(k for m in mapping for k in m))
    wr = csv.DictWriter(buf, fieldnames=keys)
    wr.writeheader()
    for m in mapping:
        wr.writerow({**m, "sources": packed(m["sources"])})
    write(stage / "element_map.csv", buf.getvalue())
    write(stage / "change_records.json", plan["changes"])
    write(stage / "validation.json", report)
    write(stage / "drawing.json", plan)
    paths = {ext: f"schematic.{ext}" for ext in ("svg", "pdf", "png")}
    paths.update(
        element_map="element_map.json",
        source_to_elements="source_to_elements.json",
        validation="validation.json",
        change_records="change_records.json",
        drawing="drawing.json",
        source_dir="source/",
    )
    if "diff" in plan:
        paths["before_after_diff"] = "before_after_diff.json"
    meta = dict(
        version=VERSION,
        case_id=db["case_id"],
        paths=paths,
        changes=plan["changes"],
        uncertainty=uncertainty,
        sources=db["files"],
        spec_sha256=sha(packed({k: v for k, v in s.items() if k != "contract_values"}).encode()),
        hashes={str(p.relative_to(stage)): digest(p) for p in sorted(stage.rglob("*")) if p.is_file()},
    )
    failures = seal(stage, db, meta, s.get("contract_values", {}))
    pending = WORK / "pending"
    if pending.exists():
        shutil.rmtree(pending)
    if failures and (OUT / "run_state.json").exists():
        os.replace(stage, pending)
    else:
        publish(stage)
    print(
        packed(
            dict(
                elements=report["elements"],
                coverage=report["source_coverage"],
                backend=exports["backend"],
                dpi=exports["effective_dpi"],
                soft_warning=report["soft_warning"],
                uncertainty=uncertainty[:8],
            )
        )
    )
    emit(meta["status"], failures, "repair_contract" if failures else "done")


if __name__ == "__main__":
    db = read(INDEX, {"case_id": "unknown", "contract": {}})
    try:
        if "files" not in db:
            fail("artifact", "inventory", "Run prepare.py first.")
        if not SPEC.exists():
            fail("spec", SPEC, "Write schematic_spec.json in the work directory.")
        build(db, read(SPEC))
    except Problem as ex:
        export_error = ex.item["category"] == "export"
        stop(
            db,
            [ex.item],
            "final" if export_error else "repair_spec",
            "blocked" if export_error else "incomplete",
        )
    except Exception as ex:
        import traceback

        write(WORK / "diagnostic.txt", traceback.format_exc())
        stop(
            db,
            [
                dict(
                    category="spec",
                    where="schematic_spec.json",
                    hint=f"{type(ex).__name__}: {str(ex)[:240]}. Check key types and required fields.",
                )
            ],
        )
