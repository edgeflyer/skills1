#!/usr/bin/env python3
"""SVG I/O: vector PDF + >=300 DPI PNG export chain (every external renderer under a
hard timeout, page size = figure size), PDF font/text inspection, real PNG pixel
inspection, and source-preserving in-place edits of supplied (third-party, id-less)
SVGs with a structural topology-invariance signature.

Pure standard library; renderers and PIL/numpy/fitz are probed at runtime.
"""
from __future__ import annotations

from collections import Counter
import hashlib
import math
import os
import re
import shutil
import sys
import tempfile
import zlib
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

sys.dont_write_bytecode = True
sys.path.insert(0, str(Path(__file__).resolve().parent))
import common as C  # noqa: E402

MM = 96.0 / 25.4  # px per mm


def f2(x: float) -> float:
    return round(float(x), 2)


def _full_el_text(el: Any) -> str:
    """Visible text of a <text>: tspans that start a new line (own x / y / dy) are joined
    with a space, inline tspans without one (sub/superscripts, styled words) are glued."""
    parts: List[str] = [el.text or ""]
    for c in el:
        if c.tag.rsplit("}", 1)[-1] == "tspan":
            t = "".join(c.itertext())
            newline = any(c.get(k) not in (None, "", "0") for k in ("x", "y", "dy"))
            if newline and parts and "".join(parts).strip() and t and not "".join(parts).endswith(" "):
                parts.append(" ")
            parts.append(t)
        else:
            parts.append("".join(c.itertext()))
        parts.append(c.tail or "")
    return "".join(parts)


def _sample_svg_path_points(d: str) -> List[Tuple[float, float]]:
    """Parse M/L/Q/C path commands into dense polyline points for accurate intersection/endpoint checks."""
    tokens = re.findall(r"[MLQCZmlqcz]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?", d or "")
    pts: List[Tuple[float, float]] = []
    i = 0
    cmd = ""
    cur = (0.0, 0.0)
    while i < len(tokens):
        if tokens[i].isalpha():
            cmd = tokens[i]
            i += 1
            if cmd in ("Z", "z") and pts:
                pts.append(pts[0])
            continue
        if cmd in ("M", "L") and i + 1 < len(tokens):
            cur = (float(tokens[i]), float(tokens[i + 1]))
            pts.append(cur)
            i += 2
            if cmd == "M":
                cmd = "L"
        elif cmd == "Q" and i + 3 < len(tokens):
            x1, y1, x2, y2 = float(tokens[i]), float(tokens[i + 1]), float(tokens[i + 2]), float(tokens[i + 3])
            p0 = cur
            for s in (0.25, 0.5, 0.75, 1.0):
                mt = 1.0 - s
                pts.append((mt * mt * p0[0] + 2 * mt * s * x1 + s * s * x2,
                            mt * mt * p0[1] + 2 * mt * s * y1 + s * s * y2))
            cur = (x2, y2)
            i += 4
        elif cmd == "C" and i + 5 < len(tokens):
            x1, y1, x2, y2, x3, y3 = [float(tokens[i + k]) for k in range(6)]
            p0 = cur
            for s in (0.2, 0.4, 0.6, 0.8, 1.0):
                mt = 1.0 - s
                pts.append((mt**3 * p0[0] + 3 * mt**2 * s * x1 + 3 * mt * s**2 * x2 + s**3 * x3,
                            mt**3 * p0[1] + 3 * mt**2 * s * y1 + 3 * mt * s**2 * y2 + s**3 * y3))
            cur = (x3, y3)
            i += 6
        else:
            i += 1
    return pts



def _f(v: Optional[str], default: float = 0.0) -> float:
    try:
        return float(v)
    except Exception:
        return default


def _defs_have_glyph_paths(path: Path) -> bool:
    import xml.etree.ElementTree as ET

    root = ET.parse(str(path)).getroot()
    for el in root.iter():
        if el.tag.rsplit("}", 1)[-1] == "path":
            d = el.get("d") or ""
            if len(d) > 2000:
                return True
    return False



def probe_exporters() -> Dict[str, Any]:
    info: Dict[str, Any] = {}
    try:
        import cairosvg  # noqa: F401

        info["cairosvg"] = "python module present"
    except Exception:
        info["cairosvg"] = None
    for tool in ("rsvg-convert", "inkscape", "pdftoppm", "pdftotext", "pdffonts", "soffice"):
        info[tool] = bool(C.which(tool))
    try:
        import fitz  # noqa: F401

        info["fitz"] = "python module present"
    except Exception:
        info["fitz"] = None
    info["chromium"] = _chromium_bin() is not None
    return info


def _chromium_bin() -> Optional[str]:
    cands = [C.which("chromium"), C.which("chromium-browser"), C.which("google-chrome"),
             "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
             "/usr/bin/chromium", "/snap/bin/chromium"]
    for c in cands:
        if c and Path(c).exists():
            return c
    try:
        import playwright  # noqa: F401
    except Exception:
        return None
    for p in (Path.home() / ".cache/ms-playwright", Path("/root/.cache/ms-playwright"), Path("/ms-playwright")):
        if p.is_dir():
            for d in sorted(p.glob("chromium-*"), reverse=True):
                for cand in d.glob("**/chrome"):
                    return str(cand)
    return None


def _run_tool(cmd: List[str], timeout: float = 60.0, env: Optional[Dict[str, str]] = None) -> Tuple[int, str, str]:
    return C.run(cmd, timeout, env=env)


def export_pdf_png(svg_path: Path, stem: Path, dpi: int = 300, title: str = "") -> Dict[str, Any]:
    """Real vector PDF and >=300 DPI PNG through whatever renderer the container has.
    Every external renderer runs as a subprocess with a hard timeout."""
    pdf_out = stem.with_suffix(".pdf")
    png_out = stem.with_suffix(".png")
    rep: Dict[str, Any] = {"pdf": None, "png": None, "tools": {}, "errors": []}
    for p in (pdf_out, png_out):
        try:
            p.unlink()
        except Exception:
            pass

    # --- vector PDF: chromium (real text + CoreText/fontconfig CJK) > cairosvg > rsvg > inkscape > fitz
    #     > built-in standard-library writer (always available) > soffice
    # ROUTE_EXPORTERS=stdlib is a test switch that skips every external renderer for the PDF.
    stdlib_only = os.environ.get("ROUTE_EXPORTERS", "").strip() == "stdlib"
    chrom = None if stdlib_only else _chromium_bin()
    if chrom:
        prof = tempfile.mkdtemp(prefix="dgchrom-")
        env = dict(os.environ)
        env["HOME"] = prof
        # wrap the SVG in a page whose @page size equals the canvas, so the PDF page = figure size
        wpx, hpx = svg_canvas_px(svg_path)
        html = stem.with_name(stem.name + "__print.html")
        svg_txt = svg_path.read_text(encoding="utf-8", errors="ignore")
        svg_txt = re.sub(r"^\s*<\?xml[^>]*\?>", "", svg_txt)
        html.write_text("<!DOCTYPE html><html><head><meta charset='utf-8'><style>"
                        f"@page{{size:{wpx:.2f}px {hpx:.2f}px;margin:0}}html,body{{margin:0;padding:0;background:#fff}}"
                        "svg{display:block}</style></head><body>" + svg_txt + "</body></html>", encoding="utf-8")
        code, _, err = _run_tool([chrom, "--headless=new", "--disable-gpu", "--no-sandbox", "--no-pdf-header-footer",
                                  "--disable-crash-reporter", "--use-mock-keychain", "--password-store=basic",
                                  "--no-first-run", "--disable-sync", "--hide-scrollbars",
                                  f"--user-data-dir={prof}", f"--print-to-pdf={pdf_out}", f"file://{html}"],
                                 timeout=60.0, env=env)
        try:
            html.unlink()
        except Exception:
            pass
        try:
            shutil.rmtree(prof, ignore_errors=True)
        except Exception:
            pass
        if code == 0 and pdf_out.exists() and pdf_out.stat().st_size > 400:
            rep["pdf"] = str(pdf_out)
            rep["tools"]["pdf"] = f"chromium-headless ({Path(chrom).name})"
        else:
            rep["errors"].append(f"chromium pdf failed rc={code}: {err[:120]}")
            if pdf_out.exists():
                pdf_out.unlink()
    if rep["pdf"] is None and not stdlib_only:
        try:
            import cairosvg

            cairosvg.svg2pdf(url=str(svg_path), write_to=str(pdf_out))
            if pdf_out.exists() and pdf_out.stat().st_size > 400:
                rep["pdf"] = str(pdf_out)
                rep["tools"]["pdf"] = "cairosvg"
        except Exception as e:
            rep["errors"].append(f"cairosvg pdf failed: {str(e)[:120]}")
    if rep["pdf"] is None and not stdlib_only and C.which("rsvg-convert"):
        code, _, err = _run_tool([C.which("rsvg-convert"), "-f", "pdf", "-o", str(pdf_out), str(svg_path)])
        if code == 0 and pdf_out.exists() and pdf_out.stat().st_size > 400:
            rep["pdf"] = str(pdf_out)
            rep["tools"]["pdf"] = "rsvg-convert"
        else:
            rep["errors"].append(f"rsvg-convert pdf failed rc={code}: {err[:120]}")
    if rep["pdf"] is None and not stdlib_only and C.which("inkscape"):
        code, _, err = _run_tool([C.which("inkscape"), str(svg_path), "--export-type=pdf", f"--export-filename={pdf_out}"])
        if code != 0:
            code, _, err = _run_tool([C.which("inkscape"), "--export-pdf=" + str(pdf_out), str(svg_path)])
        if code == 0 and pdf_out.exists() and pdf_out.stat().st_size > 400:
            rep["pdf"] = str(pdf_out)
            rep["tools"]["pdf"] = "inkscape"
        else:
            rep["errors"].append(f"inkscape pdf failed rc={code}: {err[:120]}")
    if rep["pdf"] is None and not stdlib_only:
        try:
            import fitz

            src = fitz.open(str(svg_path))
            pdf_bytes = src.convert_to_pdf()      # an SVG document cannot be saved as PDF directly
            src.close()
            doc = fitz.open("pdf", pdf_bytes)
            doc.save(str(pdf_out))
            doc.close()
            if pdf_out.exists() and pdf_out.stat().st_size > 400:
                rep["pdf"] = str(pdf_out)
                rep["tools"]["pdf"] = "pymupdf"
        except Exception as e:
            rep["errors"].append(f"fitz pdf failed: {type(e).__name__}: {str(e)[:120]}")
    if rep["pdf"] is None:
        try:
            import pdf_writer

            info = pdf_writer.write_pdf(svg_path, pdf_out)
            if pdf_out.exists() and pdf_out.stat().st_size > 400:
                rep["pdf"] = str(pdf_out)
                rep["tools"]["pdf"] = "built-in stdlib pdf_writer (" + "; ".join(info.get("fonts") or ["no text"]) + ")"
                if info.get("missing_glyphs"):
                    rep["pdf_missing_glyphs"] = info["missing_glyphs"]
                if info.get("images_skipped"):
                    rep["pdf_images_omitted"] = info["images_skipped"]
        except Exception as e:
            rep["errors"].append(f"stdlib pdf_writer failed: {type(e).__name__}: {str(e)[:120]}")
    if rep["pdf"] is None and C.which("soffice"):
        soffice_bin = C.which("soffice") or "soffice"
        tmp = stem.parent
        prof = tempfile.mkdtemp(prefix="dglo-")
        env = dict(os.environ)
        env["HOME"] = prof
        code, _, err = _run_tool([soffice_bin, f"-env:UserInstallation=file://{prof}", "--headless", "--convert-to", "pdf",
                                  "--outdir", str(tmp), str(svg_path)], env=env)
        try:
            shutil.rmtree(prof, ignore_errors=True)
        except Exception:
            pass
        made = tmp / (stem.name + ".pdf")
        if code == 0 and made.exists():
            if str(made) != str(pdf_out):
                shutil.move(str(made), str(pdf_out))
            rep["pdf"] = str(pdf_out)
            rep["tools"]["pdf"] = "soffice"
        else:
            rep["errors"].append(f"soffice pdf failed rc={code}: {err[:120]}")

    # --- PNG at >= dpi: prefer rendering the PDF (exact match with vector), then direct SVG
    png_dpi = None
    if rep["pdf"] and not stdlib_only and C.which("pdftoppm"):
        code, _, err = _run_tool([C.which("pdftoppm"), "-r", str(dpi), "-png", "-singlefile", str(pdf_out), str(stem)])
        made = stem.with_name(stem.name + ".png")
        if code == 0 and made.exists():
            if str(made) != str(png_out):
                shutil.move(str(made), str(png_out))
            rep["png"] = str(png_out)
            rep["tools"]["png"] = f"pdftoppm -r {dpi}"
    if rep["png"] is None and rep["pdf"] and not stdlib_only:
        try:
            import fitz

            doc = fitz.open(str(pdf_out))
            doc[0].get_pixmap(dpi=dpi, alpha=False).save(str(png_out))
            doc.close()
            if png_out.exists():
                rep["png"] = str(png_out)
                rep["tools"]["png"] = f"pymupdf dpi={dpi}"
        except Exception as e:
            rep["errors"].append(f"fitz png failed: {str(e)[:120]}")
    if rep["png"] is None and not stdlib_only:
        try:
            import cairosvg

            # the SVG is sized in px (96 per inch): scale, not dpi, gives the 300-dpi pixel count
            cairosvg.svg2png(url=str(svg_path), write_to=str(png_out), scale=dpi / 96.0)
            if png_out.exists():
                rep["png"] = str(png_out)
                rep["tools"]["png"] = f"cairosvg dpi={dpi}"
        except Exception as e:
            rep["errors"].append(f"cairosvg png failed: {str(e)[:120]}")
    if rep["png"] is None and not stdlib_only and C.which("rsvg-convert"):
        zoom = f"{dpi / 96:.3f}"
        code, _, err = _run_tool([C.which("rsvg-convert"), "-z", zoom, "-o", str(png_out), str(svg_path)])
        if code == 0 and png_out.exists():
            rep["png"] = str(png_out)
            rep["tools"]["png"] = f"rsvg-convert zoom={zoom}"
        else:
            rep["errors"].append(f"rsvg-convert png failed rc={code}: {err[:120]}")
    if rep["png"] is None and not stdlib_only and C.which("inkscape"):
        code, _, err = _run_tool([C.which("inkscape"), str(svg_path), f"--export-dpi={dpi}", "--export-type=png", f"--export-filename={png_out}"])
        if code == 0 and png_out.exists():
            rep["png"] = str(png_out)
            rep["tools"]["png"] = f"inkscape dpi={dpi}"
        else:
            rep["errors"].append(f"inkscape png failed rc={code}: {err[:120]}")
    if rep["png"] is None and chrom:
        prof = tempfile.mkdtemp(prefix="dgchrom-")
        env = dict(os.environ)
        env["HOME"] = prof
        try:
            # window = the SVG's CSS size, device scale = dpi / 96: the figure fills the raster at `dpi`
            wpx_, hpx_ = svg_canvas_px(svg_path)
            sc = dpi / 96.0
            _run_tool([chrom, "--headless=new", "--disable-gpu", "--no-sandbox", "--disable-crash-reporter",
                       "--use-mock-keychain", "--password-store=basic", "--no-first-run", "--disable-sync",
                       "--hide-scrollbars", "--default-background-color=ffffffff",
                       f"--user-data-dir={prof}", f"--window-size={int(math.ceil(wpx_))},{int(math.ceil(hpx_))}",
                       f"--force-device-scale-factor={sc:.4f}", f"--screenshot={png_out}", f"file://{svg_path}"], env=env)
            if png_out.exists():
                gw, gh = png_size(png_out)
                if abs(gw - wpx_ * sc) <= 0.02 * wpx_ * sc + 4 and abs(gh - hpx_ * sc) <= 0.02 * hpx_ * sc + 4:
                    rep["png"] = str(png_out)
                    rep["tools"]["png"] = f"chromium screenshot scale={sc:.3f}"
                else:   # the browser ignored the scale: do not ship a raster the figure does not fill
                    rep["errors"].append(f"chromium png size {gw}x{gh} != expected {int(wpx_ * sc)}x{int(hpx_ * sc)}")
                    png_out.unlink()
        except Exception as e:
            rep["errors"].append(f"chromium png failed: {str(e)[:120]}")
        try:
            shutil.rmtree(prof, ignore_errors=True)
        except Exception:
            pass
    raster_text_lost = 0
    if rep["png"] is None:
        tmp_pdf = stem.with_name(stem.name + ".raster-src.pdf")
        try:   # pure standard library: the built-in writer's PDF (embedded TrueType outlines) drawn at `dpi`
            import png_raster

            src = Path(rep["pdf"]) if rep["pdf"] and "pdf_writer" in str(rep["tools"].get("pdf")) else None
            lost_in_pdf = int(rep.get("pdf_images_omitted") or 0) if src is not None else 0
            if src is None:
                import pdf_writer

                lost_in_pdf = int(pdf_writer.write_pdf(svg_path, tmp_pdf).get("images_skipped") or 0)
                src = tmp_pdf
            info = png_raster.rasterize_pdf(src, png_out, dpi)
            if png_out.exists():
                rep["png"] = str(png_out)
                rep["tools"]["png"] = f"built-in stdlib png_raster dpi={info.get('dpi')}"
                rep["png_actual_dpi"] = int(info.get("dpi") or dpi)   # lower than asked when the canvas is huge
                if info.get("images_skipped") or lost_in_pdf:
                    rep["png_images_omitted"] = int(info.get("images_skipped") or 0) + lost_in_pdf
                raster_text_lost = int(info.get("text_not_drawn") or 0) + int(info.get("glyphs_missing") or 0)
        except Exception as e:
            rep["errors"].append(f"stdlib png_raster failed: {type(e).__name__}: {str(e)[:120]}")
        finally:
            try:
                tmp_pdf.unlink()
            except FileNotFoundError:
                pass
    if raster_text_lost and not stdlib_only:
        # no font file to draw from: PIL's own font is better than a PNG without labels
        try:
            alt = png_out.with_name(png_out.stem + ".pil.png")
            _pil_rasterize(svg_path, alt, dpi)
            if alt.exists():
                os.replace(str(alt), str(png_out))
                rep["tools"]["png"] = f"PIL rasterizer fallback dpi={dpi} (built-in rasteriser had no glyph outlines)"
                rep["png_actual_dpi"] = dpi
                raster_text_lost = 0
                n_img = count_images(svg_path)
                if n_img:
                    rep["png_images_omitted"] = n_img   # the PIL fallback draws shapes and text, not raster images
        except Exception as e:
            rep["errors"].append(f"PIL fallback failed: {str(e)[:120]}")
    if raster_text_lost:
        rep["png_text_not_drawn"] = raster_text_lost
    if rep["png"] is None and not stdlib_only:
        try:
            _pil_rasterize(svg_path, png_out, dpi)
            if png_out.exists():
                rep["png"] = str(png_out)
                rep["tools"]["png"] = f"PIL rasterizer fallback dpi={dpi}"
                if count_images(svg_path):
                    rep["png_images_omitted"] = count_images(svg_path)
        except Exception as e:
            rep["errors"].append(f"PIL fallback failed: {str(e)[:120]}")
    if rep["png"] and rep.get("pdf_images_omitted") and re.match(r"(pdftoppm|pymupdf)", str(rep["tools"].get("png"))):
        # drawn from a PDF that already lacks those images
        rep["png_images_omitted"] = max(int(rep.get("png_images_omitted") or 0), int(rep["pdf_images_omitted"]))
    if rep["png"]:
        _set_png_dpi(Path(rep["png"]), min(dpi, int(rep.get("png_actual_dpi") or dpi)))
        png_dpi = png_dpi_or(Path(rep["png"]), dpi)
        rep["png_dpi"] = png_dpi
        pw_px, ph_px = png_size(Path(rep["png"]))
        rep["png_width_px"] = pw_px
        rep["png_height_px"] = ph_px
    if rep["pdf"]:
        rep["pdf_page_mm"] = pdf_page_mm(Path(rep["pdf"]))
        wpx, hpx = svg_canvas_px(svg_path)
        rep["canvas_mm"] = [round(wpx / MM, 1), round(hpx / MM, 1)]
    rep["errors"] = rep["errors"][:6]
    return rep


def count_images(svg_path: Path) -> int:
    """Visible <image> elements (raster insets) in an SVG."""
    import xml.etree.ElementTree as ET
    try:
        root = ET.parse(str(svg_path)).getroot()
    except Exception:
        return 0
    n = 0
    for el in _visible_iter(root):
        if el.tag.rsplit("}", 1)[-1] == "image":
            n += 1
    return n


def redraw_png(pdf_path: Path, png_path: Path, dpi: int, rep: Dict[str, Any], why: str) -> None:
    """Redraw the PNG from a (built-in writer) PDF and refresh every PNG fact in the export report."""
    import png_raster

    tmp = png_path.with_name(png_path.stem + ".redraw.png")
    info = png_raster.rasterize_pdf(pdf_path, tmp, dpi)
    if not tmp.is_file():
        raise RuntimeError("rasteriser wrote no PNG")
    os.replace(str(tmp), str(png_path))
    actual = int(info.get("dpi") or dpi)
    _set_png_dpi(png_path, min(dpi, actual))
    rep.setdefault("tools", {})["png"] = f"built-in stdlib png_raster dpi={actual} ({why})"
    rep["png_actual_dpi"] = actual
    rep["png_dpi"] = png_dpi_or(png_path, dpi)
    rep["png_width_px"], rep["png_height_px"] = png_size(png_path)
    lost_img = int(info.get("images_skipped") or 0) + int(rep.get("pdf_images_omitted") or 0)
    rep.pop("png_images_omitted", None)
    if lost_img:
        rep["png_images_omitted"] = lost_img
    lost_txt = int(info.get("text_not_drawn") or 0) + int(info.get("glyphs_missing") or 0)
    rep.pop("png_text_not_drawn", None)
    if lost_txt:
        rep["png_text_not_drawn"] = lost_txt


def svg_canvas_px(path: Path) -> Tuple[float, float]:
    try:
        import xml.etree.ElementTree as ET

        root = ET.parse(str(path)).getroot()
        w = str(root.get("width") or "")
        h = str(root.get("height") or "")
        vb = (root.get("viewBox") or "").replace(",", " ").split()

        def _px(v: str, fallback: float) -> float:
            m = re.match(r"^\s*([0-9.]+)\s*(px|mm|pt|in|cm)?\s*$", v)
            if not m:
                return fallback
            val = float(m.group(1))
            unit = m.group(2) or "px"
            return val * {"px": 1.0, "mm": MM, "pt": 96 / 72.0, "in": 96.0, "cm": MM * 10}[unit]

        fw = float(vb[2]) if len(vb) == 4 else 680.0
        fh = float(vb[3]) if len(vb) == 4 else 480.0
        return _px(w, fw), _px(h, fh)
    except Exception:
        return 680.0, 480.0


def pdf_page_mm(path: Path) -> Optional[List[float]]:
    b = C.which("pdfinfo")
    if b:
        code, out, _ = C.run([b, str(path)], timeout=20)
        m = re.search(r"Page size:\s+([0-9.]+) x ([0-9.]+) pts", out or "")
        if code == 0 and m:
            return [round(float(m.group(1)) * 25.4 / 72, 1), round(float(m.group(2)) * 25.4 / 72, 1)]
    try:
        import fitz

        doc = fitz.open(str(path))
        r = doc[0].rect
        doc.close()
        return [round(r.width * 25.4 / 72, 1), round(r.height * 25.4 / 72, 1)]
    except Exception:
        pass
    try:   # standard library: the first page's MediaBox (inherited through the page tree)
        import pdf_text as PT

        doc = PT._Doc(Path(path).read_bytes())
        pg = doc.pages()[0]
        mb = [float(doc.get(v)) for v in doc.get(pg.get("MediaBox"))]
        return [round((mb[2] - mb[0]) * 25.4 / 72, 1), round((mb[3] - mb[1]) * 25.4 / 72, 1)]
    except Exception:
        return None


def _find_font_file(need_cjk: bool = False) -> Optional[str]:
    cjk_cands = [
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc",
        "/System/Library/Fonts/Hiragino Sans GB.ttc",
        "/System/Library/Fonts/PingFang.ttc",
        "/System/Library/Fonts/STHeiti Medium.ttc",
    ]
    latin_cands = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
        "/System/Library/Fonts/Helvetica.ttc",
        "/System/Library/Fonts/Supplemental/Arial.ttf",
        "/Library/Fonts/Arial.ttf",
    ]
    cands = (cjk_cands + latin_cands) if need_cjk else (latin_cands + cjk_cands)
    for c in cands:
        if Path(c).is_file():
            return c
    if C.which("fc-match"):
        q = ":lang=zh" if need_cjk else "sans-serif"
        code, out, _ = C.run(["fc-match", "-f", "%{file}", q], timeout=20)
        if code == 0 and out.strip() and Path(out.strip()).is_file():
            return out.strip()
    return None


def _pil_rasterize(svg_path: Path, png_out: Path, dpi: int = 300) -> None:
    """Last-resort PNG renderer for the skill's own SVG subset."""
    import xml.etree.ElementTree as ET

    try:
        from PIL import Image, ImageDraw, ImageFont
    except Exception as e:
        raise RuntimeError(f"PIL unavailable: {e}") from e
    raw_svg = svg_path.read_text(encoding="utf-8", errors="ignore")
    root = ET.fromstring(raw_svg)
    w_px = float(root.get("width") or 700)
    h_px = float(root.get("height") or 500)
    scale = dpi / 96.0
    W, H = int(w_px * scale), int(h_px * scale)
    img = Image.new("RGB", (W, H), "#FFFFFF")
    draw = ImageDraw.Draw(img)
    font_file = _find_font_file(need_cjk=C.has_cjk(raw_svg))
    fonts: Dict[int, Any] = {}

    def F(size: float) -> Any:
        if not font_file:
            return ImageFont.load_default()
        key = max(6, int(round(size)))      # size is already in output pixels
        if key not in fonts:
            fonts[key] = ImageFont.truetype(font_file, key)
        return fonts[key]

    def col(c: Optional[str], default: str = "#000000") -> str:
        if not c or c.startswith("url("):
            return default
        return c

    def dash_gaps(el_attrs: Dict[str, str]) -> Optional[Tuple[int, int]]:
        m = re.match(r"([\d.]+)[,\s]+([\d.]+)", el_attrs.get("stroke-dasharray", ""))
        if m:
            return max(1, int(float(m.group(1)) * scale)), max(1, int(float(m.group(2)) * scale))
        return None

    def draw_dashed(dr: Any, pts: List[Tuple[float, float]], fillc: str, width: float, gaps: Tuple[int, int]) -> None:
        on, off = gaps
        for i in range(len(pts) - 1):
            a, b = pts[i], pts[i + 1]
            dist = math.hypot(b[0] - a[0], b[1] - a[1])
            if dist < 1e-3:
                continue
            pos = 0.0
            pen_on = True
            while pos < dist:
                step = on if pen_on else off
                nxt = min(dist, pos + step)
                if pen_on:
                    t0, t1 = pos / dist, nxt / dist
                    dr.line([(a[0] + (b[0] - a[0]) * t0, a[1] + (b[1] - a[1]) * t0),
                             (a[0] + (b[0] - a[0]) * t1, a[1] + (b[1] - a[1]) * t1)],
                            fill=fillc, width=max(1, int(width)))
                pos = nxt
                pen_on = not pen_on

    for el in root.iter():
        tag = el.tag.rsplit("}", 1)[-1]
        a = el.attrib
        try:
            if tag == "rect":
                x, y = float(a["x"]) * scale, float(a["y"]) * scale
                w, h = float(a["width"]) * scale, float(a["height"]) * scale
                fill = a.get("fill", "none")
                outline = a.get("stroke")
                wid = max(1, int(float(a.get("stroke-width", 1)) * scale)) if outline else 0
                box = [x, y, x + w, y + h]
                if fill and fill != "none":
                    fc = col(fill, "#CBD5E1")
                    op_ = a.get("opacity") or a.get("fill-opacity")
                    if op_ and fc.startswith("#") and len(fc) == 7:
                        fc = _with_opacity(fc, float(op_))
                    draw.rectangle(box, fill=fc)
                if outline:
                    gaps = dash_gaps(a)
                    if gaps:
                        draw_dashed(draw, [(x, y), (x + w, y), (x + w, y + h), (x, y + h), (x, y)], col(outline), wid, gaps)
                    else:
                        draw.rectangle(box, outline=col(outline), width=wid)
            elif tag == "ellipse":
                cx, cy = float(a["cx"]) * scale, float(a["cy"]) * scale
                rx, ry = float(a["rx"]) * scale, float(a["ry"]) * scale
                fill = a.get("fill", "none")
                outline = a.get("stroke")
                wid = max(1, int(float(a.get("stroke-width", 1)) * scale)) if outline else 0
                draw.ellipse([cx - rx, cy - ry, cx + rx, cy + ry],
                             fill=col(fill) if fill and fill != "none" else None,
                             outline=col(outline) if outline else None, width=wid)
            elif tag == "circle":
                cx, cy = float(a["cx"]) * scale, float(a["cy"]) * scale
                r = float(a["r"]) * scale
                fill = a.get("fill", "none")
                outline = a.get("stroke")
                wid = max(1, int(float(a.get("stroke-width", 1)) * scale)) if outline else 0
                draw.ellipse([cx - r, cy - r, cx + r, cy + r],
                             fill=col(fill) if fill and fill != "none" else None,
                             outline=col(outline) if outline else None, width=wid)
            elif tag == "line":
                x1, y1 = float(a["x1"]) * scale, float(a["y1"]) * scale
                x2, y2 = float(a["x2"]) * scale, float(a["y2"]) * scale
                wid = max(1, int(float(a.get("stroke-width", 1)) * scale))
                gaps = dash_gaps(a)
                if gaps:
                    draw_dashed(draw, [(x1, y1), (x2, y2)], col(a.get("stroke")), wid, gaps)
                else:
                    draw.line([(x1, y1), (x2, y2)], fill=col(a.get("stroke")), width=wid)
            elif tag == "path":
                raw_pts = _sample_svg_path_points(a.get("d", ""))
                pairs = [(p[0] * scale, p[1] * scale) for p in raw_pts]
                closed = (a.get("d", "").strip().endswith(("Z", "z")))
                if len(pairs) >= 2:
                    fill = a.get("fill", "none")
                    stroke = a.get("stroke")
                    wid = max(1, int(float(a.get("stroke-width", 1)) * scale)) if stroke else 1
                    if closed and fill != "none":
                        draw.polygon(pairs, fill=col(fill), outline=col(stroke) if stroke else None)
                    elif stroke:
                        gaps = dash_gaps(a)
                        if gaps:
                            draw_dashed(draw, pairs, col(stroke), wid, gaps)
                        else:
                            draw.line(pairs, fill=col(stroke), width=wid, joint="curve")
            elif tag == "text":
                size = float(re.sub(r"[^0-9.]", "", a.get("font-size", "10")) or 10) * scale
                anchor = a.get("text-anchor", "start")
                font = F(size)
                # one chunk per line: tspans with their own x / y / dy start a new line
                cx, cy = float(a.get("x", 0)), float(a.get("y", 0))
                chunks = [[cx, cy, el.text or ""]]
                for c in el:
                    if c.tag.rsplit("}", 1)[-1] == "tspan":
                        if c.get("x") is not None or c.get("y") is not None or c.get("dy") not in (None, "", "0"):
                            nx = float(c.get("x")) if c.get("x") is not None else chunks[-1][0]
                            ny = (float(c.get("y")) if c.get("y") is not None else chunks[-1][1]) + float(c.get("dy") or 0)
                            chunks.append([nx, ny, ""])
                        chunks[-1][2] += "".join(c.itertext())
                    chunks[-1][2] += c.tail or ""
                for tx, ty, txt in chunks:
                    txt = re.sub(r"\s+", " ", txt).strip()
                    if not txt:
                        continue
                    x, y = tx * scale, ty * scale
                    try:
                        w = draw.textlength(txt, font=font)
                    except Exception:
                        w = len(txt) * size * 0.55
                    if anchor == "middle":
                        x -= w / 2.0
                    elif anchor == "end":
                        x -= w
                    try:
                        draw.text((x, y), txt, fill=col(a.get("fill"), "#111111"), font=font, anchor="ls")
                    except Exception:
                        draw.text((x, y - size * 0.8), txt, fill=col(a.get("fill"), "#111111"), font=font)
        except Exception:
            continue
    img.save(str(png_out), "PNG", dpi=(dpi, dpi))
    _set_png_dpi(png_out, dpi)


def _with_opacity(hex_color: str, opacity: float) -> str:
    try:
        r = int(hex_color[1:3], 16)
        g = int(hex_color[3:5], 16)
        b = int(hex_color[5:7], 16)
        r = int(round(r * opacity + 255 * (1 - opacity)))
        g = int(round(g * opacity + 255 * (1 - opacity)))
        b = int(round(b * opacity + 255 * (1 - opacity)))
        return f"#{r:02x}{g:02x}{b:02x}"
    except Exception:
        return hex_color


def _set_png_dpi(path: Path, dpi: int) -> None:
    try:
        data = path.read_bytes()
        if data[:8] != b"\x89PNG\r\n\x1a\n" or b"pHYs" in data:
            return
        ppm = int(round(dpi / 0.0254))
        import struct
        import zlib

        chunk = (b"pHYs" + struct.pack(">IIB", ppm, ppm, 1))
        chunk = struct.pack(">I", len(chunk) - 4) + chunk + struct.pack(">I", zlib.crc32(chunk) & 0xFFFFFFFF)
        if data[12:16] != b"IHDR":
            return
        ihdr_end = 8 + 12 + struct.unpack(">I", data[8:12])[0]   # pHYs must follow IHDR
        path.write_bytes(data[:ihdr_end] + chunk + data[ihdr_end:])
    except Exception:
        pass


def svg_width_mm(path: Path) -> float:
    try:
        import xml.etree.ElementTree as ET

        root = ET.parse(str(path)).getroot()
        return float(root.get("data-width-mm") or 180)
    except Exception:
        return 180.0


def svg_height_mm(path: Path) -> float:
    try:
        import xml.etree.ElementTree as ET

        root = ET.parse(str(path)).getroot()
        return float(root.get("data-height-mm") or 130)
    except Exception:
        return 130.0


def png_size(path: Path) -> Tuple[Optional[int], Optional[int]]:
    """Read (width_px, height_px) from PNG IHDR chunk (pure stdlib)."""
    try:
        data = path.read_bytes()
        if len(data) >= 24 and data[:8] == b"\x89PNG\r\n\x1a\n" and data[12:16] == b"IHDR":
            w = int.from_bytes(data[16:20], "big")
            h = int.from_bytes(data[20:24], "big")
            return w, h
    except Exception:
        pass
    return None, None


def png_dpi_or(path: Path, expected: int) -> Optional[int]:
    try:
        data = path.read_bytes()
        if data[:8] != b"\x89PNG\r\n\x1a\n":
            return None
        pos = 8
        while pos + 8 <= len(data):
            ln = int.from_bytes(data[pos:pos + 4], "big")
            typ = data[pos + 4:pos + 8].decode("latin1")
            if typ == "pHYs":
                px = int.from_bytes(data[pos + 8:pos + 12], "big")
                unit = data[pos + 12]
                if px <= 0:
                    return None
                if unit == 1 or (unit == 0 and px > 1000):
                    return round(px / 39.37)
                return None
            pos += 12 + ln
        return None
    except Exception:
        try:
            from PIL import Image

            return Image.open(path).info.get("dpi", (None,))[0]
        except Exception:
            return None


def _pdf_fonts_stdlib(path: Path) -> Dict[str, Any]:
    """Font list straight from the PDF objects when pdffonts is not installed."""
    try:
        import pdf_text

        doc = pdf_text._Doc(Path(path).read_bytes())
        fonts = []
        for val, _ in doc.objs.values():
            if not (isinstance(val, dict) and val.get("Type") == "Font") or val.get("Subtype") == "Type0":
                continue
            fd = doc.get(val.get("FontDescriptor"))
            emb = isinstance(fd, dict) and any(k in fd for k in ("FontFile", "FontFile2", "FontFile3"))
            if val.get("Subtype") == "Type3":
                emb = True
            fonts.append({"name": str(val.get("BaseFont") or val.get("Name") or "?"), "type": str(val.get("Subtype")), "emb": emb})
        return {"checked": bool(fonts), "fonts": fonts, "tool": "stdlib"}
    except Exception as e:
        return {"checked": False, "error": str(e)[:120]}


def pdf_fonts(path: Path) -> Dict[str, Any]:
    b = C.which("pdffonts")
    if not b:
        info = _pdf_fonts_stdlib(path)
        if not info.get("checked"):
            return info
        fonts = info["fonts"]
        cjk_re = re.compile(r"noto.*cjk|noto.*sc|pingfang|hiragino|sourcehan|wqy|wenquanyi|heiti|songti|stsong|fangsong|yahei|"
                            r"simsun|simhei|simkai|kaiti|uming|ukai|droidsansfallback|cjk|arialunicode|unicodems|microhei|zenhei|msyh", re.I)
        return {"checked": True, "fonts": fonts, "all_embedded": all(f["emb"] for f in fonts),
                "has_cjk_font": any(cjk_re.search(f["name"]) for f in fonts), "tool": "stdlib"}
    code, out, _ = _run_tool([b, str(path)], timeout=30)
    if code != 0:
        return {"checked": False, "error": (out or "")[:120]}
    fonts = []
    for line in out.splitlines()[2:]:
        if not line.strip():
            continue
        # pdffonts columns: name (may have spaces?), type, encoding, emb, sub, uni, object ID
        m = re.match(r"^(.*?)\s+(Type \d[A-Za-z0-9]*|CID TrueType|CID Type \d[A-Za-z0-9]*|TrueType)\s+(\S+)\s+(yes|no)\s+(yes|no)", line.strip())
        if m:
            fonts.append({"name": m.group(1).strip(), "type": m.group(2).strip(),
                          "encoding": m.group(3).strip(), "emb": m.group(4) == "yes"})
        else:
            parts = line.split()
            if len(parts) >= 4:
                fonts.append({"name": parts[0], "type": parts[1], "emb": parts[3] == "yes"})
    cjk_font_re = re.compile(r"noto.*cjk|noto.*sc|pingfang|hiragino|sourcehan|wqy|wenquanyi|heiti|songti|stsong|fangsong|yahei|simsun|simhei|simkai|kaiti|ar\s*pl|uming|ukai|droidsansfallback|kaku|cjk|han|gb|arialunicode|arial unicode|unicodems|microhei|zenhei|msyh|fallback", re.I)
    has_cjk_font = any(
        cjk_font_re.search(f.get("name", "")) and not f.get("name", "").split("+")[-1].startswith(".")
        for f in fonts
    )
    return {"checked": True, "fonts": fonts,
            "all_embedded": all(f["emb"] for f in fonts) if fonts else None,
            "has_cjk_font": has_cjk_font}


def pdf_extract_text(path: Path) -> str:
    b = C.which("pdftotext")
    if b:
        code, out, _ = _run_tool([b, str(path), "-"], timeout=30)
        if code == 0 and out:
            return out
    try:
        import fitz

        doc = fitz.open(str(path))
        txt = "\n".join(doc[i].get_text("text") for i in range(len(doc)))
        doc.close()
        if txt.strip():
            return txt
    except Exception:
        pass
    try:
        import pdf_text

        return "\n".join(pdf_text.extract_pages(Path(path)))
    except Exception:
        return ""


def _conn_like(el: Any, t: str) -> bool:
    """True when prepare's profile lists this element as a connector (`conn` line): stroked
    line/polyline/path that is not a filled arrowhead shape."""
    if t not in ("line", "polyline", "path"):
        return False
    stroke = _get_visual_prop(el, "stroke")
    fill = (_get_visual_prop(el, "fill") or ("black" if t != "line" else "none")).lower()
    if not stroke or stroke.lower() == "none":
        return False
    if t == "polyline" and fill not in ("none", "transparent") and len(re.findall(r"[-\d.]+", el.get("points", ""))) <= 12:
        return False
    if t == "path" and fill not in ("none", "transparent") and not _has_marker(el):
        if (el.get("d") or "").strip().lower().endswith("z"):
            return False
    if el.get("class") == "arrowhead" or el.get("data-head") or _is_open_v(el, t):
        return False
    return True


def _is_open_v(el: Any, t: str) -> bool:
    """A stroke-only V arrowhead: three points, a sharp tip, under 22 px across (a connector is longer)."""
    if t not in ("polyline", "path") or _has_marker(el):
        return False
    pts = _shape_points(el)
    if len(pts) != 3 or (t == "path" and (el.get("d") or "").strip().lower().endswith("z")):
        return False
    xs, ys = [q[0] for q in pts], [q[1] for q in pts]
    if max(max(xs) - min(xs), max(ys) - min(ys)) > 22.0:
        return False
    (ax, ay), (tx, ty), (bx, by) = pts
    v1, v2 = (ax - tx, ay - ty), (bx - tx, by - ty)
    l1, l2 = math.hypot(*v1), math.hypot(*v2)
    if l1 < 1.0 or l2 < 1.0 or max(l1, l2) / min(l1, l2) > 1.6:
        return False      # an arrowhead's two legs are about equal; an elbow's are not
    cosang = (v1[0] * v2[0] + v1[1] * v2[1]) / (l1 * l2)
    return cosang > math.cos(math.radians(80))   # a sharp tip; a right-angle elbow is not a head


def _defs_members(root: Any) -> set:
    """ids (python id()) of elements inside defs / marker / clipPath / symbol: never edit targets by index."""
    out: set = set()
    for el in root.iter():
        if el.tag.rsplit("}", 1)[-1] in ("defs", "marker", "clipPath", "symbol"):
            for sub in el.iter():
                out.add(id(sub))
    return out


_HIDDEN_CONTAINERS = {"defs", "symbol", "marker", "clipPath", "mask", "pattern", "title", "desc", "metadata"}


def _el_hidden(el: Any) -> bool:
    st = (el.get("style") or "").replace(" ", "").lower()
    return (el.get("display") == "none" or el.get("visibility") in ("hidden", "collapse")
            or "display:none" in st or "visibility:hidden" in st)


def _visible_iter(root: Any) -> Any:
    """Elements that are drawn: skips defs/markers/... and anything under display:none / visibility:hidden."""
    stack = [root]
    while stack:
        el = stack.pop()
        tag = el.tag.rsplit("}", 1)[-1] if isinstance(el.tag, str) else ""
        if tag in _HIDDEN_CONTAINERS or _el_hidden(el):
            continue
        yield el
        if tag != "text":
            stack.extend(reversed(list(el)))


def svg_texts(path: Path, visible_only: bool = False) -> List[str]:
    """Every <text> element's string (tspans joined); with visible_only, text inside defs/markers/... or under
    display:none / visibility:hidden is left out."""
    import xml.etree.ElementTree as ET
    try:
        root = ET.parse(str(path)).getroot()
    except Exception:
        return []
    if not visible_only:
        return [_full_el_text(el) for el in root.iter() if el.tag.rsplit("}", 1)[-1] == "text"]
    return [_full_el_text(el) for el in _visible_iter(root) if el.tag.rsplit("}", 1)[-1] == "text"]


def pdf_has_text(path: Path) -> bool:
    return len(pdf_extract_text(path).strip()) > 8


# --------------------------------------------------------------------------- in-place edits
_TOPO_ATTRS = {
    "x", "y", "x1", "y1", "x2", "y2", "cx", "cy", "r", "rx", "ry", "d", "points",
    "width", "height", "transform", "display", "visibility", "opacity",
    "marker-start", "marker-mid", "marker-end", "clip-path",
}
_STRUCTURAL_TAGS = {"line", "path", "polyline", "polygon", "rect", "ellipse", "circle", "marker"}


def _parse_inline_style(style_str: str) -> Dict[str, str]:
    out: Dict[str, str] = {}
    for part in (style_str or "").split(";"):
        if ":" in part:
            k, v = part.split(":", 1)
            k, v = k.strip().lower(), v.strip()
            if k:
                out[k] = v
    return out


def _serialize_inline_style(st: Dict[str, str]) -> str:
    return "; ".join(f"{k}: {v}" for k, v in st.items() if v is not None and v != "")


_CSS_ACTIVE: List[Any] = []   # <style> rules of the SVG being profiled / edited (set on every parse)


def _use_css(root: Any) -> None:
    import pdf_writer
    _CSS_ACTIVE[:] = pdf_writer._css_rules(root)


def _css_prop(el: Any, prop: str) -> Optional[str]:
    if not _CSS_ACTIVE:
        return None
    import pdf_writer
    return pdf_writer._css_for(_CSS_ACTIVE, el).get(prop.lower())


def _get_visual_prop(el: Any, prop: str) -> Optional[str]:
    """Effective value: inline style, then the SVG's stylesheet, then the presentation attribute."""
    st = _parse_inline_style(el.get("style") or "")
    if prop.lower() in st:
        return st[prop.lower()]
    css = _css_prop(el, prop)
    return css if css is not None else el.get(prop)


def _set_visual_prop(el: Any, prop: str, val: str) -> None:
    st = _parse_inline_style(el.get("style") or "")
    if _css_prop(el, prop) is not None and prop.lower() not in st:
        st[prop.lower()] = val          # a stylesheet rule beats the attribute: only inline style overrides it
        el.set("style", _serialize_inline_style(st))
        if prop in el.attrib:
            el.set(prop, val)
        return
    if st and (prop.lower() in st or "style" in el.attrib):
        st[prop.lower()] = val
        el.set("style", _serialize_inline_style(st))
    # Also update XML attribute if present or if no inline style
    if prop in el.attrib or not st:
        el.set(prop, val)


def _element_content_sig(el: Any, parent_chain: str) -> str:
    """Content/structural hash for an element (independent of sibling index so valid
    deletions of deprecated labels never trigger false shifts on remaining siblings)."""
    tag = el.tag.rsplit("}", 1)[-1]
    parts = [parent_chain, tag, el.get("id") or ""]
    if tag == "text":
        parts.append(_full_el_text(el).strip())
    elif tag != "tspan":
        parts.append((el.text or "").strip())
    for k in sorted(_TOPO_ATTRS):
        if k in el.attrib:
            parts.append(f"{k}={el.attrib[k]}")
    st = _parse_inline_style(el.get("style") or "")
    for k in sorted(_TOPO_ATTRS):
        if k in st:
            parts.append(f"style:{k}={st[k]}")
    return hashlib.sha256("\u0000".join(parts).encode("utf-8")).hexdigest()[:16]


def element_signatures(path: Path) -> Dict[str, str]:
    """Deterministic topology signature map: path -> hash (includes x1/y1/x2/y2,
    marker-end, transform, inline style topology props, and full tspan text)."""
    import xml.etree.ElementTree as ET

    root = ET.parse(str(path)).getroot()
    sig: Dict[str, str] = {}

    def walk(el: Any, chain: str, idx: int) -> None:
        tag = el.tag.rsplit("}", 1)[-1]
        p = f"{chain}/{tag}[{idx}]"
        sig[p] = _element_content_sig(el, chain)
        for i, c in enumerate(el):
            walk(c, p, i)

    for i, c in enumerate(root):
        walk(c, f"/{root.tag.rsplit('}', 1)[-1]}", i)
    return sig


def _collect_structural_multiset(root: Any, exclude_ids: set) -> Counter:
    """Multiset of (parent_tag_chain, tag, content_sig) for all non-excluded elements."""
    cnt: Counter = Counter()

    def walk(el: Any, tag_chain: str) -> None:
        tag = el.tag.rsplit("}", 1)[-1]
        if id(el) not in exclude_ids:
            cnt[(tag_chain, tag, _element_content_sig(el, tag_chain))] += 1
        # If an element is a touched <text>, its child <tspan>s are also part of that relabel
        sub_chain = f"{tag_chain}/{tag}"
        for c in el:
            if tag == "text" and id(el) in exclude_ids and c.tag.rsplit("}", 1)[-1] == "tspan":
                continue
            walk(c, sub_chain)

    rtag = f"/{root.tag.rsplit('}', 1)[-1]}"
    for c in root:
        walk(c, rtag)
    return cnt


def apply_inplace(svg_path: Path, ops: List[Dict[str, Any]], out_path: Path, instructions: str = "") -> Dict[str, Any]:
    """Apply relabel / recolor / font / style / delete / set_attr ops to a supplied SVG
    (including third-party SVGs without IDs, with <tspan> split text, and with inline CSS style).
    Proves that nothing outside the requested non-structural edits changed via a structural
    topology signature, and explicitly intercepts <g transform>, marker-end, and edge tampering.
    """
    import xml.etree.ElementTree as ET

    ET.register_namespace("", "http://www.w3.org/2000/svg")
    tree = ET.parse(str(svg_path))
    root = tree.getroot()
    _use_css(root)
    before_sig = element_signatures(svg_path)

    # Snapshot every element's pre-edit structural signature by Python object id
    parent_map = {c: p for p in root.iter() for c in p}
    records: List[Dict[str, Any]] = []
    touched_ids: set = set()
    topo_violations: List[str] = []

    def _norm_color(c: Optional[str]) -> str:
        return (c or "").strip().lower()

    def match(el: Any, sel: Dict[str, Any]) -> bool:
        tag = el.tag.rsplit("}", 1)[-1]
        if sel.get("tag") and sel["tag"] != tag:
            return False
        if sel.get("id") and el.get("id") != sel["id"]:
            return False
        if sel.get("text") is not None:
            # Without explicit tag, text selectors match leaf text elements only (never <svg> or <g> containers!)
            if not sel.get("tag") and tag not in ("text", "title", "desc"):
                return False
            if tag == "tspan" and sel.get("tag") != "tspan":
                return False
            want = str(sel["text"])
            full = _full_el_text(el)
            actual = full.strip()
            mode = str(sel.get("text_match") or "exact")
            if mode == "contains":
                if want not in full:
                    return False
            elif re.sub(r"\s+", " ", actual) != re.sub(r"\s+", " ", want.strip()) and \
                    re.sub(r"\s+", "", actual) != re.sub(r"\s+", "", want):
                return False
        if sel.get("stroke") is not None:
            if _norm_color(_get_visual_prop(el, "stroke")) != _norm_color(str(sel["stroke"])):
                return False
        if sel.get("fill") is not None:
            if _norm_color(_get_visual_prop(el, "fill")) != _norm_color(str(sel["fill"])):
                return False
        if sel.get("font_size") is not None:
            fs = (_get_visual_prop(el, "font-size") or "").replace("px", "").strip()
            if fs != str(sel["font_size"]).replace("px", "").strip():
                return False
        for k, v in (sel.get("attrs") or {}).items():
            actual_v = _get_visual_prop(el, k) if k in ("fill", "stroke", "font-size", "font-family", "stroke-width") else el.get(k)
            if actual_v != str(v):
                return False
        return True

    allowed_sel_keys = {"tag", "id", "text", "text_match", "stroke", "fill", "font_size", "attrs", "index"}

    # Snapshot pre-edit multiset keys per element so we can exclude legitimately touched elements cleanly
    before_elems_info: Dict[int, Tuple[str, str, str]] = {}

    def _snap(el: Any, tag_chain: str) -> None:
        tag = el.tag.rsplit("}", 1)[-1]
        before_elems_info[id(el)] = (tag_chain, tag, _element_content_sig(el, tag_chain))
        for c in el:
            _snap(c, f"{tag_chain}/{tag}")

    rtag = f"/{root.tag.rsplit('}', 1)[-1]}"
    for c in root:
        _snap(c, rtag)

    def _resolve(sel: Dict[str, Any]) -> List[Any]:
        """Targets of one selector, numbered exactly like prepare's listing (defs and arrowheads skipped)."""
        dids = _defs_members(root)
        csel = str(sel.get("tag") or "") in ("line", "polyline", "path") and "id" not in sel
        hits, seen = [], 0
        for el in list(root.iter()):
            if not match(el, sel):
                continue
            if "id" not in sel and id(el) in dids:
                continue
            if csel and not _conn_like(el, el.tag.rsplit("}", 1)[-1]):
                continue
            if "index" in sel:
                seen += 1
                try:
                    want_idx = int(sel["index"])
                except Exception:
                    want_idx = 0
                if seen - 1 != want_idx:
                    continue
            hits.append(el)
        return hits

    def _sel_of(op: Dict[str, Any]) -> Dict[str, Any]:
        return op.get("selector") if isinstance(op.get("selector"), dict) else {"tag": op.get("selector") or op.get("tag")}
    # every selector refers to the supplied file as prepare listed it: resolve all of them before any op changes
    # colours or text (recolouring connector 0 must not renumber connector 1 for the next op)
    def _near_of(op: Dict[str, Any]) -> Optional[Dict[str, Any]]:
        if isinstance(op.get("near"), dict):
            return op["near"]
        sel_ = _sel_of(op)
        return sel_ if any(v not in (None, "") for v in sel_.values()) else None

    pre_targets = [_resolve(_sel_of(op)) if str(op.get("op") or "") not in ("add_label", "add_callout")
                   else (_resolve(_near_of(op)) if _near_of(op) else None) for op in ops]
    # each targeted connector owns the arrowhead found at its end in the supplied file, so recolor and reverse_arrow
    # act on the same head in either order (and a head is never shared by two connectors)
    head_map: Dict[int, List[Any]] = {}
    claimed: set = set()
    for tl in pre_targets:
        for el_ in tl or []:
            tg = el_.tag.rsplit("}", 1)[-1]
            if tg in ("line", "polyline", "path") and id(el_) not in head_map and _conn_like(el_, tg):
                hs = [] if _has_marker(el_) else [h for h in _head_candidates(root, el_, tg) if id(h) not in claimed][:1]
                head_map[id(el_)] = hs
                claimed.update(id(h) for h in hs)

    for op_i, op in enumerate(ops):
        name = str(op.get("op") or "")
        name = {"flip_flow": "reverse_arrow", "add_callout": "add_label", "restyle": "style", "set_font": "font"}.get(name, name)
        sel = _sel_of(op)
        unknown = set(sel.keys()) - allowed_sel_keys
        if unknown:
            records.append({"op": name, "selector": sel, "before": None, "after": None,
                            "detail": f"unknown selector keys {sorted(unknown)} ignored; allowed: {sorted(allowed_sel_keys)}"})
        n_hit = 0
        if name == "add_label":
            rec = _op_add_label(root, op, sel, match, touched_ids, pre_hits=pre_targets[op_i])
            records.append(rec)
            continue
        # Snapshot list so deletes don't break iteration
        defs_ids = _defs_members(root)
        conn_sel = str(sel.get("tag") or "") in ("line", "polyline", "path") and "id" not in sel
        if conn_sel and "index" in sel and "stroke" not in sel:
            strokes = {(_get_visual_prop(e_, "stroke") or "").lower() for e_ in root.iter()
                       if e_.tag.rsplit("}", 1)[-1] == sel.get("tag") and id(e_) not in defs_ids
                       and _conn_like(e_, e_.tag.rsplit("}", 1)[-1])}
            if len(strokes) > 1:
                records.append({"op": name, "selector": sel, "before": None, "after": None, "failed": True,
                                "detail": "prepare numbers connectors per tag + stroke: give the stroke from the conn line "
                                          f"together with its index ({len(strokes)} stroke colours on <{sel.get('tag')}>)"})
                continue
        for el in pre_targets[op_i] or []:
            n_hit += 1
            tag = el.tag.rsplit("}", 1)[-1]
            before = {k: v for k, v in el.attrib.items()
                      if k in ("fill", "stroke", "stroke-width", "style", "font-family", "font-size",
                               "d", "x", "y", "width", "height", "transform", "marker-end", "marker-start")}
            if tag == "text":
                before["text"] = _full_el_text(el).strip()

            if name == "relabel":
                new_txt = str(op.get("text") or "")
                tspans = [c for c in list(el) if c.tag.rsplit("}", 1)[-1] == "tspan"]
                if tspans:
                    # Keep first tspan (preserves x/y/dx/dy/styling) and remove split remainder tspans;
                    # a multi-line label collapsed into one line is re-centred on its old block
                    el.text = None
                    tspans[0].text = new_txt
                    tspans[0].tail = None
                    try:
                        shift = sum(float(re.sub(r"[^0-9.\-]", "", t.get("dy") or "0") or 0) for t in tspans[1:]) / 2.0
                    except ValueError:
                        shift = 0.0
                    if shift and "\n" not in new_txt:
                        d0 = float(re.sub(r"[^0-9.\-]", "", tspans[0].get("dy") or "0") or 0)
                        tspans[0].set("dy", str(f2(d0 + shift)))
                    for extra_ts in tspans[1:]:
                        for sub in extra_ts.iter():
                            touched_ids.add(id(sub))
                        el.remove(extra_ts)
                else:
                    el.text = new_txt
            elif name == "recolor":
                old_stroke = _get_visual_prop(el, "stroke") or ""
                if op.get("fill"):
                    _set_visual_prop(el, "fill", str(op["fill"]))
                if op.get("stroke"):
                    _set_visual_prop(el, "stroke", str(op["stroke"]))
                    if tag in ("line", "polyline", "path") and op.get("with_arrowhead", True) and old_stroke:
                        oc = old_stroke.lower()
                        heads = ([h for h in head_map[id(el)] if oc in ((_get_visual_prop(h, "fill") or "").lower(),
                                                                       (_get_visual_prop(h, "stroke") or "").lower())]
                                 if id(el) in head_map else _arrowheads_at_end(root, el, tag, old_stroke))
                        for h in heads:
                            if (_get_visual_prop(h, "fill") or "").lower() == oc:
                                _set_visual_prop(h, "fill", str(op["stroke"]))
                            if (_get_visual_prop(h, "stroke") or "").lower() == oc:
                                _set_visual_prop(h, "stroke", str(op["stroke"]))
                            touched_ids.add(id(h))
                        if heads:
                            before["arrowheads_recoloured"] = len(heads)
            elif name == "font":
                if op.get("family"):
                    _set_visual_prop(el, "font-family", str(op["family"]))
                if op.get("size"):
                    _set_visual_prop(el, "font-size", str(op["size"]))
                if op.get("italic") is not None:
                    _set_visual_prop(el, "font-style", "italic" if op["italic"] else "normal")
            elif name == "style":
                for k, v in (op.get("props") or {}).items():
                    kl = k.lower()
                    if kl in _TOPO_ATTRS:
                        topo_violations.append(f"op style attempted to mutate topology attr '{k}' on <{tag}>")
                    _set_visual_prop(el, k, str(v))
            elif name == "set_attr":
                for k, v in (op.get("attrs") or {}).items():
                    kl = k.lower()
                    if kl in _TOPO_ATTRS:
                        topo_violations.append(f"op set_attr attempted to mutate topology attr '{k}' on <{tag}>")
                    elif kl == "style":
                        old_st = _parse_inline_style(el.get("style") or "")
                        new_st = _parse_inline_style(str(v))
                        for tk in _TOPO_ATTRS:
                            if old_st.get(tk) != new_st.get(tk):
                                topo_violations.append(f"op set_attr mutated topology style '{tk}' on <{tag}>")
                    if v is None or v == "":
                        el.attrib.pop(k, None)
                    else:
                        el.set(k, str(v))
            elif name == "reverse_arrow":
                rev = _reverse_geometry(el, tag, root, parent_map, touched_ids, heads=head_map.get(id(el)))
                if rev:
                    before["reversed"] = rev
                    if "no marker or separate arrowhead" in rev:
                        records.append({"op": name, "selector": sel, "warning": True, "before": None, "after": None,
                                        "detail": "geometry reversed but no arrowhead was found: the change is not visible"})
                else:
                    records.append({"op": name, "selector": sel, "before": None, "after": None, "tag": tag,
                                    "failed": True,
                                    "detail": f"reverse_arrow could not reverse this <{tag}> (supported: <line>, <polyline>, "
                                              f"and <path> made of straight segments); nothing was changed - use rebuild mode"})
                    continue
            elif name == "delete":
                if tag in _STRUCTURAL_TAGS or (tag == "g" and any(c.tag.rsplit("}", 1)[-1] in _STRUCTURAL_TAGS for c in el.iter())):
                    topo_violations.append(f"op delete targeted structural <{tag}> element (use rebuild mode)")
                parent = parent_map.get(el)
                if parent is not None and el in list(parent):
                    parent.remove(el)
                    for sub in el.iter():
                        touched_ids.add(id(sub))
            else:
                continue

            if name == "delete":
                after = None
            else:
                after = {k: el.attrib.get(k) for k in before if k != "text"}
                if tag == "text":
                    after["text"] = _full_el_text(el).strip()
            records.append({"op": name, "selector": sel, "before": before, "after": after,
                            "tag": tag, "id": el.get("id"),
                            "allowed_change": name in ("relabel", "recolor", "font", "style", "set_attr", "delete", "reverse_arrow")})
            touched_ids.add(id(el))
            if tag == "text":
                for sub in el.iter():
                    touched_ids.add(id(sub))
        if n_hit == 0:
            records.append({"op": name, "selector": sel, "before": None, "after": None,
                            "failed": True, "detail": "selector matched nothing - no element was changed"})

    out_path.write_text(ET.tostring(root, encoding="unicode"), encoding="utf-8")
    after_sig = element_signatures(out_path)

    # Compare structural multiset of ALL untouched elements before vs after
    before_untouched: Counter = Counter()
    for eid_obj, sig_tuple in before_elems_info.items():
        if eid_obj not in touched_ids:
            before_untouched[sig_tuple] += 1
    after_untouched = _collect_structural_multiset(root, touched_ids)

    diff_removed = list((before_untouched - after_untouched).elements())
    diff_added = list((after_untouched - before_untouched).elements())
    untouched_changed: List[str] = list(topo_violations)
    for chain, tag, h in diff_removed[:10]:
        untouched_changed.append(f"removed/changed {chain}/{tag}#{h[:8]}")
    for chain, tag, h in diff_added[:10]:
        untouched_changed.append(f"unexpected {chain}/{tag}#{h[:8]}")

    geometry_preserved = (len(untouched_changed) == 0)
    return {
        "mode": "inplace", "instructions": instructions, "ops_applied": len(records),
        "change_records": records, "geometry_preserved": geometry_preserved,
        "untouched_paths_changed": untouched_changed[:10],
        "signature": {
            "before_elements": len(before_sig), "after_elements": len(after_sig),
            "sha256_before": hashlib.sha256(svg_path.read_bytes()).hexdigest()[:16],
            "sha256_after": hashlib.sha256(out_path.read_bytes()).hexdigest()[:16],
        },
    }


def build_edit_diff(before_nodes: Dict[str, Any], after_nodes: Dict[str, Any], before_edges: Dict[str, Any],
                    after_edges: Dict[str, Any]) -> Dict[str, Any]:
    """Node/edge-level before/after diff for rebuild mode."""
    bn = set(before_nodes)
    an = set(after_nodes)
    be = set(before_edges)
    ae = set(after_edges)
    return {"nodes": {"added": sorted(an - bn), "removed": sorted(bn - an),
                      "changed": sorted(n for n in (bn & an) if before_nodes[n] != after_nodes[n])},
            "edges": {"added": sorted(ae - be), "removed": sorted(be - ae),
                      "changed": sorted(e for e in (be & ae) if before_edges[e] != after_edges[e])}}


# --------------------------------------------------------------------------- in-place helpers
def _abs_path_points(d: str) -> Optional[List[Tuple[str, List[float]]]]:
    """Parse a path into absolute commands [(cmd, coords)] for M/L/H/V/C/Q/Z (abs or rel).
    Returns None when the path uses arcs or smooth shorthands we do not reverse."""
    toks = re.findall(r"[A-Za-z]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?", d or "")
    out: List[Tuple[str, List[float]]] = []
    i, cmd = 0, ""
    cx = cy = sx = sy = 0.0
    nargs = {"M": 2, "L": 2, "H": 1, "V": 1, "C": 6, "Q": 4, "Z": 0}
    while i < len(toks):
        t = toks[i]
        if t.isalpha():
            cmd = t
            i += 1
            if cmd in "Zz":
                out.append(("Z", []))
                cx, cy = sx, sy
            continue
        up = cmd.upper()
        if up not in nargs or up == "Z":
            return None
        n = nargs[up]
        if i + n > len(toks):
            break
        vals = [float(v) for v in toks[i:i + n]]
        i += n
        rel = cmd.islower()
        if up == "H":
            x = vals[0] + (cx if rel else 0.0)
            out.append(("L", [x, cy]))
            cx = x
        elif up == "V":
            y = vals[0] + (cy if rel else 0.0)
            out.append(("L", [cx, y]))
            cy = y
        else:
            pts = []
            for k in range(0, n, 2):
                pts += [vals[k] + (cx if rel else 0.0), vals[k + 1] + (cy if rel else 0.0)]
            out.append((up, pts))
            cx, cy = pts[-2], pts[-1]
            if up == "M":
                sx, sy = cx, cy
                cmd = "l" if rel else "L"
    return out


def _reverse_path_d(d: str) -> Optional[str]:
    cmds = _abs_path_points(d)
    if not cmds or cmds[0][0] != "M" or any(c == "Z" for c, _ in cmds) or sum(1 for c, _ in cmds if c == "M") > 1:
        return None
    nodes = [(cmds[0][1][0], cmds[0][1][1])]
    segs = []
    for c, v in cmds[1:]:
        segs.append((c, v))
        nodes.append((v[-2], v[-1]))
    parts = [f"M {f2(nodes[-1][0])} {f2(nodes[-1][1])}"]
    for k in range(len(segs) - 1, -1, -1):
        c, v = segs[k]
        start = nodes[k]
        if c == "L":
            parts.append(f"L {f2(start[0])} {f2(start[1])}")
        elif c == "C":
            parts.append(f"C {f2(v[2])} {f2(v[3])} {f2(v[0])} {f2(v[1])} {f2(start[0])} {f2(start[1])}")
        elif c == "Q":
            parts.append(f"Q {f2(v[0])} {f2(v[1])} {f2(start[0])} {f2(start[1])}")
    return " ".join(parts)


def _has_marker(el: Any) -> bool:
    for k in ("marker-end", "marker-start", "marker"):
        v = _get_visual_prop(el, k)
        if v and v.strip().lower() not in ("none", "") and "url(" in v.replace(" ", ""):
            return True
    return False


def _endpoints(el: Any, tag: str) -> Optional[Tuple[Tuple[float, float], Tuple[float, float]]]:
    try:
        if tag == "line":
            return (float(el.get("x1", 0)), float(el.get("y1", 0))), (float(el.get("x2", 0)), float(el.get("y2", 0)))
        if tag == "polyline":
            nums = [float(v) for v in re.findall(r"[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?", el.get("points", ""))]
            return (nums[0], nums[1]), (nums[-2], nums[-1])
        if tag == "path":
            cmds = _abs_path_points(el.get("d", ""))
            if cmds:
                return (cmds[0][1][0], cmds[0][1][1]), (cmds[-1][1][-2], cmds[-1][1][-1])
    except Exception:
        return None
    return None


def _orient_deg(v: Optional[str]) -> Optional[float]:
    """A marker's fixed orient in degrees; None for auto / auto-start-reverse. A missing orient is 0."""
    v = (v or "0").strip().lower()
    if v.startswith("auto"):
        return None
    m = re.match(r"^([-+]?(?:\d+\.?\d*|\.\d+)(?:e[-+]?\d+)?)\s*(deg|rad|grad|turn)?$", v)
    if not m:
        return 0.0
    x = float(m.group(1))
    return {"rad": math.degrees(x), "grad": x * 0.9, "turn": x * 360.0}.get(m.group(2) or "deg", x)


def _fix_marker_orient(el: Any, root: Any, parent_map: Dict[Any, Any], touched: set,
                       old_pts: List[Tuple[float, float]], new_pts: List[Tuple[float, float]]) -> str:
    """A marker with a fixed orient does not turn with the path: give the reversed connector its own copy of
    the marker, rotated by the change in direction at that end (the shared original is left untouched)."""
    if len(old_pts) < 2 or len(new_pts) < 2:
        return ""

    def ang(a: Tuple[float, float], b: Tuple[float, float]) -> float:
        return math.degrees(math.atan2(b[1] - a[1], b[0] - a[0]))

    turn = {"marker-end": ang(new_pts[-2], new_pts[-1]) - ang(old_pts[-2], old_pts[-1]),
            "marker-start": ang(new_pts[0], new_pts[1]) - ang(old_pts[0], old_pts[1])}
    ids = {e.get("id") for e in root.iter() if isinstance(e.tag, str) and e.get("id")}
    done = []
    for prop, delta in turn.items():
        val = _get_visual_prop(el, prop) or _get_visual_prop(el, "marker") or ""
        m = re.search(r"url\(\s*['\"]?#([^'\")\s]+)['\"]?\s*\)", val)
        if not m:
            continue
        mk = next((e for e in root.iter() if isinstance(e.tag, str) and e.tag.rsplit("}", 1)[-1] == "marker"
                   and e.get("id") == m.group(1)), None)
        if mk is None:
            continue
        fixed = _orient_deg(mk.get("orient"))
        if fixed is None or abs(((delta + 180.0) % 360.0) - 180.0) < 0.5:
            continue
        want = f"{(fixed + delta) % 360.0:g}"
        same = next((e for e in root.iter() if isinstance(e.tag, str) and id(e) in touched
                     and e.tag.rsplit("}", 1)[-1] == "marker" and (e.get("id") or "").startswith(m.group(1) + "_rev")
                     and e.get("orient") == want), None)
        if same is not None:      # another reversed connector already made this rotated copy
            _set_visual_prop(el, prop, f"url(#{same.get('id')})")
            done.append(f"{prop} uses #{same.get('id')}, orient {want}")
            continue
        import copy
        clone = copy.deepcopy(mk)
        n, nid = 1, f"{m.group(1)}_rev"
        while nid in ids:
            n += 1
            nid = f"{m.group(1)}_rev{n}"
        ids.add(nid)
        clone.set("id", nid)
        clone.set("orient", f"{(fixed + delta) % 360.0:g}")
        parent = parent_map.get(mk, root)
        parent.insert(list(parent).index(mk) + 1, clone)
        for sub in clone.iter():
            touched.add(id(sub))
        _set_visual_prop(el, prop, f"url(#{nid})")
        done.append(f"{prop} uses #{nid}, orient {clone.get('orient')}")
    return "; ".join(done)


def _reverse_geometry(el: Any, tag: str, root: Any, parent_map: Dict[Any, Any], touched: set,
                      heads: Optional[List[Any]] = None) -> Optional[str]:
    """Flip a connector's direction. Marker arrows flip with the geometry; a separate
    arrowhead shape within 14 px of an end is mirrored through the connector midpoint."""
    ends = _endpoints(el, tag)
    poly = _conn_points(el, tag)
    if heads is None and ends and not _has_marker(el):
        heads = [h for h in _head_candidates(root, el, tag, ends) if id(h) not in touched][:1]
    if tag == "line":
        x1, y1, x2, y2 = el.get("x1"), el.get("y1"), el.get("x2"), el.get("y2")
        el.set("x1", x2 or "0"); el.set("y1", y2 or "0"); el.set("x2", x1 or "0"); el.set("y2", y1 or "0")
        how = "swapped x1/y1 and x2/y2"
    elif tag == "polyline":
        nums = re.findall(r"[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?", el.get("points", ""))
        pairs = [f"{nums[k]},{nums[k + 1]}" for k in range(0, len(nums) - 1, 2)]
        el.set("points", " ".join(reversed(pairs)))
        how = "reversed polyline points"
    elif tag == "path":
        nd = _reverse_path_d(el.get("d", ""))
        if nd is None:
            return None
        el.set("d", nd)
        how = "reversed path direction"
    else:
        return None
    if _has_marker(el) or not ends:
        fixed = _fix_marker_orient(el, root, parent_map, touched, poly, _conn_points(el, tag))
        return how + (" (marker arrowhead follows the new end" + (f"; {fixed}" if fixed else "") + ")")
    (ax, ay), (bx, by) = ends
    if len(poly) >= 2:
        old_ang = math.atan2(poly[-1][1] - poly[-2][1], poly[-1][0] - poly[-2][0])
        new_ang = math.atan2(poly[0][1] - poly[1][1], poly[0][0] - poly[1][0])
    else:
        old_ang = math.atan2(by - ay, bx - ax)
        new_ang = old_ang + math.pi
    rot = new_ang - old_ang
    cr, sr = math.cos(rot), math.sin(rot)
    if heads is None:
        found = [h for h in _head_candidates(root, el, tag, ends) if id(h) not in touched]
        heads = found[:1]
    if heads:
        cand = heads[0]
        ctag = cand.tag.rsplit("}", 1)[-1]
        pts = _shape_points(cand)
        mirrored = [(f2(ax + (px - bx) * cr - (py - by) * sr), f2(ay + (px - bx) * sr + (py - by) * cr)) for px, py in pts]
        if ctag in ("polygon", "polyline"):
            cand.set("points", " ".join(f"{x},{y}" for x, y in mirrored))
        else:
            closed = (cand.get("d") or "").strip().lower().endswith("z")
            cand.set("d", "M " + " L ".join(f"{x} {y}" for x, y in mirrored) + (" Z" if closed else ""))
        touched.add(id(cand))
        return how + "; separate arrowhead moved to the new end and rotated to the new direction"
    return how + " (no marker or separate arrowhead found: check the arrowhead visually)"


def _shape_points(cand: Any) -> List[Tuple[float, float]]:
    if cand.tag.rsplit("}", 1)[-1] in ("polygon", "polyline"):
        nums = [float(v) for v in re.findall(r"[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?", cand.get("points", ""))]
    else:
        cmds = _abs_path_points(cand.get("d", ""))
        if not cmds or len(cmds) > 6:
            return []
        nums = [c for _, v in cmds for c in v]
    return [(nums[k], nums[k + 1]) for k in range(0, len(nums) - 1, 2)]


def _head_candidates(root: Any, el: Any, tag: str, ends: Any = None) -> List[Any]:
    """Separate filled arrowhead shapes touching the connector's end, best first (closest, same colour)."""
    ends = ends or _endpoints(el, tag)
    if not ends:
        return []
    bx, by = ends[1]
    defs_ids = _defs_members(root)
    stroke_c = (_get_visual_prop(el, "stroke") or "").lower()
    best: List[Tuple[float, int, Any]] = []
    for k, cand in enumerate(root.iter()):
        ctag = cand.tag.rsplit("}", 1)[-1]
        if cand is el or ctag not in ("polygon", "path", "polyline") or id(cand) in defs_ids:
            continue
        fill = (_get_visual_prop(cand, "fill") or ("none" if ctag == "polyline" else "black")).lower()
        stroke = (_get_visual_prop(cand, "stroke") or "none").lower()
        if fill in ("none", "transparent", ""):
            if stroke in ("none", "transparent", "") or not _is_open_v(cand, ctag if ctag != "polygon" else "path"):
                continue   # an unfilled shape is a head only as a stroked V
            fill = stroke
        pts = _shape_points(cand)
        if not (3 <= len(pts) <= 6):
            continue
        near = min(math.hypot(px - bx, py - by) for px, py in pts)
        span_ = max(max(p[0] for p in pts) - min(p[0] for p in pts), max(p[1] for p in pts) - min(p[1] for p in pts))
        if near > 14.0 or span_ > 30.0:   # arrowheads are small and touch the end; unit symbols are not
            continue
        cx_ = sum(p[0] for p in pts) / len(pts)
        cy_ = sum(p[1] for p in pts) / len(pts)
        best.append((math.hypot(cx_ - bx, cy_ - by) + (0.0 if stroke_c and fill == stroke_c else 20.0), k, cand))
    best.sort(key=lambda b_: (b_[0], b_[1]))
    return [b_[2] for b_ in best]


def _conn_points(el: Any, tag: str) -> List[Tuple[float, float]]:
    try:
        if tag == "line":
            return [(_f(el.get("x1")), _f(el.get("y1"))), (_f(el.get("x2")), _f(el.get("y2")))]
        if tag == "polyline":
            nums = [float(v) for v in re.findall(r"[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?", el.get("points", ""))]
            return [(nums[k], nums[k + 1]) for k in range(0, len(nums) - 1, 2)]
        if tag == "path":
            cmds = _abs_path_points(el.get("d", "")) or []
            out = []
            for _, v in cmds:
                if len(v) >= 2:
                    out.append((v[-2], v[-1]))
            return out
    except Exception:
        return []
    return []


def _arrowheads_at_end(root: Any, el: Any, tag: str, colour: str) -> List[Any]:
    """Separate filled arrowhead shapes (polygon / short closed path) touching the connector's end."""
    ends = _endpoints(el, tag)
    if not ends:
        return []
    bx, by = ends[1]
    out = []
    for cand in root.iter():
        ctag = cand.tag.rsplit("}", 1)[-1]
        if cand is el or ctag not in ("polygon", "path"):
            continue
        fill = (_get_visual_prop(cand, "fill") or "").lower()
        if fill != colour.lower():
            continue
        if ctag == "polygon":
            nums = [float(v) for v in re.findall(r"[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?", cand.get("points", ""))]
        else:
            cmds = _abs_path_points(cand.get("d", ""))
            if not cmds or len(cmds) > 6:
                continue
            nums = [c for _, v in cmds for c in v]
        if not (6 <= len(nums) <= 12):
            continue
        pts = [(nums[k], nums[k + 1]) for k in range(0, len(nums) - 1, 2)]
        if min(math.hypot(px - bx, py - by) for px, py in pts) <= 14.0:
            out.append(cand)
    return out


def _el_anchor_box(el: Any) -> Optional[Tuple[float, float, float, float]]:
    tag = el.tag.rsplit("}", 1)[-1]
    try:
        if tag == "rect":
            x, y = float(el.get("x", 0)), float(el.get("y", 0))
            return x, y, x + float(el.get("width", 0)), y + float(el.get("height", 0))
        if tag in ("circle", "ellipse"):
            cx, cy = float(el.get("cx", 0)), float(el.get("cy", 0))
            rx = float(el.get("r") or el.get("rx") or 0)
            ry = float(el.get("r") or el.get("ry") or 0)
            return cx - rx, cy - ry, cx + rx, cy + ry
        if tag in ("text", "tspan"):
            x, y = float(el.get("x", 0)), float(el.get("y", 0))
            fs = float(re.sub(r"[^0-9.]", "", _get_visual_prop(el, "font-size") or "11") or 11)
            w = len(_full_el_text(el).strip()) * fs * 0.56
            anchor = (_get_visual_prop(el, "text-anchor") or "start").strip()
            x0 = x - w / 2 if anchor == "middle" else (x - w if anchor == "end" else x)
            lines = 1 + sum(1 for c in el if c.tag.rsplit("}", 1)[-1] == "tspan" and c.get("dy") not in (None, "", "0"))
            return x0, y - fs, x0 + w / max(1, lines) * (1.2 if lines > 1 else 1.0), y + (lines - 1) * fs * 1.25
        ends = _endpoints(el, tag)
        if ends:
            (ax, ay), (bx, by) = ends
            return min(ax, bx), min(ay, by), max(ax, bx), max(ay, by)
    except Exception:
        return None
    return None


def _op_add_label(root: Any, op: Dict[str, Any], sel: Dict[str, Any], match: Any, touched: set,
                  pre_hits: Optional[List[Any]] = None) -> Dict[str, Any]:
    import xml.etree.ElementTree as ET

    text = str(op.get("text") or "").strip()
    if not text:
        return {"op": "add_label", "selector": sel, "before": None, "after": None, "failed": True,
                "detail": "add_label needs non-empty text"}
    x, y = op.get("x"), op.get("y")
    anchor_desc = "explicit x/y"
    near = op.get("near") if isinstance(op.get("near"), dict) else (sel if any(v not in (None, "") for v in sel.values()) else None)
    text_anchor = str(op.get("anchor") or "start")
    hit = None
    if (x is None or y is None) and near:
        if pre_hits is not None:   # resolved on the supplied file, before earlier ops renamed or recoloured it
            hit = pre_hits[0] if pre_hits else None
        else:
            hits = [el for el in root.iter() if match(el, near)]
            try:
                hit = hits[int(near.get("index", 0))] if hits else None
            except (ValueError, IndexError):
                hit = None
        box = _el_anchor_box(hit) if hit is not None else None
        if box is None:
            return {"op": "add_label", "selector": near, "before": None, "after": None,
                    "failed": True, "detail": "near-selector matched nothing - no element was changed"}
        pos = str(op.get("position") or "right").lower()
        dx, dy = float(op.get("dx", 0)), float(op.get("dy", 0))
        cx, cy = (box[0] + box[2]) / 2.0, (box[1] + box[3]) / 2.0
        if pos == "below":
            x, y, text_anchor = cx + dx, box[3] + 11 + dy, op.get("anchor") or "middle"
        elif pos == "above":
            x, y, text_anchor = cx + dx, box[1] - 4 + dy, op.get("anchor") or "middle"
        elif pos == "left":
            x, y, text_anchor = box[0] - 6 + dx, cy + 4 + dy, op.get("anchor") or "end"
        else:
            x, y = box[2] + 6 + dx, cy + 4 + dy
        anchor_desc = f"{pos} of <{hit.tag.rsplit('}', 1)[-1]}>"
    if x is None or y is None:
        return {"op": "add_label", "selector": sel, "before": None, "after": None,
                "failed": True, "detail": "add_label needs x/y or a near selector"}
    ns = root.tag[:root.tag.index("}") + 1] if root.tag.startswith("{") else ""
    grp = next((g for g in root if g.get("id") == "edit-additions"), None)
    if grp is None:
        grp = ET.SubElement(root, f"{ns}g", {"id": "edit-additions"})
        touched.add(id(grp))
    n = sum(1 for _ in grp) + 1
    attrs = {"id": f"edit-label-{n}", "x": str(f2(float(x))), "y": str(f2(float(y))),
             "font-size": str(op.get("font_size") or op.get("size") or 10), "fill": str(op.get("fill") or "#111111"),
             "font-family": str(op.get("family") or (_get_visual_prop(hit, "font-family") if hit is not None and hit.tag.endswith("text") else None)
                                or "Arial, Noto Sans CJK SC, PingFang SC, Microsoft YaHei, sans-serif"),
             "text-anchor": str(text_anchor)}
    t = ET.SubElement(grp, f"{ns}text", attrs)
    t.text = text
    touched.add(id(t))
    return {"op": "add_label", "selector": near or sel, "before": None,
            "after": {"text": text, "x": attrs["x"], "y": attrs["y"], "where": anchor_desc},
            "tag": "text", "id": attrs["id"], "allowed_change": True}


# --------------------------------------------------------------------------- pixel inspection
def _png_decode(path: Path) -> Optional[Tuple[int, int, int, bytes]]:
    """Pure-stdlib PNG decoder (8-bit gray/RGB/RGBA, non-interlaced) -> (w, h, channels, raw)."""
    data = path.read_bytes()
    if data[:8] != b"\x89PNG\r\n\x1a\n":
        return None
    pos, idat, w, h, ctype, depth, inter = 8, b"", 0, 0, 2, 8, 0
    while pos + 8 <= len(data):
        ln = int.from_bytes(data[pos:pos + 4], "big")
        typ = data[pos + 4:pos + 8]
        body = data[pos + 8:pos + 8 + ln]
        if typ == b"IHDR":
            w, h = int.from_bytes(body[0:4], "big"), int.from_bytes(body[4:8], "big")
            depth, ctype, inter = body[8], body[9], body[12]
        elif typ == b"IDAT":
            idat += body
        elif typ == b"IEND":
            break
        pos += 12 + ln
    if depth != 8 or inter != 0 or ctype not in (0, 2, 4, 6):
        # palette / 1-16 bit / interlaced PNG from an external tool: the general decoder, composited on white
        import pdf_writer
        img = pdf_writer._decode_png(data)
        if img is None:
            return None
        n, col, al = img["n"], img["data"], img["alpha"]
        if not al:
            return img["w"], img["h"], n, bytes(col)
        rgb = bytearray(len(col))
        for i in range(len(al)):
            a = al[i]
            for j in range(n):
                rgb[i * n + j] = (col[i * n + j] * a + 255 * (255 - a)) // 255
        return img["w"], img["h"], n, bytes(rgb)
    ch = {0: 1, 2: 3, 4: 2, 6: 4}[ctype]
    raw = zlib.decompress(idat)
    stride = w * ch
    out = bytearray(h * stride)
    prev = bytearray(stride)
    p = 0
    for r in range(h):
        f = raw[p]
        line = bytearray(raw[p + 1:p + 1 + stride])
        p += 1 + stride
        if f == 1:
            for i in range(ch, stride):
                line[i] = (line[i] + line[i - ch]) & 255
        elif f == 2:
            for i in range(stride):
                line[i] = (line[i] + prev[i]) & 255
        elif f == 3:
            for i in range(stride):
                left = line[i - ch] if i >= ch else 0
                line[i] = (line[i] + ((left + prev[i]) >> 1)) & 255
        elif f == 4:
            for i in range(stride):
                a = line[i - ch] if i >= ch else 0
                b = prev[i]
                c = prev[i - ch] if i >= ch else 0
                pa, pb, pc = abs(b - c), abs(a - c), abs(a + b - 2 * c)
                pr = a if (pa <= pb and pa <= pc) else (b if pb <= pc else c)
                line[i] = (line[i] + pr) & 255
        out[r * stride:(r + 1) * stride] = line
        prev = line
    return w, h, ch, bytes(out)


class _Raster:
    def __init__(self, w: int, h: int, get: Any, how: str) -> None:
        self.w, self.h, self.get, self.how = w, h, get, how


def _png_sampled(png: Path, max_side: int) -> Optional[_Raster]:
    """Fast stdlib reader for 8-bit, non-interlaced PNGs whose rows are all unfiltered (the built-in rasteriser
    writes these): reads every k-th row / column of the shipped file directly."""
    try:
        data = png.read_bytes()
        if data[:8] != b"\x89PNG\r\n\x1a\n":
            return None
        pos, idat, w, h, ctype, depth, inter = 8, [], 0, 0, 2, 8, 0
        while pos + 8 <= len(data):
            ln = int.from_bytes(data[pos:pos + 4], "big")
            typ, body = data[pos + 4:pos + 8], data[pos + 8:pos + 8 + ln]
            if typ == b"IHDR":
                w, h = int.from_bytes(body[0:4], "big"), int.from_bytes(body[4:8], "big")
                depth, ctype, inter = body[8], body[9], body[12]
            elif typ == b"IDAT":
                idat.append(body)
            elif typ == b"IEND":
                break
            pos += 12 + ln
        if depth != 8 or inter or ctype not in (0, 2, 4, 6) or not w or not h:
            return None
        ch = {0: 1, 2: 3, 4: 2, 6: 4}[ctype]
        raw = zlib.decompress(b"".join(idat))
        row = w * ch + 1
        if len(raw) < row * h or raw[:row * h:row].count(0) != h:
            return None
    except Exception:
        return None
    k = max(1, -(-max(w, h) // max_side))
    w2, h2 = max(1, w // k), max(1, h // k)

    def get(x: int, y: int) -> Tuple[int, int, int]:
        i = (y * k) * row + 1 + (x * k) * ch
        if ch >= 3:
            c = (raw[i], raw[i + 1], raw[i + 2])
            if ch == 4 and raw[i + 3] < 255:
                a = raw[i + 3]
                c = tuple((v * a + 255 * (255 - a)) // 255 for v in c)
            return c
        g = raw[i]
        if ch == 2 and raw[i + 1] < 255:
            g = (g * raw[i + 1] + 255 * (255 - raw[i + 1])) // 255
        return (g, g, g)
    return _Raster(w2, h2, get, "stdlib (shipped PNG, sampled)")


def _load_raster(png: Path, pdf: Optional[Path]) -> Optional[_Raster]:
    try:
        from PIL import Image

        im = Image.open(str(png)).convert("RGB")
        if max(im.size) > 1600:
            k = 1600.0 / max(im.size)
            im = im.resize((max(1, int(im.size[0] * k)), max(1, int(im.size[1] * k))))
        px = im.load()
        return _Raster(im.size[0], im.size[1], lambda x, y: px[x, y], "PIL")
    except Exception:
        pass
    try:
        import fitz

        pix = fitz.Pixmap(str(png))
        if pix.alpha or pix.n != 3:
            pix = fitz.Pixmap(fitz.csRGB, pix)
        if max(pix.width, pix.height) > 1600:
            k = 1600.0 / max(pix.width, pix.height)
            pix = fitz.Pixmap(pix, max(1, int(pix.width * k)), max(1, int(pix.height * k)), None)
        sam, st, n = pix.samples, pix.stride, pix.n
        return _Raster(pix.width, pix.height, lambda x, y: tuple(sam[y * st + x * n:y * st + x * n + 3]), "pymupdf")
    except Exception:
        pass
    fast = _png_sampled(png, 1600)
    if fast is not None:
        return fast
    src = png
    if png.stat().st_size <= 2_500_000:
        pdf = None                      # small enough to decode the shipped PNG itself
    if pdf and C.which("pdftoppm"):
        tmp = Path(tempfile.mkdtemp(prefix="dgpx-")) / "preview"
        code, _, _ = C.run([C.which("pdftoppm"), "-r", "60", "-png", "-singlefile", str(pdf), str(tmp)], timeout=30)
        if code == 0 and tmp.with_suffix(".png").is_file():
            src = tmp.with_suffix(".png")
    if src.stat().st_size > 2_500_000:
        return None
    dec = _png_decode(src)
    if not dec:
        return None
    w, h, ch, raw = dec

    def get(x: int, y: int) -> Tuple[int, int, int]:
        i = (y * w + x) * ch
        if ch >= 3:
            return raw[i], raw[i + 1], raw[i + 2]
        return raw[i], raw[i], raw[i]

    return _Raster(w, h, get, "stdlib-png" + (" (60 dpi preview of the PDF, not the shipped PNG)" if src != png else ""))


def _hex_rgb(h: str) -> Optional[Tuple[int, int, int]]:
    h = (h or "").strip().lstrip("#")
    if len(h) == 3:
        h = "".join(c * 2 for c in h)
    if not re.fullmatch(r"[0-9a-fA-F]{6}", h):
        return None
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def inspect_pixels(png: Path, pdf: Optional[Path], canvas_px: Tuple[float, float],
                   nodes: List[Dict[str, Any]], edges: List[Dict[str, Any]],
                   title_box: Optional[Dict[str, float]] = None) -> Dict[str, Any]:
    """Look at the exported raster itself: blank/clipped canvas, every node outline actually
    inked, every connector drawn in its declared colour (legend consistency in pixels)."""
    r = _load_raster(png, pdf)
    if r is None:
        return {"checked": False, "reason": "no raster decoder (PIL / PyMuPDF / stdlib) could read the PNG"}
    sx = r.w / max(1.0, canvas_px[0])
    sy = r.h / max(1.0, canvas_px[1])

    def ink(c: Tuple[int, int, int]) -> bool:
        return min(c) < 225

    def px(x: float, y: float) -> Tuple[int, int, int]:
        xi = min(r.w - 1, max(0, int(round(x * sx))))
        yi = min(r.h - 1, max(0, int(round(y * sy))))
        return r.get(xi, yi)

    def any_ink_near(x: float, y: float, rad: float = 2.0) -> bool:
        steps = (-rad, -rad / 2, 0.0, rad / 2, rad)
        return any(ink(px(x + dx, y + dy)) for dx in steps for dy in steps)

    step = max(1, int(min(r.w, r.h) / 120))
    tot = inked = 0
    for yi in range(0, r.h, step):
        for xi in range(0, r.w, step):
            tot += 1
            if ink(r.get(xi, yi)):
                inked += 1
    ink_ratio = inked / max(1, tot)
    edge_ink = 0
    for xi in range(0, r.w, max(1, step)):
        for yi in (0, r.h - 1):
            edge_ink += ink(r.get(xi, yi))
    for yi in range(0, r.h, max(1, step)):
        for xi in (0, r.w - 1):
            edge_ink += ink(r.get(xi, yi))
    node_res = []
    for n in nodes:
        x0, y0, x1, y1 = n["x0"], n["y0"], n["x1"], n["y1"]
        pts = [((x0 + x1) / 2, y0), ((x0 + x1) / 2, y1), (x0, (y0 + y1) / 2), (x1, (y0 + y1) / 2),
               (x0 + (x1 - x0) * 0.25, y0), (x0 + (x1 - x0) * 0.75, y1)]
        hits = sum(1 for (x, y) in pts if any_ink_near(x, y, 2.0))
        node_res.append({"id": n.get("id"), "outline_inked": hits >= 4, "samples": f"{hits}/{len(pts)}"})
    edge_res = []
    for e in edges:
        want = _hex_rgb(str(e.get("stroke") or ""))
        pts = e.get("samples") or []
        found = False
        best = 999.0
        for (x, y) in pts:
            for dx in (-2, -1, 0, 1, 2):
                for dy in (-2, -1, 0, 1, 2):
                    c = px(x + dx, y + dy)
                    if want is None:
                        if ink(c):
                            found = True
                        continue
                    d = math.sqrt(sum((c[k] - want[k]) ** 2 for k in range(3)))
                    best = min(best, d)
                    if d < 70:
                        found = True
        edge_res.append({"id": e.get("id"), "flow": e.get("flow"), "colour_found": found,
                         "closest_rgb_distance": round(best, 1) if want else None})
    title_ok = None
    if title_box:
        title_ok = any(any_ink_near(title_box["x0"] + (title_box["x1"] - title_box["x0"]) * t, title_box["y"], 3.0)
                       for t in (0.1, 0.3, 0.5, 0.7, 0.9))
    return {"checked": True, "decoder": r.how, "raster_px": [r.w, r.h], "ink_ratio": round(ink_ratio, 4),
            "blank": ink_ratio < 0.003, "border_ink_samples": edge_ink, "clipped": edge_ink > 6,
            "nodes_inked": f"{sum(1 for n in node_res if n['outline_inked'])}/{len(node_res)}",
            "nodes_not_inked": [n["id"] for n in node_res if not n["outline_inked"]],
            "edges_colour_ok": f"{sum(1 for e in edge_res if e['colour_found'])}/{len(edge_res)}",
            "edges_colour_missing": [e["id"] for e in edge_res if not e["colour_found"]],
            "title_inked": title_ok}


# --------------------------------------------------------------------------- generic SVG profile (third-party input)
def parse_any_svg(path: Path) -> Dict[str, Any]:
    """Profile ANY supplied SVG (no data-* attributes assumed) so the model can write
    in-place edit selectors: every visible text (with tspans joined), every connector-like
    stroke (line / polyline / open path, marker or not) and the colour palette."""
    import xml.etree.ElementTree as ET

    root = ET.parse(str(path)).getroot()
    _use_css(root)
    parent = {c: p for p in root.iter() for c in p}

    def tag(el: Any) -> str:
        return el.tag.rsplit("}", 1)[-1]
    texts: List[Dict[str, Any]] = []
    seen_text: Dict[str, int] = {}
    conns: List[Dict[str, Any]] = []
    seen_conn: Dict[Tuple[str, str], int] = {}
    heads = 0
    for el in root.iter():
        t = tag(el)
        if t in ("defs", "marker", "clipPath", "symbol"):
            continue
        anc, in_defs = parent.get(el), False
        while anc is not None:
            if tag(anc) in ("defs", "marker", "clipPath", "symbol"):
                in_defs = True
                break
            anc = parent.get(anc)
        if in_defs:
            continue
        if t == "text":
            full = _full_el_text(el).strip()
            if not full:
                continue
            k = seen_text.get(full, 0)
            seen_text[full] = k + 1
            texts.append({"text": full, "id": el.get("id"), "index": k, "x": _f(el.get("x")), "y": _f(el.get("y")),
                          "fill": _get_visual_prop(el, "fill"), "font_size": _get_visual_prop(el, "font-size"),
                          "tspans": len([c for c in el.iter() if tag(c) == "tspan"])})
        elif t == "polygon":
            if (_get_visual_prop(el, "fill") or "black").lower() not in ("none", "transparent") and \
                    len(re.findall(r"[-\d.]+", el.get("points", ""))) <= 12:
                heads += 1
        elif t in ("line", "polyline", "path"):
            stroke = _get_visual_prop(el, "stroke")
            fill = (_get_visual_prop(el, "fill") or ("black" if t != "line" else "none")).lower()
            if not stroke or stroke.lower() == "none":
                if t != "line" and fill not in ("none", "transparent"):
                    heads += 1
                continue
            if t == "polyline" and fill not in ("none", "transparent") and len(re.findall(r"[-\d.]+", el.get("points", ""))) <= 12:
                heads += 1
                continue
            if t == "path" and fill not in ("none", "transparent") and not _has_marker(el):
                d = el.get("d") or ""
                if d.strip().lower().endswith("z"):
                    heads += 1
                    continue
            if el.get("class") == "arrowhead" or el.get("data-head") or _is_open_v(el, t):
                heads += 1
                continue
            ends = _endpoints(el, t)
            key = (t, (stroke or "").lower())
            k = seen_conn.get(key, 0)
            seen_conn[key] = k + 1
            conns.append({"tag": t, "id": el.get("id"), "index": k, "stroke": stroke,
                          "dash": _get_visual_prop(el, "stroke-dasharray"),
                          "marker_end": el.get("marker-end") or None, "marker_start": el.get("marker-start") or None,
                          "from": [round(ends[0][0], 1), round(ends[0][1], 1)] if ends else None,
                          "to": [round(ends[1][0], 1), round(ends[1][1], 1)] if ends else None})
    return {"texts": texts, "connectors": conns, "filled_arrowheads": heads,
            "width": _f(root.get("width")), "height": _f(root.get("height")), "viewBox": root.get("viewBox")}
