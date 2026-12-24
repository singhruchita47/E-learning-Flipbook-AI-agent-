"""Acrobat-style PDF reader + 2-page flip-book viewer (PDF.js) with an EXACT live palette preview.

How the palette preview works (no pixel tinting, no hue-rotate)
---------------------------------------------------------------
A rendered `*_FlipBook.pdf` is made of three kinds of content, and each is handled differently:

  1. VECTOR colours (header/footer bars, headings, table fills, box borders, text colours ...)
     Every colour the theme owns (primary, secondary, their soft tints and the dark shade - see
     `theme.THEME_COLOR_FIELDS`) is written into the page content streams as an exact `r g b rg|RG|sc|scn`
     operator. `recolor_pdf()` replaces exactly those values with the new palette's values via PyMuPDF.
     Black/white/grey text, borders and every other colour are never matched, so they are never touched.

  2. THEME BACKDROPS (full-page cover / TOC / chapter-separator graphics generated with PIL)
     These depend on the palette through design logic (e.g. the Premium cover picks its dark base colour by
     luminance), which no colour mapping can reproduce. They are re-generated with the SAME generator functions
     and inputs a real build uses (`doc_builder.generate_theme_backdrops`) and swapped in with
     `Page.replace_image`. The cover photo is re-composited from the original file, byte-for-byte.

  3. PHOTOS, FIGURES, LOGOS (all other embedded raster images)
     Never touched. They are separate image objects and are not part of 1 or 2.

The result is a normal PDF that matches a true re-render (verified pixel-by-pixel in the tests), cached per
(source PDF, from-palette, to-palette) so revisiting a palette is instant. The browser viewer only has to load
the swapped PDF; when it is the same document lineage it keeps your page, zoom and Reader/Flip mode.

Three view modes share one PDF, one current page and one palette: Reader (continuous), Flip-Book (2-page spread) and
3D Flip-Book (realistic page-curl via StPageFlip). The 3D mode renders the very same - already re-skinned / edited - PDF
pages with PDF.js (~140 dpi JPEG, only the pages around the current spread are kept in memory), so palette switches and
text / Copilot edits appear in it automatically.

PDF.js (cdnjs) and StPageFlip (jsDelivr, loaded the first time 3D mode is opened) need internet access in the browser.
`build_viewer_html()` is kept as a static, standalone fallback.
"""

from __future__ import annotations

import base64
import contextlib
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
from collections import OrderedDict
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import NamedTuple, Optional

from src.config import OUTPUT_DIR, PROJECT_ROOT
from src.theme import PRESETS, Theme, hex_to_rgb, make_theme, theme_pairs

_COMPONENT_NAME = "aisect_flipbook_viewer"
_COMPONENT_DIR = OUTPUT_DIR / "_viewer_component"
_KEEP_PDFS = 14
# Bump whenever recolor_pdf's output can change: it is part of every cached file name, so re-skinned PDFs produced by an
# older (buggy) engine are never served again.
_ENGINE_VERSION = "v4"

# ---------------------------------------------------------------------------
# Exact palette re-skin (PyMuPDF)
# ---------------------------------------------------------------------------
_NUM = rb"-?(?:\d+\.?\d*|\.\d+)"
# "r g b rg" / "RG" / "sc" / "SC" / "scn" / "SCN"  (3 numeric operands directly before the operator)
_COLOR_RE = re.compile(rb"(?<![\w.])(" + _NUM + rb")\s+(" + _NUM + rb")\s+(" + _NUM + rb")\s+(rg|RG|sc|SC|scn|SCN)(?![\w])")
_DO_RE = re.compile(rb"/([^\s/\[\]<>()%]+)\s+Do(?![\w])")
_COLOR_TOL = 0.006          # ~1.5/255: absorbs writers that round to 2-4 decimals; theme colours are far apart
# A theme backdrop is recognised by WHAT IS DRAWN on the page, never by an exact pixel size: PDF writers (notably MS Word
# "optimise for screen") downsample images and may draw them through Form XObjects.
_PORTRAIT_ASPECT = (0.55, 0.85)   # width/height of an A4-portrait raster (0.707), tolerant of cropping
_MIN_BACKDROP_PIXELS = 150_000    # still true for a 50-dpi downsample of the 1654x2339 originals
_MIN_AREA_SHARE = 0.50            # drawn size must cover >= 50% of the page area ...
_MIN_SIDE_SHARE = 0.70            # ... and >= 70% of its width or height (cover / separators = 100%, TOC = 88% tall)
_CHAPTER_RE = re.compile(r"CHAPTER\s*[-\u2013\u2014:.]?\s*(\d+)", re.IGNORECASE)
_TOC_RE = re.compile(r"TABLE\s+OF\s+CONTENTS", re.IGNORECASE)

_BACKDROP_CACHE: "OrderedDict[tuple, bytes]" = OrderedDict()
_BACKDROP_CACHE_MAX = 96
_KEY_LOCKS: dict[str, threading.Lock] = {}
_KEY_LOCKS_GUARD = threading.Lock()


@dataclass
class RecolorReport:
    replaced: int = 0                                  # vector colour operators rewritten
    backdrops_found: int = 0                           # full-page theme backgrounds detected AND labelled
    backdrops_done: int = 0                            # ... of which regenerated and swapped
    missing: list = None                               # roles that could NOT be updated ('cover', 'chapter:3', ...)
    seconds: float = 0.0
    note: str = ""

    def __post_init__(self) -> None:
        if self.missing is None:
            self.missing = []

    @property
    def state(self) -> str:
        if self.replaced == 0 and self.backdrops_done == 0:
            return "unsupported"
        if self.missing:
            return "partial"           # never claim "exact" while the cover / a chapter page is still in the old palette
        return "exact"

    @property
    def detail(self) -> str:
        if not self.missing:
            return ""
        shown = ", ".join(self.missing[:6]) + (" ..." if len(self.missing) > 6 else "")
        return f"Not updated: {shown}. {self.note}".strip()


def _import_pymupdf():
    try:
        import pymupdf  # type: ignore

        return pymupdf
    except ImportError:
        import fitz as pymupdf  # type: ignore  # older PyMuPDF

        return pymupdf


def _rgb01(hex_color: str) -> tuple[float, float, float]:
    r, g, b = hex_to_rgb(hex_color)
    return r / 255.0, g / 255.0, b / 255.0


def _fmt(v: float) -> str:
    return (f"{max(0.0, min(1.0, v)):.5f}").rstrip("0").rstrip(".") or "0"


def rewrite_colors(data: bytes, table: list[tuple[tuple[float, float, float], tuple[float, float, float]]]) -> tuple[bytes, int]:
    """Replace every exact base colour operator in a content stream. Returns (new_bytes, replacements)."""
    count = 0

    def _sub(m: "re.Match[bytes]") -> bytes:
        nonlocal count
        try:
            r, g, b = float(m.group(1)), float(m.group(2)), float(m.group(3))
        except ValueError:
            return m.group(0)
        best, best_d = None, _COLOR_TOL
        for (br, bg, bb), new in table:
            d = max(abs(r - br), abs(g - bg), abs(b - bb))
            if d <= best_d:
                best, best_d = new, d
        if best is None:
            return m.group(0)
        count += 1
        return f"{_fmt(best[0])} {_fmt(best[1])} {_fmt(best[2])} ".encode() + m.group(4)

    return _COLOR_RE.sub(_sub, data), count


_PNG_SIG = b"\x89PNG\r\n\x1a\n"


def _png_flate_stream(png: bytes) -> Optional[tuple[int, int, bytes]]:
    """(width, height, zlib-data) when `png` is an 8-bit non-interlaced RGB PNG, else None.

    The concatenated IDAT chunks are exactly a PDF Flate stream with PNG predictors, so the image can be embedded
    without decoding or recompressing a single pixel (lossless, tiny, ~100x faster than a re-encode).
    """
    if not png.startswith(_PNG_SIG):
        return None
    pos, idat, ihdr = 8, [], None
    while pos + 8 <= len(png):
        length = int.from_bytes(png[pos:pos + 4], "big")
        ctype = png[pos + 4:pos + 8]
        data = png[pos + 8:pos + 8 + length]
        if ctype == b"IHDR":
            ihdr = data
        elif ctype == b"IDAT":
            idat.append(data)
        elif ctype == b"IEND":
            break
        pos += 12 + length
    if ihdr is None or not idat:
        return None
    width, height = int.from_bytes(ihdr[0:4], "big"), int.from_bytes(ihdr[4:8], "big")
    bit_depth, color_type, interlace = ihdr[8], ihdr[9], ihdr[12]
    if (bit_depth, color_type, interlace) != (8, 2, 0):
        return None
    return width, height, b"".join(idat)


def _swap_backdrop_image(doc, page, xref: int, png: bytes) -> None:
    """Replace the image object `xref` with `png` (same placement on the page)."""
    flate = _png_flate_stream(png)
    if flate is None:                      # e.g. RGBA backdrop: let PyMuPDF decode / build the soft mask
        page.replace_image(xref, stream=png)
        return
    width, height, data = flate
    doc.update_stream(xref, data, compress=False)
    doc.xref_set_key(xref, "Width", str(width))
    doc.xref_set_key(xref, "Height", str(height))
    doc.xref_set_key(xref, "BitsPerComponent", "8")
    doc.xref_set_key(xref, "ColorSpace", "/DeviceRGB")
    doc.xref_set_key(xref, "Filter", "/FlateDecode")
    doc.xref_set_key(xref, "DecodeParms", f"<</Predictor 15/Colors 3/Columns {width}/BitsPerComponent 8>>")
    for stale in ("SMask", "Mask", "Decode"):
        doc.xref_set_key(xref, stale, "null")


def _backdrop_cache_get(key: tuple) -> Optional[bytes]:
    val = _BACKDROP_CACHE.get(key)
    if val is not None:
        _BACKDROP_CACHE.move_to_end(key)
    return val


def _backdrop_cache_put(key: tuple, val: bytes) -> None:
    _BACKDROP_CACHE[key] = val
    _BACKDROP_CACHE.move_to_end(key)
    while len(_BACKDROP_CACHE) > _BACKDROP_CACHE_MAX:
        _BACKDROP_CACHE.popitem(last=False)


_SIG_MEMO: dict[tuple, str] = {}


def _structured_sig(pdf_path: Path, structured=None) -> str:
    """Short signature of everything in the structured JSON that shapes the theme backgrounds (+ 'nojson').

    Part of the cache file name, so a result computed WITHOUT the JSON (or with an older cover / chapter figure) is
    never reused once the JSON appears or those inputs change - but unrelated JSON rewrites (e.g. a saved palette)
    keep the cache valid. Parsed once per JSON version, not on every Streamlit rerun.
    """
    stem = pdf_path.stem[: -len("_FlipBook")] if pdf_path.stem.endswith("_FlipBook") else pdf_path.stem
    json_path = OUTPUT_DIR / f"{stem}_structured.json"
    try:
        st_ = json_path.stat()
    except OSError:
        return "nojson"
    key = (str(json_path), st_.st_mtime_ns, st_.st_size)
    if key not in _SIG_MEMO:
        doc = structured if structured is not None else _load_structured_for(pdf_path)
        if doc is None:
            return "badjson"
        from src import doc_builder

        _SIG_MEMO[key] = hashlib.sha1(repr(sorted(doc_builder.theme_backdrop_inputs(doc).items())).encode()).hexdigest()[:8]
        if len(_SIG_MEMO) > 64:
            _SIG_MEMO.pop(next(iter(_SIG_MEMO)))
    return _SIG_MEMO[key]


def _load_structured_for(pdf_path: Path):
    """The structured JSON that produced `<stem>_FlipBook.pdf` (written by every rebuild)."""
    stem = pdf_path.stem[: -len("_FlipBook")] if pdf_path.stem.endswith("_FlipBook") else pdf_path.stem
    json_path = OUTPUT_DIR / f"{stem}_structured.json"
    if not json_path.exists():
        return None
    try:
        from src.ai_structurer import StructuredDocument

        return StructuredDocument.model_validate_json(json_path.read_text(encoding="utf-8"))
    except Exception:
        return None


@dataclass
class Backdrop:
    """A full-page theme background detected in a rendered PDF."""
    page: int                       # 0-based page index
    xref: int                       # image object to swap
    width: int                      # pixel size as stored in THIS pdf (may be downsampled by the writer)
    height: int
    coverage: Optional[float]       # share of the page area the image is drawn over (None = could not be measured)
    role: str = ""                  # 'cover' | 'toc' | 'chapter:<n>' | '' (unrecognised)


def _drawn_candidates(doc, page, page_blob: bytes, form_names: dict) -> list[tuple[int, int, int]]:
    """Large portrait images that are actually DRAWN on `page` - directly or through (nested) Form XObjects.

    PyMuPDF reports for every image the form that references it (index 9, 0 = the page itself); the matching
    `/Name Do` operator is looked for in that stream. Pixel size is only used as a loose pre-filter.
    """
    images = page.get_images(full=True)
    if not images:
        return []
    streams: dict[int, set] = {0: {m.group(1).decode("latin-1") for m in _DO_RE.finditer(page_blob)}}
    for im in images:
        ref = im[9] if len(im) > 9 else 0
        if ref and ref not in streams:
            if ref not in form_names:
                try:
                    data = doc.xref_stream(ref) or b""
                except Exception:
                    data = b""
                form_names[ref] = {m.group(1).decode("latin-1") for m in _DO_RE.finditer(data)}
            streams[ref] = form_names[ref]
    out, seen = [], set()
    for im in images:
        xref, w, h, name = im[0], im[2], im[3], im[7]
        ref = im[9] if len(im) > 9 else 0
        if xref in seen or name not in streams.get(ref, ()):
            continue
        if w * h >= _MIN_BACKDROP_PIXELS and h and _PORTRAIT_ASPECT[0] <= w / h <= _PORTRAIT_ASPECT[1]:
            out.append((xref, w, h))
            seen.add(xref)
    return out


def _coverage(pymupdf, page, w: int, h: int) -> Optional[tuple[float, float, float]]:
    """(area share, width share, height share) of the page covered by the drawn image of size w x h, or None."""
    try:
        infos = page.get_image_info(xrefs=False)
    except Exception:
        return None
    pw, ph = page.rect.width, page.rect.height
    best = None
    for info in infos:
        if info.get("width") == w and info.get("height") == h:
            r = pymupdf.Rect(info["bbox"]) & page.rect
            cand = ((r.width * r.height) / (pw * ph), r.width / pw, r.height / ph)
            if best is None or cand[0] > best[0]:
                best = cand
    return best


def scan_backdrops(doc, chapter_numbers: list[int]) -> list[Backdrop]:
    """Find the cover / TOC / chapter-separator backgrounds of a rendered PDF.

    Detection is geometric and structural (what is drawn, how much of the page it covers), so it works on
    LibreOffice PDFs, MS Word PDFs, downsampled images and Form-XObject pages alike. Foreground images
    (AISECT logo, manuscript figures) cover far less than 50% of the page and are never returned.
    """
    pymupdf = _import_pymupdf()
    form_names: dict = {}
    raw: dict[int, list[tuple[int, int, int]]] = {}
    for index, page in enumerate(doc):
        blob = b"\n".join((doc.xref_stream(x) or b"") for x in page.get_contents())
        cands = _drawn_candidates(doc, page, blob, form_names)
        if cands:
            raw[index] = cands

    found: list[Backdrop] = []
    for index, cands in sorted(raw.items()):
        page = doc[index]
        xref, w, h = max(cands, key=lambda c: c[1] * c[2])
        cov = _coverage(pymupdf, page, w, h)
        if cov is not None and not (cov[0] >= _MIN_AREA_SHARE and (cov[1] >= _MIN_SIDE_SHARE or cov[2] >= _MIN_SIDE_SHARE)):
            continue                                            # a foreground picture, not a background graphic
        role = ""
        if index == 0:
            role = "cover"
        else:
            text = page.get_text()
            if _TOC_RE.search(text):
                role = "toc"
            else:
                m = _CHAPTER_RE.search(text)
                if m and "learning objectives" not in text.lower():
                    role = f"chapter:{int(m.group(1))}"
        found.append(Backdrop(index, xref, w, h, cov[0] if cov else None, role))

    # Text could not name some full-page backgrounds: give them the chapters still unclaimed, in reading order.
    claimed = {b.role for b in found}
    free = [n for n in chapter_numbers if f"chapter:{n}" not in claimed]
    for b in found:
        if not b.role and b.page > 0 and b.coverage is not None and b.coverage >= 0.9 and free:
            b.role = f"chapter:{free.pop(0)}"
    return found


def recolor_pdf(
    src: str | Path,
    dst: str | Path,
    base: Theme,
    new: Theme,
    structured=None,
) -> RecolorReport:
    """Write `dst` = `src` re-skinned from palette `base` to palette `new` (exact colours, photos untouched)."""
    t0 = time.time()
    pymupdf = _import_pymupdf()
    report = RecolorReport()
    table = [(_rgb01(b), _rgb01(n)) for b, n in theme_pairs(base, new)]

    doc = pymupdf.open(str(src))
    try:
        # ---- 1) vector colours: page streams + Form XObjects (exact theme values only) --------------------
        seen: set[int] = set()
        for page in doc:
            for sx in page.get_contents():
                if sx in seen:
                    continue
                seen.add(sx)
                data = doc.xref_stream(sx) or b""
                new_data, n = rewrite_colors(data, table)
                if n:
                    doc.update_stream(sx, new_data)
                    report.replaced += n
        for x in range(1, doc.xref_length()):
            if x in seen:
                continue
            try:
                if doc.xref_get_key(x, "Subtype")[1] != "/Form":
                    continue
                data = doc.xref_stream(x)
            except Exception:
                continue
            if data:
                new_data, n = rewrite_colors(data, table)
                if n:
                    doc.update_stream(x, new_data)
                    report.replaced += n

        # ---- 2) theme backgrounds: regenerate exactly like a real build and swap them in --------------------
        chapters = [c.chapter_number for c in structured.chapters] if structured is not None else []
        backdrops = scan_backdrops(doc, chapters)
        labelled = [b for b in backdrops if b.role]
        report.backdrops_found = len(labelled)
        required = ["cover"] + [f"chapter:{n}" for n in chapters]

        if structured is None:
            report.missing = ["cover", "chapter separators"]
            report.note = "The structured JSON of this book was not found, so backgrounds cannot be regenerated."
        else:
            from src import doc_builder

            inputs = doc_builder.theme_backdrop_inputs(structured)
            wanted = {b.role for b in labelled if b.role in inputs}
            keyed = {role: (role, new.primary, new.secondary, inputs[role]) for role in wanted}
            missing_png = {role for role, key in keyed.items() if _backdrop_cache_get(key) is None}
            if missing_png:
                tmp_dir = Path(tempfile.mkdtemp(prefix="aisect_bd_"))
                try:
                    made = doc_builder.generate_theme_backdrops(structured, new, tmp_dir, roles=missing_png, fast=True)
                    for role, path in made.items():
                        _backdrop_cache_put(keyed[role], Path(path).read_bytes())
                finally:
                    shutil.rmtree(tmp_dir, ignore_errors=True)
            done_roles: set[str] = set()
            for b in labelled:
                png = _backdrop_cache_get(keyed[b.role]) if b.role in keyed else None
                if png is None:
                    continue
                try:
                    _swap_backdrop_image(doc, doc[b.page], b.xref, png)
                    report.backdrops_done += 1
                    done_roles.add(b.role)
                except Exception as exc:  # one bad image must not abort the preview
                    report.note += f"[{b.role}: {exc}] "
            report.missing = [r for r in required if r not in done_roles]
            if report.missing and not labelled:
                report.note = (report.note + " No full-page background images were recognised in this PDF - run "
                               "`python -m src.viewer --diagnose <pdf> <primary> <secondary>`.").strip()
            elif report.missing:
                report.note = (report.note + " These pages were not recognised as cover / chapter separators.").strip()

        # Content streams and RGB backdrops are already Flate; only a raw fallback image (RGBA) still needs deflating.
        tmp_out = Path(f"{dst}.{os.getpid()}.{threading.get_ident()}.tmp")   # unique: foreground + pre-warm never collide
        doc.save(str(tmp_out), garbage=0, deflate=False, deflate_images=True)
    finally:
        doc.close()
    tmp_out.replace(dst)                                                     # atomic publish
    report.seconds = time.time() - t0
    return report


# ---------------------------------------------------------------------------
# Browser viewer (PDF.js) - persistent Streamlit component
# ---------------------------------------------------------------------------
_TEMPLATE = r"""<!DOCTYPE html>
<html><head><meta charset="utf-8">
<script src="https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js"></script>
<style>
:root{--p:#E36C0A;--s:#124395}
*{box-sizing:border-box}
html,body{margin:0;height:100%;font-family:"Segoe UI",Arial,sans-serif;background:#525659;overflow:hidden}
#app{display:flex;flex-direction:column;height:100vh}
#bar{display:flex;align-items:center;gap:6px;padding:6px 10px;background:#F8FAFC;border-bottom:3px solid var(--s);flex-wrap:wrap;color:#1D1D1B;font-size:13px}
.btn{border:1px solid #CBD5E1;background:#fff;color:#1D1D1B;border-radius:6px;padding:4px 9px;cursor:pointer;font-size:13px;min-width:30px;line-height:1.3}
.btn:hover{border-color:var(--p);color:var(--p)}
.btn.on{background:var(--p);border-color:var(--p);color:#fff}
.sep{width:1px;height:22px;background:#CBD5E1;margin:0 4px}
#pageNo{width:46px;text-align:center;border:1px solid #CBD5E1;border-radius:6px;padding:3px;font-size:13px}
#palBadge{display:none;margin-left:auto;font-size:11.5px;font-weight:600;color:var(--s);background:#EBF1FA;border:1px solid var(--s);border-radius:999px;padding:2px 10px}
#palBadge.warn{color:#9A3412;background:#FFF7ED;border-color:#EA580C}
#main{flex:1;display:flex;min-height:0}
#thumbs{width:158px;background:#3b3e40;overflow-y:auto;padding:10px 0;text-align:center;flex-shrink:0}
#thumbs.hide{display:none}
.th{display:inline-block;margin:0 0 12px;cursor:pointer;border:3px solid transparent;border-radius:3px;padding:0}
.th.act{border-color:var(--p)}
.th canvas{display:block;background:#fff}
.th span{display:block;color:#ddd;font-size:11px;padding-top:2px}
#stage{flex:1;overflow:auto;position:relative}
#reader{display:flex;flex-direction:column;align-items:center;gap:14px;padding:18px 20px 40px}
.pg{background:#fff;box-shadow:0 2px 10px rgba(0,0,0,.55);flex-shrink:0}
.pg canvas{display:block}
#flip{display:none;min-height:100%;align-items:center;justify-content:center;padding:24px}
#book{display:flex;align-items:center;justify-content:center;gap:0}
.sheet{background:#fff;box-shadow:0 4px 18px rgba(0,0,0,.6);flex-shrink:0}
.sheet.blank{background:transparent;box-shadow:none}
.sheet canvas{display:block}
#book .sheet:first-child:not(.blank){box-shadow:-4px 4px 18px rgba(0,0,0,.55),inset -14px 0 14px -14px rgba(0,0,0,.35)}
#msg{position:absolute;inset:0;display:flex;align-items:center;justify-content:center;color:#fff;text-align:center;padding:30px;font-size:15px;pointer-events:none}
#msg.soft{background:rgba(82,86,89,.55)}
#zoomLbl{min-width:48px;text-align:center}
#mBook{white-space:nowrap}
/* ---- 3D page-curl flip-book (StPageFlip) ---- */
#bookView{display:none;position:absolute;inset:0;flex-direction:column;background:#525659}
#bookArea{flex:1;min-height:0;display:flex;overflow:auto;padding:14px 16px}
#bookBox{margin:auto;flex:none;position:relative;width:640px}
#bookBox::after{content:'';position:absolute;left:50%;top:1%;bottom:1%;width:5%;transform:translateX(-50%);pointer-events:none;z-index:2147483000;
  background:linear-gradient(to right,rgba(0,0,0,0) 0%,rgba(0,0,0,.16) 45%,rgba(0,0,0,.30) 50%,rgba(0,0,0,.16) 55%,rgba(0,0,0,0) 100%)}
#bookBox.nospine::after{display:none}
.pf-page{background:#fff;overflow:hidden}
.pf-page img{display:block;width:100%;height:100%;pointer-events:none;-webkit-user-drag:none;user-select:none}
.pf-page.loading::after{content:'';position:absolute;left:50%;top:50%;width:34px;height:34px;margin:-17px 0 0 -17px;border:4px solid #E2E8F0;border-top-color:var(--p);border-radius:50%;animation:pfspin 1s linear infinite}
@keyframes pfspin{to{transform:rotate(360deg)}}
#bookBar{display:flex;align-items:center;justify-content:center;gap:8px;padding:7px 10px;background:#F8FAFC;border-top:3px solid var(--s);flex-wrap:wrap;font-size:13px;color:#1D1D1B}
#bkInfo{min-width:120px;text-align:center}
.chip{border:1px solid #CBD5E1;background:#fff;color:#1D1D1B;border-radius:999px;padding:1px 9px;cursor:pointer;font-size:12px;line-height:1.5}
.chip:hover{border-color:var(--p);color:var(--p)}
.chip.on{background:var(--s);border-color:var(--s);color:#fff}
#bkChips{display:inline-flex;align-items:center;gap:4px;color:#64748B;font-size:12px}
</style></head>
<body><div id="app">
 <div id="bar">
  <button class="btn" id="bThumbs" title="Thumbnails">&#9776;</button><div class="sep"></div>
  <button class="btn" id="bPrev" title="Previous (&larr;)">&#9664;</button>
  <input id="pageNo" type="text" value="1" aria-label="Page number" autocomplete="off"><span id="pageTotal">/ 1</span>
  <button class="btn" id="bNext" title="Next (&rarr;)">&#9654;</button><div class="sep"></div>
  <button class="btn" id="bZoomOut" title="Zoom out (-)">&minus;</button><span id="zoomLbl">100%</span>
  <button class="btn" id="bZoomIn" title="Zoom in (+)">+</button>
  <button class="btn" id="bFitW">Fit width</button><button class="btn" id="bFitP">Fit page</button><div class="sep"></div>
  <button class="btn" id="mReader">Reader</button><button class="btn" id="mFlip">Flip-Book (2-page)</button><button class="btn" id="mBook" title="Realistic 3D page-curl flip-book">&#128214; 3D Flip-Book</button><div class="sep"></div>
  <button class="btn" id="bFull" title="Full screen (F)">&#9974; Full screen</button>
  <span id="palBadge"></span>
 </div>
 <div id="main"><div id="thumbs"></div>
  <div id="stage"><div id="reader"></div><div id="flip"><div id="book"></div></div>
   <div id="bookView">
    <div id="bookArea"><div id="bookBox"></div></div>
    <div id="bookBar">
     <button class="btn" id="bkPrev" title="Previous (&larr;)">&#9664; Prev Page</button>
     <span id="bkInfo">Page <b id="bkCur">1</b> / <span id="bkTotal">1</span></span>
     <span id="bkChips" title="Which page of the spread &#9999;&#65039; Edit Page and &#10024; Copilot work on">active page <button class="chip on" id="bkL">1</button><button class="chip" id="bkR" style="display:none">2</button></span>
     <button class="btn" id="bkNext" title="Next (&rarr;)">Next Page &#9654;</button><div class="sep"></div>
     <button class="btn" id="bkZoomOut" title="Zoom out (-)">&minus;</button><span id="bkZoom">100%</span><button class="btn" id="bkZoomIn" title="Zoom in (+)">+</button><div class="sep"></div>
     <button class="btn" id="bkFull" title="Full screen (F)">&#9974; Fullscreen</button>
    </div>
   </div>
   <div id="msg">Loading flip-book&hellip;</div></div>
 </div>
</div>
<script>
(function(){
var STANDALONE=__STANDALONE__;
var WORKER_URL="https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";
var $=function(id){return document.getElementById(id)};
function post(type,data){var m={isStreamlitMessage:true,type:type};for(var k in data)m[k]=data[k];window.parent.postMessage(m,'*')}
var host={
  setValue:function(v){if(!STANDALONE)post('streamlit:setComponentValue',{value:v,dataType:'json'})},
  setHeight:function(h){if(!STANDALONE)post('streamlit:setFrameHeight',{height:h})}
};
var pdfDoc=null,total=0,cur=1,zoom=100,mode='reader',fitMode='w',baseW=595,baseH=842,pages={},seq=0,obs=null,thumbObs=null,
    scrollT=null,resizeT=null,curFile=null,curLineage=null,lastNonce=null,ready=false,wired=false,loadToken=0,workerP=null,
    notifyT=null,lastSent='';
var PAGEFLIP_URLS=["https://cdn.jsdelivr.net/npm/page-flip@2.0.7/dist/js/page-flip.browser.min.js","https://cdn.jsdelivr.net/npm/page-flip@2.0.7/dist/js/page-flip.browser.js"];
var BOOK_DPI=140,BOOK_JPEG=0.85,BOOK_KEEP=40,BOOK_AHEAD=5,BOOK_BEHIND=3;
var pf=null,bookHost=null,bookPages=[],bookCount=0,bookZoom=100,bookSide=0,bookPendingSide=0,bookIdx=0,bookQueue=[],bookBusy=false,
    bookToken=0,bookStartTok=0,pageData=new Map(),scratch=null,libP=null;
function msg(t,soft){var m=$('msg');m.style.display=t?'flex':'none';m.className=soft?'soft':'';m.innerHTML=t||''}
function b64ToBytes(b){var s=atob(b),n=s.length,a=new Uint8Array(n);for(var i=0;i<n;i++)a[i]=s.charCodeAt(i);return a}
function clampPage(n){n=parseInt(n,10)||1;return Math.max(1,Math.min(total||1,n))}
function scale(){return zoom/100*96/72}
function getPage(n){if(!pages[n])pages[n]=pdfDoc.getPage(n);return pages[n]}
function setBadge(note,name,detail){
  var b=$('palBadge');b.title=detail||'Live colour preview. Exact colours are in the exported files.';
  if(note==='exact'){b.className='';b.textContent='\u25CF Palette preview: '+(name||'custom')+' \u2014 exact colours';b.style.display='inline-block'}
  else if(note==='partial'){b.className='warn';b.textContent='\u25CF Palette preview: cover / chapter pages NOT updated \u2014 hover for details, export PDF for exact colours';b.style.display='inline-block'}
  else if(note==='unsupported'){b.className='warn';b.textContent='\u25CF Preview not recoloured \u2014 export PDF to apply palette';b.style.display='inline-block'}
  else{b.style.display='none'}
}
/* ---------- page rendering ---------- */
function drawPage(canvas,n,sc,small){
  var dpr=small?1:Math.min(window.devicePixelRatio||1,2),key=n+'@'+sc.toFixed(3)+'@'+dpr;
  canvas.dataset.key=key;
  canvas._q=(canvas._q||Promise.resolve()).then(function(){
    if(canvas.dataset.key!==key)return;
    return getPage(n).then(function(page){
      var vp=page.getViewport({scale:sc}),rvp=page.getViewport({scale:sc*dpr});
      canvas.width=Math.floor(rvp.width);canvas.height=Math.floor(rvp.height);
      canvas.style.width=Math.floor(vp.width)+'px';canvas.style.height=Math.floor(vp.height)+'px';
      return page.render({canvasContext:canvas.getContext('2d'),viewport:rvp}).promise;
    });
  }).catch(function(){});
  return canvas._q;
}
/* ---------- thumbnails ---------- */
function buildThumbs(){
  var t=$('thumbs');t.innerHTML='';if(thumbObs)thumbObs.disconnect();
  thumbObs=new IntersectionObserver(function(es){es.forEach(function(e){if(e.isIntersecting&&!e.target.dataset.d){e.target.dataset.d=1;drawPage(e.target.querySelector('canvas'),+e.target.dataset.n,0.24,true)}})},{root:t,rootMargin:'400px 0px'});
  for(var i=1;i<=total;i++){var d=document.createElement('div');d.className='th';d.dataset.n=i;
    var c=document.createElement('canvas');c.width=Math.round(baseW*0.24);c.height=Math.round(baseH*0.24);c.style.width=c.width+'px';c.style.height=c.height+'px';
    var l=document.createElement('span');l.textContent=i;d.appendChild(c);d.appendChild(l);
    d.onclick=(function(n){return function(){goTo(n)}})(i);t.appendChild(d);thumbObs.observe(d)}
  markThumb();
}
function markThumb(){var t=$('thumbs'),els=t.children,act=null;
  for(var i=0;i<els.length;i++){var on=(+els[i].dataset.n===cur)||((mode==='flip'||mode==='book')&&spreadPages(spreadIdx(cur)).indexOf(+els[i].dataset.n)>=0);els[i].classList.toggle('act',on);if(+els[i].dataset.n===cur)act=els[i]}
  if(act){var r=act.offsetTop;if(r<t.scrollTop||r>t.scrollTop+t.clientHeight-100)t.scrollTop=Math.max(0,r-60)}
}
/* ---------- reader (continuous) ---------- */
function buildReader(){
  var r=$('reader');r.innerHTML='';if(obs)obs.disconnect();var sc=scale();
  obs=new IntersectionObserver(function(es){es.forEach(function(e){if(e.isIntersecting&&!e.target.dataset.d){e.target.dataset.d=1;
    var d=e.target,n=+d.dataset.n;drawPage(d.firstChild,n,sc,false).then(function(){d.style.width=d.firstChild.style.width;d.style.height=d.firstChild.style.height})}})},{root:$('stage'),rootMargin:'700px 0px'});
  for(var i=1;i<=total;i++){var d=document.createElement('div');d.className='pg';d.dataset.n=i;
    d.style.width=Math.round(baseW*sc)+'px';d.style.height=Math.round(baseH*sc)+'px';d.appendChild(document.createElement('canvas'));r.appendChild(d);obs.observe(d)}
}
function curFromScroll(){var st=$('stage'),mid=st.scrollTop+st.clientHeight/3,ps=$('reader').children,f=1;
  for(var i=0;i<ps.length;i++){if(ps[i].offsetTop<=mid)f=+ps[i].dataset.n;else break}
  if(f!==cur){cur=f;$('pageNo').value=cur;markThumb();notify()}}
/* ---------- flip-book ---------- */
function spreadIdx(n){return n<=1?0:Math.floor(n/2)}
function spreadPages(i){if(i===0)return [1];var a=i*2,b=a+1;return b<=total?[a,b]:[a]}
function spreadStart(i){return i===0?1:i*2}
function lastSpread(){return spreadIdx(total)}
function renderFlip(dir){
  var my=++seq,book=$('book'),sc=scale(),idx=spreadIdx(cur),ps=spreadPages(idx);
  var pre=Promise.resolve();
  if(dir&&book.children.length){
    var turning=dir>0?book.lastElementChild:book.firstElementChild;
    if(turning&&turning.animate){turning.style.transformOrigin=dir>0?'left center':'right center';
      pre=turning.animate([{transform:'perspective(2200px) rotateY(0deg)'},{transform:'perspective(2200px) rotateY('+(dir>0?-88:88)+'deg)'}],{duration:170,easing:'ease-in'}).finished.catch(function(){})}
  }
  pre.then(function(){
    if(my!==seq)return;
    book.innerHTML='';
    var left=idx===0?null:ps[0],right=idx===0?1:(ps.length>1?ps[1]:null),slots=[left,right],jobs=[];
    slots.forEach(function(n){var s=document.createElement('div');s.className='sheet'+(n?'':' blank');
      s.style.width=Math.round(baseW*sc)+'px';s.style.height=Math.round(baseH*sc)+'px';
      if(n){var c=document.createElement('canvas');s.appendChild(c);jobs.push(drawPage(c,n,sc,false))}
      book.appendChild(s)});
    if(dir&&book.children.length){var inc=dir>0?book.firstElementChild:book.lastElementChild;
      if(inc&&inc.animate){inc.style.transformOrigin=dir>0?'right center':'left center';inc.animate([{transform:'perspective(2200px) rotateY('+(dir>0?88:-88)+'deg)'},{transform:'perspective(2200px) rotateY(0deg)'}],{duration:190,easing:'ease-out'})}}
    $('pageNo').value=cur;markThumb();
    return Promise.all(jobs);
  }).catch(function(){});
}
/* ---------- navigation / zoom ---------- */
function goTo(n,quiet){
  n=clampPage(n);
  if(mode==='book'){
    var gi=bookIndexFor(n),gl=gi+1;bookPendingSide=(n>gl)?1:0;
    if(!pf){cur=n;$('pageNo').value=n;notify();return}                       /* engine still loading: startBook uses cur */
    if(gi===bookIdx){bookSide=bookPendingSide&&bookHasRight(gi)?1:0;bookPendingSide=0;cur=gi+1+bookSide;$('pageNo').value=cur;updateBookUI();markThumb();notify();return}
    try{if(!quiet&&Math.abs(gi-bookIdx)<=2)pf.flip(gi);else pf.turnToPage(gi)}catch(e){pf.turnToPage(gi)}
    return;                                                                    /* the 'flip' event updates cur / UI / Streamlit */
  }
  if(mode==='reader'){cur=n;$('pageNo').value=n;markThumb();var el=$('reader').children[n-1];if(el)$('stage').scrollTo({top:Math.max(0,el.offsetTop-10)})}
  else{var before=spreadIdx(cur);cur=n;var after=spreadIdx(cur);renderFlip(quiet?0:(after>before?1:(after<before?-1:0)))}
  notify();
}
function next(){if(mode==='book'){if(pf)try{pf.flipNext()}catch(e){}return}if(mode==='reader'){goTo(cur+1)}else{var i=spreadIdx(cur)+1;if(i>lastSpread())return;cur=spreadStart(i);renderFlip(1);notify()}}
function prev(){if(mode==='book'){if(pf)try{pf.flipPrev()}catch(e){}return}if(mode==='reader'){goTo(cur-1)}else{var i=spreadIdx(cur)-1;if(i<0)return;cur=spreadStart(i);renderFlip(-1);notify()}}
function zoomBy(d){
  if(mode==='book'){bookZoom=Math.max(50,Math.min(250,bookZoom+d));layoutBook()}
  else{fitMode=null;zoom+=d;applyZoom()}
}
function applyZoom(){
  if(mode==='book'){layoutBook();return}
  zoom=Math.max(25,Math.min(400,Math.round(zoom)));$('zoomLbl').textContent=zoom+'%';
  if(mode==='reader'){var keep=cur;buildReader();setTimeout(function(){var el=$('reader').children[keep-1];if(el)$('stage').scrollTo({top:Math.max(0,el.offsetTop-10)})},0)}
  else renderFlip(0);
}
function fit(kind){
  if(mode==='book'){bookZoom=100;layoutBook();return}
  fitMode=kind;var st=$('stage'),W=st.clientWidth-(mode==='flip'?56:44),H=st.clientHeight-(mode==='flip'?56:36),s;
  if(mode==='flip')s=Math.min(W/(2*baseW),H/baseH);
  else s=(kind==='w')?W/baseW:Math.min(W/baseW,H/baseH);
  zoom=s*72/96*100;applyZoom();
}
function setMode(m,restore){
  mode=m;$('mReader').classList.toggle('on',m==='reader');$('mFlip').classList.toggle('on',m==='flip');$('mBook').classList.toggle('on',m==='book');
  $('reader').style.display=m==='reader'?'flex':'none';$('flip').style.display=m==='flip'?'flex':'none';$('bookView').style.display=m==='book'?'flex':'none';
  if(m==='book'){fitMode=null;$('zoomLbl').textContent=bookZoom+'%';startBook();markThumb();return}
  if(pf||bookPages.length)destroyBook();
  if(restore){fitMode=restore.fit;zoom=restore.zoom;applyZoom()}else fit(m==='flip'?'p':'w');
  if(m==='reader')setTimeout(function(){goTo(cur,true)},30);
}
function toggleFull(){var el=document.documentElement;
  if(!document.fullscreenElement&&!document.webkitFullscreenElement){var f=el.requestFullscreen||el.webkitRequestFullscreen;if(f){var p=f.call(el);if(p&&p.catch)p.catch(function(){})}}
  else{(document.exitFullscreen||document.webkitExitFullscreen).call(document)}}
/* ---------- report current page / mode to Streamlit (debounced) ---------- */
function notify(force){
  clearTimeout(notifyT);
  notifyT=setTimeout(function(){var v={page:cur,mode:mode,total:total},sig=JSON.stringify(v);
    if(force||sig!==lastSent){lastSent=sig;host.setValue(v)}},force?0:380);
}
/* ================= 3D page-curl flip-book (StPageFlip) =================
   Pages are the SAME PDF the other modes show (palette re-skin and text edits included): each page is rendered by PDF.js at
   ~140 dpi, encoded as a JPEG data URL and fed to StPageFlip. Only the pages around the current spread are kept. */
function loadScript(u){return new Promise(function(res,rej){var el=document.createElement('script');el.src=u;el.onload=res;el.onerror=function(){rej(new Error('cannot load '+u))};document.head.appendChild(el)})}
function ensureLib(){
  if(window.St&&window.St.PageFlip)return Promise.resolve();
  if(!libP)libP=loadScript(PAGEFLIP_URLS[0]).catch(function(){return loadScript(PAGEFLIP_URLS[1])})
    .then(function(){if(!(window.St&&window.St.PageFlip))throw new Error('page-flip missing')}).catch(function(e){libP=null;throw e});
  return libP;
}
function bookIndexFor(n){return spreadStart(spreadIdx(clampPage(n)))-1}      /* 0-based index of the LEFT page of the spread holding page n */
function bookHasRight(i){return i>=1&&i+2<=total}
function applyData(n){
  var el=bookPages[n-1];if(!el)return;var img=el.firstChild,url=pageData.get(n);
  if(url){if(img._u!==url){img.src=url;img._u=url}el.classList.remove('loading')}
}
function clearPageImg(n){var el=bookPages[n-1];if(!el)return;var img=el.firstChild;img.removeAttribute('src');img._u=null;el.classList.add('loading')}
function renderToJpeg(n){
  return getPage(n).then(function(page){
    var vp=page.getViewport({scale:BOOK_DPI/72});
    if(!scratch)scratch=document.createElement('canvas');
    scratch.width=Math.floor(vp.width);scratch.height=Math.floor(vp.height);
    var ctx=scratch.getContext('2d');ctx.fillStyle='#fff';ctx.fillRect(0,0,scratch.width,scratch.height);
    return page.render({canvasContext:ctx,viewport:vp}).promise.then(function(){return scratch.toDataURL('image/jpeg',BOOK_JPEG)});
  });
}
function bookWant(idx){
  var order=[idx+1,idx+2];                                   /* pages (1-based) of the current spread first */
  for(var k=1;k<=BOOK_AHEAD;k++){order.push(idx+2+k);if(k<=BOOK_BEHIND)order.push(idx+1-k)}
  bookQueue=order.filter(function(n,i){return n>=1&&n<=total&&order.indexOf(n)===i&&!pageData.has(n)});
  pumpBook();
}
function pumpBook(){
  if(bookBusy||!pdfDoc||!pf)return;
  var n=bookQueue.shift();
  if(n===undefined){evictBook();return}
  if(pageData.has(n)){pumpBook();return}
  bookBusy=true;var tok=bookToken;
  renderToJpeg(n).then(function(url){if(tok===bookToken){pageData.set(n,url);applyData(n)}}).catch(function(){}).then(function(){bookBusy=false;setTimeout(pumpBook,0)});
}
function evictBook(){
  if(pageData.size<=BOOK_KEEP)return;
  var keys=Array.from(pageData.keys()).sort(function(a,b){return Math.abs(b-1-bookIdx)-Math.abs(a-1-bookIdx)});
  while(pageData.size>BOOK_KEEP&&keys.length){var k=keys.shift();pageData.delete(k);clearPageImg(k)}
}
function updateBookUI(){
  var left=bookIdx+1,right=bookHasRight(bookIdx)?bookIdx+2:0,L=$('bkL'),R=$('bkR');
  $('bkCur').textContent=right?(left+'\u2013'+right):String(left);$('bkTotal').textContent=total;
  L.textContent=left;R.textContent=right||'';R.style.display=right?'':'none';
  L.classList.toggle('on',bookSide===0);R.classList.toggle('on',bookSide===1);
  $('bookBox').classList.toggle('nospine',!right);
}
function onBookFlip(i,quiet){
  bookIdx=i;bookSide=(bookPendingSide&&bookHasRight(i))?1:0;bookPendingSide=0;
  cur=i+1+bookSide;$('pageNo').value=cur;updateBookUI();markThumb();bookWant(i);
  if(!quiet)notify();
}
function pickSide(sd){
  if(sd===1&&!bookHasRight(bookIdx))return;
  bookSide=sd;cur=bookIdx+1+sd;$('pageNo').value=cur;updateBookUI();markThumb();notify();
}
function layoutBook(){
  var box=$('bookBox'),a=$('bookArea');if(!box||!a)return;
  $('bkZoom').textContent=bookZoom+'%';if(mode==='book')$('zoomLbl').textContent=bookZoom+'%';
  var aw=a.clientWidth-32,ah=a.clientHeight-28;if(aw<=0||ah<=0)return;
  var ratio=baseW/baseH,pageH=Math.min(ah,(aw/2)/ratio);
  box.style.width=Math.max(240,Math.round(2*pageH*ratio*bookZoom/100))+'px';
  if(pf){try{pf.update()}catch(e){}}
}
function buildBook(idx){
  destroyBook();
  var box=$('bookBox');bookHost=document.createElement('div');box.appendChild(bookHost);
  bookCount=total;bookPages=[];
  for(var i=0;i<total;i++){
    var el=document.createElement('div');el.className='pf-page loading';el.setAttribute('data-n',i+1);
    if(i===0||(total%2===0&&i===total-1))el.setAttribute('data-density','hard');      /* stiff front / back cover */
    var img=document.createElement('img');img.alt='';img.draggable=false;el.appendChild(img);bookPages.push(el);
  }
  for(var n=1;n<=total;n++)applyData(n);
  layoutBook();
  pf=new St.PageFlip(bookHost,{width:Math.round(baseW),height:Math.round(baseH),size:'stretch',minWidth:120,maxWidth:4000,minHeight:160,maxHeight:5600,
    showCover:true,startPage:idx,maxShadowOpacity:0.5,drawShadow:true,flippingTime:800,usePortrait:false,autoSize:true,
    mobileScrollSupport:false,swipeDistance:25,showPageCorners:true,disableFlipByClick:true,useMouseEvents:true,clickEventForward:false});
  pf.loadFromHTML(bookPages);
  pf.on('flip',function(e){onBookFlip(e.data)});
  pf.on('init',function(){layoutBook()});
  bookPendingSide=(cur>idx+1)?1:0;onBookFlip(idx,true);layoutBook();
}
function refreshBook(idx){
  /* Same page count, e.g. after a palette swap or a text edit: keep the StPageFlip instance and just re-render pages. */
  bookToken++;bookQueue=[];pageData=new Map();
  for(var n=1;n<=total;n++){if(Math.abs(n-1-idx)>BOOK_AHEAD+2)clearPageImg(n)}      /* near pages keep their old image until the fresh one lands */
  bookPendingSide=(cur>idx+1)?1:0;layoutBook();
  if(idx!==bookIdx){try{pf.turnToPage(idx)}catch(e){}}else{onBookFlip(idx,true)}
}
function destroyBook(){
  bookStartTok++;bookToken++;bookQueue=[];
  if(pf){
    try{var r=pf.getRender();if(r)r.render=function(){}}catch(e){}              /* StPageFlip never stops its animation-frame loop: neutralise it */
    try{pf.destroy()}catch(e){}pf=null;
  }
  var box=$('bookBox');while(box&&box.firstChild)box.removeChild(box.firstChild);
  for(var i=0;i<bookPages.length;i++){var im=bookPages[i].firstChild;if(im){im.removeAttribute('src');im._u=null}}
  bookPages=[];bookHost=null;bookCount=0;
}
function startBook(){
  var tok=++bookStartTok;
  ensureLib().then(function(){
    if(mode!=='book'||tok!==bookStartTok)return;
    var idx=bookIndexFor(cur);
    if(pf&&bookCount===total&&bookHost&&bookHost.isConnected)refreshBook(idx);else buildBook(idx);
  }).catch(function(){
    if(mode!=='book'||tok!==bookStartTok)return;
    msg('The 3D Flip-Book engine could not be loaded (internet needed). Showing the 2-page view instead.',true);
    setTimeout(function(){msg('');if(mode==='book'){setMode('flip');notify()}},2400);
  });
}
/* ---------- wiring ---------- */
function wire(){
  if(wired)return;wired=true;
  $('bPrev').onclick=prev;$('bNext').onclick=next;
  $('bZoomIn').onclick=function(){zoomBy(10)};$('bZoomOut').onclick=function(){zoomBy(-10)};
  $('bFitW').onclick=function(){if(mode==='flip')fit('p');else fit('w')};$('bFitP').onclick=function(){fit('p')};
  $('mReader').onclick=function(){if(mode!=='reader'){setMode('reader');notify()}};$('mFlip').onclick=function(){if(mode!=='flip'){setMode('flip');notify()}};
  $('mBook').onclick=function(){if(mode!=='book'){setMode('book');notify()}};
  $('bkPrev').onclick=prev;$('bkNext').onclick=next;$('bkZoomIn').onclick=function(){zoomBy(10)};$('bkZoomOut').onclick=function(){zoomBy(-10)};
  $('bkFull').onclick=toggleFull;$('bkL').onclick=function(){pickSide(0)};$('bkR').onclick=function(){pickSide(1)};
  $('bFull').onclick=toggleFull;
  $('bThumbs').onclick=function(){$('thumbs').classList.toggle('hide');if(mode==='book')setTimeout(layoutBook,30);else if(fitMode)setTimeout(function(){fit(fitMode)},30)};
  $('pageNo').onkeydown=function(e){if(e.key==='Enter'){goTo(parseInt(this.value,10)||1);this.blur()}};
  $('stage').addEventListener('scroll',function(){if(mode!=='reader')return;clearTimeout(scrollT);scrollT=setTimeout(curFromScroll,70)});
  document.addEventListener('keydown',function(e){if(e.target&&e.target.id==='pageNo')return;
    if(e.key==='ArrowRight'){next()}else if(e.key==='ArrowLeft'){prev()}
    else if(e.key==='+'||e.key==='='){zoomBy(10)}else if(e.key==='-'){zoomBy(-10)}
    else if(e.key==='f'||e.key==='F'){toggleFull()}});
  window.addEventListener('resize',function(){clearTimeout(resizeT);resizeT=setTimeout(function(){if(mode==='book')layoutBook();else if(fitMode&&ready)fit(fitMode)},180)});
  document.addEventListener('fullscreenchange',function(){setTimeout(function(){if(mode==='book')layoutBook();else if(fitMode&&ready)fit(fitMode)},200)});
}
/* ---------- document loading ---------- */
function ensureWorker(){
  if(!workerP)workerP=fetch(WORKER_URL).then(function(r){return r.text()}).then(function(t){pdfjsLib.GlobalWorkerOptions.workerSrc=URL.createObjectURL(new Blob([t],{type:'text/javascript'}))})
    .catch(function(){pdfjsLib.GlobalWorkerOptions.workerSrc=WORKER_URL});
  return workerP;
}
function loadDoc(a){
  /* Same document lineage (palette swap / rebuild of the same book) -> keep page, zoom and Reader/Flip mode. */
  var tok=++loadToken,keep=!!(a.lineage&&a.lineage===curLineage&&pdfDoc),
      saved={cur:cur,mode:mode,zoom:zoom,fit:fitMode};
  ready=false;msg(keep?'Applying palette&hellip;':'Loading flip-book&hellip;',keep);
  var bytesP=a.pdf_b64?Promise.resolve(b64ToBytes(a.pdf_b64)):fetch(a.pdf_file).then(function(r){if(!r.ok)throw new Error('PDF download failed (HTTP '+r.status+')');return r.arrayBuffer()}).then(function(b){return new Uint8Array(b)});
  Promise.all([bytesP,ensureWorker()]).then(function(res){return pdfjsLib.getDocument({data:res[0]}).promise}).then(function(doc){
    if(tok!==loadToken){try{doc.destroy()}catch(e){}return}
    if(pdfDoc){try{pdfDoc.destroy()}catch(e){}}
    pdfDoc=doc;total=doc.numPages;pages={};pageData=new Map();bookQueue=[];bookToken++;$('pageTotal').textContent='/ '+total;
    return getPage(1).then(function(p){
      if(tok!==loadToken)return;
      var vp=p.getViewport({scale:1});baseW=vp.width;baseH=vp.height;
      if(keep){cur=clampPage(saved.cur);mode=saved.mode}else{cur=clampPage(a.start_page||1);mode=(a.mode==='flip'||a.mode==='book')?a.mode:'reader'}
      curLineage=a.lineage||null;$('pageNo').value=cur;
      msg('');wire();buildThumbs();ready=true;
      setMode(mode,keep?{zoom:saved.zoom,fit:saved.fit}:null);
      if(mode==='reader')setTimeout(function(){goTo(cur,true)},60);
      notify(true);
    });
  }).catch(function(e){msg('Could not render the PDF: '+(e&&e.message?e.message:e))});
}
function onRender(a){
  a=a||{};
  host.setHeight(a.frame_height||800);
  if(a.accent_p)document.documentElement.style.setProperty('--p',a.accent_p);
  if(a.accent_s)document.documentElement.style.setProperty('--s',a.accent_s);
  setBadge(a.pal_note,a.pal_name,a.pal_detail);
  if(!window.pdfjsLib){msg('PDF.js could not be loaded (internet connection needed for the in-app reader).<br>Use the download buttons instead.');return}
  if(a.pdf_file!==curFile){curFile=a.pdf_file;lastNonce=a.goto_nonce;loadDoc(a);return}
  if(ready&&a.goto_nonce!==lastNonce){lastNonce=a.goto_nonce;if(a.goto_page)goTo(a.goto_page)}
}
window.__aisect={onRender:onRender,debug:function(){return {mode:mode,cur:cur,total:total,bookIdx:bookIdx,bookSide:bookSide,pf:pf,cached:pageData.size,pages:bookPages.length,zoom:bookZoom,count:bookCount}}};
if(STANDALONE){onRender(STANDALONE)}
else{
  window.addEventListener('message',function(ev){var d=ev.data;if(d&&d.type==='streamlit:render'){onRender(d.args)}});
  post('streamlit:componentReady',{apiVersion:1});
}
})();
</script></body></html>
"""

_component = None


def _write_component_assets() -> Path:
    (_COMPONENT_DIR / "pdfs").mkdir(parents=True, exist_ok=True)
    html = _TEMPLATE.replace("__STANDALONE__", "null")
    index = _COMPONENT_DIR / "index.html"
    if not index.exists() or index.read_text(encoding="utf-8") != html:
        index.write_text(html, encoding="utf-8")
    return _COMPONENT_DIR


def _get_component():
    global _component
    if _component is None:
        import streamlit.components.v1 as components

        path = _write_component_assets()
        _component = components.declare_component(_COMPONENT_NAME, path=str(path.resolve()))
    return _component


def _token(src: Path) -> str:
    st_ = src.stat()
    return hashlib.sha1(f"{src.resolve()}|{st_.st_mtime_ns}|{st_.st_size}".encode()).hexdigest()[:16]


def _lineage(src: Path) -> str:
    return hashlib.sha1(str(src.resolve()).encode()).hexdigest()[:12]


def _prune_pdfs() -> None:
    pdf_dir = _COMPONENT_DIR / "pdfs"
    files = sorted(pdf_dir.glob("*.pdf"), key=lambda p: p.stat().st_mtime, reverse=True)
    for old in files[_KEEP_PDFS:]:
        old.unlink(missing_ok=True)
        old.with_suffix(".json").unlink(missing_ok=True)
    for stale in pdf_dir.glob("*.json"):               # sidecars whose PDF is gone (incl. 'unsupported' results, kept briefly)
        if not stale.with_suffix(".pdf").exists() and time.time() - stale.stat().st_mtime > 3600:
            stale.unlink(missing_ok=True)


def publish_pdf(pdf_path: str | Path) -> str:
    """Copy the PDF next to the component (content token in the name) and return its relative URL."""
    src = Path(pdf_path)
    _write_component_assets()
    dst = _COMPONENT_DIR / "pdfs" / f"{_token(src)}.pdf"
    if not dst.exists():
        shutil.copy2(src, dst)
        _prune_pdfs()
    return f"pdfs/{dst.name}"


def _key_lock(key: str) -> threading.Lock:
    with _KEY_LOCKS_GUARD:
        return _KEY_LOCKS.setdefault(key, threading.Lock())


def _spinner(message: str):
    try:
        import streamlit as st

        return st.spinner(message)
    except Exception:
        return contextlib.nullcontext()


class Published(NamedTuple):
    url: str        # relative URL of the PDF to show
    state: str      # 'base' | 'exact' | 'partial' | 'unsupported'
    name: str       # palette name being previewed ('' for base)
    detail: str     # human-readable reason when state is partial / unsupported


def publish_palette_pdf(
    pdf_path: str | Path,
    pal_from: Optional[dict],
    pal_to: Optional[dict],
    structured=None,
    quiet: bool = False,
) -> Published:
    """The PDF as it should look in palette `pal_to`.

    pal_from = the palette the PDF on disk was really rendered with, pal_to = the palette to preview.
    state: 'base' (no change needed) | 'exact' | 'partial' (some backgrounds could not be updated - see detail)
           | 'unsupported' (nothing could be recoloured - the original PDF is shown).
    """
    src = Path(pdf_path)
    base = make_theme((pal_from or {}).get("primary"), (pal_from or {}).get("secondary"))
    new = make_theme((pal_to or {}).get("primary"), (pal_to or {}).get("secondary"))
    if not pal_from or not pal_to or (base.primary, base.secondary) == (new.primary, new.secondary):
        return Published(publish_pdf(src), "base", "", "")

    _write_component_assets()
    name = f"{_token(src)}_{_ENGINE_VERSION}_{_structured_sig(src, structured)}_{base.primary}{base.secondary}_{new.primary}{new.secondary}.pdf"
    dst = _COMPONENT_DIR / "pdfs" / name
    sidecar = dst.with_suffix(".json")
    with _key_lock(name):
        if not dst.exists() and not sidecar.exists():
            struct = structured if structured is not None else _load_structured_for(src)
            with (contextlib.nullcontext() if quiet else _spinner(f"Applying palette “{new.name}” to the preview…")):
                try:
                    report = recolor_pdf(src, dst, base, new, struct)
                except Exception as exc:
                    report = RecolorReport(note=f"recolor failed: {exc}")
                    dst.unlink(missing_ok=True)
            sidecar.write_text(json.dumps(asdict(report) | {"state": report.state, "detail": report.detail}), encoding="utf-8")
            if report.state == "unsupported":
                dst.unlink(missing_ok=True)
            _prune_pdfs()
    try:
        meta = json.loads(sidecar.read_text(encoding="utf-8"))
    except Exception:
        meta = {}
    if dst.exists():
        return Published(f"pdfs/{name}", meta.get("state", "exact"), new.name, meta.get("detail", ""))
    return Published(publish_pdf(src), "unsupported", new.name, meta.get("detail") or meta.get("note", ""))


def prewarm_presets(pdf_path: str | Path, pal_from: dict) -> None:
    """Pre-compute the preset previews in a SEPARATE background process (once per PDF version).

    A process (not a thread) is used on purpose: PyMuPDF documents are not thread-safe, and the process also keeps
    the Streamlit script free. By the time the user clicks a preset swatch the re-skinned PDF is usually ready.
    """
    try:
        src = Path(pdf_path)
        _write_component_assets()
        marker = _COMPONENT_DIR / "pdfs" / f"{_token(src)}_{_ENGINE_VERSION}.prewarm"
        if marker.exists():
            return
        marker.write_text(str(time.time()), encoding="utf-8")
        cmd = [sys.executable, "-m", "src.viewer", "--prewarm", str(src), str(pal_from["primary"]), str(pal_from["secondary"])]
        flags = 0x08000000 if os.name == "nt" else 0           # CREATE_NO_WINDOW
        subprocess.Popen(cmd, cwd=str(PROJECT_ROOT), stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                         stderr=subprocess.DEVNULL, creationflags=flags, close_fds=True)
    except Exception:
        pass  # pre-warming is an optimisation only


def diagnose_pdf(pdf_path: str | Path, primary: str, secondary: str) -> str:
    """Human-readable report for a rendered PDF: theme colours found in the vector layer and the full-page backgrounds.

    Run it on the PDF your pipeline exported (e.g. by MS Word) when the palette preview does not update a page:
        python -m src.viewer --diagnose output/<book>_FlipBook.pdf E36C0A 124395
    Pass the palette the PDF was RENDERED with. Chapters are read from output/<book>_structured.json when present.
    """
    from collections import Counter

    pymupdf = _import_pymupdf()
    src = Path(pdf_path)
    base = make_theme(primary, secondary)
    table = {tuple(round(c, 3) for c in _rgb01(getattr(base, f))): f for f in ("primary", "secondary", "soft_primary", "soft_secondary", "primary_dark")}
    structured = _load_structured_for(src)
    chapters = [c.chapter_number for c in structured.chapters] if structured is not None else []
    counts: Counter = Counter()
    ops: Counter = Counter()
    doc = pymupdf.open(str(src))
    try:
        seen: set[int] = set()

        def _count(xref: int) -> None:
            if xref in seen:
                return
            seen.add(xref)
            for m in _COLOR_RE.finditer(doc.xref_stream(xref) or b""):
                counts[tuple(round(float(m.group(i)), 3) for i in (1, 2, 3))] += 1
                ops[m.group(4).decode()] += 1

        for page in doc:
            for sx in page.get_contents():
                _count(sx)
        for x in range(1, doc.xref_length()):             # Form XObjects (MS Word / wrapped pages keep their content here)
            try:
                if doc.xref_get_key(x, "Subtype")[1] == "/Form":
                    _count(x)
            except Exception:
                continue
        pages = doc.page_count
        backdrops = scan_backdrops(doc, chapters)
    finally:
        doc.close()
    matched = {role: 0 for role in table.values()}
    for rgb, n in counts.items():
        for ref, role in table.items():
            if max(abs(a - b) for a, b in zip(rgb, ref)) <= _COLOR_TOL:
                matched[role] += n
    lines = [f"{src.name}: {pages} pages | colour operators: {dict(ops)}",
             f"VECTOR theme colours recognised (palette #{base.primary}/#{base.secondary}): {matched}"]
    for rgb, n in counts.most_common(6):
        role = next((r for ref, r in table.items() if max(abs(a - b) for a, b in zip(rgb, ref)) <= _COLOR_TOL), "-")
        lines.append(f"   {tuple(round(c * 255) for c in rgb)}  x{n}  {('<- theme ' + role) if role != '-' else ''}")
    if sum(matched.values()) == 0:
        lines.append("   !! No theme colours found: pass the palette this PDF was RENDERED with (not the one you want to preview).")
    if structured is None:
        lines.append(f"(no output/{src.stem.replace('_FlipBook', '')}_structured.json found: chapter count unknown, so the preview could not regenerate backgrounds)")
    lines.append(f"FULL-PAGE BACKGROUNDS found: {len(backdrops)}  (expected: 1 cover + {len(chapters)} chapter separators + 1 TOC)")
    for b in backdrops:
        cov = f"{b.coverage * 100:.0f}% of page" if b.coverage is not None else "coverage n/a"
        lines.append(f"   page {b.page + 1:>3}  xref {b.xref:<5} {b.width}x{b.height}px  {cov:<16} role={b.role or '??? (not recognised)'}")
    got = {b.role for b in backdrops}
    missing = [r for r in (["cover"] + [f"chapter:{n}" for n in chapters]) if r not in got]
    lines.append("=> all cover/chapter backgrounds recognised: the palette preview will update them." if not missing
                 else f"=> NOT recognised: {', '.join(missing[:8])}. These pages would keep the old palette in the preview.")
    return "\n".join(lines)


def _prewarm_main(argv: list[str]) -> int:
    pdf, from_primary, from_secondary = argv[0], argv[1], argv[2]
    base = {"primary": from_primary, "secondary": from_secondary}
    for primary, secondary in PRESETS.values():
        publish_palette_pdf(pdf, base, {"primary": primary, "secondary": secondary}, quiet=True)
    return 0


def render_viewer(
    pdf_path: str | Path,
    *,
    start_page: int = 1,
    goto_page: int = 0,
    goto_nonce: int = 0,
    mode: str = "reader",                  # 'reader' | 'flip' (2-page) | 'book' (3D page-curl)
    pal_from: Optional[dict] = None,
    pal_to: Optional[dict] = None,
    accent_primary: str = "#E36C0A",
    accent_secondary: str = "#124395",
    height: int = 800,
    key: str = "flipbook_viewer",
    structured=None,
) -> Optional[dict]:
    """Render the persistent viewer and return {'page', 'mode', 'total'} reported by the browser (or None).

    pal_from / pal_to: {'primary': 'E36C0A', 'secondary': '124395'} (hex without '#').
    When they differ, the PDF shown is an exact re-skin of the file in `pal_to` (see module docstring); the
    file on disk is never modified. goto_page + goto_nonce: bump the nonce to jump without reloading.
    """
    comp = _get_component()
    src = Path(pdf_path)
    published = publish_palette_pdf(src, pal_from, pal_to, structured)
    fname, note, pal_name = published.url, published.state, published.name
    if pal_from:
        prewarm_presets(src, pal_from)
    return comp(
        pdf_file=fname,
        lineage=_lineage(src),
        pal_note="" if note == "base" else note,
        pal_name=pal_name,
        pal_detail=published.detail,
        start_page=int(start_page),
        goto_page=int(goto_page),
        goto_nonce=int(goto_nonce),
        mode=_normalize_mode(mode),
        accent_p=accent_primary,
        accent_s=accent_secondary,
        frame_height=int(height),
        key=key,
        default=None,
    )


VIEW_MODES = ("reader", "flip", "book")   # continuous Reader | 2-page spread | realistic 3D page-curl flip-book


def _normalize_mode(mode: str) -> str:
    return mode if mode in VIEW_MODES else "reader"


def build_viewer_html(
    pdf_bytes: bytes,
    start_page: int = 1,
    mode: str = "reader",
    primary: str = "#E36C0A",
    secondary: str = "#124395",
) -> str:
    """Static standalone fallback (PDF embedded as base64). No page reporting, no palette preview."""
    cfg = {
        "pdf_b64": base64.b64encode(pdf_bytes).decode("ascii"),
        "pdf_file": "standalone",
        "start_page": max(1, int(start_page)),
        "mode": _normalize_mode(mode),
        "accent_p": primary,
        "accent_s": secondary,
        "frame_height": 800,
        "goto_nonce": 0,
    }
    return _TEMPLATE.replace("__STANDALONE__", json.dumps(cfg))


if __name__ == "__main__":
    #   python -m src.viewer --prewarm  <pdf> <primary> <secondary>   (background pre-warm, started automatically)
    #   python -m src.viewer --diagnose <pdf> <primary> <secondary>   (colour report for a rendered PDF)
    if len(sys.argv) >= 5 and sys.argv[1] == "--prewarm":
        raise SystemExit(_prewarm_main(sys.argv[2:5]))
    if len(sys.argv) >= 5 and sys.argv[1] == "--diagnose":
        print(diagnose_pdf(sys.argv[2], sys.argv[3], sys.argv[4]))
