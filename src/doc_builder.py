"""Deterministic python-docx document builder for AISECT Learn Flip-Books.

Applies exact RGB colors, OOXML edge-to-edge header/footer banners,
geometric cover design, styled TOC table, full-page chapter separators,
strict typography/casing hierarchy, low-res/watermark placeholder boxes,
cantSplit tables, and chapter completion banners.
"""

from __future__ import annotations

import math
import threading
from dataclasses import replace as _dc_replace
from pathlib import Path
from typing import Optional

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
from PIL import Image, ImageDraw, ImageFilter

from src import config as _cfg
from src.ai_structurer import ContentBlock, StructuredChapter, StructuredDocument
from src.theme import DEFAULT_THEME, Theme, darken, hex_to_rgb, make_theme, normalize_hex
from src.config import (
    BRAND_BLACK,
    BRAND_BLUE,
    BRAND_ORANGE,
    BRAND_WHITE,
    CM_TO_DXA,
    CONTENT_WIDTH_CM,
    CONTENT_WIDTH_DXA,
    FOOTER_BANNER_HEIGHT_DXA,
    FOOTER_DISTANCE_CM,
    FOOTER_PAGE_NUM_SIZE_PT,
    FOOTER_TEXT_FONT,
    FOOTER_TEXT_SIZE_PT,
    HEADER_BANNER_HEIGHT_DXA,
    HEADER_BLUE_BORDER_EIGHTHS,
    HEADER_DISTANCE_CM,
    HEADER_LOGO_HEIGHT_CM,
    HEADER_TITLE_FONT,
    HEADER_TITLE_SIZE_PT,
    HEX_BLACK,
    HEX_BLUE,
    HEX_BORDER_GRAY,
    HEX_ORANGE,
    HEX_SOFT_BLUE,
    HEX_SOFT_ORANGE,
    HEX_WHITE,
    IMAGE_MAX_HEIGHT_CM,
    IMAGE_MAX_WIDTH_CM,
    IMAGE_MIN_RES_WIDTH_PX,
    LIST_LEFT_INDENT_CM,
    LOGO_PATH,
    MARGIN_BOTTOM_CM,
    MARGIN_LEFT_CM,
    MARGIN_LEFT_DXA,
    MARGIN_RIGHT_CM,
    MARGIN_TOP_CM,
    PAGE_HEIGHT_CM,
    PAGE_WIDTH_CM,
    PAGE_WIDTH_DXA,
    STYLE_SPECS,
    TABLE_CELL_PADDING_DXA,
    TEMP_IMAGES_DIR,
    TextStyleSpec,
    apply_casing,
)

_ALIGN_MAP = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}


# ---------------------------------------------------------------------------
# Live Theme Machinery (Studio)
# ---------------------------------------------------------------------------
# The original module-level names BRAND_ORANGE / BRAND_BLUE / HEX_ORANGE / HEX_BLUE /
# HEX_SOFT_* now mean "PRIMARY" and "SECONDARY" colours. apply_theme() rebinds them
# (plus STYLE_SPECS and the Pillow backdrop colours) so every existing builder function
# picks up a new palette without any change to its own code.
_BUILD_LOCK = threading.RLock()
# zlib level for the generated PNG backdrops. 6 (PIL's default) for real DOCX builds; the live preview path
# lowers it temporarily (inside _BUILD_LOCK) because it only needs to decode the PNG again straight away.
_PNG_LEVEL = 6


def _backdrop_stamp(style: str = "") -> str:
    """Theme (+ cover style) signature embedded in every generated backdrop file name.

    A backdrop PNG can therefore never be confused with one made for another palette: even a leftover orange/blue
    file in the work folder has a different name and is never picked up for a new theme.
    """
    return f"{_ACTIVE_THEME.primary}{_ACTIVE_THEME.secondary}" + (f"_{style}" if style else "")


_BACKDROP_GLOBS = ("_cover_backdrop*.png", "_chapter_cover_*.png", "_toc_backdrop*.png")


def _purge_stale_backdrops(work_dir: Path) -> None:
    """Remove generated backdrops left behind by earlier builds (they are regenerated for every build)."""
    for pattern in _BACKDROP_GLOBS:
        for stale in work_dir.glob(pattern):
            try:
                stale.unlink()
            except OSError:
                pass
_BASE_STYLE_SPECS = dict(STYLE_SPECS)
_ACTIVE_THEME: Theme = DEFAULT_THEME


def apply_theme(theme: Theme) -> None:
    """Rebind the module-level palette to `theme` (called under _BUILD_LOCK)."""
    global BRAND_ORANGE, BRAND_BLUE, HEX_ORANGE, HEX_BLUE, HEX_SOFT_ORANGE, HEX_SOFT_BLUE
    global STYLE_SPECS, _ACTIVE_THEME
    _ACTIVE_THEME = theme
    BRAND_ORANGE = RGBColor(*theme.rgb("primary"))
    BRAND_BLUE = RGBColor(*theme.rgb("secondary"))
    HEX_ORANGE = theme.primary
    HEX_BLUE = theme.secondary
    HEX_SOFT_ORANGE = theme.soft_primary
    HEX_SOFT_BLUE = theme.soft_secondary
    colour_map = {_cfg.BRAND_ORANGE: BRAND_ORANGE, _cfg.BRAND_BLUE: BRAND_BLUE}
    STYLE_SPECS = {
        key: _dc_replace(spec, color=colour_map.get(spec.color, spec.color))
        for key, spec in _BASE_STYLE_SPECS.items()
    }


def theme_from_document(structured: StructuredDocument) -> Theme:
    return make_theme(
        getattr(structured, "theme_primary", None),
        getattr(structured, "theme_secondary", None),
    )


def _apply_color_override(paragraph, hex_color: Optional[str]) -> None:
    """Apply a per-block text colour override (set by Quick-Edit / Copilot)."""
    if not hex_color:
        return
    clean = normalize_hex(hex_color, "")
    if len(clean) != 6:
        return
    rgb = RGBColor.from_string(clean)
    for run in paragraph.runs:
        run.font.color.rgb = rgb


# ---------------------------------------------------------------------------
# Low-level OOXML Helpers
# ---------------------------------------------------------------------------
def _set_cell_shading(cell, hex_color: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for existing in tc_pr.findall(qn("w:shd")):
        tc_pr.remove(existing)
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{hex_color}"/>')
    tc_pr.append(shd)


def _set_cell_margins(
    cell,
    top: int = TABLE_CELL_PADDING_DXA,
    bottom: int = TABLE_CELL_PADDING_DXA,
    left: int = TABLE_CELL_PADDING_DXA,
    right: int = TABLE_CELL_PADDING_DXA,
) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for existing in tc_pr.findall(qn("w:tcMar")):
        tc_pr.remove(existing)
    tc_mar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        f"</w:tcMar>"
    )
    tc_pr.append(tc_mar)


def _set_cell_borders(
    cell,
    top: Optional[tuple[str, int, str]] = None,
    bottom: Optional[tuple[str, int, str]] = None,
    left: Optional[tuple[str, int, str]] = None,
    right: Optional[tuple[str, int, str]] = None,
) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for existing in tc_pr.findall(qn("w:tcBorders")):
        tc_pr.remove(existing)

    def _side(tag: str, spec: Optional[tuple[str, int, str]]) -> str:
        if spec is None:
            return f'<w:{tag} w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        val, sz, color = spec
        return f'<w:{tag} w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'

    xml = (
        f'<w:tcBorders {nsdecls("w")}>'
        + _side("top", top)
        + _side("left", left)
        + _side("bottom", bottom)
        + _side("right", right)
        + "</w:tcBorders>"
    )
    tc_pr.append(parse_xml(xml))


def _set_table_borders_none(table, bottom: Optional[tuple[str, int, str]] = None) -> None:
    tbl_pr = table._tbl.tblPr
    for existing in tbl_pr.findall(qn("w:tblBorders")):
        tbl_pr.remove(existing)
    if bottom is not None:
        b_val, b_sz, b_col = bottom
        bottom_xml = f'<w:bottom w:val="{b_val}" w:sz="{b_sz}" w:space="0" w:color="{b_col}"/>'
    else:
        bottom_xml = '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        + bottom_xml
        + '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        "</w:tblBorders>"
    )
    tbl_pr.append(borders)


def _set_table_cell_margins_zero(table) -> None:
    """Zero table-level default cell margins so full-bleed tables never shift left."""
    tbl_pr = table._tbl.tblPr
    for existing in tbl_pr.findall(qn("w:tblCellMar")):
        tbl_pr.remove(existing)
    tbl_pr.append(
        parse_xml(
            f'<w:tblCellMar {nsdecls("w")}>'
            '<w:top w:w="0" w:type="dxa"/>'
            '<w:left w:w="0" w:type="dxa"/>'
            '<w:bottom w:w="0" w:type="dxa"/>'
            '<w:right w:w="0" w:type="dxa"/>'
            "</w:tblCellMar>"
        )
    )


def _set_table_grid_and_bleed(
    table,
    col_widths_dxa: list[int],
    negative_indent_dxa: int = 0,
) -> None:
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    total_w = sum(col_widths_dxa)

    for tag in ("w:tblW", "w:tblInd", "w:tblLayout"):
        for existing in tbl_pr.findall(qn(tag)):
            tbl_pr.remove(existing)

    tbl_pr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{total_w}" w:type="dxa"/>'))
    if negative_indent_dxa != 0:
        tbl_pr.append(parse_xml(f'<w:tblInd {nsdecls("w")} w:w="{negative_indent_dxa}" w:type="dxa"/>'))
    tbl_pr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))

    tbl_grid = tbl.find(qn("w:tblGrid"))
    if tbl_grid is not None:
        tbl.remove(tbl_grid)
    new_grid = OxmlElement("w:tblGrid")
    for w_dxa in col_widths_dxa:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(w_dxa))
        new_grid.append(gc)
    tbl_pr.addnext(new_grid)

    for tr in tbl.findall(qn("w:tr")):
        for idx, tc in enumerate(tr.findall(qn("w:tc"))):
            if idx < len(col_widths_dxa):
                tc_pr = tc.get_or_add_tcPr()
                for existing in tc_pr.findall(qn("w:tcW")):
                    tc_pr.remove(existing)
                tc_pr.append(
                    parse_xml(f'<w:tcW {nsdecls("w")} w:w="{col_widths_dxa[idx]}" w:type="dxa"/>')
                )


def _set_row_height(row, height_dxa: int, exact: bool = True) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    for existing in tr_pr.findall(qn("w:trHeight")):
        tr_pr.remove(existing)
    rule = "exact" if exact else "atLeast"
    tr_pr.append(
        parse_xml(f'<w:trHeight {nsdecls("w")} w:val="{height_dxa}" w:hRule="{rule}"/>')
    )


def _enable_row_cant_split(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    if tr_pr.find(qn("w:cantSplit")) is None:
        tr_pr.append(OxmlElement("w:cantSplit"))


def _enable_row_tbl_header(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    if tr_pr.find(qn("w:tblHeader")) is None:
        tr_pr.append(OxmlElement("w:tblHeader"))


def _enable_auto_update_fields(doc: Document) -> None:
    """Ensure Word refreshes dynamic PAGE fields automatically when opening or exporting."""
    settings = doc.settings.element
    if settings.find(qn("w:updateFields")) is None:
        settings.append(parse_xml(f'<w:updateFields {nsdecls("w")} w:val="true"/>'))


def _append_page_field(paragraph, font_name: str, size_pt: float, bold: bool, color: RGBColor) -> None:
    """Insert an authentic Word XML PAGE field into a paragraph."""
    def _styled_run():
        r = paragraph.add_run()
        r.font.name = font_name
        r.font.size = Pt(size_pt)
        r.font.bold = bold
        r.font.color.rgb = color
        return r

    r_begin = _styled_run()
    r_begin._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>'))

    r_instr = _styled_run()
    r_instr._r.append(parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE </w:instrText>'))

    r_sep = _styled_run()
    r_sep._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>'))

    r_val = _styled_run()
    r_val.text = "1"

    r_end = _styled_run()
    r_end._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))


def _apply_run_spec(run, spec: TextStyleSpec) -> None:
    run.font.name = spec.font_name
    run.font.size = Pt(spec.size_pt)
    run.font.bold = spec.bold
    run.font.italic = spec.italic
    run.font.color.rgb = spec.color
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    r_fonts.set(qn("w:ascii"), spec.font_name)
    r_fonts.set(qn("w:hAnsi"), spec.font_name)
    r_fonts.set(qn("w:cs"), spec.font_name)


def _add_styled_paragraph(
    container,
    text: str,
    spec_key: str,
    override_text: Optional[str] = None,
) -> object:
    """Create a paragraph styled strictly per STYLE_SPECS[spec_key]."""
    spec = STYLE_SPECS[spec_key]
    p = container.add_paragraph()
    p.alignment = _ALIGN_MAP[spec.alignment]
    pf = p.paragraph_format
    pf.space_before = Pt(spec.space_before_pt)
    pf.space_after = Pt(spec.space_after_pt)
    if spec.line_spacing is not None:
        pf.line_spacing = spec.line_spacing
    pf.keep_with_next = spec.keep_with_next

    formatted_text = override_text if override_text is not None else apply_casing(text, spec.casing)
    run = p.add_run(formatted_text)
    _apply_run_spec(run, spec)
    return p


def _insert_behind_page_image(
    paragraph,
    img_path: Path,
    width_cm: float = PAGE_WIDTH_CM,
    height_cm: float = PAGE_HEIGHT_CM,
    pos_y_cm: float = 0.0,
) -> None:
    """Anchor an image behind text at exact (0, pos_y_cm) relative to the physical page."""
    run = paragraph.add_run()
    inline = run.add_picture(str(img_path), width=Cm(width_cm), height=Cm(height_cm))
    cx = int(round(width_cm * 360000))
    cy = int(round(height_cm * 360000))
    pos_y = int(round(pos_y_cm * 360000))
    doc_pr = inline._inline.find(qn("wp:docPr"))
    graphic = inline._inline.find(qn("a:graphic"))
    anchor = parse_xml(
        f'<wp:anchor {nsdecls("wp", "a", "pic", "r")} '
        f'distT="0" distB="0" distL="0" distR="0" simplePos="0" '
        f'relativeHeight="0" behindDoc="1" locked="0" layoutInCell="0" allowOverlap="1">'
        f'<wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>'
        f'<wp:positionV relativeFrom="page"><wp:posOffset>{pos_y}</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{cx}" cy="{cy}"/>'
        f'<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        f'<wp:wrapNone/>'
        f'</wp:anchor>'
    )
    if doc_pr is not None:
        anchor.append(doc_pr)
    anchor.append(parse_xml(f'<wp:cNvGraphicFramePr {nsdecls("wp")}><a:graphicFrameLocks {nsdecls("a")} noChangeAspect="1"/></wp:cNvGraphicFramePr>'))
    if graphic is not None:
        anchor.append(graphic)
    drawing = inline._inline.getparent()
    drawing.remove(inline._inline)
    drawing.append(anchor)


# ---------------------------------------------------------------------------
# Geometric Cover Art Generator (Pillow)
# ---------------------------------------------------------------------------
def _vertical_gradient(w: int, h: int, top_rgb, bottom_rgb) -> Image.Image:
    strip = Image.new("RGB", (1, h))
    px = strip.load()
    for y in range(h):
        t = y / max(h - 1, 1)
        px[0, y] = tuple(int(top_rgb[i] + (bottom_rgb[i] - top_rgb[i]) * t) for i in range(3))
    return strip.resize((w, h))


def _paste_framed_photo(canvas, path: Optional[str], cx: int, cy: int, max_w: int, max_h: int,
                        frame_rgba, radius: int = 34) -> None:
    """Paste an optional cover photo inside a rounded two-tone frame (shared by new cover styles)."""
    if not path or not Path(path).exists():
        return
    try:
        draw = ImageDraw.Draw(canvas)
        with Image.open(path) as raw:
            img = raw.convert("RGBA")
        scale = min(max_w / max(img.width, 1), max_h / max(img.height, 1))
        fw, fh = max(1, int(img.width * scale)), max(1, int(img.height * scale))
        resized = img.resize((fw, fh), Image.Resampling.LANCZOS)
        x0, y0, pad = cx - fw // 2, cy - fh // 2, 16
        draw.rounded_rectangle([x0 - pad - 8, y0 - pad - 8, x0 + fw + pad + 8, y0 + fh + pad + 8],
                               radius=radius + 6, fill=frame_rgba)
        draw.rounded_rectangle([x0 - pad, y0 - pad, x0 + fw + pad, y0 + fh + pad],
                               radius=radius, fill=(255, 255, 255, 255))
        mask = Image.new("L", (fw, fh), 0)
        ImageDraw.Draw(mask).rounded_rectangle([0, 0, fw, fh], radius=20, fill=255)
        canvas.paste(resized, (x0, y0), mask)
    except Exception:
        pass


def _logo_plate(draw: ImageDraw.ImageDraw) -> None:
    """White plate behind the (possibly dark) AISECT logo so it stays legible on any backdrop."""
    draw.rounded_rectangle([170, 176, 760, 340], radius=26, fill=(255, 255, 255, 235))


def _generate_premium_cover_png(cover_image_path: Optional[str], bg_path: Path) -> Path:
    """Dark executive gradient, glowing spotlight, concentric rings and dot-grid accents."""
    t = _ACTIVE_THEME
    w, h = 1654, 2339

    def _lum(hex_c: str) -> float:
        r, g, b = hex_to_rgb(hex_c)
        return 0.2126 * r + 0.7152 * g + 0.0722 * b

    # Base the dark gradient on whichever palette colour is darker; the other becomes the accent.
    base_hex, accent_hex = (t.secondary, t.primary) if _lum(t.secondary) <= _lum(t.primary) else (t.primary, t.secondary)
    accent = hex_to_rgb(accent_hex) + (255,)
    canvas = _vertical_gradient(
        w, h, hex_to_rgb(darken(base_hex, 0.36)), hex_to_rgb(darken(base_hex, 0.80))
    ).convert("RGBA")

    glow = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    ImageDraw.Draw(glow).ellipse([w // 2 - 640, 1250 - 640, w // 2 + 640, 1250 + 640], fill=accent[:3] + (42,))
    canvas = Image.alpha_composite(canvas, glow.filter(ImageFilter.GaussianBlur(120)))

    ov = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    od = ImageDraw.Draw(ov)
    for i, r in enumerate(range(260, 960, 110)):
        od.ellipse([w - 160 - r, 110 - r, w - 160 + r, 110 + r], outline=accent[:3] + (max(30, 120 - i * 14),), width=5)
    for gx in range(110, 600, 48):
        for gy in range(1780, 2120, 48):
            od.ellipse([gx, gy, gx + 9, gy + 9], fill=(255, 255, 255, 70))
    od.rectangle([0, 0, 26, h], fill=accent)
    od.polygon([(0, 2110), (w, 2020), (w, h), (0, h)], fill=accent)
    od.polygon([(0, 2150), (w, 2060), (w, 2078), (0, 2168)], fill=(255, 255, 255, 235))
    od.rectangle([0, h - 90, w, h], fill=hex_to_rgb(base_hex) + (255,))
    canvas = Image.alpha_composite(canvas, ov)

    _logo_plate(ImageDraw.Draw(canvas))
    _paste_framed_photo(canvas, cover_image_path, w // 2, 720, 960, 560, accent)
    canvas.convert("RGB").save(bg_path, format="PNG", compress_level=_PNG_LEVEL)
    return bg_path


def _generate_modern_cover_png(cover_image_path: Optional[str], bg_path: Path) -> Path:
    """Airy white canvas, bold diagonal colour block, ring + stripe accents, dotted texture."""
    t = _ACTIVE_THEME
    w, h = 1654, 2339
    canvas = Image.new("RGBA", (w, h), (255, 255, 255, 255))
    draw = ImageDraw.Draw(canvas)

    draw.ellipse([w - 520, -300, w + 300, 520], fill=t.rgba("soft_primary"))
    draw.ellipse([w - 400, -200, w + 180, 380], outline=t.rgba("primary"), width=10)
    draw.ellipse([-260, 520, 260, 1040], fill=t.rgba("soft_secondary"))
    for i in range(5):
        x = 200 + i * 38
        draw.line([(x, 470), (x + 260, 220)], fill=t.rgba("secondary"), width=6)

    draw.polygon([(0, 930), (w, 760), (w, h), (0, h)], fill=t.rgba("secondary"))
    draw.polygon([(0, 960), (w, 790), (w, h), (0, h)], fill=t.rgba("primary"))
    draw.polygon([(0, 930), (w, 760), (w, 790), (0, 960)], fill=(255, 255, 255, 255))

    ov = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    od = ImageDraw.Draw(ov)
    for gx in range(w - 520, w - 60, 46):
        for gy in range(1960, 2240, 46):
            od.ellipse([gx, gy, gx + 9, gy + 9], fill=(255, 255, 255, 80))
    canvas = Image.alpha_composite(canvas, ov)
    ImageDraw.Draw(canvas).rectangle([0, h - 110, w, h], fill=t.rgba("secondary"))

    _paste_framed_photo(canvas, cover_image_path, w // 2, 720, 960, 560, t.rgba("secondary"))
    canvas.convert("RGB").save(bg_path, format="PNG", compress_level=_PNG_LEVEL)
    return bg_path


def _generate_cover_backdrop_png(
    cover_image_path: Optional[str],
    out_dir: Path,
    style: str = "classic",
) -> Path:
    """Create a crisp A4 geometric cover background PNG (classic / premium / modern)."""
    out_dir.mkdir(parents=True, exist_ok=True)
    bg_path = out_dir / f"_cover_backdrop_{_backdrop_stamp(style)}.png"
    if style == "premium":
        return _generate_premium_cover_png(cover_image_path, bg_path)
    if style == "modern":
        return _generate_modern_cover_png(cover_image_path, bg_path)

    w, h = 1654, 2339  # A4 @ 200 DPI
    canvas = Image.new("RGBA", (w, h), (255, 255, 255, 255))
    draw = ImageDraw.Draw(canvas)

    orange = _ACTIVE_THEME.rgba("primary")       # #E36C0A
    deep_orange = _ACTIVE_THEME.rgba("primary_dark")
    blue = _ACTIVE_THEME.rgba("secondary")          # #124395
    soft_orange = _ACTIVE_THEME.rgba("soft_primary") # #FDF3EA
    soft_blue = _ACTIVE_THEME.rgba("soft_secondary")   # #EBF1FA
    white = (255, 255, 255, 255)

    # Top subtle architectural diagonal accent bands
    draw.rectangle([0, 0, w, 240], fill=soft_blue)
    draw.polygon([(0, 0), (w, 0), (w, 95), (0, 210)], fill=blue)
    draw.polygon([(0, 210), (w, 95), (w, 125), (0, 245)], fill=orange)

    # Subtle geometric diamond accents in upper zone
    draw.ellipse([w - 340, 140, w + 120, 600], fill=soft_orange)
    draw.ellipse([-140, 260, 240, 640], fill=soft_blue)

    # Large curved Brand Orange hero lower half (matching Reference Guide Cover)
    draw.ellipse([-280, 960, w + 460, 2600], fill=blue)
    draw.ellipse([-260, 1000, w + 420, 2640], fill=white)
    draw.ellipse([-240, 1020, w + 380, 2660], fill=orange)
    draw.polygon([(0, 1650), (w, 1380), (w, h), (0, h)], fill=deep_orange)

    # Bottom Brand Blue anchor bar
    draw.rectangle([0, h - 130, w, h], fill=blue)
    draw.rectangle([0, h - 144, w, h - 130], fill=white)

    # Optional cover image framed in a clean white-bordered rounded card in upper-middle area
    if cover_image_path and Path(cover_image_path).exists():
        try:
            with Image.open(cover_image_path) as raw_cov:
                cov = raw_cov.convert("RGBA")
                max_fw, max_fh = 940, 490
                cw, ch = cov.size
                scale = min(max_fw / max(cw, 1), max_fh / max(ch, 1))
                fit_w = max(1, int(cw * scale))
                fit_h = max(1, int(ch * scale))
                resized = cov.resize((fit_w, fit_h), Image.Resampling.LANCZOS)

                cx, cy = w // 2, 675
                pad = 16
                x0 = cx - fit_w // 2
                y0 = cy - fit_h // 2

                # Outer Brand Blue & White geometric frame
                draw.rounded_rectangle(
                    [x0 - pad - 8, y0 - pad - 8, x0 + fit_w + pad + 8, y0 + fit_h + pad + 8],
                    radius=34,
                    fill=blue,
                )
                draw.rounded_rectangle(
                    [x0 - pad, y0 - pad, x0 + fit_w + pad, y0 + fit_h + pad],
                    radius=28,
                    fill=white,
                )

                mask = Image.new("L", (fit_w, fit_h), 0)
                ImageDraw.Draw(mask).rounded_rectangle([0, 0, fit_w, fit_h], radius=20, fill=255)
                canvas.paste(resized, (x0, y0), mask)
        except Exception:
            pass

    canvas.convert("RGB").save(bg_path, format="PNG", compress_level=_PNG_LEVEL)
    return bg_path


def _generate_chapter_cover_png(
    chapter_number: int,
    preview_image_path: Optional[str],
    out_dir: Path,
) -> Path:
    """Create a designer A4 geometric Chapter Cover PNG matching the Front Cover & Reference Guide."""
    out_dir.mkdir(parents=True, exist_ok=True)
    bg_path = out_dir / f"_chapter_cover_{chapter_number:02d}_{_backdrop_stamp()}.png"

    w, h = 1654, 2339  # A4 @ 200 DPI
    canvas = Image.new("RGBA", (w, h), (247, 249, 252, 255))
    draw = ImageDraw.Draw(canvas)

    orange = _ACTIVE_THEME.rgba("primary")        # #E36C0A
    deep_orange = _ACTIVE_THEME.rgba("primary_dark")
    blue = _ACTIVE_THEME.rgba("secondary")           # #124395
    soft_blue = _ACTIVE_THEME.rgba("soft_secondary")    # #E8EFFA
    soft_orange = _ACTIVE_THEME.rgba("soft_primary")  # #FDF3EA
    white = (255, 255, 255, 255)

    # Subtle geometric upper canvas (hexagonal/diamond & circular motifs matching Reference Guide)
    draw.rectangle([0, 0, w, 24], fill=blue)
    draw.ellipse([-160, 80, 320, 560], fill=soft_blue)
    draw.ellipse([w - 380, -120, w + 160, 420], fill=soft_orange)
    draw.polygon([(1180, 120), (1440, 260), (1440, 540), (1180, 680), (920, 540), (920, 260)], fill=soft_blue)

    # Top-left AISECT Learn logo pill (official high-res asset)
    from PIL import ImageFont

    if LOGO_PATH.exists():
        try:
            with Image.open(LOGO_PATH) as logo_im:
                lg = logo_im.convert("RGBA")
                target_lh = 115
                lw = max(1, int(lg.width * (target_lh / max(lg.height, 1))))
                lg_resized = lg.resize((lw, target_lh), Image.Resampling.LANCZOS)
                canvas.paste(lg_resized, (110, 85), lg_resized)
        except Exception:
            pass

    # Upper-left bold stylized Chapter Numeral ("1", "2", "3", ...) in Brand Blue, cross-platform safe
    num_str = f"{chapter_number}"
    font_size = 440 if len(num_str) == 1 else (340 if len(num_str) == 2 else 260)
    font_loaded = None
    for fpath in (
        # Windows
        r"C:\Windows\Fonts\timesbd.ttf",
        r"C:\Windows\Fonts\ariblk.ttf",
        r"C:\Windows\Fonts\arialbd.ttf",
        r"C:\Windows\Fonts\segoeuib.ttf",
        # Linux / Streamlit Cloud / Docker
        "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSerif-Bold.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
        "/usr/share/fonts/truetype/freefont/FreeSerifBold.ttf",
        "/usr/share/fonts/truetype/freefont/FreeSansBold.ttf",
        # macOS
        "/System/Library/Fonts/Supplemental/Times New Roman Bold.ttf",
        "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
        # Bundled / fontconfig bare names
        "DejaVuSerif-Bold.ttf",
        "DejaVuSans-Bold.ttf",
    ):
        try:
            font_loaded = ImageFont.truetype(fpath, font_size)
            break
        except Exception:
            continue
    if font_loaded is None:
        try:
            font_loaded = ImageFont.load_default(size=font_size)
        except TypeError:
            font_loaded = ImageFont.load_default()

    # Accent vertical bar on the left of the white upper section (y = 380..760)
    bar_x0, bar_y0, bar_x1, bar_y1 = 140, 380, 162, 760
    draw.rounded_rectangle([bar_x0, bar_y0, bar_x1, bar_y1], radius=9, fill=orange)

    # Vertically center the Chapter Numeral right beside the orange bar with clear clearance from logo & right emblem
    bbox = draw.textbbox((0, 0), num_str, font=font_loaded)
    glyph_h = bbox[3] - bbox[1]
    bar_cy = (bar_y0 + bar_y1) // 2
    num_x = bar_x1 + 36 - bbox[0]
    num_y = bar_cy - (glyph_h // 2) - bbox[1]

    # Subtle shadow + crisp Brand Blue numeral
    draw.text((num_x + 10, num_y + 10), num_str, font=font_loaded, fill=_ACTIVE_THEME.tint("secondary", 0.85))
    draw.text((num_x, num_y), num_str, font=font_loaded, fill=blue)

    # Upper-right framed preview visual (from chapter's first high-res graphic) or geometric emblem
    cx, cy = 1160, 535
    if preview_image_path and Path(preview_image_path).exists():
        try:
            with Image.open(preview_image_path) as raw_prev:
                pv = raw_prev.convert("RGBA")
                max_fw, max_fh = 620, 420
                scale = min(max_fw / max(pv.width, 1), max_fh / max(pv.height, 1))
                fit_w = max(1, int(pv.width * scale))
                fit_h = max(1, int(pv.height * scale))
                resized = pv.resize((fit_w, fit_h), Image.Resampling.LANCZOS)

                pad = 16
                x0 = cx - fit_w // 2
                y0 = cy - fit_h // 2
                draw.rounded_rectangle(
                    [x0 - pad - 8, y0 - pad - 8, x0 + fit_w + pad + 8, y0 + fit_h + pad + 8],
                    radius=32,
                    fill=blue,
                )
                draw.rounded_rectangle(
                    [x0 - pad, y0 - pad, x0 + fit_w + pad, y0 + fit_h + pad],
                    radius=26,
                    fill=white,
                )
                mask = Image.new("L", (fit_w, fit_h), 0)
                ImageDraw.Draw(mask).rounded_rectangle([0, 0, fit_w, fit_h], radius=18, fill=255)
                canvas.paste(resized, (x0, y0), mask)
        except Exception:
            pass
    else:
        # Clean geometric AISECT emblem when a chapter has no high-res image
        draw.ellipse([cx - 200, cy - 200, cx + 200, cy + 200], fill=blue)
        draw.ellipse([cx - 180, cy - 180, cx + 180, cy + 180], fill=white)
        draw.ellipse([cx - 140, cy - 140, cx + 140, cy + 140], fill=orange)

    # Sweeping Brand Blue + White + Brand Orange curved hero lower section (generous height for long titles)
    draw.ellipse([-320, 860, w + 480, 2660], fill=blue)
    draw.ellipse([-300, 895, w + 450, 2700], fill=white)
    draw.ellipse([-280, 920, w + 420, 2730], fill=orange)
    draw.polygon([(0, 1700), (w, 1410), (w, h), (0, h)], fill=deep_orange)

    # Bottom Brand Blue anchor bar
    draw.rectangle([0, h - 105, w, h], fill=blue)
    draw.rectangle([0, h - 117, w, h - 105], fill=white)

    canvas.convert("RGB").save(bg_path, format="PNG", compress_level=_PNG_LEVEL)
    return bg_path


def _generate_toc_backdrop_png(out_dir: Path) -> Path:
    """Create a light, tasteful geometric page backdrop for the Table of Contents."""
    out_dir.mkdir(parents=True, exist_ok=True)
    bg_path = out_dir / f"_toc_backdrop_{_backdrop_stamp()}.png"
    w, h = 1654, 2339
    canvas = Image.new("RGB", (w, h), (255, 255, 255))
    draw = ImageDraw.Draw(canvas)

    # Very subtle corner geometric ribbons so TOC table remains crisp and high-contrast
    draw.polygon([(0, 0), (420, 0), (0, 260)], fill=_ACTIVE_THEME.rgb("soft_secondary"))
    draw.polygon([(w, 0), (w - 360, 0), (w, 220)], fill=_ACTIVE_THEME.rgb("soft_primary"))
    draw.ellipse([w - 280, h - 380, w + 160, h + 60], fill=_ACTIVE_THEME.rgb("soft_secondary"))
    draw.ellipse([-140, h - 320, 240, h + 60], fill=_ACTIVE_THEME.rgb("soft_primary"))
    canvas.save(bg_path, format="PNG", compress_level=_PNG_LEVEL)
    return bg_path


# ---------------------------------------------------------------------------
# Running Header & Footer Setup
# ---------------------------------------------------------------------------
def _configure_headers_and_footers(doc: Document, subject_title: str) -> None:
    section = doc.sections[0]
    section.page_width = Cm(PAGE_WIDTH_CM)
    section.page_height = Cm(PAGE_HEIGHT_CM)
    section.top_margin = Cm(MARGIN_TOP_CM)
    section.bottom_margin = Cm(MARGIN_BOTTOM_CM)
    section.left_margin = Cm(MARGIN_LEFT_CM)
    section.right_margin = Cm(MARGIN_RIGHT_CM)
    section.header_distance = Cm(HEADER_DISTANCE_CM)
    section.footer_distance = Cm(FOOTER_DISTANCE_CM)
    section.different_first_page_header_footer = True

    # Ensure blank first-page header/footer (Cover Page)
    for hf in (section.first_page_header, section.first_page_footer):
        hf.is_linked_to_previous = False
        if hf.paragraphs:
            hf.paragraphs[0].text = ""

    # Running Header (Content Pages): 21.0 cm edge-to-edge 1x2 table, 1.0 cm height, #E36C0A + 0.15 cm #124395 bottom border
    header = section.header
    header.is_linked_to_previous = False
    if header.paragraphs:
        first_hp = header.paragraphs[0]
        first_hp.paragraph_format.space_before = Pt(0)
        first_hp.paragraph_format.space_after = Pt(0)
        first_hp.paragraph_format.line_spacing = Pt(1)
        # Remove empty top paragraph after inserting table cleanly below
    hdr_col_left = round(PAGE_WIDTH_DXA * 0.36)
    hdr_col_right = PAGE_WIDTH_DXA - hdr_col_left
    hdr_tbl = header.add_table(rows=1, cols=2, width=Cm(PAGE_WIDTH_CM))
    hdr_tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    _set_table_borders_none(hdr_tbl, bottom=("single", HEADER_BLUE_BORDER_EIGHTHS, HEX_BLUE))
    _set_table_cell_margins_zero(hdr_tbl)
    _set_table_grid_and_bleed(hdr_tbl, [hdr_col_left, hdr_col_right], negative_indent_dxa=-MARGIN_LEFT_DXA)
    # Remove initial empty paragraph above header table so banner starts right at header_distance (0.5 cm)
    if len(header.paragraphs) > 0 and not header.paragraphs[0].text.strip():
        p_el = header.paragraphs[0]._element
        p_el.getparent().remove(p_el)

    hdr_row = hdr_tbl.rows[0]
    _set_row_height(hdr_row, HEADER_BANNER_HEIGHT_DXA, exact=True)
    left_cell, right_cell = hdr_row.cells[0], hdr_row.cells[1]

    for cell in (left_cell, right_cell):
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_shading(cell, HEX_ORANGE)
        _set_cell_margins(cell, top=30, bottom=30, left=0, right=0)
        _set_cell_borders(
            cell,
            top=("single", 4, HEX_ORANGE),
            left=("single", 4, HEX_ORANGE),
            right=("single", 4, HEX_ORANGE),
            bottom=("single", HEADER_BLUE_BORDER_EIGHTHS, HEX_BLUE),
        )

    lp = left_cell.paragraphs[0]
    lp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    lp.paragraph_format.left_indent = Cm(0.6)
    lp.paragraph_format.space_before = Pt(0)
    lp.paragraph_format.space_after = Pt(0)
    header_logo = LOGO_PATH if LOGO_PATH.exists() else (_cfg.ASSETS_DIR / "aisect_learn_logo_clean.png")
    if header_logo.exists():
        lp.add_run().add_picture(str(header_logo), height=Cm(HEADER_LOGO_HEIGHT_CM))
    else:
        lr = lp.add_run("AISECT Learn")
        lr.font.name = HEADER_TITLE_FONT
        lr.font.size = Pt(12)
        lr.font.bold = True
        lr.font.color.rgb = BRAND_WHITE

    rp = right_cell.paragraphs[0]
    rp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rp.paragraph_format.right_indent = Cm(0.6)
    rp.paragraph_format.space_before = Pt(0)
    rp.paragraph_format.space_after = Pt(0)
    rr = rp.add_run(apply_casing(subject_title, "upper"))
    rr.font.name = HEADER_TITLE_FONT
    rr.font.size = Pt(HEADER_TITLE_SIZE_PT)
    rr.font.bold = True
    rr.font.color.rgb = BRAND_WHITE

    # Running Footer (Content Pages): 21.0 cm edge-to-edge 1x2 table, 1.0 cm height, #E36C0A
    footer = section.footer
    footer.is_linked_to_previous = False
    ftr_col_left = round(PAGE_WIDTH_DXA * 0.76)
    ftr_col_right = PAGE_WIDTH_DXA - ftr_col_left
    ftr_tbl = footer.add_table(rows=1, cols=2, width=Cm(PAGE_WIDTH_CM))
    ftr_tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    _set_table_borders_none(ftr_tbl)
    _set_table_cell_margins_zero(ftr_tbl)
    _set_table_grid_and_bleed(ftr_tbl, [ftr_col_left, ftr_col_right], negative_indent_dxa=-MARGIN_LEFT_DXA)
    if len(footer.paragraphs) > 0 and not footer.paragraphs[0].text.strip():
        p_el = footer.paragraphs[0]._element
        p_el.getparent().remove(p_el)

    ftr_row = ftr_tbl.rows[0]
    _set_row_height(ftr_row, FOOTER_BANNER_HEIGHT_DXA, exact=True)
    fl_cell, fr_cell = ftr_row.cells[0], ftr_row.cells[1]

    for cell in (fl_cell, fr_cell):
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_shading(cell, HEX_ORANGE)
        _set_cell_margins(cell, top=30, bottom=30, left=0, right=0)
        _set_cell_borders(
            cell,
            top=("single", 4, HEX_ORANGE),
            bottom=("single", 4, HEX_ORANGE),
            left=("single", 4, HEX_ORANGE),
            right=("single", 4, HEX_ORANGE),
        )

    flp = fl_cell.paragraphs[0]
    flp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    flp.paragraph_format.left_indent = Cm(0.6)
    flp.paragraph_format.space_before = Pt(0)
    flp.paragraph_format.space_after = Pt(0)
    flr = flp.add_run(f"AISECT Learn  |  Better Education, Better Careers  |  {apply_casing(subject_title, 'title')}")
    flr.font.name = FOOTER_TEXT_FONT
    flr.font.size = Pt(FOOTER_TEXT_SIZE_PT)
    flr.font.color.rgb = BRAND_WHITE

    frp = fr_cell.paragraphs[0]
    frp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    frp.paragraph_format.right_indent = Cm(0.6)
    frp.paragraph_format.space_before = Pt(0)
    frp.paragraph_format.space_after = Pt(0)
    lbl_r = frp.add_run("Page ")
    lbl_r.font.name = FOOTER_TEXT_FONT
    lbl_r.font.size = Pt(FOOTER_PAGE_NUM_SIZE_PT)
    lbl_r.font.bold = True
    lbl_r.font.color.rgb = BRAND_WHITE
    _append_page_field(frp, FOOTER_TEXT_FONT, FOOTER_PAGE_NUM_SIZE_PT, True, BRAND_WHITE)


# ---------------------------------------------------------------------------
# Cover Page, TOC Page & Chapter Separator Builders
# ---------------------------------------------------------------------------
def _build_cover_page(
    doc: Document,
    subject_title: str,
    cover_image_path: Optional[str],
    work_dir: Path,
    cover_style: str = "classic",
) -> None:
    bg_png = _generate_cover_backdrop_png(cover_image_path, work_dir, cover_style)

    # Top bar with official AISECT Learn logo + full-page cover backdrop anchored behind text
    p_top = doc.add_paragraph()
    p_top.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_top.paragraph_format.space_before = Pt(0)
    p_top.paragraph_format.space_after = Pt(12)
    _insert_behind_page_image(p_top, bg_png)
    if LOGO_PATH.exists():
        p_top.add_run().add_picture(str(LOGO_PATH), height=Cm(1.45))
    else:
        r_brand = p_top.add_run("AISECT Learn")
        r_brand.font.name = "Times New Roman"
        r_brand.font.size = Pt(20)
        r_brand.font.bold = True
        r_brand.font.color.rgb = BRAND_BLUE if cover_style in ("modern", "premium") else BRAND_WHITE

    # Spacer pushing the entire hero text block safely downward into the solid orange lower section
    # (>= 45px clear padding below the blue/white curve for short & long titles, with or without cover photo)
    title_len = len((subject_title or "").strip())
    if title_len > 65:
        spacer_pts = 300
    elif title_len > 42:
        spacer_pts = 312
    else:
        spacer_pts = 328
    p_spacer = doc.add_paragraph()
    p_spacer.paragraph_format.space_before = Pt(spacer_pts)
    p_spacer.paragraph_format.space_after = Pt(0)
    p_spacer.paragraph_format.line_spacing = Pt(1)

    # Hero Subject Title: Times New Roman, Bold, UPPERCASE, White, Center (steps down gently for ultra-long titles)
    p_label = doc.add_paragraph()
    p_label.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_label.paragraph_format.space_before = Pt(0)
    p_label.paragraph_format.space_after = Pt(6)
    r_lbl = p_label.add_run("PARTICIPANT'S COURSE GUIDE")
    r_lbl.font.name = "Times New Roman"
    r_lbl.font.size = Pt(14)
    r_lbl.font.bold = True
    r_lbl.font.color.rgb = BRAND_WHITE

    # Subtle centered white accent divider line
    p_div = doc.add_paragraph()
    p_div.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_div.paragraph_format.space_before = Pt(0)
    p_div.paragraph_format.space_after = Pt(10)
    p_div.paragraph_format.line_spacing = Pt(10)
    r_div = p_div.add_run("───────────────")
    r_div.font.name = "Times New Roman"
    r_div.font.size = Pt(11)
    r_div.font.bold = True
    r_div.font.color.rgb = BRAND_WHITE

    p_title = _add_styled_paragraph(doc, subject_title, "cover_title")
    if title_len > 70:
        for run in p_title.runs:
            run.font.size = Pt(28)
    elif title_len > 48:
        for run in p_title.runs:
            run.font.size = Pt(32)

    # Bottom subtitle safely inside solid orange area above bottom blue bar (no trailing blank page break)
    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_before = Pt(24 if title_len > 48 else 32)
    p_sub.paragraph_format.space_after = Pt(0)
    r_sub = p_sub.add_run("Self-Learning Course Material | Flip-Book Edition")
    r_sub.font.name = "Times New Roman"
    r_sub.font.size = Pt(16)
    r_sub.font.bold = True
    r_sub.font.color.rgb = BRAND_WHITE


def _build_toc_page(
    doc: Document,
    structured: StructuredDocument,
    work_dir: Path,
) -> None:
    toc_bg = _generate_toc_backdrop_png(work_dir)
    total_h1 = sum(1 for ch in structured.chapters for b in ch.blocks if b.block_type == "h1")

    # Subtle geometric backdrop placed strictly between running header and footer.
    # Start TOC via page_break_before instead of a trailing cover break to eliminate blank overflow pages.
    p_hdr = _add_styled_paragraph(doc, "TABLE OF CONTENTS", "toc_heading")
    p_hdr.paragraph_format.page_break_before = True
    p_hdr.paragraph_format.space_before = Pt(2)
    p_hdr.paragraph_format.space_after = Pt(4)
    _insert_behind_page_image(
        p_hdr,
        toc_bg,
        width_cm=PAGE_WIDTH_CM,
        height_cm=PAGE_HEIGHT_CM - 3.6,
        pos_y_cm=1.8,
    )

    # Attractive summary badge strip under TABLE OF CONTENTS
    badge_tbl = doc.add_table(rows=1, cols=1)
    badge_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_grid_and_bleed(badge_tbl, [CONTENT_WIDTH_DXA])
    _enable_row_cant_split(badge_tbl.rows[0])
    b_cell = badge_tbl.rows[0].cells[0]
    b_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    _set_cell_shading(b_cell, HEX_SOFT_BLUE)
    _set_cell_margins(b_cell, top=70, bottom=70, left=140, right=140)
    _set_cell_borders(
        b_cell,
        top=("single", 8, HEX_ORANGE),
        bottom=("single", 12, HEX_BLUE),
        left=("single", 24, HEX_ORANGE),
        right=("single", 24, HEX_BLUE),
    )
    bp = b_cell.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    r_subj = bp.add_run(f"{apply_casing(structured.subject_title, 'upper')}   •   ")
    r_subj.font.name = "Times New Roman"
    r_subj.font.size = Pt(12)
    r_subj.font.bold = True
    r_subj.font.color.rgb = BRAND_BLUE
    r_meta = bp.add_run(f"{len(structured.chapters)} Chapters  |  {total_h1} Key Topics")
    r_meta.font.name = "Times New Roman"
    r_meta.font.size = Pt(11.5)
    r_meta.font.bold = True
    r_meta.font.color.rgb = BRAND_ORANGE

    p_gap = doc.add_paragraph()
    p_gap.paragraph_format.space_before = Pt(0)
    p_gap.paragraph_format.space_after = Pt(8)

    col_sno_dxa = round(2.6 * CM_TO_DXA)
    col_topic_dxa = CONTENT_WIDTH_DXA - col_sno_dxa

    tbl = doc.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_grid_and_bleed(tbl, [col_sno_dxa, col_topic_dxa], negative_indent_dxa=0)

    # Header Row (Brand Orange, White Bold text)
    hdr_row = tbl.rows[0]
    _enable_row_tbl_header(hdr_row)
    _enable_row_cant_split(hdr_row)
    for idx, label in enumerate(("S.No.", "TOPIC")):
        cell = hdr_row.cells[idx]
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_shading(cell, HEX_ORANGE)
        _set_cell_margins(cell, top=100, bottom=100, left=130, right=130)
        _set_cell_borders(
            cell,
            top=("single", 8, HEX_ORANGE),
            bottom=("single", 18, HEX_BLUE),
            left=("single", 6, HEX_ORANGE),
            right=("single", 6, HEX_ORANGE),
        )
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if idx == 0 else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(label)
        r.font.name = "Times New Roman"
        r.font.size = Pt(13.5)
        r.font.bold = True
        r.font.color.rgb = BRAND_WHITE

    # Populate Chapters (solid Blue badge S.No. + Soft Blue Topic) + 1.1 Headings (alternating Soft Orange/White)
    topic_row_idx = 0
    for ch in structured.chapters:
        row = tbl.add_row()
        _enable_row_cant_split(row)
        c0, c1 = row.cells[0], row.cells[1]

        c0.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_shading(c0, HEX_BLUE)
        _set_cell_margins(c0, top=85, bottom=85, left=100, right=100)
        _set_cell_borders(
            c0,
            top=("single", 8, HEX_WHITE),
            bottom=("single", 8, HEX_BLUE),
            left=("single", 6, HEX_BLUE),
            right=("single", 6, HEX_ORANGE),
        )
        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p0.paragraph_format.space_before = Pt(0)
        p0.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(f"CHAPTER {ch.chapter_number:02d}")
        r0.font.name = "Times New Roman"
        r0.font.size = Pt(11.5)
        r0.font.bold = True
        r0.font.color.rgb = BRAND_WHITE

        c1.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_shading(c1, HEX_SOFT_BLUE)
        _set_cell_margins(c1, top=85, bottom=85, left=140, right=120)
        _set_cell_borders(
            c1,
            top=("single", 8, HEX_BLUE),
            bottom=("single", 8, HEX_BLUE),
            left=("single", 12, HEX_ORANGE),
            right=("single", 6, HEX_SOFT_BLUE),
        )
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p1.paragraph_format.space_before = Pt(0)
        p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run(apply_casing(ch.chapter_title, "upper"))
        r1.font.name = "Times New Roman"
        r1.font.size = Pt(12)
        r1.font.bold = True
        r1.font.color.rgb = BRAND_BLUE

        for blk in ch.blocks:
            if blk.block_type != "h1":
                continue
            topic_row_idx += 1
            fill_hex = HEX_SOFT_ORANGE if (topic_row_idx % 2 == 1) else HEX_WHITE
            h_row = tbl.add_row()
            _enable_row_cant_split(h_row)
            hc0, hc1 = h_row.cells[0], h_row.cells[1]
            for idx_c, cell in enumerate((hc0, hc1)):
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                _set_cell_shading(cell, fill_hex)
                _set_cell_margins(cell, top=55, bottom=55, left=120, right=120)
                _set_cell_borders(
                    cell,
                    top=("single", 4, HEX_BORDER_GRAY),
                    bottom=("single", 4, HEX_BORDER_GRAY),
                    left=("single", 12, HEX_ORANGE) if idx_c == 0 else None,
                    right=None,
                )
            num_str = blk.numbering or ""
            title_str = blk.text[len(num_str):].strip() if num_str and blk.text.startswith(num_str) else blk.text

            hp0 = hc0.paragraphs[0]
            hp0.alignment = WD_ALIGN_PARAGRAPH.CENTER
            hp0.paragraph_format.space_before = Pt(0)
            hp0.paragraph_format.space_after = Pt(0)
            hr0 = hp0.add_run(num_str)
            hr0.font.name = "Times New Roman"
            hr0.font.size = Pt(11)
            hr0.font.bold = True
            hr0.font.color.rgb = BRAND_ORANGE

            hp1 = hc1.paragraphs[0]
            hp1.alignment = WD_ALIGN_PARAGRAPH.LEFT
            hp1.paragraph_format.space_before = Pt(0)
            hp1.paragraph_format.space_after = Pt(0)
            hr1 = hp1.add_run(title_str)
            hr1.font.name = "Times New Roman"
            hr1.font.size = Pt(11.5)
            hr1.font.color.rgb = BRAND_BLACK


def _build_chapter_separator_page(
    doc: Document,
    chapter_number: int,
    chapter_title: str,
    preview_image_path: Optional[str],
    work_dir: Path,
) -> None:
    """Designer geometric Chapter Cover page matching the Front Cover & Reference Guide."""
    chap_bg = _generate_chapter_cover_png(chapter_number, preview_image_path, work_dir)

    # Top minimal paragraph with page_break_before (avoids blank overflow pages after full tables!)
    p_bg = doc.add_paragraph()
    p_bg.paragraph_format.page_break_before = True
    p_bg.paragraph_format.space_before = Pt(0)
    p_bg.paragraph_format.space_after = Pt(0)
    p_bg.paragraph_format.line_spacing = Pt(1)
    _insert_behind_page_image(p_bg, chap_bg)

    # Push editable chapter title block cleanly into the curved Brand Orange lower half (safe clearance below blue curve)
    p_push = doc.add_paragraph()
    p_push.paragraph_format.space_before = Pt(290)
    p_push.paragraph_format.space_after = Pt(0)
    p_push.paragraph_format.line_spacing = Pt(1)

    # Transparent vAlign="center" container keeps short and multi-line titles vertically centered inside the orange wave
    sep_tbl = doc.add_table(rows=1, cols=1)
    sep_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders_none(sep_tbl)
    _set_table_cell_margins_zero(sep_tbl)
    _set_table_grid_and_bleed(sep_tbl, [CONTENT_WIDTH_DXA])
    sep_row = sep_tbl.rows[0]
    _set_row_height(sep_row, round(10.0 * CM_TO_DXA), exact=False)
    _enable_row_cant_split(sep_row)

    cell = sep_row.cells[0]
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    _set_cell_margins(cell, top=40, bottom=40, left=80, right=80)
    _set_cell_borders(cell)

    spec = STYLE_SPECS["chapter_separator"]
    p_num = cell.paragraphs[0]
    p_num.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_num.paragraph_format.space_before = Pt(0)
    p_num.paragraph_format.space_after = Pt(10)
    r_num = p_num.add_run(f"CHAPTER {chapter_number}")
    _apply_run_spec(r_num, spec)

    p_title = cell.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(0)
    r_title = p_title.add_run(apply_casing(chapter_title, "upper"))
    _apply_run_spec(r_title, spec)
    title_len = len(chapter_title or "")
    if title_len > 90:
        r_title.font.size = Pt(24)
    elif title_len > 55:
        r_title.font.size = Pt(28)


# ---------------------------------------------------------------------------
# Pedagogical Callout Boxes, Lists, Images & Tables
# ---------------------------------------------------------------------------
def _build_learning_objectives_box(doc: Document, chapter: StructuredChapter) -> None:
    """Render the Chapter Title Header + Learning Objectives styled callout box on the chapter's first content page."""
    # Start chapter body cleanly on a new page AFTER the chapter cover in BOTH MS Word and LibreOffice Writer
    # (Putting page_break_before inside a table cell is ignored by LibreOffice, causing duplicate banners on the cover!)
    p_break = doc.add_paragraph()
    p_break.paragraph_format.page_break_before = True
    p_break.paragraph_format.space_before = Pt(0)
    p_break.paragraph_format.space_after = Pt(0)
    p_break.paragraph_format.line_spacing = Pt(1)
    p_break.paragraph_format.keep_with_next = True

    banner_tbl = doc.add_table(rows=1, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_grid_and_bleed(banner_tbl, [CONTENT_WIDTH_DXA])
    _enable_row_cant_split(banner_tbl.rows[0])
    b_cell = banner_tbl.rows[0].cells[0]
    b_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    _set_cell_shading(b_cell, HEX_ORANGE)
    _set_cell_margins(b_cell, top=120, bottom=120, left=180, right=180)
    _set_cell_borders(b_cell, bottom=("single", 18, HEX_BLUE))
    bp = b_cell.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    bp.paragraph_format.keep_with_next = True
    br1 = bp.add_run(f"CHAPTER {chapter.chapter_number}: {apply_casing(chapter.chapter_title, 'upper')}")
    br1.font.name = STYLE_SPECS["chapter_separator"].font_name
    br1.font.size = Pt(18)
    br1.font.bold = True
    br1.font.color.rgb = BRAND_WHITE

    p_gap = doc.add_paragraph()
    p_gap.paragraph_format.space_before = Pt(0)
    p_gap.paragraph_format.space_after = Pt(6)

    if not chapter.learning_objectives:
        return

    # Learning Objectives Callout Box
    obj_tbl = doc.add_table(rows=1, cols=1)
    obj_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_grid_and_bleed(obj_tbl, [CONTENT_WIDTH_DXA])
    _enable_row_cant_split(obj_tbl.rows[0])
    cell = obj_tbl.rows[0].cells[0]
    _set_cell_shading(cell, HEX_SOFT_ORANGE)
    _set_cell_margins(cell, top=140, bottom=140, left=200, right=180)
    _set_cell_borders(
        cell,
        top=("single", 6, HEX_ORANGE),
        bottom=("single", 6, HEX_ORANGE),
        left=("single", 24, HEX_ORANGE),
        right=("single", 6, HEX_ORANGE),
    )

    p_hdr = cell.paragraphs[0]
    p_hdr.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_hdr.paragraph_format.space_before = Pt(0)
    p_hdr.paragraph_format.space_after = Pt(4)
    r_hdr = p_hdr.add_run("Learning Objectives")
    r_hdr.font.name = "Times New Roman"
    r_hdr.font.size = Pt(20)
    r_hdr.font.bold = True
    r_hdr.font.color.rgb = BRAND_ORANGE

    p_intro = cell.add_paragraph()
    p_intro.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_intro.paragraph_format.space_before = Pt(0)
    p_intro.paragraph_format.space_after = Pt(4)
    r_intro = p_intro.add_run("Upon completion of this chapter, you will be able to:")
    r_intro.font.name = "Times New Roman"
    r_intro.font.size = Pt(14)
    r_intro.font.italic = True
    r_intro.font.color.rgb = BRAND_BLACK

    for obj_txt in chapter.learning_objectives:
        op = cell.add_paragraph()
        op.alignment = WD_ALIGN_PARAGRAPH.LEFT
        op.paragraph_format.left_indent = Cm(LIST_LEFT_INDENT_CM)
        op.paragraph_format.first_line_indent = Cm(-0.35)
        op.paragraph_format.space_before = Pt(0)
        op.paragraph_format.space_after = Pt(3)
        op.paragraph_format.line_spacing = 1.05
        r_b = op.add_run("•  ")
        r_b.font.name = "Times New Roman"
        r_b.font.size = Pt(15)
        r_b.font.bold = True
        r_b.font.color.rgb = BRAND_ORANGE
        r_t = op.add_run(obj_txt.strip())
        r_t.font.name = "Times New Roman"
        r_t.font.size = Pt(15)
        r_t.font.color.rgb = BRAND_BLACK

    p_after = doc.add_paragraph()
    p_after.paragraph_format.space_before = Pt(0)
    p_after.paragraph_format.space_after = Pt(6)


def _add_list_paragraph(doc: Document, text: str, is_numbered: bool, list_index: int) -> None:
    spec = STYLE_SPECS["list"]
    p = doc.add_paragraph()
    p.alignment = _ALIGN_MAP[spec.alignment]
    pf = p.paragraph_format
    pf.left_indent = Cm(LIST_LEFT_INDENT_CM)
    pf.first_line_indent = Cm(-0.42 if is_numbered else -0.35)
    pf.space_before = Pt(spec.space_before_pt)
    pf.space_after = Pt(spec.space_after_pt)
    if spec.line_spacing is not None:
        pf.line_spacing = spec.line_spacing

    marker = f"{list_index}. " if is_numbered else "•  "
    r_mark = p.add_run(marker)
    _apply_run_spec(r_mark, spec)
    r_mark.font.bold = True

    r_body = p.add_run(text.strip())
    _apply_run_spec(r_body, spec)


def _add_image_or_placeholder(doc: Document, blk: ContentBlock) -> None:
    """Embed valid extracted figures cleanly; skip tiny icons (<120x60px) or missing files (never emit placeholder text)."""
    caption_text = blk.caption or "Figure: Illustration"
    img_path = Path(blk.image_path) if blk.image_path else None
    if img_path is None or not img_path.exists():
        return

    try:
        with Image.open(img_path) as im:
            w_px, h_px = im.size
    except Exception:
        return

    # Skip tiny icons / decorative slivers (< 120x60px) cleanly instead of emitting placeholder boxes
    if w_px < 120 or h_px < 60:
        return

    dpi_cm_w = (w_px / 96.0) * 2.54
    # Keep compact diagrams sharp (do not over-stretch small figures), cap large ones at IMAGE_MAX_WIDTH_CM x IMAGE_MAX_HEIGHT_CM
    if w_px < IMAGE_MIN_RES_WIDTH_PX:
        target_w_cm = min(IMAGE_MAX_WIDTH_CM, max(3.5, dpi_cm_w))
    else:
        target_w_cm = min(IMAGE_MAX_WIDTH_CM, max(6.5, dpi_cm_w))
    aspect = h_px / max(w_px, 1)
    if target_w_cm * aspect > IMAGE_MAX_HEIGHT_CM:
        target_w_cm = IMAGE_MAX_HEIGHT_CM / max(aspect, 0.1)

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Cm(target_w_cm))

    _add_styled_paragraph(doc, caption_text, "caption", override_text=caption_text)


def _add_styled_table(doc: Document, blk: ContentBlock) -> None:
    rows_data = blk.table_data or []
    if not rows_data:
        return
    num_cols = max(len(r) for r in rows_data)
    if num_cols == 0:
        return

    if blk.caption:
        p_cap = _add_styled_paragraph(doc, blk.caption, "caption", override_text=blk.caption)
        p_cap.paragraph_format.keep_with_next = True

    col_w = math.floor(CONTENT_WIDTH_DXA / num_cols)
    col_widths = [col_w] * num_cols
    col_widths[-1] += CONTENT_WIDTH_DXA - sum(col_widths)

    tbl = doc.add_table(rows=len(rows_data), cols=num_cols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_grid_and_bleed(tbl, col_widths)

    hdr_spec = STYLE_SPECS["table_header"]
    body_spec = STYLE_SPECS["table_body"]

    for r_idx, row_vals in enumerate(rows_data):
        row = tbl.rows[r_idx]
        _enable_row_cant_split(row)
        is_header = r_idx == 0
        if is_header:
            _enable_row_tbl_header(row)
        row_bg = HEX_BLUE if is_header else (HEX_SOFT_BLUE if r_idx % 2 == 0 else HEX_WHITE)

        for c_idx in range(num_cols):
            cell = row.cells[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _set_cell_shading(cell, row_bg)
            _set_cell_margins(cell)
            border_color = HEX_BLUE if is_header else HEX_BORDER_GRAY
            _set_cell_borders(
                cell,
                top=("single", 6 if is_header else 4, border_color),
                bottom=("single", 8 if is_header else 4, border_color),
                left=("single", 4, border_color),
                right=("single", 4, border_color),
            )
            txt = row_vals[c_idx] if c_idx < len(row_vals) else ""
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = 1.05
            if is_header:
                p.paragraph_format.keep_with_next = True
            run = p.add_run(txt.strip())
            _apply_run_spec(run, hdr_spec if is_header else body_spec)

    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(0)
    p_sp.paragraph_format.space_after = Pt(6)


def _build_chapter_end_matter(doc: Document, chapter: StructuredChapter) -> None:
    # 1. Summary
    if chapter.summary_paragraphs:
        _add_styled_paragraph(doc, "Chapter Summary", "h1", override_text="Chapter Summary")
        for para in chapter.summary_paragraphs:
            _add_styled_paragraph(doc, para, "body", override_text=para)

    # 2. Check Your Progress -> Review Questions & MCQs
    if chapter.review_questions or chapter.mcqs:
        _add_styled_paragraph(doc, "Check Your Progress", "h1", override_text="Check Your Progress")

    if chapter.review_questions:
        _add_styled_paragraph(doc, "A. Review questions", "h2", override_text="A. Review Questions")
        for idx, q in enumerate(chapter.review_questions, start=1):
            _add_list_paragraph(doc, q, is_numbered=True, list_index=idx)

    if chapter.mcqs:
        _add_styled_paragraph(
            doc,
            "B. Multiple-choice questions (MCQs)",
            "h2",
            override_text="B. Multiple-Choice Questions (MCQs)",
        )
        for idx, mcq in enumerate(chapter.mcqs, start=1):
            p_q = doc.add_paragraph()
            p_q.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p_q.paragraph_format.space_before = Pt(6)
            p_q.paragraph_format.space_after = Pt(2)
            p_q.paragraph_format.line_spacing = 1.05
            p_q.paragraph_format.keep_with_next = True
            rq = p_q.add_run(f"{idx}. {mcq.question.strip()}")
            _apply_run_spec(rq, STYLE_SPECS["body"])
            rq.font.bold = True

            for opt in mcq.options:
                p_opt = doc.add_paragraph()
                p_opt.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p_opt.paragraph_format.left_indent = Cm(LIST_LEFT_INDENT_CM)
                p_opt.paragraph_format.space_before = Pt(0)
                p_opt.paragraph_format.space_after = Pt(2)
                p_opt.paragraph_format.line_spacing = 1.05
                ro = p_opt.add_run(opt.strip())
                _apply_run_spec(ro, STYLE_SPECS["list"])

        # Answer Key Box
        ans_tbl = doc.add_table(rows=1, cols=1)
        ans_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        _set_table_grid_and_bleed(ans_tbl, [CONTENT_WIDTH_DXA])
        _enable_row_cant_split(ans_tbl.rows[0])
        acell = ans_tbl.rows[0].cells[0]
        _set_cell_shading(acell, HEX_SOFT_BLUE)
        _set_cell_margins(acell, top=100, bottom=100, left=160, right=160)
        _set_cell_borders(
            acell,
            top=("single", 6, HEX_BLUE),
            bottom=("single", 6, HEX_BLUE),
            left=("single", 18, HEX_BLUE),
            right=("single", 6, HEX_BLUE),
        )
        ap0 = acell.paragraphs[0]
        ap0.paragraph_format.space_before = Pt(0)
        ap0.paragraph_format.space_after = Pt(4)
        ar0 = ap0.add_run("Answer Key")
        ar0.font.name = "Times New Roman"
        ar0.font.size = Pt(15)
        ar0.font.bold = True
        ar0.font.color.rgb = BRAND_BLUE

        for idx, mcq in enumerate(chapter.mcqs, start=1):
            ap = acell.add_paragraph()
            ap.paragraph_format.space_before = Pt(0)
            ap.paragraph_format.space_after = Pt(2)
            ar = ap.add_run(f"Q{idx}: {mcq.answer.strip()}")
            ar.font.name = "Times New Roman"
            ar.font.size = Pt(14)
            ar.font.color.rgb = BRAND_BLACK

    # 3. Celebratory Completion Callout Banner
    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(8)
    p_sp.paragraph_format.space_after = Pt(4)

    banner = doc.add_table(rows=1, cols=1)
    banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_grid_and_bleed(banner, [CONTENT_WIDTH_DXA])
    _enable_row_cant_split(banner.rows[0])
    bcell = banner.rows[0].cells[0]
    bcell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    _set_cell_shading(bcell, HEX_ORANGE)
    _set_cell_margins(bcell, top=180, bottom=180, left=180, right=180)
    _set_cell_borders(
        bcell,
        top=("single", 12, HEX_BLUE),
        bottom=("single", 18, HEX_BLUE),
        left=("single", 12, HEX_BLUE),
        right=("single", 12, HEX_BLUE),
    )
    bp = bcell.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    banner_txt = (
        chapter.completion_banner
        or f"Hurray! You Have Finished Chapter {chapter.chapter_number}: {chapter.chapter_title}"
    )
    br = bp.add_run(banner_txt)
    br.font.name = STYLE_SPECS["chapter_separator"].font_name
    br.font.size = Pt(18)
    br.font.bold = True
    br.font.color.rgb = BRAND_WHITE


def _cell_paragraph(cell, first: bool):
    """Return the first (existing) paragraph of a cell or add a new one."""
    return cell.paragraphs[0] if first else cell.add_paragraph()


def _add_callout_box(doc: Document, blk: ContentBlock) -> None:
    """Infographic step-cards ('infographic') or a key-points panel ('keypoints')."""
    items = [i.strip() for i in (blk.items or []) if i and i.strip()]
    title = (blk.title or blk.text or "Key Concepts").strip()
    intro = (blk.text or "").strip() if blk.title else ""
    style = (blk.callout_style or "infographic").lower()
    if not items:
        items = [intro or title]
        intro = ""

    ncols = min(len(items), 3) if style == "infographic" else 1
    n_item_rows = math.ceil(len(items) / ncols)
    col_w = math.floor(CONTENT_WIDTH_DXA / ncols)
    widths = [col_w] * ncols
    widths[-1] += CONTENT_WIDTH_DXA - sum(widths)

    tbl = doc.add_table(rows=1 + n_item_rows, cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_grid_and_bleed(tbl, widths)
    for row in tbl.rows:
        _enable_row_cant_split(row)

    hdr_cell = tbl.rows[0].cells[0]
    if ncols > 1:
        hdr_cell = hdr_cell.merge(tbl.rows[0].cells[ncols - 1])
    hdr_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    _set_cell_shading(hdr_cell, HEX_BLUE)
    _set_cell_margins(hdr_cell, top=110, bottom=110, left=180, right=180)
    _set_cell_borders(hdr_cell, top=("single", 12, HEX_ORANGE), bottom=("single", 18, HEX_ORANGE),
                      left=("single", 6, HEX_BLUE), right=("single", 6, HEX_BLUE))
    hp = hdr_cell.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    hp.paragraph_format.space_before = Pt(0)
    hp.paragraph_format.space_after = Pt(2 if intro else 0)
    hp.paragraph_format.keep_with_next = True
    hr = hp.add_run(title)
    hr.font.name = "Times New Roman"
    hr.font.size = Pt(18)
    hr.font.bold = True
    hr.font.color.rgb = BRAND_WHITE
    if intro:
        ip = hdr_cell.add_paragraph()
        ip.paragraph_format.space_before = Pt(0)
        ip.paragraph_format.space_after = Pt(0)
        ir = ip.add_run(intro)
        ir.font.name = "Times New Roman"
        ir.font.size = Pt(13)
        ir.font.italic = True
        ir.font.color.rgb = BRAND_WHITE

    for pos in range(n_item_rows * ncols):
        r_idx, c_idx = 1 + pos // ncols, pos % ncols
        cell = tbl.rows[r_idx].cells[c_idx]
        cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
        _set_cell_shading(cell, HEX_SOFT_ORANGE if (c_idx % 2 == 0) else HEX_SOFT_BLUE)
        _set_cell_margins(cell, top=120, bottom=120, left=150, right=150)
        _set_cell_borders(
            cell,
            top=("single", 18 if style == "infographic" else 4, HEX_ORANGE),
            bottom=("single", 6, HEX_BORDER_GRAY),
            left=("single", 24 if (style != "infographic" and c_idx == 0) else 6, HEX_ORANGE if style != "infographic" else HEX_BORDER_GRAY),
            right=("single", 6, HEX_BORDER_GRAY),
        )
        if pos >= len(items):
            continue
        txt = items[pos]
        if style == "infographic":
            np_ = cell.paragraphs[0]
            np_.alignment = WD_ALIGN_PARAGRAPH.LEFT
            np_.paragraph_format.space_before = Pt(0)
            np_.paragraph_format.space_after = Pt(2)
            np_.paragraph_format.keep_with_next = True
            nr = np_.add_run(f"{pos + 1:02d}")
            nr.font.name = "Times New Roman"
            nr.font.size = Pt(28)
            nr.font.bold = True
            nr.font.color.rgb = BRAND_ORANGE
            tp = cell.add_paragraph()
            tp.alignment = WD_ALIGN_PARAGRAPH.LEFT
            tp.paragraph_format.space_before = Pt(0)
            tp.paragraph_format.space_after = Pt(0)
            tp.paragraph_format.line_spacing = 1.05
            tr_ = tp.add_run(txt)
            tr_.font.name = "Times New Roman"
            tr_.font.size = Pt(14)
            tr_.font.color.rgb = BRAND_BLACK
        else:
            kp = cell.paragraphs[0]
            kp.alignment = WD_ALIGN_PARAGRAPH.LEFT
            kp.paragraph_format.left_indent = Cm(LIST_LEFT_INDENT_CM)
            kp.paragraph_format.first_line_indent = Cm(-0.4)
            kp.paragraph_format.space_before = Pt(0)
            kp.paragraph_format.space_after = Pt(2)
            kp.paragraph_format.line_spacing = 1.05
            mr = kp.add_run("\u25C6  ")
            mr.font.name = "Times New Roman"
            mr.font.size = Pt(13)
            mr.font.bold = True
            mr.font.color.rgb = BRAND_ORANGE
            tr_ = kp.add_run(txt)
            tr_.font.name = "Times New Roman"
            tr_.font.size = Pt(15)
            tr_.font.color.rgb = BRAND_BLACK

    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(0)
    p_sp.paragraph_format.space_after = Pt(6)


# ---------------------------------------------------------------------------
# Public Entry Point
# ---------------------------------------------------------------------------
def theme_backdrop_inputs(structured: StructuredDocument) -> dict[str, tuple]:
    """role -> hashable description of everything (besides the theme) that shapes that backdrop.

    Roles: 'cover', 'toc', 'chapter:<n>'. Two calls returning equal tuples for a role produce identical PNGs for
    the same theme, so callers can cache on (role, theme, inputs).
    """
    def _sig(path: Optional[str]) -> tuple:
        if not path:
            return (None,)
        try:
            st = Path(path).stat()
            return (str(path), st.st_mtime_ns, st.st_size)
        except OSError:
            return (str(path), None, None)

    out: dict[str, tuple] = {
        "cover": (getattr(structured, "cover_style", "classic") or "classic", _sig(structured.cover_image_path)),
        "toc": (),
    }
    for chapter in structured.chapters:
        out[f"chapter:{chapter.chapter_number}"] = _sig(_first_chapter_preview_image(chapter))
    return out


def generate_theme_backdrops(
    structured: StructuredDocument,
    theme: Theme,
    out_dir: Path,
    roles: Optional[set[str]] = None,
    fast: bool = False,
) -> dict[str, Path]:
    """Regenerate the theme-coloured full-page backdrops EXACTLY as a real build would.

    Uses the very same generator functions and inputs as `build_formatted_docx` (cover style + cover photo,
    TOC backdrop, per-chapter cover with its first figure), so a PDF whose backdrops are swapped for these PNGs
    is pixel-identical to a PDF rendered with `theme`. Photos / logos are NOT part of this: they are separate
    images in the document and are never touched.

    roles: subset of {'cover', 'toc', 'chapter:<n>'}; None = all.
    fast: lighter PNG compression (identical pixels, ~3x faster to write) - for live previews only.
    """
    global _PNG_LEVEL
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    result: dict[str, Path] = {}
    with _BUILD_LOCK:
        apply_theme(theme)
        previous_level = _PNG_LEVEL
        if fast:
            _PNG_LEVEL = 1
        try:
            if roles is None or "cover" in roles:
                result["cover"] = _generate_cover_backdrop_png(
                    structured.cover_image_path, out_dir, getattr(structured, "cover_style", "classic") or "classic"
                )
            if roles is None or "toc" in roles:
                result["toc"] = _generate_toc_backdrop_png(out_dir)
            for chapter in structured.chapters:
                role = f"chapter:{chapter.chapter_number}"
                if roles is None or role in roles:
                    result[role] = _generate_chapter_cover_png(
                        chapter.chapter_number, _first_chapter_preview_image(chapter), out_dir
                    )
        finally:
            _PNG_LEVEL = previous_level
    return result


def _first_chapter_preview_image(chapter: StructuredChapter) -> Optional[str]:
    """Return the first high-resolution image path in the chapter for the Chapter Cover card."""
    for blk in chapter.blocks:
        if (
            blk.block_type == "image"
            and blk.image_path
            and not blk.is_low_res
            and not blk.is_placeholder_diagram
            and Path(blk.image_path).exists()
        ):
            return blk.image_path
    return None


def build_formatted_docx(
    structured: StructuredDocument,
    output_docx_path: str | Path,
    theme: Optional[Theme] = None,
) -> Path:
    """Build the complete print-ready AISECT Learn .docx flip-book.

    `theme` (Primary/Secondary palette) defaults to the palette stored on the
    StructuredDocument, or the AISECT Classic Orange & Blue palette.
    """
    resolved = theme or theme_from_document(structured)
    with _BUILD_LOCK:
        apply_theme(resolved)
        return _build_formatted_docx_impl(structured, output_docx_path)


def _build_formatted_docx_impl(
    structured: StructuredDocument,
    output_docx_path: str | Path,
) -> Path:
    out_path = Path(output_docx_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    work_dir = TEMP_IMAGES_DIR
    work_dir.mkdir(parents=True, exist_ok=True)
    _purge_stale_backdrops(work_dir)   # cover / chapter-separator / TOC graphics are ALWAYS regenerated from the active theme

    doc = Document()
    _enable_auto_update_fields(doc)

    # Set Normal style baseline to Times New Roman 16pt Brand Black
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Times New Roman"
    normal_style.font.size = Pt(16)
    normal_style.font.color.rgb = BRAND_BLACK

    _configure_headers_and_footers(doc, structured.subject_title)
    _build_cover_page(
        doc,
        structured.subject_title,
        structured.cover_image_path,
        work_dir,
        getattr(structured, "cover_style", "classic") or "classic",
    )
    _build_toc_page(doc, structured, work_dir)

    for ch_idx, chapter in enumerate(structured.chapters):
        has_meaningful_content = bool(
            chapter.blocks
            or chapter.learning_objectives
            or chapter.summary_paragraphs
            or chapter.review_questions
            or chapter.mcqs
        )
        if not has_meaningful_content:
            continue
        preview_img = _first_chapter_preview_image(chapter)
        _build_chapter_separator_page(
            doc, chapter.chapter_number, chapter.chapter_title, preview_img, work_dir
        )
        _build_learning_objectives_box(doc, chapter)

        numbered_counter = 0
        for blk in chapter.blocks:
            if blk.block_type in ("h1", "h2", "h3", "h4"):
                numbered_counter = 0
                p_head = _add_styled_paragraph(doc, blk.text, blk.block_type)
                _apply_color_override(p_head, blk.text_color)
            elif blk.block_type == "body":
                numbered_counter = 0
                p_body = _add_styled_paragraph(doc, blk.text, "body", override_text=blk.text)
                _apply_color_override(p_body, blk.text_color)
            elif blk.block_type == "callout":
                numbered_counter = 0
                _add_callout_box(doc, blk)
            elif blk.block_type == "bullet_list":
                numbered_counter = 0
                _add_list_paragraph(doc, blk.text, is_numbered=False, list_index=0)
            elif blk.block_type == "numbered_list":
                numbered_counter += 1
                _add_list_paragraph(doc, blk.text, is_numbered=True, list_index=numbered_counter)
            elif blk.block_type == "image":
                numbered_counter = 0
                _add_image_or_placeholder(doc, blk)
            elif blk.block_type == "table":
                numbered_counter = 0
                _add_styled_table(doc, blk)

        _build_chapter_end_matter(doc, chapter)

    doc.save(str(out_path))
    return out_path
