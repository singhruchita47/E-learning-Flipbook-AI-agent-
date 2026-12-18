"""Configuration constants, brand palette, typography specs, and casing helpers
for the AISECT Learn Flip-Book Formatter Agent.
"""

from __future__ import annotations

import os
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Tuple

from docx.shared import Cm, Pt, RGBColor

# ---------------------------------------------------------------------------
# Project Paths
# ---------------------------------------------------------------------------
PROJECT_ROOT = Path(__file__).resolve().parent.parent
ASSETS_DIR = PROJECT_ROOT / "assets"
INPUT_DIR = PROJECT_ROOT / "input"
OUTPUT_DIR = PROJECT_ROOT / "output"
TEMP_IMAGES_DIR = OUTPUT_DIR / "temp_images"
REFERENCE_DIR = PROJECT_ROOT / "reference"

# --- Studio additions -------------------------------------------------------
UPLOADS_DIR = OUTPUT_DIR / "uploads"          # files dropped into the Studio UI
CONVERTED_DIR = OUTPUT_DIR / "converted"      # legacy .doc -> .docx conversions
PROJECTS_DIR = OUTPUT_DIR / "projects"        # per-book persistent images (swapped / extracted)


def _find_asset(preferred: str, *keywords: str) -> Path:
    """Return assets/<preferred> if present, else the first assets file whose name contains a keyword."""
    exact = ASSETS_DIR / preferred
    if exact.exists():
        return exact
    if ASSETS_DIR.exists():
        for p in sorted(ASSETS_DIR.iterdir()):
            if p.is_file() and p.suffix.lower() in (".png", ".jpg", ".jpeg", ".webp"):
                if any(k in p.name.lower() for k in keywords):
                    return p
    return exact  # non-existing path -> callers already guard with .exists()


LOGO_PATH = _find_asset("aisect_logo.png", "learn", "aisect_logo")
LOGO_INDIA_PATH = _find_asset("aisect_india_logo.png", "india")

# ---------------------------------------------------------------------------
# Page Setup & Margins (A4, Normal 2.54 cm, Header/Footer 0.5 cm)
# ---------------------------------------------------------------------------
PAGE_WIDTH_CM = 21.0
PAGE_HEIGHT_CM = 29.7
MARGIN_TOP_CM = 2.54
MARGIN_BOTTOM_CM = 2.54
MARGIN_LEFT_CM = 2.54
MARGIN_RIGHT_CM = 2.54
HEADER_DISTANCE_CM = 0.5
FOOTER_DISTANCE_CM = 0.5

# Twips (dxa): 1 inch = 1440 dxa = 2.54 cm -> 1 cm = 566.92913 dxa
CM_TO_DXA = 1440.0 / 2.54
PAGE_WIDTH_DXA = round(PAGE_WIDTH_CM * CM_TO_DXA)       # 11906
PAGE_HEIGHT_DXA = round(PAGE_HEIGHT_CM * CM_TO_DXA)     # 16838
MARGIN_LEFT_DXA = round(MARGIN_LEFT_CM * CM_TO_DXA)     # 1440
MARGIN_RIGHT_DXA = round(MARGIN_RIGHT_CM * CM_TO_DXA)   # 1440
MARGIN_TOP_DXA = round(MARGIN_TOP_CM * CM_TO_DXA)       # 1440
MARGIN_BOTTOM_DXA = round(MARGIN_BOTTOM_CM * CM_TO_DXA) # 1440
CONTENT_WIDTH_CM = PAGE_WIDTH_CM - MARGIN_LEFT_CM - MARGIN_RIGHT_CM  # 15.92 cm
CONTENT_WIDTH_DXA = PAGE_WIDTH_DXA - MARGIN_LEFT_DXA - MARGIN_RIGHT_DXA  # 9026

# ---------------------------------------------------------------------------
# Exact Brand Color Palette (RGB & Hex)
# ---------------------------------------------------------------------------
BRAND_BLACK = RGBColor(29, 29, 27)        # #1D1D1B
BRAND_WHITE = RGBColor(255, 255, 255)     # #FFFFFF
BRAND_ORANGE = RGBColor(227, 108, 10)     # #E36C0A
BRAND_BLUE = RGBColor(18, 67, 149)        # #124395
SOFT_ORANGE_TINT = RGBColor(253, 243, 234)  # #FDF3EA
SOFT_BLUE_TINT = RGBColor(235, 241, 250)    # #EBF1FA

HEX_BLACK = "1D1D1B"
HEX_WHITE = "FFFFFF"
HEX_ORANGE = "E36C0A"
HEX_BLUE = "124395"
HEX_SOFT_ORANGE = "FDF3EA"
HEX_SOFT_BLUE = "EBF1FA"
HEX_BORDER_GRAY = "D9D9D9"

# ---------------------------------------------------------------------------
# Running Header & Footer Specifications
# ---------------------------------------------------------------------------
HEADER_BANNER_HEIGHT_CM = 1.0
HEADER_BANNER_HEIGHT_DXA = round(HEADER_BANNER_HEIGHT_CM * CM_TO_DXA)  # 567
HEADER_LOGO_HEIGHT_CM = 0.75
HEADER_BLUE_BORDER_PT = 4.25  # 0.15 cm = 4.25 pt
HEADER_BLUE_BORDER_EIGHTHS = round(HEADER_BLUE_BORDER_PT * 8)  # 34
HEADER_TITLE_FONT = "Times New Roman"
HEADER_TITLE_SIZE_PT = 11

FOOTER_BANNER_HEIGHT_CM = 1.0
FOOTER_BANNER_HEIGHT_DXA = round(FOOTER_BANNER_HEIGHT_CM * CM_TO_DXA)  # 567
FOOTER_TEXT_FONT = "Times New Roman"
FOOTER_TEXT_SIZE_PT = 10
FOOTER_PAGE_NUM_SIZE_PT = 11

# ---------------------------------------------------------------------------
# Image & Table Guard Specifications
# ---------------------------------------------------------------------------
IMAGE_MAX_WIDTH_CM = 10.0
IMAGE_MAX_HEIGHT_CM = 8.0
IMAGE_MIN_RES_WIDTH_PX = 300
TABLE_CELL_PADDING_CM = 0.15
TABLE_CELL_PADDING_DXA = round(TABLE_CELL_PADDING_CM * CM_TO_DXA)  # 85
LIST_LEFT_INDENT_CM = 0.63


@dataclass(frozen=True)
class TextStyleSpec:
    """Immutable typography specification for a document element."""

    font_name: str
    size_pt: float
    bold: bool
    italic: bool
    color: RGBColor
    alignment: str  # "left", "center", "right", "justify"
    space_before_pt: float = 0.0
    space_after_pt: float = 0.0
    line_spacing: float | None = None
    keep_with_next: bool = False
    casing: str = "preserve"  # "upper", "title", "sentence", "preserve"


def is_font_installed(font_family_prefix: str) -> bool:
    """Check whether a TrueType/OpenType font family is installed on the OS."""
    target = font_family_prefix.strip().lower()
    if os.name == "nt":
        try:
            import winreg

            reg_paths = [
                (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
                (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
            ]
            for root_key, subkey in reg_paths:
                try:
                    with winreg.OpenKey(root_key, subkey) as key:
                        idx = 0
                        while True:
                            try:
                                name, _, _ = winreg.EnumValue(key, idx)
                                if target in name.lower():
                                    return True
                                idx += 1
                            except OSError:
                                break
                except OSError:
                    continue
        except ImportError:
            pass
    else:
        font_dirs = [
            Path("/usr/share/fonts"),
            Path("/usr/local/share/fonts"),
            Path.home() / ".fonts",
            Path.home() / ".local/share/fonts",
            Path("/Library/Fonts"),
            Path("/System/Library/Fonts"),
            Path.home() / "Library/Fonts",
        ]
        for fdir in font_dirs:
            if fdir.exists():
                for p in fdir.rglob("*"):
                    if target in p.name.lower():
                        return True
    return False


def resolve_chapter_separator_font() -> str:
    """Return Montserrat if installed on OS, otherwise fallback to Arial Black."""
    return "Montserrat" if is_font_installed("Montserrat") else "Arial Black"


CHAPTER_SEPARATOR_FONT = resolve_chapter_separator_font()

STYLE_SPECS = {
    "cover_title": TextStyleSpec(
        font_name="Times New Roman",
        size_pt=36,
        bold=True,
        italic=False,
        color=BRAND_WHITE,
        alignment="center",
        space_before_pt=0,
        space_after_pt=12,
        casing="upper",
    ),
    "toc_heading": TextStyleSpec(
        font_name="Times New Roman",
        size_pt=24,
        bold=True,
        italic=False,
        color=BRAND_BLUE,
        alignment="center",
        space_before_pt=6,
        space_after_pt=14,
        keep_with_next=True,
        casing="upper",
    ),
    "chapter_separator": TextStyleSpec(
        font_name=CHAPTER_SEPARATOR_FONT,
        size_pt=35,
        bold=True,
        italic=False,
        color=BRAND_WHITE,
        alignment="center",
        space_before_pt=0,
        space_after_pt=12,
        casing="upper",
    ),
    "h1": TextStyleSpec(
        font_name="Times New Roman",
        size_pt=30,
        bold=True,
        italic=False,
        color=BRAND_ORANGE,
        alignment="left",
        space_before_pt=12,
        space_after_pt=8,
        keep_with_next=True,
        casing="title",
    ),
    "h2": TextStyleSpec(
        font_name="Times New Roman",
        size_pt=20,
        bold=True,
        italic=False,
        color=BRAND_BLUE,
        alignment="left",
        space_before_pt=10,
        space_after_pt=6,
        keep_with_next=True,
        casing="sentence",
    ),
    "h3": TextStyleSpec(
        font_name="Times New Roman",
        size_pt=18,
        bold=True,
        italic=False,
        color=BRAND_BLACK,
        alignment="left",
        space_before_pt=12,
        space_after_pt=12,
        line_spacing=1.05,
        keep_with_next=True,
        casing="sentence",
    ),
    "h4": TextStyleSpec(
        font_name="Times New Roman",
        size_pt=16,
        bold=True,
        italic=True,
        color=BRAND_BLACK,
        alignment="left",
        space_before_pt=6,
        space_after_pt=6,
        line_spacing=1.05,
        keep_with_next=True,
        casing="sentence",
    ),
    "body": TextStyleSpec(
        font_name="Times New Roman",
        size_pt=16,
        bold=False,
        italic=False,
        color=BRAND_BLACK,
        alignment="justify",
        space_before_pt=0,
        space_after_pt=6,
        line_spacing=1.05,
        casing="preserve",
    ),
    "list": TextStyleSpec(
        font_name="Times New Roman",
        size_pt=16,
        bold=False,
        italic=False,
        color=BRAND_BLACK,
        alignment="justify",
        space_before_pt=0,
        space_after_pt=4,
        line_spacing=1.05,
        casing="preserve",
    ),
    "caption": TextStyleSpec(
        font_name="Times New Roman",
        size_pt=14,
        bold=True,
        italic=True,
        color=BRAND_BLACK,
        alignment="center",
        space_before_pt=4,
        space_after_pt=10,
        line_spacing=1.05,
        casing="preserve",
    ),
    "table_header": TextStyleSpec(
        font_name="Times New Roman",
        size_pt=14,
        bold=True,
        italic=False,
        color=BRAND_WHITE,
        alignment="left",
        space_before_pt=2,
        space_after_pt=2,
        line_spacing=1.05,
        casing="preserve",
    ),
    "table_body": TextStyleSpec(
        font_name="Times New Roman",
        size_pt=14,
        bold=False,
        italic=False,
        color=BRAND_BLACK,
        alignment="left",
        space_before_pt=2,
        space_after_pt=2,
        line_spacing=1.05,
        casing="preserve",
    ),
}

# ---------------------------------------------------------------------------
# Programmatic Text-Casing Helpers
# ---------------------------------------------------------------------------
MINOR_TITLE_WORDS = {
    "a", "an", "and", "as", "at", "but", "by", "for", "from", "in",
    "into", "nor", "of", "on", "onto", "or", "per", "so", "the", "to",
    "upon", "via", "vs", "with", "yet",
}

KNOWN_ACRONYMS_AND_PROPER = {
    "IP": "IP",
    "IPR": "IPR",
    "IPRS": "IPRs",
    "WIPO": "WIPO",
    "WTO": "WTO",
    "GATT": "GATT",
    "TRIPS": "TRIPS",
    "PCT": "PCT",
    "UPOV": "UPOV",
    "PPV&FR": "PPV&FR",
    "ITPGRFA": "ITPGRFA",
    "CBD": "CBD",
    "SICLD": "SICLD",
    "GI": "GI",
    "TK": "TK",
    "TKDL": "TKDL",
    "NBA": "NBA",
    "SBB": "SBB",
    "SBBS": "SBBs",
    "BMC": "BMC",
    "BMCS": "BMCs",
    "ABS": "ABS",
    "PIC": "PIC",
    "MAT": "MAT",
    "CSIR": "CSIR",
    "AYUSH": "AYUSH",
    "FAO": "FAO",
    "UNCED": "UNCED",
    "UNDRIP": "UNDRIP",
    "DMCA": "DMCA",
    "R&D": "R&D",
    "IT": "IT",
    "AI": "AI",
    "DNA": "DNA",
    "USA": "USA",
    "US": "US",
    "UK": "UK",
    "UN": "UN",
    "EU": "EU",
    "HQ": "HQ",
    "MCQ": "MCQ",
    "MCQS": "MCQs",
    "DUS": "DUS",
    "PBR": "PBR",
    "PGRFA": "PGRFA",
    "PDF": "PDF",
    "DOCX": "DOCX",
    "AISECT": "AISECT",
    "GE": "GE",
    "LS": "LS",
    "INDIA": "India",
    "INDIAN": "Indian",
    "BERNE": "Berne",
    "MADRID": "Madrid",
    "BUDAPEST": "Budapest",
    "PARIS": "Paris",
    "STOCKHOLM": "Stockholm",
    "GENEVA": "Geneva",
    "VENICE": "Venice",
    "EUROPE": "Europe",
    "EUROPEAN": "European",
}

_NUMBER_PREFIX_RE = re.compile(
    r"^((?:Chapter|Unit)\s+[IVXLCDM\d]+\s*[:.\-–]?\s*|\d+(?:\.\d+)*\.?\s+|[A-Za-z]\)\s+|[ivxlcdm]+\)\s+)",
    re.IGNORECASE,
)


def strip_leading_numbering(text: str) -> Tuple[str, str]:
    """Split an optional hierarchical numbering prefix from the heading label."""
    cleaned = re.sub(r"\s+", " ", (text or "").strip())
    match = _NUMBER_PREFIX_RE.match(cleaned)
    if match:
        prefix = match.group(1)
        rest = cleaned[len(prefix):].strip()
        return prefix.strip(), rest
    return "", cleaned


def to_uppercase(text: str) -> str:
    """Deterministically transform text to UPPERCASE."""
    return re.sub(r"\s+", " ", (text or "").strip()).upper()


def _preserve_acronym_or_transform(token: str, transform_fn) -> str:
    """Transform a word token while preserving known acronyms & surrounding punctuation."""
    m = re.match(r"^([^A-Za-z0-9&]*)(.*?)([^A-Za-z0-9&]*)$", token)
    if not m:
        return token
    lead, core, trail = m.groups()
    if not core:
        return token
    upper_core = core.upper()
    if upper_core in KNOWN_ACRONYMS_AND_PROPER and transform_fn is not str.upper:
        return f"{lead}{KNOWN_ACRONYMS_AND_PROPER[upper_core]}{trail}"
    return f"{lead}{transform_fn(core)}{trail}"


def to_smart_title_case(text: str) -> str:
    """Capitalize each word, keeping minor prepositions/articles lowercase unless first/last."""
    prefix, body = strip_leading_numbering(text)
    if not body:
        return prefix
    words = body.split()
    out: list[str] = []
    was_after_colon = False
    total = len(words)
    for idx, word in enumerate(words):
        m = re.match(r"^([^A-Za-z0-9&]*)(.*?)([^A-Za-z0-9&]*)$", word)
        lead, core, trail = m.groups() if m else ("", word, "")
        upper_core = core.upper()
        lower_core = core.lower()

        if upper_core in KNOWN_ACRONYMS_AND_PROPER:
            formatted_core = KNOWN_ACRONYMS_AND_PROPER[upper_core]
        elif len(core) >= 2 and core.isupper() and not body.isupper():
            formatted_core = core
        elif "-" in core:
            parts = core.split("-")
            formatted_parts = []
            for p_idx, p in enumerate(parts):
                p_up = p.upper()
                if p_up in KNOWN_ACRONYMS_AND_PROPER:
                    formatted_parts.append(KNOWN_ACRONYMS_AND_PROPER[p_up])
                elif p_idx > 0 and p.lower() in MINOR_TITLE_WORDS:
                    formatted_parts.append(p.lower())
                else:
                    formatted_parts.append(p[:1].upper() + p[1:].lower())
            formatted_core = "-".join(formatted_parts)
        elif (
            idx != 0
            and idx != total - 1
            and not was_after_colon
            and lower_core in MINOR_TITLE_WORDS
        ):
            formatted_core = lower_core
        else:
            formatted_core = core[:1].upper() + core[1:].lower() if core else ""

        out.append(f"{lead}{formatted_core}{trail}")
        was_after_colon = word.endswith((":", "-", "–", "—"))

    formatted_body = " ".join(out)
    return f"{prefix} {formatted_body}".strip() if prefix else formatted_body


def to_sentence_case(text: str) -> str:
    """Convert heading text to Sentence case while preserving acronyms and proper nouns."""
    prefix, body = strip_leading_numbering(text)
    if not body:
        return prefix
    whole_upper = body.isupper()
    words = body.split()
    out: list[str] = []
    start_of_sentence = True

    for word in words:
        m = re.match(r"^([^A-Za-z0-9&]*)(.*?)([^A-Za-z0-9&]*)$", word)
        lead, core, trail = m.groups() if m else ("", word, "")
        if not core:
            out.append(word)
            continue
        upper_core = core.upper()

        if upper_core in KNOWN_ACRONYMS_AND_PROPER:
            res = KNOWN_ACRONYMS_AND_PROPER[upper_core]
            if start_of_sentence and res == res.lower():
                res = res[:1].upper() + res[1:]
        elif not whole_upper and len(core) >= 2 and core.isupper():
            # Preserve inline acronyms such as ACT, PCT, TRIPS, etc.
            res = core
        elif start_of_sentence:
            res = core[:1].upper() + core[1:].lower()
        else:
            res = core.lower()

        out.append(f"{lead}{res}{trail}")
        start_of_sentence = trail.endswith((".", "!", "?", ":"))

    formatted_body = " ".join(out)
    return f"{prefix} {formatted_body}".strip() if prefix else formatted_body


def apply_casing(text: str, mode: str) -> str:
    """Apply configured casing rule ('upper', 'title', 'sentence', 'preserve')."""
    if mode == "upper":
        return to_uppercase(text)
    if mode == "title":
        return to_smart_title_case(text)
    if mode == "sentence":
        return to_sentence_case(text)
    return (text or "").strip()


def cm(val: float):
    """Return python-docx Cm length helper."""
    return Cm(val)


def pt(val: float):
    """Return python-docx Pt length helper."""
    return Pt(val)
