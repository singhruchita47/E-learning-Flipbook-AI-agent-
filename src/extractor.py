"""100% offline universal document extraction engine (no cloud / LLM calls of any kind).

Supported inputs (detected by MAGIC BYTES, never by filename extension):
  `.docx`, legacy `.doc` (OLE2), `.pdf`, `.rtf`, `.txt`, `.md`.

Fast hybrid PDF extraction:
  * PyMuPDF (`pymupdf`) reads text blocks, font sizes, bold/italic flags, grid tables and real
    content images in reading order (column-aware) in seconds, even for 18 MB+ files.
  * Per-page readability / gibberish check: corrupted ToUnicode CMaps (e.g. `)RUWKHOLYHUFHOOV`) are
    repaired with an automatic glyph-shift decoder first, using the document's own vocabulary to
    verify the repair. Only if a page is still unreadable AND looks like a scan do we fall back to
    local OCR (`pytesseract` / `easyocr`, whichever is installed) - never on clean native pages.
  * Noise removal: decorative / watermark / repeated logo images, top-and-bottom ~8 % running
    headers & footers, lines that repeat on 3+ pages, stock-photo credits and stray HTML tags.
  * Chapter splitting understands `CHAPTER 1`, `Chapter 02`, `UNIT - 01`, `MODULE 1`, bare
    sequential chapter numbers (`1` .. `8`) followed by a title + OBJECTIVES/INTRODUCTION, and
    CONTENTS-guided title matching. Front matter (cover, address block, CONTENTS) is skipped.
  * Extracted images are written into a unique per-run sub-folder of `output/temp_images/`; every
    file handle is closed via `with` blocks and all cleanup is wrapped against Windows `WinError 32`.
"""

from __future__ import annotations

import difflib
import hashlib
import importlib.util
import io
import logging
import os
import re
import shutil
import statistics
import subprocess
import tempfile
import time
import uuid
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any, Callable, Literal, Optional

import lxml.etree as ET
from docx import Document
from PIL import Image
from pydantic import BaseModel, Field

from src.config import IMAGE_MIN_RES_WIDTH_PX, TEMP_IMAGES_DIR

logger = logging.getLogger(__name__)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
V_NS = "urn:schemas-microsoft-com:vml"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"

W = f"{{{W_NS}}}"
R = f"{{{R_NS}}}"
A = f"{{{A_NS}}}"
V = f"{{{V_NS}}}"
MC = f"{{{MC_NS}}}"

_NUM_WORDS = {
    "one": 1, "two": 2, "three": 3, "four": 4, "five": 5, "six": 6, "seven": 7, "eight": 8,
    "nine": 9, "ten": 10, "eleven": 11, "twelve": 12, "thirteen": 13, "fourteen": 14,
    "fifteen": 15, "sixteen": 16, "seventeen": 17, "eighteen": 18, "nineteen": 19, "twenty": 20,
}
_NUM_TOKEN = r"(?:\d{1,3}|[ivxlcdm]{1,6}|" + "|".join(sorted(_NUM_WORDS, key=len, reverse=True)) + r")"

_EXPLICIT_CHAPTER_RE = re.compile(
    r"^\s*chapter\s*[-–—:#.]?\s*(" + _NUM_TOKEN + r")(?:\s*[:.\-–—]\s*(.+)|\s+([A-Z][^\n]{1,120}))?$",
    re.IGNORECASE,
)
_UNIT_OR_MODULE_RE = re.compile(
    r"^\s*(?:unit|module|session|lesson)\s*[-–—:#.]?\s*(" + _NUM_TOKEN + r")(?:\s*[:.\-–—]\s*(.+)|\s+([A-Z][^\n]{1,120}))?$",
    re.IGNORECASE,
)
_CHAPTER_HEADING_RE = re.compile(
    r"^\s*(?:chapter|unit|module|session|lesson)\s*[-–—:#.]?\s*(" + _NUM_TOKEN + r")(?:\s*[:.\-–—]\s*(.+)|\s+([A-Z][^\n]{1,120}))?$",
    re.IGNORECASE,
)
_CHAPTER_PROSE_VERBS_RE = re.compile(
    r"^(?:is|was|are|were|has|have|had|will|can|could|should|would|may|might|"
    r"deals|explains|discusses|covers|introduces|focuses|describes|presents|provides|examines)\b",
    re.IGNORECASE,
)

_GENERIC_TITLE_LABELS = {
    "participant's guide",
    "participants guide",
    "participant guide",
    "student handbook",
    "student's handbook",
    "student guide",
    "learner's guide",
    "learners guide",
    "instructor guide",
    "instructor's guide",
    "teacher's guide",
    "teachers guide",
    "contents",
    "table of content",
    "table of contents",
    "index",
    "preface",
    "foreword",
    "acknowledgement",
    "acknowledgements",
    "acknowledgment",
    "acknowledgments",
    "dedication",
    "about the book",
    "about this book",
    "course overview",
    "syllabus",
    "cover",
    "title page",
    "self-learning material",
    "self learning material",
    "notes",
}

_BOILERPLATE_LINE_RE = re.compile(
    r"^(?:aisect\s+headquarters|head\s+office|campus|tel\s*:|ph\s*:|phone\s*:|fax\s*:|"
    r"e-?mail\s*:|website\s*:|www\.|http[s]?://|developed\s+by\s*:|published\s+by\s*:|"
    r"printed\s+by\s*:|copyright\s*©|all\s+rights\s+reserved|isbn\b|"
    r"central\s+board\s+of\s+secondary\s+education\b)",
    re.IGNORECASE,
)

_CODE_ARTIFACT_RE = re.compile(
    r"^(?:(?:kotlin|python|java|javascript|typescript|html|css|sql|bash|json|xml|c\+\+|cpp|php|ruby|go|rust)\s+copy\s+code|"
    r"copy\s+code|```[a-z]*)$",
    re.IGNORECASE,
)
_DOTTED_NOTES_LINE_RE = re.compile(r"^[.\s_…\-]{12,}$")

_TOC_DOTTED_LINE_RE = re.compile(r"^.+?\.{3,}\s*(?:[ivxlcdm]+|\d+)\s*$", re.IGNORECASE)
_TOC_TRAILING_PAGE_RE = re.compile(r"^(?:\d+(?:\.\d+)*\s+)?[A-Za-z][A-Za-z0-9 ,:&()/\-']{3,90}\s{2,}\d{1,4}$")
_ROMAN_PAGE = r"m{0,3}(?:cm|cd|d?c{0,3})(?:xc|xl|l?x{0,3})(?:ix|iv|v?i{0,3})"
_STANDALONE_PAGE_NUM_RE = re.compile(
    r"^(?:page\s*)?(?:\d{1,4}|(?=[ivxlcdm])" + _ROMAN_PAGE + r")(?:\s*/\s*\d{1,4})?$", re.IGNORECASE
)
_LONE_NUMBER_RE = re.compile(r"^\s*0?(\d{1,2})\s*\.?\s*$")

# --- junk / noise lines ------------------------------------------------------------------------
_HTML_TAG_RE = re.compile(
    r"</?(?:p|br|b|i|u|em|strong|span|div|ul|ol|li|h[1-6]|table|tr|td|th|tbody|thead|a|img|code|pre|sup|sub|font|center|hr)"
    r"(?:\s[^<>]{0,120})?/?>",
    re.IGNORECASE,
)
_STOCK_CREDIT_RE = re.compile(
    r"^(?:©\s*)?(?:www\.)?(?:shutterstock|adobe\s*stock|istock(?:photo)?|getty\s*images|alamy|dreamstime|"
    r"depositphotos|freepik|123rf|pexels|unsplash|pixabay)\b.*$|^image\s*id\s*[:#]?\s*\d+$|^stock\s+(?:photo|image)\b.*$",
    re.IGNORECASE,
)
_ADDRESS_HINT_RE = re.compile(
    r"(@|\bwww\.|https?://|\bphone\b|\btel\s*[.:]|\bfax\b|\bph\s*[.:]|\bpin\s*code\b|\b\d{6}\b|©|"
    r"\ball\s+rights\s+reserved\b|\bpublished\s+by\b|\bprinted\s+by\b|\bdeveloped\s+by\b|\bcomposed\s*:|"
    r"\bedition\s*:|\bisbn\b|\bvisit\s+us\b|\bpublisher\s*:|\bheadquarters\b|\bhead\s+office\b)",
    re.IGNORECASE,
)
_PDF_LIGATURE_MAP = {"\ufb00": "ff", "\ufb01": "fi", "\ufb02": "fl", "\ufb03": "ffi", "\ufb04": "ffl", "\ufb05": "st", "\ufb06": "st"}
_PARTICIPANT_FOR_PREFIX_RE = re.compile(
    r"^(?:participant['’]?s?\s+guide|student['’]?s?\s+handbook)\s*(?:for(?:\s+|(?=[A-Z])))?\s*[:\-–]?\s*",
    re.IGNORECASE,
)

_COMMON_ENGLISH_WORDS = {
    "the", "and", "of", "to", "in", "is", "for", "that", "with", "on", "as", "are",
    "by", "this", "from", "or", "an", "be", "at", "it", "was", "we", "can", "not",
    "have", "has", "had", "which", "their", "will", "more", "one", "all", "also",
    "use", "used", "into", "such", "these", "other", "than", "may", "each", "when",
    "between", "chapter", "unit", "module", "learning", "objectives", "summary",
    "review", "questions", "food", "nutrition", "diet", "health", "communication",
    "skills", "education", "system", "process", "development", "introduction",
    "table", "figure", "clinical", "patient", "energy", "body", "water", "protein",
    "starch", "berries", "thirst", "khoa", "milk", "sugar", "powder", "lunch",
    "liver", "nuts", "diarrhea", "beverages", "digestion", "trademark", "blood",
    "pressure", "glucose", "insulin", "vitamin", "mineral", "fiber", "calcium",
    "iron", "sodium", "potassium", "cholesterol", "hypertension", "diabetes",
    "obesity", "fever", "infection", "cooking", "boiling", "steaming", "frying",
    "adulteration", "hygiene", "label", "serving", "calories", "fat", "resin",
    "salt", "tea", "coffee", "soup", "fruit", "vegetable", "cereal", "pulse",
    "oil", "ghee", "butter", "cheese", "egg", "fish", "meat", "difficile",
}

_PDF_BULLET_RE = re.compile(r"^\s*(?:[•●▪◦‣]|[-*+]\s+)\s*(.+)$")
_PDF_NUMBERED_RE = re.compile(r"^\s*(?:(?:\d{1,3}|[a-zA-Z])\)|\(\d{1,3}\)|\(\s*[a-zA-Z]\s*\)|\d{1,3}\.)\s+(.+)$")

IMAGE_EXTRACT_MAX_WIDTH_PX = 1200
IMAGE_EXTRACT_JPEG_QUALITY = 80


class StyleHint(BaseModel):
    """Formatting metadata extracted from the raw paragraph."""

    style_name: Optional[str] = None
    is_bold: bool = False
    is_italic: bool = False
    font_size_pt: Optional[float] = None
    is_list_item: bool = False
    list_type: Optional[Literal["bullet", "numbered"]] = None
    alignment: Optional[str] = None


class RawBlock(BaseModel):
    """Single extracted block in exact source document order."""

    block_id: int
    type: Literal["paragraph", "table", "image"]
    text: str = ""
    style_hint: StyleHint = Field(default_factory=StyleHint)
    image_path: Optional[str] = None
    image_width_px: Optional[int] = None
    image_height_px: Optional[int] = None
    is_low_res: bool = False
    watermark_suspected: bool = False
    table_data: Optional[list[list[str]]] = None


class ChapterRawChunk(BaseModel):
    """Raw blocks belonging to one chapter."""

    chapter_number: int
    chapter_title: str
    blocks: list[RawBlock] = Field(default_factory=list)


class RawDocument(BaseModel):
    """Complete extracted manuscript ready for chapter-by-chapter structuring."""

    source_filename: str
    inferred_subject_title: str
    cover_image_path: Optional[str] = None
    toc_entries_hint: list[tuple[str, str]] = Field(default_factory=list)
    blocks: list[RawBlock] = Field(default_factory=list)
    chapters: list[ChapterRawChunk] = Field(default_factory=list)
    total_images_extracted: int = 0
    low_res_images_count: int = 0


# ---------------------------------------------------------------------------
# Windows File-Lock-Safe Cleanup Helpers (WinError 32 guard)
# ---------------------------------------------------------------------------
def safe_unlink(path: str | Path, retries: int = 4, delay: float = 0.08) -> None:
    """Unlink a file safely, retrying briefly on Windows WinError 32 locks."""
    p = Path(path)
    for attempt in range(retries):
        try:
            if p.exists():
                p.unlink(missing_ok=True)
            return
        except PermissionError:
            if attempt + 1 < retries:
                time.sleep(delay * (attempt + 1))
        except OSError:
            return


def safe_rmtree(path: str | Path, retries: int = 4, delay: float = 0.08) -> None:
    """Remove a directory tree safely without crashing on Windows file locks."""
    p = Path(path)
    if not p.exists():
        return
    for attempt in range(retries):
        try:
            shutil.rmtree(p, ignore_errors=False)
            return
        except PermissionError:
            if attempt + 1 < retries:
                time.sleep(delay * (attempt + 1))
        except OSError:
            break
    shutil.rmtree(p, ignore_errors=True)


# ---------------------------------------------------------------------------
# Generalized Text Deduplication & Title/Noise Helpers
# ---------------------------------------------------------------------------
_SMART_QUOTE_MAP = {
    "\u2018": "'", "\u2019": "'", "\u201a": "'", "\u201b": "'", "\u2032": "'",
    "\u201c": '"', "\u201d": '"', "\u201e": '"', "\u201f": '"', "\u2033": '"',
}
_ODD_SPACES = ("\xa0", "\u2002", "\u2003", "\u2004", "\u2005", "\u2006", "\u2007", "\u2008", "\u2009", "\u200a", "\u202f", "\u205f", "\u3000")


def normalize_typography(text: str) -> str:
    """Fix PDF ligatures & typographic artifacts: fi/fl/ff ligatures, smart quotes -> straight, NBSP -> space."""
    if not text:
        return text or ""
    for sp in _ODD_SPACES:
        if sp in text:
            text = text.replace(sp, " ")
    for ch in ("\u200b", "\u200c", "\u200d", "\ufeff", "\xad"):
        if ch in text:
            text = text.replace(ch, "")
    for lig, rep in _PDF_LIGATURE_MAP.items():
        if lig in text:
            text = text.replace(lig, rep)
    for q, rep in _SMART_QUOTE_MAP.items():
        if q in text:
            text = text.replace(q, rep)
    return text


def _clean_text(text: str) -> str:
    """Normalize NBSP/soft hyphens, PDF ligatures, smart quotes, stray HTML tags and internal whitespace."""
    text = normalize_typography((text or "").replace("\r", ""))
    if "À" in text:  # 'fl' ligature mis-mapped by some Windows PDF exporters (e.g. 'Àuids' -> 'fluids')
        text = re.sub(r"(?<=[a-z])À(?=[a-z])|(?<![A-Za-z])À(?=[a-z]{2})", "fl", text)
    if "<" in text:
        text = _HTML_TAG_RE.sub(" ", text)
    text = re.sub(r"[ \t]+", " ", text)
    return text.strip()


def collapse_repeated_text(text: str) -> str:
    """Collapse glued or whitespace-separated repeated substrings."""
    s = _clean_text(text)
    if len(s) < 8:
        return s

    for _ in range(3):
        changed = False
        m = re.fullmatch(r"(.{4,}?)(?:\s*\1)+", s, flags=re.IGNORECASE)
        if m:
            s = m.group(1).strip()
            changed = True
            continue
        compact = re.sub(r"\s+", " ", s).strip()
        n = len(compact)
        if n >= 8:
            for k in (2, 3):
                if n % k == 0:
                    part = compact[: n // k]
                    if part.strip() and part.lower() * k == compact.lower():
                        s = part.strip()
                        changed = True
                        break
        if not changed:
            break
    return s


def is_generic_label(text: str) -> bool:
    """True for generic handbook/front-matter labels that should not be used as Book/Chapter titles."""
    collapsed = collapse_repeated_text(text)
    stripped_prefix = _PARTICIPANT_FOR_PREFIX_RE.sub("", collapsed).strip()
    if collapsed != stripped_prefix and not stripped_prefix:
        return True
    norm = re.sub(r"[\s:.\-–—_]+", " ", collapsed).strip().lower()
    norm_ascii = norm.replace("’", "'")
    if not norm_ascii:
        return True
    if norm_ascii in _GENERIC_TITLE_LABELS:
        return True
    if _STANDALONE_PAGE_NUM_RE.fullmatch(norm_ascii):
        return True
    return False


def is_junk_line(text: str, allow_numbers: bool = False) -> bool:
    """True for stock-photo credits, code-fence artifacts, stray HTML, dotted leaders and lone page numbers."""
    s = _clean_text(text)
    if not s:
        return True
    if _CODE_ARTIFACT_RE.match(s) or _DOTTED_NOTES_LINE_RE.match(s) or _STOCK_CREDIT_RE.match(s):
        return True
    if not re.search(r"[A-Za-z0-9]", s):
        return True  # pure punctuation / ornaments
    if not allow_numbers and _STANDALONE_PAGE_NUM_RE.fullmatch(s):
        return True
    return False


def is_boilerplate_or_toc_noise(text: str) -> bool:
    """True for front-matter contact/publisher lines, code artifacts, TOC rows, or standalone page numbers."""
    s = collapse_repeated_text(text)
    if not s:
        return True
    if _CODE_ARTIFACT_RE.match(s) or _DOTTED_NOTES_LINE_RE.match(s) or _STOCK_CREDIT_RE.match(s):
        return True
    if is_generic_label(s):
        return True
    if _BOILERPLATE_LINE_RE.match(s):
        return True
    if len(s) <= 140 and _ADDRESS_HINT_RE.search(s):
        return True
    if _TOC_DOTTED_LINE_RE.match(s) or _TOC_TRAILING_PAGE_RE.match(s):
        return True
    if re.fullmatch(r"[Tt][Tt]\s*\d{1,3}", s):
        return True
    return False


def _clean_filename_title(source_filename: str) -> str:
    stem = Path(source_filename).name
    for ext in (".docx", ".doc", ".pdf", ".txt", ".md", ".markdown", ".rtf"):
        if stem.lower().endswith(ext):
            stem = stem[: -len(ext)]
            break
    stem = re.sub(r"^\d+\.\s*", "", stem)
    stem = re.sub(r"\s*\([A-Za-z]-?\d+\)\s*$", "", stem)
    return collapse_repeated_text(stem.replace("_", " ")) or "Course Material"


def _tokenize_title(text: str) -> set[str]:
    return {w for w in re.findall(r"[a-z]{3,}", (text or "").lower())}


def infer_subject_title_smart(
    blocks: list[RawBlock],
    source_filename: str,
    running_headers: Optional[list[str]] = None,
) -> str:
    """Pick the real book title by scoring early large/bold candidates (never boilerplate).

    Boilerplate such as "Participant's Guide", "Course Guide", "Contents", "Preface", publisher /
    address / e-mail lines and Unit/Chapter labels can never win. Candidates that agree with the
    cleaned filename or with a running page header get a bonus; the cleaned filename is the fallback.
    """
    candidates: list[tuple[float, str]] = []
    scan_limit = min(len(blocks), 60)
    file_title = _clean_filename_title(source_filename)
    file_tokens = _tokenize_title(file_title)
    header_norms = {re.sub(r"[^a-z0-9]+", " ", h.lower()).strip() for h in (running_headers or []) if h}

    early_norm: Counter = Counter()
    for blk in blocks[:scan_limit]:
        if blk.type == "paragraph" and blk.text.strip():
            early_norm[re.sub(r"[^a-z0-9]+", " ", collapse_repeated_text(blk.text).lower()).strip()] += 1

    def _overlap_bonus(txt: str) -> float:
        toks = _tokenize_title(txt)
        if not toks or not file_tokens:
            return 0.0
        inter = len(toks & file_tokens) / max(len(file_tokens), 1)
        return 35.0 * inter if inter >= 0.5 else 0.0

    prev_was_unit_label = False
    for idx, blk in enumerate(blocks[:scan_limit]):
        if blk.type != "paragraph":
            continue
        raw_txt = collapse_repeated_text(blk.text)
        if not raw_txt:
            continue
        low = raw_txt.lower()
        if low in ("contents", "table of content", "table of contents"):
            break
        if _EXPLICIT_CHAPTER_RE.match(raw_txt):
            break
        if _UNIT_OR_MODULE_RE.match(raw_txt):
            prev_was_unit_label = True
            continue
        unit_title_penalty = 40.0 if prev_was_unit_label else 0.0
        prev_was_unit_label = False
        if is_boilerplate_or_toc_noise(raw_txt) or _is_front_matter_credit_line(raw_txt):
            continue

        cleaned = _PARTICIPANT_FOR_PREFIX_RE.sub("", raw_txt).strip()
        if not cleaned or is_generic_label(cleaned):
            continue
        if ":" in cleaned and len(cleaned.split(":", 1)[1].strip()) >= 5:
            left, right = cleaned.split(":", 1)
            if len(left.strip()) <= 25:
                cleaned = right.strip()
        if len(cleaned) < 4 or len(cleaned) > 120 or _STANDALONE_PAGE_NUM_RE.fullmatch(cleaned):
            continue
        if cleaned.endswith((".", ",", ";")) and len(cleaned) > 40:
            continue  # a sentence, not a title

        h = blk.style_hint
        score = (h.font_size_pt * 2.5) if h.font_size_pt else 24.0
        if h.is_bold:
            score += 18.0
        if h.alignment == "center":
            score += 8.0
        if h.style_name and any(k in h.style_name.lower() for k in ("title", "heading 1", "subtitle")):
            score += 15.0
        if 8 <= len(cleaned) <= 85:
            score += 10.0
        score -= idx * 0.4
        single_char_tokens = sum(1 for w in cleaned.split() if len(w) == 1)
        if single_char_tokens >= 3:
            score -= 25.0
        norm_c = re.sub(r"[^a-z0-9]+", " ", cleaned.lower()).strip()
        if early_norm.get(norm_c, 0) >= 2:
            score += 12.0  # title repeated on cover + inner title page
        if norm_c in header_norms:
            score += 60.0  # matches the running page header -> the real book title
        score += _overlap_bonus(cleaned)
        score -= unit_title_penalty
        candidates.append((score, cleaned))

    for hdr in (running_headers or [])[:3]:
        h_clean = collapse_repeated_text(hdr)
        if (
            h_clean
            and 2 <= len(h_clean.split()) <= 10
            and not is_boilerplate_or_toc_noise(h_clean)
            and not _is_front_matter_credit_line(h_clean)
        ):
            candidates.append((50.0 + 45.0 + _overlap_bonus(h_clean), h_clean))

    if candidates:
        candidates.sort(key=lambda pair: pair[0], reverse=True)
        if candidates[0][0] >= 30.0:
            return candidates[0][1]

    return file_title


def _is_front_matter_credit_line(text: str) -> bool:
    """Author / affiliation / department lines that must never become the title."""
    s = text.strip()
    return bool(
        re.match(r"^\(?(?:academic|assistant|associate|professor|dr\.?|prof\.?|mr\.?|mrs\.?|ms\.?)\b", s, re.IGNORECASE)
        or re.search(r"\((?:m\.?a|m\.?sc|m\.?ed|ph\.?d|ugc|b\.?ed)[^)]*\)", s, re.IGNORECASE)
    )


def roman_to_int(roman: str) -> int:
    """Convert a Roman numeral / digit string / number word (e.g. 'IV', '07', 'three') to an integer."""
    s = roman.strip().upper()
    if s.isdigit():
        return int(s)
    if s.lower() in _NUM_WORDS:
        return _NUM_WORDS[s.lower()]
    roman_map = {"I": 1, "V": 5, "X": 10, "L": 50, "C": 100, "D": 500, "M": 1000}
    total = 0
    prev = 0
    for ch in reversed(s):
        val = roman_map.get(ch, 0)
        if val < prev:
            total -= val
        else:
            total += val
        prev = val
    return total if total > 0 else 1


# ---------------------------------------------------------------------------
# Magic-byte format sniffing (never trusts the filename extension)
# ---------------------------------------------------------------------------
FileKind = Literal["docx", "doc", "pdf", "txt", "md", "rtf", "unknown"]
_OLE_MAGIC = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1"
_OLE_PREFIX = b"\xD0\xCF\x11\xE0"
_MD_HEADING_RE = re.compile(r"^\s{0,3}(#{1,6})\s+(.+?)\s*#*\s*$")


def _decode_text_bytes(raw: bytes) -> Optional[str]:
    """Attempt to decode raw bytes as plain text (UTF-8/UTF-16/CP1252). Returns None if binary."""
    if not raw:
        return None
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        try:
            return raw.decode("utf-16")
        except UnicodeDecodeError:
            return None
    if b"\x00" in raw[:8192]:
        return None
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            text = raw.decode(enc)
            sample = text[:4096]
            if not sample.strip():
                return None
            printable = sum(1 for ch in sample if ch.isprintable() or ch in "\r\n\t")
            if printable / max(len(sample), 1) >= 0.85:
                return text
        except UnicodeDecodeError:
            continue
    return None


def _looks_like_markdown(text: str, filename_hint: str = "") -> bool:
    """Detect Markdown content from syntax cues (or explicit .md/.markdown extension)."""
    if filename_hint.lower().endswith((".md", ".markdown")):
        return True
    sample_lines = text[:8192].splitlines()[:120]
    signals = 0
    if any(_MD_HEADING_RE.match(ln) for ln in sample_lines):
        signals += 2
    if any(re.match(r"^\s*```", ln) for ln in sample_lines):
        signals += 1
    if any(re.match(r"^\s*\|.+\|.+\|\s*$", ln) for ln in sample_lines):
        signals += 1
    if any(re.search(r"\*\*[^*\n]{2,60}\*\*", ln) for ln in sample_lines):
        signals += 1
    return signals >= 2


def sniff_format(path: str | Path) -> FileKind:
    """Identify a manuscript format from its magic bytes / content (NOT its extension)."""
    p = Path(path)
    try:
        with p.open("rb") as fh:
            head = fh.read(8192)
    except OSError:
        return "unknown"
    if not head:
        return "unknown"

    if head.startswith((b"PK\x03\x04", b"PK\x05\x06", b"PK\x07\x08")):
        try:
            with zipfile.ZipFile(p) as zf:
                return "docx" if "word/document.xml" in zf.namelist() else "unknown"
        except (zipfile.BadZipFile, OSError):
            return "unknown"
    if head.startswith(_OLE_MAGIC) or head.startswith(_OLE_PREFIX):
        return "doc"
    stripped_head = head.lstrip(b"\xef\xbb\xbf \t\r\n")
    if stripped_head.startswith(b"%PDF"):
        return "pdf"
    if b"%PDF-" in head[:1024] and not _decode_text_bytes(head[:256]):
        return "pdf"  # PDF with leading binary junk before the header
    if stripped_head.startswith(b"{\\rtf"):
        return "rtf"
    decoded = _decode_text_bytes(head)
    if decoded is not None:
        return "md" if _looks_like_markdown(decoded, p.name) else "txt"
    return "unknown"


def extract_document(input_path: str | Path, **kwargs: Any) -> "RawDocument":
    """Universal entry point: detect the format by magic bytes and extract it (see `legacy_converter.extract_any`)."""
    from src.legacy_converter import extract_any

    return extract_any(input_path, **kwargs)


def ensure_docx_path(input_path: str | Path) -> Path:
    """Return a .docx Path, converting legacy .doc files via Word COM or LibreOffice (detected by magic bytes)."""
    path = Path(input_path).resolve()
    if not path.exists():
        raise FileNotFoundError(f"Input file not found: {path}")
    kind = sniff_format(path)
    if kind == "docx":
        return path
    if kind != "doc":
        raise ValueError(f"Unsupported input format '{path.suffix or kind}'. Expected .docx or .doc.")

    tmp_dir = Path(tempfile.mkdtemp(prefix="aisect_doc_conv_"))
    target_docx = tmp_dir / f"{path.stem}.docx"

    if os.name == "nt":
        try:
            import pythoncom
            import win32com.client  # type: ignore

            pythoncom.CoInitialize()
            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            try:
                doc = word.Documents.Open(str(path), ReadOnly=True)
                try:
                    doc.SaveAs2(str(target_docx), FileFormat=16)
                finally:
                    doc.Close(False)
            finally:
                try:
                    word.Quit()
                except Exception:
                    pass
                pythoncom.CoUninitialize()
            if target_docx.exists():
                return target_docx
        except Exception:
            pass

    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        with tempfile.TemporaryDirectory(prefix="lo_prof_") as prof:
            subprocess.run(
                [
                    soffice,
                    f"-env:UserInstallation={Path(prof).resolve().as_uri()}",
                    "--headless",
                    "--convert-to",
                    "docx",
                    "--outdir",
                    str(tmp_dir),
                    str(path),
                ],
                check=True,
                capture_output=True,
                timeout=120,
            )
        if target_docx.exists():
            return target_docx

    safe_rmtree(tmp_dir)
    raise RuntimeError(
        f"Cannot read legacy .doc file '{path.name}' automatically. "
        "Please convert it to .docx using Microsoft Word or LibreOffice first."
    )


def _parse_numbering_formats(docx_path: Path) -> dict[str, str]:
    """Map Word numId -> 'bullet' or 'numbered' by inspecting word/numbering.xml."""
    num_to_kind: dict[str, str] = {}
    try:
        with zipfile.ZipFile(docx_path, "r") as zf:
            if "word/numbering.xml" not in zf.namelist():
                return num_to_kind
            root = ET.fromstring(zf.read("word/numbering.xml"))
    except Exception:
        return num_to_kind

    abstract_to_kind: dict[str, str] = {}
    for abs_num in root.findall(f"{W}abstractNum"):
        abs_id = abs_num.get(f"{W}abstractNumId")
        if not abs_id:
            continue
        kind = "bullet"
        for lvl in abs_num.findall(f"{W}lvl"):
            if lvl.get(f"{W}ilvl", "0") == "0":
                fmt_el = lvl.find(f"{W}numFmt")
                fmt_val = fmt_el.get(f"{W}val", "") if fmt_el is not None else ""
                kind = "bullet" if fmt_val == "bullet" else "numbered"
                break
        abstract_to_kind[abs_id] = kind

    for num_el in root.findall(f"{W}num"):
        num_id = num_el.get(f"{W}numId")
        abs_ref = num_el.find(f"{W}abstractNumId")
        if num_id and abs_ref is not None:
            abs_id = abs_ref.get(f"{W}val", "")
            num_to_kind[num_id] = abstract_to_kind.get(abs_id, "bullet")

    return num_to_kind


def _iter_non_fallback_nodes(root_el: ET._Element, skip_txbx: bool = False):
    """Traverse OOXML element children skipping mc:Fallback (prevents glued WordArt/TextBox duplicates)."""
    for child in root_el:
        if child.tag == f"{MC}Fallback":
            continue
        if skip_txbx and child.tag == f"{W}txbxContent":
            continue
        yield child
        yield from _iter_non_fallback_nodes(child, skip_txbx=skip_txbx)


def _extract_paragraph_hint(
    p_el: ET._Element,
    styles_by_id: dict[str, str],
    num_formats: dict[str, str],
    skip_txbx: bool = False,
) -> tuple[str, StyleHint]:
    """Extract normalized paragraph text and formatting hints from a w:p element."""
    parts: list[str] = []
    for node in _iter_non_fallback_nodes(p_el, skip_txbx=skip_txbx):
        if node.tag == f"{W}t":
            if node.text:
                parts.append(node.text)
        elif node.tag == f"{W}tab":
            parts.append(" ")
        elif node.tag in (f"{W}br", f"{W}cr"):
            parts.append(" ")
    text = collapse_repeated_text("".join(parts))

    p_pr = p_el.find(f"{W}pPr")
    style_id = None
    style_name = None
    alignment = None
    is_list_item = False
    list_type: Optional[Literal["bullet", "numbered"]] = None

    if p_pr is not None:
        p_style = p_pr.find(f"{W}pStyle")
        if p_style is not None:
            style_id = p_style.get(f"{W}val")
            style_name = styles_by_id.get(style_id or "", style_id)
            if style_name and "list" in style_name.lower():
                is_list_item = True
                list_type = "numbered" if "number" in style_name.lower() else "bullet"

        jc = p_pr.find(f"{W}jc")
        if jc is not None:
            alignment = jc.get(f"{W}val")

        num_pr = p_pr.find(f"{W}numPr")
        if num_pr is not None:
            num_id_el = num_pr.find(f"{W}numId")
            num_id = num_id_el.get(f"{W}val") if num_id_el is not None else None
            if num_id and num_id != "0":
                is_list_item = True
                resolved = num_formats.get(num_id, "bullet")
                list_type = "numbered" if resolved == "numbered" else "bullet"

    if not is_list_item and text:
        if text.startswith(("•", "", "▪", "◦", "– ", "- ")):
            is_list_item = True
            list_type = "bullet"

    bold_chars = 0
    italic_chars = 0
    total_chars = 0
    sizes: list[float] = []

    for r_el in _iter_non_fallback_nodes(p_el, skip_txbx=skip_txbx):
        if r_el.tag != f"{W}r":
            continue
        r_txt = "".join(t.text or "" for t in r_el.findall(f"{W}t")).strip()
        if not r_txt:
            continue
        char_len = len(r_txt)
        total_chars += char_len
        r_pr = r_el.find(f"{W}rPr")
        if r_pr is not None:
            b_el = r_pr.find(f"{W}b")
            if b_el is not None and b_el.get(f"{W}val", "true") not in ("0", "false"):
                bold_chars += char_len
            i_el = r_pr.find(f"{W}i")
            if i_el is not None and i_el.get(f"{W}val", "true") not in ("0", "false"):
                italic_chars += char_len
            sz_el = r_pr.find(f"{W}sz")
            if sz_el is not None:
                try:
                    sizes.append(int(sz_el.get(f"{W}val", "0")) / 2.0)
                except ValueError:
                    pass

    is_bold = total_chars > 0 and (bold_chars / total_chars) >= 0.75
    is_italic = total_chars > 0 and (italic_chars / total_chars) >= 0.75
    font_size_pt = max(sizes) if sizes else None

    return text, StyleHint(
        style_name=style_name,
        is_bold=is_bold,
        is_italic=is_italic,
        font_size_pt=font_size_pt,
        is_list_item=is_list_item,
        list_type=list_type,
        alignment=alignment,
    )


def _save_extracted_image(
    img_bytes: bytes,
    out_dir: Path,
    seq_idx: int,
    prefer_jpeg: bool = True,
) -> tuple[str, int, int, bool]:
    """Downscale image (max width 1200px) & save compressed (JPEG Q=80, or PNG if transparent)."""
    out_dir.mkdir(parents=True, exist_ok=True)
    with Image.open(io.BytesIO(img_bytes)) as img:
        orig_w, orig_h = img.size
        if orig_w > IMAGE_EXTRACT_MAX_WIDTH_PX:
            new_h = max(1, round(orig_h * (IMAGE_EXTRACT_MAX_WIDTH_PX / orig_w)))
            img = img.resize((IMAGE_EXTRACT_MAX_WIDTH_PX, new_h), Image.Resampling.BILINEAR)
        width_px, height_px = img.size

        has_alpha = False
        if img.mode == "P" and "transparency" in img.info:
            img = img.convert("RGBA")
            has_alpha = True
        elif img.mode in ("RGBA", "LA"):
            alpha_extrema = img.getchannel("A").getextrema()
            has_alpha = alpha_extrema[0] < 250

        if prefer_jpeg and not has_alpha:
            out_path = out_dir / f"img_{seq_idx:03d}.jpg"
            if img.mode != "RGB":
                img = img.convert("RGB")
            img.save(out_path, format="JPEG", quality=IMAGE_EXTRACT_JPEG_QUALITY)
        else:
            out_path = out_dir / f"img_{seq_idx:03d}.png"
            if img.mode not in ("RGB", "RGBA"):
                img = img.convert("RGBA" if has_alpha else "RGB")
            img.save(out_path, format="PNG")

    is_low_res = orig_w < IMAGE_MIN_RES_WIDTH_PX
    return str(out_path), width_px, height_px, is_low_res


def _iter_body_elements(body_el: ET._Element):
    """Yield direct w:p and w:tbl elements in exact XML document order (unwrapping w:sdt)."""
    for child in body_el:
        if child.tag in (f"{W}p", f"{W}tbl"):
            yield child
        elif child.tag == f"{W}sdt":
            sdt_content = child.find(f"{W}sdtContent")
            if sdt_content is not None:
                yield from _iter_body_elements(sdt_content)


def _iter_txbx_elements(p_el: ET._Element):
    """Yield w:p and w:tbl elements inside any Word text box (w:txbxContent), skipping mc:Fallback."""
    for node in _iter_non_fallback_nodes(p_el, skip_txbx=False):
        if node.tag == f"{W}txbxContent":
            yield from _iter_body_elements(node)


def _extract_cell_text(container_el: ET._Element) -> list[str]:
    """Extract paragraph text and nested tables from a w:tc (or w:sdtContent) in XML order."""
    cell_paras: list[str] = []
    for child in container_el:
        if child.tag == f"{W}p":
            txt = collapse_repeated_text(
                "".join(
                    (n.text or "") if n.tag == f"{W}t" else (" " if n.tag in (f"{W}tab", f"{W}br", f"{W}cr") else "")
                    for n in _iter_non_fallback_nodes(child)
                )
            )
            if txt:
                cell_paras.append(txt)
        elif child.tag == f"{W}tbl":
            nested_rows = _extract_table_rows(child)
            for nrow in nested_rows:
                line = " | ".join(c for c in nrow if c.strip())
                if line:
                    cell_paras.append(line)
        elif child.tag == f"{W}sdt":
            sdt_content = child.find(f"{W}sdtContent")
            if sdt_content is not None:
                cell_paras.extend(_extract_cell_text(sdt_content))
    return cell_paras


def _extract_table_rows(tbl_el: ET._Element) -> list[list[str]]:
    """Extract cell text rows from a w:tbl element (including nested tables and w:sdt controls)."""
    rows: list[list[str]] = []
    for tr_el in tbl_el.findall(f"{W}tr"):
        row_cells: list[str] = []
        for tc_el in tr_el.findall(f"{W}tc"):
            cell_paras = _extract_cell_text(tc_el)
            row_cells.append("\n".join(cell_paras))
        if any(cell.strip() for cell in row_cells):
            rows.append(row_cells)
    return rows


def _match_chapter_heading(
    txt: str,
    pattern: re.Pattern = _CHAPTER_HEADING_RE,
) -> Optional[tuple[str, str]]:
    """Match a chapter/unit heading and filter out prose sentences like 'Chapter 1 explains...'."""
    m = pattern.match(txt)
    if not m or len(txt) >= 160 or _TOC_DOTTED_LINE_RE.match(txt):
        return None
    num_str = m.group(1)
    title_str = collapse_repeated_text((m.group(2) or (m.group(3) if m.lastindex and m.lastindex >= 3 else "") or "").strip())
    if title_str and _CHAPTER_PROSE_VERBS_RE.match(title_str):
        return None
    return num_str, title_str


def _is_toc_table(table_data: list[list[str]]) -> bool:
    """Detect whether a front-matter table is a raw Table of Contents table."""
    if not table_data:
        return False
    flat = " ".join(" ".join(row) for row in table_data[:3]).lower()
    if ("chapter" in flat or "unit" in flat or "module" in flat or "contents" in flat) and len(table_data[0]) in (2, 3):
        return True
    # generic "title ........ page" tables
    rows = [r for r in table_data if len(r) >= 2]
    if len(rows) >= 3 and len(rows) == len(table_data):
        numeric_last = sum(1 for r in rows if re.fullmatch(r"\s*(?:\d{1,4}|[ivxlcdm]{1,6})\s*", r[-1] or "", re.IGNORECASE))
        return numeric_last / len(rows) >= 0.8
    return False


def _is_toc_cluster(blocks: list[RawBlock], idx: int, chapter_re: re.Pattern) -> bool:
    """True only if a chapter-heading match at idx sits inside a TOC/unit listing (no real body prose follows)."""
    if idx + 1 >= len(blocks):
        return False
    seen_paras = 0
    for offset in range(1, min(5, len(blocks) - idx)):
        nxt = blocks[idx + offset]
        if nxt.type == "table":
            return False  # real table after a chapter heading means it's a real chapter, not TOC
        if nxt.type != "paragraph":
            continue
        t = nxt.text.strip()
        if not t:
            continue
        seen_paras += 1
        if _TOC_DOTTED_LINE_RE.match(t) or _TOC_TRAILING_PAGE_RE.match(t):
            return True
        # Only treat as TOC cluster if another chapter heading appears immediately (within 2 paragraphs)
        if seen_paras <= 2 and _match_chapter_heading(t, chapter_re) is not None:
            return True
        # Real prose sentence or long paragraph means this is a genuine chapter body
        if len(t) >= 65 or (t.endswith(".") and len(t.split()) >= 7):
            return False
    return False


# ---------------------------------------------------------------------------
# Chapter boundary strategies (explicit labels -> CONTENTS-guided -> bare sequential numbers)
# ---------------------------------------------------------------------------
_OPENING_RE = re.compile(
    r"^(?:(?:learning|chapter|unit|module|lesson|course)\s+)?(?:objectives?|outcomes?|goals?)\s*:?$"
    r"|^(?:introduction|overview|structure|learning\s+outcomes?)\s*:?$"
    r"|^\d+\.1\.?\s+\S"
    r"|^(?:after|upon)\s+(?:reading|studying|completing|the\s+completion)\b"
    r"|^at\s+the\s+end\s+of\s+this\s+(?:chapter|unit|module|lesson)",
    re.IGNORECASE,
)
_NUM_TITLE_RE = re.compile(r"^\s*0?(\d{1,2})\s*[.)\-\u2013\u2014:]?\s+([A-Z][^\n]{2,110})$")
_UNIT_ONLY_RE = re.compile(
    r"^\s*(?:unit|module)\s*[-\u2013\u2014:#.]?\s*(" + _NUM_TOKEN + r")(?:\s*[:.\-\u2013\u2014]\s*(.+)|\s+([A-Z][^\n]{1,120}))?$",
    re.IGNORECASE,
)
_CONTENTS_NAMES = {"contents", "table of content", "table of contents", "content", "index", "outline"}


def _norm_key(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", " ", (text or "").lower()).strip()


def _median_font(blocks: list[RawBlock]) -> float:
    sizes = [b.style_hint.font_size_pt for b in blocks if b.type == "paragraph" and b.style_hint.font_size_pt and len(b.text) >= 40]
    if not sizes:
        sizes = [b.style_hint.font_size_pt for b in blocks if b.type == "paragraph" and b.style_hint.font_size_pt]
    return float(statistics.median(sizes)) if sizes else 12.0


def _heading_like(blk: RawBlock, med: float) -> bool:
    """Layout evidence that a short paragraph is a heading (style, size, bold, ALL-CAPS)."""
    t = (blk.text or "").strip()
    if not t or len(t) > 140:
        return False
    h = blk.style_hint
    sname = (h.style_name or "").lower()
    if sname.startswith(("heading", "title")):
        return True
    if h.font_size_pt and med and h.font_size_pt >= med * 1.15:
        return True
    if h.is_bold:
        return True
    letters = [c for c in t if c.isalpha()]
    return bool(letters) and (sum(c.isupper() for c in letters) / len(letters)) >= 0.85 and len(t.split()) <= 14


def _opening_follows(blocks: list[RawBlock], k: int, window: int = 10) -> bool:
    """True when an OBJECTIVES / INTRODUCTION / 'n.1' opener appears right after blocks[k]."""
    seen = 0
    for j in range(k + 1, len(blocks)):
        b = blocks[j]
        if b.type != "paragraph":
            continue
        t = collapse_repeated_text(b.text)
        if not t:
            continue
        seen += 1
        if _OPENING_RE.match(t.strip()):
            return True
        if seen >= window:
            break
    return False


def _explicit_boundaries(
    blocks: list[RawBlock], active_re: re.Pattern
) -> tuple[list[dict], list[tuple[str, str]]]:
    """`CHAPTER 1`, `Chapter 02: Title`, `UNIT - 01`, `MODULE 1` ... (skips CONTENTS-page listings)."""
    out: list[dict] = []
    toc_hint: list[tuple[str, str]] = []
    skip_next: Optional[int] = None
    for idx, blk in enumerate(blocks):
        if skip_next == idx or blk.type != "paragraph":
            continue
        txt = collapse_repeated_text(blk.text)
        if not txt or is_junk_line(txt, allow_numbers=True):
            continue
        if active_re is _EXPLICIT_CHAPTER_RE and _match_chapter_heading(txt, _UNIT_OR_MODULE_RE) is not None and len(txt) < 90:
            continue
        matched = _match_chapter_heading(txt, active_re)
        if matched is None:
            continue
        raw_num, raw_title = matched
        if _is_toc_cluster(blocks, idx, active_re):
            toc_hint.append((f"Chapter {raw_num}", raw_title))
            continue
        skip = {idx}
        title = raw_title
        if (not title or is_generic_label(title)) and idx + 1 < len(blocks) and blocks[idx + 1].type == "paragraph":
            next_txt = collapse_repeated_text(blocks[idx + 1].text)
            if (
                next_txt
                and 2 < len(next_txt) < 120
                and not is_generic_label(next_txt)
                and not is_boilerplate_or_toc_noise(next_txt)
                and not _UNIT_OR_MODULE_RE.match(next_txt)
                and not _LONE_NUMBER_RE.match(next_txt)
                and not _OPENING_RE.match(next_txt)
                and not next_txt.lower().startswith(("learning", "objective", "1.1"))
            ):
                title = next_txt
                skip.add(idx + 1)
                skip_next = idx + 1
        out.append({"idx": idx, "raw_num": roman_to_int(raw_num), "title": title, "skip": skip})
    return out, toc_hint


def _toc_entries(blocks: list[RawBlock]) -> tuple[list[tuple[Optional[int], str]], int]:
    """Collect (chapter-number, title) rows from CONTENTS tables. Returns (entries, index of last TOC block)."""
    entries: list[tuple[Optional[int], str]] = []
    last_idx = -1
    for idx, blk in enumerate(blocks):
        if blk.type != "table" or not blk.table_data or not _is_toc_table(blk.table_data):
            continue
        for row in blk.table_data:
            cells = [c.strip() for c in row if c and c.strip()]
            if len(cells) < 2:
                continue
            title_cell = max(
                (c for c in cells if re.search(r"[A-Za-z]{3,}", c) and not re.fullmatch(r"(?:chapter|unit|module)\s*[-:]?\s*\w+", c, re.IGNORECASE)),
                key=len,
                default="",
            )
            if not title_cell:
                continue
            num: Optional[int] = None
            lead = _match_chapter_heading(cells[0], _CHAPTER_HEADING_RE)
            if lead is not None:
                num = roman_to_int(lead[0])
            elif _LONE_NUMBER_RE.match(cells[0]):
                num = int(_LONE_NUMBER_RE.match(cells[0]).group(1))  # type: ignore[union-attr]
            entries.append((num, collapse_repeated_text(title_cell)))
        last_idx = max(last_idx, idx)
    return entries, last_idx


def _toc_guided_boundaries(
    blocks: list[RawBlock],
    toc_titles: list[tuple[Optional[int], str]],
    start_idx: int,
    med: float,
) -> list[dict]:
    """Locate each CONTENTS title as a heading later in the body (fuzzy match, in order)."""
    out: list[dict] = []
    pos = max(start_idx, 0)
    norm_cache: dict[int, str] = {}
    for num, title in toc_titles:
        nt = _norm_key(title)
        if len(nt) < 4:
            continue
        found: Optional[int] = None
        for i in range(pos, len(blocks)):
            b = blocks[i]
            if b.type != "paragraph":
                continue
            raw = b.text
            if not raw or len(raw) > len(title) + 30 or len(raw) < max(4, len(title) - 25):
                continue
            nb = norm_cache.get(i)
            if nb is None:
                t = collapse_repeated_text(raw)
                mt = _match_chapter_heading(t, _CHAPTER_HEADING_RE)
                if mt is not None and mt[1]:
                    t = mt[1]
                nb = norm_cache[i] = _norm_key(t)
            if not nb:
                continue
            sm = difflib.SequenceMatcher(None, nt, nb, autojunk=False)
            if sm.real_quick_ratio() < 0.75 or sm.quick_ratio() < 0.75:
                continue
            ratio = sm.ratio()
            if ratio >= 0.92 or (ratio >= 0.80 and _heading_like(b, med)):
                found = i
                break
        if found is None:
            continue
        skip = {found}
        idx = found
        if found - 1 >= 0 and blocks[found - 1].type == "paragraph" and _LONE_NUMBER_RE.match(blocks[found - 1].text or ""):
            idx = found - 1
            skip.add(idx)
        out.append({"idx": idx, "raw_num": num, "title": collapse_repeated_text(blocks[found].text), "skip": skip})
        pos = found + 1
    return out


def _numeric_boundaries(blocks: list[RawBlock], med: float) -> list[dict]:
    """Bare sequential chapter numbers: `1` / `Title` / `OBJECTIVES` ... then `2` / `Title` / `OBJECTIVES` ..."""
    cands: list[dict] = []
    n = len(blocks)
    for i, b in enumerate(blocks):
        if b.type != "paragraph":
            continue
        t = collapse_repeated_text(b.text)
        if not t:
            continue
        m = _LONE_NUMBER_RE.match(t)
        title: Optional[str] = None
        skip = {i}
        k = i
        strong = False
        if m:
            num = int(m.group(1))
            j = i + 1
            while j < n and blocks[j].type != "paragraph" and j - i <= 3:
                j += 1
            if j >= n or blocks[j].type != "paragraph":
                continue
            tt = collapse_repeated_text(blocks[j].text)
            if (
                not tt
                or not (3 <= len(tt) <= 120)
                or _LONE_NUMBER_RE.match(tt)
                or _OPENING_RE.match(tt)
                or is_generic_label(tt)
                or tt.endswith((".", ",", ";"))
            ):
                continue
            title, k = tt, j
            skip.add(j)
            h = b.style_hint
            strong = bool((h.font_size_pt and h.font_size_pt >= med * 1.4) or h.is_bold)
        else:
            m2 = _NUM_TITLE_RE.match(t)
            if not m2 or re.match(r"^\s*\d+\.\d", t):
                continue
            h = b.style_hint
            big = bool(
                (h.font_size_pt and h.font_size_pt >= med * 1.3)
                or (h.style_name or "").lower().startswith(("heading 1", "title"))
            )
            if not big:
                continue
            num, title = int(m2.group(1)), m2.group(2).strip()
            strong = True
        if not _opening_follows(blocks, k):
            continue
        cands.append({"idx": i, "raw_num": num, "title": title, "skip": skip, "strong": strong})

    best: list[dict] = []
    for s in range(len(cands)):
        chain = [cands[s]]
        for c in cands[s + 1:]:
            if c["raw_num"] == chain[-1]["raw_num"] + 1:
                chain.append(c)
        if len(chain) > len(best):
            best = chain
    if len(best) >= 2 or (len(best) == 1 and best[0]["strong"]):
        return best
    return []


def _drop_outline_runs(blocks: list[RawBlock]) -> list[RawBlock]:
    """Remove chapter 'outline pages' (STRUCTURE / OBJECTIVES / 1.1 .. 1.5 / SUMMARY lists) whose numbered
    headings re-appear later as real section headings, so they never duplicate inside the chapter."""
    n = len(blocks)
    if n < 8:
        return blocks
    num_re = re.compile(r"^\s*\d+\.\d+(?:\.\d+)*\.?\s+\S")
    keys_after: list[set[str]] = [set() for _ in range(n + 1)]
    acc: set[str] = set()
    for i in range(n - 1, -1, -1):
        keys_after[i] = set(acc)
        b = blocks[i]
        if b.type == "paragraph":
            t = collapse_repeated_text(b.text)
            if len(t) <= 140:
                acc.add(_norm_key(re.sub(r"^\s*\d+(?:\.\d+)*\.?\s*", "", t)))

    drop: set[int] = set()
    i = 0
    while i < n:
        j = i
        run_numbered: list[str] = []
        while j < n and blocks[j].type == "paragraph":
            t = collapse_repeated_text(blocks[j].text)
            words = len(t.split())
            if not t or len(t) > 110 or words > 14:
                break
            is_num = bool(num_re.match(t))
            if not is_num and t.endswith((".", "?", "!")) and not _LONE_NUMBER_RE.match(t):
                break
            if is_num:
                run_numbered.append(_norm_key(re.sub(r"^\s*\d+(?:\.\d+)*\.?\s*", "", t)))
            j += 1
        if len(run_numbered) >= 3 and j - i >= 3:
            later = keys_after[j - 1] if j - 1 < n else set()
            hits = sum(1 for k in run_numbered if k and k in later)
            if hits / len(run_numbered) >= 0.8:
                drop.update(range(i, j))
        i = max(j, i + 1)
    return [b for k, b in enumerate(blocks) if k not in drop]


def _tidy_chunk_blocks(blocks: list[RawBlock], chapter_title: str, med: float, cut_unit_tail: bool) -> list[RawBlock]:
    """Per-chapter hygiene: cut trailing UNIT divider stubs, strip junk/page numbers/outline duplicates."""
    if cut_unit_tail and len(blocks) >= 2:
        n = len(blocks)
        for k in range(max(0, n - 8), n):
            b = blocks[k]
            if b.type != "paragraph" or len(b.text) >= 90:
                continue
            t = collapse_repeated_text(b.text)
            if _match_chapter_heading(t, _UNIT_ONLY_RE) is not None and _heading_like(b, med):
                tail = blocks[k + 1 :]
                has_real_tail_content = any(
                    tb.type == "table"
                    or (tb.type == "paragraph" and (len(tb.text.strip()) >= 80 or tb.style_hint.is_list_item))
                    for tb in tail
                )
                if not has_real_tail_content:
                    blocks = blocks[:k]
                    break

    kept: list[RawBlock] = []
    for b in blocks:
        if b.type == "paragraph":
            t = collapse_repeated_text(b.text)
            if is_junk_line(t):
                continue
            b.text = t
        kept.append(b)

    kept = _drop_outline_runs(kept)

    title_key = _norm_key(chapter_title)
    out: list[RawBlock] = []
    seen_body = 0
    for b in kept:
        if b.type == "paragraph":
            if seen_body < 6 and title_key and _norm_key(_PARTICIPANT_FOR_PREFIX_RE.sub("", b.text)) == title_key:
                continue  # repeated chapter title (title page + first page)
            if len(b.text) >= 60:
                seen_body += 1
        out.append(b)
    return out


def _looks_like_toc_row(t: str) -> bool:
    if len(t) > 110 or len(t.split()) > 14:
        return False
    if _TOC_DOTTED_LINE_RE.match(t) or _TOC_TRAILING_PAGE_RE.match(t):
        return True
    if re.match(r"^\s*(?:(?:chapter|unit|module)\s*\w+|\d+(?:\.\d+)*\.?)\s*[:.\-\u2013\u2014]?\s*\S", t, re.IGNORECASE):
        return not (t.endswith(".") and len(t.split()) >= 8)
    return False


def _strip_front_matter(blocks: list[RawBlock], inferred_title: str) -> list[RawBlock]:
    """Conservative front-matter cleanup for single-chapter or pre-boundary content (ZERO drop of real prose/images)."""
    out: list[RawBlock] = []
    title_key = _norm_key(inferred_title)
    in_toc = False
    toc_rows_skipped = 0
    toc_first: Optional[str] = None
    last_row: Optional[RawBlock] = None
    started = False
    for b in blocks:
        if started:
            out.append(b)
            continue
        if b.type == "image":
            # Keep content images intact; cover image is filtered explicitly by cover_image_path if needed
            out.append(b)
            continue
        if b.type == "table":
            if _is_toc_table(b.table_data or []):
                in_toc = False
                continue
            started = True
            out.append(b)
            continue
        t = collapse_repeated_text(b.text)
        if not t:
            continue
        low = t.lower().strip(" :")
        if low in _CONTENTS_NAMES:
            in_toc, toc_first, last_row, toc_rows_skipped = True, None, None, 0
            continue
        if in_toc:
            if toc_rows_skipped < 35 and _looks_like_toc_row(t):
                key = _norm_key(re.sub(r"^\s*\d+(?:\.\d+)*\.?\s*", "", re.sub(r"\.{3,}.*$", "", t)))
                if toc_first is None:
                    toc_first = key
                elif key == toc_first:
                    in_toc, started = False, True
                    out.append(b)
                    continue
                last_row = b
                toc_rows_skipped += 1
                continue
            in_toc = False
            started = True
            if last_row is not None and _OPENING_RE.match(collapse_repeated_text(last_row.text)):
                out.append(last_row)
            out.append(b)
            continue
        stripped = _PARTICIPANT_FOR_PREFIX_RE.sub("", t).strip()
        if (
            is_boilerplate_or_toc_noise(t)
            or is_boilerplate_or_toc_noise(stripped)
            or _is_front_matter_credit_line(t)
            or is_junk_line(t)
            or _norm_key(stripped) == title_key
        ):
            continue
        started = True
        out.append(b)
    return out


def _blocks_char_count(blocks: list[RawBlock]) -> int:
    """Count total non-empty text characters across paragraphs and table cells."""
    total = 0
    for b in blocks:
        if b.type == "paragraph":
            total += len(b.text or "")
        elif b.type == "table" and b.table_data:
            for row in b.table_data:
                for cell in row:
                    total += len(cell or "")
    return total


def _log_extraction_summary(blocks: list[RawBlock], source_filename: str = "") -> None:
    """Print and log a concise 1-line summary of extracted content counts."""
    n_paras = sum(1 for b in blocks if b.type == "paragraph")
    n_tables = sum(1 for b in blocks if b.type == "table")
    n_images = sum(1 for b in blocks if b.type == "image")
    total_chars = _blocks_char_count(blocks)
    msg = f"Extracted: {n_paras} paragraphs, {n_tables} tables, {n_images} images, {total_chars} total chars"
    if source_filename:
        logger.info("[%s] %s", source_filename, msg)
    else:
        logger.info("%s", msg)
    print(msg)


def _split_into_chapters(
    blocks: list[RawBlock],
    source_filename: str,
    running_headers: Optional[list[str]] = None,
) -> tuple[str, Optional[str], list[tuple[str, str]], list[ChapterRawChunk]]:
    """Identify cover image, front-matter TOC, smart subject title, and split blocks by chapter.

    Strategy order (first that yields a convincing chapter list wins):
      1. explicit labels  (`CHAPTER 1`, `Chapter 02`, `UNIT - 01`, `MODULE 1` ...)
      2. CONTENTS-guided  (titles from the CONTENTS table located as headings in the body)
      3. bare sequential chapter numbers (`1`, `2` ... `8`) + title + OBJECTIVES/INTRODUCTION
      4. unit / module headings as chapters, else a single chapter
    Everything before the first chapter (cover, address block, CONTENTS) is excluded.
    """
    _log_extraction_summary(blocks, source_filename)
    inferred_title = infer_subject_title_smart(blocks, source_filename, running_headers)
    med = _median_font(blocks)

    explicit_re = _EXPLICIT_CHAPTER_RE
    explicit, toc_hint = _explicit_boundaries(blocks, explicit_re)
    toc_entries, toc_last = _toc_entries(blocks)
    toc_titled = [(n_, t_) for n_, t_ in toc_entries if t_]
    for n_, t_ in toc_titled:
        toc_hint.append((f"Chapter {n_}" if n_ else "Chapter", t_))

    guided: list[dict] = []
    if len(toc_titled) >= 2:
        guided = _toc_guided_boundaries(blocks, toc_titled, toc_last + 1, med)
        if len(guided) < max(2, int(0.6 * len(toc_titled))):
            guided = []

    numeric = _numeric_boundaries(blocks, med) if (len(explicit) < 2) else []

    boundaries: list[dict] = []
    explicit_mode = False
    if len(explicit) >= 2 and not (guided and len(guided) >= 1.5 * len(explicit)):
        boundaries, explicit_mode = explicit, True
    elif guided:
        boundaries = guided
    elif len(numeric) >= 2:
        boundaries = numeric
    elif len(explicit) == 1:
        boundaries, explicit_mode = explicit, True
    elif numeric:
        boundaries = numeric
    else:
        unit_like, _ = _explicit_boundaries(blocks, _CHAPTER_HEADING_RE)
        if unit_like:
            boundaries = unit_like

    # collapse duplicate headings: same raw number as the previous chapter + same title / empty page
    cleaned: list[dict] = []
    for bd in boundaries:
        if cleaned:
            prev = cleaned[-1]
            same_num = bd["raw_num"] is not None and bd["raw_num"] == prev["raw_num"]
            same_title = _norm_key(bd["title"] or "") == _norm_key(prev["title"] or "") and bool(bd["title"])
            if same_num and (same_title or (bd["idx"] - prev["idx"]) <= 3):
                prev["skip"] |= bd["skip"]
                if not prev["title"] and bd["title"]:
                    prev["title"] = bd["title"]
                continue
        cleaned.append(bd)
    boundaries = cleaned

    cover_image_path: Optional[str] = None
    chapters: list[ChapterRawChunk] = []

    if boundaries:
        first_idx = boundaries[0]["idx"]
        pre_blocks = blocks[:first_idx]
        for blk in pre_blocks:
            if blk.type == "image" and cover_image_path is None and not blk.watermark_suspected:
                cover_image_path = blk.image_path

        # ZERO-DROP GUARD: Never discard substantial real body content before the first chapter boundary
        # (e.g., if Chapter 1 had no explicit header and Chapter 2 was first matched, or a late marker appeared).
        pre_cleaned = _strip_front_matter(pre_blocks, inferred_title)
        pre_cleaned = [
            b for b in pre_cleaned
            if not (b.type == "image" and b.image_path == cover_image_path)
            and not (b.type == "table" and _is_toc_table(b.table_data or []))
        ]
        # Exclude pure preface/acknowledgement/foreword front matter before an explicit Chapter 1
        pre_first_text = next((b.text.strip().lower() for b in pre_cleaned if b.type == "paragraph" and b.text.strip()), "")
        is_explicit_front_matter = bool(
            re.match(r"^(?:preface|foreword|acknowledg|about\s+this|table\s+of\s+contents|contents|syllabus|course\s+overview)\b", pre_first_text)
        )
        pre_body_paras = [
            b for b in pre_cleaned
            if b.type == "paragraph"
            and len(b.text.strip()) >= 65
            and not is_boilerplate_or_toc_noise(b.text)
            and not _is_front_matter_credit_line(b.text)
        ]
        pre_body_chars = _blocks_char_count(pre_body_paras) + sum(
            _blocks_char_count([b]) for b in pre_cleaned if b.type == "table"
        )
        total_doc_chars = max(_blocks_char_count(blocks), 1)
        first_raw_num = boundaries[0]["raw_num"] or 1
        preserve_pre = (
            bool(pre_cleaned)
            and not is_explicit_front_matter
            and (
                (first_raw_num > 1 and pre_body_chars >= 120)
                or (pre_body_chars >= 450 and (pre_body_chars / total_doc_chars) >= 0.25)
            )
        )
        if preserve_pre:
            pre_title = inferred_title if not is_generic_label(inferred_title) else _clean_filename_title(source_filename)
            pre_body = _tidy_chunk_blocks(pre_cleaned, pre_title, med, cut_unit_tail=False)
            if pre_body:
                chapters.append(ChapterRawChunk(chapter_number=1, chapter_title=pre_title, blocks=pre_body))

        last_num = chapters[-1].chapter_number if chapters else 0
        for bi, bd in enumerate(boundaries):
            end = boundaries[bi + 1]["idx"] if bi + 1 < len(boundaries) else len(blocks)
            raw_num = bd["raw_num"]
            chap_num = raw_num if (raw_num and raw_num > last_num) else last_num + 1
            last_num = chap_num
            body = [b for k, b in enumerate(blocks[bd["idx"]:end], start=bd["idx"]) if k not in bd["skip"]]
            title = collapse_repeated_text(bd["title"] or "")
            if not title or is_generic_label(title):
                title = f"Chapter {chap_num}"
            body = _tidy_chunk_blocks(body, title, med, cut_unit_tail=True)
            if not any(b.type != "image" for b in body) and bi + 1 < len(boundaries):
                continue  # heading-only stub (e.g. a divider page); skip it
            chapters.append(ChapterRawChunk(chapter_number=chap_num, chapter_title=title, blocks=body))
        # renumber to a gap-free strictly increasing sequence if collisions happened after skipping stubs
        seen_n: set[int] = set()
        for ch in chapters:
            while ch.chapter_number in seen_n:
                ch.chapter_number += 1
            seen_n.add(ch.chapter_number)

    if not chapters:
        content_blocks = _strip_front_matter(blocks, inferred_title)
        # Only treat an early image as cover_image_path if there are multiple images or it sits before the first prose
        first_prose_idx = next((i for i, b in enumerate(blocks) if b.type == "paragraph" and len(b.text.strip()) >= 60), len(blocks))
        for i, b in enumerate(blocks[:first_prose_idx]):
            if b.type == "image" and cover_image_path is None and not b.watermark_suspected:
                cover_image_path = b.image_path
                break
        if cover_image_path:
            content_blocks = [b for b in content_blocks if not (b.type == "image" and b.image_path == cover_image_path)]
        chap_title = inferred_title if not is_generic_label(inferred_title) else _clean_filename_title(source_filename)
        content_blocks = _tidy_chunk_blocks(content_blocks, chap_title, med, cut_unit_tail=False)
        chapters.append(ChapterRawChunk(chapter_number=1, chapter_title=chap_title, blocks=content_blocks))

    return inferred_title, cover_image_path, toc_hint, chapters


# ---------------------------------------------------------------------------
# PDF Readability / Gibberish + Instant Font-Shift Auto-Decoder + Fast OCR
# ---------------------------------------------------------------------------
def is_readable_page_text(text: str) -> tuple[bool, str]:
    """Verify whether extracted PDF page text is valid readable prose vs blank or gibberish encoding."""
    stripped = (text or "").strip()
    non_ws = re.sub(r"\s+", "", stripped)
    if not non_ws:
        return False, "blank_or_image_only"

    symbol_glued_tokens = len(re.findall(r"[)\]}@#$%^&*_~`\\|][A-Za-z]{2,}", stripped))
    words = re.findall(r"[A-Za-z]{2,}", stripped)
    low_words = [w.lower() for w in words]
    common_hits = sum(1 for w in low_words if w in _COMMON_ENGLISH_WORDS)

    if (
        (symbol_glued_tokens >= 3 or (symbol_glued_tokens >= 1 and len(words) <= 6))
        and (len(words) == 0 or common_hits / len(words) < 0.15)
    ):
        return False, "corrupted_font_encoding"

    if len(non_ws) < 20:
        return False, "blank_or_image_only"

    bad_chars = sum(1 for c in non_ws if c == "\ufffd" or ord(c) < 32)
    if bad_chars / len(non_ws) > 0.05:
        return False, "replacement_or_control_chars"

    alpha_cnt = sum(1 for c in non_ws if c.isalpha())
    std_punct = set(".,;:!?\"'()-/%&[]0123456789+-=*•●▪◦–—")
    weird_sym_cnt = sum(1 for c in non_ws if not c.isalpha() and c not in std_punct)
    if alpha_cnt / len(non_ws) < 0.48 or weird_sym_cnt / len(non_ws) > 0.14:
        return False, "corrupted_symbol_ratio"

    if len(words) >= 4:
        vowel_ok = sum(1 for w in low_words if any(v in w for v in "aeiouy"))
        long_all_caps = sum(1 for w in words if len(w) >= 9 and w.isupper())
        if len(words) >= 12 and common_hits / len(low_words) < 0.06 and vowel_ok / len(low_words) < 0.75:
            return False, "unreadable_word_distribution"
        if common_hits == 0 and (vowel_ok / len(low_words) < 0.70 or long_all_caps >= 3):
            return False, "corrupted_font_encoding"

    return True, "ok"


_IMPOSSIBLE_BIGRAMS = {
    "xq", "qz", "qj", "qx", "jq", "jx", "jz", "zx", "zj", "zq", "vj", "vx", "vz",
    "wx", "wq", "wj", "kv", "kx", "kz", "fq", "fz", "bx", "bz", "px", "pz", "dx",
    "gx", "hx", "mx", "nx", "rx", "sx", "tx", "vq", "vw", "wy", "zr", "zh", "lj",
    "vk", "xwv", "zgh", "hud", "uuk", "ljh", "lh", "hv", "ej", "uvc", "xyz", "krd",
}
_KNOWN_ACRONYMS = {
    "WHO", "BMI", "IBW", "CHO", "HFSS", "FSSAI", "BIS", "ISI", "FPO", "PFA", "FDA",
    "USDA", "ICMR", "NIN", "RDA", "ORS", "UNICEF", "DNA", "RNA", "ATP", "HDL",
    "LDL", "VLDL", "BMR", "PEM", "SAM", "MAM", "GI", "GL", "IU", "KCAL", "AIDS", "HIV",
    "BP", "SBP", "DBP", "FPG", "PP", "DM", "CHD", "CAD", "HBV", "HCV", "HDV", "HAV",
    "HEV", "SFT", "TB", "OGTT", "HBA1C", "TG", "IDDM", "NIDDM", "T2DM", "GERD", "DOTS",
    "HCL", "ECG", "EEG", "MRI", "CT", "CBC", "RBC", "WBC", "HB", "ESR", "CRP",
    "PDF", "DOC", "DOCX", "URL", "ISBN", "MCQ", "MCQS", "UNIT", "CHAPTER", "NOTES",
    "TABLE", "FIGURE", "AGMARK", "AG", "MARK", "GM", "GMO", "ISO", "HACCP", "GMP",
    "COVID", "SARS", "CBSE", "AISECT", "NCERT", "UGC", "NET", "PHD", "BPL", "APL",
    "ICDS", "MDM", "NNMB", "NFHS", "RCH", "NRHM", "NHM", "PHC", "CHC", "ASHA", "ANM",
    "IPR", "WIPO", "TRIPS", "WTO", "UPOV", "PPVFR", "TKDL", "CBD", "ECCE", "ECE",
    "HTML", "CSS", "SQL", "API", "HTTP", "HTTPS", "JSON", "XML", "CSV", "CPU", "GPU",
    "RAM", "ROM", "OS", "IDE", "GUI", "CLI", "TCP", "UDP", "IP", "DNS", "SSH", "FTP",
    "SEO", "SEM", "CTR", "CPC", "ROI", "KPI", "KPIS", "CRM", "ERP", "SAAS", "AI", "ML",
    "NLP", "LLM", "INT", "STR", "BOOL", "FLOAT", "ELIF", "DEF", "TRUE", "FALSE", "NONE",
    "WIFI", "VPN", "MFA", "OTP", "PIN", "ATM", "UPI", "KYC", "SMS",
}

_MEDICAL_SHORT_ACRONYMS = {
    "BP", "SBP", "DBP", "FPG", "PP", "DM", "CHD", "CAD", "HBV", "HCV", "HDV",
    "HAV", "HEV", "SFT", "BMI", "ORS", "TB", "HIV", "FSSAI", "HFSS", "CHO",
    "WHO", "RDA", "IBW", "BMR", "PEM", "HDL", "LDL", "VLDL", "HBA1C", "OGTT",
}


def _apply_cmap_delta(text: str, delta: int) -> str:
    """Apply an integer ASCII glyph-shift delta while preserving literal spaces and common ligatures."""
    out: list[str] = []
    for ch in text:
        if ch in (" ", "\n", "\r"):
            out.append(ch)
        elif ch == "\xbf":  # broken fi ligature in Windows Type1/CID fonts
            out.append("fi")
        elif ch == "\xc0":  # broken fl ligature ('À', e.g. '&RUQÀDNHV' -> 'Cornflakes')
            out.append("fl")
        elif ch == "\xb3" or ch == "\xb4":
            out.append('"')
        elif ch in ("\xb6", "\xb5"):
            out.append("'")
        elif ch == "\xb1":
            out.append("-")
        elif ch == "\t" and delta == 29:
            out.append("&")
        else:
            o = ord(ch)
            if 32 <= o + delta <= 126:
                out.append(chr(o + delta))
            else:
                out.append(ch)
    return "".join(out)


def _has_corrupted_wrapper(word: str) -> bool:
    """Reject candidate shifts that turn punctuation into broken wrappers like `'GAU(` or `'RES(`."""
    if not word:
        return True
    # Unmatched parentheses or quotes directly glued to uppercase/word letters
    if word.count("(") != word.count(")") or word.count("[") != word.count("]"):
        return True
    if word.endswith(("(", "[")) or word.startswith((")", "]")):
        return True
    if re.search(r"[A-Za-z][(\[{]", word) or re.search(r"[\])\}][A-Za-z]", word):
        return True
    return False


def _english_word_score(word: str) -> float:
    """Fast offline plausibility score for a decoded English word or medical acronym."""
    if not word or _has_corrupted_wrapper(word):
        return -10.0
    # Parenthesized known medical/domain acronym: e.g. '(FPG)', '(PP)', '(BP)', '(HBV)', '(BMI)'
    if len(word) >= 4 and word.startswith("(") and word.endswith(")") and word[1:-1] in _KNOWN_ACRONYMS:
        return 10.0
    # Strip trailing punctuation for scoring
    core = word.strip(".,;:!?\"'()-")
    if not core:
        return -5.0
    if core in _KNOWN_ACRONYMS and core.isupper():
        return 8.5 if core in _MEDICAL_SHORT_ACRONYMS else 6.5
    if not all(c.isalpha() or c in "-'" for c in core):
        return -6.0
    low = core.lower()
    letters = [c for c in low if c.isalpha()]
    if len(letters) < 2:
        return -4.0
    vowels = sum(1 for c in letters if c in "aeiouy")
    v_ratio = vowels / len(letters)
    if vowels == 0:
        return -8.0
    score = 0.0
    if low in _COMMON_ENGLISH_WORDS:
        score += 5.5
    # Natural English shape: all-lowercase, Title-Case, or ALL-UPPERCASE (headings!)
    if core.islower() or (core[0].isupper() and core[1:].islower()) or core.isupper():
        score += 2.5
    else:
        score -= 2.5
    if 0.22 <= v_ratio <= 0.68:
        score += 2.0
    elif v_ratio < 0.18:
        score -= 3.0
    # Penalize impossible consonant clusters / bigrams
    for bg in _IMPOSSIBLE_BIGRAMS:
        if bg in low:
            score -= 4.0
    if re.search(r"[bcdfghjklmnpqrstvwxz]{4,}", low):
        score -= 3.5
    return score


_COMMON_SHORT_UPPER = {
    "IN", "ON", "AT", "TO", "OF", "BY", "OR", "AS", "IS", "BE", "WE", "HE", "IT", "AN", "NO",
    "SO", "UP", "IF", "DO", "GO", "MY", "US", "AM", "VS", "SR",
    "THE", "AND", "FOR", "ARE", "WAS", "HAS", "HAD", "CAN", "MAY", "ALL", "ONE", "TWO", "PER",
    "DAY", "FAT", "OIL", "TEA", "EGG", "RED", "LOW", "RAW", "DRY", "KEY", "NOT", "BUT", "YOU",
    "OUR", "OUT", "USE", "NEW", "OLD", "AGE", "EAT", "AIR", "SUN", "GAS", "ICE", "JAM", "NUT",
    "SOY", "PEA", "OAT", "RYE", "MAN", "MEN", "BOY", "YES", "WHO", "WHY", "HOW", "ANY", "FEW",
    "SET", "TOP", "END", "WAY", "JOB", "LAW", "TAX", "FEE", "PAY", "BUY", "RUN", "ADD", "SUM",
    "MAX", "MIN", "AVG", "STD", "REF", "FIG", "TAB", "SEC", "VOL", "NO.", "ETC",
    "FOOD", "DIET", "MILK", "SALT", "FATS", "OILS", "MEAT", "FISH", "EGGS", "NUTS", "RICE",
    "CORN", "SOUP", "MEAL", "FAST", "CARE", "RISK", "BODY", "CELL", "IRON", "ZINC", "BONE",
    "SKIN", "HAIR", "EYES", "LUNG", "GUT", "ACID", "BASE", "TIME", "LIFE", "WORK", "HOME",
    "SAFE", "PURE", "GOOD", "BEST", "HIGH", "SOFT", "COLD", "WARM", "HEAT", "BOIL", "TEST",
    "DATA", "UNIT", "PART", "TYPE", "FORM", "LIST", "NOTE", "TEXT", "CODE", "FILE", "USER",
    "NAME", "DATE", "YEAR", "WEEK", "HOUR", "AREA", "RATE", "GOAL", "PLAN", "STEP", "RULE",
}


def _is_cmap29_symbol_acronym(core: str) -> Optional[str]:
    """Decode isolated +29 CMap-shifted medical acronyms made of symbols/digits (e.g. '+%9' -> 'HBV').

    Never alters pure numbers or percentages like '33', '256', '7%', '+5%'.
    """
    if not (2 <= len(core) <= 6):
        return None
    if re.fullmatch(r"[+\-]?\d+(?:[.,:/\-]\d+)*%?", core):
        return None
    if not any(c in "+%&')(*$," for c in core):
        return None
    dec = _apply_cmap_delta(core, 29)
    return dec if dec in _MEDICAL_SHORT_ACRONYMS else None


def _is_shifted_medical_acronym(core: str) -> bool:
    """True if an uppercase 2-5 char non-English token or CMap29 symbol token decodes to a medical acronym."""
    if _is_cmap29_symbol_acronym(core) is not None:
        return True
    if not core.isupper() or not (2 <= len(core) <= 5):
        return False
    if core in _KNOWN_ACRONYMS or core in _COMMON_SHORT_UPPER or core.lower() in _COMMON_ENGLISH_WORDS:
        return False
    for d in (-3, 29):
        if _apply_cmap_delta(core, d) in _MEDICAL_SHORT_ACRONYMS:
            return True
    return False


def _is_already_clean_word(tok: str) -> bool:
    """True if token is already clean normal English/number/code/acronym (must NOT be shifted)."""
    if not tok:
        return True
    if len(tok) >= 4 and tok.startswith("(") and tok.endswith(")") and tok[1:-1] in _KNOWN_ACRONYMS:
        return True
    # Protect code identifiers, paths, emails, URLs, assignments (snake_case, foo(), a=b, https://)
    if any(ch in tok for ch in ("_", "=", "@")) or tok.startswith(("http://", "https://", "www.")):
        return True
    if re.fullmatch(r"[A-Za-z][A-Za-z0-9_]*\(\)", tok):
        return True
    # Reject symbol-wrapped shifted tokens like "'EOF(", "'OO(", "-GU.", ".KRD", ":NOXYZ", "&RUQÀDNHV"
    if "\xbf" in tok or "\xc0" in tok or any(ord(c) < 32 for c in tok):
        return False
    if re.match(r"^[.:'\-/&)[\\\]@#$%^&*_~`\\|+<=][A-Za-z]{2,}", tok):
        return False
    core = tok.strip(".,;:!?\"'()-[]")
    if not core:
        return True
    if re.fullmatch(r"\d+(?:[.,:/\-]\d+)*%?", core):
        return True
    if core.upper() in _KNOWN_ACRONYMS:
        return True
    if _is_shifted_medical_acronym(core):
        return False
    # Normal lowercase or Title-Case English word with only letters/hyphen/apostrophe
    if re.fullmatch(r"[A-Za-z][a-z'\-]+", core):
        low = core.lower()
        letters = [c for c in low if c.isalpha()]
        if len(letters) <= 2 or (any(c in "aeiouy" for c in letters) and not any(bg in low for bg in _IMPOSSIBLE_BIGRAMS)):
            return True
    # Normal ALL-UPPERCASE English word (e.g. METHODS, DISORDERS, OVER, WEIGHT, OBESITY, COOKING)
    if re.fullmatch(r"[A-Z]{2,}", core):
        low = core.lower()
        vowels = sum(1 for c in low if c in "aeiouy")
        has_bad_bg = any(bg in low for bg in _IMPOSSIBLE_BIGRAMS) or bool(re.search(r"[bcdfghjklmnpqrstvwxz]{4,}", low))
        if not has_bad_bg and vowels >= 1 and (vowels / len(low)) >= 0.28 and not re.search(r"([a-z])\1\1", low):
            return True
    return False


def _text_looks_garbled_for_shift(text: str) -> bool:
    """True only when a span/line genuinely exhibits CMap/Caesar gibberish signals (safe for clean PDFs)."""
    if not text or len(text) < 2:
        return False
    if "\xbf" in text or "\xc0" in text or any(ord(c) < 32 and c not in "\n\r\t" for c in text):
        return True
    # Symbol-glued letters like )RUWKH, 'LDUUKHD, /XQFK, .KRD, :NOXYZ, 'EOF(, -GU., &RUQÀDNHV
    if re.search(r"(?:^|\s)[.:'\-/\)}\]@#$%^&*~`\\|+<=][A-Za-z]{2,}", text):
        return True
    # Digit-glued gibberish like 1xwv, 7KLUVW, 0LON (excluding units/ordinals like 1200kcal, 2nd, 10mg)
    for m in re.finditer(r"\b\d[A-Za-z]{3,}\b", text):
        tok = m.group(0).lower()
        if not re.fullmatch(r"\d+(?:st|nd|rd|th|mg|ml|gm|kg|cm|mm|kcal|cal|ghz|mhz|mb|gb|tb|px|pt)", tok):
            return True
    # Short shifted medical acronyms (2-5 chars) like 'ES'->'BP', 'VES'->'SBP', 'ISJ'->'FPG', 'FKG'->'CHD', '+%9'->'HBV'
    tokens = [t.strip(".,;:!?\"'()-[]") for t in text.split() if t.strip(".,;:!?\"'()-[]")]
    if tokens and len(tokens) <= 6:
        for tk in tokens:
            if _is_cmap29_symbol_acronym(tk) is not None:
                return True
            if tk.isupper() and 2 <= len(tk) <= 5 and tk not in _KNOWN_ACRONYMS:
                # Check if shifting by -3 or +29 yields a known medical acronym
                for d in (-3, 29):
                    dec = _apply_cmap_delta(tk, d)
                    if dec in _MEDICAL_SHORT_ACRONYMS and tk.lower() not in _COMMON_ENGLISH_WORDS:
                        # Avoid altering clean English 2-3 letter uppercase words like "WE", "KEY" unless context is garbled
                        if len(tk) >= 3 and tk.lower() not in {"key", "for", "and", "the", "are", "was", "has", "had", "can", "may", "all", "one", "two", "per", "day", "fat", "oil", "tea", "egg", "red", "low", "raw", "dry"}:
                            return True
                        if len(tk) == 2 and tk.lower() not in {"in", "on", "at", "to", "of", "by", "or", "as", "is", "be", "we", "he", "it", "an", "no", "so", "up", "if", "do", "go", "my", "us", "am"}:
                            return True
    # Check low English readability / consonant-heavy gibberish words
    words = re.findall(r"[A-Za-z]{4,}", text)
    if words:
        bad = 0
        for w in words:
            if w.upper() in _KNOWN_ACRONYMS:
                continue
            lw = w.lower()
            vowels = sum(1 for c in lw if c in "aeiouy")
            if vowels == 0 or (vowels / len(lw)) < 0.16 or any(bg in lw for bg in _IMPOSSIBLE_BIGRAMS):
                bad += 1
        if bad >= 1 and (bad / len(words)) >= 0.34:
            return True
    return False


def _repair_shifted_token(tok: str, allow_plus29: bool = True, preferred_delta: Optional[int] = None) -> str:
    """Repair a single Caesar- or CMap-shifted token (-5..+5 prioritizing -3, plus +29/+26).

    Handles short medical/acronym tokens inside garbled tables/bullets and NEVER alters clean English text.
    """
    if len(tok) < 2 or _is_already_clean_word(tok):
        return tok

    # Short 2-char token or isolated +29 CMap symbol-acronym (e.g. '+%9' -> 'HBV', 'ES' -> 'BP')
    core = tok.strip(".,;:!?\"'()-[]")
    if allow_plus29:
        sym_dec = _is_cmap29_symbol_acronym(core)
        if sym_dec is not None:
            return tok.replace(core, sym_dec, 1)
    if len(core) == 2:
        if not core.isupper() or core.lower() in {"in", "on", "at", "to", "of", "by", "or", "as", "is", "be", "we", "he", "it", "an", "no", "so", "up", "if", "do", "go", "my", "us", "am"}:
            return tok
        deltas_2 = ([preferred_delta] if preferred_delta is not None else []) + ([-3, 29, 3, -2, 2, -1, 1, -4, 4, -5, 5] if allow_plus29 else [-3, 3, -2, 2, -1, 1, -4, 4, -5, 5])
        for d in deltas_2:
            cand = _apply_cmap_delta(core, d)
            if cand in _MEDICAL_SHORT_ACRONYMS:
                return tok.replace(core, cand, 1)
        return tok

    if len(tok) < 3:
        return tok

    has_shifted_cue = (
        any(ord(c) < 32 for c in tok)
        or "\xbf" in tok
        or "\xc0" in tok
        or bool(re.match(r"^[.:/'\-\)\(\[\]0-9&][A-Za-z]{2,}", tok))
        or (core.isupper() and len(core) >= 3 and core not in _KNOWN_ACRONYMS)
        or bool(re.search(r"[)\]}@#$%^&*_~`\\|+<=][A-Za-z]{2,}", tok))
    )
    if not has_shifted_cue:
        return tok

    orig_score = _english_word_score(tok)
    best_tok = tok
    best_score = orig_score

    candidate_deltas: list[int] = []
    if preferred_delta is not None:
        candidate_deltas.append(preferred_delta)
    if allow_plus29:
        candidate_deltas.extend([29, 26])
    candidate_deltas.extend([-3, 3, -2, 2, -1, 1, -4, 4, -5, 5])

    seen_d: set[int] = set()
    for d in candidate_deltas:
        if d in seen_d:
            continue
        seen_d.add(d)
        cand = _apply_cmap_delta(tok, d)
        if not all(32 <= ord(c) <= 126 for c in cand):
            continue
        if _has_corrupted_wrapper(cand):
            continue
        sc = _english_word_score(cand)
        bonus = 0.6 if d in (29, -3) else 0.0
        if sc + bonus > best_score + 1.5 and sc >= 2.5:
            best_score = sc + bonus
            best_tok = cand
    return best_tok


def _repair_shifted_text(text: str, allow_plus29: bool = True, preferred_delta: Optional[int] = None) -> str:
    """Repair any Caesar/CMap-shifted tokens inside a garbled line or table cell without touching normal prose."""
    if not text or len(text) < 2:
        return text
    if not _text_looks_garbled_for_shift(text) and preferred_delta is None:
        return text
    # First check if a single whole-line Caesar/CMap shift (-3, +29, etc.) cleanly decodes a garbled line
    if not is_readable_page_text(text)[0]:
        detected = _detect_cmap_shift_delta(text)
        if detected is not None:
            cand_whole = _apply_cmap_delta(text, detected)
            if is_readable_page_text(cand_whole)[0]:
                return cand_whole
    tokens = text.split(" ")
    repaired = [_repair_shifted_token(t, allow_plus29=allow_plus29, preferred_delta=preferred_delta) for t in tokens]
    return " ".join(repaired)


def _looks_like_plus29_shifted_word(tok: str) -> bool:
    """True when +29 CMap decoding turns a garbled token into a clean English word."""
    return _repair_shifted_token(tok, allow_plus29=True) != tok


def _detect_cmap_shift_delta(sample_text: str) -> Optional[int]:
    """Detect constant glyph-offset encoding (e.g. +29 or -3/+3 in PDF exports) in <1ms."""
    s = sample_text.strip()
    if len(s) < 4:
        return None
    has_x03 = "\x03" in sample_text
    if not has_x03 and len(s) >= 18:
        ok, _ = is_readable_page_text(sample_text)
        if ok:
            return None

    # Fast path for +29 Windows Type1/CID CMap shift (turns \x03 into ' ')
    cand29 = _apply_cmap_delta(sample_text, 29)
    printable29 = sum(1 for c in cand29 if 32 <= ord(c) <= 126 or c in "\n\r\t") / max(len(cand29), 1)
    if printable29 >= 0.92:
        words29 = [w.lower() for w in re.findall(r"[A-Za-z]{2,}", cand29)]
        if has_x03:
            if words29:
                vowel29 = sum(1 for w in words29 if any(v in w for v in "aeiouy")) / len(words29)
                if vowel29 >= 0.55:
                    return 29
            elif re.search(r"[0-9A-Za-z]", cand29):
                return 29
        elif words29:
            hits29 = sum(1 for w in words29 if w in _COMMON_ENGLISH_WORDS)
            vowel29 = sum(1 for w in words29 if any(v in w for v in "aeiouy")) / len(words29)
            if (hits29 >= 1 and vowel29 >= 0.65) or (len(words29) == 1 and _looks_like_plus29_shifted_word(s)):
                return 29

    if len(s) < 12:
        return None

    best_delta: Optional[int] = None
    best_score = 0.0
    deltas = (29, -3, 3, -1, 1, -2, 2, -4, 4, -5, 5, 28, 30, 32, -29)
    for d in deltas:
        decoded = _apply_cmap_delta(sample_text, d)
        words = [w.lower() for w in re.findall(r"[A-Za-z]{2,}", decoded)]
        if len(words) < 3:
            continue
        hits = sum(1 for w in words if w in _COMMON_ENGLISH_WORDS)
        if hits < 1:
            continue
        printable = sum(1 for c in decoded if 32 <= ord(c) <= 126 or c in "\n\r\t") / max(len(decoded), 1)
        if printable < 0.90:
            continue
        vowel_ok = sum(1 for w in words if any(v in w for v in "aeiouy")) / len(words)
        score = (hits / len(words)) + vowel_ok * 0.4 + (0.2 if printable > 0.96 else 0.0)
        if score > best_score and vowel_ok >= 0.72:
            best_score = score
            best_delta = d
            if d == 29 and (hits / len(words)) >= 0.20:
                break
    return best_delta


_OCR_BACKEND_CHECKED = False
_OCR_BACKEND: Optional[str] = None
_EASYOCR_READER: Any = None


def _available_ocr_backend() -> Optional[str]:
    """Detect once whether an offline-ready local OCR engine is installed (never downloads models)."""
    global _OCR_BACKEND_CHECKED, _OCR_BACKEND
    if _OCR_BACKEND_CHECKED:
        return _OCR_BACKEND
    _OCR_BACKEND_CHECKED = True
    if importlib.util.find_spec("pytesseract") is not None:
        _OCR_BACKEND = "pytesseract"
    elif importlib.util.find_spec("easyocr") is not None:
        # Only enable easyocr if its local model weights are already cached offline (avoid network download / hang)
        easyocr_model_dir = Path.home() / ".EasyOCR" / "model"
        if easyocr_model_dir.exists() and any(easyocr_model_dir.glob("*.pth")):
            _OCR_BACKEND = "easyocr"
        else:
            _OCR_BACKEND = None
    else:
        _OCR_BACKEND = None
    return _OCR_BACKEND


def _ocr_pdf_page(page: Any, timeout_s: float = 8.0) -> Optional[str]:
    """Fast 100% offline local OCR fallback ONLY for image-only/corrupted pages."""
    global _EASYOCR_READER
    backend = _available_ocr_backend()
    if backend is None:
        return None
    try:
        pix = page.get_pixmap(dpi=150, alpha=False)
        img_bytes = pix.tobytes("png")
    except Exception:
        return None

    if backend == "pytesseract":
        try:
            import pytesseract  # type: ignore

            with Image.open(io.BytesIO(img_bytes)) as im:
                txt = pytesseract.image_to_string(im, timeout=timeout_s)
                if txt and txt.strip():
                    return txt.strip()
        except Exception:
            pass
    elif backend == "easyocr":
        try:
            import easyocr  # type: ignore

            if _EASYOCR_READER is None:
                _EASYOCR_READER = easyocr.Reader(["en"], gpu=False, verbose=False, download_enabled=False)
            lines = _EASYOCR_READER.readtext(img_bytes, detail=0, paragraph=True)
            txt = "\n".join(str(x).strip() for x in lines if str(x).strip())
            if txt:
                return txt
        except Exception:
            pass

    return None


def _span_is_bold(span: dict) -> bool:
    flags = span.get("flags", 0)
    font = (span.get("font") or "").lower()
    return bool(flags & 16) or any(k in font for k in ("bold", "black", "heavy", "demi", "semibold"))


def _span_is_italic(span: dict) -> bool:
    flags = span.get("flags", 0)
    font = (span.get("font") or "").lower()
    return bool(flags & 2) or any(k in font for k in ("italic", "oblique"))


def _clean_pdf_line_info(
    line: dict,
    page_width: float,
    font_delta_cache: dict[str, Optional[int]],
) -> Optional[dict]:
    spans = line.get("spans") or []
    parts: list[str] = []
    total_chars = 0
    bold_chars = 0
    italic_chars = 0
    sizes: list[float] = []

    for sp in spans:
        t = sp.get("text") or ""
        if not t:
            continue
        font_name = sp.get("font") or ""
        # Symbol-font bullet glyph (often extracted as 'x', '', or '\uf0b7')
        if "symbol" in font_name.lower() and t.strip() in ("x", "\uf0b7", "", "•", "\xb7"):
            parts.append("• ")
            continue

        has_ctrl = any(ord(c) < 32 and c not in "\n\r\t" for c in t)
        has_glued_sym = len(re.findall(r"[)\]}@#$%^&*_~`\\|+<='][A-Za-z0-9(]{2,}", t)) >= 1 or "\xbf" in t or "\xc0" in t
        non_ws_t = re.sub(r"\s+", "", t)
        low_alpha_span = len(non_ws_t) >= 5 and (sum(c.isalpha() for c in non_ws_t) / len(non_ws_t)) < 0.50 and not non_ws_t.isdigit()
        span_readable, span_reason = (True, "ok")
        if not has_ctrl and not has_glued_sym and len(t.strip()) >= 12:
            span_readable, span_reason = is_readable_page_text(t)
        unreadable_span = (
            has_ctrl
            or has_glued_sym
            or low_alpha_span
            or (not span_readable and span_reason != "blank_or_image_only")
        )
        span_decoded_by_cmap = False
        if unreadable_span:
            if has_ctrl and (font_delta_cache.get(font_name) == 29 or 29 in font_delta_cache.values()):
                t = _apply_cmap_delta(t, 29)
                span_decoded_by_cmap = True
            else:
                detected = _detect_cmap_shift_delta(t)
                if detected is not None:
                    font_delta_cache[font_name] = detected
                    t = _apply_cmap_delta(t, detected)
                    span_decoded_by_cmap = True
                elif font_name in font_delta_cache and font_delta_cache[font_name] is not None:
                    # Only apply cached delta if the span isn't already clean normal English words
                    words_in_t = [w for w in t.split() if len(w) >= 3]
                    already_clean = words_in_t and all(_is_already_clean_word(w) for w in words_in_t)
                    if not already_clean:
                        cand = _apply_cmap_delta(t, font_delta_cache[font_name])  # type: ignore[arg-type]
                        weird_after = sum(1 for c in cand if c in "^_`~\\|{}[]+<>=*")
                        weird_before = sum(1 for c in t if c in "^_`~\\|{}[]+<>=*" or ord(c) < 32)
                        alpha_after = sum(1 for c in cand if c.isalpha())
                        alpha_before = sum(1 for c in t if c.isalpha())
                        if (
                            sum(1 for c in cand if 32 <= ord(c) <= 126 or c in "\n\r\t") / max(len(cand), 1) >= 0.90
                            and weird_after <= weird_before
                            and alpha_after >= alpha_before
                        ):
                            t = cand
                            span_decoded_by_cmap = True

        # Run per-token shift repair ONLY when this span was NOT already decoded cleanly by CMap and still looks garbled
        if not span_decoded_by_cmap and _text_looks_garbled_for_shift(t):
            t = _repair_shifted_text(t, allow_plus29=True, preferred_delta=font_delta_cache.get(font_name))

        if not t.strip():
            parts.append(" " if "\x03" in t else t)
            continue
        # Replace any leftover decoded-space control char (\x03) with a space
        if "\x03" in t and sum(1 for c in t if 32 <= ord(c) <= 126) >= len(t) * 0.7:
            t = t.replace("\x03", " ")
        parts.append(t)
        c_len = len(t.strip())
        total_chars += c_len
        if _span_is_bold(sp):
            bold_chars += c_len
        if _span_is_italic(sp):
            italic_chars += c_len
        sz = float(sp.get("size") or 0.0)
        if sz > 0:
            sizes.append(sz)

    joined_parts = "".join(parts)
    if _text_looks_garbled_for_shift(joined_parts):
        joined_parts = _repair_shifted_text(joined_parts, allow_plus29=True)
    text = collapse_repeated_text(joined_parts)
    if not text:
        return None
    # Convert Symbol-bullet 'x ' at start of line (or inline ' x ') to a real bullet
    if re.match(r"^x\s+[A-Za-z]", text):
        text = "• " + text[2:].lstrip()
    if " x " in text:
        text = re.sub(r"\s+x\s+(?=[A-Z])", " • ", text)

    bbox = line.get("bbox") or (0.0, 0.0, 0.0, 0.0)
    x0, y0, x1, y1 = bbox
    line_center = (x0 + x1) / 2.0
    centered = (
        page_width > 0
        and abs(line_center - page_width / 2.0) <= page_width * 0.10
        and (x1 - x0) <= page_width * 0.72
    )

    return {
        "text": text,
        "bbox": bbox,
        "y0": y0,
        "y1": y1,
        "is_bold": total_chars > 0 and (bold_chars / total_chars) >= 0.70,
        "is_italic": total_chars > 0 and (italic_chars / total_chars) >= 0.70,
        "font_size_pt": round(max(sizes), 1) if sizes else None,
        "centered": centered,
    }


# Word stems that normally keep their hyphen when a line wraps right after them (self-learning, non-insulin ...)
_REAL_HYPHEN_HEADS = {
    "self", "non", "well", "long", "short", "high", "low", "full", "half", "part", "multi", "semi",
    "anti", "pre", "post", "co", "ex", "re", "all", "cross", "year", "day", "time", "life", "user",
    "real", "state", "world", "first", "second", "third", "one", "two", "three", "four", "five", "six",
    "ten", "up", "in", "on", "off", "out", "over", "under", "mid", "vice", "quasi", "e", "x", "t", "b",
    "type", "face", "hands", "open", "closed", "data", "cost", "time", "large", "small", "middle",
}


def merge_hyphen_break(left: str, right: str) -> str:
    """Join two wrapped lines. 'nutri-' + 'tion' -> 'nutrition'; 'self-' + 'learning' -> 'self-learning'."""
    if not left.endswith("-") or len(left) < 2 or not left[-2].isalpha() or not right or not right[0].islower():
        return f"{left} {right}"
    last_word = re.split(r"[\s(\[]", left)[-1]  # e.g. 'non-insulin-'
    stem = last_word[:-1]
    first_piece = stem.split("-")[-1].lower()
    if "-" in stem or first_piece in _REAL_HYPHEN_HEADS:
        return left + right  # real hyphenated compound: keep the hyphen, drop the line break
    return left[:-1] + right  # soft hyphenation: drop hyphen and line break


def _join_wrapped_lines(lines: list[str]) -> str:
    if not lines:
        return ""
    out = lines[0]
    for nxt in lines[1:]:
        out = merge_hyphen_break(out, nxt)
    return collapse_repeated_text(out)


_TERMINAL_PUNCT_TAIL_RE = re.compile(r"[.?!:][\"')\]\u201d\u2019]*$")


def _ends_with_terminal_punct(text: str) -> bool:
    return bool(_TERMINAL_PUNCT_TAIL_RE.search((text or "").rstrip()))


def should_stitch_across_pages(prev_blk: Optional["RawBlock"], next_text: str, next_hint: "StyleHint") -> bool:
    """True when a paragraph at the bottom of page N continues (lowercase start) on page N+1."""
    if prev_blk is None or prev_blk.type != "paragraph" or not prev_blk.text:
        return False
    nt = (next_text or "").lstrip()
    if not nt or not nt[0].isalpha() or not nt[0].islower():
        return False
    if next_hint.is_list_item or _PDF_BULLET_RE.match(nt) or _PDF_NUMBERED_RE.match(nt):
        return False
    ph = prev_blk.style_hint
    if ph is not None and ph.is_bold and len(prev_blk.text) < 100:
        return False  # a heading never continues into body text
    if _ends_with_terminal_punct(prev_blk.text):
        return False
    return True


def _should_split_pdf_lines(prev: dict, curr: dict, median_sz: float) -> bool:
    prev_sz = prev["font_size_pt"] or median_sz
    curr_sz = curr["font_size_pt"] or median_sz
    if abs(curr_sz - prev_sz) >= 1.4:
        return True
    if prev["is_bold"] != curr["is_bold"] and (len(prev["text"]) < 100 or len(curr["text"]) < 100):
        return True
    line_h = max(prev["y1"] - prev["y0"], prev_sz, 10.0)
    if (curr["y0"] - prev["y1"]) > line_h * 0.65:
        return True
    txt = curr["text"]
    if _PDF_BULLET_RE.match(txt) or _PDF_NUMBERED_RE.match(txt) or _CHAPTER_HEADING_RE.match(txt):
        return True
    if re.match(r"^\s*\d+(?:\.\d+)+\.?\s+\S", txt):
        return True
    if re.match(r"^\s*(?:[IVX]{1,4}|[A-H])\.\s+[A-Z]", txt) and len(txt) < 110:
        return True
    return False


def _bbox_inside(inner: tuple[float, float, float, float], outer: tuple[float, float, float, float], tol: float = 4.0) -> bool:
    ix0, iy0, ix1, iy1 = inner
    ox0, oy0, ox1, oy1 = outer
    cx = (ix0 + ix1) / 2.0
    cy = (iy0 + iy1) / 2.0
    return (ox0 - tol) <= cx <= (ox1 + tol) and (oy0 - tol) <= cy <= (oy1 + tol)


def _cluster_coords(vals: list[float], tol: float) -> list[float]:
    if not vals:
        return []
    vals = sorted(vals)
    out = [vals[0]]
    for v in vals[1:]:
        if v - out[-1] > tol:
            out.append(v)
    return out


def _fast_extract_tables_from_lines(
    page: Any,
    usable_lines: list[dict],
    page_width: float,
    page_height: float,
) -> tuple[list[tuple[float, tuple[float, float, float, float], list[list[str]]]], list[tuple[float, float, float, float]]]:
    """Fast O(drawings + lines) grid table extractor (~100x faster than find_tables on large PDFs)."""
    try:
        drawings = page.get_drawings()
    except Exception:
        return [], []
    if len(drawings) < 4:
        return [], []

    top_cut = page_height * 0.08
    bot_cut = page_height * 0.92
    h_segs: list[tuple[float, float, float, float]] = []
    v_segs: list[tuple[float, float, float, float]] = []

    for d in drawings:
        r = d.get("rect")
        if not r or r.y0 < top_cut or r.y1 > bot_cut:
            continue
        w, h = abs(r.x1 - r.x0), abs(r.y1 - r.y0)
        if w > page_width * 0.92 and h > page_height * 0.78:
            continue
        if w >= 30 and h <= 3.5:
            h_segs.append((r.x0, r.y0, r.x1, r.y1))
        elif h >= 10 and w <= 3.5:
            v_segs.append((r.x0, r.y0, r.x1, r.y1))
        elif w >= 30 and h >= 10:
            h_segs.append((r.x0, r.y0, r.x1, r.y0))
            h_segs.append((r.x0, r.y1, r.x1, r.y1))
            v_segs.append((r.x0, r.y0, r.x0, r.y1))
            v_segs.append((r.x1, r.y0, r.x1, r.y1))

    if len(h_segs) < 3 or len(v_segs) < 3:
        return [], []

    v_segs.sort(key=lambda s: s[1])
    regions: list[list[float]] = []
    for x0, y0, x1, y1 in v_segs:
        if not regions or y0 > regions[-1][3] + 6:
            regions.append([x0, y0, x1, y1])
        else:
            rg = regions[-1]
            rg[0] = min(rg[0], x0)
            rg[1] = min(rg[1], y0)
            rg[2] = max(rg[2], x1)
            rg[3] = max(rg[3], y1)

    extracted_tables: list[tuple[float, tuple[float, float, float, float], list[list[str]]]] = []
    table_rects: list[tuple[float, float, float, float]] = []

    for rx0, ry0, rx1, ry1 in regions:
        if (ry1 - ry0) < 25:
            continue
        hs = [s[1] for s in h_segs if ry0 - 6 <= s[1] <= ry1 + 6 and s[2] >= rx0 - 15 and s[0] <= rx1 + 15]
        vs = [s[0] for s in v_segs if ry0 - 6 <= s[3] and s[1] <= ry1 + 6]
        ys = _cluster_coords(hs, 6.0)
        xs = _cluster_coords(vs, 8.0)
        if len(ys) < 3 or len(xs) < 3:
            continue

        tb_box = (xs[0], ys[0], xs[-1], ys[-1])
        nrows = len(ys) - 1
        ncols = len(xs) - 1
        if nrows > 60 or ncols > 16:
            continue

        grid: list[list[list[str]]] = [[[] for _ in range(ncols)] for _ in range(nrows)]
        inside_lines = [ln for ln in usable_lines if _bbox_inside(ln["bbox"], tb_box, tol=6.0)]
        if not inside_lines:
            continue

        inside_lines.sort(key=lambda ln: (ln["bbox"][1], ln["bbox"][0]))
        for ln in inside_lines:
            lx0, ly0, lx1, ly1 = ln["bbox"]
            cx = (lx0 + lx1) / 2.0
            cy = (ly0 + ly1) / 2.0
            r_idx = next((ri for ri in range(nrows) if ys[ri] - 4 <= cy <= ys[ri + 1] + 4), None)
            c_idx = next((ci for ci in range(ncols) if xs[ci] - 4 <= cx <= xs[ci + 1] + 4), None)
            if r_idx is not None and c_idx is not None:
                grid[r_idx][c_idx].append(ln["text"])

        rows = [
            [
                _repair_shifted_text(_clean_text(" ".join(cell)), allow_plus29=True)
                if _text_looks_garbled_for_shift(_clean_text(" ".join(cell)))
                else _clean_text(" ".join(cell))
                for cell in row
            ]
            for row in grid
        ]
        rows = clean_table_rows(rows)
        if len(rows) >= 2 and sum(1 for row in rows for c in row if c) >= 4:
            table_rects.append(tb_box)
            extracted_tables.append((tb_box[1], tb_box, rows))

    return extracted_tables, table_rects


def _norm_table_row(row: list[str]) -> tuple[str, ...]:
    return tuple(re.sub(r"\s+", " ", (c or "").strip()).lower() for c in row)


def clean_table_rows(rows: list[list[str]]) -> list[list[str]]:
    """Normalize cells, drop empty trailing rows/columns, and deduplicate repeated header rows."""
    if not rows:
        return []
    cleaned: list[list[str]] = []
    for row in rows:
        c_row: list[str] = []
        for cell in row:
            txt = _clean_text(str(cell) if cell is not None else "")
            if txt and _text_looks_garbled_for_shift(txt):
                txt = _repair_shifted_text(txt, allow_plus29=True)
            c_row.append(txt)
        if any(c_row):
            cleaned.append(c_row)
    if not cleaned:
        return []

    max_cols = max(len(r) for r in cleaned)
    cleaned = [r + [""] * (max_cols - len(r)) for r in cleaned]

    # Drop trailing empty columns and any completely empty columns
    keep_cols = [ci for ci in range(max_cols) if any(r[ci] for r in cleaned)]
    if not keep_cols:
        return []
    cleaned = [[r[ci] for ci in keep_cols] for r in cleaned]

    # Drop trailing empty rows
    while cleaned and not any(cleaned[-1]):
        cleaned.pop()
    if not cleaned:
        return []

    # Deduplicate repeated header rows inside the table
    hdr_norm = _norm_table_row(cleaned[0])
    deduped = [cleaned[0]]
    for r in cleaned[1:]:
        if any(hdr_norm) and _norm_table_row(r) == hdr_norm:
            continue
        deduped.append(r)
    return deduped


def _page_has_table_cues(page: Any, usable_lines: list[dict], page_width: float, page_height: float) -> str:
    """Fast check for whether a PDF page likely contains a table worth running find_tables() on.

    Returns 'lines' (horizontal/grid rules present), 'text' (aligned non-bullet columns), or '' (skip).
    """
    try:
        drawings = page.get_drawings()
    except Exception:
        drawings = []
    if len(drawings) >= 3:
        top_cut, bot_cut = page_height * 0.08, page_height * 0.92
        min_w = max(80.0, page_width * 0.35)
        h_rules = 0
        for d in drawings:
            r = d.get("rect")
            if r and r.y0 >= top_cut and r.y1 <= bot_cut:
                w, h = abs(r.x1 - r.x0), abs(r.y1 - r.y0)
                if w >= min_w and h <= 4.0:
                    h_rules += 1
                    if h_rules >= 3:
                        return "lines"
    # Detect aligned multi-column rows (excluding bullet/number markers like '•' + text)
    by_y: dict[int, list[dict]] = {}
    for ln in usable_lines:
        txt = (ln.get("text") or "").strip()
        if len(txt) < 3 or re.fullmatch(r"[•●▪◦‣\-*x\d.)(]+", txt):
            continue
        yk = round(ln["y0"] / 4.0)
        by_y.setdefault(yk, []).append(ln)
    aligned_rows = 0
    for grp in by_y.values():
        if len(grp) >= 2:
            grp_sorted = sorted(grp, key=lambda g: g["bbox"][0])
            if (grp_sorted[1]["bbox"][0] - grp_sorted[0]["bbox"][2]) >= 28.0:
                aligned_rows += 1
    return "text" if aligned_rows >= 4 else ""


def _extract_tables_hybrid(
    page: Any,
    usable_lines: list[dict],
    page_width: float,
    page_height: float,
    pdf_path: Optional[Path] = None,
    page_index: Optional[int] = None,
) -> tuple[list[tuple[float, tuple[float, float, float, float], list[list[str]]]], list[tuple[float, float, float, float]]]:
    """Hybrid PDF table extractor: fast grid-line extractor -> PyMuPDF page.find_tables() -> optional pdfplumber."""
    extracted_tables, table_rects = _fast_extract_tables_from_lines(page, usable_lines, page_width, page_height)
    if extracted_tables:
        return extracted_tables, table_rects

    cue = _page_has_table_cues(page, usable_lines, page_width, page_height)
    if not cue:
        return extracted_tables, table_rects

    top_cut, bot_cut = page_height * 0.07, page_height * 0.93

    # Tier 2: PyMuPDF native find_tables() for horizontal-rule or aligned-column tables
    if hasattr(page, "find_tables"):
        try:
            strategy = "lines_strict" if cue == "lines" else "text"
            finder = page.find_tables(vertical_strategy=strategy, horizontal_strategy=strategy)
            found_tables = getattr(finder, "tables", None) or []
        except Exception:
            found_tables = []

        for tb in found_tables:
            bbox = getattr(tb, "bbox", None)
            if not bbox or len(bbox) != 4:
                continue
            x0, y0, x1, y1 = float(bbox[0]), float(bbox[1]), float(bbox[2]), float(bbox[3])
            if y1 <= top_cut or y0 >= bot_cut:
                continue
            if (x1 - x0) > page_width * 0.96 and (y1 - y0) > page_height * 0.85:
                continue
            try:
                raw_rows = tb.extract()
            except Exception:
                continue
            rows = clean_table_rows(raw_rows or [])
            if len(rows) >= 2 and len(rows[0]) >= 2 and sum(1 for r in rows for c in r if c) >= 4:
                tb_box = (x0, y0, x1, y1)
                table_rects.append(tb_box)
                extracted_tables.append((y0, tb_box, rows))

    # Tier 3: Optional pdfplumber fallback when installed (e.g. Streamlit Cloud) and Tier 2 found no tables
    if not extracted_tables and pdf_path is not None and page_index is not None:
        try:
            import pdfplumber  # type: ignore

            strat = "lines" if cue == "lines" else "text"
            settings = {"vertical_strategy": strat, "horizontal_strategy": strat}
            with pdfplumber.open(str(pdf_path)) as pdoc:
                if 0 <= page_index < len(pdoc.pages):
                    ppage = pdoc.pages[page_index]
                    for ptb in ppage.find_tables(table_settings=settings) or []:
                        bbox = getattr(ptb, "bbox", None)
                        if not bbox or len(bbox) != 4:
                            continue
                        x0, y0, x1, y1 = float(bbox[0]), float(bbox[1]), float(bbox[2]), float(bbox[3])
                        if y1 <= top_cut or y0 >= bot_cut:
                            continue
                        if (x1 - x0) > page_width * 0.96 and (y1 - y0) > page_height * 0.85:
                            continue
                        rows = clean_table_rows(ptb.extract() or [])
                        if len(rows) >= 2 and len(rows[0]) >= 2 and sum(1 for r in rows for c in r if c) >= 4:
                            tb_box = (x0, y0, x1, y1)
                            table_rects.append(tb_box)
                            extracted_tables.append((y0, tb_box, rows))
        except Exception:
            pass

    return extracted_tables, table_rects


def _is_decorative_or_logo_image(
    w_px: int,
    h_px: int,
    rects: list[Any],
    page_width: float,
    page_height: float,
    page_has_text: bool,
    xref_count: int,
) -> bool:
    """Filter out thin borders, repeated small logos, and full-page decorative backgrounds."""
    if w_px < 48 or h_px < 48:
        return True
    aspect = w_px / max(h_px, 1)
    if aspect > 10.0 or aspect < 0.10:
        return True
    # Small logos / icons repeated on 2+ pages
    if xref_count >= 2 and (w_px < 260 or h_px < 260):
        return True
    if rects and page_width > 0 and page_height > 0:
        r0 = rects[0]
        w_share = (r0.x1 - r0.x0) / page_width
        h_share = (r0.y1 - r0.y0) / page_height
        # Inside top/bottom 10% header/footer margin -> branding logo
        if r0.y1 <= page_height * 0.11 or r0.y0 >= page_height * 0.89:
            return True
        # Full-page decorative backdrop/watermark sitting under text
        if page_has_text and w_share >= 0.70 and h_share >= 0.70:
            return True
    return False


def _merge_nearby_rects(rects: list[Any], pad: float = 14.0) -> list[Any]:
    """Merge overlapping or nearby image rects (e.g. tiled/sliced PDF diagrams) into single full regions."""
    import pymupdf  # type: ignore

    if not rects:
        return []
    merged: list[Any] = [pymupdf.Rect(r) for r in rects]
    changed = True
    while changed:
        changed = False
        out: list[Any] = []
        used = [False] * len(merged)
        for i in range(len(merged)):
            if used[i]:
                continue
            cur = pymupdf.Rect(merged[i])
            used[i] = True
            expanded = True
            while expanded:
                expanded = False
                cur_pad = pymupdf.Rect(cur.x0 - pad, cur.y0 - pad, cur.x1 + pad, cur.y1 + pad)
                for j in range(i + 1, len(merged)):
                    if not used[j] and cur_pad.intersects(merged[j]):
                        cur |= merged[j]
                        used[j] = True
                        expanded = True
                        changed = True
            out.append(cur)
        merged = out
    return merged


def _rect_has_header_or_body_text(
    page: Any,
    rect: Any,
    repeated_edges: set[str],
    pw: float,
    ph: float,
) -> bool:
    """True if a candidate image rect overlaps running header/footer text or dense native body prose."""
    try:
        clip_txt = (page.get_text("text", clip=rect) or "").strip()
    except Exception:
        return False
    if not clip_txt:
        return False
    low = re.sub(r"\s+", " ", clip_txt.lower())
    # Reject any cropped strip containing running header/footer text
    if any(k in low for k in ("central board", "secondary education", "food nutrition and")):
        return True
    for edge in repeated_edges:
        edge_clean = edge.replace("#", "").strip()
        if len(edge_clean) >= 6 and edge_clean in low:
            return True
    # Reject background tiles sitting underneath native body prose (>= 25 non-space chars)
    if len(re.sub(r"\s+", "", clip_txt)) >= 25:
        return True
    return False


def _prepare_run_image_dir(temp_images_dir: str | Path, clean_temp_images: bool) -> Path:
    """Create a unique per-run subfolder inside `temp_images_dir` to prevent Windows WinError 32 locks."""
    base_dir = Path(temp_images_dir)
    base_dir.mkdir(parents=True, exist_ok=True)
    if clean_temp_images:
        for old_file in base_dir.glob("img_*.*"):
            try:
                safe_unlink(old_file)
            except PermissionError:
                pass
        # Prune stale run_* subfolders (keep up to 4 most recent in case an open preview still reads them)
        run_dirs = sorted(
            [d for d in base_dir.iterdir() if d.is_dir() and d.name.startswith("run_")],
            key=lambda p: p.stat().st_mtime,
            reverse=True,
        )
        for stale in run_dirs[4:]:
            try:
                safe_rmtree(stale)
            except PermissionError:
                pass
    run_dir = base_dir / f"run_{uuid.uuid4().hex[:10]}"
    run_dir.mkdir(parents=True, exist_ok=True)
    return run_dir


def _save_pdf_extracted_image(
    extracted: dict[str, Any],
    out_dir: Path,
    seq_idx: int,
) -> Optional[tuple[str, int, int, bool]]:
    """Fast save for PyMuPDF `doc.extract_image()` dicts (zero PIL re-encode for already-sized JPEGs)."""
    img_bytes = extracted.get("image")
    if not img_bytes:
        return None
    ext = (extracted.get("ext") or "").lower()
    w = int(extracted.get("width") or 0)
    h = int(extracted.get("height") or 0)
    if ext in ("jpg", "jpeg") and 0 < w <= IMAGE_EXTRACT_MAX_WIDTH_PX and h > 0:
        out_dir.mkdir(parents=True, exist_ok=True)
        out_path = out_dir / f"img_{seq_idx:03d}.jpg"
        with out_path.open("wb") as fh:
            fh.write(img_bytes)
        return str(out_path), w, h, (w < IMAGE_MIN_RES_WIDTH_PX)
    return _save_extracted_image(img_bytes, out_dir, seq_idx, prefer_jpeg=True)


def extract_pdf(
    input_path: str | Path,
    temp_images_dir: str | Path = TEMP_IMAGES_DIR,
    clean_temp_images: bool = True,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
) -> RawDocument:
    """Extract text, tables, and semantic images from a PDF quickly with page-by-page progress."""
    import pymupdf  # type: ignore

    src = Path(input_path)
    out_img_dir = _prepare_run_image_dir(temp_images_dir, clean_temp_images)

    with pymupdf.open(str(src)) as doc:
        page_count = doc.page_count
        page_lines: list[list[dict]] = []
        page_ocr_texts: dict[int, list[str]] = {}
        page_raw_images: list[list[tuple[int, int, int]]] = []
        edge_counts: dict[str, int] = {}
        edge_samples: dict[str, str] = {}
        top_edge_keys: set[str] = set()
        all_sizes: list[float] = []
        xref_pages: dict[int, set[int]] = {}
        font_delta_cache: dict[str, Optional[int]] = {}

        # Pre-seed CMap shift cache from first 12 pages using fast TEXTFLAGS_TEXT (natural reading order)
        for p_idx in range(min(12, page_count)):
            try:
                d_seed = doc[p_idx].get_text("dict", flags=pymupdf.TEXTFLAGS_TEXT, sort=True)
                font_samples: dict[str, list[str]] = {}
                for blk in d_seed.get("blocks", []):
                    for ln in blk.get("lines", []):
                        for sp in ln.get("spans", []):
                            fn = sp.get("font") or ""
                            st = sp.get("text") or ""
                            if fn and fn not in font_delta_cache and st.strip():
                                font_samples.setdefault(fn, []).append(st)
                for fn, chunks in font_samples.items():
                    combined = " ".join(chunks)[:500]
                    if any(ord(c) < 32 and c not in "\n\r\t" for c in combined) or not is_readable_page_text(combined)[0]:
                        delta = _detect_cmap_shift_delta(combined)
                        if delta is not None:
                            font_delta_cache[fn] = delta
                            logger.info("PDF font '%s': auto-decoded CMap glyph shift delta=%+d", fn, delta)
            except Exception as exc:
                logger.warning("PDF font scan error on page %d: %s", p_idx + 1, exc)

        # Pass 1: Fast native text extraction + OCR ONLY if page has <30 selectable chars or unreadable gibberish
        toc_pages: set[int] = set()
        for p_idx in range(page_count):
            if progress_callback and (p_idx == 0 or (p_idx + 1) % 5 == 0 or p_idx + 1 == page_count):
                progress_callback(p_idx + 1, page_count, f"Scanning page {p_idx + 1} of {page_count}...")

            lines_here: list[dict] = []
            try:
                page = doc[p_idx]
                pw, ph = page.rect.width, page.rect.height
                raw_page_text = (page.get_text("text") or "").strip()

                if len(raw_page_text) < 30:
                    has_visuals = bool(page.get_images(full=True) or page.get_drawings())
                    if has_visuals:
                        ocr_txt = _ocr_pdf_page(page)
                        if ocr_txt:
                            ok_ocr, _ = is_readable_page_text(ocr_txt)
                            if ok_ocr:
                                page_ocr_texts[p_idx] = [
                                    collapse_repeated_text(ln)
                                    for ln in ocr_txt.splitlines()
                                    if collapse_repeated_text(ln)
                                ]
                        else:
                            logger.warning(
                                "PDF page %d has <30 selectable chars and no OCR engine available; skipping.",
                                p_idx + 1,
                            )
                else:
                    d = page.get_text("dict", flags=pymupdf.TEXTFLAGS_TEXT, sort=True)
                    for blk in d.get("blocks", []):
                        if blk.get("type") != 0:
                            continue
                        for ln in blk.get("lines", []):
                            info = _clean_pdf_line_info(ln, pw, font_delta_cache)
                            if not info:
                                continue
                            lines_here.append(info)
                            if info["font_size_pt"] and len(info["text"]) > 20:
                                all_sizes.append(info["font_size_pt"])
                            y0, y1 = info["y0"], info["y1"]
                            if ph > 0 and (y0 <= ph * 0.08 or y1 >= ph * 0.92):
                                norm = re.sub(r"\d+", "#", info["text"].lower())
                                edge_counts[norm] = edge_counts.get(norm, 0) + 1
                                edge_samples.setdefault(norm, info["text"])
                                if y0 <= ph * 0.08:
                                    top_edge_keys.add(norm)

                    # Readability / gibberish check after CMap decoding (excluding dotted NOTES lines)
                    decoded_body = " ".join(
                        ln["text"]
                        for ln in lines_here
                        if (not ph or (ln["y0"] > ph * 0.08 and ln["y1"] < ph * 0.92))
                        and not _DOTTED_NOTES_LINE_RE.match(ln["text"])
                    )
                    if len(decoded_body.strip()) >= 8:
                        readable, reason = is_readable_page_text(decoded_body)
                        if not readable and reason != "blank_or_image_only":
                            lines_here = []
                            ocr_txt = _ocr_pdf_page(page)
                            if ocr_txt and is_readable_page_text(ocr_txt)[0]:
                                page_ocr_texts[p_idx] = [
                                    collapse_repeated_text(ln)
                                    for ln in ocr_txt.splitlines()
                                    if collapse_repeated_text(ln)
                                ]
                            else:
                                logger.warning(
                                    "PDF page %d has %s and no OCR engine available; skipping unreadable text.",
                                    p_idx + 1,
                                    reason,
                                )

                    # Detect dedicated CONTENTS / Unit-TOC pages ONLY when the page has NO real body prose.
                    # Never drop a content page that happens to include a TOC table or multiple short chapters!
                    has_contents_hdr = any(
                        ln["text"].strip().lower() in ("contents", "table of contents", "table of content")
                        for ln in lines_here
                    )
                    chap_matches_here = sum(1 for ln in lines_here if _EXPLICIT_CHAPTER_RE.match(ln["text"]))
                    toc_row_matches = sum(
                        1 for ln in lines_here
                        if _TOC_DOTTED_LINE_RE.match(ln["text"]) or _TOC_TRAILING_PAGE_RE.match(ln["text"])
                    )
                    prose_lines_here = [
                        ln["text"]
                        for ln in lines_here
                        if (not ph or (ln["y0"] > ph * 0.08 and ln["y1"] < ph * 0.92))
                        and len(ln["text"]) >= 50
                        and (ln["text"].endswith((".", "?", "!")) or len(ln["text"].split()) >= 10)
                        and not _TOC_DOTTED_LINE_RE.match(ln["text"])
                        and not _TOC_TRAILING_PAGE_RE.match(ln["text"])
                        and not _DOTTED_NOTES_LINE_RE.match(ln["text"])
                        and not _EXPLICIT_CHAPTER_RE.match(ln["text"])
                    ]
                    prose_chars_here = sum(len(t) for t in prose_lines_here)
                    is_dedicated_toc_only = (len(prose_lines_here) == 0 and prose_chars_here < 120)
                    if is_dedicated_toc_only and (
                        has_contents_hdr
                        or (chap_matches_here >= 2 and toc_row_matches >= 2)
                        or chap_matches_here >= 3
                    ):
                        toc_pages.add(p_idx)

                imgs_here: list[tuple[int, int, int]] = []
                for img_info in page.get_images(full=True):
                    xref = int(img_info[0])
                    w_im = int(img_info[2] or 0)
                    h_im = int(img_info[3] or 0)
                    xref_pages.setdefault(xref, set()).add(p_idx)
                    imgs_here.append((xref, w_im, h_im))
                page_raw_images.append(imgs_here)
            except Exception as exc:
                logger.exception("Error scanning PDF page %d: %s", p_idx + 1, exc)
                page_raw_images.append([])

            page_lines.append(lines_here)

        median_sz = statistics.median(all_sizes) if all_sizes else 11.0
        edge_min_cnt = 2 if 2 <= page_count <= 4 else 3
        repeated_edges = {k for k, cnt in edge_counts.items() if cnt >= edge_min_cnt}
        running_headers = [
            edge_samples[k]
            for k, cnt in sorted(edge_counts.items(), key=lambda kv: kv[1], reverse=True)
            if cnt >= edge_min_cnt
            and k in top_edge_keys
            and not is_boilerplate_or_toc_noise(edge_samples[k])
            and "•" not in edge_samples[k]
        ]
        repeated_xrefs = {xref for xref, pages in xref_pages.items() if len(pages) >= 3}

        blocks: list[RawBlock] = []
        block_seq = 1
        image_seq = 1
        low_res_count = 0
        seen_hashes: dict[str, tuple[str, int, int, bool]] = {}
        last_para_norm = ""

        # Pass 2: Assemble blocks page-by-page with fast grid table extraction & image compression
        toc_hint_extra: list[tuple[str, str]] = []
        xref_saved_cache: dict[int, Optional[tuple[str, int, int, bool]]] = {}
        for p_idx in range(page_count):
            if progress_callback and (p_idx == 0 or (p_idx + 1) % 3 == 0 or p_idx + 1 == page_count):
                progress_callback(p_idx + 1, page_count, f"Extracting page {p_idx + 1} of {page_count}...")

            try:
                page = doc[p_idx]
                pw, ph = page.rect.width, page.rect.height
                page_items: list[tuple[float, str, object]] = []

                if p_idx in toc_pages:
                    seen_contents_here = False
                    for ln in sorted(page_lines[p_idx], key=lambda x: (x["bbox"][1], x["bbox"][0])):
                        txt_toc = ln["text"].strip()
                        if txt_toc.lower() in ("contents", "table of contents", "table of content"):
                            seen_contents_here = True
                            continue
                        m_toc = _EXPLICIT_CHAPTER_RE.match(txt_toc)
                        if m_toc:
                            toc_hint_extra.append((f"Chapter {m_toc.group(1)}", (m_toc.group(2) or "").strip()))
                            continue
                        if not seen_contents_here and p_idx == 0 and len(blocks) < 10 and not is_boilerplate_or_toc_noise(txt_toc):
                            blocks.append(
                                RawBlock(
                                    block_id=block_seq,
                                    type="paragraph",
                                    text=txt_toc,
                                    style_hint=StyleHint(
                                        is_bold=ln["is_bold"],
                                        is_italic=ln["is_italic"],
                                        font_size_pt=ln["font_size_pt"],
                                        alignment="center" if ln["centered"] else None,
                                    ),
                                )
                            )
                            block_seq += 1
                    # Still preserve any cover image on page 1 before skipping TOC body
                    if p_idx == 0:
                        for img_info in page.get_images(full=True):
                            xref = img_info[0]
                            if xref in repeated_xrefs:
                                continue
                            try:
                                extracted = doc.extract_image(xref)
                                saved = _save_pdf_extracted_image(extracted, out_img_dir, image_seq)
                                if saved:
                                    saved_path, w_px, h_px, is_low = saved
                                    seen_hashes[hashlib.sha256(extracted["image"]).hexdigest()] = saved
                                    image_seq += 1
                                    blocks.append(RawBlock(block_id=block_seq, type="image", image_path=saved_path, image_width_px=w_px, image_height_px=h_px, is_low_res=is_low))
                                    block_seq += 1
                                    break
                            except Exception:
                                continue
                    continue

                if p_idx in page_ocr_texts:
                    for y_ord, ln in enumerate(page_ocr_texts[p_idx]):
                        if _STANDALONE_PAGE_NUM_RE.fullmatch(ln) or _BOILERPLATE_LINE_RE.match(ln) or is_junk_line(ln):
                            continue
                        is_list = bool(_PDF_BULLET_RE.match(ln) or _PDF_NUMBERED_RE.match(ln))
                        ltype: Optional[Literal["bullet", "numbered"]] = (
                            "bullet" if _PDF_BULLET_RE.match(ln) else ("numbered" if _PDF_NUMBERED_RE.match(ln) else None)
                        )
                        hint = StyleHint(font_size_pt=median_sz, is_list_item=is_list, list_type=ltype)
                        page_items.append((float(y_ord), "paragraph", (ln, hint)))
                else:
                    usable_lines: list[dict] = []
                    for info in page_lines[p_idx]:
                        y0, y1 = info["y0"], info["y1"]
                        if ph > 0 and (y0 <= ph * 0.08 or y1 >= ph * 0.92):
                            norm = re.sub(r"\d+", "#", info["text"].lower())
                            if (
                                norm in repeated_edges
                                or _STANDALONE_PAGE_NUM_RE.fullmatch(info["text"])
                                or re.search(r"\bpage\s+\d+\s+of\s+\d+\b", info["text"], re.IGNORECASE)
                            ):
                                continue
                        if any(ord(c) < 32 and c not in "\n\r\t" for c in info["text"]):
                            continue
                        if len(re.findall(r"[)\]}@#$%^&*_~`\\|][A-Za-z]{2,}", info["text"])) >= 2:
                            continue
                        if is_junk_line(info["text"], allow_numbers=True):
                            continue
                        usable_lines.append(info)

                    extracted_tbls, table_rects = _extract_tables_hybrid(
                        page, usable_lines, pw, ph, pdf_path=Path(input_path), page_index=p_idx
                    )
                    for ty, _, clean_rows in extracted_tbls:
                        page_items.append((ty, "table", clean_rows))

                    filtered_lines = [
                        info for info in usable_lines if not any(_bbox_inside(info["bbox"], tb) for tb in table_rects)
                    ]
                    filtered_lines.sort(key=lambda ln: (ln["bbox"][1], ln["bbox"][0]))

                    # Merge horizontal fragments on the same baseline (e.g. "1." + "Define dietetics.")
                    merged_lines: list[dict] = []
                    for info in filtered_lines:
                        if (
                            merged_lines
                            and abs(info["y0"] - merged_lines[-1]["y0"]) <= 3.5
                            and info["bbox"][0] >= merged_lines[-1]["bbox"][2] - 4.0
                        ):
                            prev_ln = merged_lines[-1]
                            prev_ln["text"] = collapse_repeated_text(f"{prev_ln['text']} {info['text']}")
                            prev_ln["bbox"] = (
                                prev_ln["bbox"][0],
                                min(prev_ln["bbox"][1], info["bbox"][1]),
                                max(prev_ln["bbox"][2], info["bbox"][2]),
                                max(prev_ln["bbox"][3], info["bbox"][3]),
                            )
                            prev_ln["y1"] = max(prev_ln["y1"], info["y1"])
                            prev_ln["is_bold"] = prev_ln["is_bold"] and info["is_bold"]
                        else:
                            merged_lines.append(dict(info))

                    grouped: list[list[dict]] = []
                    for info in merged_lines:
                        if not grouped or _should_split_pdf_lines(grouped[-1][-1], info, median_sz):
                            grouped.append([info])
                        else:
                            grouped[-1].append(info)

                    for grp in grouped:
                        joined = _join_wrapped_lines([g["text"] for g in grp])
                        if not joined:
                            continue
                        first = grp[0]
                        total_len = sum(len(g["text"]) for g in grp)
                        bold_len = sum(len(g["text"]) for g in grp if g["is_bold"])
                        italic_len = sum(len(g["text"]) for g in grp if g["is_italic"])
                        is_bold = total_len > 0 and (bold_len / total_len) >= 0.70
                        is_italic = total_len > 0 and (italic_len / total_len) >= 0.70
                        font_sz = max((g["font_size_pt"] for g in grp if g["font_size_pt"]), default=None)

                        is_list = False
                        list_type = None
                        if _PDF_BULLET_RE.match(joined):
                            is_list = True
                            list_type = "bullet"
                        elif _PDF_NUMBERED_RE.match(joined) and not (is_bold and len(joined) < 100):
                            is_list = True
                            list_type = "numbered"

                        hint = StyleHint(
                            is_bold=is_bold,
                            is_italic=is_italic,
                            font_size_pt=font_sz,
                            is_list_item=is_list,
                            list_type=list_type,
                            alignment="center" if (len(grp) == 1 and first["centered"]) else None,
                        )
                        page_items.append((first["y0"], "paragraph", (joined, hint)))

                # Fast, clean diagram extraction:
                # 1. Filter out tiled page backgrounds, page-edge frames, repeated logos, and text-overlaid strips.
                # 2. Merge nearby/overlapping interior image tiles on the page into ONE full diagram region.
                # 3. Render each merged diagram at 150 DPI via page.get_pixmap(dpi=150, clip=merged_rect).
                page_has_text = bool(page_lines[p_idx] or p_idx in page_ocr_texts)
                cand_xrefs = [
                    (xref, w_im, h_im)
                    for xref, w_im, h_im in page_raw_images[p_idx]
                    if xref > 0
                    and xref not in repeated_xrefs
                    and (w_im == 0 or h_im == 0 or (w_im >= 48 and h_im >= 48 and not (len(xref_pages.get(xref, ())) >= 2 and (w_im < 260 or h_im < 260))))
                ]
                if cand_xrefs:
                    try:
                        img_infos = page.get_image_info(xrefs=False)
                    except Exception:
                        img_infos = []
                    interior_rects: list[Any] = []
                    seen_bbox_on_page: set[tuple[int, int, int, int]] = set()
                    repeated_dims = {
                        (w_im, h_im)
                        for xr, w_im, h_im in page_raw_images[p_idx]
                        if len(xref_pages.get(xr, ())) >= 3 and w_im > 0 and h_im > 0
                    }
                    for ii in img_infos:
                        bbox = ii.get("bbox") or (0.0, 0.0, 0.0, 0.0)
                        bkey = (round(bbox[0]), round(bbox[1]), round(bbox[2]), round(bbox[3]))
                        if bkey in seen_bbox_on_page:
                            continue
                        seen_bbox_on_page.add(bkey)
                        w_meta = int(ii.get("width") or 0)
                        h_meta = int(ii.get("height") or 0)
                        rect = pymupdf.Rect(bbox) & page.rect
                        if rect.width < 20 or rect.height < 20:
                            continue
                        if (w_meta, h_meta) in repeated_dims:
                            continue
                        # Skip background/bleed tiles touching the page border on text pages
                        touches_edge = (
                            rect.x0 <= 4.0
                            or rect.y0 <= 4.0
                            or (pw > 0 and rect.x1 >= pw - 4.0)
                            or (ph > 0 and rect.y1 >= ph - 4.0)
                        )
                        if page_has_text and touches_edge:
                            continue
                        if w_meta > 0 and h_meta > 0 and _is_decorative_or_logo_image(
                            w_meta, h_meta, [rect], pw, ph, page_has_text, 1
                        ):
                            continue
                        if page_has_text and _rect_has_header_or_body_text(page, rect, repeated_edges, pw, ph):
                            continue
                        interior_rects.append(rect)

                    merged_rects = _merge_nearby_rects(interior_rects, pad=14.0)
                    for mrect in merged_rects:
                        # Clip slightly inward to avoid hairline border artifacts
                        mrect = mrect & page.rect
                        if mrect.is_empty:
                            continue
                        # Reject full-page background/watermark regions on text pages
                        if page_has_text and pw > 0 and ph > 0:
                            if (mrect.width / pw) >= 0.80 and (mrect.height / ph) >= 0.72:
                                continue
                            if _rect_has_header_or_body_text(page, mrect, repeated_edges, pw, ph):
                                continue
                        try:
                            pix = page.get_pixmap(dpi=150, clip=mrect, alpha=False)
                            w_px, h_px = pix.width, pix.height
                            # Skip tiny icons / slivers (< 120px wide or < 60px tall at 150 DPI)
                            if w_px < 120 or h_px < 60:
                                continue
                            if w_px > IMAGE_EXTRACT_MAX_WIDTH_PX:
                                scale = IMAGE_EXTRACT_MAX_WIDTH_PX / max(mrect.width, 1.0)
                                pix = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale), clip=mrect, alpha=False)
                                w_px, h_px = pix.width, pix.height
                            img_bytes = pix.tobytes("jpeg", jpg_quality=IMAGE_EXTRACT_JPEG_QUALITY)
                        except Exception:
                            continue

                        digest = hashlib.sha256(img_bytes).hexdigest()
                        if digest in seen_hashes:
                            saved_path, w_px, h_px, is_low = seen_hashes[digest]
                        else:
                            out_path = out_img_dir / f"img_{image_seq:03d}.jpg"
                            with out_path.open("wb") as fh:
                                fh.write(img_bytes)
                            is_low = False
                            saved_path = str(out_path)
                            seen_hashes[digest] = (saved_path, w_px, h_px, is_low)
                            image_seq += 1

                        page_items.append((float(mrect.y0), "image", (saved_path, w_px, h_px, is_low)))

                page_items.sort(key=lambda item: item[0])
                first_item_on_page = True
                for _, kind, payload in page_items:
                    if kind == "paragraph":
                        text, hint = payload  # type: ignore[misc]
                        norm_here = re.sub(r"\s+", " ", text.lower()).strip()
                        if norm_here == last_para_norm:
                            continue
                        last_para_norm = norm_here
                        if (
                            first_item_on_page
                            and p_idx > 0
                            and blocks
                            and should_stitch_across_pages(blocks[-1], text, hint)
                        ):
                            blocks[-1].text = collapse_repeated_text(merge_hyphen_break(blocks[-1].text, text))
                            first_item_on_page = False
                            continue
                        blocks.append(RawBlock(block_id=block_seq, type="paragraph", text=text, style_hint=hint))
                        first_item_on_page = False
                    elif kind == "table":
                        tbl_rows: list[list[str]] = payload  # type: ignore[assignment]
                        # Multi-page table continuation: deduplicate repeated header row and merge into previous table
                        if (
                            first_item_on_page
                            and p_idx > 0
                            and blocks
                            and blocks[-1].type == "table"
                            and blocks[-1].table_data
                            and tbl_rows
                            and len(tbl_rows[0]) == len(blocks[-1].table_data[0])
                            and _norm_table_row(tbl_rows[0]) == _norm_table_row(blocks[-1].table_data[0])
                        ):
                            if len(tbl_rows) > 1:
                                blocks[-1].table_data.extend(tbl_rows[1:])
                            first_item_on_page = False
                            continue
                        blocks.append(RawBlock(block_id=block_seq, type="table", table_data=tbl_rows))
                        first_item_on_page = False
                    elif kind == "image":
                        saved_path, w_px, h_px, is_low = payload  # type: ignore[misc]
                        blocks.append(
                            RawBlock(
                                block_id=block_seq,
                                type="image",
                                image_path=saved_path,
                                image_width_px=w_px,
                                image_height_px=h_px,
                                is_low_res=is_low,
                            )
                        )
                        first_item_on_page = False
                    block_seq += 1
            except Exception as exc:
                logger.exception("Error extracting PDF page %d: %s", p_idx + 1, exc)

    inferred_title, cover_img, toc_hint, chapters = _split_into_chapters(
        blocks, src.name, running_headers=running_headers
    )
    if toc_hint_extra and not toc_hint:
        toc_hint = toc_hint_extra
    return RawDocument(
        source_filename=src.name,
        inferred_subject_title=inferred_title,
        cover_image_path=cover_img,
        toc_entries_hint=toc_hint,
        blocks=blocks,
        chapters=chapters,
        total_images_extracted=len(seen_hashes),
        low_res_images_count=low_res_count,
    )


# ---------------------------------------------------------------------------
# DOCX / DOC Extractor
# ---------------------------------------------------------------------------
def extract_docx(
    input_path: str | Path,
    temp_images_dir: str | Path = TEMP_IMAGES_DIR,
    clean_temp_images: bool = True,
) -> RawDocument:
    """Extract ordered blocks (paragraphs, tables, images) from a .docx/.doc file."""
    src_path = Path(input_path)
    docx_path = ensure_docx_path(src_path)
    created_temp_conv = docx_path.resolve() != src_path.resolve() and "aisect_doc_conv_" in str(docx_path.parent)

    out_img_dir = _prepare_run_image_dir(temp_images_dir, clean_temp_images)

    try:
        with docx_path.open("rb") as fh:
            doc = Document(fh)
            styles_by_id = {s.style_id: s.name for s in doc.styles if s.style_id and s.name}
            num_formats = _parse_numbering_formats(docx_path)

            rels = doc.part.rels
            blocks: list[RawBlock] = []
            block_seq = 1
            image_seq = 1
            low_res_count = 0
            seen_hashes_to_path: dict[str, tuple[str, int, int, bool]] = {}
            img_occurrence_counts: dict[str, int] = {}
            last_para_norm = ""

            def _append_docx_paragraph(p_node: ET._Element, *, skip_txbx: bool = False) -> None:
                nonlocal block_seq, last_para_norm
                text, hint = _extract_paragraph_hint(p_node, styles_by_id, num_formats, skip_txbx=skip_txbx)
                if text:
                    norm_here = re.sub(r"\s+", " ", text.lower()).strip()
                    if norm_here != last_para_norm:
                        last_para_norm = norm_here
                        blocks.append(
                            RawBlock(
                                block_id=block_seq,
                                type="paragraph",
                                text=text,
                                style_hint=hint,
                            )
                        )
                        block_seq += 1

            for el in _iter_body_elements(doc.element.body):
                if el.tag == f"{W}p":
                    txbx_elems = list(_iter_txbx_elements(el))
                    _append_docx_paragraph(el, skip_txbx=bool(txbx_elems))
                    for tb_el in txbx_elems:
                        if tb_el.tag == f"{W}p":
                            _append_docx_paragraph(tb_el, skip_txbx=False)
                        elif tb_el.tag == f"{W}tbl":
                            tb_rows = _extract_table_rows(tb_el)
                            if tb_rows:
                                blocks.append(
                                    RawBlock(
                                        block_id=block_seq,
                                        type="table",
                                        text="",
                                        table_data=tb_rows,
                                    )
                                )
                                block_seq += 1

                    embed_rids: list[str] = []
                    for node in _iter_non_fallback_nodes(el):
                        if node.tag == f"{A}blip":
                            rid = node.get(f"{R}embed")
                            if rid:
                                embed_rids.append(rid)
                        elif node.tag == f"{V}imagedata":
                            rid = node.get(f"{R}id")
                            if rid:
                                embed_rids.append(rid)

                    for rid in embed_rids:
                        rel = rels.get(rid)
                        if rel is None or rel.is_external:
                            continue
                        try:
                            img_bytes = rel.target_part.blob
                        except Exception:
                            continue

                        digest = hashlib.sha256(img_bytes).hexdigest()
                        img_occurrence_counts[digest] = img_occurrence_counts.get(digest, 0) + 1
                        if digest in seen_hashes_to_path:
                            saved_path, w_px, h_px, is_low = seen_hashes_to_path[digest]
                        else:
                            try:
                                saved_path, w_px, h_px, is_low = _save_extracted_image(
                                    img_bytes, out_img_dir, image_seq, prefer_jpeg=True
                                )
                                seen_hashes_to_path[digest] = (saved_path, w_px, h_px, is_low)
                                image_seq += 1
                            except Exception:
                                continue

                        if is_low:
                            low_res_count += 1

                        blocks.append(
                            RawBlock(
                                block_id=block_seq,
                                type="image",
                                text=digest,  # temporary digest key for repeated-logo filter below
                                image_path=saved_path,
                                image_width_px=w_px,
                                image_height_px=h_px,
                                is_low_res=is_low,
                            )
                        )
                        block_seq += 1

                elif el.tag == f"{W}tbl":
                    table_data = _extract_table_rows(el)
                    if table_data:
                        blocks.append(
                            RawBlock(
                                block_id=block_seq,
                                type="table",
                                text="",
                                table_data=table_data,
                            )
                        )
                        block_seq += 1

            # Filter out repeated small logo images (3+ times) and tiny icon slivers (< 120x60px)
            filtered_blocks: list[RawBlock] = []
            for blk in blocks:
                if blk.type == "image":
                    occ = img_occurrence_counts.get(blk.text, 1)
                    blk.text = ""
                    w_px = blk.image_width_px or 0
                    h_px = blk.image_height_px or 0
                    if w_px < 120 or h_px < 60:
                        continue
                    if occ >= 3 and (w_px < 260 or h_px < 260):
                        continue
                filtered_blocks.append(blk)
            blocks = filtered_blocks
    finally:
        if created_temp_conv:
            safe_rmtree(docx_path.parent)

    inferred_title, cover_img, toc_hint, chapters = _split_into_chapters(
        blocks, src_path.name
    )

    return RawDocument(
        source_filename=src_path.name,
        inferred_subject_title=inferred_title,
        cover_image_path=cover_img,
        toc_entries_hint=toc_hint,
        blocks=blocks,
        chapters=chapters,
        total_images_extracted=len(seen_hashes_to_path),
        low_res_images_count=low_res_count,
    )
