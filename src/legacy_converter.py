"""Universal input normalization & extraction for AISECT Learn manuscripts.

Detects real file format by **magic bytes / content signature** (not filename extension),
so files without extensions or with misleading dots like
`4. Pedagogy in ECE Nursery Education (P-5)` work reliably:

  * `PK\\x03\\x04` (ZIP with `word/document.xml`) -> `.docx`
  * `\\xD0\\xCF\\x11\\xE0` (OLE2 binary)         -> legacy `.doc` (auto-converted via MS Word COM / LibreOffice)
  * `%PDF`                                       -> `.pdf` (via `src.extractor.extract_pdf` with OCR & noise filters)
  * `{\\rtf`                                      -> `.rtf` (parsed into styled paragraph blocks)
  * UTF-8 / UTF-16 / CP1252 plain text           -> `.txt` / `.md` (parsed into chapter/section blocks)

All formats are normalized into the exact same `RawDocument` / `RawBlock` / `StyleHint`
intermediate representation used by `src/ai_structurer.py`.
"""

from __future__ import annotations

import os
import re
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path
from typing import Callable, Literal, Optional

from src.config import CONVERTED_DIR, TEMP_IMAGES_DIR
from src.extractor import (
    _MD_HEADING_RE,
    FileKind,
    RawBlock,
    RawDocument,
    StyleHint,
    _split_into_chapters,
    collapse_repeated_text,
    extract_docx,
    extract_pdf,
    infer_subject_title_smart,
    safe_rmtree,
    safe_unlink,
    sniff_format,
    _decode_text_bytes,
)

_KNOWN_EXTENSIONS = (".docx", ".doc", ".pdf", ".txt", ".md", ".markdown", ".rtf")

_CHAPTER_HEADING_EXTENDED_RE = re.compile(
    r"^\s*(?:chapter|unit|module|section|session|lesson)\s*[-–—:#.]?\s*([ivxlcdm]+|\d+)\s*(?:[:.\-–—]\s*(.+))?$",
    re.IGNORECASE,
)
_BULLET_LINE_RE = re.compile(r"^\s*(?:[•●▪◦‣]|[-*+]\s+)\s*(.+)$")
_NUMBERED_LINE_RE = re.compile(r"^\s*(?:(?:\d{1,3}|[a-zA-Z])\)|\(\d{1,3}\)|\(\s*[a-zA-Z]\s*\)|\d{1,3}\.)\s+(.+)$")


class LegacyConversionError(RuntimeError):
    """Raised when an input manuscript cannot be converted or read."""


# ---------------------------------------------------------------------------
# Magic-Byte Format Sniffing & Path Helpers
# ---------------------------------------------------------------------------
def clean_stem(name: str | Path) -> str:
    """File stem safe for output names. Only strips real known extensions, preserving dots in titles."""
    n = Path(str(name)).name
    low = n.lower()
    for ext in _KNOWN_EXTENSIONS:
        if low.endswith(ext):
            n = n[: -len(ext)]
            break
    n = re.sub(r'[<>:"/\\|?*]', "_", n).strip().rstrip(".").strip()
    return n or "document"


def list_input_files(input_dir: str | Path) -> list[Path]:
    """All supported manuscripts in a folder (including extension-less ones). Skips Office lock files."""
    d = Path(input_dir)
    if not d.exists():
        return []
    out: list[Path] = []
    for p in sorted(d.iterdir()):
        if not p.is_file() or p.name.startswith(("~$", ".")):
            continue
        if sniff_format(p) != "unknown":
            out.append(p)
    return out


# ---------------------------------------------------------------------------
# Legacy .doc -> .docx Converters
# ---------------------------------------------------------------------------
def _convert_with_word_com(src: Path, dst: Path) -> None:
    import pythoncom  # type: ignore
    import win32com.client  # type: ignore

    pythoncom.CoInitialize()
    word = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        document = word.Documents.Open(
            str(src.resolve()), ReadOnly=True, ConfirmConversions=False, AddToRecentFiles=False
        )
        try:
            document.SaveAs2(str(dst.resolve()), FileFormat=16)
        finally:
            document.Close(False)
    finally:
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def _find_soffice() -> Optional[str]:
    for exe in ("soffice", "libreoffice", "soffice.exe"):
        found = shutil.which(exe)
        if found:
            return found
    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/usr/bin/soffice",
    ]
    return next((c for c in candidates if Path(c).exists()), None)


def _convert_with_libreoffice(src: Path, dst: Path) -> None:
    soffice = _find_soffice()
    if not soffice:
        raise LegacyConversionError("LibreOffice (soffice) was not found.")
    out_dir = dst.parent
    profile = Path(tempfile.mkdtemp(prefix="lo_profile_"))
    try:
        profile_uri = profile.resolve().as_uri()
        cmd = [
            soffice,
            f"-env:UserInstallation={profile_uri}",
            "--headless",
            "--convert-to",
            "docx:MS Word 2007 XML",
            "--outdir",
            str(out_dir),
            str(src),
        ]
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=240)
    finally:
        safe_rmtree(profile)
    produced = out_dir / f"{src.stem}.docx"
    if proc.returncode != 0 or not produced.exists():
        raise LegacyConversionError(f"LibreOffice conversion failed: {proc.stderr.strip() or proc.stdout.strip()}")
    if produced.resolve() != dst.resolve():
        shutil.move(str(produced), str(dst))


def ensure_docx(path: str | Path, work_dir: str | Path) -> Path:
    """Return a real `.docx` path for `.docx` or legacy `.doc` inputs (converting `.doc` if needed)."""
    src = Path(path)
    work = Path(work_dir)
    work.mkdir(parents=True, exist_ok=True)
    kind = sniff_format(src)

    if kind == "docx":
        if src.suffix.lower() == ".docx":
            return src
        dst = work / f"{clean_stem(src.name)}.docx"
        shutil.copy2(src, dst)
        return dst

    if kind == "doc":
        stem = clean_stem(src.name)
        staged = work / f"{stem}.doc"
        shutil.copy2(src, staged)
        dst = work / f"{stem}.docx"
        safe_unlink(dst)
        errors: list[str] = []
        if os.name == "nt":
            try:
                _convert_with_word_com(staged, dst)
                if dst.exists():
                    return dst
            except Exception as exc:
                errors.append(f"MS Word COM: {exc}")
        try:
            _convert_with_libreoffice(staged, dst)
            if dst.exists():
                return dst
        except Exception as exc:
            errors.append(f"LibreOffice: {exc}")
        raise LegacyConversionError(
            f"Could not convert legacy .doc '{src.name}' to .docx. Install MS Word (+ `pip install pywin32`) "
            f"or LibreOffice, or re-save the file as .docx.  Details: " + " | ".join(errors)
        )

    raise LegacyConversionError(
        f"'{src.name}' is not a .docx or .doc file (detected format: {kind})."
    )


# ---------------------------------------------------------------------------
# TXT / Markdown / RTF Extractors
# ---------------------------------------------------------------------------
_RTF_SKIP_DEST = {
    "fonttbl", "colortbl", "stylesheet", "info", "pict", "object", "header",
    "footer", "headerl", "headerr", "headerf", "footerl", "footerr", "footerf",
    "fldinst", "listtable", "listoverridetable", "revtbl", "rsidtbl",
}


def _rtf_to_styled_lines(rtf_text: str) -> list[tuple[str, bool, bool, Optional[float]]]:
    """Lightweight pure-Python RTF parser extracting paragraphs with bold/italic/font-size hints."""
    stack: list[tuple[bool, bool, Optional[float], int, bool]] = []
    bold = False
    italic = False
    font_pt: Optional[float] = None
    uc_skip = 1
    skip_group = False

    lines: list[tuple[str, bool, bool, Optional[float]]] = []
    cur_chars: list[str] = []
    cur_bold_chars = 0
    cur_italic_chars = 0
    cur_total_chars = 0
    cur_sizes: list[float] = []

    def _flush() -> None:
        nonlocal cur_chars, cur_bold_chars, cur_italic_chars, cur_total_chars, cur_sizes
        txt = collapse_repeated_text("".join(cur_chars))
        if txt:
            b_flag = cur_total_chars > 0 and (cur_bold_chars / cur_total_chars) >= 0.70
            i_flag = cur_total_chars > 0 and (cur_italic_chars / cur_total_chars) >= 0.70
            sz = max(cur_sizes) if cur_sizes else None
            lines.append((txt, b_flag, i_flag, sz))
        cur_chars = []
        cur_bold_chars = 0
        cur_italic_chars = 0
        cur_total_chars = 0
        cur_sizes = []

    def _append_text(s: str) -> None:
        nonlocal cur_bold_chars, cur_italic_chars, cur_total_chars
        if skip_group or not s:
            return
        cur_chars.append(s)
        stripped = s.strip()
        if stripped:
            n = len(stripped)
            cur_total_chars += n
            if bold:
                cur_bold_chars += n
            if italic:
                cur_italic_chars += n
            if font_pt:
                cur_sizes.append(font_pt)

    i = 0
    n = len(rtf_text)
    while i < n:
        ch = rtf_text[i]
        if ch == "{":
            stack.append((bold, italic, font_pt, uc_skip, skip_group))
            i += 1
        elif ch == "}":
            if stack:
                bold, italic, font_pt, uc_skip, skip_group = stack.pop()
            i += 1
        elif ch == "\\":
            i += 1
            if i >= n:
                break
            nxt = rtf_text[i]
            if nxt in ("\\", "{", "}"):
                _append_text(nxt)
                i += 1
            elif nxt == "'":
                hex_part = rtf_text[i + 1 : i + 3]
                try:
                    _append_text(bytes.fromhex(hex_part).decode("cp1252"))
                except Exception:
                    pass
                i += 3
            elif nxt == "*":
                skip_group = True
                i += 1
            elif nxt in ("~", "_", "-"):
                _append_text(" " if nxt == "~" else "-")
                i += 1
            elif nxt in ("\r", "\n"):
                _flush()
                i += 1
            elif nxt.isalpha():
                m = re.match(r"([a-zA-Z]+)(-?\d+)? ?", rtf_text[i:])
                if m:
                    word = m.group(1)
                    param = m.group(2)
                    i += len(m.group(0))
                    if word in _RTF_SKIP_DEST:
                        skip_group = True
                    elif not skip_group:
                        if word in ("par", "line", "row"):
                            _flush()
                        elif word == "tab":
                            _append_text(" ")
                        elif word == "pard":
                            bold = False
                            italic = False
                        elif word == "b":
                            bold = (param != "0")
                        elif word == "i":
                            italic = (param != "0")
                        elif word == "fs" and param:
                            try:
                                font_pt = int(param) / 2.0
                            except ValueError:
                                pass
                        elif word == "uc" and param:
                            try:
                                uc_skip = max(0, int(param))
                            except ValueError:
                                pass
                        elif word == "u" and param:
                            try:
                                code = int(param)
                                if code < 0:
                                    code += 65536
                                _append_text(chr(code))
                            except ValueError:
                                pass
                            skipped = 0
                            while skipped < uc_skip and i < n and rtf_text[i] not in ("\\", "{", "}"):
                                i += 1
                                skipped += 1
                        elif word == "emdash":
                            _append_text("—")
                        elif word == "endash":
                            _append_text("–")
                        elif word in ("lquote", "rquote"):
                            _append_text("'")
                        elif word in ("ldblquote", "rdblquote"):
                            _append_text('"')
                        elif word == "bullet":
                            _append_text("• ")
                else:
                    i += 1
            else:
                i += 1
        elif ch in ("\r", "\n"):
            i += 1
        else:
            _append_text(ch)
            i += 1

    _flush()
    return lines


def _extract_rtf(src: Path) -> RawDocument:
    with src.open("rb") as fh:
        raw_bytes = fh.read()
    text = raw_bytes.decode("cp1252", errors="replace")
    styled_lines = _rtf_to_styled_lines(text)
    blocks: list[RawBlock] = []
    for idx, (line, is_bold, is_italic, font_pt) in enumerate(styled_lines, start=1):
        is_list = False
        list_type: Optional[Literal["bullet", "numbered"]] = None
        if _BULLET_LINE_RE.match(line):
            is_list = True
            list_type = "bullet"
        elif _NUMBERED_LINE_RE.match(line) and not (is_bold and len(line) < 100):
            is_list = True
            list_type = "numbered"
        blocks.append(
            RawBlock(
                block_id=idx,
                type="paragraph",
                text=line,
                style_hint=StyleHint(
                    is_bold=is_bold,
                    is_italic=is_italic,
                    font_size_pt=font_pt,
                    is_list_item=is_list,
                    list_type=list_type,
                ),
            )
        )
    inferred_title, cover_img, toc_hint, chapters = _split_into_chapters(blocks, src.name)
    return RawDocument(
        source_filename=src.name,
        inferred_subject_title=inferred_title,
        cover_image_path=cover_img,
        toc_entries_hint=toc_hint,
        blocks=blocks,
        chapters=chapters,
    )


def _strip_md_inline(text: str) -> tuple[str, bool, bool]:
    s = text.strip()
    is_bold = False
    is_italic = False
    if (s.startswith("**") and s.endswith("**") and len(s) > 4) or (
        s.startswith("__") and s.endswith("__") and len(s) > 4
    ):
        s = s[2:-2].strip()
        is_bold = True
    elif s.startswith("*") and s.endswith("*") and len(s) > 2 and not s.startswith("**"):
        s = s[1:-1].strip()
        is_italic = True
    s = re.sub(r"\*\*(.+?)\*\*", r"\1", s)
    s = re.sub(r"`([^`]+)`", r"\1", s)
    return collapse_repeated_text(s), is_bold, is_italic


def _is_standalone_line(line: str) -> bool:
    s = line.strip()
    if not s:
        return True
    if _MD_HEADING_RE.match(s) or _CHAPTER_HEADING_EXTENDED_RE.match(s):
        return True
    if _BULLET_LINE_RE.match(s) or _NUMBERED_LINE_RE.match(s):
        return True
    if re.match(r"^\s*\d+(?:\.\d+)+\.?\s+\S", s) and len(s) < 120:
        return True
    if len(s) <= 75 and (s.isupper() or s.endswith(":")):
        return True
    return False


def _join_text_lines(lines: list[str]) -> str:
    if not lines:
        return ""
    out = lines[0]
    for nxt in lines[1:]:
        if out.endswith("-") and len(out) >= 2 and out[-2].isalpha() and nxt and nxt[0].islower():
            out = out[:-1] + nxt
        else:
            out = f"{out} {nxt}"
    return collapse_repeated_text(out)


def _extract_text_or_markdown(src: Path, kind: Literal["txt", "md"]) -> RawDocument:
    with src.open("rb") as fh:
        raw_bytes = fh.read()
    decoded = _decode_text_bytes(raw_bytes)
    if decoded is None:
        raise LegacyConversionError(f"Could not decode text file '{src.name}'.")

    raw_lines = decoded.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    blocks: list[RawBlock] = []
    block_seq = 1
    i = 0
    para_buf: list[str] = []

    def _flush_para() -> None:
        nonlocal block_seq, para_buf
        if not para_buf:
            return
        joined = _join_text_lines(para_buf)
        para_buf = []
        if not joined:
            return
        cleaned, is_b, is_i = _strip_md_inline(joined) if kind == "md" else (joined, False, False)
        if not is_b and len(cleaned) <= 90 and cleaned.isupper() and any(c.isalpha() for c in cleaned):
            is_b = True
        blocks.append(
            RawBlock(
                block_id=block_seq,
                type="paragraph",
                text=cleaned,
                style_hint=StyleHint(is_bold=is_b, is_italic=is_i, font_size_pt=12.0),
            )
        )
        block_seq += 1

    while i < len(raw_lines):
        ln = raw_lines[i]
        stripped = ln.strip()

        if not stripped:
            _flush_para()
            i += 1
            continue

        if kind == "md" and stripped.startswith("|") and stripped.endswith("|") and "|" in stripped[1:-1]:
            _flush_para()
            table_rows: list[list[str]] = []
            while i < len(raw_lines):
                row_s = raw_lines[i].strip()
                if not (row_s.startswith("|") and row_s.endswith("|")):
                    break
                cells = [collapse_repeated_text(c.strip()) for c in row_s.strip("|").split("|")]
                if not all(re.fullmatch(r":?-{2,}:?", c or "-") for c in cells):
                    table_rows.append(cells)
                i += 1
            if table_rows:
                blocks.append(RawBlock(block_id=block_seq, type="table", table_data=table_rows))
                block_seq += 1
            continue

        md_h = _MD_HEADING_RE.match(stripped) if kind == "md" else None
        if md_h:
            _flush_para()
            level = min(len(md_h.group(1)), 4)
            h_text, _, _ = _strip_md_inline(md_h.group(2))
            sz_map = {1: 22.0, 2: 18.0, 3: 15.0, 4: 13.0}
            blocks.append(
                RawBlock(
                    block_id=block_seq,
                    type="paragraph",
                    text=h_text,
                    style_hint=StyleHint(
                        style_name=f"Heading {level}",
                        is_bold=True,
                        font_size_pt=sz_map.get(level, 14.0),
                    ),
                )
            )
            block_seq += 1
            i += 1
            continue

        if _BULLET_LINE_RE.match(stripped):
            _flush_para()
            cleaned, is_b, is_i = (
                _strip_md_inline(stripped) if kind == "md" else (collapse_repeated_text(stripped), False, False)
            )
            blocks.append(
                RawBlock(
                    block_id=block_seq,
                    type="paragraph",
                    text=cleaned,
                    style_hint=StyleHint(
                        is_bold=is_b, is_italic=is_i, font_size_pt=12.0, is_list_item=True, list_type="bullet"
                    ),
                )
            )
            block_seq += 1
            i += 1
            continue

        if _NUMBERED_LINE_RE.match(stripped) and not re.match(r"^\d+\.\d+", stripped):
            _flush_para()
            cleaned, is_b, is_i = (
                _strip_md_inline(stripped) if kind == "md" else (collapse_repeated_text(stripped), False, False)
            )
            blocks.append(
                RawBlock(
                    block_id=block_seq,
                    type="paragraph",
                    text=cleaned,
                    style_hint=StyleHint(
                        is_bold=is_b, is_italic=is_i, font_size_pt=12.0, is_list_item=True, list_type="numbered"
                    ),
                )
            )
            block_seq += 1
            i += 1
            continue

        if _is_standalone_line(stripped):
            _flush_para()
            cleaned, is_b, is_i = (
                _strip_md_inline(stripped) if kind == "md" else (collapse_repeated_text(stripped), False, False)
            )
            looks_heading = bool(
                _CHAPTER_HEADING_EXTENDED_RE.match(cleaned)
                or re.match(r"^\d+(?:\.\d+)+\.?\s+\S", cleaned)
                or (len(cleaned) <= 75 and cleaned.isupper())
            )
            blocks.append(
                RawBlock(
                    block_id=block_seq,
                    type="paragraph",
                    text=cleaned,
                    style_hint=StyleHint(
                        is_bold=is_b or looks_heading,
                        is_italic=is_i,
                        font_size_pt=16.0 if looks_heading else 12.0,
                    ),
                )
            )
            block_seq += 1
            i += 1
            continue

        para_buf.append(stripped)
        i += 1

    _flush_para()

    inferred_title, cover_img, toc_hint, chapters = _split_into_chapters(blocks, src.name)
    return RawDocument(
        source_filename=src.name,
        inferred_subject_title=inferred_title,
        cover_image_path=cover_img,
        toc_entries_hint=toc_hint,
        blocks=blocks,
        chapters=chapters,
    )


# ---------------------------------------------------------------------------
# Universal Public Entrypoint
# ---------------------------------------------------------------------------
def extract_any(
    input_path: str | Path,
    temp_images_dir: str | Path = TEMP_IMAGES_DIR,
    converted_dir: str | Path = CONVERTED_DIR,
    clean_temp_images: bool = True,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
) -> RawDocument:
    """Detect format by magic bytes and extract any manuscript into a normalized RawDocument."""
    src = Path(input_path)
    if not src.exists():
        raise FileNotFoundError(f"Input file not found: {src}")

    kind = sniff_format(src)
    img_dir = Path(temp_images_dir)

    if kind in ("docx", "doc"):
        docx_in = ensure_docx(src, Path(converted_dir))
        raw_doc = extract_docx(docx_in, temp_images_dir=img_dir, clean_temp_images=clean_temp_images)
        raw_doc.source_filename = src.name
        raw_doc.inferred_subject_title = infer_subject_title_smart(raw_doc.blocks, src.name)
        return raw_doc

    if kind == "pdf":
        return extract_pdf(
            src,
            temp_images_dir=img_dir,
            clean_temp_images=clean_temp_images,
            progress_callback=progress_callback,
        )

    if kind == "rtf":
        return _extract_rtf(src)

    if kind in ("txt", "md"):
        return _extract_text_or_markdown(src, kind)

    raise LegacyConversionError(
        f"Unsupported or unrecognized file format for '{src.name}'. "
        "Supported manuscripts: .docx, .doc, .pdf, .txt, .md, .rtf (even without filename extensions)."
    )
