"""Document extraction engine for raw .docx (and auto-converted .doc) manuscripts.

Preserves exact reading order across paragraphs, tables, and inline/VML images,
saves extracted images sequentially to output/temp_images/, and chunks content
into chapter boundaries for downstream AI structuring.
"""

from __future__ import annotations

import hashlib
import io
import os
import re
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Literal, Optional

import lxml.etree as ET
from docx import Document
from PIL import Image
from pydantic import BaseModel, Field

from src.config import IMAGE_MIN_RES_WIDTH_PX, TEMP_IMAGES_DIR

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
V_NS = "urn:schemas-microsoft-com:vml"

W = f"{{{W_NS}}}"
R = f"{{{R_NS}}}"
A = f"{{{A_NS}}}"
V = f"{{{V_NS}}}"

_CHAPTER_HEADING_RE = re.compile(
    r"^\s*(?:chapter|unit|module)\s+([ivxlcdm]+|\d+)\s*(?:[:.\-–—]\s*(.+))?$",
    re.IGNORECASE,
)


class StyleHint(BaseModel):
    """Formatting metadata extracted from the raw Word paragraph."""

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


def roman_to_int(roman: str) -> int:
    """Convert a Roman numeral string (e.g., 'IV') to an integer."""
    roman_map = {"I": 1, "V": 5, "X": 10, "L": 50, "C": 100, "D": 500, "M": 1000}
    s = roman.strip().upper()
    if s.isdigit():
        return int(s)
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


def ensure_docx_path(input_path: str | Path) -> Path:
    """Return a .docx Path, converting legacy .doc files via Word COM or LibreOffice."""
    path = Path(input_path).resolve()
    if not path.exists():
        raise FileNotFoundError(f"Input file not found: {path}")
    if path.suffix.lower() == ".docx":
        return path
    if path.suffix.lower() != ".doc":
        raise ValueError(f"Unsupported input format '{path.suffix}'. Expected .docx or .doc.")

    tmp_dir = Path(tempfile.mkdtemp(prefix="aisect_doc_conv_"))
    target_docx = tmp_dir / f"{path.stem}.docx"

    # Attempt 1: Microsoft Word COM automation on Windows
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
                doc.SaveAs2(str(target_docx), FileFormat=16)  # wdFormatXMLDocument
                doc.Close(False)
            finally:
                word.Quit()
                pythoncom.CoUninitialize()
            if target_docx.exists():
                return target_docx
        except Exception:
            pass

    # Attempt 2: LibreOffice headless conversion
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        subprocess.run(
            [soffice, "--headless", "--convert-to", "docx", "--outdir", str(tmp_dir), str(path)],
            check=True,
            capture_output=True,
            timeout=120,
        )
        if target_docx.exists():
            return target_docx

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


def _clean_text(text: str) -> str:
    """Normalize non-breaking spaces and internal whitespace while preserving text."""
    text = text.replace("\xa0", " ").replace("\u200b", "")
    text = re.sub(r"[ \t]+", " ", text)
    return text.strip()


def _extract_paragraph_hint(
    p_el: ET._Element,
    styles_by_id: dict[str, str],
    num_formats: dict[str, str],
) -> tuple[str, StyleHint]:
    """Extract normalized paragraph text and formatting hints from a w:p element."""
    parts: list[str] = []
    for node in p_el.iter():
        if node.tag == f"{W}t":
            if node.text:
                parts.append(node.text)
        elif node.tag == f"{W}tab":
            parts.append(" ")
        elif node.tag in (f"{W}br", f"{W}cr"):
            parts.append(" ")
    text = _clean_text("".join(parts))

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

    # Also catch explicit inline bullet characters or numbered list syntax
    if not is_list_item and text:
        if text.startswith(("•", "", "▪", "◦", "– ", "- ")):
            is_list_item = True
            list_type = "bullet"

    # Inspect run-level bold / italic / font size across non-empty runs
    bold_chars = 0
    italic_chars = 0
    total_chars = 0
    sizes: list[float] = []

    for r_el in p_el.findall(f".//{W}r"):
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
) -> tuple[str, int, int, bool]:
    """Save image bytes as PNG in out_dir and return (path, width_px, height_px, is_low_res)."""
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / f"img_{seq_idx:03d}.png"
    with Image.open(io.BytesIO(img_bytes)) as img:
        width_px, height_px = img.size
        if img.mode == "P" and "transparency" in img.info:
            img = img.convert("RGBA")
        elif img.mode not in ("RGB", "RGBA"):
            img = img.convert("RGBA" if "A" in img.mode else "RGB")
        img.save(out_path, format="PNG")
    is_low_res = width_px < IMAGE_MIN_RES_WIDTH_PX
    return str(out_path), width_px, height_px, is_low_res


def _iter_body_elements(body_el: ET._Element):
    """Yield direct w:p and w:tbl elements in document order (unwrapping w:sdt)."""
    for child in body_el:
        if child.tag in (f"{W}p", f"{W}tbl"):
            yield child
        elif child.tag == f"{W}sdt":
            sdt_content = child.find(f"{W}sdtContent")
            if sdt_content is not None:
                yield from _iter_body_elements(sdt_content)


def _extract_table_rows(tbl_el: ET._Element) -> list[list[str]]:
    """Extract cell text rows from a w:tbl element."""
    rows: list[list[str]] = []
    for tr_el in tbl_el.findall(f"{W}tr"):
        row_cells: list[str] = []
        for tc_el in tr_el.findall(f"{W}tc"):
            cell_paras: list[str] = []
            for p_el in tc_el.findall(f"{W}p"):
                txt = _clean_text("".join(t.text or "" for t in p_el.iter(f"{W}t")))
                if txt:
                    cell_paras.append(txt)
            row_cells.append("\n".join(cell_paras))
        if any(cell.strip() for cell in row_cells):
            rows.append(row_cells)
    return rows


def _is_toc_table(table_data: list[list[str]]) -> bool:
    """Detect whether a front-matter table is a raw Table of Contents table."""
    if not table_data:
        return False
    flat = " ".join(" ".join(row) for row in table_data[:3]).lower()
    return ("chapter" in flat or "unit" in flat) and len(table_data[0]) in (2, 3)


def _infer_subject_title(blocks: list[RawBlock], source_filename: str) -> str:
    """Infer subject/course title from early bold/large heading blocks or filename."""
    for blk in blocks[:15]:
        if blk.type != "paragraph":
            continue
        txt = blk.text.strip()
        if not txt:
            continue
        lower = txt.lower()
        if lower.startswith("table of content") or _CHAPTER_HEADING_RE.match(txt):
            break
        if len(txt) <= 120:
            # Clean course codes like "GE – LS 5.2: Intellectual Property Rights"
            if ":" in txt and len(txt.split(":", 1)[1].strip()) >= 4:
                return txt.split(":", 1)[1].strip()
            return txt
    stem = Path(source_filename).stem
    stem = re.sub(r"^\d+\.\s*", "", stem)
    return stem.replace("_", " ").strip()


def _split_into_chapters(
    blocks: list[RawBlock],
    source_filename: str,
) -> tuple[str, Optional[str], list[tuple[str, str]], list[ChapterRawChunk]]:
    """Identify cover image, front-matter TOC, subject title, and split blocks by chapter."""
    inferred_title = _infer_subject_title(blocks, source_filename)
    cover_image_path: Optional[str] = None
    toc_hint: list[tuple[str, str]] = []
    chapters: list[ChapterRawChunk] = []

    current_chapter: Optional[ChapterRawChunk] = None
    seen_first_chapter = False

    for idx, blk in enumerate(blocks):
        if blk.type == "paragraph":
            m = _CHAPTER_HEADING_RE.match(blk.text)
            if m and len(blk.text) < 160:
                seen_first_chapter = True
                chap_num = roman_to_int(m.group(1))
                chap_title = (m.group(2) or "").strip()
                if not chap_title and idx + 1 < len(blocks) and blocks[idx + 1].type == "paragraph":
                    next_txt = blocks[idx + 1].text.strip()
                    if next_txt and len(next_txt) < 120 and not next_txt.lower().startswith("learning"):
                        chap_title = next_txt
                if current_chapter is not None:
                    chapters.append(current_chapter)
                current_chapter = ChapterRawChunk(
                    chapter_number=chap_num,
                    chapter_title=chap_title or f"Chapter {chap_num}",
                    blocks=[],
                )
                continue

            if not seen_first_chapter:
                # Ignore front-matter "Table of Content" label and title paragraph
                continue

        elif blk.type == "image" and not seen_first_chapter:
            if cover_image_path is None:
                cover_image_path = blk.image_path
            continue

        elif blk.type == "table" and not seen_first_chapter and blk.table_data:
            if _is_toc_table(blk.table_data):
                for row in blk.table_data:
                    if len(row) >= 2:
                        toc_hint.append((row[0].strip(), row[1].strip()))
            continue

        if current_chapter is not None:
            current_chapter.blocks.append(blk)

    if current_chapter is not None:
        chapters.append(current_chapter)

    # Fallback if manuscript had no explicit "Chapter X" markers: wrap all content in Chapter 1
    if not chapters:
        content_blocks = [
            b for b in blocks
            if not (b.type == "image" and b.image_path == cover_image_path)
        ]
        chapters.append(
            ChapterRawChunk(
                chapter_number=1,
                chapter_title=inferred_title,
                blocks=content_blocks,
            )
        )

    return inferred_title, cover_image_path, toc_hint, chapters


def extract_docx(
    input_path: str | Path,
    temp_images_dir: str | Path = TEMP_IMAGES_DIR,
    clean_temp_images: bool = True,
) -> RawDocument:
    """Extract ordered blocks (paragraphs, tables, images) from a .docx/.doc file."""
    docx_path = ensure_docx_path(input_path)
    out_img_dir = Path(temp_images_dir)
    if clean_temp_images and out_img_dir.exists():
        for old_file in out_img_dir.glob("img_*.png"):
            old_file.unlink(missing_ok=True)
    out_img_dir.mkdir(parents=True, exist_ok=True)

    doc = Document(str(docx_path))
    styles_by_id = {s.style_id: s.name for s in doc.styles if s.style_id and s.name}
    num_formats = _parse_numbering_formats(docx_path)

    rels = doc.part.rels
    blocks: list[RawBlock] = []
    block_seq = 1
    image_seq = 1
    low_res_count = 0
    seen_hashes_to_path: dict[str, tuple[str, int, int, bool]] = {}

    for el in _iter_body_elements(doc.element.body):
        if el.tag == f"{W}p":
            text, hint = _extract_paragraph_hint(el, styles_by_id, num_formats)
            if text:
                blocks.append(
                    RawBlock(
                        block_id=block_seq,
                        type="paragraph",
                        text=text,
                        style_hint=hint,
                    )
                )
                block_seq += 1

            # Extract embedded drawing / VML images in paragraph order
            embed_rids: list[str] = []
            for blip in el.iter(f"{A}blip"):
                rid = blip.get(f"{R}embed")
                if rid:
                    embed_rids.append(rid)
            for v_img in el.iter(f"{V}imagedata"):
                rid = v_img.get(f"{R}id")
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
                if digest in seen_hashes_to_path:
                    saved_path, w_px, h_px, is_low = seen_hashes_to_path[digest]
                else:
                    try:
                        saved_path, w_px, h_px, is_low = _save_extracted_image(
                            img_bytes, out_img_dir, image_seq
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
                        text="",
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

    inferred_title, cover_img, toc_hint, chapters = _split_into_chapters(
        blocks, Path(input_path).name
    )

    return RawDocument(
        source_filename=Path(input_path).name,
        inferred_subject_title=inferred_title,
        cover_image_path=cover_img,
        toc_entries_hint=toc_hint,
        blocks=blocks,
        chapters=chapters,
        total_images_extracted=len(seen_hashes_to_path),
        low_res_images_count=low_res_count,
    )
