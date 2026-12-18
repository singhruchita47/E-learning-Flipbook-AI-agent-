"""Map PDF pages -> chapters -> structured blocks (so "Page 4" in chat resolves to real content).

Works on the *actual exported PDF* (so it is correct regardless of whether MS Word or LibreOffice
paginated it): it extracts each page's text with PyMuPDF and matches it against the structured JSON.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

from src.ai_structurer import ContentBlock, StructuredDocument


@dataclass
class PageInfo:
    page: int                                  # 1-based, same as the page number in the viewer/footer
    kind: str                                  # "cover" | "toc" | "chapter" | "other"
    chapter_number: Optional[int] = None
    section: str = ""                          # "separator" | "objectives" | "content" | "summary" | "questions"
    block_indices: list[int] = field(default_factory=list)


@dataclass
class PageMap:
    total_pages: int
    pages: dict[int, PageInfo]

    def get(self, page: int) -> Optional[PageInfo]:
        return self.pages.get(page)

    def chapter_pages(self, chapter_number: int) -> list[int]:
        return sorted(p for p, i in self.pages.items() if i.chapter_number == chapter_number)

    def first_content_page(self, chapter_number: int) -> Optional[int]:
        """First page after the chapter separator (the 'opening page' of the chapter)."""
        pages = self.chapter_pages(chapter_number)
        return pages[1] if len(pages) > 1 else (pages[0] if pages else None)


def _norm(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "")).strip().lower()


def block_key(blk: ContentBlock, n: int = 42) -> str:
    """Short normalised text fingerprint of a block as it appears in the PDF."""
    if blk.block_type in ("image", "table"):
        return _norm(blk.caption or "")[:n]
    if blk.block_type == "callout":
        return _norm(blk.title or blk.text or (blk.items[0] if blk.items else ""))[:n]
    return _norm(blk.text)[:n]


def build_page_map(pdf_path: str | Path, structured: StructuredDocument) -> Optional[PageMap]:
    """Return a PageMap, or None if PyMuPDF is unavailable / the PDF cannot be read."""
    try:
        import pymupdf  # type: ignore
    except ImportError:
        try:
            import fitz as pymupdf  # type: ignore  # older PyMuPDF
        except ImportError:
            return None

    try:
        with pymupdf.open(str(pdf_path)) as pdf:
            texts = [_norm(pdf[i].get_text()) for i in range(pdf.page_count)]
    except Exception:
        return None

    total = len(texts)
    starts: dict[int, int] = {}
    cursor = 1  # index 0 is the cover; chapters start after the TOC
    for ch in structured.chapters:
        pat = re.compile(rf"chapter - {ch.chapter_number}(?!\d)")
        for idx in range(cursor, total):
            if pat.search(texts[idx]):
                starts[ch.chapter_number] = idx
                cursor = idx + 1
                break

    ordered = sorted(starts.items(), key=lambda kv: kv[1])
    ranges: dict[int, tuple[int, int]] = {}
    for pos, (num, start) in enumerate(ordered):
        end = ordered[pos + 1][1] - 1 if pos + 1 < len(ordered) else total - 1
        ranges[num] = (start, end)
    first_chapter_start = ordered[0][1] if ordered else total

    pages: dict[int, PageInfo] = {}
    for idx in range(total):
        page_no = idx + 1
        if idx == 0:
            pages[page_no] = PageInfo(page_no, "cover")
        elif idx < first_chapter_start:
            pages[page_no] = PageInfo(page_no, "toc")
        else:
            pages[page_no] = PageInfo(page_no, "other")

    by_number = {c.chapter_number: c for c in structured.chapters}
    for num, (start, end) in ranges.items():
        chapter = by_number[num]
        keys = []
        for i, b in enumerate(chapter.blocks):
            k = block_key(b)
            min_len = 4 if b.block_type in ("h1", "h2", "h3", "h4") else 10
            keys.append((i, k if len(k) >= min_len else ""))
        ptr = 0  # blocks appear in reading order, so matching is sequential (avoids repeated-phrase false hits)
        for idx in range(start, end + 1):
            text = texts[idx]
            if idx == start:
                section = "separator"
            elif "learning objectives" in text and "upon completion of this chapter" in text:
                section = "objectives"
            elif "chapter summary" in text:
                section = "summary"
            elif "check your progress" in text or "review questions" in text:
                section = "questions"
            else:
                section = "content"
            hits = [i for i, k in keys[ptr:] if k and k in text]
            if hits and section in ("content", "objectives"):
                ptr = max(hits[0] + 1, ptr)
                # advance only through a contiguous run so one stray match cannot skip the chapter
                run_end = hits[0]
                for h in hits[1:]:
                    if h - run_end <= 12:
                        run_end = h
                    else:
                        break
                hits = [h for h in hits if h <= run_end]
                ptr = run_end + 1
            pages[idx + 1] = PageInfo(idx + 1, "chapter", num, section, hits)

    return PageMap(total_pages=total, pages=pages)
