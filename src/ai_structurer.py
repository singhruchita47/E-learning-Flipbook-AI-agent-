"""AI semantic structuring & pedagogical enrichment module.

Uses Google Gemini (google-genai) with Pydantic Structured Outputs (response_schema)
to process extracted manuscripts chapter-by-chapter, classify every block accurately,
assign consistent hierarchical numbering, preserve verbatim educational text, and
ensure pedagogical completeness (Learning Objectives, Summary, Review Questions & MCQs).
Includes a deterministic rule-based offline structurer for environments without an API key.
"""

from __future__ import annotations

import os
import re
import time
from typing import Literal, Optional

from dotenv import load_dotenv
from pydantic import BaseModel, Field

from src.config import apply_casing, strip_leading_numbering
from src.extractor import ChapterRawChunk, RawBlock, RawDocument

load_dotenv()

BlockKind = Literal[
    "chapter_start",
    "h1",
    "h2",
    "h3",
    "h4",
    "body",
    "bullet_list",
    "numbered_list",
    "table",
    "image",
    "callout",  # Studio: infographic / key-points box (added by Copilot or Quick-Edit)
]


class MissingApiKeyError(RuntimeError):
    """Raised when Gemini AI mode is requested without a valid GEMINI_API_KEY."""


class MCQItem(BaseModel):
    """Single multiple-choice question with four options and answer key."""

    question: str
    options: list[str] = Field(default_factory=list)
    answer: str


class ContentBlock(BaseModel):
    """Normalized, classified block ready for deterministic Word rendering."""

    block_type: BlockKind
    text: str = ""
    numbering: Optional[str] = None
    image_path: Optional[str] = None
    image_width_px: Optional[int] = None
    image_height_px: Optional[int] = None
    is_low_res: bool = False
    is_placeholder_diagram: bool = False
    caption: Optional[str] = None
    table_data: Optional[list[list[str]]] = None
    # --- Studio additions (all optional; old *_structured.json files still load) ---
    title: Optional[str] = None                 # callout box title
    items: list[str] = Field(default_factory=list)   # callout steps / key points
    callout_style: Optional[str] = None         # "infographic" | "keypoints"
    text_color: Optional[str] = None            # 6-digit hex override for heading/body text


class StructuredChapter(BaseModel):
    """Complete formatted representation of a single chapter."""

    chapter_number: int
    chapter_title: str
    learning_objectives: list[str] = Field(default_factory=list)
    objectives_generated_by_ai: bool = False
    blocks: list[ContentBlock] = Field(default_factory=list)
    summary_paragraphs: list[str] = Field(default_factory=list)
    summary_generated_by_ai: bool = False
    review_questions: list[str] = Field(default_factory=list)
    mcqs: list[MCQItem] = Field(default_factory=list)
    questions_generated_by_ai: bool = False
    completion_banner: str = ""


class StructuredDocument(BaseModel):
    """Top-level structured flip-book representation."""

    subject_title: str
    source_filename: str
    cover_image_path: Optional[str] = None
    chapters: list[StructuredChapter] = Field(default_factory=list)
    used_ai: bool = True
    model_name: str = ""
    # --- Studio additions ---
    cover_style: str = "classic"                # "classic" | "premium" | "modern"
    theme_primary: Optional[str] = None         # hex, None -> AISECT Classic
    theme_secondary: Optional[str] = None


# ---------------------------------------------------------------------------
# Gemini Structured Output Schema (Index-Referenced for Verbatim Safety)
# ---------------------------------------------------------------------------
class _AIBlockClassification(BaseModel):
    source_block_id: int
    role: Literal[
        "h1",
        "h2",
        "h3",
        "h4",
        "body",
        "bullet_list",
        "numbered_list",
        "table",
        "image",
        "learning_objectives",
        "summary",
        "review_questions",
        "mcqs",
        "skip",
    ]
    cleaned_text: Optional[str] = Field(
        default=None,
        description=(
            "For headings, fix typos/spacing ONLY (omit leading numbers since numbering_hint carries it, "
            "or keep clean title). For body/list, set null unless fixing broken line wraps/OCR artifacts "
            "while preserving 100% of factual educational content verbatim."
        ),
    )
    caption: Optional[str] = Field(
        default=None,
        description="Descriptive caption text (without 'Figure X.Y:' prefix) for images or tables.",
    )
    is_placeholder_diagram: bool = Field(
        default=False,
        description="True only if image is a broken/placeholder graphic.",
    )


class _AIChapterPlan(BaseModel):
    chapter_title: str
    classifications: list[_AIBlockClassification]
    learning_objectives: list[str] = Field(
        description="4-5 crisp bulleted learning objectives (extracted verbatim if present, else generated)."
    )
    objectives_generated_by_ai: bool = False
    summary_paragraphs: list[str] = Field(
        description="1-3 concise chapter summary paragraphs (extracted verbatim if present, else generated)."
    )
    summary_generated_by_ai: bool = False
    review_questions: list[str] = Field(
        description="5 review questions (extracted if present, else generated from chapter content)."
    )
    mcqs: list[MCQItem] = Field(
        description="5 MCQs each with 4 options (a..d) and answer (extracted if present, else generated)."
    )
    questions_generated_by_ai: bool = False


_SYSTEM_PROMPT = """You are a Senior Educational Content Structurer for AISECT Learn Flip-Books.
You receive one chapter's raw extracted blocks (with source_block_id, type, formatting hints, and text).

STRICT RULES:
1. NEVER delete, summarize, shorten, or alter the factual meaning of the author's body text.
   - For 'body', 'bullet_list', and 'numbered_list' blocks, keep 'cleaned_text' null (preferred so exact verbatim source text is used) OR only fix obvious broken line wraps / OCR typos while preserving every sentence verbatim.
2. Classify each source_block_id into ONE role:
   - 'h1': Major section headings (1.1 level, e.g. "1.1 Introduction", "1.2 Historical development", "3. Treaties for IPR protection").
   - 'h2': Sub-headings (1.1.1 level, e.g. "The early stage...", "1. The Copyrights Act, 1957", "GATT", "WTO", "Patents", "Copyright").
   - 'h3': Sub-sub-headings (1.1.1.1 level, e.g. "Key Objectives and Principles", "Purpose and Importance").
   - 'h4': Sub-sub-sub-headings (1.1.1.1.1 level, minor bold/italic inline sub-topics).
   - 'body': Standard narrative paragraphs.
   - 'bullet_list': Bulleted items.
   - 'numbered_list': Numbered items inside content (not headings!).
   - 'table': Raw table blocks (provide a descriptive 'caption' without 'Table X.Y:').
   - 'image': Raw image blocks (provide a concise, accurate 'caption' without 'Figure X.Y:' based on surrounding text; set is_placeholder_diagram=true ONLY if clearly a placeholder).
   - 'learning_objectives': Blocks belonging to the chapter's Learning Objectives section (header + items).
   - 'summary': Blocks belonging to the chapter's Summary section (header + paragraphs).
   - 'review_questions': Blocks belonging to Review Questions / Descriptive Questions.
   - 'mcqs': Blocks belonging to Multiple-Choice Questions & answers.
   - 'skip': Stray empty/duplicate noise blocks only.
3. Pedagogical Completeness Check:
   - Always populate 'learning_objectives' (4-5 crisp objectives). Extract them if already in the chapter (objectives_generated_by_ai=false), otherwise generate them (objectives_generated_by_ai=true).
   - Always populate 'summary_paragraphs'. Extract verbatim if present (summary_generated_by_ai=false), otherwise synthesize from chapter text (summary_generated_by_ai=true).
   - Always populate 'review_questions' (at least 5) and 'mcqs' (5 MCQs with 4 options and answer key). Extract if present (questions_generated_by_ai=false), otherwise generate from chapter text (questions_generated_by_ai=true).
4. Return classifications covering EVERY source_block_id provided.
"""


def _get_api_key() -> Optional[str]:
    """Read GEMINI_API_KEY from environment/.env if configured."""
    load_dotenv(override=False)
    key = (os.getenv("GEMINI_API_KEY") or os.getenv("GOOGLE_API_KEY") or "").strip()
    if not key or key.startswith("your_") or "placeholder" in key.lower():
        return None
    return key


def _clean_ocr_text(text: str) -> str:
    """Fix minor whitespace, bullet prefixes, and obvious run-together artifacts without altering meaning."""
    cleaned = text.replace("\xa0", " ").replace("\u200b", "")
    cleaned = re.sub(r"[ \t]+", " ", cleaned).strip()
    return cleaned


def _strip_list_prefix(text: str) -> str:
    """Remove leading bullet symbols or numeric list markers so Word formatting is uniform."""
    text = re.sub(r"^\s*[•●▪◦\-–*]+\s*", "", text)
    text = re.sub(r"^\s*(?:\d+[.)]|[a-zA-Z]\))\s+", "", text)
    return text.strip()


# ---------------------------------------------------------------------------
# Deterministic Numbering & Pedagogical Post-Processor
# ---------------------------------------------------------------------------
def _apply_hierarchical_numbering(
    chapter_number: int,
    blocks: list[ContentBlock],
) -> list[ContentBlock]:
    """Ensure sequential 1.1 / 1.1.1 / 1.1.1.1 / 1.1.1.1.1 numbering on headings and Figure/Table captions."""
    c1 = 0
    c2 = 0
    c3 = 0
    c4 = 0
    fig_idx = 0
    tbl_idx = 0

    normalized: list[ContentBlock] = []
    for blk in blocks:
        if blk.block_type == "h1":
            c1 += 1
            c2 = c3 = c4 = 0
            _, title_core = strip_leading_numbering(blk.text)
            title_core = title_core.rstrip(":").strip() or blk.text
            num = f"{chapter_number}.{c1}"
            blk.numbering = num
            blk.text = f"{num} {apply_casing(title_core, 'title')}"
        elif blk.block_type == "h2":
            if c1 == 0:
                c1 = 1
            c2 += 1
            c3 = c4 = 0
            _, title_core = strip_leading_numbering(blk.text)
            title_core = title_core.rstrip(":").strip() or blk.text
            num = f"{chapter_number}.{c1}.{c2}"
            blk.numbering = num
            blk.text = f"{num} {apply_casing(title_core, 'sentence')}"
        elif blk.block_type == "h3":
            if c1 == 0:
                c1 = 1
            if c2 == 0:
                c2 = 1
            c3 += 1
            c4 = 0
            _, title_core = strip_leading_numbering(blk.text)
            title_core = title_core.rstrip(":").strip() or blk.text
            num = f"{chapter_number}.{c1}.{c2}.{c3}"
            blk.numbering = num
            blk.text = f"{num} {apply_casing(title_core, 'sentence')}"
        elif blk.block_type == "h4":
            if c1 == 0:
                c1 = 1
            if c2 == 0:
                c2 = 1
            if c3 == 0:
                c3 = 1
            c4 += 1
            _, title_core = strip_leading_numbering(blk.text)
            title_core = title_core.rstrip(":").strip() or blk.text
            num = f"{chapter_number}.{c1}.{c2}.{c3}.{c4}"
            blk.numbering = num
            blk.text = f"{num} {apply_casing(title_core, 'sentence')}"
        elif blk.block_type == "image":
            fig_idx += 1
            raw_cap = (blk.caption or "Conceptual illustration").strip()
            raw_cap = re.sub(r"^Figure\s+\d+(?:\.\d+)?\s*[:\-–]\s*", "", raw_cap, flags=re.IGNORECASE)
            blk.caption = f"Figure {chapter_number}.{fig_idx}: {raw_cap}"
        elif blk.block_type == "table":
            tbl_idx += 1
            raw_cap = (blk.caption or "Summary table").strip()
            raw_cap = re.sub(
                r"^Table\s+(?:\d+(?:\.\d+)?\s*[:\-–]\s*|of\s+)",
                "",
                raw_cap,
                flags=re.IGNORECASE,
            )
            blk.caption = f"Table {chapter_number}.{tbl_idx}: {raw_cap}"

        normalized.append(blk)
    return normalized


# ---------------------------------------------------------------------------
# Heuristic / Offline Pedagogical & Structural Parser
# ---------------------------------------------------------------------------
_H1_NUM_RE = re.compile(r"^\s*\d+\.\d+\.?\s+\S")
_H1_SINGLE_NUM_RE = re.compile(r"^\s*\d+\.\s+[A-Z]")
_H2_NUM_RE = re.compile(r"^\s*\d+\.\d+\.\d+\.?\s+\S")
_H3_NUM_RE = re.compile(r"^\s*\d+\.\d+\.\d+\.\d+\.?\s+\S")
_INLINE_MCQ_RE = re.compile(
    r"^(.*?[?:])\s*a[.)]\s*(.+?)\s*b[.)]\s*(.+?)\s*c[.)]\s*(.+?)\s*d[.)]\s*(.+?)\s*(?:Ans(?:wer)?\s*[:.]\s*(.+))?$",
    re.IGNORECASE,
)


def _parse_mcqs_from_blocks(raw_texts: list[str]) -> list[MCQItem]:
    """Parse both multi-line and single-line MCQs with options and answer keys."""
    mcqs: list[MCQItem] = []
    i = 0
    while i < len(raw_texts):
        line = raw_texts[i].strip()
        if not line:
            i += 1
            continue

        # Check single-line packed MCQ format (e.g. "What is ...?a) ...b) ...c) ...d) ...Answer: b) ...")
        m = _INLINE_MCQ_RE.match(line)
        if m:
            q_txt = _strip_list_prefix(m.group(1).strip())
            opts = [
                f"a) {m.group(2).strip()}",
                f"b) {m.group(3).strip()}",
                f"c) {m.group(4).strip()}",
                f"d) {m.group(5).strip()}",
            ]
            ans = (m.group(6) or "See answer key").strip()
            mcqs.append(MCQItem(question=q_txt, options=opts, answer=ans))
            i += 1
            continue

        # Multi-line MCQ: question followed by a./b./c./d. and Ans:
        q_txt = _strip_list_prefix(line)
        opts: list[str] = []
        ans = ""
        j = i + 1
        while j < len(raw_texts):
            nxt = raw_texts[j].strip()
            if re.match(r"^[a-d][.)]\s+", nxt, re.IGNORECASE):
                opts.append(nxt)
                j += 1
            elif re.match(r"^Ans(?:wer)?\s*[:.]\s*", nxt, re.IGNORECASE):
                ans = re.sub(r"^Ans(?:wer)?\s*[:.]\s*", "", nxt, flags=re.IGNORECASE).strip()
                j += 1
                break
            else:
                break

        if opts:
            mcqs.append(MCQItem(question=q_txt, options=opts, answer=ans or "N/A"))
            i = j
        else:
            i += 1
    return mcqs


def _fallback_pedagogical_content(
    chapter_num: int,
    chapter_title: str,
    body_texts: list[str],
    h1_titles: list[str],
) -> tuple[list[str], list[str], list[str], list[MCQItem]]:
    """Generate clean fallback objectives, summary, review questions, and MCQs if missing."""
    topic_list = h1_titles[:4] if h1_titles else [chapter_title]
    objectives = [
        f"Explain the core principles and scope of {chapter_title}.",
        *(f"Analyze key concepts covered under {strip_leading_numbering(t)[1] or t}." for t in topic_list[:3]),
        f"Apply regulatory and practical insights from Chapter {chapter_num} to real-world scenarios.",
    ][:5]

    excerpt = " ".join(body_texts[:3])
    sentences = [s.strip() for s in re.split(r"(?<=[.!?])\s+", excerpt) if len(s.strip()) > 30]
    summary = (
        [" ".join(sentences[:4])]
        if sentences
        else [f"This chapter explored the core concepts, legal principles, and practical applications of {chapter_title}."]
    )

    review_qs = [
        f"Define the key scope and objectives of {chapter_title}.",
        *(f"Discuss the main provisions and significance of {strip_leading_numbering(t)[1] or t}." for t in topic_list[:4]),
    ]
    while len(review_qs) < 5:
        review_qs.append(f"Explain a practical challenge or case example related to {chapter_title}.")

    mcqs = [
        MCQItem(
            question=f"Which of the following best describes the primary focus of {chapter_title}?",
            options=[
                f"a) Core frameworks and principles of {chapter_title}",
                "b) Unrelated administrative procedures",
                "c) Purely historical anecdotes without legal impact",
                "d) None of the above",
            ],
            answer=f"a) Core frameworks and principles of {chapter_title}",
        )
    ]
    for idx, t in enumerate(topic_list[:4], start=2):
        clean_t = strip_leading_numbering(t)[1] or t
        mcqs.append(
            MCQItem(
                question=f"Which topic is directly addressed in Section {chapter_num}.{idx - 1} of this chapter?",
                options=[
                    f"a) {clean_t}",
                    "b) Unclassified external statutes",
                    "c) Macroeconomic taxation policy",
                    "d) None of the above",
                ],
                answer=f"a) {clean_t}",
            )
        )
    return objectives, summary, review_qs[:5], mcqs[:5]


def heuristic_structure_chapter(chunk: ChapterRawChunk) -> StructuredChapter:
    """Deterministically structure and enrich one chapter without calling an external LLM."""
    learning_objectives: list[str] = []
    summary_paragraphs: list[str] = []
    review_questions: list[str] = []
    mcq_raw_lines: list[str] = []
    content_blocks: list[ContentBlock] = []

    section_mode: Literal["body", "objectives", "summary", "review", "mcq"] = "body"
    last_heading_context = chunk.chapter_title
    pending_table_caption: Optional[str] = None

    for idx, raw in enumerate(chunk.blocks):
        if raw.type == "paragraph":
            txt = _clean_ocr_text(raw.text)
            if not txt:
                continue
            low = txt.lower().rstrip(":")

            # Detect pedagogical section boundaries
            if low in ("learning objectives", "objectives"):
                section_mode = "objectives"
                continue
            if low in ("summary", "chapter summary"):
                section_mode = "summary"
                continue
            if low in ("review questions", "descriptive questions", "exercise", "exercises", "check your progress"):
                section_mode = "review"
                continue
            if "multiple-choice questions" in low or "multiple choice questions" in low or low == "mcqs":
                section_mode = "mcq"
                continue

            # Inside pedagogical sections
            if section_mode == "objectives":
                if _H1_NUM_RE.match(txt) or (raw.style_hint.is_bold and len(txt) < 80 and txt[0].isdigit()):
                    section_mode = "body"
                else:
                    learning_objectives.append(_strip_list_prefix(txt))
                    continue
            elif section_mode == "summary":
                if low.startswith("review question") or low.startswith("multiple"):
                    section_mode = "review" if "review" in low else "mcq"
                    continue
                summary_paragraphs.append(txt)
                continue
            elif section_mode == "review":
                if "multiple" in low and "choice" in low:
                    section_mode = "mcq"
                    continue
                review_questions.append(_strip_list_prefix(txt))
                continue
            elif section_mode == "mcq":
                mcq_raw_lines.append(txt)
                continue

            # Check if paragraph is a table caption right before a table block
            next_is_table = (
                idx + 1 < len(chunk.blocks) and chunk.blocks[idx + 1].type == "table"
            )
            if next_is_table and (low.startswith("table ") or "table of " in low) and len(txt) < 120:
                pending_table_caption = txt
                continue

            # Classify content headings vs lists vs body
            hint = raw.style_hint
            if _H3_NUM_RE.match(txt) and len(txt) < 140:
                last_heading_context = strip_leading_numbering(txt)[1] or txt
                content_blocks.append(ContentBlock(block_type="h3", text=txt))
            elif _H2_NUM_RE.match(txt) and len(txt) < 140:
                last_heading_context = strip_leading_numbering(txt)[1] or txt
                content_blocks.append(ContentBlock(block_type="h2", text=txt))
            elif _H1_NUM_RE.match(txt) and len(txt) < 140:
                last_heading_context = strip_leading_numbering(txt)[1] or txt
                content_blocks.append(ContentBlock(block_type="h1", text=txt))
            elif (
                _H1_SINGLE_NUM_RE.match(txt)
                and hint.is_bold
                and len(txt) < 130
                and not hint.is_list_item
                and not re.match(r"^\d+\)\s", txt)
            ):
                # e.g. "3. Treaties for IPR protection:" or "1. The Copyrights Act, 1957"
                b_type: Literal["h1", "h2"] = "h1" if "treaties" in low else "h2"
                last_heading_context = strip_leading_numbering(txt)[1] or txt
                content_blocks.append(ContentBlock(block_type=b_type, text=txt))
            elif (
                hint.is_bold
                and not hint.is_list_item
                and len(txt) < 110
                and not txt.endswith(".")
                and not re.match(r"^(?:\d+[.)]|Ans[:.]|[a-d][.)])", txt, re.IGNORECASE)
            ):
                # Unnumbered bold subheading -> h2 (or h3 if short colon label)
                last_heading_context = txt.rstrip(":")
                b_type_sub: Literal["h2", "h3"] = "h3" if txt.endswith(":") else "h2"
                content_blocks.append(ContentBlock(block_type=b_type_sub, text=txt))
            elif hint.is_list_item or re.match(r"^\s*(?:•|\d+\)|[a-z]\))\s+", txt):
                ltype: Literal["bullet_list", "numbered_list"] = (
                    "numbered_list"
                    if (hint.list_type == "numbered" or re.match(r"^\s*(?:\d+[.)]|\([a-z]\)|[a-z]\))\s+", txt))
                    else "bullet_list"
                )
                content_blocks.append(
                    ContentBlock(block_type=ltype, text=_strip_list_prefix(txt))
                )
            else:
                content_blocks.append(ContentBlock(block_type="body", text=txt))

        elif raw.type == "image":
            content_blocks.append(
                ContentBlock(
                    block_type="image",
                    image_path=raw.image_path,
                    image_width_px=raw.image_width_px,
                    image_height_px=raw.image_height_px,
                    is_low_res=raw.is_low_res,
                    is_placeholder_diagram=raw.is_low_res,
                    caption=f"Illustration of {last_heading_context}",
                )
            )

        elif raw.type == "table" and raw.table_data:
            tbl_cap = pending_table_caption or f"Summary of {last_heading_context}"
            pending_table_caption = None
            content_blocks.append(
                ContentBlock(
                    block_type="table",
                    caption=tbl_cap,
                    table_data=raw.table_data,
                )
            )

    mcqs = _parse_mcqs_from_blocks(mcq_raw_lines)
    h1_titles = [b.text for b in content_blocks if b.block_type == "h1"]
    body_texts = [b.text for b in content_blocks if b.block_type == "body"]
    fb_obj, fb_sum, fb_rev, fb_mcq = _fallback_pedagogical_content(
        chunk.chapter_number, chunk.chapter_title, body_texts, h1_titles
    )

    obj_ai = False
    if not learning_objectives:
        learning_objectives = fb_obj
        obj_ai = True

    sum_ai = False
    if not summary_paragraphs:
        summary_paragraphs = fb_sum
        sum_ai = True

    q_ai = False
    if not review_questions:
        review_questions = fb_rev
        q_ai = True
    if not mcqs:
        mcqs = fb_mcq
        q_ai = True

    normalized_blocks = _apply_hierarchical_numbering(chunk.chapter_number, content_blocks)

    return StructuredChapter(
        chapter_number=chunk.chapter_number,
        chapter_title=chunk.chapter_title,
        learning_objectives=learning_objectives,
        objectives_generated_by_ai=obj_ai,
        blocks=normalized_blocks,
        summary_paragraphs=summary_paragraphs,
        summary_generated_by_ai=sum_ai,
        review_questions=review_questions,
        mcqs=mcqs,
        questions_generated_by_ai=q_ai,
        completion_banner=f"Hurray! You Have Finished Chapter {chunk.chapter_number}: {chunk.chapter_title}",
    )


# ---------------------------------------------------------------------------
# Gemini AI Chapter Structurer
# ---------------------------------------------------------------------------
def _format_chunk_for_prompt(chunk: ChapterRawChunk) -> str:
    """Render raw chapter blocks into compact annotated lines for Gemini classification."""
    lines = [
        f"CHAPTER {chunk.chapter_number}: {chunk.chapter_title}",
        "BLOCKS:",
    ]
    for blk in chunk.blocks:
        if blk.type == "paragraph":
            h = blk.style_hint
            flags = []
            if h.is_bold:
                flags.append("bold")
            if h.is_italic:
                flags.append("italic")
            if h.font_size_pt:
                flags.append(f"sz={h.font_size_pt:.0f}pt")
            if h.is_list_item:
                flags.append(f"list={h.list_type}")
            flag_str = f"[{', '.join(flags)}]" if flags else "[normal]"
            lines.append(f"- source_block_id={blk.block_id} type=paragraph {flag_str}: {blk.text}")
        elif blk.type == "image":
            lines.append(
                f"- source_block_id={blk.block_id} type=image "
                f"[width={blk.image_width_px}px height={blk.image_height_px}px low_res={blk.is_low_res}]"
            )
        elif blk.type == "table":
            preview = blk.table_data[:2] if blk.table_data else []
            lines.append(
                f"- source_block_id={blk.block_id} type=table "
                f"[rows={len(blk.table_data or [])} preview={preview}]"
            )
    return "\n".join(lines)


def _call_gemini_for_chapter(
    chunk: ChapterRawChunk,
    api_key: str,
    model_name: str,
    max_retries: int = 3,
) -> _AIChapterPlan:
    """Invoke google-genai with Pydantic response_schema for a single chapter."""
    from google import genai
    from google.genai import types

    client = genai.Client(api_key=api_key)
    prompt = _format_chunk_for_prompt(chunk)

    last_err: Optional[Exception] = None
    for attempt in range(1, max_retries + 1):
        try:
            response = client.models.generate_content(
                model=model_name,
                contents=prompt,
                config=types.GenerateContentConfig(
                    system_instruction=_SYSTEM_PROMPT,
                    response_mime_type="application/json",
                    response_schema=_AIChapterPlan,
                    temperature=0.1,
                ),
            )
            if response.parsed is not None and isinstance(response.parsed, _AIChapterPlan):
                return response.parsed
            if response.text:
                return _AIChapterPlan.model_validate_json(response.text)
            raise ValueError("Empty response from Gemini API.")
        except Exception as exc:
            last_err = exc
            if attempt < max_retries:
                time.sleep(1.5 * attempt)

    raise RuntimeError(
        f"Gemini structuring failed for Chapter {chunk.chapter_number} after {max_retries} attempts: {last_err}"
    )


def _merge_ai_plan_with_raw(
    chunk: ChapterRawChunk,
    plan: _AIChapterPlan,
) -> StructuredChapter:
    """Reconcile Gemini classifications with original raw blocks for 100% verbatim safety."""
    raw_by_id: dict[int, RawBlock] = {b.block_id: b for b in chunk.blocks}
    class_by_id: dict[int, _AIBlockClassification] = {
        c.source_block_id: c for c in plan.classifications
    }

    content_blocks: list[ContentBlock] = []
    last_heading = plan.chapter_title or chunk.chapter_title

    for raw in chunk.blocks:
        cls = class_by_id.get(raw.block_id)
        if cls is None:
            # Never drop any block omitted by LLM
            if raw.type == "image":
                content_blocks.append(
                    ContentBlock(
                        block_type="image",
                        image_path=raw.image_path,
                        image_width_px=raw.image_width_px,
                        image_height_px=raw.image_height_px,
                        is_low_res=raw.is_low_res,
                        is_placeholder_diagram=raw.is_low_res,
                        caption=f"Illustration of {last_heading}",
                    )
                )
            elif raw.type == "table" and raw.table_data:
                content_blocks.append(
                    ContentBlock(
                        block_type="table",
                        caption=f"Summary of {last_heading}",
                        table_data=raw.table_data,
                    )
                )
            elif raw.type == "paragraph" and raw.text.strip():
                content_blocks.append(
                    ContentBlock(block_type="body", text=_clean_ocr_text(raw.text))
                )
            continue

        role = cls.role
        if role in ("skip", "learning_objectives", "summary", "review_questions", "mcqs"):
            continue

        if raw.type == "image" or role == "image":
            content_blocks.append(
                ContentBlock(
                    block_type="image",
                    image_path=raw.image_path,
                    image_width_px=raw.image_width_px,
                    image_height_px=raw.image_height_px,
                    is_low_res=raw.is_low_res,
                    is_placeholder_diagram=raw.is_low_res or cls.is_placeholder_diagram,
                    caption=cls.caption or f"Illustration of {last_heading}",
                )
            )
            continue

        if raw.type == "table" or role == "table":
            if raw.table_data:
                content_blocks.append(
                    ContentBlock(
                        block_type="table",
                        caption=cls.caption or f"Summary of {last_heading}",
                        table_data=raw.table_data,
                    )
                )
            continue

        # Paragraph / heading / list verbatim guard
        orig_clean = _clean_ocr_text(raw.text)
        ai_txt = _clean_ocr_text(cls.cleaned_text or "")
        if role in ("h1", "h2", "h3", "h4"):
            text_val = ai_txt or orig_clean
            last_heading = strip_leading_numbering(text_val)[1] or text_val
            content_blocks.append(ContentBlock(block_type=role, text=text_val))
        elif role in ("bullet_list", "numbered_list"):
            chosen = ai_txt if (ai_txt and len(ai_txt) >= 0.75 * len(orig_clean)) else orig_clean
            content_blocks.append(ContentBlock(block_type=role, text=_strip_list_prefix(chosen)))
        else:
            # Strict verbatim preservation guard: reject over-shortened body text
            if ai_txt and len(ai_txt) >= 0.80 * len(orig_clean):
                text_val = ai_txt
            else:
                text_val = orig_clean
            content_blocks.append(ContentBlock(block_type="body", text=text_val))

    normalized_blocks = _apply_hierarchical_numbering(chunk.chapter_number, content_blocks)
    chap_title = (plan.chapter_title or chunk.chapter_title).strip()

    # Ensure pedagogical sections are populated even if LLM returned empty lists
    h1_titles = [b.text for b in normalized_blocks if b.block_type == "h1"]
    body_texts = [b.text for b in normalized_blocks if b.block_type == "body"]
    fb_obj, fb_sum, fb_rev, fb_mcq = _fallback_pedagogical_content(
        chunk.chapter_number, chap_title, body_texts, h1_titles
    )

    return StructuredChapter(
        chapter_number=chunk.chapter_number,
        chapter_title=chap_title,
        learning_objectives=plan.learning_objectives or fb_obj,
        objectives_generated_by_ai=plan.objectives_generated_by_ai or not bool(plan.learning_objectives),
        blocks=normalized_blocks,
        summary_paragraphs=plan.summary_paragraphs or fb_sum,
        summary_generated_by_ai=plan.summary_generated_by_ai or not bool(plan.summary_paragraphs),
        review_questions=plan.review_questions or fb_rev,
        mcqs=plan.mcqs or fb_mcq,
        questions_generated_by_ai=plan.questions_generated_by_ai or not (plan.review_questions and plan.mcqs),
        completion_banner=f"Hurray! You Have Finished Chapter {chunk.chapter_number}: {chap_title}",
    )


def structure_document(
    raw_doc: RawDocument,
    subject_title_override: Optional[str] = None,
    cover_image_override: Optional[str] = None,
    model_name: Optional[str] = None,
    use_ai: bool = True,
    progress_callback=None,
) -> StructuredDocument:
    """Structure and enrich an extracted RawDocument chapter-by-chapter."""
    selected_model = model_name or os.getenv("GEMINI_MODEL", "gemini-2.5-flash")
    api_key = _get_api_key()

    if use_ai and not api_key:
        raise MissingApiKeyError(
            "GEMINI_API_KEY is not configured in .env or environment variables. "
            "Set GEMINI_API_KEY in .env or run with offline/heuristic mode (--offline)."
        )

    chapters_out: list[StructuredChapter] = []
    total_chapters = len(raw_doc.chapters)
    for idx, chunk in enumerate(raw_doc.chapters, start=1):
        if progress_callback:
            progress_callback(idx, total_chapters, chunk.chapter_title)
        if use_ai and api_key:
            plan = _call_gemini_for_chapter(chunk, api_key=api_key, model_name=selected_model)
            chapters_out.append(_merge_ai_plan_with_raw(chunk, plan))
        else:
            chapters_out.append(heuristic_structure_chapter(chunk))

    subject_title = (subject_title_override or "").strip() or raw_doc.inferred_subject_title
    cover_img = cover_image_override or raw_doc.cover_image_path

    return StructuredDocument(
        subject_title=subject_title,
        source_filename=raw_doc.source_filename,
        cover_image_path=cover_img,
        chapters=chapters_out,
        used_ai=bool(use_ai and api_key),
        model_name=selected_model if (use_ai and api_key) else "heuristic-offline",
    )
