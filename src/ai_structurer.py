"""100% Offline Hybrid Structuring & Pedagogical Enrichment Engine for AISECT Learn.

STRICTLY OFFLINE — ZERO paid cloud LLM APIs, ZERO API keys, ZERO external HTTP calls.
Combines:
  * High-precision deterministic structural anchors (`chapter_title`, `learning_objectives`,
    `summary`, `review_questions`, `mcqs`, `answer_key`, numbered headings, tables, figures).
  * Local `scikit-learn` TF-IDF + layout classifier (`src/offline_classifier.py`,
    saved at `models/aisect_tagger.joblib`) to classify body / headings / lists on unseen files.
  * Dynamic font-size profiling relative to each document's median body font size.
  * Multi-chapter & end-of-book Answer Key parsing (never mislabeled as random `Table 1.1`).
  * ZERO dummy/placeholder MCQs — only genuine MCQs extracted from the manuscript.
"""

from __future__ import annotations

import logging
import re
import statistics
from typing import Literal, Optional

from pydantic import BaseModel, Field

from src.config import apply_casing, strip_leading_numbering
from src.extractor import (
    _CODE_ARTIFACT_RE,
    _DOTTED_NOTES_LINE_RE,
    _PARTICIPANT_FOR_PREFIX_RE,
    ChapterRawChunk,
    RawDocument,
    StyleHint,
    _repair_shifted_text,
    _text_looks_garbled_for_shift,
    collapse_repeated_text,
    is_boilerplate_or_toc_noise,
    is_generic_label,
    is_junk_line,
)
from src.offline_classifier import OfflineBlockClassifier, get_offline_classifier

logger = logging.getLogger(__name__)

# Retained for backward compatibility with Studio UI imports; always runs 100% offline.
SUPPORTED_AI_MODELS = [
    "aisect-offline-hybrid",
]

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
    "callout",
]


class MissingApiKeyError(RuntimeError):
    """Retained for import compatibility; never raised in 100% offline mode."""


def load_dotenv(*_args, **_kwargs) -> bool:
    """No-op stub retained for test/UI import compatibility (100% offline, no cloud keys read)."""
    return False


def _get_api_key(model_name: Optional[str] = None) -> Optional[str]:
    """Always returns None — all cloud LLM APIs are completely disabled (100% offline)."""
    del model_name
    return None


class MCQItem(BaseModel):
    """Single multiple-choice question with options and answer key."""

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
    title: Optional[str] = None
    items: list[str] = Field(default_factory=list)
    callout_style: Optional[str] = None
    text_color: Optional[str] = None
    casing_override: Optional[str] = None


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
    """Top-level structured flip-book representation (with Canonical Book JSON export)."""

    subject_title: str
    subtitle: str = "Self-Learning Course Material | Flip-Book Edition"
    source_filename: str
    cover_image_path: Optional[str] = None
    chapters: list[StructuredChapter] = Field(default_factory=list)
    answer_keys: list[dict] = Field(default_factory=list)
    integrity_report: Optional[dict] = None
    used_ai: bool = False
    model_name: str = "aisect-offline-hybrid"
    cover_style: str = "classic"
    theme_primary: Optional[str] = None
    theme_secondary: Optional[str] = None

    def to_canonical_dict(self) -> dict:
        """Return strict Canonical Book JSON schema:
        {title, subtitle, chapters[{chapter_no, title, learning_objectives, sections, summary, exercises, mcqs}], answer_keys}.
        """
        canon_chapters: list[dict] = []
        canon_keys: list[dict] = list(self.answer_keys)
        seen_ak_chaps = {ak.get("chapter_no") for ak in canon_keys if isinstance(ak, dict)}

        for ch in self.chapters:
            sections: list[dict] = []
            current_sec: Optional[dict] = None
            for blk in ch.blocks:
                if blk.block_type in ("h1", "h2", "h3", "h4"):
                    current_sec = {
                        "level": blk.block_type,
                        "numbering": blk.numbering or "",
                        "heading": blk.text,
                        "blocks": [],
                    }
                    sections.append(current_sec)
                else:
                    if current_sec is None:
                        current_sec = {
                            "level": "h1",
                            "numbering": f"{ch.chapter_number}.1",
                            "heading": ch.chapter_title,
                            "blocks": [],
                        }
                        sections.append(current_sec)
                    current_sec["blocks"].append(blk.model_dump(exclude_none=True))

            canon_chapters.append(
                {
                    "chapter_no": ch.chapter_number,
                    "title": ch.chapter_title,
                    "learning_objectives": list(ch.learning_objectives),
                    "sections": sections,
                    "summary": list(ch.summary_paragraphs),
                    "exercises": list(ch.review_questions),
                    "mcqs": [m.model_dump() for m in ch.mcqs],
                }
            )
            if ch.mcqs and ch.chapter_number not in seen_ak_chaps:
                extracted_ans = {f"Q{i}": m.answer for i, m in enumerate(ch.mcqs, start=1) if (m.answer or "").strip()}
                if extracted_ans:
                    canon_keys.append(
                        {
                            "chapter_no": ch.chapter_number,
                            "answers": extracted_ans,
                        }
                    )

        return {
            "title": self.subject_title,
            "subtitle": self.subtitle,
            "chapters": canon_chapters,
            "answer_keys": canon_keys,
        }


_WORD_RE = re.compile(r"\b[A-Za-z0-9]+\b")
_STRICT_GIBBERISH_BIGRAMS = (
    "xq", "qz", "qj", "qx", "jq", "jx", "jz", "zx", "zj", "zq", "vj", "vx", "vz",
    "wx", "wq", "wj", "kx", "kz", "fq", "bx", "pz",
    "xwv", "zgh", "ljh", "uvc", "krd",
)
_MID_WORD_SYMBOL_RE = re.compile(r"[A-Za-z][@#$%^*`~\\|<>][A-Za-z]")
_GLUED_PREFIX_SYM_RE = re.compile(r"^[)\]}@#$%^*~`\\|+<=][A-Za-z]{2,}")
_BROKEN_PAREN_WRAP_RE = re.compile(r"^'[A-Za-z]{2,}\($")
_CONSONANT_RUN6_RE = re.compile(r"[bcdfghjklmnpqrstvwxz]{6,}", re.IGNORECASE)
_VALID_LONG_CONSONANT_WORDS = {
    "catchphrase", "watchstrap", "postscript", "breaststroke", "sightscreen",
    "matchstick", "birthplace", "chhattisgarh", "archbishop", "angstrom",
    "angstroms", "knightsbridge", "transgression", "downstretched", "outstretched",
}


def _count_words_text(text: Optional[str]) -> int:
    return len(_WORD_RE.findall(text or ""))


def _is_gibberish_token(tok: str) -> bool:
    """High-precision detector for shifted/garbled tokens (zero false positives on clean prose/code/acronyms)."""
    if not tok or len(tok) < 2:
        return False
    # Control chars, replacement chars, or undecoded CMap ligatures
    if "\ufffd" in tok or "\xbf" in tok or "\xc0" in tok or any(ord(c) < 32 and c not in "\n\r\t" for c in tok):
        return True
    # Protect URLs, emails, paths, and code identifiers
    low_tok = tok.lower()
    if low_tok.startswith(("http://", "https://", "www.")) or ("@" in tok and "." in tok):
        return False
    if "_" in tok or tok.endswith("()"):
        return False
    if _BROKEN_PAREN_WRAP_RE.match(tok) or _GLUED_PREFIX_SYM_RE.match(tok):
        return True
    if _MID_WORD_SYMBOL_RE.search(tok):
        return True

    core = tok.strip(".,;:!?\"'()-[]{}<>/")
    if not core or not core.isalpha():
        return False
    # Skip legitimate uppercase acronyms (e.g., HFSS, FSSAI, ITPGRFA, SICLD, TKDL, PPVFR)
    if core.isupper() and len(core) <= 8:
        # Still flag clearly shifted 5+ uppercase gibberish with impossible bigrams (e.g. 'SRZGHU', 'RUWKHO')
        low = core.lower()
        if len(core) >= 5 and any(bg in low for bg in _STRICT_GIBBERISH_BIGRAMS):
            return True
        return False

    low = core.lower()
    if low in _VALID_LONG_CONSONANT_WORDS:
        return False
    if len(low) >= 4 and any(bg in low for bg in _STRICT_GIBBERISH_BIGRAMS):
        return True
    if len(low) >= 5 and not any(v in low for v in "aeiouy"):
        return True
    if _CONSONANT_RUN6_RE.search(low):
        return True
    return False


def scan_output_gibberish(structured: StructuredDocument) -> tuple[int, list[str]]:
    """Scan all rendered output text for shifted/garbled tokens. Returns (count, unique_samples)."""
    count = 0
    samples: list[str] = []
    seen: set[str] = set()

    def _scan(text: Optional[str]) -> None:
        nonlocal count
        if not text:
            return
        for tok in text.split():
            if _is_gibberish_token(tok):
                count += 1
                if tok not in seen and len(samples) < 10:
                    seen.add(tok)
                    samples.append(tok)

    _scan(structured.subject_title)
    for ch in structured.chapters:
        _scan(ch.chapter_title)
        for obj in ch.learning_objectives:
            _scan(obj)
        for blk in ch.blocks:
            _scan(blk.text)
            _scan(blk.title)
            for it in blk.items:
                _scan(it)
            if blk.table_data:
                for row in blk.table_data:
                    for cell in row:
                        _scan(cell)
        for sp in ch.summary_paragraphs:
            _scan(sp)
        for rq in ch.review_questions:
            _scan(rq)
        for m in ch.mcqs:
            _scan(m.question)
            for opt in m.options:
                _scan(opt)
    return count, samples


_FABRICATED_PHRASES = (
    "[visual diagram placeholder",
    "which topic is examined in section",
    "understand and explain ",
    "explain the core concepts covered in ",
    "conceptual illustration",
    "refer to chapter text",
)


def _norm_for_grounding(text: Optional[str]) -> str:
    """Normalize text for strict source-grounding substring matching (preserves all words, ignores minor punctuation/case)."""
    if not text:
        return ""
    s = collapse_repeated_text(str(text))
    s = re.sub(r"[^a-z0-9]+", " ", s.lower()).strip()
    return s


def _build_chapter_source_corpus(chunk: ChapterRawChunk) -> str:
    """Build normalized raw source text corpus for a single chapter."""
    parts: list[str] = [_norm_for_grounding(chunk.chapter_title)]
    for blk in chunk.blocks:
        if blk.type == "paragraph" and blk.text:
            parts.append(_norm_for_grounding(blk.text))
            if _text_looks_garbled_for_shift(blk.text):
                parts.append(_norm_for_grounding(_repair_shifted_text(blk.text, allow_plus29=True)))
        elif blk.type == "table" and blk.table_data:
            for row in blk.table_data:
                for cell in row:
                    if cell:
                        parts.append(_norm_for_grounding(cell))
    return " ".join(p for p in parts if p)


def _is_grounded_in_corpus(candidate: str, corpus: str) -> bool:
    """True if candidate text exists as a normalized substring (or ordered token sequence) in source corpus."""
    norm = _norm_for_grounding(candidate)
    if not norm:
        return True
    if norm in corpus:
        return True
    # Allow minor punctuation/prefix stripping (e.g., stripped bullet/numbering) by checking content tokens
    tokens = [t for t in norm.split() if len(t) >= 2]
    if not tokens:
        return True
    corpus_words = set(corpus.split())
    matched = sum(1 for t in tokens if t in corpus_words)
    return (matched / len(tokens)) >= 0.92


def verify_source_grounding(raw_doc: RawDocument, structured: StructuredDocument) -> dict:
    """Verify every Chapter Summary sentence and key output block is strictly grounded in the raw source document."""
    chap_corpora: dict[int, str] = {
        ch.chapter_number: _build_chapter_source_corpus(ch)
        for ch in raw_doc.chapters
    }
    full_parts = list(chap_corpora.values())
    for blk in raw_doc.blocks:
        if blk.type == "paragraph" and blk.text:
            full_parts.append(_norm_for_grounding(blk.text))
        elif blk.type == "table" and blk.table_data:
            for row in blk.table_data:
                for cell in row:
                    if cell:
                        full_parts.append(_norm_for_grounding(cell))
    full_corpus = " ".join(p for p in full_parts if p)

    unmatched_count = 0
    unmatched_samples: list[str] = []

    def _flag(label: str, text: str) -> None:
        nonlocal unmatched_count
        unmatched_count += 1
        if len(unmatched_samples) < 8:
            snippet = (text or "").strip().replace("\n", " ")[:90]
            unmatched_samples.append(f"{label}: {snippet}")

    def _has_fabricated_phrase(text: Optional[str]) -> bool:
        low = (text or "").lower()
        return any(ph in low for ph in _FABRICATED_PHRASES)

    for ch in structured.chapters:
        ch_corpus = chap_corpora.get(ch.chapter_number, full_corpus)

        # 1. Strict per-chapter grounding for every Chapter Summary sentence
        for sp in ch.summary_paragraphs:
            if _has_fabricated_phrase(sp):
                _flag(f"Ch{ch.chapter_number} Summary", sp)
                continue
            for sent in re.split(r"(?<=[.!?])\s+", (sp or "").strip()):
                sent_clean = sent.strip()
                if not sent_clean:
                    continue
                if not _is_grounded_in_corpus(sent_clean, ch_corpus):
                    _flag(f"Ch{ch.chapter_number} Summary", sent_clean)

        # 2. Strict per-chapter grounding for Learning Objectives
        for obj in ch.learning_objectives:
            if _has_fabricated_phrase(obj) or not _is_grounded_in_corpus(obj, ch_corpus):
                _flag(f"Ch{ch.chapter_number} Objective", obj)

        # 3. Key content blocks (headings, body, lists, tables, callouts, images)
        for blk in ch.blocks:
            if blk.block_type in ("h1", "h2", "h3", "h4"):
                _, h_core = strip_leading_numbering(blk.text)
                if _has_fabricated_phrase(h_core) or not _is_grounded_in_corpus(h_core or blk.text, ch_corpus):
                    _flag(f"Ch{ch.chapter_number} {blk.block_type}", blk.text)
            elif blk.block_type in ("body", "bullet_list", "numbered_list"):
                if _has_fabricated_phrase(blk.text) or not _is_grounded_in_corpus(blk.text, ch_corpus):
                    _flag(f"Ch{ch.chapter_number} {blk.block_type}", blk.text)
            elif blk.block_type == "image":
                if blk.is_placeholder_diagram or _has_fabricated_phrase(blk.caption):
                    _flag(f"Ch{ch.chapter_number} Figure", blk.caption or "placeholder")
            elif blk.block_type == "table" and blk.table_data:
                if _has_fabricated_phrase(blk.caption):
                    _flag(f"Ch{ch.chapter_number} Table", blk.caption or "")
                for row in blk.table_data:
                    row_txt = " ".join(c for c in row if c)
                    if row_txt and not _is_grounded_in_corpus(row_txt, ch_corpus):
                        _flag(f"Ch{ch.chapter_number} TableRow", row_txt)
            elif blk.block_type == "callout":
                for it in blk.items:
                    if _has_fabricated_phrase(it) or not _is_grounded_in_corpus(it, ch_corpus):
                        _flag(f"Ch{ch.chapter_number} Callout", it)

        # 4. Review questions & MCQs
        for rq in ch.review_questions:
            if _has_fabricated_phrase(rq) or not _is_grounded_in_corpus(rq, ch_corpus):
                _flag(f"Ch{ch.chapter_number} Exercise", rq)
        for m in ch.mcqs:
            if _has_fabricated_phrase(m.question) or not _is_grounded_in_corpus(m.question, ch_corpus):
                _flag(f"Ch{ch.chapter_number} MCQ", m.question)
            if _has_fabricated_phrase(m.answer):
                _flag(f"Ch{ch.chapter_number} MCQAns", m.answer)

    grounding_line = f"[GROUNDING] Unmatched/Fabricated Blocks: {unmatched_count}"
    if unmatched_count > 0 and unmatched_samples:
        grounding_line += f" | Samples: {unmatched_samples[:3]}"
    return {
        "unmatched_blocks": unmatched_count,
        "unmatched_samples": unmatched_samples,
        "grounding_line": grounding_line,
        "grounding_passed": unmatched_count == 0,
    }


def compute_integrity_report(raw_doc: RawDocument, structured: StructuredDocument) -> dict:
    """Compute QA accuracy scorecard (retention %, counts, gibberish scan, empty-chapter check) and log it."""
    # Count raw words across all chapter chunks (actual post-front-matter manuscript content)
    w_raw = 0
    for ch in raw_doc.chapters:
        w_raw += _count_words_text(ch.chapter_title)
        for blk in ch.blocks:
            if blk.type == "paragraph":
                w_raw += _count_words_text(blk.text)
            elif blk.type == "table" and blk.table_data:
                for row in blk.table_data:
                    for cell in row:
                        w_raw += _count_words_text(cell)
    if w_raw == 0:
        for blk in raw_doc.blocks:
            if blk.type == "paragraph":
                w_raw += _count_words_text(blk.text)
            elif blk.type == "table" and blk.table_data:
                for row in blk.table_data:
                    for cell in row:
                        w_raw += _count_words_text(cell)

    w_out = 0
    n_topics = 0
    n_tables = 0
    n_figures = 0
    n_mcqs = 0
    empty_chapters: list[int] = []

    for ch in structured.chapters:
        ch_words = _count_words_text(ch.chapter_title)
        ch_body_blocks = 0

        if not ch.objectives_generated_by_ai:
            for obj in ch.learning_objectives:
                ch_words += _count_words_text(obj)
        for blk in ch.blocks:
            if blk.block_type == "h1":
                n_topics += 1
                ch_words += _count_words_text(blk.text)
            elif blk.block_type == "table":
                n_tables += 1
                ch_body_blocks += 1
                if blk.table_data:
                    for row in blk.table_data:
                        for cell in row:
                            ch_words += _count_words_text(cell)
            elif blk.block_type == "image":
                n_figures += 1
            elif blk.block_type == "callout":
                ch_body_blocks += 1
                ch_words += _count_words_text(blk.title)
                ch_words += _count_words_text(blk.text)
                for it in blk.items:
                    ch_words += _count_words_text(it)
            else:
                if blk.block_type in ("body", "bullet_list", "numbered_list"):
                    ch_body_blocks += 1
                ch_words += _count_words_text(blk.text)
        if not ch.summary_generated_by_ai:
            for sp in ch.summary_paragraphs:
                ch_words += _count_words_text(sp)
        for rq in ch.review_questions:
            ch_words += _count_words_text(rq)
        for m in ch.mcqs:
            n_mcqs += 1
            ch_words += _count_words_text(m.question)
            for opt in m.options:
                ch_words += _count_words_text(opt)

        w_out += ch_words
        if ch_words < 20 or ch_body_blocks == 0:
            empty_chapters.append(ch.chapter_number)

    gibberish_count, gibberish_samples = scan_output_gibberish(structured)
    grounding = verify_source_grounding(raw_doc, structured)

    retention_pct = round((min(w_out, w_raw) / w_raw) * 100.0, 1) if w_raw > 0 else 100.0
    raw_retention_pct = round((w_out / w_raw) * 100.0, 1) if w_raw > 0 else 100.0
    n_chapters = len(structured.chapters)
    is_low = retention_pct < 90.0
    qa_warnings = is_low or gibberish_count > 0 or bool(empty_chapters) or not grounding["grounding_passed"]
    tag = "[WARN]" if qa_warnings else "[OK]"
    summary_line = (
        f"{tag} Extracted: {w_raw} words | Output: {w_out} words "
        f"(Retention: {retention_pct:.1f}%) | Chapters: {n_chapters} | Topics: {n_topics} | "
        f"Tables: {n_tables} | Figures: {n_figures} | MCQs: {n_mcqs}"
    )
    qa_line = (
        f"[QA] Gibberish tokens: {gibberish_count} (target: 0) | "
        f"Empty/Short chapters (<20w or 0 body): {len(empty_chapters)}"
        + (f" {empty_chapters}" if empty_chapters else "")
    )
    score_line = (
        f"[SCORE] Words Retained: {retention_pct:.1f}% | Chapters: {n_chapters} | Topics: {n_topics} | "
        f"Tables: {n_tables} | Figures: {n_figures} | Empty Chapters: {len(empty_chapters)} | "
        f"Unmatched/Fabricated Blocks: {grounding['unmatched_blocks']}"
    )
    grounding_line = grounding["grounding_line"]
    if qa_warnings:
        logger.warning("%s\n%s\n%s\n%s", summary_line, qa_line, score_line, grounding_line)
    else:
        logger.info("%s\n%s\n%s\n%s", summary_line, qa_line, score_line, grounding_line)
    print(summary_line)
    print(qa_line)
    print(score_line)
    print(grounding_line)

    return {
        "raw_words": w_raw,
        "output_words": w_out,
        "retention_pct": retention_pct,
        "raw_retention_pct": raw_retention_pct,
        "chapters": n_chapters,
        "topics": n_topics,
        "tables": n_tables,
        "figures": n_figures,
        "mcqs": n_mcqs,
        "gibberish_count": gibberish_count,
        "gibberish_samples": gibberish_samples,
        "empty_chapters": empty_chapters,
        "unmatched_blocks": grounding["unmatched_blocks"],
        "unmatched_samples": grounding["unmatched_samples"],
        "grounding_passed": grounding["grounding_passed"],
        "grounding_line": grounding_line,
        "below_threshold": is_low,
        "qa_passed": not qa_warnings,
        "summary_line": summary_line,
        "qa_line": qa_line,
        "score_line": score_line,
    }


def _clean_ocr_text(text: str) -> str:
    """Fix minor whitespace, stray invisible chars, Symbol 'x' bullets, and glued repeated phrases."""
    s = collapse_repeated_text(text)
    if re.match(r"^x\s+[A-Za-z]", s):
        s = "• " + s[2:].lstrip()
    if " x " in s:
        s = re.sub(r"\s+x\s+(?=[A-Z])", " • ", s)
    return s


_HEADING_SUBLABEL_PREFIX_RE = re.compile(r"^(?:(?:[IVX]{1,4}|[ivx]{1,4}|[A-Za-z])[.)]\s+)")


def _strip_heading_sublabel(text: str) -> str:
    """Strip stray leading Roman prefixes ('I. ', 'II. ') or letter sub-labels ('a. ', 'C. ') from display headings."""
    cleaned = _HEADING_SUBLABEL_PREFIX_RE.sub("", (text or "").strip()).strip()
    return cleaned or (text or "").strip()


def _strip_list_prefix(text: str) -> str:
    """Remove leading bullet symbols or numeric list markers so Word formatting is uniform."""
    text = re.sub(r"^\s*[•●▪◦‣\-–*]+\s*", "", text)
    text = re.sub(r"^\s*(?:\(\d+\)|\(\s*[a-zA-Z]\s*\)|Q[-.\s]?\d+[.)\-:\s]?|\d+[.)]|[a-zA-Z]\))\s+", "", text, flags=re.IGNORECASE)
    return text.strip()


# ---------------------------------------------------------------------------
# Deterministic Hierarchical Numbering & Caption Normalizer
# ---------------------------------------------------------------------------
def _apply_hierarchical_numbering(
    chapter_number: int,
    blocks: list[ContentBlock],
) -> list[ContentBlock]:
    """Assign sequential 1.1 / 1.1.1 / 1.1.1.1 / 1.1.1.1.1 numbering and Figure/Table captions."""
    c1 = c2 = c3 = c4 = 0
    fig_idx = 0
    tbl_idx = 0
    seen_heading_keys: set[tuple[str, str]] = set()

    normalized: list[ContentBlock] = []
    for blk in blocks:
        if blk.block_type in ("h1", "h2", "h3", "h4"):
            blk.text = collapse_repeated_text(blk.text)
            _, title_core_chk = strip_leading_numbering(blk.text)
            core_clean = collapse_repeated_text(title_core_chk.rstrip(":").strip() or blk.text)
            if not core_clean:
                continue
            if is_generic_label(core_clean) or is_boilerplate_or_toc_noise(core_clean):
                # Never silently drop meaningful non-boilerplate text; demote ambiguous labels to body
                if core_clean.lower() in ("notes", "index", "summary", "overview"):
                    blk.block_type = "body"
                    blk.numbering = None
                    normalized.append(blk)
                continue
            dedup_key = (blk.block_type, core_clean.lower())
            if dedup_key in seen_heading_keys:
                # Zero-drop guarantee: keep repeated sub-label (e.g. "Example") as body unless consecutive duplicate
                if not normalized or normalized[-1].text.strip().lower() != blk.text.strip().lower():
                    blk.block_type = "body"
                    blk.numbering = None
                    normalized.append(blk)
                continue
            seen_heading_keys.add(dedup_key)

        if blk.block_type == "h1":
            c1 += 1
            c2 = c3 = c4 = 0
            _, title_core = strip_leading_numbering(blk.text)
            title_core = _strip_heading_sublabel(title_core.rstrip(":").strip() or blk.text)
            num = f"{chapter_number}.{c1}"
            blk.numbering = num
            blk.text = f"{num} {apply_casing(title_core, blk.casing_override or 'title')}"
        elif blk.block_type == "h2":
            if c1 == 0:
                c1 = 1
            c2 += 1
            c3 = c4 = 0
            _, title_core = strip_leading_numbering(blk.text)
            title_core = _strip_heading_sublabel(title_core.rstrip(":").strip() or blk.text)
            num = f"{chapter_number}.{c1}.{c2}"
            blk.numbering = num
            blk.text = f"{num} {apply_casing(title_core, blk.casing_override or 'sentence')}"
        elif blk.block_type == "h3":
            if c1 == 0:
                c1 = 1
            if c2 == 0:
                c2 = 1
            c3 += 1
            c4 = 0
            _, title_core = strip_leading_numbering(blk.text)
            title_core = _strip_heading_sublabel(title_core.rstrip(":").strip() or blk.text)
            num = f"{chapter_number}.{c1}.{c2}.{c3}"
            blk.numbering = num
            blk.text = f"{num} {apply_casing(title_core, blk.casing_override or 'sentence')}"
        elif blk.block_type == "h4":
            if c1 == 0:
                c1 = 1
            if c2 == 0:
                c2 = 1
            if c3 == 0:
                c3 = 1
            c4 += 1
            _, title_core = strip_leading_numbering(blk.text)
            title_core = _strip_heading_sublabel(title_core.rstrip(":").strip() or blk.text)
            num = f"{chapter_number}.{c1}.{c2}.{c3}.{c4}"
            blk.numbering = num
            blk.text = f"{num} {apply_casing(title_core, blk.casing_override or 'sentence')}"
        elif blk.block_type == "image":
            fig_idx += 1
            raw_cap = (blk.caption or "").strip()
            raw_cap = re.sub(r"^(?:Figure|Fig\.?)\s+\d+(?:\.\d+)?\s*[:.\-–]?\s*", "", raw_cap, flags=re.IGNORECASE).strip()
            blk.caption = f"Figure {chapter_number}.{fig_idx}: {raw_cap}" if raw_cap else f"Figure {chapter_number}.{fig_idx}"
        elif blk.block_type == "table":
            # Never mislabel an explicit Answer Key table as a random "Table X.Y"
            if blk.caption and "answer key" in blk.caption.lower():
                pass
            else:
                tbl_idx += 1
                raw_cap = (blk.caption or "").strip()
                raw_cap = re.sub(
                    r"^Table\s+(?:\d+(?:\.\d+)?\s*[:.\-–]?\s*|of\s+)",
                    "",
                    raw_cap,
                    flags=re.IGNORECASE,
                ).strip()
                blk.caption = f"Table {chapter_number}.{tbl_idx}: {raw_cap}" if raw_cap else f"Table {chapter_number}.{tbl_idx}"

        normalized.append(blk)
    return normalized


# ---------------------------------------------------------------------------
# Dynamic Font-Size Profiling & Deterministic Section Anchor Patterns
# ---------------------------------------------------------------------------
_H1_NUM_RE = re.compile(r"^\s*\d+\.\d+\.?\s+\S")
_H2_NUM_RE = re.compile(r"^\s*\d+\.\d+\.\d+\.?\s+\S")
_H3_NUM_RE = re.compile(r"^\s*\d+\.\d+\.\d+\.\d+\.?\s+\S")
_H4_NUM_RE = re.compile(r"^\s*\d+\.\d+\.\d+\.\d+\.\d+\.?\s+\S")
_H_SINGLE_NUM_RE = re.compile(r"^\s*\d+\.\s+[A-Z]")
_OUTLINE_SUBHEAD_RE = re.compile(r"^\s*(?:[IVX]{1,4}|[ivx]{1,4}|[A-H]|[a-h])\.\s+[A-Z]")
_INLINE_OBJ_RE = re.compile(
    r"^(?:learning\s+objectives?|chapter\s+objectives?|unit\s+objectives?|objectives?)\s*[:\-–]\s*(.+)$",
    re.IGNORECASE,
)

_CAPTION_FIG_RE = re.compile(r"^(?:figure|fig\.?)\s*\d+(?:\.\d+)?\s*[:.\-–]\s*(.+)$", re.IGNORECASE)
_CAPTION_TBL_RE = re.compile(r"^(?:table)\s*(?:\d+(?:\.\d+)?\s*[:.\-–]\s*|of\s+)(.+)$", re.IGNORECASE)

_OPT_PREFIX = r"(?:[A-Z]\.\s+|\d+\.\s+)?"

_OBJ_HDR_RE = re.compile(
    r"^" + _OPT_PREFIX + r"(?:learning\s+objectives?|chapter\s+objectives?|unit\s+objectives?|module\s+objectives?|objectives?|learning\s+outcomes?)\s*:?$",
    re.IGNORECASE,
)
_SUM_HDR_RE = re.compile(
    r"^" + _OPT_PREFIX + r"(?:summary|chapter\s+summary|unit\s+summary|let\s+us\s+sum\s+up|key\s+takeaways?|points\s+to\s+remember|conclusion)\s*:?$",
    re.IGNORECASE,
)
_KW_HDR_RE = re.compile(
    r"^" + _OPT_PREFIX + r"(?:keywords?|key\s+terms?|glossary|important\s+terms?|vocabulary)\s*:?$",
    re.IGNORECASE,
)
_REV_HDR_RE = re.compile(
    r"^" + _OPT_PREFIX + r"(?:review\s+questions?|descriptive\s+questions?|short\s+answer\s+questions?|long\s+answer\s+questions?|"
    r"exercises?|practice\s+questions?|check\s+your\s+progress|self[\s\-]*assessment(?:\s+questions?)?|review\s+exercises?)\s*:?$",
    re.IGNORECASE,
)
_MCQ_HDR_RE = re.compile(
    r"^" + _OPT_PREFIX + r"(?:multiple[\s\-]*choice\s+questions?(?:\s*\(mcqs?\))?|mcqs?|objective\s+questions?|objective\s+type\s+questions?)\s*:?$",
    re.IGNORECASE,
)
_ANS_KEY_HDR_RE = re.compile(
    r"^" + _OPT_PREFIX + r"(?:answer\s*keys?|answers?\s*(?:to\s+(?:mcqs?|check\s+your\s+progress|exercises?))?)\s*:?$",
    re.IGNORECASE,
)
_INLINE_MCQ_RE = re.compile(
    r"^(.*?[?:])\s*a[.)]\s*(.+?)\s*b[.)]\s*(.+?)\s*c[.)]\s*(.+?)\s*d[.)]\s*(.+?)\s*(?:Ans(?:wer)?\s*[:.]\s*(.+))?$",
    re.IGNORECASE,
)
_NON_HEADING_PREFIX_RE = re.compile(
    r"^(?:note|example|e\.g\.|i\.e\.|ans(?:wer)?|source|tip|hint|figure|fig\.|table|refer\s+to)\s*[:.\-\s]",
    re.IGNORECASE,
)
_CHAPTER_KEY_ROW_RE = re.compile(r"^\s*(?:chapter|unit|module)\s*[-–—:#.]?\s*(\d{1,2})\s*$", re.IGNORECASE)
_INLINE_Q_SPLIT_RE = re.compile(r"(?=(?:^|\s)Q[-.\s]?\d{1,2}\s+)")


def _compute_median_body_pt(raw_doc: RawDocument) -> float:
    long_sizes = [
        b.style_hint.font_size_pt
        for b in raw_doc.blocks
        if b.type == "paragraph" and b.style_hint.font_size_pt and len(b.text.strip()) >= 50
    ]
    if len(long_sizes) >= 5:
        return float(statistics.median(long_sizes))
    all_sizes = [
        b.style_hint.font_size_pt
        for b in raw_doc.blocks
        if b.type == "paragraph" and b.style_hint.font_size_pt
    ]
    return float(statistics.median(all_sizes)) if all_sizes else 12.0


def _compute_chunk_median_pt(chunk: ChapterRawChunk) -> float:
    long_sizes = [
        b.style_hint.font_size_pt
        for b in chunk.blocks
        if b.type == "paragraph" and b.style_hint.font_size_pt and len(b.text.strip()) >= 50
    ]
    if long_sizes:
        return float(statistics.median(long_sizes))
    all_sizes = [
        b.style_hint.font_size_pt
        for b in chunk.blocks
        if b.type == "paragraph" and b.style_hint.font_size_pt
    ]
    return float(statistics.median(all_sizes)) if all_sizes else 12.0


def _is_uppercase_text(txt: str) -> bool:
    letters = [c for c in txt if c.isalpha()]
    return bool(letters) and (sum(c.isupper() for c in letters) / len(letters)) >= 0.85


def _is_title_case_text(txt: str) -> bool:
    words = [w for w in re.findall(r"[A-Za-z]+", txt) if len(w) > 2]
    if not words:
        return False
    return sum(1 for w in words if w[0].isupper()) / len(words) >= 0.70


def _looks_like_heading_boundary(txt: str, hint: StyleHint, median_pt: float) -> bool:
    if _H4_NUM_RE.match(txt) or _H3_NUM_RE.match(txt) or _H2_NUM_RE.match(txt) or _H1_NUM_RE.match(txt):
        return len(txt) < 140
    if _OUTLINE_SUBHEAD_RE.match(txt) and len(txt) < 110 and len(txt.split()) <= 12 and not txt.endswith((".", ",", ";", ":")):
        return True
    sname = (hint.style_name or "").lower()
    if sname.startswith("heading") and len(txt) < 140:
        return True
    sz_ratio = (hint.font_size_pt / median_pt) if (hint.font_size_pt and median_pt > 0) else 1.0
    if sz_ratio > 1.15 and len(txt) < 120 and not hint.is_list_item and not txt.endswith((".", ",", ";", ":")):
        return True
    if (
        (hint.is_bold or _is_uppercase_text(txt))
        and not hint.is_list_item
        and len(txt) < 95
        and 2 <= len(txt.split()) <= 12
        and not txt.endswith((".", ",", ";", ":"))
        and not re.match(r"^(?:\d+\)|[a-z]\)|•|-)", txt, re.IGNORECASE)
    ):
        return True
    return False


# ---------------------------------------------------------------------------
# Extractive Offline Pedagogical Helpers (ZERO Dummy Template MCQs)
# ---------------------------------------------------------------------------
def _parse_mcqs_with_leftovers(raw_texts: list[str]) -> tuple[list[MCQItem], list[str]]:
    """Parse single-line, lettered multi-line, AND Word auto-numbered list MCQs, returning unparsed leftovers."""
    mcqs: list[MCQItem] = []
    leftovers: list[str] = []
    i = 0
    n = len(raw_texts)
    while i < n:
        line = raw_texts[i].strip()
        if not line:
            i += 1
            continue

        # 1. Single-line inline MCQ: "Question? a) ... b) ... c) ... d) ... Ans: ..."
        m = _INLINE_MCQ_RE.match(line)
        if m:
            q_txt = _strip_list_prefix(m.group(1).strip())
            opts = [
                f"a) {m.group(2).strip()}",
                f"b) {m.group(3).strip()}",
                f"c) {m.group(4).strip()}",
                f"d) {m.group(5).strip()}",
            ]
            ans = (m.group(6) or "").strip()
            mcqs.append(MCQItem(question=q_txt, options=opts, answer=ans))
            i += 1
            continue

        # 2. Multi-line MCQ with explicit a)/b)/c)/d) or (a)/(b)/(c)/(d) options
        q_txt = _strip_list_prefix(line)
        opts: list[str] = []
        ans = ""
        j = i + 1
        while j < n:
            nxt = raw_texts[j].strip()
            if re.match(r"^(?:\([a-d]\)|[a-d][.)])\s+", nxt, re.IGNORECASE):
                opts.append(re.sub(r"^\(([a-d])\)\s+", r"\1) ", nxt, flags=re.IGNORECASE))
                j += 1
            elif re.match(r"^Ans(?:wer)?\s*[:.]\s*", nxt, re.IGNORECASE):
                ans = re.sub(r"^Ans(?:wer)?\s*[:.]\s*", "", nxt, flags=re.IGNORECASE).strip()
                j += 1
                break
            else:
                break

        if len(opts) >= 2:
            mcqs.append(MCQItem(question=q_txt, options=opts, answer=ans))
            i = j
            continue

        # 3. Word auto-numbered MCQ where options are 4 unprefixed List Paragraph lines after a question
        looks_like_q = line.endswith(("?", ":", "___", "____")) or bool(
            re.match(r"^(?:which|what|who|when|where|why|how|in\s+the|the\s+primary|identify|select|choose)\b", q_txt, re.IGNORECASE)
        )
        if looks_like_q and i + 4 < n:
            cand_opts = [raw_texts[i + k].strip() for k in range(1, 5)]
            if all(
                c
                and len(c) <= 180
                and not c.endswith("?")
                and not re.match(r"^Ans(?:wer)?\s*[:.]", c, re.IGNORECASE)
                for c in cand_opts
            ):
                letters = ("a", "b", "c", "d")
                opts = [f"{ltr}) {_strip_list_prefix(c)}" for ltr, c in zip(letters, cand_opts)]
                k_end = i + 5
                if k_end < n and re.match(r"^Ans(?:wer)?\s*[:.]\s*", raw_texts[k_end].strip(), re.IGNORECASE):
                    ans = re.sub(r"^Ans(?:wer)?\s*[:.]\s*", "", raw_texts[k_end].strip(), flags=re.IGNORECASE).strip()
                    k_end += 1
                mcqs.append(MCQItem(question=q_txt, options=opts, answer=ans))
                i = k_end
                continue

        # Unparsed line inside an MCQ section: never discard it!
        leftovers.append(line)
        i += 1
    return mcqs, leftovers


def _parse_mcqs_from_blocks(raw_texts: list[str]) -> list[MCQItem]:
    """Parse single-line, lettered multi-line, AND Word auto-numbered list MCQs."""
    mcqs, _ = _parse_mcqs_with_leftovers(raw_texts)
    return mcqs


def _extract_answer_pairs(text: str) -> dict[int, str]:
    """Parse key-value answer pairs like '1. (a)', 'Q.1 (C)', 'Q2: b', '1-c 2-d'."""
    answers_by_num: dict[int, str] = {}
    for m in re.finditer(r"(?:Q\.?\s*)?(\d{1,2})\s*[:.)\-–]?\s*\(([a-dA-D])\)", text):
        answers_by_num[int(m.group(1))] = f"({m.group(2)})"
    for m in re.finditer(r"(?:Q\.?\s*)?(\d{1,2})\s*[:.)\-–]\s*(\(?[a-dA-D]\)?(?:\s+[^;\n,]{1,40})?)", text):
        q_idx = int(m.group(1))
        if q_idx not in answers_by_num:
            answers_by_num[q_idx] = m.group(2).strip().rstrip(",;")
    return answers_by_num


def _apply_answers_to_mcqs(mcqs: list[MCQItem], answers_by_num: dict[int, str]) -> None:
    """Attach parsed Q-number -> answer mappings onto a chapter's MCQs."""
    for idx, mcq in enumerate(mcqs, start=1):
        if idx in answers_by_num:
            raw_ans = answers_by_num[idx]
            letter_m = re.match(r"^\(?([a-dA-D])\)?$", raw_ans)
            if letter_m:
                ltr = letter_m.group(1).lower()
                matched_opt = next((o for o in mcq.options if o.lower().startswith(f"{ltr})")), None)
                mcq.answer = matched_opt or f"{ltr})"
            else:
                mcq.answer = raw_ans


def _merge_answer_key_lines(mcqs: list[MCQItem], answer_lines: list[str]) -> None:
    """Attach extracted Answer Key entries onto MCQs."""
    if not mcqs or not answer_lines:
        return
    answers_by_num = _extract_answer_pairs(" ".join(answer_lines))
    _apply_answers_to_mcqs(mcqs, answers_by_num)


def _parse_multichapter_answer_key_table(table_data: list[list[str]]) -> dict[int, dict[int, str]]:
    """Parse end-of-book Answer Key tables structured by chapter, e.g.:
        [['CHAPTER-1'], ['Q.1', '(C)', 'Q.2', '(B)', ...], ['CHAPTER-2'], ...]
    Returns {chapter_num: {q_num: answer_str}}.
    """
    by_chap: dict[int, dict[int, str]] = {}
    cur_chap: Optional[int] = None
    for row in table_data:
        cells = [c.strip() for c in row if c and c.strip()]
        if not cells:
            continue
        if len(cells) == 1:
            m = _CHAPTER_KEY_ROW_RE.match(cells[0])
            if m:
                cur_chap = int(m.group(1))
                by_chap.setdefault(cur_chap, {})
                continue
        # Check if first cell is a chapter marker with answers in remaining cells
        m0 = _CHAPTER_KEY_ROW_RE.match(cells[0])
        if m0:
            cur_chap = int(m0.group(1))
            by_chap.setdefault(cur_chap, {})
            cells = cells[1:]
        if cur_chap is None:
            continue
        pairs = _extract_answer_pairs(" ".join(cells))
        if pairs:
            by_chap[cur_chap].update(pairs)
    return {k: v for k, v in by_chap.items() if v}


def _is_garbled_or_invalid_heading(txt: str) -> bool:
    """Reject lines that should never become headings or TOC entries:
      - trailing ':' or ':-' or ': -' or dangling '-'/'–' (e.g. 'Proteins:-', 'Symptoms-')
      - pure parenthetical subtitles like '(Definition, causes, ...)'
      - garbled/shifted tokens ('1xwv', '/Lyhu', weird leading punctuation or digit+letter garbage)
      - pure table-chart titles like 'Kcal Diet Chart', '1200 Kcal Diet Chart', 'Sample Diet Chart'
    """
    s = (txt or "").strip()
    if not s or len(s) < 3:
        return True
    # Trailing colon / colon-dash / dangling dash lead-ins
    if re.search(r"(?::\s*[-–—]?|[-–—])\s*$", s):
        return True
    # Pure parenthetical subtitle
    if s.startswith("(") and s.endswith(")"):
        return True
    # Pure table-chart titles like 'Kcal Diet Chart', '1200 Kcal Diet Chart', 'Sample Diet Chart'
    if re.search(r"\b(?:kcal|cal|sample|daily|weekly|therapeutic)?\s*diet\s+chart\b", s, re.IGNORECASE) and len(s.split()) <= 6:
        return True
    # Weird leading punctuation or shifted symbol-glued tokens
    if re.match(r"^[/\\'\"~`\\|@#\$%\^&\*\)\]\}]", s):
        return True
    if re.search(r"[)\]}@#$%^&*_~`\\|][A-Za-z]{2,}", s) or "\xbf" in s:
        return True
    # Digit-glued gibberish like '1xwv', '0LON', '7KLUVW'
    if re.search(r"\b\d[A-Za-z]{3,}\b", s) and not re.search(r"\b\d+(?:st|nd|rd|th|mg|ml|gm|kg|cm|mm|kcal|cal)\b", s, re.IGNORECASE):
        return True
    # Must be predominantly alphabetic
    non_ws = re.sub(r"\s+", "", s)
    alpha_cnt = sum(1 for c in non_ws if c.isalpha())
    if alpha_cnt < 3 or (alpha_cnt / max(len(non_ws), 1)) < 0.50:
        return True
    # Reject lines with low vowel ratio across alphabetic words (e.g. '1xwv', 'SRZGHU', 'EHYHUDJHV')
    words = re.findall(r"[A-Za-z]{3,}", s)
    if words:
        vowel_ok = sum(1 for w in words if any(v in w.lower() for v in "aeiouy"))
        if vowel_ok / len(words) < 0.60:
            return True
    return False


def _is_clean_summary_sentence(sent: str) -> bool:
    """True only for complete, grammatical, non-garbled declarative sentences (>= 8 words, ends with '.')."""
    s = (sent or "").strip()
    if not s or not s.endswith("."):
        return False
    if len(s) < 45 or len(s) > 300:
        return False
    words = s.split()
    if len(words) < 8:
        return False
    low = s.lower()
    if low.startswith(("figure ", "fig.", "table ", "see ", "refer to ", "x ", "•", "- ", "q-", "q.")):
        return False
    # Reject inline Symbol bullets (' x '), bullet glyphs, or table/figure refs
    if "•" in s or " x " in low or re.search(r"\b(?:figure|fig\.|table)\s+\d", low):
        return False
    # Reject garbled/shifted tokens
    if "\xbf" in s or re.search(r"[)\]}@#$%^&*_~`\\|][A-Za-z]{2,}", s):
        return False
    if re.search(r"\b\d[A-Za-z]{3,}\b", s) and not re.search(r"\b\d+(?:st|nd|rd|th|mg|ml|gm|kg|cm|mm|kcal|cal)\b", low):
        return False
    alpha_words = re.findall(r"[A-Za-z]{3,}", s)
    if len(alpha_words) < 6:
        return False
    vowel_ok = sum(1 for w in alpha_words if any(v in w.lower() for v in "aeiouy"))
    if vowel_ok / len(alpha_words) < 0.85:
        return False
    return True


def _extractive_summary_sentences(body_texts: list[str], max_sentences: int = 4) -> list[str]:
    """Select clean, complete, high-salience factual sentences offline via TF-IDF sentence scoring."""
    raw_sentences: list[str] = []
    seen_norm: set[str] = set()
    for p in body_texts[:60]:
        p_clean = _repair_shifted_text(p, allow_plus29=True) if _text_looks_garbled_for_shift(p) else p
        for s in re.split(r"(?<=[.!?])\s+", p_clean):
            s_clean = s.strip()
            if not _is_clean_summary_sentence(s_clean):
                continue
            key = re.sub(r"\W+", "", s_clean.lower())
            if key in seen_norm:
                continue
            seen_norm.add(key)
            raw_sentences.append(s_clean)
    if not raw_sentences:
        return []
    if len(raw_sentences) <= max_sentences:
        return [" ".join(raw_sentences)]

    try:
        import numpy as np
        from sklearn.feature_extraction.text import TfidfVectorizer

        vec = TfidfVectorizer(stop_words="english", max_features=1000)
        mat = vec.fit_transform(raw_sentences)
        scores = np.asarray(mat.sum(axis=1)).ravel() / np.maximum(
            np.asarray([len(s.split()) for s in raw_sentences], dtype=float) ** 0.5, 1.0
        )
        top_idx = sorted(scores.argsort()[-max_sentences:].tolist())
        chosen = [raw_sentences[i] for i in top_idx]
    except Exception:
        chosen = raw_sentences[:max_sentences]

    if len(chosen) >= 4:
        return [" ".join(chosen[:2]), " ".join(chosen[2:])]
    return [" ".join(chosen)]


def _grounded_offline_objectives_and_summary(
    chapter_title: str,
    body_texts: list[str],
    h1_titles: list[str],
    h2_titles: list[str],
) -> tuple[list[str], list[str]]:
    """Extractive-only summary from verbatim chapter sentences (NEVER fabricates Learning Objectives)."""
    del chapter_title, h1_titles, h2_titles
    summary = _extractive_summary_sentences(body_texts, max_sentences=4)
    return [], summary


# ---------------------------------------------------------------------------
# Hybrid Deterministic + Local ML Chapter Structurer
# ---------------------------------------------------------------------------
def _classify_paragraph_hybrid(
    txt: str,
    hint: StyleHint,
    median_pt: float,
    ml_label: Optional[str],
    ml_conf: float,
    seen_h1: bool,
) -> Literal["h1", "h2", "h3", "h4", "body", "bullet_list", "numbered_list"]:
    """Combine high-precision deterministic rules with local scikit-learn ML disambiguation."""
    sname = (hint.style_name or "").lower()
    sz_ratio = (hint.font_size_pt / median_pt) if (hint.font_size_pt and median_pt > 0) else 1.0
    words = txt.split()
    n_words = len(words)
    n_chars = len(txt)

    if _H4_NUM_RE.match(txt) and n_chars < 150:
        return "h4"
    if _H3_NUM_RE.match(txt) and n_chars < 150:
        return "h3"
    if _H2_NUM_RE.match(txt) and n_chars < 150:
        return "h2"
    if _H1_NUM_RE.match(txt) and n_chars < 150:
        return "h1"

    if sname.startswith("heading 1") or sname == "title":
        return "h1"
    if sname.startswith("heading 2"):
        return "h2"
    if sname.startswith("heading 3"):
        return "h3"
    if sname.startswith(("heading 4", "heading 5")):
        return "h4"

    if hint.is_list_item or re.match(r"^\s*[•●▪◦‣]\s*\S", txt):
        if hint.list_type == "numbered" or re.match(r"^\s*(?:\(\d+\)|\(\s*[a-zA-Z]\s*\)|\d+\)|[a-zA-Z]\))\s+", txt):
            return "numbered_list"
        return "bullet_list"
    if re.match(r"^\s*(?:\d+\)|[a-z]\))\s+\S", txt):
        return "numbered_list"

    # Explicit outline sub-headings (e.g. "I. What is Python?", "a. Balanced Nutrition", "C. Micronutrient Balance")
    has_outline_prefix = bool(_OUTLINE_SUBHEAD_RE.match(txt)) and n_chars < 110 and n_words <= 12
    txt_for_case = _strip_heading_sublabel(txt) if has_outline_prefix else txt

    # Prevent short inline fragments, trailing ':'/' :-' lead-ins, parentheticals, garbled tokens, or prose from becoming headings.
    # Allow short question-form headings (ending in '?') ONLY when backed by explicit heading signals.
    ends_question_heading = txt.endswith("?") and (
        has_outline_prefix or sz_ratio > 1.15 or (hint.is_bold and 2 <= n_words <= 10)
    )
    if (
        n_chars >= 120
        or n_words > 14
        or _NON_HEADING_PREFIX_RE.match(txt)
        or (txt_for_case and txt_for_case[0].islower())
        or txt.endswith((",", ";", ".", "!", ":"))
        or (txt.endswith("?") and not ends_question_heading)
        or _is_garbled_or_invalid_heading(txt_for_case)
    ):
        if ml_label in ("bullet_list", "numbered_list") and ml_conf >= 0.85 and hint.is_list_item:
            return ml_label  # type: ignore[return-value]
        return "body"

    if has_outline_prefix:
        return "h1" if not seen_h1 else "h2"

    if _H_SINGLE_NUM_RE.match(txt) and (hint.is_bold or sz_ratio > 1.15):
        if sz_ratio >= 1.25 or "treaties" in txt.lower() or not seen_h1:
            return "h1"
        return "h2"

    # Visual formatting signal 1: font size > 1.15 * median_body_font_size
    if sz_ratio >= 1.28:
        return "h1"
    if sz_ratio > 1.15:
        if not seen_h1:
            return "h1"
        # Safety cap: only let high-confidence ML refine heading depth when layout agrees it's a heading
        if ml_label in ("h1", "h2", "h3") and ml_conf >= 0.78:
            return ml_label  # type: ignore[return-value]
        return "h1" if _is_uppercase_text(txt) else "h2"

    # Visual formatting signal 2: bold short lines (2-12 words, not ending in '.')
    if hint.is_bold and n_chars < 95 and 1 <= n_words <= 12:
        if ml_label in ("h1", "h2", "h3", "h4") and ml_conf >= 0.78:
            return ml_label  # type: ignore[return-value]
        if hint.is_italic:
            return "h4"
        return "h1" if (not seen_h1 and _is_uppercase_text(txt)) else "h2"

    # Visual formatting signal 3: ALL-CAPS or centered Title-Case short lines (2-12 words)
    if (
        n_chars <= 85
        and 2 <= n_words <= 12
        and (_is_uppercase_text(txt) or (hint.alignment == "center" and _is_title_case_text(txt)))
    ):
        if ml_label in ("h1", "h2", "h3") and ml_conf >= 0.78:
            return ml_label  # type: ignore[return-value]
        return "h1" if not seen_h1 else "h2"

    # ML safety cap: only promote unstyled plain-text headings when ML has very high confidence (>= 0.88)
    # and the document has no font-size differentiation on this block.
    if (
        ml_label in ("h1", "h2", "h3")
        and ml_conf >= 0.88
        and 2 <= n_words <= 8
        and _is_title_case_text(txt)
        and (hint.font_size_pt is None or abs(sz_ratio - 1.0) < 0.05)
    ):
        return ml_label  # type: ignore[return-value]

    return "body"


def _heuristic_structure_chapter_with_meta(
    chunk: ChapterRawChunk,
    classifier: Optional[OfflineBlockClassifier] = None,
    doc_median_pt: Optional[float] = None,
) -> tuple[StructuredChapter, dict[int, dict[int, str]]]:
    """Structure one chapter offline and also return any multi-chapter Answer Key mapping found."""
    median_pt = doc_median_pt or _compute_chunk_median_pt(chunk)
    clf = classifier if classifier is not None else get_offline_classifier()

    para_indices: list[int] = []
    para_inputs: list[tuple[str, Optional[StyleHint]]] = []
    for i, raw in enumerate(chunk.blocks):
        if raw.type == "paragraph" and raw.text.strip():
            para_indices.append(i)
            para_inputs.append((_clean_ocr_text(raw.text), raw.style_hint))

    ml_preds: dict[int, tuple[Optional[str], float]] = {}
    if clf.is_ready and para_inputs:
        preds = clf.predict_blocks(para_inputs, median_body_pt=median_pt)
        for idx_p, pred in zip(para_indices, preds):
            ml_preds[idx_p] = pred

    learning_objectives: list[str] = []
    summary_paragraphs: list[str] = []
    keywords_items: list[str] = []
    review_questions: list[str] = []
    mcq_raw_lines: list[str] = []
    answer_key_lines: list[str] = []
    answer_key_tables: list[list[list[str]]] = []
    multichap_answer_keys: dict[int, dict[int, str]] = {}
    content_blocks: list[ContentBlock] = []

    section_mode: Literal["body", "objectives", "summary", "keywords", "review", "mcq", "answer_key"] = "body"
    last_heading_context = chunk.chapter_title
    pending_table_caption: Optional[str] = None
    pending_image_caption: Optional[str] = None
    seen_h1 = False

    for idx, raw in enumerate(chunk.blocks):
        if raw.type == "paragraph":
            txt = _clean_ocr_text(raw.text)
            if not txt or _CODE_ARTIFACT_RE.match(txt) or _DOTTED_NOTES_LINE_RE.match(txt) or is_junk_line(txt):
                continue
            low = txt.lower().strip()

            if len(txt) <= 75 and _OBJ_HDR_RE.match(low):
                section_mode = "objectives"
                continue
            m_inline_obj = _INLINE_OBJ_RE.match(txt)
            if m_inline_obj and section_mode == "body":
                obj_body = m_inline_obj.group(1).strip()
                if obj_body:
                    learning_objectives.append(obj_body)
                continue
            if len(txt) <= 75 and _SUM_HDR_RE.match(low):
                section_mode = "summary"
                continue
            if len(txt) <= 75 and _KW_HDR_RE.match(low):
                section_mode = "keywords"
                continue
            if len(txt) <= 85 and _MCQ_HDR_RE.match(low):
                section_mode = "mcq"
                continue
            if len(txt) <= 85 and _REV_HDR_RE.match(low):
                section_mode = "review"
                continue
            if len(txt) <= 85 and _ANS_KEY_HDR_RE.match(low):
                section_mode = "answer_key"
                continue

            if section_mode == "objectives":
                if _looks_like_heading_boundary(txt, raw.style_hint, median_pt) or (
                    len(learning_objectives) >= 2 and len(txt) > 240 and not raw.style_hint.is_list_item
                ):
                    section_mode = "body"
                else:
                    cleaned_obj = _strip_list_prefix(txt)
                    is_leadin_stub = cleaned_obj.lower().startswith(
                        ("after reading this", "after the completion of", "upon completion of", "at the end of this")
                    ) and (cleaned_obj.endswith(":") or len(cleaned_obj) < 65)
                    if cleaned_obj and not is_leadin_stub:
                        learning_objectives.append(cleaned_obj)
                    continue

            elif section_mode == "keywords":
                if _looks_like_heading_boundary(txt, raw.style_hint, median_pt) or len(txt) > 240:
                    section_mode = "body"
                else:
                    if "," in txt and len(txt) < 200 and not raw.style_hint.is_list_item:
                        keywords_items.extend([k.strip() for k in txt.split(",") if k.strip()])
                    else:
                        keywords_items.append(_strip_list_prefix(txt))
                    continue

            elif section_mode == "summary":
                if _looks_like_heading_boundary(txt, raw.style_hint, median_pt) and not txt.endswith("."):
                    section_mode = "body"
                else:
                    summary_paragraphs.append(txt)
                    continue

            elif section_mode == "review":
                if _looks_like_heading_boundary(txt, raw.style_hint, median_pt) and _H1_NUM_RE.match(txt):
                    section_mode = "body"
                elif re.match(r"^(?:\d+[.)]\s+|Q[-.\s]?\d+\s+)?.*\?\s*$", txt, re.IGNORECASE) or raw.style_hint.is_list_item or len(txt) < 260:
                    # Split lines containing multiple inline questions like "Q-1 Define ... Q-2 What is ..."
                    sub_qs = [p.strip() for p in _INLINE_Q_SPLIT_RE.split(txt) if p.strip()]
                    for sq in sub_qs:
                        q_clean = _strip_list_prefix(sq)
                        if q_clean:
                            review_questions.append(q_clean)
                    continue
                else:
                    section_mode = "body"

            elif section_mode == "mcq":
                if _looks_like_heading_boundary(txt, raw.style_hint, median_pt) and not re.match(
                    r"^(?:\d+[.)]|[a-d][.)]|Ans)", txt, re.IGNORECASE
                ) and not raw.style_hint.is_list_item:
                    section_mode = "body"
                else:
                    mcq_raw_lines.append(txt)
                    continue

            elif section_mode == "answer_key":
                if _looks_like_heading_boundary(txt, raw.style_hint, median_pt) and not re.match(
                    r"^(?:Q?\d+|[a-d][.)]|chapter|unit)", txt, re.IGNORECASE
                ):
                    section_mode = "body"
                else:
                    answer_key_lines.append(txt)
                    continue

            next_blk = chunk.blocks[idx + 1] if idx + 1 < len(chunk.blocks) else None
            prev_blk = chunk.blocks[idx - 1] if idx - 1 >= 0 else None

            m_tbl_cap = _CAPTION_TBL_RE.match(txt)
            if m_tbl_cap and len(txt) < 140:
                if next_blk and next_blk.type == "table":
                    pending_table_caption = m_tbl_cap.group(1).strip()
                    continue
                if prev_blk and prev_blk.type == "table" and content_blocks and content_blocks[-1].block_type == "table":
                    # Table caption appeared underneath the table: update its caption & never emit duplicate
                    content_blocks[-1].caption = m_tbl_cap.group(1).strip()
                    continue

            m_fig_cap = _CAPTION_FIG_RE.match(txt)
            if m_fig_cap and len(txt) < 140:
                if next_blk and next_blk.type == "image":
                    pending_image_caption = m_fig_cap.group(1).strip()
                    continue
                if prev_blk and prev_blk.type == "image" and content_blocks and content_blocks[-1].block_type == "image":
                    content_blocks[-1].caption = m_fig_cap.group(1).strip()
                    continue

            ml_label, ml_conf = ml_preds.get(idx, (None, 0.0))
            btype = _classify_paragraph_hybrid(
                txt=txt,
                hint=raw.style_hint,
                median_pt=median_pt,
                ml_label=ml_label,
                ml_conf=ml_conf,
                seen_h1=seen_h1,
            )

            if btype in ("h1", "h2", "h3", "h4"):
                _, h_core = strip_leading_numbering(txt)
                stripped_guide = _PARTICIPANT_FOR_PREFIX_RE.sub("", h_core or txt).strip()
                if stripped_guide != (h_core or txt).strip() and (
                    not stripped_guide or stripped_guide.lower() == chunk.chapter_title.lower()
                ):
                    continue
                if is_boilerplate_or_toc_noise(txt) or is_generic_label(h_core or txt) or _is_garbled_or_invalid_heading(h_core or txt):
                    if re.fullmatch(r"\d{1,4}", txt.strip()):
                        continue
                    btype = "body"

            if btype in ("h1", "h2", "h3", "h4"):
                if btype == "h1":
                    seen_h1 = True
                last_heading_context = strip_leading_numbering(txt)[1] or txt
                content_blocks.append(ContentBlock(block_type=btype, text=txt))
            elif btype in ("bullet_list", "numbered_list"):
                content_blocks.append(ContentBlock(block_type=btype, text=_strip_list_prefix(txt)))
            else:
                content_blocks.append(ContentBlock(block_type="body", text=txt))

        elif raw.type == "image":
            section_mode = "body" if section_mode in ("objectives", "keywords") else section_mode
            if not raw.image_path or not str(raw.image_path).strip():
                pending_image_caption = None
                continue
            cap = pending_image_caption
            pending_image_caption = None
            content_blocks.append(
                ContentBlock(
                    block_type="image",
                    image_path=raw.image_path,
                    image_width_px=raw.image_width_px,
                    image_height_px=raw.image_height_px,
                    is_low_res=raw.is_low_res,
                    is_placeholder_diagram=False,
                    caption=cap,
                )
            )

        elif raw.type == "table" and raw.table_data:
            if section_mode == "answer_key":
                parsed_multi = _parse_multichapter_answer_key_table(raw.table_data)
                if parsed_multi:
                    for c_num, q_map in parsed_multi.items():
                        multichap_answer_keys.setdefault(c_num, {}).update(q_map)
                else:
                    answer_key_tables.append(raw.table_data)
                    for row in raw.table_data:
                        answer_key_lines.append(" ".join(row))
                continue
            section_mode = "body" if section_mode in ("objectives", "keywords") else section_mode
            tbl_cap = pending_table_caption
            pending_table_caption = None
            content_blocks.append(
                ContentBlock(
                    block_type="table",
                    caption=tbl_cap,
                    table_data=raw.table_data,
                )
            )

    if keywords_items:
        content_blocks.append(
            ContentBlock(
                block_type="callout",
                title="Key Terms & Keywords",
                items=keywords_items,
                callout_style="keypoints",
            )
        )

    mcqs, mcq_leftovers = _parse_mcqs_with_leftovers(mcq_raw_lines)
    # Zero-drop guarantee: never discard lines collected under an MCQ heading that didn't parse as MCQs
    for leftover in mcq_leftovers:
        q_clean = _strip_list_prefix(leftover)
        if not q_clean:
            continue
        if leftover.endswith("?") or re.match(r"^(?:Q[-.\s]?\d+|\d+[.)])\s+", leftover, re.IGNORECASE):
            review_questions.append(q_clean)
        else:
            content_blocks.append(ContentBlock(block_type="body", text=leftover))

    if chunk.chapter_number in multichap_answer_keys:
        _apply_answers_to_mcqs(mcqs, multichap_answer_keys[chunk.chapter_number])
    _merge_answer_key_lines(mcqs, answer_key_lines)

    # Zero-drop guarantee: if Answer Key tables/lines weren't consumed by MCQs here or globally, keep them visible
    if not mcqs and not multichap_answer_keys:
        if answer_key_tables:
            for ak_tbl in answer_key_tables:
                content_blocks.append(
                    ContentBlock(
                        block_type="table",
                        caption="Answer Key",
                        table_data=ak_tbl,
                    )
                )
        elif answer_key_lines:
            for ak_ln in answer_key_lines:
                content_blocks.append(ContentBlock(block_type="body", text=ak_ln))

    h1_titles = [b.text for b in content_blocks if b.block_type == "h1"]
    h2_titles = [b.text for b in content_blocks if b.block_type == "h2"]
    body_texts = [b.text for b in content_blocks if b.block_type == "body"]
    _, fb_sum = _grounded_offline_objectives_and_summary(
        chunk.chapter_title, body_texts, h1_titles, h2_titles
    )

    # Strict Anti-Hallucination Rule: NEVER fabricate Learning Objectives if the source chapter has none.
    obj_gen = False

    sum_gen = False
    if not summary_paragraphs:
        summary_paragraphs = fb_sum
        sum_gen = bool(fb_sum)

    # Ensure the first real section heading in a chapter is always h1 (X.1), never skipping straight to X.2
    for blk in content_blocks:
        if blk.block_type == "h1":
            break
        if blk.block_type in ("h2", "h3", "h4"):
            blk.block_type = "h1"
            break

    normalized_blocks = _apply_hierarchical_numbering(chunk.chapter_number, content_blocks)
    chap_title = collapse_repeated_text(chunk.chapter_title)
    if is_generic_label(chap_title):
        chap_title = f"Chapter {chunk.chapter_number}"

    chap = StructuredChapter(
        chapter_number=chunk.chapter_number,
        chapter_title=chap_title,
        learning_objectives=learning_objectives,
        objectives_generated_by_ai=obj_gen,
        blocks=normalized_blocks,
        summary_paragraphs=summary_paragraphs,
        summary_generated_by_ai=sum_gen,
        review_questions=review_questions,
        mcqs=mcqs,  # NEVER padded with dummy/placeholder MCQs
        questions_generated_by_ai=False,
        completion_banner=f"Hurray! You Have Finished Chapter {chunk.chapter_number}: {chap_title}",
    )
    return chap, multichap_answer_keys


def heuristic_structure_chapter(
    chunk: ChapterRawChunk,
    classifier: Optional[OfflineBlockClassifier] = None,
    doc_median_pt: Optional[float] = None,
) -> StructuredChapter:
    """Structure and enrich one chapter cleanly 100% offline (zero dummy MCQs)."""
    chap, _ = _heuristic_structure_chapter_with_meta(
        chunk,
        classifier=classifier,
        doc_median_pt=doc_median_pt,
    )
    return chap


_BACKMATTER_CHAP_TITLE_RE = re.compile(
    r"^(?:(?:chapter|unit|module|section|appendix)\s*[-–—:.]?\s*[A-Za-z0-9]*\s*[-–—:.]?\s*)?"
    r"(?:answer\s*keys?|answers?(?:\s+to\s+(?:mcqs?|exercises?|review\s+questions?|check\s+your\s+progress))?|"
    r"solutions?(?:\s+to\s+(?:mcqs?|exercises?|problems?))?|"
    r"references?|bibliography|further\s+reading|suggested\s+readings?|works\s+cited)\s*:?$|"
    r"^appendix(?:\s*[-–—:.]?\s*[A-Za-z0-9]{1,4})?(?:\s*[-–—:.]\s*.*)?$",
    re.IGNORECASE,
)


def _merge_backmatter_chunks(chunks: list[ChapterRawChunk]) -> list[ChapterRawChunk]:
    """Attach trailing standalone Answer Key / Answers / Solutions / References / Appendix chunks
    to the previous chapter instead of turning them into a new numbered (and often empty/short) chapter.
    """
    if len(chunks) <= 1:
        return list(chunks)

    from src.extractor import RawBlock

    merged: list[ChapterRawChunk] = []
    for chunk in chunks:
        title_clean = collapse_repeated_text(chunk.chapter_title or "").strip()
        if merged and title_clean and _BACKMATTER_CHAP_TITLE_RE.match(title_clean):
            prev = merged[-1]
            next_id = max((b.block_id for b in prev.blocks), default=0) + 1
            hdr_blk = RawBlock(
                block_id=next_id,
                type="paragraph",
                text=title_clean,
                style_hint=StyleHint(is_bold=True, style_name="Heading 1"),
            )
            merged[-1] = ChapterRawChunk(
                chapter_number=prev.chapter_number,
                chapter_title=prev.chapter_title,
                blocks=list(prev.blocks) + [hdr_blk] + list(chunk.blocks),
            )
        else:
            merged.append(chunk)
    return merged


def structure_document(
    raw_doc: RawDocument,
    subject_title_override: Optional[str] = None,
    cover_image_override: Optional[str] = None,
    model_name: Optional[str] = None,
    use_ai: bool = False,
    progress_callback=None,
) -> StructuredDocument:
    """Structure and enrich an extracted RawDocument chapter-by-chapter 100% offline."""
    del model_name, use_ai  # 100% offline — zero cloud APIs

    effective_chunks = _merge_backmatter_chunks(raw_doc.chapters)
    effective_raw = raw_doc.model_copy(update={"chapters": effective_chunks})

    doc_median_pt = _compute_median_body_pt(effective_raw)
    classifier = get_offline_classifier()
    offline_tag = "aisect-offline-hybrid" if classifier.is_ready else "aisect-offline-rules"

    chapters_out: list[StructuredChapter] = []
    global_answer_keys: dict[int, dict[int, str]] = {}
    total_chapters = len(effective_chunks)

    for idx, chunk in enumerate(effective_chunks, start=1):
        if progress_callback:
            progress_callback(idx, total_chapters, chunk.chapter_title)

        chap, ak_map = _heuristic_structure_chapter_with_meta(
            chunk,
            classifier=classifier,
            doc_median_pt=doc_median_pt,
        )
        chapters_out.append(chap)
        for c_num, q_map in ak_map.items():
            global_answer_keys.setdefault(c_num, {}).update(q_map)

    # Distribute any end-of-book Answer Key answers across all matching chapters
    answer_keys_out: list[dict] = []
    if global_answer_keys:
        for chap in chapters_out:
            if chap.chapter_number in global_answer_keys and chap.mcqs:
                _apply_answers_to_mcqs(chap.mcqs, global_answer_keys[chap.chapter_number])
        for c_num in sorted(global_answer_keys):
            answer_keys_out.append(
                {
                    "chapter_no": c_num,
                    "answers": {f"Q{q}": ans for q, ans in sorted(global_answer_keys[c_num].items())},
                }
            )
    else:
        for chap in chapters_out:
            if chap.mcqs:
                extracted_ans = {f"Q{i}": m.answer for i, m in enumerate(chap.mcqs, start=1) if (m.answer or "").strip()}
                if extracted_ans:
                    answer_keys_out.append(
                        {
                            "chapter_no": chap.chapter_number,
                            "answers": extracted_ans,
                        }
                    )

    raw_subj = (subject_title_override or "").strip() or effective_raw.inferred_subject_title
    subject_title = collapse_repeated_text(raw_subj)
    if is_generic_label(subject_title):
        from src.extractor import _clean_filename_title

        subject_title = _clean_filename_title(effective_raw.source_filename)
    cover_img = cover_image_override or effective_raw.cover_image_path

    structured_doc = StructuredDocument(
        subject_title=subject_title,
        source_filename=effective_raw.source_filename,
        cover_image_path=cover_img,
        chapters=chapters_out,
        answer_keys=answer_keys_out,
        used_ai=False,
        model_name=offline_tag,
    )
    structured_doc.integrity_report = compute_integrity_report(effective_raw, structured_doc)
    return structured_doc
