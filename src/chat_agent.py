"""100% Offline AISECT Copilot: natural-language page/chapter editing on structured JSON.

Zero cloud API calls, zero paid LLM SDKs, zero API keys required.

Flow for every chat message:
  1. resolve_scope()     -> which cover / chapter / page / blocks the user is talking about
                            (uses the real PDF page map, so "Page 4" means page 4 of the preview)
  2. offline_interpret() -> deterministic + extractive rule-based planner supporting:
                            * Heading / block / book palette color changes
                            * Front cover redesigns (classic / premium / modern)
                            * Local extractive shortening, summarizing & bullet formatting
                            * Adding grounded callout / infographic / summary / objectives boxes
                            * Renaming titles, uppercase / title-case / sentence-case conversion,
                              and heading font-size level adjustments
  3. apply_ops()         -> validated, deterministic patch of StructuredDocument
  4. The caller rebuilds DOCX + PDF from JSON (no extraction, no re-structuring)
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Literal, Optional

from pydantic import BaseModel, Field

from src.ai_structurer import ContentBlock, StructuredDocument, _apply_hierarchical_numbering
from src.config import apply_casing, strip_leading_numbering
from src.page_mapper import PageMap
from src.theme import is_valid_hex, normalize_hex

CHAT_MODEL = "aisect-offline-copilot"
TEXT_BLOCK_TYPES = ("h1", "h2", "h3", "h4", "body", "bullet_list", "numbered_list")
HEADING_TYPES = ("h1", "h2", "h3", "h4")
COVER_STYLES = ("classic", "premium", "modern")

COLOR_WORDS: dict[str, str] = {
    "blue": "124395", "neela": "124395", "nila": "124395", "नीला": "124395",
    "navy": "0B2545", "indigo": "283593",
    "orange": "E36C0A", "narangi": "E36C0A", "नारंगी": "E36C0A", "saffron": "E36C0A",
    "red": "C62828", "laal": "C62828", "lal": "C62828", "लाल": "C62828", "crimson": "B71C1C",
    "green": "2E7D32", "hara": "2E7D32", "हरा": "2E7D32", "emerald": "00695C",
    "black": "1D1D1B", "kala": "1D1D1B", "काला": "1D1D1B",
    "gold": "B8860B", "golden": "B8860B", "sunehri": "B8860B", "amber": "D97706",
    "purple": "6A1B9A", "violet": "6A1B9A", "teal": "00796B", "coral": "E8553F",
    "pink": "C2185B", "magenta": "AD1457", "maroon": "800000", "brown": "5D4037",
    "cyan": "00838F", "grey": "616161", "gray": "616161",
}

_FILLER_PHRASES_RE = re.compile(
    r"\b(?:it is important to note that|in order to|as a matter of fact|needless to say|"
    r"it can be observed that|in this chapter we (?:have )?(?:discussed|studied|learned) that|"
    r"basically|essentially|actually|simply put|furthermore|moreover|in addition to this)\b\s*,?\s*",
    re.IGNORECASE,
)


# ---------------------------------------------------------------------------
# Edit Operation Schema (kept 100% compatible with studio workflow)
# ---------------------------------------------------------------------------
class EditOp(BaseModel):
    op: Literal["update_block", "insert_block", "delete_block", "update_chapter", "update_cover", "set_theme"]
    chapter_number: Optional[int] = None
    block_index: Optional[int] = Field(
        default=None,
        description="update/delete: index of the block. insert: new block goes AFTER this index (-1 = start of chapter).",
    )
    block_type: Optional[Literal["h1", "h2", "h3", "h4", "body", "bullet_list", "numbered_list", "callout"]] = None
    text: Optional[str] = None
    caption: Optional[str] = None
    title: Optional[str] = None
    items: Optional[list[str]] = None
    callout_style: Optional[Literal["infographic", "keypoints"]] = None
    text_color: Optional[str] = None
    casing_override: Optional[Literal["upper", "title", "sentence", "preserve"]] = None
    chapter_title: Optional[str] = None
    learning_objectives: Optional[list[str]] = None
    summary_paragraphs: Optional[list[str]] = None
    review_questions: Optional[list[str]] = None
    cover_style: Optional[Literal["classic", "premium", "modern"]] = None
    subject_title: Optional[str] = None
    primary_hex: Optional[str] = None
    secondary_hex: Optional[str] = None


class EditPlan(BaseModel):
    reply: str
    ops: list[EditOp] = Field(default_factory=list)


# ---------------------------------------------------------------------------
# Scope resolution
# ---------------------------------------------------------------------------
@dataclass
class Scope:
    kind: Literal["cover", "chapter", "global"] = "global"
    page: Optional[int] = None
    chapters: list[int] = field(default_factory=list)
    block_indices: dict[int, list[int]] = field(default_factory=dict)
    section: str = ""
    note: str = ""


_PAGE_RE = re.compile(r"(?:\bpage|\bpg\.?|\bp\.|पेज|पृष्ठ)\s*(?:no\.?|number|#)?\s*(\d{1,3})", re.IGNORECASE)
_CH_RE = re.compile(r"(?:\bchapter|\bch\.?|unit|अध्याय)\s*[-:#]?\s*(\d{1,2})", re.IGNORECASE)
_COVER_RE = re.compile(r"front\s*cover|cover\s*page|\bcover\b|title\s*page|मुखपृष्ठ|कवर", re.IGNORECASE)


def has_explicit_target(prompt: str) -> bool:
    """True when the message itself names a page, a chapter or the cover."""
    return bool(_PAGE_RE.search(prompt) or _CH_RE.search(prompt) or _COVER_RE.search(prompt))


def resolve_scope(
    prompt: str,
    structured: StructuredDocument,
    page_map: Optional[PageMap],
    ui_target: str = "auto",
    ui_page: int = 0,
) -> Scope:
    """ui_target: 'auto' | 'cover' | 'chapter:<n>'; ui_page: 0 = not set."""
    chapters_by_no = {c.chapter_number: c for c in structured.chapters}
    page = ui_page if ui_page and ui_page > 0 else None
    if page is None:
        m = _PAGE_RE.search(prompt)
        if m:
            page = int(m.group(1))

    chapter_no: Optional[int] = None
    wants_cover = False
    if ui_target == "cover":
        wants_cover = True
    elif ui_target.startswith("chapter:"):
        chapter_no = int(ui_target.split(":")[1])
    else:
        m = _CH_RE.search(prompt)
        if m and int(m.group(1)) in chapters_by_no:
            chapter_no = int(m.group(1))
        elif _COVER_RE.search(prompt):
            wants_cover = True

    if page is not None and chapter_no is None and not wants_cover:
        info = page_map.get(page) if page_map else None
        if page == 1 or (info and info.kind == "cover"):
            return Scope("cover", page=page, section="cover")
        if info and info.kind == "chapter" and info.chapter_number in chapters_by_no:
            return Scope(
                "chapter",
                page=page,
                chapters=[info.chapter_number],
                block_indices={info.chapter_number: list(info.block_indices)},
                section=info.section,
                note=f"Page {page} is the '{info.section}' page of chapter {info.chapter_number}.",
            )
        if info and info.kind == "toc":
            return Scope("global", page=page, section="toc", note=f"Page {page} is the Table of Contents.")
        return Scope("global", page=page, note=f"Could not map page {page} to a chapter.")

    if wants_cover:
        return Scope("cover", page=1, section="cover")

    if chapter_no is not None:
        idx: list[int] = []
        sec = ""
        if page_map and page:
            info = page_map.get(page)
            if info and info.chapter_number == chapter_no:
                idx = list(info.block_indices)
                sec = info.section
        elif page_map and re.search(r"opening|first page|shuru|pehle page|start", prompt, re.IGNORECASE):
            first = page_map.first_content_page(chapter_no)
            info = page_map.get(first) if first else None
            if info:
                page = first
                idx = list(info.block_indices)
                sec = info.section
        return Scope("chapter", page=page, chapters=[chapter_no], block_indices={chapter_no: idx}, section=sec)

    # Fallback: if there's only one chapter or no page_map, allow chapter-level inference if needed
    return Scope("global", page=page)


# ---------------------------------------------------------------------------
# Applying operations deterministically
# ---------------------------------------------------------------------------
def _clean_color(value: Optional[str]) -> tuple[bool, Optional[str]]:
    if value is None:
        return False, None
    v = value.strip()
    if v.lower() in ("none", "clear", "default", "reset", ""):
        return True, None
    if is_valid_hex(v):
        return True, normalize_hex(v, "000000")
    word = COLOR_WORDS.get(v.lower())
    return (True, word) if word else (False, None)


def apply_ops(structured: StructuredDocument, ops: list[EditOp]) -> tuple[StructuredDocument, list[str]]:
    """Apply validated operations to a deep copy. Returns (new_doc, human-readable change log)."""
    doc = structured.model_copy(deep=True)
    log: list[str] = []
    touched: set[int] = set()
    deletes = 0

    def chapter(no: Optional[int]):
        return next((c for c in doc.chapters if c.chapter_number == no), None) if no is not None else None

    for op in ops:
        try:
            if op.op == "update_cover":
                if op.cover_style in COVER_STYLES:
                    doc.cover_style = op.cover_style
                    log.append(f"Cover redesigned in '{op.cover_style}' style")
                if op.subject_title and op.subject_title.strip():
                    doc.subject_title = op.subject_title.strip()
                    log.append("Subject title updated")

            elif op.op == "set_theme":
                p = normalize_hex(op.primary_hex, "") if is_valid_hex(op.primary_hex) else None
                s = normalize_hex(op.secondary_hex, "") if is_valid_hex(op.secondary_hex) else None
                if p:
                    doc.theme_primary = p
                if s:
                    doc.theme_secondary = s
                if p or s:
                    log.append("Book colour palette updated")

            elif op.op == "update_chapter":
                ch = chapter(op.chapter_number)
                if ch is None:
                    continue
                if op.chapter_title and op.chapter_title.strip():
                    ch.chapter_title = op.chapter_title.strip()
                    ch.completion_banner = f"Hurray! You Have Finished Chapter {ch.chapter_number}: {ch.chapter_title}"
                    log.append(f"Chapter {ch.chapter_number}: title updated")
                if op.learning_objectives:
                    ch.learning_objectives = [x.strip() for x in op.learning_objectives if x.strip()]
                    log.append(f"Chapter {ch.chapter_number}: learning objectives updated")
                if op.summary_paragraphs:
                    ch.summary_paragraphs = [x.strip() for x in op.summary_paragraphs if x.strip()]
                    log.append(f"Chapter {ch.chapter_number}: summary updated")
                if op.review_questions:
                    ch.review_questions = [x.strip() for x in op.review_questions if x.strip()]
                    log.append(f"Chapter {ch.chapter_number}: review questions updated")

            elif op.op == "update_block":
                ch = chapter(op.chapter_number)
                if ch is None or op.block_index is None or not (0 <= op.block_index < len(ch.blocks)):
                    continue
                blk = ch.blocks[op.block_index]
                changed = False
                if blk.block_type in TEXT_BLOCK_TYPES or blk.block_type == "callout":
                    if op.text is not None and blk.block_type != "callout":
                        blk.text = op.text.strip()
                        changed = True
                    if op.block_type and op.block_type in TEXT_BLOCK_TYPES and blk.block_type in TEXT_BLOCK_TYPES:
                        blk.block_type = op.block_type  # type: ignore[assignment]
                        changed = True
                if blk.block_type == "callout":
                    if op.title:
                        blk.title = op.title.strip()
                        changed = True
                    if op.items:
                        blk.items = [x.strip() for x in op.items if x.strip()]
                        changed = True
                    if op.callout_style:
                        blk.callout_style = op.callout_style
                        changed = True
                if op.caption and blk.block_type in ("image", "table"):
                    blk.caption = op.caption.strip()
                    changed = True
                if op.text_color is not None:
                    ok, col = _clean_color(op.text_color)
                    if ok:
                        blk.text_color = col
                        changed = True
                if op.casing_override is not None:
                    blk.casing_override = op.casing_override
                    changed = True
                if changed:
                    touched.add(ch.chapter_number)
                    log.append(f"Chapter {ch.chapter_number}, block {op.block_index} ({blk.block_type}) updated")

            elif op.op == "insert_block":
                ch = chapter(op.chapter_number)
                if ch is None:
                    continue
                btype = op.block_type or "body"
                pos = (op.block_index if op.block_index is not None else -1) + 1
                pos = max(0, min(pos, len(ch.blocks)))
                if btype == "callout":
                    items = [x.strip() for x in (op.items or []) if x.strip()]
                    if not items:
                        continue
                    new = ContentBlock(
                        block_type="callout",
                        title=(op.title or "Key Concepts").strip(),
                        text=(op.text or "").strip(),
                        items=items,
                        callout_style=op.callout_style or "infographic",
                    )
                else:
                    if not (op.text and op.text.strip()):
                        continue
                    new = ContentBlock(block_type=btype, text=op.text.strip())  # type: ignore[arg-type]
                ok, col = _clean_color(op.text_color)
                if ok:
                    new.text_color = col
                ch.blocks.insert(pos, new)
                touched.add(ch.chapter_number)
                log.append(f"Chapter {ch.chapter_number}: inserted {btype} block at position {pos}")

            elif op.op == "delete_block":
                ch = chapter(op.chapter_number)
                if ch is None or op.block_index is None or not (0 <= op.block_index < len(ch.blocks)) or deletes >= 8:
                    continue
                removed = ch.blocks.pop(op.block_index)
                deletes += 1
                touched.add(ch.chapter_number)
                log.append(f"Chapter {ch.chapter_number}: removed {removed.block_type} block {op.block_index}")
        except Exception as exc:
            log.append(f"Skipped an invalid operation ({op.op}): {exc}")

    for ch in doc.chapters:
        if ch.chapter_number in touched:
            ch.blocks = _apply_hierarchical_numbering(ch.chapter_number, ch.blocks)
    return doc, log


# ---------------------------------------------------------------------------
# Local Extractive & Formatting Helpers
# ---------------------------------------------------------------------------
def _find_colors(prompt: str) -> list[str]:
    """Extract ordered unique hex colors mentioned via #RRGGBB or color words."""
    found: list[str] = []
    for m in re.finditer(r"#?\b([0-9A-Fa-f]{6})\b", prompt):
        hx = m.group(1).upper()
        if is_valid_hex(hx) and hx not in found:
            found.append(hx)
    low = prompt.lower()
    word_hits: list[tuple[int, str]] = []
    for word, hex_ in COLOR_WORDS.items():
        for m in re.finditer(rf"(?<!\w){re.escape(word)}(?!\w)", low):
            word_hits.append((m.start(), hex_))
    word_hits.sort(key=lambda t: t[0])
    for _, hx in word_hits:
        if hx not in found:
            found.append(hx)
    return found


def _tighten_text(text: str, max_sentences: int = 2) -> str:
    """Extractive local cleanup: strip filler phrases and keep the sharpest sentences."""
    cleaned = _FILLER_PHRASES_RE.sub("", text).strip()
    cleaned = re.sub(r"\s+", " ", cleaned)
    if cleaned and cleaned[0].islower():
        cleaned = cleaned[0].upper() + cleaned[1:]
    sents = [s.strip() for s in re.split(r"(?<=[.!?])\s+", cleaned) if len(s.strip()) > 12]
    if not sents:
        return cleaned
    if len(sents) <= max_sentences:
        return " ".join(sents)
    # Score sentences by informative word density (longer non-stop words)
    scored = []
    for idx, s in enumerate(sents):
        content_words = [w for w in re.findall(r"[A-Za-z]+", s) if len(w) >= 5]
        bonus = 1.15 if idx == 0 else 1.0
        scored.append((len(content_words) * bonus, idx, s))
    scored.sort(key=lambda x: x[0], reverse=True)
    keep_idx = sorted(x[1] for x in scored[:max_sentences])
    return " ".join(sents[i] for i in keep_idx)


def _derive_callout_items(ch, focus_indices: list[int], max_items: int = 4) -> tuple[str, list[str]]:
    """Derive grounded callout title and 3-5 short items purely from targeted chapter/page blocks."""
    blocks = ch.blocks
    idxs = [i for i in focus_indices if 0 <= i < len(blocks)] or list(range(len(blocks)))
    headings: list[str] = []
    bullets: list[str] = []
    sentences: list[str] = []

    for i in idxs:
        blk = blocks[i]
        if blk.block_type in HEADING_TYPES and blk.text.strip():
            _, core = strip_leading_numbering(blk.text)
            headings.append(core or blk.text.strip())
        elif blk.block_type in ("bullet_list", "numbered_list") and blk.text.strip():
            bullets.append(blk.text.strip())
        elif blk.block_type == "body" and blk.text.strip():
            for s in re.split(r"(?<=[.!?])\s+", blk.text.strip()):
                if 25 <= len(s) <= 130:
                    sentences.append(s)

    title = headings[0] if headings else ch.chapter_title
    pool = bullets if len(bullets) >= 3 else (headings[1:] + bullets + sentences)
    if not pool:
        pool = [strip_leading_numbering(b.text)[1] or b.text for b in blocks if b.block_type in HEADING_TYPES]
    if not pool:
        pool = ch.learning_objectives or [ch.chapter_title]

    items: list[str] = []
    seen = set()
    for raw_item in pool:
        short = _tighten_text(raw_item, max_sentences=1)
        words = short.split()
        if len(words) > 14:
            short = " ".join(words[:14]).rstrip(",;:") + "..."
        key = short.lower()
        if short and key not in seen:
            seen.add(key)
            items.append(short)
        if len(items) >= max_items:
            break

    return title[:65], items


# ---------------------------------------------------------------------------
# 100% Offline Copilot Rule-Based Interpreter
# ---------------------------------------------------------------------------
def offline_interpret(prompt: str, structured: StructuredDocument, scope: Scope) -> EditPlan:
    low = prompt.lower().strip()
    ops: list[EditOp] = []
    replies: list[str] = []

    # Resolve effective chapter target (single-chapter books can default cleanly if global)
    target_chapters = list(scope.chapters)
    if not target_chapters and len(structured.chapters) == 1 and scope.kind == "global":
        target_chapters = [structured.chapters[0].chapter_number]

    # 1. Cover redesign / enhance
    if (scope.kind == "cover" or _COVER_RE.search(prompt)) and re.search(
        r"enhance|redesign|style|new|modern|premium|classic|change|better|improve|upgrade|karo|banao",
        low,
    ):
        if re.search(r"modern|clean|minimal", low):
            style = "modern"
        elif re.search(r"premium|luxury|executive|dark|enhance|upgrade|better", low):
            style = "premium" if structured.cover_style != "premium" else "modern"
        elif re.search(r"classic|original|default", low):
            style = "classic"
        else:
            order = list(COVER_STYLES)
            style = order[(order.index(structured.cover_style) + 1) % len(order)] if structured.cover_style in order else "premium"
        ops.append(EditOp(op="update_cover", cover_style=style))
        replies.append(f"Redesigned the front cover in the '{style}' style.")

    # 2. Rename / update subject, chapter, or heading title
    rename_m = re.search(
        r"(?:rename|change|set|update)\s+(?:(?:the\s+)?(?:subject|book|cover|chapter\s*\d*|unit\s*\d*|page\s*\d*|section|heading)\s*)?(?:title|name)?\s+(?:to|as|=|:)\s*[\"']?(.+?)[\"']?\s*$",
        prompt,
        re.IGNORECASE,
    )
    if rename_m:
        new_title = rename_m.group(1).strip().rstrip(".")
        if new_title:
            if scope.kind == "cover" or re.search(r"\bsubject\b|\bbook\b|\bcover\b", low):
                ops.append(EditOp(op="update_cover", subject_title=new_title))
                replies.append(f"Updated subject title to '{new_title}'.")
            elif target_chapters:
                ch_no = target_chapters[0]
                ch = next(c for c in structured.chapters if c.chapter_number == ch_no)
                idxs = scope.block_indices.get(ch_no) or []
                h_idx = next((i for i in idxs if 0 <= i < len(ch.blocks) and ch.blocks[i].block_type in HEADING_TYPES), None)
                if h_idx is not None and not re.search(r"\bchapter\b", low):
                    ops.append(EditOp(op="update_block", chapter_number=ch_no, block_index=h_idx, text=new_title))
                    replies.append(f"Renamed heading on page {scope.page or '?'} to '{new_title}'.")
                else:
                    ops.append(EditOp(op="update_chapter", chapter_number=ch_no, chapter_title=new_title))
                    replies.append(f"Renamed Chapter {ch_no} to '{new_title}'.")

    # 3. Color changes (whole book palette vs page/chapter headings/text)
    colors = _find_colors(prompt)
    wants_reset_color = bool(re.search(r"(?:reset|clear|default)\s+(?:heading\s+)?colou?r", low))
    if colors or wants_reset_color:
        is_global_theme = bool(re.search(r"whole\s*book|entire\s*book|full\s*book|\btheme\b|\bpalette\b", low))
        if is_global_theme and colors:
            p_hex = colors[0]
            s_hex = colors[1] if len(colors) > 1 else None
            ops.append(EditOp(op="set_theme", primary_hex=p_hex, secondary_hex=s_hex))
            msg = f"Updated the book palette primary colour to #{p_hex}"
            if s_hex:
                msg += f" and secondary to #{s_hex}"
            replies.append(msg + ".")
        elif target_chapters:
            chosen_color = "none" if wants_reset_color else colors[0]
            targets_body = bool(re.search(r"\bbody\b|\btext\b|\bparagraph", low)) and not re.search(
                r"heading|title|shirshak|sheershak|h1|h2|h3|h4", low
            )
            specific_lvl = None
            for lvl in HEADING_TYPES:
                if re.search(rf"\b{lvl}\b", low):
                    specific_lvl = lvl
                    break

            changed_cnt = 0
            for num in target_chapters:
                ch = next(c for c in structured.chapters if c.chapter_number == num)
                idxs = scope.block_indices.get(num) or list(range(len(ch.blocks)))
                allowed = (
                    ("body",)
                    if targets_body
                    else ((specific_lvl,) if specific_lvl else HEADING_TYPES)
                )
                matched = [i for i in idxs if 0 <= i < len(ch.blocks) and ch.blocks[i].block_type in allowed]
                # If a page has no headings (e.g., continuation page) and user said "make page 4 orange",
                # fallback to headings in that chapter if "heading" was requested, else color blocks on that page.
                if not matched and not targets_body and scope.block_indices.get(num):
                    matched = [i for i in idxs if 0 <= i < len(ch.blocks) and ch.blocks[i].block_type in TEXT_BLOCK_TYPES]
                for i in matched:
                    ops.append(EditOp(op="update_block", chapter_number=num, block_index=i, text_color=chosen_color))
                    changed_cnt += 1
            if changed_cnt:
                lbl = "default" if chosen_color == "none" else f"#{chosen_color}"
                replies.append(f"Updated {changed_cnt} block(s) to {lbl}.")

    # 4. Casing conversion (uppercase / title case / sentence case)
    casing_mode: Optional[str] = None
    if re.search(r"upper\s*case|all\s*caps|capital\s*(?:karo|letter)", low):
        casing_mode = "upper"
    elif re.search(r"title\s*case", low):
        casing_mode = "title"
    elif re.search(r"sentence\s*case", low):
        casing_mode = "sentence"

    if casing_mode and target_chapters:
        changed_cnt = 0
        for num in target_chapters:
            ch = next(c for c in structured.chapters if c.chapter_number == num)
            idxs = scope.block_indices.get(num) or list(range(len(ch.blocks)))
            for i in idxs:
                if 0 <= i < len(ch.blocks) and ch.blocks[i].block_type in HEADING_TYPES:
                    num_prefix, core = strip_leading_numbering(ch.blocks[i].text)
                    cased = apply_casing(core or ch.blocks[i].text, casing_mode)
                    new_txt = f"{num_prefix} {cased}".strip() if num_prefix else cased
                    ops.append(
                        EditOp(
                            op="update_block",
                            chapter_number=num,
                            block_index=i,
                            text=new_txt,
                            casing_override=casing_mode,  # type: ignore[arg-type]
                        )
                    )
                    changed_cnt += 1
        if changed_cnt:
            replies.append(f"Converted {changed_cnt} heading(s) to {casing_mode} case.")

    # 5. Font-size tweaks (promote / demote heading hierarchy levels)
    wants_bigger = bool(re.search(r"(?:increase|bigger|larger|bada|badha).*(?:font|size|heading)", low)) or bool(
        re.search(r"(?:font|size|heading).*(?:increase|bigger|larger|bada|badha)", low)
    )
    wants_smaller = bool(re.search(r"(?:decrease|smaller|reduce|chota|chhota|kam).*(?:font|size|heading)", low)) or bool(
        re.search(r"(?:font|size|heading).*(?:decrease|smaller|reduce|chota|chhota|kam)", low)
    )
    if (wants_bigger or wants_smaller) and target_chapters:
        up_map = {"h4": "h3", "h3": "h2", "h2": "h1"}
        dn_map = {"h1": "h2", "h2": "h3", "h3": "h4"}
        tmap = up_map if wants_bigger else dn_map
        changed_cnt = 0
        for num in target_chapters:
            ch = next(c for c in structured.chapters if c.chapter_number == num)
            idxs = scope.block_indices.get(num) or list(range(len(ch.blocks)))
            for i in idxs:
                if 0 <= i < len(ch.blocks) and ch.blocks[i].block_type in tmap:
                    ops.append(
                        EditOp(
                            op="update_block",
                            chapter_number=num,
                            block_index=i,
                            block_type=tmap[ch.blocks[i].block_type],  # type: ignore[arg-type]
                        )
                    )
                    changed_cnt += 1
        if changed_cnt:
            dir_lbl = "larger" if wants_bigger else "smaller"
            replies.append(f"Adjusted {changed_cnt} heading(s) one size tier {dir_lbl}.")

    # 6. Add callout / infographic / diagram / summary / learning objectives box
    wants_callout = bool(
        re.search(r"(?:add|insert|create|banao|lagao).*(?:callout|infographic|diagram|key\s*points?|summary\s*box|box)", low)
    )
    wants_objectives = bool(
        re.search(r"(?:add|insert|update|refresh).*(?:learning\s*objectives?|objectives?)", low)
    )
    if wants_objectives and target_chapters:
        num = target_chapters[0]
        ch = next(c for c in structured.chapters if c.chapter_number == num)
        h_topics = [strip_leading_numbering(b.text)[1] or b.text for b in ch.blocks if b.block_type in ("h1", "h2")]
        new_objs = [
            f"Explain the fundamental concepts of {ch.chapter_title}.",
            *(f"Analyze key aspects of {t}." for t in h_topics[:3]),
            f"Apply knowledge from Chapter {num} to practical situations.",
        ][:5]
        ops.append(EditOp(op="update_chapter", chapter_number=num, learning_objectives=new_objs))
        replies.append(f"Updated Chapter {num} learning objectives ({len(new_objs)} items).")

    elif wants_callout and target_chapters:
        num = target_chapters[0]
        ch = next(c for c in structured.chapters if c.chapter_number == num)
        idxs = scope.block_indices.get(num) or []
        style = "infographic" if re.search(r"infographic|diagram|steps|flow|visual", low) else "keypoints"
        box_title, items = _derive_callout_items(ch, idxs, max_items=4)
        if style == "keypoints" and "summary" in low:
            box_title = f"Quick Summary: {box_title}"
        insert_after = (idxs[0] - 1) if idxs else -1
        ops.append(
            EditOp(
                op="insert_block",
                chapter_number=num,
                block_index=insert_after,
                block_type="callout",
                title=box_title,
                items=items,
                callout_style=style,
            )
        )
        replies.append(f"Added a '{style}' box ('{box_title}') with {len(items)} points in Chapter {num}.")

    # 7. Shorten / summarize / format bullet points locally
    wants_shorten = bool(re.search(r"shorten|short\s*karo|concise|tighten|trim|compress|chota\s*karo|chhota\s*karo", low))
    wants_summarize = bool(re.search(r"summarize|summarise|summary\s*(?:banao|do|add|create)", low))
    wants_bullets = bool(re.search(r"bullet|bullets|bullet\s*points|format\s*points|convert\s*to\s*list", low))

    if (wants_shorten or wants_summarize or wants_bullets) and not wants_callout and target_chapters:
        num = target_chapters[0]
        ch = next(c for c in structured.chapters if c.chapter_number == num)
        idxs = scope.block_indices.get(num) or []

        if ("summary" in low or scope.section == "summary") and (wants_shorten or wants_summarize):
            base_paras = ch.summary_paragraphs or [b.text for b in ch.blocks if b.block_type == "body"][:3]
            short_paras = [_tighten_text(p, max_sentences=2) for p in base_paras if p.strip()][:2]
            if short_paras:
                ops.append(EditOp(op="update_chapter", chapter_number=num, summary_paragraphs=short_paras))
                replies.append(f"Shortened Chapter {num} summary into {len(short_paras)} concise paragraph(s).")

        elif wants_bullets and idxs:
            converted = 0
            for i in idxs:
                if not (0 <= i < len(ch.blocks)):
                    continue
                blk = ch.blocks[i]
                if blk.block_type in ("bullet_list", "numbered_list"):
                    tight = _tighten_text(blk.text, max_sentences=1)
                    if tight != blk.text:
                        ops.append(EditOp(op="update_block", chapter_number=num, block_index=i, text=tight))
                        converted += 1
                elif blk.block_type == "body" and converted < 6:
                    sents = [s.strip() for s in re.split(r"(?<=[.!?])\s+", blk.text.strip()) if len(s.strip()) > 15]
                    if len(sents) == 1:
                        ops.append(
                            EditOp(
                                op="update_block",
                                chapter_number=num,
                                block_index=i,
                                block_type="bullet_list",
                                text=_tighten_text(sents[0], max_sentences=1),
                            )
                        )
                        converted += 1
                    elif len(sents) >= 2:
                        # Convert first sentence in-place, insert up to 3 remaining sentences as bullets
                        ops.append(
                            EditOp(
                                op="update_block",
                                chapter_number=num,
                                block_index=i,
                                block_type="bullet_list",
                                text=_tighten_text(sents[0], max_sentences=1),
                            )
                        )
                        for offset, extra_s in enumerate(sents[1:4]):
                            ops.append(
                                EditOp(
                                    op="insert_block",
                                    chapter_number=num,
                                    block_index=i + offset,
                                    block_type="bullet_list",
                                    text=_tighten_text(extra_s, max_sentences=1),
                                )
                            )
                        converted += 1
                        break  # keep block indices deterministic
            if converted:
                replies.append(f"Formatted {converted} block(s) into concise bullet points.")

        elif wants_summarize and not wants_shorten:
            box_title, items = _derive_callout_items(ch, idxs, max_items=4)
            insert_after = (idxs[0] - 1) if idxs else -1
            ops.append(
                EditOp(
                    op="insert_block",
                    chapter_number=num,
                    block_index=insert_after,
                    block_type="callout",
                    title=f"Page Summary: {box_title}",
                    items=items,
                    callout_style="keypoints",
                )
            )
            replies.append(f"Added an extractive summary box for '{box_title}' ({len(items)} key points).")

        elif wants_shorten:
            # Shorten focus body/list blocks on the targeted page
            shortened = 0
            scan = idxs or list(range(min(len(ch.blocks), 10)))
            for i in scan:
                if 0 <= i < len(ch.blocks) and ch.blocks[i].block_type in ("body", "bullet_list", "numbered_list"):
                    orig = ch.blocks[i].text
                    tight = _tighten_text(orig, max_sentences=2 if ch.blocks[i].block_type == "body" else 1)
                    if tight and len(tight) < len(orig):
                        ops.append(EditOp(op="update_block", chapter_number=num, block_index=i, text=tight))
                        shortened += 1
            if shortened:
                replies.append(f"Tightened {shortened} paragraph/bullet block(s) by removing filler phrases.")

    if not ops and not replies:
        replies.append(
            "Offline Copilot ready! Try commands like: "
            "'Page 4 heading color blue karo', 'Enhance front cover', 'Shorten summary', "
            "'Add infographic box on Chapter 1', 'Format bullets on this page', "
            "'Uppercase headings', or 'Rename Chapter 1 to New Title'."
        )

    return EditPlan(reply=" ".join(replies), ops=ops)


# ---------------------------------------------------------------------------
# Orchestration entrypoint (100% offline)
# ---------------------------------------------------------------------------
@dataclass
class ChatResult:
    reply: str
    structured: StructuredDocument
    changed: bool
    changes: list[str]
    focus_page: Optional[int]
    used_ai: bool


def run_chat_edit(
    prompt: str,
    structured: StructuredDocument,
    history: list[dict],
    page_map: Optional[PageMap],
    ui_target: str = "auto",
    ui_page: int = 0,
    use_ai: bool = False,
    model: str = CHAT_MODEL,
) -> ChatResult:
    """Execute a natural-language page/chapter edit 100% offline."""
    del history, use_ai, model  # Cloud API completely removed
    scope = resolve_scope(prompt, structured, page_map, ui_target, ui_page)
    plan = offline_interpret(prompt, structured, scope)

    new_doc, log = apply_ops(structured, plan.ops)
    changed = bool(log)
    if plan.ops and not changed:
        plan.reply += " (Could not apply that change safely — please specify the page or chapter number.)"

    focus = scope.page
    if scope.kind == "cover":
        focus = 1
    return ChatResult(plan.reply, new_doc if changed else structured, changed, log, focus, False)
