"""AISECT Copilot: natural-language page/chapter editing on top of the structured JSON.

Flow for every chat message:
  1. resolve_scope()  -> which cover / chapter / page / blocks the user is talking about
                         (uses the real PDF page map, so "Page 4" means page 4 of the preview)
  2. build_context()  -> ONLY that slice of the structured JSON (never the whole book)
  3. Gemini (gemini-2.5-flash, Pydantic structured output) returns a small list of EDIT OPERATIONS,
     not rewritten chapters -> author text stays verbatim unless the user asked to change it
  4. apply_ops()      -> validated, deterministic patch of StructuredDocument
  5. the caller rebuilds DOCX + PDF from JSON (no extraction, no re-structuring)

Without an API key a small offline interpreter still handles heading colours and cover redesigns.
"""

from __future__ import annotations

import json
import re
import time
from dataclasses import dataclass, field
from typing import Literal, Optional

from dotenv import load_dotenv
from pydantic import BaseModel, Field

from src.ai_structurer import ContentBlock, StructuredDocument, _apply_hierarchical_numbering, _get_api_key
from src.config import PROJECT_ROOT
from src.page_mapper import PageMap
from src.theme import is_valid_hex, normalize_hex

# Auto-load GEMINI_API_KEY from <project>/.env (and any .env found from the working dir) so Copilot never
# silently falls back to offline mode when a valid key is configured.
load_dotenv(PROJECT_ROOT / ".env")
load_dotenv()

CHAT_MODEL = "gemini-2.5-flash"
TEXT_BLOCK_TYPES = ("h1", "h2", "h3", "h4", "body", "bullet_list", "numbered_list")
HEADING_TYPES = ("h1", "h2", "h3", "h4")
COVER_STYLES = ("classic", "premium", "modern")

COLOR_WORDS: dict[str, str] = {
    "blue": "124395", "neela": "124395", "nila": "124395", "नीला": "124395",
    "navy": "0B2545", "orange": "E36C0A", "narangi": "E36C0A", "नारंगी": "E36C0A",
    "red": "C62828", "laal": "C62828", "lal": "C62828", "लाल": "C62828",
    "green": "2E7D32", "hara": "2E7D32", "हरा": "2E7D32",
    "black": "1D1D1B", "kala": "1D1D1B", "काला": "1D1D1B",
    "gold": "B8860B", "golden": "B8860B", "sunehri": "B8860B",
    "purple": "6A1B9A", "violet": "6A1B9A", "teal": "00796B", "coral": "E8553F",
    "pink": "C2185B", "grey": "616161", "gray": "616161",
}


# ---------------------------------------------------------------------------
# Gemini structured-output schema
# ---------------------------------------------------------------------------
class EditOp(BaseModel):
    op: Literal["update_block", "insert_block", "delete_block", "update_chapter", "update_cover", "set_theme"]
    chapter_number: Optional[int] = None
    block_index: Optional[int] = Field(
        default=None,
        description="update/delete: index of the block. insert: new block goes AFTER this index (-1 = very start of chapter).",
    )
    block_type: Optional[Literal["h1", "h2", "h3", "h4", "body", "bullet_list", "numbered_list", "callout"]] = None
    text: Optional[str] = None
    caption: Optional[str] = None
    title: Optional[str] = Field(default=None, description="callout box title")
    items: Optional[list[str]] = Field(default=None, description="callout steps / key points (3-5 short items)")
    callout_style: Optional[Literal["infographic", "keypoints"]] = None
    text_color: Optional[str] = Field(default=None, description="6-digit hex WITHOUT '#', or 'none' to clear")
    chapter_title: Optional[str] = None
    learning_objectives: Optional[list[str]] = None
    summary_paragraphs: Optional[list[str]] = None
    review_questions: Optional[list[str]] = None
    cover_style: Optional[Literal["classic", "premium", "modern"]] = None
    subject_title: Optional[str] = None
    primary_hex: Optional[str] = None
    secondary_hex: Optional[str] = None


class EditPlan(BaseModel):
    reply: str = Field(description="1-3 sentence reply in the SAME language/style as the user (Hinglish allowed).")
    ops: list[EditOp] = Field(default_factory=list)


_SYSTEM_PROMPT = """You are AISECT Copilot, an editing assistant inside the AISECT Learn Flip-Book Studio.
You receive ONE slice of a book's structured JSON (the targeted cover / chapter / page) and a user instruction.
Return a short reply and a list of EDIT OPERATIONS. Rules:

1. Only change what the user asked for. Never invent facts; for body text keep every factual statement of the author.
2. Block indices refer to the 'i' numbers in the provided JSON ('focus_blocks' / 'outline').
3. Operations:
   - update_block: chapter_number + block_index, plus any of text, block_type, caption, title, items, callout_style, text_color.
   - insert_block: chapter_number + block_index (insert AFTER it; -1 = start of the chapter) + block_type + fields.
       For an infographic / diagram box use block_type="callout", callout_style="infographic", a short title and 3-5 items
       (each <= 14 words) derived ONLY from the chapter content shown. For a highlighted key-points panel use callout_style="keypoints".
   - delete_block: chapter_number + block_index (only if the user clearly asks to remove something).
   - update_chapter: chapter_number + any of chapter_title, learning_objectives, summary_paragraphs, review_questions (send the FULL new list).
   - update_cover: cover_style one of classic | premium | modern (premium = dark executive gradient, modern = clean light canvas with bold
       colour block) and/or subject_title. Use premium or modern when the user asks for a more premium / modern / redesigned cover.
   - set_theme: primary_hex / secondary_hex (6-digit hex, no '#') to recolour the WHOLE book.
4. Colours: use 6-digit hex without '#'. blue=124395, navy=0B2545, orange=E36C0A, red=C62828, green=2E7D32, black=1D1D1B, gold=B8860B,
   purple=6A1B9A, teal=00796B, coral=E8553F. "Heading colour" means set text_color on EVERY heading block (h1-h4) in the targeted slice.
5. If the request is ambiguous or needs a target you were not given (no page/chapter/cover), return ops=[] and ask ONE short question.
6. Shortening ("summary points short karo") = rewrite via update_chapter.summary_paragraphs, keeping all key facts.
7. Reply in the user's language (English / Hindi / Hinglish), concise and friendly. Say what you changed.
"""


# ---------------------------------------------------------------------------
# Scope resolution + context building
# ---------------------------------------------------------------------------
@dataclass
class Scope:
    kind: Literal["cover", "chapter", "global"] = "global"
    page: Optional[int] = None
    chapters: list[int] = field(default_factory=list)
    block_indices: dict[int, list[int]] = field(default_factory=dict)
    note: str = ""


_PAGE_RE = re.compile(r"(?:\bpage|\bpg\.?|\bp\.|पेज|पृष्ठ)\s*(?:no\.?|number|#)?\s*(\d{1,3})", re.IGNORECASE)
_CH_RE = re.compile(r"(?:\bchapter|\bch\.?|अध्याय)\s*[-:#]?\s*(\d{1,2})", re.IGNORECASE)
_COVER_RE = re.compile(r"front\s*cover|cover\s*page|\bcover\b|title\s*page|मुखपृष्ठ|कवर", re.IGNORECASE)


def has_explicit_target(prompt: str) -> bool:
    """True when the message itself names a page, a chapter or the cover (so it overrides the open page)."""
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

    # An explicit page wins over everything except an explicit UI chapter
    if page is not None and chapter_no is None and not wants_cover:
        info = page_map.get(page) if page_map else None
        if page == 1 or (info and info.kind == "cover"):
            return Scope("cover", page=page)
        if info and info.kind == "chapter" and info.chapter_number in chapters_by_no:
            return Scope(
                "chapter", page=page, chapters=[info.chapter_number],
                block_indices={info.chapter_number: list(info.block_indices)},
                note=f"Page {page} is the '{info.section}' page of chapter {info.chapter_number}.",
            )
        if info and info.kind == "toc":
            return Scope("global", page=page, note=f"Page {page} is the Table of Contents (auto-generated from chapter headings).")
        return Scope("global", page=page, note=f"Could not map page {page} to a chapter.")

    if wants_cover:
        return Scope("cover", page=1)

    if chapter_no is not None:
        idx: list[int] = []
        if page_map and page:
            info = page_map.get(page)
            if info and info.chapter_number == chapter_no:
                idx = list(info.block_indices)
        elif page_map and re.search(r"opening|first page|shuru|pehle page|start", prompt, re.IGNORECASE):
            first = page_map.first_content_page(chapter_no)
            info = page_map.get(first) if first else None
            if info:
                page = first
                idx = list(info.block_indices)
        return Scope("chapter", page=page, chapters=[chapter_no], block_indices={chapter_no: idx})

    return Scope("global", page=page)


def _block_dict(i: int, b: ContentBlock, max_chars: int = 700) -> dict:
    d: dict = {"i": i, "type": b.block_type}
    if b.text:
        d["text"] = b.text[:max_chars]
    if b.caption:
        d["caption"] = b.caption
    if b.title:
        d["title"] = b.title
    if b.items:
        d["items"] = b.items
    if b.callout_style:
        d["callout_style"] = b.callout_style
    if b.text_color:
        d["text_color"] = b.text_color
    if b.block_type == "table" and b.table_data:
        d["rows"] = len(b.table_data)
    if b.block_type == "image":
        d["low_res"] = b.is_low_res
    return d


def build_context(structured: StructuredDocument, scope: Scope) -> dict:
    """Only the targeted slice of the structured JSON is ever sent to Gemini."""
    ctx: dict = {
        "subject_title": structured.subject_title,
        "cover_style": structured.cover_style,
        "theme": {"primary": structured.theme_primary or "E36C0A", "secondary": structured.theme_secondary or "124395"},
        "target": {"kind": scope.kind, "page": scope.page, "note": scope.note},
    }
    if scope.kind == "cover":
        return ctx
    if scope.kind == "global":
        ctx["chapters_overview"] = [{"chapter_number": c.chapter_number, "chapter_title": c.chapter_title} for c in structured.chapters]
        return ctx

    chapters_ctx = []
    for num in scope.chapters:
        ch = next((c for c in structured.chapters if c.chapter_number == num), None)
        if ch is None:
            continue
        focus_idx = scope.block_indices.get(num) or []
        if not focus_idx:
            focus_idx = list(range(min(len(ch.blocks), 25)))
        chapters_ctx.append({
            "chapter_number": ch.chapter_number,
            "chapter_title": ch.chapter_title,
            "learning_objectives": ch.learning_objectives,
            "summary_paragraphs": ch.summary_paragraphs,
            "review_questions": ch.review_questions,
            "outline": [{"i": i, "t": b.block_type, "s": (b.text or b.caption or b.title or "")[:60]} for i, b in enumerate(ch.blocks)],
            "focus_blocks": [_block_dict(i, ch.blocks[i]) for i in focus_idx[:40] if 0 <= i < len(ch.blocks)],
        })
    ctx["chapters"] = chapters_ctx
    return ctx


# ---------------------------------------------------------------------------
# Applying operations
# ---------------------------------------------------------------------------
def _clean_color(value: Optional[str]) -> tuple[bool, Optional[str]]:
    """Return (valid, hex_or_None). 'none'/'clear' clears the override."""
    if value is None:
        return False, None
    v = value.strip()
    if v.lower() in ("none", "clear", "default", ""):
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
                        blk.title = op.title.strip(); changed = True
                    if op.items:
                        blk.items = [x.strip() for x in op.items if x.strip()]; changed = True
                    if op.callout_style:
                        blk.callout_style = op.callout_style; changed = True
                if op.caption and blk.block_type in ("image", "table"):
                    blk.caption = op.caption.strip(); changed = True
                if op.text_color is not None:
                    ok, col = _clean_color(op.text_color)
                    if ok:
                        blk.text_color = col; changed = True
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
                        block_type="callout", title=(op.title or "Key Concepts").strip(), text=(op.text or "").strip(),
                        items=items, callout_style=op.callout_style or "infographic",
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
                if ch is None or op.block_index is None or not (0 <= op.block_index < len(ch.blocks)) or deletes >= 3:
                    continue
                removed = ch.blocks.pop(op.block_index)
                deletes += 1
                touched.add(ch.chapter_number)
                log.append(f"Chapter {ch.chapter_number}: removed {removed.block_type} block {op.block_index}")
        except Exception as exc:  # never let one bad op abort the batch
            log.append(f"Skipped an invalid operation ({op.op}): {exc}")

    for ch in doc.chapters:
        if ch.chapter_number in touched:
            ch.blocks = _apply_hierarchical_numbering(ch.chapter_number, ch.blocks)
    return doc, log


# ---------------------------------------------------------------------------
# Offline interpreter (no API key)
# ---------------------------------------------------------------------------
def _find_color(prompt: str) -> Optional[str]:
    m = re.search(r"#?\b([0-9A-Fa-f]{6})\b", prompt)
    if m and is_valid_hex(m.group(1)):
        return m.group(1).upper()
    low = prompt.lower()
    for word, hex_ in COLOR_WORDS.items():
        if re.search(rf"(?<!\w){re.escape(word)}(?!\w)", low):
            return hex_
    return None


def offline_interpret(prompt: str, structured: StructuredDocument, scope: Scope) -> EditPlan:
    low = prompt.lower()
    ops: list[EditOp] = []
    replies: list[str] = []

    if scope.kind == "cover" or _COVER_RE.search(prompt):
        if re.search(r"modern|clean|minimal", low):
            style = "modern"
        elif re.search(r"premium|luxury|executive|dark", low):
            style = "premium"
        else:
            order = list(COVER_STYLES)
            style = order[(order.index(structured.cover_style) + 1) % len(order)] if structured.cover_style in order else "premium"
        ops.append(EditOp(op="update_cover", cover_style=style))
        replies.append(f"Redesigned the front cover in the '{style}' style.")

    color = _find_color(prompt)
    if re.search(r"heading|title|shirshak|sheershak|शीर्षक", low) and color and scope.kind == "chapter":
        for num in scope.chapters:
            ch = next(c for c in structured.chapters if c.chapter_number == num)
            idxs = scope.block_indices.get(num) or list(range(len(ch.blocks)))
            for i in idxs:
                if 0 <= i < len(ch.blocks) and ch.blocks[i].block_type in HEADING_TYPES:
                    ops.append(EditOp(op="update_block", chapter_number=num, block_index=i, text_color=color))
        n = sum(1 for o in ops if o.op == "update_block")
        replies.append(f"Set {n} heading(s) to #{color}." if n else "I found no headings in that selection.")

    if not ops and not replies:
        replies.append(
            "Offline mode understands heading colours (e.g. 'Page 4 ka heading color blue karo') and cover redesigns. "
            "Add a Gemini API key for full natural-language edits such as infographic boxes or shortening summaries."
        )
    return EditPlan(reply=" ".join(replies), ops=ops)


# ---------------------------------------------------------------------------
# Gemini call + orchestration
# ---------------------------------------------------------------------------
def _call_gemini(prompt: str, ctx: dict, history: list[dict], api_key: str, model: str, retries: int = 2) -> EditPlan:
    from google import genai
    from google.genai import types

    convo = "\n".join(f"{m['role'].upper()}: {m['content']}" for m in history[-6:])
    contents = (
        f"RECENT CONVERSATION:\n{convo or '(none)'}\n\n"
        f"CONTEXT JSON (targeted slice only):\n{json.dumps(ctx, ensure_ascii=False)}\n\n"
        f"USER INSTRUCTION:\n{prompt}"
    )
    client = genai.Client(api_key=api_key)
    last: Optional[Exception] = None
    for attempt in range(1, retries + 2):
        try:
            resp = client.models.generate_content(
                model=model,
                contents=contents,
                config=types.GenerateContentConfig(
                    system_instruction=_SYSTEM_PROMPT,
                    response_mime_type="application/json",
                    response_schema=EditPlan,
                    temperature=0.2,
                ),
            )
            if resp.parsed is not None and isinstance(resp.parsed, EditPlan):
                return resp.parsed
            if resp.text:
                return EditPlan.model_validate_json(resp.text)
            raise ValueError("Empty response from Gemini")
        except Exception as exc:
            last = exc
            if attempt <= retries:
                time.sleep(1.2 * attempt)
    raise RuntimeError(str(last))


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
    use_ai: bool = True,
    model: str = CHAT_MODEL,
) -> ChatResult:
    scope = resolve_scope(prompt, structured, page_map, ui_target, ui_page)
    api_key = _get_api_key() if use_ai else None
    used_ai = False
    error_note = ""

    plan: Optional[EditPlan] = None
    if api_key:
        try:
            plan = _call_gemini(prompt, build_context(structured, scope), history, api_key, model)
            used_ai = True
        except Exception as exc:
            error_note = f" (Gemini was unavailable: {exc}; used offline rules.)"
    if plan is None:
        plan = offline_interpret(prompt, structured, scope)

    new_doc, log = apply_ops(structured, plan.ops)
    changed = bool(log)
    if plan.ops and not changed:
        plan.reply += " (I could not apply that change safely — please name the page or chapter more precisely.)"

    focus = scope.page
    if scope.kind == "cover":
        focus = 1
    return ChatResult(plan.reply + error_note, new_doc if changed else structured, changed, log, focus, used_ai)
