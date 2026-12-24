"""Shared 100% offline pipeline helpers used by both the CLI (main.py) and Studio UI (app.py).

Speed model
-----------
1. Universal extraction (`extract_any`) + offline hybrid structuring (`structure_document`)
   run ONCE and are cached as `output/<stem>_structured.json`.
2. Everything after that (Copilot edit, Quick-Edit, "Edit Page") only re-runs the deterministic
   layout: `build_docx_only()` (fast) and `export_pdf_only()` (MS Word / LibreOffice).
3. Both steps are CONTENT-ADDRESSED CACHED in `output/_render_cache/<stem>/<hash>.{docx,pdf}`.
   The hash covers the structured JSON, the palette, the doc_builder source and the logo files, so
   returning to a palette / content state that was already rendered is a file copy, not a Word run.
4. Palette *exploration* never calls these at all - the Studio recolors the preview live in the browser
   and only calls `build_docx_only()` / `export_pdf_only()` when the user asks to download.
"""
from __future__ import annotations

import hashlib
import re
import shutil
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Optional

from src import doc_builder as _doc_builder_module
from src.ai_structurer import StructuredDocument, structure_document
from src.config import CONVERTED_DIR, LOGO_INDIA_PATH, LOGO_PATH, OUTPUT_DIR, PROJECTS_DIR, TEMP_IMAGES_DIR
from src.doc_builder import build_formatted_docx, theme_from_document
from src.legacy_converter import clean_stem, extract_any
from src.pdf_exporter import export_docx_to_pdf
from src.theme import Theme, make_theme

ProgressFn = Callable[[str, float, str], None]  # (stage, fraction 0..1, message)


@dataclass
class PipelineResult:
    structured: StructuredDocument
    stem: str
    docx_path: Path
    pdf_path: Optional[Path]
    engine: str
    json_path: Path
    integrity_report: Optional[dict] = None


def structured_json_path(stem: str) -> Path:
    return OUTPUT_DIR / f"{stem}_structured.json"


def save_structured(structured: StructuredDocument, stem: str) -> Path:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    path = structured_json_path(stem)
    path.write_text(structured.model_dump_json(indent=2), encoding="utf-8")
    return path


def load_structured(json_path: str | Path) -> tuple[StructuredDocument, str]:
    p = Path(json_path)
    structured = StructuredDocument.model_validate_json(p.read_text(encoding="utf-8"))
    stem = re.sub(r"_structured$", "", p.stem)
    return structured, stem


def list_cached_projects() -> list[Path]:
    if not OUTPUT_DIR.exists():
        return []
    return sorted(OUTPUT_DIR.glob("*_structured.json"), key=lambda p: p.stat().st_mtime, reverse=True)


def persist_images(structured: StructuredDocument, stem: str) -> None:
    """Copy every referenced image into output/projects/<stem>/images so the cached JSON never
    breaks when temp_images is cleaned by a later extraction run."""
    img_dir = PROJECTS_DIR / stem / "images"
    img_dir.mkdir(parents=True, exist_ok=True)

    def _persist(src: Optional[str]) -> Optional[str]:
        if not src:
            return src
        p = Path(src)
        if not p.exists():
            return src
        try:
            if img_dir.resolve() in p.resolve().parents:
                return str(p)
        except OSError:
            pass
        dst = img_dir / p.name
        if dst.exists() and dst.stat().st_size != p.stat().st_size:
            dst = img_dir / f"{p.stem}_{abs(hash(str(p.resolve()))) % 10**6}{p.suffix}"
        if not dst.exists():
            shutil.copy2(p, dst)
        return str(dst)

    structured.cover_image_path = _persist(structured.cover_image_path)
    for ch in structured.chapters:
        for blk in ch.blocks:
            if blk.block_type == "image":
                blk.image_path = _persist(blk.image_path)


# ---------------------------------------------------------------------------
# Content-addressed render cache
# ---------------------------------------------------------------------------
CACHE_DIR = OUTPUT_DIR / "_render_cache"
_CACHE_KEEP = 8  # newest entries kept per (stem, extension)


def render_key(structured: StructuredDocument, theme: Optional[Theme] = None) -> str:
    """Stable hash of everything that influences the rendered DOCX/PDF."""
    resolved = theme or theme_from_document(structured)
    h = hashlib.sha1()
    h.update(structured.model_dump_json().encode("utf-8"))
    h.update(f"|{resolved.primary}|{resolved.secondary}".encode())
    for dep in (Path(_doc_builder_module.__file__), LOGO_PATH, LOGO_INDIA_PATH):
        try:
            h.update(f"|{dep.name}:{dep.stat().st_mtime_ns}".encode())
        except OSError:
            h.update(f"|{dep.name}:missing".encode())
    return h.hexdigest()[:20]


def _cache_file(stem: str, key: str, ext: str) -> Path:
    return CACHE_DIR / stem / f"{key}.{ext}"


def _cache_store(src: Path, stem: str, key: str, ext: str) -> None:
    try:
        dst = _cache_file(stem, key, ext)
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, dst)
        entries = sorted(dst.parent.glob(f"*.{ext}"), key=lambda p: p.stat().st_mtime, reverse=True)
        for old in entries[_CACHE_KEEP:]:
            old.unlink(missing_ok=True)
    except OSError:
        pass


def clear_render_cache(stem: Optional[str] = None) -> None:
    target = CACHE_DIR / stem if stem else CACHE_DIR
    shutil.rmtree(target, ignore_errors=True)


def build_docx_only(
    structured: StructuredDocument,
    stem: str,
    theme: Optional[Theme] = None,
    use_cache: bool = True,
) -> Path:
    """Structured JSON -> `<stem>_Formatted.docx` only (no PDF export). Cache-aware."""
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    out_docx = OUTPUT_DIR / f"{stem}_Formatted.docx"
    key = render_key(structured, theme)
    cached = _cache_file(stem, key, "docx")
    if use_cache and cached.exists():
        shutil.copy2(cached, out_docx)
        return out_docx
    build_formatted_docx(structured, out_docx, theme)
    _cache_store(out_docx, stem, key, "docx")
    return out_docx


def export_pdf_only(
    structured: StructuredDocument,
    stem: str,
    theme: Optional[Theme] = None,
    use_cache: bool = True,
) -> tuple[Path, str]:
    """Structured JSON -> `<stem>_FlipBook.pdf` (builds the DOCX first if needed). Cache-aware."""
    out_docx = build_docx_only(structured, stem, theme, use_cache=use_cache)
    out_pdf = OUTPUT_DIR / f"{stem}_FlipBook.pdf"
    key = render_key(structured, theme)
    cached = _cache_file(stem, key, "pdf")
    if use_cache and cached.exists():
        shutil.copy2(cached, out_pdf)
        return out_pdf, "Render cache (instant)"
    pdf, engine = export_docx_to_pdf(out_docx, out_pdf)
    pdf_path = Path(pdf)
    _cache_store(pdf_path, stem, key, "pdf")
    return pdf_path, str(engine)


def rebuild_outputs(
    structured: StructuredDocument,
    stem: str,
    theme: Optional[Theme] = None,
    export_pdf: bool = True,
    use_cache: bool = True,
) -> tuple[Path, Optional[Path], str]:
    """Fast path: structured JSON -> *_Formatted.docx (+ *_FlipBook.pdf). No extraction, no ML re-run."""
    out_docx = build_docx_only(structured, stem, theme, use_cache=use_cache)
    if not export_pdf:
        return out_docx, None, "Skipped"
    pdf, engine = export_pdf_only(structured, stem, theme, use_cache=use_cache)
    return out_docx, pdf, engine


def run_full_pipeline(
    input_path: str | Path,
    *,
    subject_override: Optional[str] = None,
    cover_image_override: Optional[str] = None,
    model_name: str = "aisect-offline-hybrid",
    use_ai: bool = False,
    export_pdf: bool = True,
    theme: Optional[Theme] = None,
    cover_style: str = "classic",
    progress: Optional[ProgressFn] = None,
) -> PipelineResult:
    """Universal extraction -> 100% offline structuring -> DOCX -> PDF for ONE manuscript."""

    def _p(stage: str, frac: float, msg: str) -> None:
        if progress:
            progress(stage, frac, msg)

    src = Path(input_path)
    stem = clean_stem(src.name)

    _p("prepare", 0.04, "Detecting file format by magic bytes...")
    _p("extract", 0.08, "Extracting paragraphs, tables and images in reading order...")

    def _ext_page(page_no: int, total_pages: int, msg: str) -> None:
        _p("extract", 0.08 + 0.16 * (page_no / max(total_pages, 1)), msg)

    raw_doc = extract_any(
        src,
        temp_images_dir=TEMP_IMAGES_DIR,
        converted_dir=CONVERTED_DIR,
        clean_temp_images=True,
        progress_callback=_ext_page,
    )

    def _chap(idx: int, total: int, title: str) -> None:
        _p("structure", 0.25 + 0.40 * (idx / max(total, 1)), f"Structuring chapter {idx}/{total} (offline): {title}")

    structured = structure_document(
        raw_doc,
        subject_title_override=subject_override,
        cover_image_override=cover_image_override,
        model_name="aisect-offline-hybrid",
        use_ai=False,
        progress_callback=_chap,
    )
    structured.cover_style = cover_style
    resolved = theme or make_theme(None, None)
    structured.theme_primary, structured.theme_secondary = resolved.primary, resolved.secondary
    persist_images(structured, stem)
    json_path = save_structured(structured, stem)

    _p("build", 0.72, "Building print-ready DOCX with AISECT styles...")
    out_docx = build_docx_only(structured, stem, resolved)

    out_pdf: Optional[Path] = None
    engine = "Skipped"
    if export_pdf:
        _p("pdf", 0.88, "Exporting Flip-Book PDF...")
        out_pdf, engine = export_pdf_only(structured, stem, resolved)

    _p("done", 1.0, "Done")
    return PipelineResult(
        structured,
        stem,
        out_docx,
        out_pdf,
        engine,
        json_path,
        integrity_report=structured.integrity_report,
    )
