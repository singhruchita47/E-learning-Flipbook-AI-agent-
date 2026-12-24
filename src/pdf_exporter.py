"""PDF exporter converting formatted .docx files into print-ready *_FlipBook.pdf.

Uses docx2pdf (Microsoft Word COM automation on Windows/macOS) with an automatic
fallback to direct Word COM ExportAsFixedFormat and LibreOffice headless (soffice).
"""

from __future__ import annotations

import os
import shutil
import subprocess
from pathlib import Path
from typing import Tuple


def _strip_blank_pdf_pages(pdf_path: Path) -> int:
    """Remove any completely blank or header/footer-only pages from an exported PDF."""
    try:
        import pymupdf  # type: ignore
    except Exception:
        return 0
    try:
        doc = pymupdf.open(str(pdf_path))
        blank_indices: list[int] = []
        for idx in range(doc.page_count):
            if idx == 0:
                continue  # Never drop the front cover
            page = doc[idx]
            pw, ph = page.rect.width, page.rect.height
            body_rect = pymupdf.Rect(0, ph * 0.10, pw, ph * 0.90)
            body_txt = (page.get_text("text", clip=body_rect) or "").strip()
            if len(body_txt) >= 5:
                continue
            body_imgs = [
                ii
                for ii in page.get_image_info(xrefs=False)
                if (pymupdf.Rect(ii["bbox"]) & body_rect).get_area() > 400
            ]
            if not body_imgs:
                blank_indices.append(idx)
        if not blank_indices or len(blank_indices) >= doc.page_count:
            doc.close()
            return 0
        doc.delete_pages(blank_indices)
        tmp_path = pdf_path.with_suffix(".clean.pdf")
        doc.save(str(tmp_path), garbage=3, deflate=True)
        doc.close()
        shutil.move(str(tmp_path), str(pdf_path))
        return len(blank_indices)
    except Exception:
        return 0


def export_docx_to_pdf(
    docx_path: str | Path,
    pdf_path: str | Path | None = None,
) -> Tuple[Path, str]:
    """Convert a formatted .docx file to PDF. Returns (pdf_path, engine_used)."""
    src = Path(docx_path).resolve()
    if not src.exists():
        raise FileNotFoundError(f"Source DOCX not found: {src}")

    if pdf_path is None:
        stem = src.stem
        if stem.endswith("_Formatted"):
            stem = stem[: -len("_Formatted")]
        dst = src.parent / f"{stem}_FlipBook.pdf"
    else:
        dst = Path(pdf_path).resolve()
    dst.parent.mkdir(parents=True, exist_ok=True)

    errors: list[str] = []

    # Primary: docx2pdf on Windows/macOS
    if os.name == "nt" or os.uname().sysname == "Darwin":
        com_initialized = False
        try:
            if os.name == "nt":
                import pythoncom

                pythoncom.CoInitialize()
                com_initialized = True
            from docx2pdf import convert

            convert(str(src), str(dst))
            if dst.exists() and dst.stat().st_size > 0:
                _strip_blank_pdf_pages(dst)
                return dst, "docx2pdf (MS Word)"
        except Exception as exc:
            errors.append(f"docx2pdf failed: {exc}")
        finally:
            if com_initialized:
                try:
                    import pythoncom

                    pythoncom.CoUninitialize()
                except Exception:
                    pass

    # Fallback 1 (Windows): direct MS Word COM ExportAsFixedFormat
    if os.name == "nt":
        com_initialized = False
        word = None
        try:
            import pythoncom
            import win32com.client  # type: ignore

            pythoncom.CoInitialize()
            com_initialized = True
            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            doc = word.Documents.Open(str(src), ReadOnly=True)
            try:
                doc.Fields.Update()
                doc.ExportAsFixedFormat(
                    OutputFileName=str(dst),
                    ExportFormat=17,  # wdExportFormatPDF
                    OpenAfterExport=False,
                    OptimizeFor=0,
                    CreateBookmarks=1,
                )
            finally:
                doc.Close(False)
            if dst.exists() and dst.stat().st_size > 0:
                _strip_blank_pdf_pages(dst)
                return dst, "win32com (MS Word)"
        except Exception as exc:
            errors.append(f"win32com Word fallback failed: {exc}")
        finally:
            if word is not None:
                try:
                    word.Quit()
                except Exception:
                    pass
            if com_initialized:
                try:
                    import pythoncom

                    pythoncom.CoUninitialize()
                except Exception:
                    pass

    # Fallback 2 (Cross-platform): LibreOffice headless
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        try:
            subprocess.run(
                [
                    soffice,
                    "--headless",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    str(dst.parent),
                    str(src),
                ],
                check=True,
                capture_output=True,
                timeout=180,
            )
            generated = dst.parent / f"{src.stem}.pdf"
            if generated.exists():
                if generated != dst:
                    if dst.exists():
                        dst.unlink()
                    generated.rename(dst)
                _strip_blank_pdf_pages(dst)
                return dst, "LibreOffice (soffice --headless)"
        except Exception as exc:
            errors.append(f"LibreOffice fallback failed: {exc}")

    raise RuntimeError(
        "Failed to export DOCX to PDF. Ensure Microsoft Word or LibreOffice is installed. "
        f"Details: {' | '.join(errors)}"
    )
