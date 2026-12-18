"""CLI runner for the AISECT Learn Flip-Book Formatter Agent.

Supports single-file processing or batch processing of all .docx / .doc files in /input.
"""

from __future__ import annotations

import argparse
import os
import re
import sys
from pathlib import Path
from typing import Optional

from dotenv import load_dotenv

from src.ai_structurer import MissingApiKeyError, StructuredDocument, structure_document
from src.config import CONVERTED_DIR, INPUT_DIR, OUTPUT_DIR, TEMP_IMAGES_DIR
from src.doc_builder import build_formatted_docx
from src.extractor import extract_docx
from src.legacy_converter import LegacyConversionError, clean_stem, ensure_docx, list_input_files
from src.pdf_exporter import export_docx_to_pdf

load_dotenv()


def _sanitize_stem(filename: str) -> str:
    # Only strips a real .docx/.doc extension, so names like "4. Pedagogy in ECE ... (P-5)" stay intact.
    return clean_stem(filename)


def process_single_file(
    input_path: Path,
    output_dir: Path,
    subject_override: Optional[str] = None,
    cover_image_override: Optional[str] = None,
    model_name: str = "gemini-2.5-flash",
    use_ai: bool = True,
    export_pdf: bool = True,
    save_json: bool = False,
) -> tuple[Path, Optional[Path], StructuredDocument]:
    """Run the 4-stage pipeline on a single raw manuscript."""
    print(f"\n{'=' * 70}")
    print(f"Processing: {input_path.name}")
    print(f"{'=' * 70}")

    # Step 1: Extraction
    print("[1/4] Extracting paragraphs, tables, and embedded images...")
    docx_in = ensure_docx(input_path, CONVERTED_DIR)  # legacy .doc / extension-less Word files -> .docx
    if docx_in != input_path:
        print(f"      Converted legacy file to: {docx_in.name}")
    raw_doc = extract_docx(docx_in, temp_images_dir=TEMP_IMAGES_DIR)
    print(
        f"      Detected Subject: '{raw_doc.inferred_subject_title}' | "
        f"Chapters: {len(raw_doc.chapters)} | "
        f"Images: {raw_doc.total_images_extracted} (Low-res <300px: {raw_doc.low_res_images_count})"
    )

    # Step 2: AI Structuring & Enrichment
    mode_label = f"Gemini ({model_name})" if use_ai else "Offline Rule-Based Heuristic"
    print(f"[2/4] Structuring & enriching content chapter-by-chapter [{mode_label}]...")

    def _on_chap(idx: int, total: int, title: str) -> None:
        print(f"      -> Chapter {idx}/{total}: {title}")

    structured = structure_document(
        raw_doc,
        subject_title_override=subject_override,
        cover_image_override=cover_image_override,
        model_name=model_name,
        use_ai=use_ai,
        progress_callback=_on_chap,
    )

    clean_stem = _sanitize_stem(input_path.name)
    if save_json:
        json_path = output_dir / f"{clean_stem}_structured.json"
        json_path.write_text(structured.model_dump_json(indent=2), encoding="utf-8")
        print(f"      Saved structured JSON: {json_path}")

    # Step 3: Word Building
    out_docx = output_dir / f"{clean_stem}_Formatted.docx"
    print(f"[3/4] Building formatted flip-book DOCX -> {out_docx.name}...")
    build_formatted_docx(structured, out_docx)

    # Step 4: PDF Export
    out_pdf: Optional[Path] = None
    if export_pdf:
        target_pdf = output_dir / f"{clean_stem}_FlipBook.pdf"
        print(f"[4/4] Exporting print-ready PDF -> {target_pdf.name}...")
        out_pdf, engine = export_docx_to_pdf(out_docx, target_pdf)
        print(f"      PDF exported successfully via {engine}.")
    else:
        print("[4/4] Skipping PDF export (--no-pdf specified).")

    return out_docx, out_pdf, structured


def main(argv: Optional[list[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        description="AISECT Learn Flip-Book Formatter Agent — Batch & Single-File CLI"
    )
    parser.add_argument(
        "-i",
        "--input",
        type=str,
        default=None,
        help="Path to a single .docx/.doc file (extension optional). If omitted, processes all files in /input.",
    )
    parser.add_argument(
        "-o",
        "--output-dir",
        type=str,
        default=str(OUTPUT_DIR),
        help="Output directory for *_Formatted.docx and *_FlipBook.pdf (default: output/).",
    )
    parser.add_argument(
        "--subject",
        type=str,
        default=None,
        help="Override Subject Title (for single-file mode).",
    )
    parser.add_argument(
        "--cover-image",
        type=str,
        default=None,
        help="Optional cover image path override (for single-file mode).",
    )
    parser.add_argument(
        "--model",
        type=str,
        default=os.getenv("GEMINI_MODEL", "gemini-2.5-flash"),
        help="Gemini model name (e.g., gemini-2.5-flash or gemini-2.5-pro).",
    )
    parser.add_argument(
        "--offline",
        action="store_true",
        help="Use deterministic offline rule-based structurer instead of Gemini API.",
    )
    parser.add_argument(
        "--no-pdf",
        action="store_true",
        help="Generate formatted .docx only without exporting to PDF.",
    )
    parser.add_argument(
        "--save-json",
        action="store_true",
        help="Also save the intermediate structured JSON to /output.",
    )

    args = parser.parse_args(argv)
    out_dir = Path(args.output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    if args.input:
        files = [Path(args.input)]
    else:
        INPUT_DIR.mkdir(parents=True, exist_ok=True)
        files = list_input_files(INPUT_DIR)  # includes .doc and extension-less Word files

    if not files:
        print(f"No .docx or .doc files found in '{INPUT_DIR}'. Place raw manuscripts in /input or pass --input.")
        return 1

    success_count = 0
    for fpath in files:
        try:
            process_single_file(
                input_path=fpath,
                output_dir=out_dir,
                subject_override=args.subject if len(files) == 1 else None,
                cover_image_override=args.cover_image if len(files) == 1 else None,
                model_name=args.model,
                use_ai=not args.offline,
                export_pdf=not args.no_pdf,
                save_json=args.save_json,
            )
            success_count += 1
        except MissingApiKeyError as exc:
            print(f"\n[ERROR] {exc}", file=sys.stderr)
            return 2
        except LegacyConversionError as exc:
            print(f"\n[ERROR] {exc}", file=sys.stderr)
        except Exception as exc:
            print(f"\n[ERROR] Failed processing '{fpath.name}': {exc}", file=sys.stderr)

    print(f"\nCompleted {success_count}/{len(files)} file(s). Outputs saved in: {out_dir.resolve()}")
    return 0 if success_count == len(files) else 1


if __name__ == "__main__":
    raise SystemExit(main())
