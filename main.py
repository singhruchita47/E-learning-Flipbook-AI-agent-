"""100% Offline CLI runner for the AISECT Learn Flip-Book Studio.

Supports single-file or batch processing of all supported manuscripts
(.pdf, .docx, .doc, .txt, .md, .rtf) in /input with zero paid API keys.
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import Optional

from src.ai_structurer import StructuredDocument, structure_document
from src.config import CONVERTED_DIR, INPUT_DIR, OUTPUT_DIR, TEMP_IMAGES_DIR
from src.doc_builder import build_formatted_docx
from src.legacy_converter import LegacyConversionError, clean_stem, extract_any, list_input_files
from src.pdf_exporter import export_docx_to_pdf


def _sanitize_stem(filename: str) -> str:
    # Only strips a real known extension, so names like "4. Pedagogy in ECE ... (P-5)" stay intact.
    return clean_stem(filename)


def process_single_file(
    input_path: Path,
    output_dir: Path,
    subject_override: Optional[str] = None,
    cover_image_override: Optional[str] = None,
    model_name: str = "aisect-offline-hybrid",
    use_ai: bool = False,
    export_pdf: bool = True,
    save_json: bool = False,
) -> tuple[Path, Optional[Path], StructuredDocument]:
    """Run the 4-stage 100% offline pipeline on a single raw manuscript."""
    del use_ai  # Strictly offline — zero paid cloud LLM APIs
    print(f"\n{'=' * 70}")
    print(f"Processing: {input_path.name}")
    print(f"{'=' * 70}")

    # Step 1: Universal Magic-Byte Extraction
    print("[1/4] Extracting paragraphs, tables, and diagrams in reading order...")
    raw_doc = extract_any(input_path, temp_images_dir=TEMP_IMAGES_DIR, converted_dir=CONVERTED_DIR)
    print(
        f"      Detected Subject: '{raw_doc.inferred_subject_title}' | "
        f"Chapters: {len(raw_doc.chapters)} | "
        f"Images: {raw_doc.total_images_extracted}"
    )

    # Step 2: 100% Offline Hybrid Structuring
    print(f"[2/4] Structuring content chapter-by-chapter [{model_name}]...")

    def _on_chap(idx: int, total: int, title: str) -> None:
        print(f"      -> Chapter {idx}/{total}: {title}")

    structured = structure_document(
        raw_doc,
        subject_title_override=subject_override,
        cover_image_override=cover_image_override,
        model_name=model_name,
        use_ai=False,
        progress_callback=_on_chap,
    )

    file_stem = _sanitize_stem(input_path.name)
    if save_json:
        json_path = output_dir / f"{file_stem}_structured.json"
        json_path.write_text(structured.model_dump_json(indent=2), encoding="utf-8")
        print(f"      Saved structured JSON: {json_path}")

    # Step 3: Word Building
    out_docx = output_dir / f"{file_stem}_Formatted.docx"
    print(f"[3/4] Building formatted flip-book DOCX -> {out_docx.name}...")
    build_formatted_docx(structured, out_docx)

    # Step 4: PDF Export
    out_pdf: Optional[Path] = None
    if export_pdf:
        target_pdf = output_dir / f"{file_stem}_FlipBook.pdf"
        print(f"[4/4] Exporting print-ready PDF -> {target_pdf.name}...")
        out_pdf, engine = export_docx_to_pdf(out_docx, target_pdf)
        print(f"      PDF exported successfully via {engine}.")
    else:
        print("[4/4] Skipping PDF export (--no-pdf specified).")

    return out_docx, out_pdf, structured


def main(argv: Optional[list[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        description="AISECT Learn Flip-Book Studio — 100% Offline Batch & Single-File CLI"
    )
    parser.add_argument(
        "-i",
        "--input",
        type=str,
        default=None,
        help="Path to a single .pdf/.docx/.doc/.txt/.md/.rtf file (extension optional). If omitted, processes all files in /input.",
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
        default="aisect-offline-hybrid",
        help="Local offline structuring engine tag (default: aisect-offline-hybrid).",
    )
    parser.add_argument(
        "--offline",
        action="store_true",
        help="Explicit offline mode flag (always enabled — zero cloud API keys required).",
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
        files = list_input_files(INPUT_DIR)

    if not files:
        print(f"No supported manuscripts found in '{INPUT_DIR}'. Place raw manuscripts in /input or pass --input.")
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
                use_ai=False,
                export_pdf=not args.no_pdf,
                save_json=args.save_json,
            )
            success_count += 1
        except LegacyConversionError as exc:
            print(f"\n[ERROR] {exc}", file=sys.stderr)
        except Exception as exc:
            print(f"\n[ERROR] Failed processing '{fpath.name}': {exc}", file=sys.stderr)

    print(f"\nCompleted {success_count}/{len(files)} file(s). Outputs saved in: {out_dir.resolve()}")
    return 0 if success_count == len(files) else 1


if __name__ == "__main__":
    raise SystemExit(main())
