"""QA accuracy scorecard & unseen-document edge-case regression test suite.

Covers:
  1. Unseen document with NO Chapter 1 / Unit 1 headers (>= 95% word retention, wrapped into Chapter 1).
  2. Multi-chapter document with Roman numeral headings (I., II.) and an end-of-book multi-chapter Answer Key.
  3. Short shifted/garbled medical acronyms inside PDF tables (BP, SBP, DBP, FPG, PP, DM, CHD, HBV, HCV).
  4. Tiny repeated logo images in both PDF and DOCX (must NOT become Figure X.Y; valid diagrams kept).
  5. Accuracy scorecard QA checks (retention %, topics/MCQs counts, gibberish scanner, empty-chapter flag).
"""

from __future__ import annotations

import shutil
import tempfile
import unittest
from pathlib import Path

import pymupdf
from docx import Document
from docx.shared import Inches
from PIL import Image

from src.ai_structurer import (
    ContentBlock,
    StructuredChapter,
    StructuredDocument,
    compute_integrity_report,
    scan_output_gibberish,
    structure_document,
)
from src.extractor import ChapterRawChunk, RawBlock, RawDocument
from src.legacy_converter import extract_any


class TestQARegressionSuite(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = Path(tempfile.mkdtemp(prefix="aisect_qa_reg_"))

    def tearDown(self) -> None:
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_no_chapter_headers_wraps_chapter_one_with_high_retention(self):
        """A file with NO Chapter 1 / Unit 1 headers wraps into Chapter 1 with >= 95% word retention."""
        doc = Document()
        doc.add_heading("Applied Data Analytics Handbook", level=0)
        doc.add_heading("Data Collection Principles", level=1)
        doc.add_paragraph(
            "Reliable analytics begins with clean, well-documented datasets collected through repeatable pipelines. "
            "Teams should validate schema types, missing-value rates, and timestamp consistency before modeling."
        )
        doc.add_paragraph("Define clear measurement objectives.", style="List Bullet")
        doc.add_paragraph("Track data lineage across every transformation stage.", style="List Bullet")

        doc.add_heading("Exploratory Visual Diagnostics", level=1)
        doc.add_paragraph(
            "Summary statistics alone can hide skewed distributions, outliers, and multimodal regimes. "
            "Combining histograms, box plots, and correlation matrices reveals structural issues early."
        )
        tbl = doc.add_table(rows=3, cols=2)
        tbl.cell(0, 0).text = "Metric"
        tbl.cell(0, 1).text = "Purpose"
        tbl.cell(1, 0).text = "Median"
        tbl.cell(1, 1).text = "Robust measure of central tendency"
        tbl.cell(2, 0).text = "IQR"
        tbl.cell(2, 1).text = "Spread of the middle fifty percent"

        src_path = self.tmp / "Applied Data Analytics Handbook.docx"
        doc.save(str(src_path))

        raw = extract_any(src_path, temp_images_dir=self.tmp / "imgs", converted_dir=self.tmp / "conv")
        sdoc = structure_document(raw)
        rep = sdoc.integrity_report
        self.assertIsNotNone(rep)

        self.assertEqual(len(sdoc.chapters), 1)
        self.assertEqual(sdoc.chapters[0].chapter_number, 1)
        self.assertGreaterEqual(rep["retention_pct"], 95.0)
        self.assertEqual(rep["tables"], 1)
        self.assertEqual(rep["gibberish_count"], 0)
        self.assertEqual(rep["empty_chapters"], [])
        self.assertTrue(rep["qa_passed"])

    def test_multichapter_roman_numerals_and_end_of_book_answer_key(self):
        """Multi-chapter DOCX with Roman numeral headings (I., II.) + end-of-book Answer Key."""
        doc = Document()
        doc.add_heading("Clinical Nutrition Review", level=0)

        # Chapter 1
        doc.add_paragraph("CHAPTER 1: Macronutrient Metabolism").runs[0].bold = True
        h1a = doc.add_paragraph("I. Carbohydrate Digestion")
        h1a.runs[0].bold = True
        doc.add_paragraph(
            "Dietary carbohydrates are broken down into monosaccharides by salivary and pancreatic amylase "
            "for absorption across the intestinal mucosa into systemic circulation."
        )
        h1b = doc.add_paragraph("II. Protein Turnover")
        h1b.runs[0].bold = True
        doc.add_paragraph(
            "Essential amino acids must be supplied regularly by the diet to sustain tissue synthesis, "
            "enzyme production, and immune defense."
        )
        doc.add_paragraph("Multiple-Choice Questions").runs[0].bold = True
        doc.add_paragraph("1. Which enzyme initiates starch digestion in the mouth?")
        doc.add_paragraph("a) Pepsin")
        doc.add_paragraph("b) Salivary amylase")
        doc.add_paragraph("c) Lipase")
        doc.add_paragraph("d) Trypsin")

        # Chapter 2
        doc.add_paragraph("CHAPTER 2: Micronutrient Deficiencies").runs[0].bold = True
        h2a = doc.add_paragraph("I. Iron and Hemoglobin Synthesis")
        h2a.runs[0].bold = True
        doc.add_paragraph(
            "Iron is an indispensable component of hemoglobin and myoglobin responsible for oxygen transport "
            "and cellular respiration across human tissues."
        )
        h2b = doc.add_paragraph("II. Vitamin D Regulation")
        h2b.runs[0].bold = True
        doc.add_paragraph(
            "Vitamin D promotes intestinal calcium absorption and supports healthy bone mineralization "
            "throughout childhood and adulthood."
        )
        doc.add_paragraph("Multiple-Choice Questions").runs[0].bold = True
        doc.add_paragraph("1. Which mineral is central to hemoglobin oxygen transport?")
        doc.add_paragraph("a) Iron")
        doc.add_paragraph("b) Sodium")
        doc.add_paragraph("c) Potassium")
        doc.add_paragraph("d) Chloride")

        # End-of-book multi-chapter Answer Key table
        doc.add_paragraph("Answer Key").runs[0].bold = True
        ak = doc.add_table(rows=4, cols=2)
        ak.cell(0, 0).text = "CHAPTER-1"
        ak.cell(0, 1).text = ""
        ak.cell(1, 0).text = "Q.1"
        ak.cell(1, 1).text = "(B)"
        ak.cell(2, 0).text = "CHAPTER-2"
        ak.cell(2, 1).text = ""
        ak.cell(3, 0).text = "Q.1"
        ak.cell(3, 1).text = "(A)"

        src_path = self.tmp / "Clinical Nutrition Review.docx"
        doc.save(str(src_path))

        raw = extract_any(src_path, temp_images_dir=self.tmp / "imgs", converted_dir=self.tmp / "conv")
        sdoc = structure_document(raw)
        self.assertEqual(len(sdoc.chapters), 2)

        # Roman prefixes 'I. ' and 'II. ' stripped from display headings
        ch1_headings = [b.text for b in sdoc.chapters[0].blocks if b.block_type in ("h1", "h2")]
        ch2_headings = [b.text for b in sdoc.chapters[1].blocks if b.block_type in ("h1", "h2")]
        self.assertTrue(any("Carbohydrate Digestion" in h and "I. " not in h for h in ch1_headings))
        self.assertTrue(any("Protein" in h and "II. " not in h for h in ch1_headings))
        self.assertTrue(any("Iron" in h and "I. " not in h for h in ch2_headings))
        self.assertTrue(any("Vitamin" in h and "II. " not in h for h in ch2_headings))

        # End-of-book Answer Key distributed cleanly onto each chapter's MCQs
        self.assertEqual(len(sdoc.chapters[0].mcqs), 1)
        self.assertEqual(sdoc.chapters[0].mcqs[0].answer, "b) Salivary amylase")
        self.assertEqual(len(sdoc.chapters[1].mcqs), 1)
        self.assertEqual(sdoc.chapters[1].mcqs[0].answer, "a) Iron")
        # Answer Key table must NOT be mislabeled as a content table
        self.assertEqual(sdoc.integrity_report["tables"], 0)
        self.assertEqual(sdoc.integrity_report["mcqs"], 2)
        self.assertEqual(sdoc.integrity_report["gibberish_count"], 0)

    def test_shifted_medical_acronyms_inside_pdf_tables(self):
        """Short shifted medical acronyms inside PDF table cells decode cleanly to BP, SBP, DBP, FPG, PP, DM, CHD, HBV, HCV."""
        pdf_path = self.tmp / "Clinical_Acronyms_Table.pdf"
        doc = pymupdf.open()
        page = doc.new_page(width=595, height=842)
        page.insert_text((60, 70), "CHAPTER 1: Clinical Diagnostic Markers", fontsize=16, fontname="hebo")
        page.insert_text(
            (60, 105),
            "Routine screening tracks blood pressure, glycemic control, cardiovascular risk, and viral hepatitis panels.",
            fontsize=11,
        )

        # Draw a crisp 10-row x 2-col bordered table containing Caesar -3 shifted acronyms
        rows = [
            ("Marker", "Clinical Meaning"),
            ("ES", "Blood pressure measurement"),
            ("VES", "Systolic blood pressure"),
            ("GES", "Diastolic blood pressure"),
            ("ISJ", "Fasting plasma glucose"),
            ("SS", "Post-prandial blood glucose"),
            ("GP", "Diabetes mellitus diagnosis"),
            ("FKG", "Coronary heart disease risk"),
            ("KFY", "Hepatitis C virus panel"),
            ("+%9", "Hepatitis B virus panel"),  # +29 CMap shifted HBV
        ]
        x0, x1, x2 = 60, 180, 520
        y_top = 140
        row_h = 26
        for r_idx, (c1, c2) in enumerate(rows):
            y0 = y_top + r_idx * row_h
            y1 = y0 + row_h
            page.draw_rect(pymupdf.Rect(x0, y0, x1, y1), color=(0, 0, 0), width=0.8)
            page.draw_rect(pymupdf.Rect(x1, y0, x2, y1), color=(0, 0, 0), width=0.8)
            page.insert_text((x0 + 8, y0 + 17), c1, fontsize=10)
            page.insert_text((x1 + 8, y0 + 17), c2, fontsize=10)

        doc.save(str(pdf_path))
        doc.close()

        raw = extract_any(pdf_path, temp_images_dir=self.tmp / "imgs", converted_dir=self.tmp / "conv")
        sdoc = structure_document(raw)
        tables = [b.table_data for ch in sdoc.chapters for b in ch.blocks if b.block_type == "table" and b.table_data]
        self.assertEqual(len(tables), 1)

        first_col_vals = {row[0].strip() for row in tables[0][1:] if row}
        for expected in ("BP", "SBP", "DBP", "FPG", "PP", "DM", "CHD", "HBV", "HCV"):
            self.assertIn(expected, first_col_vals, f"Missing decoded acronym {expected!r} in {first_col_vals}")
        self.assertEqual(sdoc.integrity_report["gibberish_count"], 0)

    def test_tiny_repeated_logos_filtered_in_pdf_and_docx(self):
        """Tiny repeated logo images must NOT become Figure X.Y, while valid diagrams are preserved."""
        tiny_logo = self.tmp / "tiny_logo.png"
        Image.new("RGB", (90, 45), color=(18, 67, 149)).save(tiny_logo)
        real_diagram = self.tmp / "real_diagram.png"
        Image.new("RGB", (440, 260), color=(227, 108, 10)).save(real_diagram)

        # 1. Multi-page PDF with tiny logo repeated on all 3 pages + 1 valid diagram
        pdf_path = self.tmp / "LogoFilterTest.pdf"
        pdoc = pymupdf.open()
        for pno in range(3):
            pg = pdoc.new_page(width=595, height=842)
            pg.insert_image(pymupdf.Rect(30, 20, 120, 65), filename=str(tiny_logo))
            pg.insert_image(pymupdf.Rect(500, 200, 560, 230), filename=str(tiny_logo))
            if pno == 0:
                pg.insert_text((60, 110), "CHAPTER 1: Systems Overview", fontsize=16, fontname="hebo")
                pg.insert_text((60, 145), "Modern systems combine modular hardware and software layers for reliability.", fontsize=11)
                pg.insert_image(pymupdf.Rect(80, 220, 400, 410), filename=str(real_diagram))
            else:
                pg.insert_text((60, 145), f"Additional architectural discussion on page {pno + 1} covering modular design patterns.", fontsize=11)
        pdoc.save(str(pdf_path))
        pdoc.close()

        raw_pdf = extract_any(pdf_path, temp_images_dir=self.tmp / "imgs_pdf", converted_dir=self.tmp / "conv")
        sdoc_pdf = structure_document(raw_pdf)
        pdf_figs = [b for ch in sdoc_pdf.chapters for b in ch.blocks if b.block_type == "image"]
        self.assertEqual(len(pdf_figs), 1)
        self.assertTrue(pdf_figs[0].caption.startswith("Figure 1.1"))

        # 2. DOCX with tiny logo repeated 4 times + 1 valid diagram
        ddoc = Document()
        ddoc.add_paragraph("CHAPTER 1: Network Fundamentals").runs[0].bold = True
        for i in range(4):
            ddoc.add_paragraph().add_run().add_picture(str(tiny_logo), width=Inches(0.8))
            ddoc.add_paragraph(f"Networking paragraph {i + 1} explaining packet routing and layered protocols cleanly.")
        ddoc.add_paragraph().add_run().add_picture(str(real_diagram), width=Inches(4.0))
        docx_path = self.tmp / "LogoFilterTest.docx"
        ddoc.save(str(docx_path))

        raw_docx = extract_any(docx_path, temp_images_dir=self.tmp / "imgs_docx", converted_dir=self.tmp / "conv")
        sdoc_docx = structure_document(raw_docx)
        docx_figs = [b for ch in sdoc_docx.chapters for b in ch.blocks if b.block_type == "image"]
        self.assertEqual(len(docx_figs), 1)
        self.assertTrue(docx_figs[0].caption.startswith("Figure 1.1"))

    def test_scorecard_flags_low_retention_empty_chapters_and_gibberish(self):
        """Scorecard reliably flags retention < 90%, empty chapters (<20 words / 0 body), and garbled tokens."""
        raw_doc = RawDocument(
            source_filename="synthetic.txt",
            inferred_subject_title="Synthetic QA",
            chapters=[
                ChapterRawChunk(
                    chapter_number=1,
                    chapter_title="Short Chapter",
                    blocks=[
                        RawBlock(
                            block_id=1,
                            type="paragraph",
                            text=" ".join(["word"] * 100),
                        )
                    ],
                )
            ],
        )
        sdoc = StructuredDocument(
            subject_title="Synthetic QA",
            source_filename="synthetic.txt",
            chapters=[
                StructuredChapter(
                    chapter_number=1,
                    chapter_title="Short Chapter",
                    blocks=[
                        ContentBlock(block_type="h1", text="1.1 Tiny Section", numbering="1.1"),
                        ContentBlock(block_type="body", text="Too short with 'GAU( and )RUWKH and xwvzgh."),
                    ],
                )
            ],
        )
        gib_cnt, samples = scan_output_gibberish(sdoc)
        self.assertGreaterEqual(gib_cnt, 3)
        self.assertTrue(any("GAU" in s for s in samples))

        rep = compute_integrity_report(raw_doc, sdoc)
        self.assertLess(rep["retention_pct"], 90.0)
        self.assertTrue(rep["below_threshold"])
        self.assertIn(1, rep["empty_chapters"])
        self.assertFalse(rep["qa_passed"])
        self.assertIn("[SCORE] Words Retained:", rep["score_line"])
        self.assertIn("Unmatched/Fabricated Blocks:", rep["score_line"])

    def test_typography_normalization_hyphenation_and_cross_page_stitch(self):
        """Ligatures, smart quotes, NBSP, hyphenated wraps, and cross-page paragraph stitching work accurately."""
        from src.extractor import merge_hyphen_break, normalize_typography

        # 1. Ligatures, smart quotes, NBSP
        raw_txt = "\u201cEf\ufb01cient\u201d\xa0\ufb02ow and o\ufb00set in \u2018dietetics\u2019"
        self.assertEqual(normalize_typography(raw_txt), '"Efficient" flow and offset in \'dietetics\'')

        # 2. Soft hyphenation merge vs real hyphenated compound preservation
        self.assertEqual(merge_hyphen_break("Balanced nutri-", "tion supports recovery."), "Balanced nutrition supports recovery.")
        self.assertEqual(merge_hyphen_break("Our self-", "learning guide helps students."), "Our self-learning guide helps students.")

        # 3. Cross-page paragraph stitching in a real 2-page PDF
        pdf_path = self.tmp / "CrossPageStitch.pdf"
        doc = pymupdf.open()
        p1 = doc.new_page(width=595, height=842)
        p1.insert_text((60, 80), "CHAPTER 1: Preventive Health", fontsize=16, fontname="hebo")
        p1.insert_text(
            (60, 740),
            "Preventive healthcare emphasizes early nutritional screening and community",
            fontsize=11,
        )
        p2 = doc.new_page(width=595, height=842)
        p2.insert_text(
            (60, 100),
            "education to reduce chronic disease incidence across vulnerable populations.",
            fontsize=11,
        )
        doc.save(str(pdf_path))
        doc.close()

        raw = extract_any(pdf_path, temp_images_dir=self.tmp / "imgs", converted_dir=self.tmp / "conv")
        sdoc = structure_document(raw)
        bodies = [b.text for b in sdoc.chapters[0].blocks if b.block_type == "body"]
        self.assertEqual(len(bodies), 1, f"Expected stitched single paragraph, got: {bodies}")
        self.assertIn("community education to reduce chronic disease", bodies[0])

    def test_hybrid_table_cleanup_reading_order_and_multipage_header_dedup(self):
        """Empty trailing rows/cols are stripped, reading order preserved, and multi-page headers deduplicated."""
        from src.extractor import clean_table_rows

        dirty = [
            ["Nutrient", "Source", ""],
            ["Iron", "Spinach", ""],
            ["Nutrient", "Source", ""],  # repeated header
            ["Calcium", "Milk", ""],
            ["", "", ""],
        ]
        cleaned = clean_table_rows(dirty)
        self.assertEqual(cleaned, [["Nutrient", "Source"], ["Iron", "Spinach"], ["Calcium", "Milk"]])

        # Multi-page PDF table with repeated header + surrounding paragraphs in reading order
        pdf_path = self.tmp / "MultiPageTable.pdf"
        doc = pymupdf.open()

        def _draw_tbl(pg, y_start, rows):
            x0, x1, x2 = 60, 220, 480
            rh = 24
            for ri, (c1, c2) in enumerate(rows):
                y0, y1 = y_start + ri * rh, y_start + (ri + 1) * rh
                pg.draw_rect(pymupdf.Rect(x0, y0, x1, y1), color=(0, 0, 0), width=0.8)
                pg.draw_rect(pymupdf.Rect(x1, y0, x2, y1), color=(0, 0, 0), width=0.8)
                pg.insert_text((x0 + 6, y0 + 16), c1, fontsize=10)
                pg.insert_text((x1 + 6, y0 + 16), c2, fontsize=10)

        p1 = doc.new_page(width=595, height=842)
        p1.insert_text((60, 80), "CHAPTER 1: Essential Minerals", fontsize=16, fontname="hebo")
        p1.insert_text((60, 115), "Minerals regulate enzyme systems and fluid balance throughout the human body.", fontsize=11)
        _draw_tbl(p1, 150, [("Mineral", "Primary Source"), ("Iron", "Green leafy vegetables"), ("Calcium", "Dairy products")])

        p2 = doc.new_page(width=595, height=842)
        _draw_tbl(p2, 90, [("Mineral", "Primary Source"), ("Iodine", "Iodized salt"), ("Zinc", "Whole grains")])
        p2.insert_text((60, 200), "Balanced meals ensure adequate mineral intake across all age groups.", fontsize=11)
        doc.save(str(pdf_path))
        doc.close()

        raw = extract_any(pdf_path, temp_images_dir=self.tmp / "imgs", converted_dir=self.tmp / "conv")
        sdoc = structure_document(raw)
        blks = sdoc.chapters[0].blocks
        types = [b.block_type for b in blks]
        # Exact reading order: intro body -> merged single table -> closing body
        self.assertEqual(types, ["body", "table", "body"])
        tbl_rows = blks[1].table_data
        # Repeated header ("Mineral", "Primary Source") deduplicated into 1 header + 4 data rows = 5 rows
        self.assertEqual(len(tbl_rows), 5)
        self.assertEqual(tbl_rows[0], ["Mineral", "Primary Source"])
        self.assertEqual([r[0] for r in tbl_rows[1:]], ["Iron", "Calcium", "Iodine", "Zinc"])

    def test_zero_hallucination_omits_missing_sections_and_grounds_all_blocks(self):
        """Missing Objectives/MCQs/Answer Keys are omitted cleanly, captions are never invented, and grounding passes."""
        from src.ai_structurer import verify_source_grounding

        raw_doc = RawDocument(
            source_filename="clean_notes.txt",
            inferred_subject_title="Soil Science Basics",
            chapters=[
                ChapterRawChunk(
                    chapter_number=1,
                    chapter_title="Soil Composition",
                    blocks=[
                        RawBlock(
                            block_id=1,
                            type="paragraph",
                            text="Soil consists of mineral particles, organic humus, water, and trapped air pockets that sustain plant roots.",
                        ),
                        RawBlock(
                            block_id=2,
                            type="paragraph",
                            text="Loamy soil balances sand, silt, and clay proportions to retain moisture while allowing healthy drainage.",
                        ),
                        RawBlock(
                            block_id=3,
                            type="image",
                            image_path=str(self.tmp / "soil.png"),
                            image_width_px=400,
                            image_height_px=240,
                        ),
                        RawBlock(
                            block_id=4,
                            type="table",
                            table_data=[["Layer", "Description"], ["Topsoil", "Rich in organic matter"]],
                        ),
                    ],
                )
            ],
        )
        sdoc = structure_document(raw_doc)
        ch = sdoc.chapters[0]
        # No fabricated Learning Objectives, MCQs, or Answer Keys
        self.assertEqual(ch.learning_objectives, [])
        self.assertFalse(ch.objectives_generated_by_ai)
        self.assertEqual(ch.mcqs, [])
        self.assertEqual(sdoc.answer_keys, [])
        # No invented captions ("Illustration of ...", "Conceptual illustration", "Summary table")
        img_blk = next(b for b in ch.blocks if b.block_type == "image")
        tbl_blk = next(b for b in ch.blocks if b.block_type == "table")
        self.assertEqual(img_blk.caption, "Figure 1.1")
        self.assertEqual(tbl_blk.caption, "Table 1.1")
        # Summary strictly grounded verbatim inside Chapter 1
        self.assertTrue(ch.summary_paragraphs)
        self.assertEqual(sdoc.integrity_report["unmatched_blocks"], 0)
        self.assertTrue(sdoc.integrity_report["grounding_passed"])
        self.assertEqual(sdoc.integrity_report["grounding_line"], "[GROUNDING] Unmatched/Fabricated Blocks: 0")

        # Now inject a fabricated summary sentence and verify grounding catches it immediately
        sdoc.chapters[0].summary_paragraphs.append("Quantum entanglement accelerates topsoil mineralization in arid deserts.")
        g_fail = verify_source_grounding(raw_doc, sdoc)
        self.assertGreaterEqual(g_fail["unmatched_blocks"], 1)
        self.assertFalse(g_fail["grounding_passed"])
        self.assertIn("[GROUNDING] Unmatched/Fabricated Blocks: 1", g_fail["grounding_line"])

    def test_answer_key_and_references_do_not_create_empty_chapter(self):
        """Standalone Answer Key / Solutions / References at EOF attach to previous chapter with Empty Ch: 0."""
        from src.extractor import StyleHint

        raw_doc = RawDocument(
            source_filename="three_chapters_with_ak.pdf",
            inferred_subject_title="Data Structures Guide",
            chapters=[
                ChapterRawChunk(
                    chapter_number=1,
                    chapter_title="Arrays and Lists",
                    blocks=[
                        RawBlock(
                            block_id=1,
                            type="paragraph",
                            text=(
                                "Arrays store contiguous elements in memory for constant-time indexed access across "
                                "numerical, text, and scientific computing workloads in modern programming languages."
                            ),
                        ),
                    ],
                ),
                ChapterRawChunk(
                    chapter_number=2,
                    chapter_title="Stacks and Queues",
                    blocks=[
                        RawBlock(
                            block_id=2,
                            type="paragraph",
                            text=(
                                "Stacks follow last-in first-out ordering while queues follow first-in first-out "
                                "scheduling for task buffers, printer spools, and breadth-first graph traversal."
                            ),
                        ),
                    ],
                ),
                ChapterRawChunk(
                    chapter_number=3,
                    chapter_title="Trees and Graphs",
                    blocks=[
                        RawBlock(
                            block_id=3,
                            type="paragraph",
                            text="Binary search trees maintain sorted keys for logarithmic lookup, insertion, and ordered traversal operations.",
                        ),
                        RawBlock(block_id=4, type="paragraph", text="Multiple Choice Questions", style_hint=StyleHint(is_bold=True)),
                        RawBlock(
                            block_id=5,
                            type="paragraph",
                            text="1. Which traversal visits root between left and right subtrees? a) Preorder b) Inorder c) Postorder d) Level order",
                        ),
                    ],
                ),
                ChapterRawChunk(
                    chapter_number=4,
                    chapter_title="Answer Key",
                    blocks=[
                        RawBlock(block_id=6, type="paragraph", text="1. (b)"),
                    ],
                ),
                ChapterRawChunk(
                    chapter_number=5,
                    chapter_title="References",
                    blocks=[
                        RawBlock(block_id=7, type="paragraph", text="Cormen et al., Introduction to Algorithms, MIT Press."),
                    ],
                ),
                ChapterRawChunk(
                    chapter_number=6,
                    chapter_title="Appendix A",
                    blocks=[
                        RawBlock(block_id=8, type="paragraph", text="Big-O complexity cheat sheet for common operations."),
                    ],
                ),
            ],
        )
        sdoc = structure_document(raw_doc)
        # Must remain 3 chapters (NOT 4 or 5!)
        self.assertEqual(len(sdoc.chapters), 3)
        self.assertEqual([c.chapter_number for c in sdoc.chapters], [1, 2, 3])
        # Empty Chapters must be 0 and grounding must pass cleanly
        self.assertEqual(sdoc.integrity_report["empty_chapters"], [])
        self.assertEqual(sdoc.integrity_report["unmatched_blocks"], 0)
        # Answer Key attached cleanly to Chapter 3's MCQ
        self.assertEqual(len(sdoc.chapters[2].mcqs), 1)
        self.assertIn("b)", sdoc.chapters[2].mcqs[0].answer.lower())
        # References preserved inside Chapter 3 (zero-drop)
        ch3_text = " ".join(b.text for b in sdoc.chapters[2].blocks)
        self.assertIn("Introduction to Algorithms", ch3_text)


if __name__ == "__main__":
    unittest.main()
