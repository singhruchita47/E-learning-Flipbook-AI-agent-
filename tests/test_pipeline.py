"""Automated verification suite for AISECT Learn Flip-Book Formatter Agent."""

from __future__ import annotations

import json
import types as pytypes
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from src.ai_structurer import (
    MCQItem,
    heuristic_structure_chapter,
    structure_document,
)
from src.config import (
    BRAND_BLACK,
    BRAND_BLUE,
    BRAND_ORANGE,
    BRAND_WHITE,
    HEX_BLUE,
    HEX_ORANGE,
    MARGIN_LEFT_DXA,
    OUTPUT_DIR,
    PAGE_WIDTH_DXA,
    to_sentence_case,
    to_smart_title_case,
    to_uppercase,
)
from src.extractor import ChapterRawChunk, RawBlock, StyleHint, extract_docx


class TestCasingHelpers(unittest.TestCase):
    def test_uppercase(self):
        self.assertEqual(to_uppercase("Intellectual Property Rights"), "INTELLECTUAL PROPERTY RIGHTS")

    def test_smart_title_case(self):
        self.assertEqual(
            to_smart_title_case("1.1 protection of intellectual property and rights in india"),
            "1.1 Protection of Intellectual Property and Rights in India",
        )
        self.assertEqual(
            to_smart_title_case("a brief introduction to wto and trips"),
            "A Brief Introduction to WTO and TRIPS",
        )

    def test_sentence_case(self):
        self.assertEqual(
            to_sentence_case("1.1.1 THE ROLE OF WIPO IN INDIA"),
            "1.1.1 The role of WIPO in India",
        )
        self.assertEqual(
            to_sentence_case("Rights Granted Under the Patents Act"),
            "Rights granted under the patents act",
        )


class TestExtractionAndStructuring(unittest.TestCase):
    SAMPLE_DOCX = Path("input/20. Intellectual Property Rights.docx")

    def test_extractor_preserves_chapters_images_and_tables(self):
        raw = extract_docx(self.SAMPLE_DOCX)
        self.assertEqual(raw.inferred_subject_title, "Intellectual Property Rights")
        self.assertEqual(len(raw.chapters), 5)
        self.assertEqual(raw.total_images_extracted, 55)
        self.assertEqual(raw.low_res_images_count, 6)
        self.assertIsNotNone(raw.cover_image_path)
        table_blocks = [b for ch in raw.chapters for b in ch.blocks if b.type == "table"]
        self.assertEqual(len(table_blocks), 1)
        self.assertEqual(len(table_blocks[0].table_data), 6)

    def test_offline_structuring_preserves_verbatim_body_and_blocks(self):
        chunk = ChapterRawChunk(
            chapter_number=1,
            chapter_title="Test Chapter",
            blocks=[
                RawBlock(block_id=10, type="paragraph", text="1.1 Introduction", style_hint=StyleHint(is_bold=True)),
                RawBlock(
                    block_id=11,
                    type="paragraph",
                    text="This exact educational sentence contains detailed legal doctrine that must never be summarized away by any model.",
                ),
                RawBlock(
                    block_id=12,
                    type="paragraph",
                    text="A second paragraph should also be preserved verbatim.",
                ),
                RawBlock(
                    block_id=13,
                    type="image",
                    image_path="output/temp_images/img_002.png",
                    image_width_px=250,
                    image_height_px=150,
                    is_low_res=True,
                ),
            ],
        )
        chap = heuristic_structure_chapter(chunk)
        bodies = [b.text for b in chap.blocks if b.block_type == "body"]
        self.assertEqual(len(bodies), 2)
        self.assertIn("detailed legal doctrine that must never be summarized", bodies[0])
        self.assertIn("second paragraph should also be preserved", bodies[1])
        imgs = [b for b in chap.blocks if b.block_type == "image"]
        self.assertTrue(imgs[0].is_low_res)
        self.assertEqual(imgs[0].caption, "Figure 1.1")

    def test_structure_document_runs_offline_without_api_key(self):
        raw = extract_docx(self.SAMPLE_DOCX)
        raw.chapters = raw.chapters[:1]
        with patch.dict("os.environ", {}, clear=True):
            structured = structure_document(raw, use_ai=True)
            self.assertFalse(structured.used_ai)
            self.assertEqual(len(structured.chapters), 1)
            self.assertTrue(structured.model_name.startswith("aisect-offline"))


class TestFormattedDocxCompliance(unittest.TestCase):
    FORMATTED_DOCX = OUTPUT_DIR / "20. Intellectual Property Rights_Formatted.docx"
    FLIPBOOK_PDF = OUTPUT_DIR / "20. Intellectual Property Rights_FlipBook.pdf"

    def test_formatted_docx_and_pdf_exist_and_comply_with_xml_rules(self):
        if not self.FORMATTED_DOCX.exists():
            self.skipTest("Run main.py first to generate formatted output.")

        doc = Document(str(self.FORMATTED_DOCX))
        sec = doc.sections[0]

        # A4 and margins
        self.assertAlmostEqual(sec.page_width.cm, 21.0, places=1)
        self.assertAlmostEqual(sec.page_height.cm, 29.7, places=1)
        self.assertAlmostEqual(sec.top_margin.cm, 2.54, places=2)
        self.assertAlmostEqual(sec.bottom_margin.cm, 2.54, places=2)
        self.assertAlmostEqual(sec.left_margin.cm, 2.54, places=2)
        self.assertAlmostEqual(sec.right_margin.cm, 2.54, places=2)
        self.assertAlmostEqual(sec.header_distance.cm, 0.5, places=2)
        self.assertAlmostEqual(sec.footer_distance.cm, 0.5, places=2)
        self.assertTrue(sec.different_first_page_header_footer)

        # Header banner XML check
        hdr_tbl = sec.header.tables[0]._tbl
        hdr_w = int(hdr_tbl.tblPr.find(qn("w:tblW")).get(qn("w:w")))
        hdr_ind = int(hdr_tbl.tblPr.find(qn("w:tblInd")).get(qn("w:w")))
        self.assertEqual(hdr_w, PAGE_WIDTH_DXA)
        self.assertEqual(hdr_ind, -MARGIN_LEFT_DXA)

        hdr_shd = hdr_tbl.findall(f".//{qn('w:shd')}")[0].get(qn("w:fill"))
        self.assertEqual(hdr_shd, HEX_ORANGE)
        hdr_bot = hdr_tbl.tblPr.find(qn("w:tblBorders")).find(qn("w:bottom"))
        self.assertEqual(hdr_bot.get(qn("w:color")), HEX_BLUE)
        self.assertEqual(hdr_bot.get(qn("w:sz")), "34")

        # Footer PAGE field check
        ftr_xml = sec.footer.tables[0]._tbl.xml
        self.assertIn("PAGE", ftr_xml)

        # Cover title check
        cover_runs = [
            r
            for p in doc.paragraphs[:15]
            for r in p.runs
            if "INTELLECTUAL PROPERTY RIGHTS" in r.text and r.font.size == Pt(36)
        ]
        self.assertTrue(len(cover_runs) >= 1)
        self.assertEqual(cover_runs[0].font.color.rgb, BRAND_WHITE)
        self.assertTrue(cover_runs[0].font.bold)

        # Verify zero placeholder text and presence of completion banners
        all_table_text = "\n".join(
            cell.text for tbl in doc.tables for row in tbl.rows for cell in row.cells
        )
        self.assertNotIn("[VISUAL DIAGRAM PLACEHOLDER:", all_table_text)
        self.assertIn("Hurray! You Have Finished Chapter 1:", all_table_text)
        self.assertIn("Hurray! You Have Finished Chapter 5:", all_table_text)

        # cantSplit on content tables
        for tbl in doc.tables:
            for row in tbl.rows:
                self.assertIsNotNone(row._tr.trPr.find(qn("w:cantSplit")))

        # PDF output check
        self.assertTrue(self.FLIPBOOK_PDF.exists())
        self.assertGreater(self.FLIPBOOK_PDF.stat().st_size, 50_000)


if __name__ == "__main__":
    unittest.main()
