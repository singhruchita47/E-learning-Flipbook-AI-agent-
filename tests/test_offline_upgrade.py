"""Comprehensive tests for universal magic-byte ingestion, 100% offline structuring,
trainable scikit-learn classifier, and offline AISECT Copilot.
"""

from __future__ import annotations

import shutil
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import pymupdf
from PIL import Image

from src import chat_agent
from src.ai_structurer import (
    ContentBlock,
    StructuredChapter,
    StructuredDocument,
    _get_api_key,
    heuristic_structure_chapter,
    structure_document,
)
from src.extractor import (
    ChapterRawChunk,
    RawBlock,
    StyleHint,
    collapse_repeated_text,
    infer_subject_title_smart,
    is_readable_page_text,
    safe_rmtree,
    safe_unlink,
)
from src.legacy_converter import clean_stem, extract_any, list_input_files, sniff_format
from src.offline_classifier import OfflineBlockClassifier, train_classifier
from src.page_mapper import PageInfo, PageMap
from src.pipeline import build_docx_only


class TestUniversalMagicByteIngestion(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = Path(tempfile.mkdtemp(prefix="aisect_ing_test_"))

    def tearDown(self) -> None:
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_sniff_format_without_extensions_and_misleading_dots(self):
        # 1. Extension-less DOCX with misleading dots
        src_docx = Path("input/20. Intellectual Property Rights.docx")
        extless_docx = self.tmp / "4. Pedagogy in ECE Nursery Education (P-5)"
        shutil.copy2(src_docx, extless_docx)
        self.assertEqual(sniff_format(extless_docx), "docx")
        self.assertEqual(clean_stem(extless_docx.name), "4. Pedagogy in ECE Nursery Education (P-5)")

        # 2. Extension-less legacy .doc
        src_doc = Path("input/4. Pedagogy in ECE Nursery Education (P-5).doc")
        if src_doc.exists():
            extless_doc = self.tmp / "Legacy.Manuscript.Without.Ext"
            shutil.copy2(src_doc, extless_doc)
            self.assertEqual(sniff_format(extless_doc), "doc")

        # 3. Extension-less PDF
        pdf_path = self.tmp / "5. Unit One (No Ext)"
        pdf_doc = pymupdf.open()
        page = pdf_doc.new_page()
        page.insert_text((72, 72), "CHAPTER 1: Foundations of AISECT", fontsize=18)
        page.insert_text((72, 110), "1.1 Overview", fontsize=14)
        page.insert_text((72, 135), "This is a body paragraph inside a PDF file without an extension.", fontsize=11)
        pdf_doc.save(str(pdf_path))
        pdf_doc.close()
        self.assertEqual(sniff_format(pdf_path), "pdf")

        # 4. Extension-less TXT & Markdown & RTF
        txt_path = self.tmp / "1. Notes (Plain)"
        txt_path.write_text("CHAPTER 1: Plain Text\n\n1.1 Intro\nHello world in plain text.", encoding="utf-8")
        self.assertEqual(sniff_format(txt_path), "txt")

        md_path = self.tmp / "2. Notes (Markdown)"
        md_path.write_text("# Chapter 1: Markdown Guide\n\n**Key Concept**\n\n- Bullet one\n- Bullet two\n", encoding="utf-8")
        self.assertEqual(sniff_format(md_path), "md")

        rtf_path = self.tmp / "3. Notes (RTF)"
        rtf_path.write_text(r"{\rtf1\ansi {\b CHAPTER 1: Rich Text}\par This is RTF body text.\par}", encoding="cp1252")
        self.assertEqual(sniff_format(rtf_path), "rtf")

        # 5. Binary garbage -> unknown
        bin_path = self.tmp / "random.bin"
        bin_path.write_bytes(b"\x00\x01\x02\xff\xfe\x00\x19\x88" * 20)
        self.assertEqual(sniff_format(bin_path), "unknown")

        found = {p.name for p in list_input_files(self.tmp)}
        self.assertIn(extless_docx.name, found)
        self.assertIn(pdf_path.name, found)
        self.assertIn(txt_path.name, found)
        self.assertIn(md_path.name, found)
        self.assertIn(rtf_path.name, found)
        self.assertNotIn("random.bin", found)

    def test_extract_any_pdf_with_headings_body_and_image(self):
        img_file = self.tmp / "diagram.png"
        Image.new("RGB", (400, 220), color=(30, 100, 180)).save(img_file)

        pdf_file = self.tmp / "Sample.Book.NoExt"
        doc = pymupdf.open()
        p = doc.new_page()
        p.insert_text((72, 60), "Early Childhood Education", fontsize=20, fontname="hebo")
        p.insert_text((72, 100), "UNIT - I: Child Development Basics", fontsize=16, fontname="hebo")
        p.insert_text((72, 140), "Learning Objectives", fontsize=13, fontname="hebo")
        p.insert_text((84, 162), "- Understand stages of early growth.", fontsize=11)
        p.insert_text((84, 180), "- Identify play-way methods.", fontsize=11)
        p.insert_text((72, 215), "1.1 Principles of Growth", fontsize=14, fontname="hebo")
        p.insert_text(
            (72, 240),
            "Growth and development follow cephalocaudal and proximodistal patterns across early childhood years.",
            fontsize=11,
        )
        p.insert_image(pymupdf.Rect(72, 270, 320, 410), filename=str(img_file))
        doc.save(str(pdf_file))
        doc.close()

        raw = extract_any(pdf_file, temp_images_dir=self.tmp / "imgs", converted_dir=self.tmp / "conv")
        self.assertEqual(len(raw.chapters), 1)
        self.assertEqual(raw.chapters[0].chapter_title, "Child Development Basics")
        self.assertGreaterEqual(raw.total_images_extracted, 1)

        structured = structure_document(raw, use_ai=False)
        self.assertFalse(structured.used_ai)
        ch = structured.chapters[0]
        self.assertEqual(len(ch.learning_objectives), 2)
        self.assertTrue(any(b.block_type == "h1" and "Principles of Growth" in b.text for b in ch.blocks))
        self.assertTrue(any(b.block_type == "body" and "cephalocaudal" in b.text for b in ch.blocks))
        self.assertTrue(any(b.block_type == "image" for b in ch.blocks))

        # Verify output builds cleanly into a valid DOCX
        out_docx = build_docx_only(structured, "Sample_Book_Test", use_cache=False)
        self.assertTrue(out_docx.exists())
        out_docx.unlink(missing_ok=True)

    def test_extract_any_rtf_and_txt_and_md(self):
        rtf = self.tmp / "RtfBook"
        rtf.write_text(
            r"{\rtf1\ansi {\b CHAPTER 1: Nutrition Basics}\par "
            r"{\b 1.1 Macronutrients}\par "
            r"Carbohydrates, proteins, and fats provide essential energy and structural building blocks.\par "
            r"{\b Summary}\par "
            r"Balanced intake of macronutrients supports healthy metabolism.\par}",
            encoding="cp1252",
        )
        raw_rtf = extract_any(rtf, temp_images_dir=self.tmp / "imgs", converted_dir=self.tmp / "conv")
        st_rtf = structure_document(raw_rtf)
        self.assertEqual(len(st_rtf.chapters), 1)
        self.assertTrue(any(b.block_type == "h1" for b in st_rtf.chapters[0].blocks))
        self.assertIn("Carbohydrates, proteins, and fats", st_rtf.chapters[0].blocks[1].text)
        self.assertEqual(len(st_rtf.chapters[0].summary_paragraphs), 1)

    def test_glued_duplicates_generic_title_exclusion_and_toc_junk_filtering(self):
        self.assertEqual(collapse_repeated_text("PARTICIPANT'S GUIDEPARTICIPANT'S GUIDE"), "PARTICIPANT'S GUIDE")
        self.assertEqual(
            collapse_repeated_text(
                "Communication Skills and Personality Development Communication Skills and Personality Development"
            ),
            "Communication Skills and Personality Development",
        )

        # Smart title scoring ignores generic labels & AISECT boilerplate
        blocks = [
            RawBlock(block_id=1, type="paragraph", text="PARTICIPANT'S GUIDEPARTICIPANT'S GUIDE", style_hint=StyleHint(is_bold=True, font_size_pt=26)),
            RawBlock(block_id=2, type="paragraph", text="AISECT Headquarters: SGSU Campus, NH-2, Bhopal", style_hint=StyleHint(font_size_pt=10)),
            RawBlock(block_id=3, type="paragraph", text="Communication Skills and Personality Development Communication Skills and Personality Development", style_hint=StyleHint(is_bold=True, font_size_pt=22, alignment="center")),
            RawBlock(block_id=4, type="paragraph", text="Contents", style_hint=StyleHint(is_bold=True, font_size_pt=16)),
        ]
        self.assertEqual(
            infer_subject_title_smart(blocks, "3. Communication Skills.docx"),
            "Communication Skills and Personality Development",
        )

        # Junk headings ("Contents", "1", "Participant's Guide") never enter structured TOC/blocks
        chunk = ChapterRawChunk(
            chapter_number=1,
            chapter_title="Participant's Guide",
            blocks=[
                RawBlock(block_id=1, type="paragraph", text="Contents", style_hint=StyleHint(is_bold=True, font_size_pt=18)),
                RawBlock(block_id=2, type="paragraph", text="1", style_hint=StyleHint(is_bold=True, font_size_pt=18)),
                RawBlock(block_id=3, type="paragraph", text="Participant's GuideParticipant's Guide", style_hint=StyleHint(is_bold=True, font_size_pt=20)),
                RawBlock(block_id=4, type="paragraph", text="1.1 Effective Listening", style_hint=StyleHint(is_bold=True, font_size_pt=16)),
                RawBlock(block_id=5, type="paragraph", text="Active listening improves interpersonal understanding across workplace teams.", style_hint=StyleHint(font_size_pt=11)),
            ],
        )
        chap = heuristic_structure_chapter(chunk)
        h_texts = [b.text for b in chap.blocks if b.block_type in ("h1", "h2", "h3")]
        self.assertEqual(h_texts, ["1.1 Effective Listening"])
        self.assertEqual(chap.chapter_title, "Chapter 1")

    def test_pdf_gibberish_detection_margin_headers_and_bg_image_filtering(self):
        ok, _ = is_readable_page_text("This chapter introduces the principles of balanced nutrition and dietary health for learners.")
        self.assertTrue(ok)
        bad, reason = is_readable_page_text(")RUWKHOLYHUFHOOV )RUWKHOLYHUFHOOV #XJ@KL !ZQ*TYU )RXWKLOH %DFNJURXQG &RUUXSWHG")
        self.assertFalse(bad)
        self.assertIn(reason, ("corrupted_font_encoding", "corrupted_symbol_ratio", "unreadable_word_distribution"))

        # Build a 4-page PDF with repeating top/bottom margin headers, full-page background image, and 1 gibberish page
        bg_img = self.tmp / "bg.png"
        Image.new("RGB", (600, 840), color=(245, 245, 245)).save(bg_img)
        pdf_path = self.tmp / "MessyBook.pdf"
        doc = pymupdf.open()
        for pno in range(1, 5):
            page = doc.new_page(width=595, height=842)
            page.insert_image(pymupdf.Rect(0, 0, 595, 842), filename=str(bg_img))
            page.insert_text((50, 35), "AISECT DRAFT HEADER", fontsize=9)
            page.insert_text((280, 815), f"{pno}", fontsize=9)
            if pno == 1:
                page.insert_text((60, 120), "Nutrition and Dietetics", fontsize=22, fontname="hebo")
                page.insert_text((60, 160), "CHAPTER 1: Balanced Diet", fontsize=16, fontname="hebo")
            elif pno == 2:
                page.insert_text((60, 120), "1.1 Macronutrients", fontsize=14, fontname="hebo")
                page.insert_text((60, 150), "Carbohydrates and proteins provide daily metabolic energy and cellular repair.", fontsize=11)
            elif pno == 3:
                # Corrupted font encoding gibberish page
                page.insert_text((60, 150), ")RUWKHOLYHUFHOOV )RUWKHOLYHUFHOOV )RUWKHOLYHUFHOOV )RUWKHOLYHUFHOOV", fontsize=11)
            else:
                page.insert_text((60, 150), "Vitamins and minerals support immune function and physiological regulation.", fontsize=11)
        doc.save(str(pdf_path))
        doc.close()

        raw = extract_any(pdf_path, temp_images_dir=self.tmp / "imgs", converted_dir=self.tmp / "conv")
        all_txt = "\n".join(b.text for ch in raw.chapters for b in ch.blocks if b.type == "paragraph")
        self.assertNotIn("AISECT DRAFT HEADER", all_txt)
        self.assertNotIn(")RUWKHOLYHUFHOOV", all_txt)
        self.assertIn("Carbohydrates and proteins", all_txt)
        self.assertIn("Vitamins and minerals", all_txt)
        # Full-page decorative background image repeated across pages should be filtered out
        self.assertEqual(raw.total_images_extracted, 0)

    def test_windows_safe_unlink_and_rmtree_handle_permission_errors(self):
        f = self.tmp / "locked.tmp"
        f.write_text("x", encoding="utf-8")
        calls = {"n": 0}
        orig_unlink = Path.unlink

        def flaky_unlink(self_p, missing_ok=False):
            if self_p == f and calls["n"] == 0:
                calls["n"] += 1
                raise PermissionError(32, "The process cannot access the file because it is being used")
            return orig_unlink(self_p, missing_ok=missing_ok)

        with patch.object(Path, "unlink", flaky_unlink):
            safe_unlink(f, retries=3, delay=0.01)
        self.assertFalse(f.exists())

        sub = self.tmp / "locked_dir"
        sub.mkdir()
        (sub / "a.txt").write_text("ok", encoding="utf-8")
        safe_rmtree(sub, retries=2, delay=0.01)
        self.assertFalse(sub.exists())


class TestOfflineStructurerAndClassifier(unittest.TestCase):
    def test_no_api_key_and_no_objective_swallowing(self):
        with patch.dict("os.environ", {}, clear=True), patch("src.ai_structurer.load_dotenv"):
            self.assertIsNone(_get_api_key("gemini-2.5-flash"))
        chunk = ChapterRawChunk(
            chapter_number=1,
            chapter_title="Pedagogy Basics",
            blocks=[
                RawBlock(block_id=1, type="paragraph", text="Learning Objectives", style_hint=StyleHint(is_bold=True, font_size_pt=13)),
                RawBlock(block_id=2, type="paragraph", text="• Identify child development milestones.", style_hint=StyleHint(is_list_item=True, list_type="bullet", font_size_pt=11)),
                RawBlock(block_id=3, type="paragraph", text="• Design joyful classroom activities.", style_hint=StyleHint(is_list_item=True, list_type="bullet", font_size_pt=11)),
                RawBlock(block_id=4, type="paragraph", text="kotlin Copy code", style_hint=StyleHint(font_size_pt=11)),
                # Unnumbered bold heading should cleanly exit objectives mode!
                RawBlock(block_id=5, type="paragraph", text="Play-Way Methodology", style_hint=StyleHint(is_bold=True, font_size_pt=15)),
                RawBlock(block_id=6, type="paragraph", text="Play is a natural medium through which preschool children explore language, motor coordination, and social cooperation.", style_hint=StyleHint(font_size_pt=11)),
                RawBlock(block_id=7, type="paragraph", text="Keywords", style_hint=StyleHint(is_bold=True, font_size_pt=13)),
                RawBlock(block_id=8, type="paragraph", text="Montessori, Sensory Play, Scaffolding", style_hint=StyleHint(font_size_pt=11)),
                RawBlock(block_id=9, type="paragraph", text="Multiple-Choice Questions", style_hint=StyleHint(is_bold=True, font_size_pt=13)),
                RawBlock(block_id=10, type="paragraph", text="1. Which method emphasizes learning through play?", style_hint=StyleHint(font_size_pt=11)),
                RawBlock(block_id=11, type="paragraph", text="a) Play-way method", style_hint=StyleHint(font_size_pt=11)),
                RawBlock(block_id=12, type="paragraph", text="b) Rote memorization", style_hint=StyleHint(font_size_pt=11)),
                RawBlock(block_id=13, type="paragraph", text="c) Silent reading", style_hint=StyleHint(font_size_pt=11)),
                RawBlock(block_id=14, type="paragraph", text="d) Dictation", style_hint=StyleHint(font_size_pt=11)),
                RawBlock(block_id=15, type="paragraph", text="Answer Key", style_hint=StyleHint(is_bold=True, font_size_pt=13)),
                RawBlock(block_id=16, type="paragraph", text="1. (a)", style_hint=StyleHint(font_size_pt=11)),
            ],
        )
        with patch.dict("os.environ", {}, clear=True):
            chap = heuristic_structure_chapter(chunk, doc_median_pt=11.0)
        self.assertEqual(len(chap.learning_objectives), 2)
        self.assertTrue(any(b.block_type in ("h1", "h2") and "Play-Way Methodology" in b.text for b in chap.blocks))
        self.assertTrue(any(b.block_type == "body" and "natural medium" in b.text for b in chap.blocks))
        self.assertFalse(any("Copy code" in b.text for b in chap.blocks))
        self.assertTrue(any(b.block_type == "callout" and "Key Terms" in (b.title or "") for b in chap.blocks))
        self.assertEqual(len(chap.mcqs), 1)
        self.assertEqual(chap.mcqs[0].answer, "a) Play-way method")

        # Zero dummy MCQs when manuscript has no MCQs
        no_mcq_chunk = ChapterRawChunk(
            chapter_number=2,
            chapter_title="Nutrition",
            blocks=[RawBlock(block_id=1, type="paragraph", text="Balanced diets supply essential nutrients.")],
        )
        chap2 = heuristic_structure_chapter(no_mcq_chunk, doc_median_pt=11.0)
        self.assertEqual(chap2.mcqs, [])

    def test_classifier_train_and_missing_fallback(self):
        # Missing model -> graceful fallback
        missing_clf = OfflineBlockClassifier(Path(tempfile.gettempdir()) / "nonexistent_aisect_model.joblib")
        self.assertFalse(missing_clf.is_ready)
        lbl, conf = missing_clf.predict_block("1.1 Introduction", StyleHint(is_bold=True, font_size_pt=16))
        self.assertIsNone(lbl)
        self.assertEqual(conf, 0.0)

        # Trained model exists or trains cleanly
        model_path = Path("models/aisect_tagger.joblib")
        if not model_path.exists():
            train_classifier(model_path=model_path)
        clf = OfflineBlockClassifier(model_path)
        self.assertTrue(clf.is_ready)
        lbl_h, conf_h = clf.predict_block("1.1 Introduction to Intellectual Property", StyleHint(is_bold=True, font_size_pt=18), 12.0)
        self.assertIn(lbl_h, ("h1", "h2"))
        self.assertGreater(conf_h, 0.5)


class TestOfflineCopilot(unittest.TestCase):
    def _sample_doc_and_map(self) -> tuple[StructuredDocument, PageMap]:
        doc = StructuredDocument(
            subject_title="Intellectual Property Rights",
            source_filename="test.docx",
            used_ai=False,
            chapters=[
                StructuredChapter(
                    chapter_number=1,
                    chapter_title="Foundations of IP",
                    learning_objectives=["Understand IP basics."],
                    blocks=[
                        ContentBlock(block_type="h1", text="1.1 Introduction", numbering="1.1"),
                        ContentBlock(
                            block_type="body",
                            text="Basically, it is important to note that intellectual property protects human creativity. Patents guard inventions. Trademarks protect brand identity.",
                        ),
                        ContentBlock(block_type="h2", text="1.1.1 Scope of protection", numbering="1.1.1"),
                        ContentBlock(block_type="bullet_list", text="In order to encourage innovation, legal monopolies are granted."),
                    ],
                    summary_paragraphs=[
                        "In this chapter we have discussed that IP rights protect intangible assets. Patents cover inventions while copyrights cover artistic works. Trademarks distinguish goods in trade."
                    ],
                )
            ],
        )
        pmap = PageMap(
            total_pages=5,
            pages={
                1: PageInfo(1, "cover"),
                2: PageInfo(2, "toc"),
                3: PageInfo(3, "chapter", 1, "separator", []),
                4: PageInfo(4, "chapter", 1, "content", [0, 1, 2, 3]),
                5: PageInfo(5, "chapter", 1, "summary", []),
            },
        )
        return doc, pmap

    def test_copilot_offline_commands(self):
        doc, pmap = self._sample_doc_and_map()

        # 1. Color heading on page 4
        r1 = chat_agent.run_chat_edit("Page 4 ka heading color blue karo", doc, [], pmap)
        self.assertFalse(r1.used_ai)
        self.assertTrue(r1.changed)
        self.assertEqual(r1.structured.chapters[0].blocks[0].text_color, "124395")
        self.assertEqual(r1.structured.chapters[0].blocks[2].text_color, "124395")

        # 2. Cover redesign
        r2 = chat_agent.run_chat_edit("cover page enhance karo", doc, [], pmap)
        self.assertTrue(r2.changed)
        self.assertEqual(r2.structured.cover_style, "premium")

        # 3. Shorten summary
        r3 = chat_agent.run_chat_edit("shorten summary", doc, [], pmap, ui_page=5)
        self.assertTrue(r3.changed)
        self.assertLess(len(r3.structured.chapters[0].summary_paragraphs[0]), len(doc.chapters[0].summary_paragraphs[0]))

        # 4. Add infographic box
        r4 = chat_agent.run_chat_edit("add infographic box on page 4", doc, [], pmap)
        self.assertTrue(r4.changed)
        self.assertTrue(any(b.block_type == "callout" and b.callout_style == "infographic" for b in r4.structured.chapters[0].blocks))

        # 5. Format bullet points
        r5 = chat_agent.run_chat_edit("format bullet points on page 4", doc, [], pmap)
        self.assertTrue(r5.changed)
        self.assertGreaterEqual(sum(1 for b in r5.structured.chapters[0].blocks if b.block_type == "bullet_list"), 2)

        # 6. Rename + uppercase + font size
        r6 = chat_agent.run_chat_edit("rename chapter 1 to Modern IP Law", doc, [], pmap)
        self.assertTrue(r6.changed)
        self.assertEqual(r6.structured.chapters[0].chapter_title, "Modern IP Law")

        r7 = chat_agent.run_chat_edit("uppercase headings on page 4", doc, [], pmap)
        self.assertTrue(r7.changed)
        self.assertIn("INTRODUCTION", r7.structured.chapters[0].blocks[0].text)

        r8 = chat_agent.run_chat_edit("decrease heading size on page 4", doc, [], pmap)
        self.assertTrue(r8.changed)
        self.assertEqual(r8.structured.chapters[0].blocks[0].block_type, "h2")


class TestProductionHardening(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = Path(tempfile.mkdtemp(prefix="aisect_hard_test_"))

    def tearDown(self) -> None:
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_smart_shift_decoder_preserves_clean_english_and_medical_acronyms(self):
        from src.extractor import _apply_cmap_delta, _repair_shifted_text

        # Clean English + medical acronyms must NEVER be altered
        clean = "Monitor BP, SBP, DBP, FPG, PP, DM, CHD, CAD, (HBV), (HCV), (HDV), BMI, ORS, TB, HIV, FSSAI, HFSS, CHO and (SFT)."
        self.assertEqual(_repair_shifted_text(clean), clean)

        # +29 shifted ligature word &RUQÀDNHV -> Cornflakes
        self.assertEqual(_apply_cmap_delta("&RUQ\xc0DNHV", 29), "Cornflakes")
        self.assertEqual(_apply_cmap_delta("+HSDWLWLV\x03%\x03YLUXV\x03\x0b+%9\x0c", 29), "Hepatitis B virus (HBV)")

        # -3 Caesar shifted medical acronyms in garbled cells
        self.assertEqual(_repair_shifted_text("VES"), "SBP")
        self.assertEqual(_repair_shifted_text("ISJ"), "FPG")
        self.assertEqual(_repair_shifted_text("FKG"), "CHD")
        self.assertEqual(_repair_shifted_text("ES"), "BP")

    def test_no_chapter_markers_wraps_as_chapter_one_and_eof_flush(self):
        # 1. File with NO chapter markers -> wrapped as Chapter 1 preserving all content
        md_file = self.tmp / "Machine Learning Notes.md"
        md_file.write_text(
            "# Machine Learning Notes\n\n"
            "## I. Supervised Learning\n\n"
            "Supervised learning trains models using labeled input-output pairs.\n\n"
            "- Linear Regression\n"
            "- Decision Trees\n\n"
            "| Algorithm | Task |\n"
            "| --- | --- |\n"
            "| SVM | Classification |\n",
            encoding="utf-8",
        )
        raw = extract_any(md_file, temp_images_dir=self.tmp / "imgs", converted_dir=self.tmp / "conv")
        sdoc = structure_document(raw)
        self.assertEqual(len(sdoc.chapters), 1)
        self.assertEqual(sdoc.chapters[0].chapter_number, 1)
        # Roman prefix 'I. ' stripped and starts at 1.1
        h1s = [b.text for b in sdoc.chapters[0].blocks if b.block_type == "h1"]
        self.assertEqual(h1s[0], "1.1 Supervised Learning")
        self.assertEqual(sum(1 for b in sdoc.chapters[0].blocks if b.block_type == "table"), 1)
        self.assertIsNotNone(sdoc.integrity_report)
        self.assertGreaterEqual(sdoc.integrity_report["retention_pct"], 85.0)

        # Canonical JSON schema validation
        canon = sdoc.to_canonical_dict()
        for key in ("title", "subtitle", "chapters", "answer_keys"):
            self.assertIn(key, canon)
        ch0 = canon["chapters"][0]
        for key in ("chapter_no", "title", "learning_objectives", "sections", "summary", "exercises", "mcqs"):
            self.assertIn(key, ch0)

        # 2. EOF short final chapter flush (like Chapter 17)
        txt_file = self.tmp / "ShortEnd.txt"
        txt_file.write_text(
            "CHAPTER 1: Opening Topic\n\n"
            "This opening chapter explains foundational principles clearly and concisely.\n\n"
            "CHAPTER 17: HFSS Foods and Their Implications\n\n"
            "High fat, salt, and sugar foods contribute to lifestyle disorders when consumed in excess.\n",
            encoding="utf-8",
        )
        raw2 = extract_any(txt_file, temp_images_dir=self.tmp / "imgs2", converted_dir=self.tmp / "conv2")
        sdoc2 = structure_document(raw2)
        self.assertEqual(len(sdoc2.chapters), 2)
        self.assertEqual(sdoc2.chapters[-1].chapter_number, 17)
        self.assertIn("HFSS", sdoc2.chapters[-1].chapter_title)

    def test_clean_headings_sublabels_diet_chart_and_no_placeholder_in_docx(self):
        from docx import Document as DocxDoc

        chunk = ChapterRawChunk(
            chapter_number=2,
            chapter_title="Clinical Diets",
            blocks=[
                RawBlock(block_id=1, type="paragraph", text="a. Balanced Nutrition", style_hint=StyleHint(is_bold=True, font_size_pt=15)),
                RawBlock(block_id=2, type="paragraph", text="1200 Kcal Diet Chart", style_hint=StyleHint(is_bold=True, font_size_pt=14)),
                RawBlock(block_id=3, type="paragraph", text="Proteins:-", style_hint=StyleHint(is_bold=True, font_size_pt=14)),
                RawBlock(block_id=4, type="paragraph", text="C. Micronutrient Balance", style_hint=StyleHint(is_bold=True, font_size_pt=14)),
                RawBlock(block_id=5, type="paragraph", text="Balanced diets supply essential macronutrients and micronutrients for optimal health.", style_hint=StyleHint(font_size_pt=11)),
                RawBlock(block_id=6, type="image", image_path=str(self.tmp / "missing_img.png"), image_width_px=200, image_height_px=120, is_low_res=True),
            ],
        )
        chap = heuristic_structure_chapter(chunk, doc_median_pt=11.0)
        headings = [(b.block_type, b.text) for b in chap.blocks if b.block_type in ("h1", "h2", "h3", "h4")]
        # First real section MUST start at 2.1, with 'a. ' stripped
        self.assertEqual(headings[0], ("h1", "2.1 Balanced Nutrition"))
        # '1200 Kcal Diet Chart' and 'Proteins:-' must NOT become headings (zero-drop -> kept as body)
        self.assertFalse(any("Diet Chart" in h[1] or "Proteins:-" in h[1] for h in headings))
        # 'C. ' stripped from sub-heading
        self.assertTrue(any("Micronutrient balance" in h[1] and not h[1].endswith("C. Micronutrient balance") for h in headings))
        self.assertTrue(any(b.block_type == "body" and "1200 Kcal Diet Chart" in b.text for b in chap.blocks))

        # Built DOCX must NEVER emit [VISUAL DIAGRAM PLACEHOLDER] text
        sdoc = StructuredDocument(subject_title="Nutrition Guide", source_filename="nutr.txt", chapters=[chap])
        out_docx = self.tmp / "nutr_out.docx"
        from src.doc_builder import build_formatted_docx

        build_formatted_docx(sdoc, out_docx)
        d = DocxDoc(str(out_docx))
        all_txt = "\n".join(p.text for p in d.paragraphs) + "\n" + "\n".join(
            c.text for t in d.tables for r in t.rows for c in r.cells
        )
        self.assertNotIn("[VISUAL DIAGRAM PLACEHOLDER", all_txt)

    def test_zero_paid_api_dependencies_in_runtime_code(self):
        forbidden = ("google-genai", "from google import genai", "import openai", "import anthropic")
        for py_file in [Path("app.py"), Path("main.py"), *Path("src").glob("*.py")]:
            txt = py_file.read_text(encoding="utf-8")
            for bad in forbidden:
                self.assertNotIn(bad, txt, f"Found forbidden paid API reference {bad!r} in {py_file}")


if __name__ == "__main__":
    unittest.main()
