"""Synthetic pages for W-7. No real study or office installation is necessary."""
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

from docx import Document
from docx.shared import RGBColor
from pypdf import PdfWriter
from pypdf.generic import DecodedStreamObject, DictionaryObject, NameObject

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tools"))
import precheck_layout as layout


class LayoutTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.word = self.root / "synthetic.docx"
        doc = Document()
        doc.add_paragraph("Study")
        table = doc.add_table(rows=2, cols=2)
        table.cell(0, 0).text = "1. Blank"
        table.cell(1, 0).text = "2. Item"
        table.cell(1, 1).text = "Check 12"
        doc.add_table(rows=1, cols=1).cell(0, 0).text = "Bottom"
        doc.save(self.word)

    def pdf(self, texts):
        writer = PdfWriter()
        for i, text in enumerate(texts):
            page = writer.add_blank_page(width=600, height=840)
            font = DictionaryObject({NameObject("/Type"): NameObject("/Font"),
                                     NameObject("/Subtype"): NameObject("/Type1"),
                                     NameObject("/BaseFont"): NameObject("/Helvetica")})
            page[NameObject("/Resources")] = DictionaryObject({
                NameObject("/Font"): DictionaryObject({NameObject("/F1"): writer._add_object(font)})})
            stream = DecodedStreamObject()
            content = f"BT /F1 12 Tf 60 700 Td ({text}) Tj ET\n"
            if i:
                content += f"BT /F1 12 Tf 295 40 Td ({i}) Tj ET\n"
            stream.set_data(content.encode("ascii"))
            page[NameObject("/Contents")] = writer._add_object(stream)
        target = self.root / "test.pdf"
        writer.write(target)
        return target

    def test_exact_text_checks_all_pages_and_split_response(self):
        pdf = self.pdf(["Study 1. Blank", "2. Item Check", "12 Bottom"])
        result = layout.compare(self.word, pdf)
        self.assertTrue(result["passed"])
        self.assertEqual(result["detail_pages"], [2, 3])
        self.assertIn("改頁をまたぐ記載", result["pages"][1]["focus"])
        self.assertEqual(layout.compare(self.word, pdf, True)["detail_pages"], [1, 2, 3])
        with patch.object(layout, "convert", return_value=(self.word, pdf)):
            preview = layout.inspect(self.word)
        try:
            self.assertTrue(layout.available(preview))
            self.assertEqual(set(preview["images"]), {"overview-1.png", "detail-2.png", "detail-3.png"})
        finally:
            layout.release(preview)
        self.assertFalse(Path(preview["folder"]).exists())

    def test_missing_extra_reordered_empty_or_changed_text_fail(self):
        for pieces in (["Study 1. Blank", "2. Item Check 12"], ["Study 1. Blank", "2. Item Check 21 Bottom"],
                       ["Study 1. Blank", "2. Item Check 12 Bottom X"], ["Study 1. Blank", "", "2. Item Check 12 Bottom"],
                       ["Study 1. Blank", "Bottom", "2. Item Check 12"]):
            with self.subTest(pieces=pieces):
                self.assertFalse(layout.compare(self.word, self.pdf(pieces))["passed"])

    def test_white_and_hidden_text_escalate_without_claiming_visual_review(self):
        doc = Document(self.word)
        doc.tables[0].cell(1, 1).paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
        doc.save(self.word)
        report = layout.compare(self.word, self.pdf(["Study 1. Blank", "2. Item Check 12 Bottom"]))
        self.assertTrue(report["passed"])
        self.assertEqual(report["detail_pages"], [1, 2])
        self.assertTrue(report["warnings"])
        self.assertNotIn("visual_word_checked", report)

    def test_japanese_title_and_footer_are_always_inspected(self):
        doc = Document()
        doc.add_paragraph("研究課題名【試験】")
        doc.add_table(rows=1, cols=2).cell(0, 0).text = "項目名"
        doc.add_table(rows=1, cols=1).cell(0, 0).text = "下部枠"
        doc.save(self.word)
        pdf = self.pdf(["one", "two", "three"])
        spans = [([(text, 70, 720)], 840) for text in ("研究課題名【試験】", "項目名", "下部枠")]
        with patch.object(layout, "page_texts", return_value=spans):
            self.assertEqual(layout.compare(self.word, pdf)["detail_pages"], [1, 3])
