"""已排好版（有圖形物件）的考卷：保留空白作答行與原標題，只換版面。"""
import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.shared import Inches
from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import app  # noqa: E402


class PreservedLayoutTest(unittest.TestCase):
    def test_blank_lines_and_own_title_are_kept(self):
        with tempfile.TemporaryDirectory() as folder:
            folder = Path(folder)
            Image.new("RGB", (40, 40)).save(folder / "a.png")
            source = Document()
            for text in ("測試國民小學 期末評量", "1. 計算", "", "", "", "2. 作圖"):
                source.add_paragraph(text)
            source.add_picture(str(folder / "a.png"), width=Inches(1))
            source.save(folder / "src.docx")
            profile = app.load_profiles()["b4-vertical"]
            stats = app.build_exam_docx(folder / "src.docx", folder / "out.docx", profile, {})
            result = Document(str(folder / "out.docx"))
            self.assertTrue(stats["preserved"])
            self.assertEqual([p.text for p in result.paragraphs], [p.text for p in source.paragraphs])
            self.assertEqual(len(result.tables), 0)
            self.assertEqual(result.sections[0].page_width.twips, profile.width)

    def test_surplus_blank_lines_before_closing_note_are_trimmed(self):
        document = Document()
        for text in ["1. 應用題"] + [""] * 16 + ["寫完請檢查！"]:
            document.add_paragraph(text)
        self.assertEqual(app.trim_closing_blank_lines(document), 16 - app.CLOSING_BLANK_LINES)
        self.assertEqual(len(document.paragraphs), app.CLOSING_BLANK_LINES + 2)

    def test_blank_lines_before_a_question_are_kept(self):
        document = Document()
        for text in ["1. 計算"] + [""] * 16 + ["2. 請說明理由"]:
            document.add_paragraph(text)
        self.assertEqual(app.trim_closing_blank_lines(document), 0)


if __name__ == "__main__":
    unittest.main()
