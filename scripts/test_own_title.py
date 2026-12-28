"""原檔已有學校固定格式的標題時：照原樣保留，不再多加一個系統表頭。"""
import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, Twips
from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import app  # noqa: E402

PROFILES = app.load_profiles()
QUESTIONS = ["一、選擇題（每題二分）", "1. 下列何者正確？", "2. 請寫出答案"]
TITLE_ROWS = [
    ["測試市測試國民小學\n一百一十五學年度上學期期中評量", "科別", "命題教師", "四年  班", "座號"],
    ["", "國語", "", "學生姓名", ""],
]


def set_page(document, width, height, margin=720):
    section = document.sections[0]
    section.page_width, section.page_height = Twips(width), Twips(height)
    section.left_margin = section.right_margin = Twips(margin)
    return width - margin * 2


def add_title_table(document, width, rows=TITLE_ROWS, font="新細明體", size=18):
    table = document.add_table(rows=len(rows), cols=len(rows[0]))
    cell_width = width // len(rows[0])
    for column in table.columns:
        column.width = Twips(cell_width)
    for row, texts in zip(table.rows, rows):
        for cell, text in zip(row.cells, texts):
            cell.width = Twips(cell_width)
            app.set_run_font(cell.paragraphs[0].add_run(text), font, size)
    return table


def grid_width(table):
    return sum(column.w.twips for column in table._tbl.tblGrid.gridCol_lst)


def fonts_of(element):
    return {node.get(qn("w:eastAsia")) for node in element.iter(qn("w:rFonts"))}


def is_system_header(table):
    return [cell.text for cell in table.rows[0].cells][-1] == "家長簽章"


class OwnTitleTest(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder = Path(folder.name)

    def convert(self, source, profile="b4-horizontal", level=0, **form):
        source.save(self.folder / "src.docx")
        base = PROFILES[profile]
        stats = app.build_exam_docx(
            self.folder / "src.docx", self.folder / "out.docx", app.compact_profile(base, level), form, level, base,
        )
        return stats, Document(str(self.folder / "out.docx"))

    def titled(self, width=14572, height=20633):
        source = Document()
        add_title_table(source, set_page(source, width, height))
        for text in QUESTIONS:
            source.add_paragraph(text)
        return source

    def test_title_table_is_kept_and_body_is_still_formatted(self):
        stats, result = self.convert(self.titled())
        self.assertEqual(stats["header"], "kept")
        self.assertFalse(stats.get("preserved"))
        self.assertEqual(len(result.tables), 1)
        title = result.tables[0]
        self.assertFalse(is_system_header(title))
        self.assertEqual([[c.text for c in row.cells] for row in title.rows], TITLE_ROWS)
        self.assertEqual(fonts_of(title._tbl), {"新細明體"})
        self.assertEqual(title.cell(0, 0).paragraphs[0].runs[0].font.size, Pt(18))
        body = [p for p in result.paragraphs if p.text]
        self.assertEqual([p.text for p in body], QUESTIONS)
        self.assertEqual(body[0].runs[0].font.size, Pt(11))
        self.assertEqual(fonts_of(body[0]._p), {"標楷體"})

    def test_title_spans_the_page_and_body_has_two_columns(self):
        _, result = self.convert(self.titled())
        columns = [s._sectPr.find(qn("w:cols")).get(qn("w:num")) or "1" for s in result.sections]
        self.assertEqual(columns, ["1", "2"])
        self.assertEqual(result.sections[-1]._sectPr.find(qn("w:type")).get(qn("w:val")), "continuous")
        for section in result.sections:
            self.assertEqual(section.page_width.twips, PROFILES["b4-horizontal"].width)

    def test_title_in_its_own_section_keeps_that_section(self):
        source = Document()
        add_title_table(source, set_page(source, 14572, 20633))
        source.add_section()
        source.sections[-1]._sectPr.find(qn("w:cols")).set(qn("w:num"), "2")
        for text in QUESTIONS:
            source.add_paragraph(text)
        _, result = self.convert(source)
        self.assertEqual(len(result.sections), 2)
        self.assertEqual(result.sections[-1]._sectPr.find(qn("w:type")).get(qn("w:val")), "continuous")

    def test_section_properties_stay_in_schema_order(self):
        source = self.titled()
        cols = source.sections[0]._sectPr.find(qn("w:cols"))
        cols.getparent().remove(cols)
        _, result = self.convert(source)
        for section in result.sections:
            tags = [child.tag.split("}")[1] for child in section._sectPr]
            self.assertLess(tags.index("pgMar"), tags.index("cols"))
            self.assertLess(tags.index("cols"), tags.index("docGrid"))

    def test_title_lines_keep_their_font_and_size(self):
        source = Document()
        for text, size in (("測試國民小學", 24), ("四年級國語第7至12課評量", 20), ("四年＿＿班　座號＿＿　姓名＿＿＿＿", 14)):
            app.set_run_font(source.add_paragraph().add_run(text), "新細明體", size)
        for text in QUESTIONS:
            source.add_paragraph(text)
        stats, result = self.convert(source)
        self.assertEqual(stats["header"], "kept")
        self.assertEqual(len(result.tables), 0)
        lines = [p for p in result.paragraphs if p.text]
        self.assertEqual([p.runs[0].font.size for p in lines[:4]], [Pt(24), Pt(20), Pt(14), Pt(11)])
        self.assertEqual(fonts_of(lines[1]._p), {"新細明體"})

    def test_title_table_follows_the_paper_size(self):
        source = self.titled(11906, 16838)  # A4 原檔改印 B4：標題要跟著撐滿
        _, result = self.convert(source)
        profile = PROFILES["b4-horizontal"]
        available = profile.width - profile.margins["left"] - profile.margins["right"]
        self.assertAlmostEqual(grid_width(result.tables[0]), available, delta=40)
        _, result = self.convert(self.titled(), "a4-horizontal")  # B4 原檔改印 A4：不可超出紙張
        profile = PROFILES["a4-horizontal"]
        available = profile.width - profile.margins["left"] - profile.margins["right"]
        self.assertLessEqual(grid_width(result.tables[0]), available)

    def test_same_paper_leaves_title_widths_untouched(self):
        source = Document()
        set_page(source, 14572, 20633)
        before = grid_width(add_title_table(source, 12900))
        for text in QUESTIONS:
            source.add_paragraph(text)
        for level in (0, 3):  # 壓縮頁數時也不動標題
            _, result = self.convert(source, level=level)
            self.assertEqual(grid_width(result.tables[0]), before)

    def test_exam_without_title_still_gets_the_system_header(self):
        for first in (QUESTIONS[0], "小明就讀國小三年級，考試考了九十分。"):
            source = Document()
            for text in [first] + QUESTIONS[1:]:
                source.add_paragraph(text)
            stats, result = self.convert(source)
            self.assertEqual(stats["header"], "system")
            self.assertTrue(is_system_header(result.tables[0]))

    def test_system_mode_replaces_the_title_without_losing_questions(self):
        source = self.titled()
        stats, result = self.convert(source, header_mode="system")
        self.assertEqual(stats["header"], "replaced")
        self.assertEqual(len(result.tables), 1)
        self.assertTrue(is_system_header(result.tables[0]))
        texts = [p.text for p in result.paragraphs]
        for question in QUESTIONS:
            self.assertIn(question, texts)

    def test_keep_mode_never_adds_a_header(self):
        source = Document()
        for text in ["快樂學習單元"] + QUESTIONS:
            source.add_paragraph(text)
        stats, result = self.convert(source, header_mode="keep")
        self.assertEqual(stats["header"], "kept")
        self.assertEqual(len(result.tables), 0)
        self.assertEqual([p.text for p in result.paragraphs], ["快樂學習單元"] + QUESTIONS)

    def test_title_inside_one_big_table_keeps_the_whole_layout(self):
        source = Document()
        rows = [["測試國民小學期中評量", "姓名"]] + [[f"第 {i} 題題目內容" * 3, ""] for i in range(1, 15)]
        add_title_table(source, set_page(source, 14572, 20633), rows)
        stats, result = self.convert(source)
        self.assertEqual(stats["header"], "kept")
        self.assertTrue(stats["preserved"])
        self.assertEqual(len(result.tables), 1)
        self.assertEqual(len(result.tables[0].rows), 15)

    def test_exam_with_picture_and_title_table_gets_no_second_header(self):
        Image.new("RGB", (40, 40)).save(self.folder / "a.png")
        source = self.titled()
        source.add_picture(str(self.folder / "a.png"), width=Inches(1))
        for run in source.paragraphs[1].runs:
            app.set_run_font(run, "新細明體", 12)
        stats, result = self.convert(source)
        self.assertEqual((stats["header"], stats["preserved"]), ("kept", True))
        self.assertEqual(len(result.tables), 1)
        self.assertEqual(fonts_of(result.tables[0]._tbl), {"新細明體"})
        self.assertEqual(fonts_of(result.paragraphs[1]._p), {"標楷體"})
        stats, result = self.convert(source, header_mode="system")
        self.assertEqual(stats["header"], "replaced")
        self.assertEqual([is_system_header(t) for t in result.tables], [True])

    def test_vertical_exam_stays_vertical_and_landscape(self):
        source = self.titled(20639, 14572)
        direction = OxmlElement("w:textDirection")
        direction.set(qn("w:val"), "tbRl")
        source.sections[0]._sectPr.find(qn("w:docGrid")).addprevious(direction)
        stats, result = self.convert(source)
        self.assertEqual((stats["header"], stats["preserved"]), ("kept", True))
        section = result.sections[0]
        self.assertGreater(section.page_width, section.page_height)
        self.assertEqual(section.page_width.twips, PROFILES["b4-horizontal"].height)
        self.assertIsNotNone(section._sectPr.find(qn("w:textDirection")))

    def test_title_in_page_header_is_enough(self):
        source = Document()
        source.sections[0].header.paragraphs[0].text = "測試國民小學期末評量　姓名　　座號"
        for text in QUESTIONS:
            source.add_paragraph(text)
        stats, result = self.convert(source)
        self.assertEqual(stats["header"], "kept")
        self.assertEqual(len(result.tables), 0)
        self.assertIn("測試國民小學", result.sections[0].header.paragraphs[0].text)

    def test_unknown_mode_falls_back_to_auto(self):
        stats, _ = self.convert(self.titled(), header_mode="<x>")
        self.assertEqual(stats["header"], "kept")


if __name__ == "__main__":
    unittest.main()
