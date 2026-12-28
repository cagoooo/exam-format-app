"""Word 自動編號的題號（不是自己打的字）重新排版後要照原樣留著。"""
import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import app  # noqa: E402

PROFILE = app.load_profiles()["b4-vertical"]
TITLE = "測試市測試國民小學一百一十五學年度上學期期中評量"
CHINESE = "零一二三四五六七八九十"
OUTLINE = [("taiwaneseCountingThousand", "%1、"), ("decimal", "%2."), ("decimal", "(%3)")]


def add_list(document, levels, num_id, start_override=None, abstract=True):
    """在文件的編號設定加一組清單；abstract=False 表示沿用同一組格式、另外起一份清單。"""
    root = document.part.numbering_part.element
    abstract_id = str(100 + (num_id if abstract is True else abstract))
    if abstract is True:
        body = "".join(
            f'<w:lvl w:ilvl="{i}"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/><w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/>'
            f'<w:pPr><w:ind w:left="{480 * (i + 1)}" w:hanging="480"/></w:pPr>'
            '<w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="新細明體" w:hAnsi="Arial"/><w:sz w:val="40"/></w:rPr></w:lvl>'
            for i, (fmt, text) in enumerate(levels)
        )
        element = parse_xml(f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{abstract_id}"><w:multiLevelType w:val="multilevel"/>{body}</w:abstractNum>')
        root.insert(0, element)
    override = f'<w:lvlOverride w:ilvl="0"><w:startOverride w:val="{start_override}"/></w:lvlOverride>' if start_override else ""
    root.append(parse_xml(f'<w:num {nsdecls("w")} w:numId="{num_id}"><w:abstractNumId w:val="{abstract_id}"/>{override}</w:num>'))
    return num_id


def number(paragraph, num_id, level=0):
    num_pr = paragraph._p.get_or_add_pPr().get_or_add_numPr()
    num_pr.get_or_add_ilvl().val = level
    num_pr.get_or_add_numId().val = num_id
    return paragraph


def shown_numbers(document):
    """照 Word 的規則把每一段會顯示的題號算出來，只看段落上直接寫的編號。"""
    root = document.part.numbering_part.element
    abstracts = {a.get(qn("w:abstractNumId")): a for a in root.findall(qn("w:abstractNum"))}
    nums = {n.get(qn("w:numId")): n for n in root.findall(qn("w:num"))}
    counters, started, result = {}, set(), []
    for p in document.element.body.iter(qn("w:p")):
        text = "".join(t.text or "" for t in p.iter(qn("w:t"), qn("m:t")))
        found = p.xpath("./w:pPr/w:numPr/w:numId/@w:val")
        if not found or found[0] == "0":
            result.append(("", text))
            continue
        level = int((p.xpath("./w:pPr/w:numPr/w:ilvl/@w:val") or ["0"])[0])
        num = nums[found[0]]
        abstract_id = num.find(qn("w:abstractNumId")).get(qn("w:val"))
        levels = {int(x.get(qn("w:ilvl"))): x for x in abstracts[abstract_id].findall(qn("w:lvl"))}
        count = counters.setdefault(abstract_id, {})
        override = num.xpath("./w:lvlOverride/w:startOverride/@w:val")
        if override and found[0] not in started:
            count[0] = int(override[0]) - 1
        started.add(found[0])
        count[level] = count.get(level, 0) + 1
        for deeper in [key for key in count if key > level]:
            del count[deeper]
        label = levels[level].find(qn("w:lvlText")).get(qn("w:val"))
        for index in range(level + 1):
            fmt = levels[index].find(qn("w:numFmt")).get(qn("w:val"))
            value = count.get(index, 1)
            label = label.replace(f"%{index + 1}", CHINESE[value] if fmt.startswith("taiwanese") else str(value))
        result.append((label, text))
    return result


def formula_paragraph(document, text):
    paragraph = document.add_paragraph()
    paragraph._p.append(parse_xml(f'<m:oMath {nsdecls("m")}><m:r><m:t>{text}</m:t></m:r></m:oMath>'))
    return paragraph


def indent_of(paragraph_xml):
    return {key.split("}")[1]: value for node in paragraph_xml.xpath("./w:pPr/w:ind") for key, value in node.attrib.items()}


class AutoNumberingTest(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder = Path(folder.name)

    def convert(self, document, mode="auto"):
        document.save(self.folder / "in.docx")
        self.stats = app.build_exam_docx(self.folder / "in.docx", self.folder / "out.docx", PROFILE, {"header_mode": mode})
        return Document(self.folder / "out.docx")

    def exam(self, with_title):
        document = Document()
        if with_title:
            document.add_paragraph(TITLE)
        return document

    def check(self, fill, expected):
        """有標題（保留標題）與沒標題（加系統表頭）是兩條不同的排版路線，都要對。"""
        for with_title in (True, False):
            with self.subTest(with_title=with_title):
                document = self.exam(with_title)
                fill(document)
                output = self.convert(document)
                self.assertEqual(self.stats["header"], "kept" if with_title else "system")
                wanted = {text for _label, text in expected}
                self.assertEqual([item for item in shown_numbers(output) if item[1] in wanted], expected)

    def test_multi_level_question_numbers(self):
        def fill(document):
            add_list(document, OUTLINE, 50)
            for level, text in ((0, "選擇題"), (1, "甲題"), (1, "乙題"), (2, "小題"), (0, "填充題"), (1, "丙題")):
                number(document.add_paragraph(text), 50, level)

        self.check(fill, [("一、", "選擇題"), ("1.", "甲題"), ("2.", "乙題"), ("(1)", "小題"), ("二、", "填充題"), ("1.", "丙題")])

    def test_number_that_comes_from_a_style(self):
        def fill(document):
            style = document.styles.add_style("題目", 1)
            add_list(document, [("decimal", "%1.")], 51)
            num_pr = style.element.get_or_add_pPr().get_or_add_numPr()
            num_pr.get_or_add_numId().val = 51
            for text in ("甲題", "乙題"):
                document.add_paragraph(text, style="題目")
            plain = document.add_paragraph("這段不要題號", style="題目")
            number(plain, 0)
            document.add_paragraph("丙題", style="題目")

        self.check(fill, [("1.", "甲題"), ("2.", "乙題"), ("", "這段不要題號"), ("3.", "丙題")])

    def test_second_list_restarts_from_its_own_start(self):
        def fill(document):
            add_list(document, [("decimal", "%1.")], 52)
            add_list(document, None, 53, start_override=1, abstract=52)
            for num_id, text in ((52, "甲題"), (52, "乙題"), (53, "丙題"), (53, "丁題")):
                number(document.add_paragraph(text), num_id)

        self.check(fill, [("1.", "甲題"), ("2.", "乙題"), ("1.", "丙題"), ("2.", "丁題")])

    def test_formula_blank_and_table_paragraphs_keep_counting(self):
        def fill(document):
            add_list(document, [("decimal", "%1.")], 1000)
            number(document.add_paragraph("甲題"), 1000)
            number(formula_paragraph(document, "x+y"), 1000)
            number(document.add_paragraph(), 1000)  # 只有題號、留給學生寫的空白題
            cell = document.add_table(rows=1, cols=2).cell(0, 0)
            cell.paragraphs[0].add_run("表格題")
            number(cell.paragraphs[0], 1000)
            number(document.add_paragraph("最後一題"), 1000)

        self.check(fill, [("1.", "甲題"), ("2.", "x+y"), ("4.", "表格題"), ("5.", "最後一題")])

    def test_table_number_does_not_turn_into_the_new_documents_bullet(self):
        document = self.exam(False)
        root = document.part.numbering_part.element
        for child in list(root):
            root.remove(child)
        add_list(document, [("decimal", "%1.")], 1)  # 新文件的 1 號剛好是黑點
        cell = document.add_table(rows=1, cols=1).cell(0, 0)
        cell.paragraphs[0].add_run("表格題")
        number(cell.paragraphs[0], 1)
        self.assertIn(("1.", "表格題"), shown_numbers(self.convert(document)))

    def test_bullets_stay(self):
        def fill(document):
            add_list(document, [("bullet", "※")], 54)
            number(document.add_paragraph("注意事項"), 54)

        self.check(fill, [("※", "注意事項")])

    def test_number_looks_like_the_question_text(self):
        for with_title in (True, False):
            with self.subTest(with_title=with_title):
                document = self.exam(with_title)
                add_list(document, OUTLINE, 55)
                paragraph = number(document.add_paragraph("甲題"), 55)
                paragraph._p.pPr.append(parse_xml(f'<w:rPr {nsdecls("w")}><w:b/><w:sz w:val="40"/></w:rPr>'))
                output = self.convert(document)
                made = next(p for p in output.paragraphs if p.text == "甲題")
                self.assertEqual(made._p.xpath("./w:pPr/w:rPr/w:sz/@w:val"), [str(PROFILE.question_size * 2)])
                self.assertEqual(len(made._p.xpath("./w:pPr/w:rPr/w:b")), 1)
                self.assertEqual(made._p.xpath("./w:pPr/w:rPr/w:rFonts/@w:eastAsia"), [PROFILE.font])
                self.assertEqual(indent_of(made._p), {"left": "480", "hanging": "480"})
                num_id = made._p.xpath("./w:pPr/w:numPr/w:numId/@w:val")[0]
                root = output.part.numbering_part.element
                abstract = root.xpath(f"./w:num[@w:numId='{num_id}']/w:abstractNumId/@w:val")[0]
                levels = root.xpath(f"./w:abstractNum[@w:abstractNumId='{abstract}']/w:lvl")
                self.assertEqual(app.find_all(levels[0], "./w:rPr/w:sz | ./w:rPr/w:rFonts"), [])
                self.assertEqual(app.find_all(levels[0], "./w:pPr/w:ind/@w:hanging"), ["480"])

    def test_own_indent_is_kept(self):
        document = self.exam(False)
        add_list(document, OUTLINE, 56)
        paragraph = number(document.add_paragraph("甲題"), 56)
        paragraph._p.pPr.append(parse_xml(f'<w:ind {nsdecls("w")} w:left="1200" w:hanging="700"/>'))
        made = next(p for p in self.convert(document).paragraphs if p.text == "甲題")
        self.assertEqual(indent_of(made._p), {"left": "1200", "hanging": "700"})

    def test_zero_characters_means_no_setting(self):
        """中文版 Word 常寫「縮排 0 個字」，要換算成編號設定的縮排，否則 PDF 的題號會凸出邊界。"""
        for level, left in ((0, "480"), (1, "960")):
            with self.subTest(level=level):
                document = self.exam(False)
                add_list(document, OUTLINE, 61)
                paragraph = number(document.add_paragraph("甲題"), 61, level)
                paragraph._p.pPr.append(parse_xml(f'<w:ind {nsdecls("w")} w:leftChars="0" w:firstLineChars="0"/>'))
                made = next(p for p in self.convert(document).paragraphs if p.text == "甲題")
                self.assertEqual(indent_of(made._p), {"left": left, "hanging": "480"})

    def test_number_never_sticks_out_of_the_column(self):
        """舊版 .doc 經 LibreOffice 轉手後縮排會變成 0，題號就凸出左邊界，甚至壓到隔壁欄。"""
        for level, hanging, left in ((0, "480", "480"), (1, "480", "960"), (0, "1080", "1080")):
            with self.subTest(level=level, hanging=hanging):
                document = self.exam(False)
                add_list(document, OUTLINE, 63)
                paragraph = number(document.add_paragraph("甲題"), 63, level)
                paragraph._p.pPr.append(parse_xml(
                    f'<w:ind {nsdecls("w")} w:hanging="{hanging}" w:startChars="0" w:start="0" w:endChars="0" w:end="0"/>'))
                made = next(p for p in self.convert(document).paragraphs if p.text == "甲題")
                self.assertEqual(indent_of(made._p), {"left": left, "hanging": hanging})

    def test_copied_paragraph_drops_a_style_the_new_document_lacks(self):
        document = self.exam(False)
        document.styles.add_style("原檔樣式", 1)
        add_list(document, OUTLINE, 62)
        formula = number(formula_paragraph(document, "x+y"), 62)
        formula.style = document.styles["原檔樣式"]
        cell = document.add_table(rows=1, cols=1).cell(0, 0)
        cell.paragraphs[0].add_run("表格題")
        number(cell.paragraphs[0], 62).style = document.styles["原檔樣式"]
        output = self.convert(document)
        known = {style.style_id for style in output.styles}
        used = set(output.element.body.xpath(".//w:pStyle/@w:val"))
        self.assertLessEqual(used, known)
        for paragraph in output.element.body.xpath(".//w:p[w:pPr/w:numPr]"):
            self.assertEqual(indent_of(paragraph), {"left": "480", "hanging": "480"})
        self.assertEqual([x for x in shown_numbers(output) if x[1] in ("x+y", "表格題")], [("一、", "x+y"), ("二、", "表格題")])

    def test_list_defined_through_a_list_style(self):
        def fill(document):
            add_list(document, OUTLINE, 57)
            style = document.styles.add_style("學校編號", 4)
            style.element.get_or_add_pPr().get_or_add_numPr().get_or_add_numId().val = 57
            root = document.part.numbering_part.element
            root.insert(0, parse_xml(
                f'<w:abstractNum {nsdecls("w")} w:abstractNumId="300"><w:multiLevelType w:val="multilevel"/>'
                f'<w:numStyleLink w:val="{style.style_id}"/></w:abstractNum>'))
            root.append(parse_xml(f'<w:num {nsdecls("w")} w:numId="58"><w:abstractNumId w:val="300"/></w:num>'))
            number(document.add_paragraph("選擇題"), 58)

        document = self.exam(False)
        fill(document)
        self.assertIn(("一、", "選擇題"), shown_numbers(self.convert(document)))
        document = self.exam(True)
        fill(document)
        made = next(p for p in self.convert(document).paragraphs if p.text == "選擇題")
        self.assertEqual(made._p.pPr.numPr.numId.val, 58)

    def test_numbered_heading_is_not_taken_as_title(self):
        document = self.exam(True)
        add_list(document, OUTLINE, 59)
        number(document.add_paragraph("國語測驗題"), 59)
        output = self.convert(document, "system")
        self.assertEqual(self.stats["header"], "replaced")
        self.assertIn(("一、", "國語測驗題"), shown_numbers(output))

    def test_typed_numbers_are_untouched(self):
        output = self.convert(self.typed_exam())
        self.assertIn(("", "1. 自己打的題號"), shown_numbers(output))
        self.assertEqual(self.stats["numbered"], 0)

    def typed_exam(self):
        document = self.exam(True)
        document.add_paragraph("1. 自己打的題號")
        return document

    def test_dangling_number_is_dropped_instead_of_guessed(self):
        document = self.exam(False)
        cell = document.add_table(rows=1, cols=1).cell(0, 0)
        cell.paragraphs[0].add_run("找不到編號設定")
        number(cell.paragraphs[0], 987)
        self.assertIn(("", "找不到編號設定"), shown_numbers(self.convert(document)))

    def test_teacher_is_told(self):
        document = self.exam(True)
        add_list(document, OUTLINE, 60)
        for text in ("甲題", "乙題"):
            number(document.add_paragraph(text), 60)
        self.convert(document)
        self.assertEqual(self.stats["numbered"], 2)
        self.assertTrue(any("自動編號" in line and "2" in line for line in self.stats["adjustments"]))


if __name__ == "__main__":
    unittest.main()
