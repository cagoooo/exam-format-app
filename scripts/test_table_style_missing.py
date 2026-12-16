"""驗證缺少、既有、自訂表格樣式與舊 .doc 轉入路徑的考卷轉換。"""
import base64
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import fitz
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches
from PIL import Image
from pypdf import PdfReader

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import app  # noqa: E402

LO_SOFFICE = Path(r"C:\Program Files\LibreOffice\program\soffice.com")


def make_synthetic_exam(
    folder: Path,
    filename: str,
    *,
    remove_table_grid: bool = False,
    customize_table_grid: bool = False,
    custom_body_table_style: str | None = None,
    extra_paragraphs: int = 0,
) -> Path:
    img = folder / "synthetic_fig.png"
    if not img.exists():
        Image.new("RGB", (48, 48), "steelblue").save(img)

    doc = Document()
    doc.add_paragraph("一、選擇題（合成測試題目）")
    doc.add_paragraph("1. 下列哪一個選項是正確的合成測試範例？")
    doc.add_picture(str(img), width=Inches(0.5))

    if customize_table_grid:
        tg = doc.styles["Table Grid"]
        tbl_pr = tg._element.find(qn("w:tblPr"))
        if tbl_pr is None:
            tbl_pr = OxmlElement("w:tblPr")
            tg._element.append(tbl_pr)
        borders = tbl_pr.find(qn("w:tblBorders"))
        if borders is None:
            borders = OxmlElement("w:tblBorders")
            tbl_pr.append(borders)
        top = borders.find(qn("w:top"))
        if top is None:
            top = OxmlElement("w:top")
            borders.append(top)
        top.set(qn("w:val"), "single")
        top.set(qn("w:sz"), "12")
        top.set(qn("w:color"), "112233")

    if custom_body_table_style:
        doc.styles.add_style(custom_body_table_style, WD_STYLE_TYPE.TABLE)

    body_tbl = doc.add_table(rows=2, cols=2)
    if custom_body_table_style:
        body_tbl.style = custom_body_table_style
    elif not remove_table_grid:
        body_tbl.style = "Table Grid"
    body_tbl.cell(0, 0).text = "項目"
    body_tbl.cell(0, 1).text = "合成數值"
    body_tbl.cell(1, 0).text = "範例甲"
    body_tbl.cell(1, 1).text = "100"

    for idx in range(extra_paragraphs):
        doc.add_paragraph(f"{idx + 2}. 合成長題目測試內容，用來確認超出目標頁數時系統會照實回報超頁狀態。")

    if remove_table_grid:
        doc.styles["Table Grid"].delete()

    path = folder / filename
    doc.save(path)
    return path


class TableStyleMissingTest(unittest.TestCase):
    def _post_convert(
        self,
        source: Path,
        folder: Path,
        *,
        target_pages: str = "2",
        force_libreoffice: bool = True,
    ) -> tuple[dict, Path, Path]:
        patches = [
            patch.multiple(app, UPLOAD_DIR=folder / "uploads", GENERATED_DIR=folder / "generated"),
            patch.object(app, "send_google_chat", return_value=False),
        ]
        if force_libreoffice and LO_SOFFICE.exists():
            patches.extend(
                [
                    patch.object(app, "find_soffice", return_value=str(LO_SOFFICE)),
                    patch.object(
                        app,
                        "convert_doc_to_docx",
                        side_effect=lambda p: app.convert_with_libreoffice(p, ".docx"),
                    ),
                    patch.object(
                        app,
                        "export_docx_to_pdf",
                        side_effect=lambda p: app.convert_with_libreoffice(p, ".pdf"),
                    ),
                ]
            )

        with patches[0], patches[1]:
            if len(patches) > 2:
                with patches[2], patches[3], patches[4], app.app.test_client() as client, source.open("rb") as fh:
                    resp = client.post(
                        "/api/convert",
                        headers={"Origin": "http://localhost:5127"},
                        data={
                            "file": (fh, source.name),
                            "profile": "b4-horizontal",
                            "target_pages": target_pages,
                            "subject": "合成測驗",
                        },
                    )
            else:
                with app.app.test_client() as client, source.open("rb") as fh:
                    resp = client.post(
                        "/api/convert",
                        headers={"Origin": "http://localhost:5127"},
                        data={
                            "file": (fh, source.name),
                            "profile": "b4-horizontal",
                            "target_pages": target_pages,
                            "subject": "合成測驗",
                        },
                    )

        self.assertEqual(resp.status_code, 200, resp.get_json())
        payload = resp.get_json()
        self.assertTrue(payload["ok"])
        self.assertTrue(payload["stats"]["preserved"])

        out_docx = folder / f"{source.stem}-out.docx"
        out_pdf = folder / f"{source.stem}-out.pdf"
        out_docx.write_bytes(base64.b64decode(payload["files"]["docx"]["data"]))
        out_pdf.write_bytes(base64.b64decode(payload["files"]["pdf"]["data"]))

        # 驗證 Word 與 PDF 都能正常開啟，且表格與題目文字保留
        reader = PdfReader(str(out_pdf))
        self.assertGreaterEqual(len(reader.pages), 1)
        with fitz.open(str(out_pdf)) as pdf_doc:
            full_text = "".join(page.get_text() for page in pdf_doc)
        self.assertIn("合成測驗", full_text)
        self.assertIn("合成測試題目", full_text)
        self.assertIn("範例甲", full_text)

        return payload, out_docx, out_pdf

    def test_missing_table_grid_docx(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            src = make_synthetic_exam(folder, "missing.docx", remove_table_grid=True)
            payload, out_docx, _ = self._post_convert(src, folder)
            self.assertFalse(payload["warnings"])

            out = Document(str(out_docx))
            self.assertEqual(len(out.tables), 2)
            header_tbl = out.tables[0]
            borders = header_tbl._tbl.tblPr.xpath("./w:tblBorders/*")
            self.assertEqual(len(borders), 6)
            self.assertTrue(all(e.get(qn("w:val")) == "single" for e in borders))
            # 檢查 OOXML 順序：tblBorders 在 tblLayout / tblLook 之前
            child_tags = [c.tag.split("}")[-1] for c in header_tbl._tbl.tblPr]
            self.assertLess(child_tags.index("tblBorders"), child_tags.index("tblLook"))
            # 內文表格內容與圖片均保留
            self.assertEqual(out.tables[1].cell(1, 0).text, "範例甲")
            self.assertTrue(out.element.body.xpath(".//w:drawing | .//w:pict"))

    def test_existing_table_grid_docx_uses_style(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            src = make_synthetic_exam(folder, "normal.docx", remove_table_grid=False)
            _, out_docx, _ = self._post_convert(src, folder)

            out = Document(str(out_docx))
            header_tbl = out.tables[0]
            self.assertEqual(header_tbl.style.style_id, "TableGrid")
            self.assertFalse(header_tbl._tbl.tblPr.xpath("./w:tblBorders"))
            self.assertEqual(out.tables[1].cell(1, 0).text, "範例甲")

    def test_custom_table_grid_and_custom_body_style_preserved(self):
        # 案例 A：模板自訂了 Table Grid 樣式定義 -> 應保留原樣式定義
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            src = make_synthetic_exam(folder, "custom_grid.docx", customize_table_grid=True)
            _, out_docx, _ = self._post_convert(src, folder)
            out = Document(str(out_docx))
            self.assertEqual(out.tables[0].style.style_id, "TableGrid")
            top = out.styles["Table Grid"]._element.xpath("./w:tblPr/w:tblBorders/w:top")[0]
            self.assertEqual(top.get(qn("w:color")), "112233")
            self.assertEqual(top.get(qn("w:sz")), "12")

        # 案例 B：文件缺少 Table Grid，但原內文表格有自訂樣式 CustomExamTable -> 應保留原表格自訂樣式
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            src = make_synthetic_exam(
                folder,
                "custom_body_no_grid.docx",
                remove_table_grid=True,
                custom_body_table_style="CustomExamTable",
            )
            _, out_docx, _ = self._post_convert(src, folder)
            out = Document(str(out_docx))
            self.assertEqual(len(out.tables[0]._tbl.tblPr.xpath("./w:tblBorders/*")), 6)
            self.assertEqual(out.tables[1].style.name, "CustomExamTable")
            self.assertEqual(out.tables[1].cell(1, 1).text, "100")

    def test_legacy_doc_via_libreoffice_path(self):
        if not LO_SOFFICE.exists():
            self.skipTest("環境未安裝 LibreOffice")
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            src_docx = make_synthetic_exam(folder, "seed.docx", remove_table_grid=False)
            legacy_doc = folder / "seed.doc"
            try:
                import win32com.client  # type: ignore

                word = win32com.client.DispatchEx("Word.Application")
                word.Visible = False
                try:
                    wdoc = word.Documents.Open(str(src_docx.resolve()), ReadOnly=True)
                    try:
                        wdoc.SaveAs(str(legacy_doc.resolve()), FileFormat=0)
                    finally:
                        wdoc.Close(False)
                finally:
                    word.Quit()
            except Exception:
                with patch.object(app, "find_soffice", return_value=str(LO_SOFFICE)):
                    legacy_doc = app.convert_with_libreoffice(src_docx, ".doc")

            self.assertEqual(legacy_doc.read_bytes()[:8], bytes.fromhex("d0cf11e0a1b11ae1"))

            # 先核對 LO 轉出來的 .docx 確實遺失 Table Grid
            check_dir = folder / "check_lo"
            check_dir.mkdir()
            legacy_copy = check_dir / legacy_doc.name
            legacy_copy.write_bytes(legacy_doc.read_bytes())
            with patch.object(app, "find_soffice", return_value=str(LO_SOFFICE)):
                converted_docx = app.convert_with_libreoffice(legacy_copy, ".docx")
            self.assertNotIn("Table Grid", Document(str(converted_docx)).styles)

            # 再驗證完整 /api/convert（LibreOffice 轉 .doc->.docx 與 .docx->.pdf）成功
            api_dir = folder / "api_run"
            api_dir.mkdir()
            _, out_docx, _ = self._post_convert(legacy_doc, api_dir)
            out = Document(str(out_docx))
            self.assertGreaterEqual(len(out.tables), 2)
            self.assertEqual(len(out.tables[0]._tbl.tblPr.xpath("./w:tblBorders/*")), 6)
            self.assertEqual(out.tables[1].cell(1, 0).text, "範例甲")

    def test_overflow_still_reported_honestly(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            src = make_synthetic_exam(
                folder,
                "overflow_missing_grid.docx",
                remove_table_grid=True,
                extra_paragraphs=180,
            )
            payload, out_docx, out_pdf = self._post_convert(src, folder, target_pages="1")
            self.assertFalse(payload["page_fit"]["fits"])
            self.assertGreater(payload["page_fit"]["min_pages"], 1)
            self.assertTrue(any("放不進 1 頁" in line for line in payload["report"]), payload["report"])
            self.assertGreater(len(PdfReader(str(out_pdf)).pages), 1)
            self.assertGreaterEqual(len(Document(str(out_docx)).tables), 2)

    def test_add_body_fallback_table_and_no_swallowed_errors(self):
        doc = Document()
        doc.styles["Table Grid"].delete()
        profile = app.load_profiles()["b4-horizontal"]
        app.add_body(
            doc,
            profile,
            [{"type": "table", "rows": [["欄一", "欄二"], ["值一", "值二"]]}],
        )
        self.assertEqual(len(doc.tables), 1)
        self.assertEqual(len(doc.tables[0]._tbl.tblPr.xpath("./w:tblBorders/*")), 6)

        # 確認其他非預期錯誤不會被吞掉
        class BrokenTable:
            @property
            def part(self):
                raise RuntimeError("unexpected failure")

        with self.assertRaises(RuntimeError):
            app.apply_table_grid(BrokenTable())  # type: ignore[arg-type]


if __name__ == "__main__":
    unittest.main()
