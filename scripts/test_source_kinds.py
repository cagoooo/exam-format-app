"""網頁格式 .doc、副檔名寫錯的檔案都要有正確結果。沒有 LibreOffice 時只略過實際轉檔。"""
from __future__ import annotations

import base64
import io
import os
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
_LOCAL_LO = Path("C:/Program Files/LibreOffice/program")
if _LOCAL_LO.exists():
    os.environ["PATH"] += os.pathsep + str(_LOCAL_LO)

import app as exam  # noqa: E402

BODY = "<body><p>一、選擇題：測試題目</p><table border=1><tr><td>甲</td><td>乙</td></tr></table></body></html>"
OLE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 600


def page(charset: str) -> str:
    return f'<html xmlns:w="urn:schemas-microsoft-com:office:word"><head><meta http-equiv=Content-Type content="text/html; charset={charset}"></head>{BODY}'


class SourceKindTest(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.dir = Path(self._tmp.name)

    def make(self, data: bytes, name: str = "exam.doc") -> Path:
        path = self.dir / name
        path.write_bytes(data)
        return path

    def test_detects_real_format(self):
        def zipped(entry):
            buffer = io.BytesIO()
            with zipfile.ZipFile(buffer, "w") as archive:
                archive.writestr(entry, "x")
            return buffer.getvalue()

        cases = {
            "html": [page("utf-8").encode(), page("big5").encode("cp950"), page("utf-8").encode("utf-8-sig"),
                     page("unicode").encode("utf-16"), b'<?xml version="1.0"?><!DOCTYPE html><html></html>',
                     b"<!-- x --><table><tr><td>1</td></tr></table>"],
            "pdf": [b"%PDF-1.7\n"], "image": [b"\xff\xd8\xff\xe0abc"], "rtf": [b"{\\rtf1 x}"],
            "doc": [OLE + "WordDocument".encode("utf-16-le")], "excel": [OLE + "Workbook".encode("utf-16-le"), zipped("xl/workbook.xml")],
            "encrypted": [OLE + "EncryptedPackage".encode("utf-16-le")],
            "docx": [zipped("word/document.xml")], "powerpoint": [zipped("ppt/presentation.xml")],
            "mht": [b"MIME-Version: 1.0\n", b"From: x\r\nSubject: y\r\n z\r\nMIME-Version: 1.0\r\n"],
            "other": [b'<?xml version="1.0"?><w:wordDocument/>', "純文字".encode()],
        }
        for expected, samples in cases.items():
            for data in samples:
                with self.subTest(expected=expected, head=data[:20]):
                    self.assertEqual(exam.detect_source_kind(self.make(data)), expected)

    def test_html_external_resources_are_removed(self):
        source = page("utf-8").replace("<body>", '<body background="http://x.invalid/b"><img src="file:///etc/passwd"><img src="http://x.invalid/a.png">'
                                       '<iframe src="http://x.invalid"></iframe><p style="background:url(http://x.invalid/c)">內文</p>'
                                       '<img src="data:image/png;base64,AAAA">')
        text = exam.write_safe_html(self.make(source.encode())).read_text(encoding="utf-8")
        self.assertNotIn("x.invalid", text)
        self.assertNotIn("passwd", text)
        self.assertIn("data:image/png", text)
        self.assertIn("內文", text)

    def test_wrong_type_message_reaches_teacher(self):
        client = exam.app.test_client()
        for route in ("/api/analyze", "/api/convert"):
            with mock.patch.object(exam, "send_google_chat"):
                res = client.post(route, data={"file": (io.BytesIO(b"%PDF-1.7\n"), "exam.doc")}, headers={"Origin": exam.SITE_ORIGIN})
            self.assertEqual(res.status_code, 400)
            self.assertIn("其實是 PDF", res.get_json()["error"])

    def mht(self, charset="utf-8", encoding="utf-8") -> bytes:
        from PIL import Image

        buffer = io.BytesIO()
        Image.new("RGB", (60, 40), "red").save(buffer, "PNG")
        html = page(charset).replace("<table", '<p><img width=60 height=40 src="exam.files/image001.png"></p><table')
        encode = lambda data: base64.encodebytes(data).replace(b"\n", b"\r\n")  # noqa: E731
        return (b'MIME-Version: 1.0\r\nContent-Type: multipart/related; boundary="B"\r\n\r\n--B\r\nContent-Location: file:///C:/exam.htm\r\n'
                b"Content-Transfer-Encoding: base64\r\nContent-Type: text/html; charset=\"" + charset.encode() + b'"\r\n\r\n' + encode(html.encode(encoding))
                + b"\r\n--B\r\nContent-Location: file:///C:/exam.files/image001.png\r\nContent-Transfer-Encoding: base64\r\nContent-Type: image/png\r\n\r\n"
                + encode(buffer.getvalue()) + b"\r\n--B--\r\n")

    @unittest.skipUnless(exam.find_soffice(), "需要 LibreOffice")
    def test_mht_converts_with_image(self):
        for charset, encoding in (("utf-8", "utf-8"), ("big5", "cp950")):
            with self.subTest(charset=charset):
                blocks = exam.iter_docx_blocks(exam.prepare_source(self.make(self.mht(charset, encoding), f"{charset}.doc")))
                text = "".join(block.get("text", "") for block in blocks)
                self.assertIn("一、選擇題", text)
                self.assertNotIn("MIME-Version", text)
                self.assertEqual(sum(block["type"] == "table" for block in blocks), 1)
                self.assertEqual(sum(len(block.get("images") or []) for block in blocks), 1)

    def test_crash_is_retried_once_but_format_errors_are_not(self):
        good = self.dir / "x.docx"
        for effects, calls, ok in (([exam.LibreOfficeCrash("x"), good], 2, True), ([exam.LibreOfficeCrash("x")] * 2, 2, False),
                                   ([RuntimeError("bad file")], 1, False)):
            with self.subTest(calls=calls, ok=ok), mock.patch.object(exam, "_convert_with_libreoffice", side_effect=effects) as run, \
                    mock.patch.object(exam.shutil, "rmtree"):
                if ok:
                    self.assertEqual(exam.convert_with_libreoffice(good, ".docx"), good)
                else:
                    with self.assertRaises(RuntimeError):
                        exam.convert_with_libreoffice(good, ".docx")
                self.assertEqual(run.call_count, calls)

    @unittest.skipUnless(exam.find_soffice(), "需要 LibreOffice")
    def test_html_doc_converts(self):
        client = exam.app.test_client()
        for charset, encoding, name in (("utf-8", "utf-8", "exam.doc"), ("big5", "cp950", "exam.docx")):
            with self.subTest(charset=charset), mock.patch.object(exam, "send_google_chat"):
                data = {"file": (io.BytesIO(page(charset).encode(encoding)), name), "profile": "a3-horizontal", "target_pages": "4"}
                res = client.post("/api/convert", data=data, headers={"Origin": exam.SITE_ORIGIN})
                body = res.get_json()
                self.assertEqual(res.status_code, 200, body)
                self.assertEqual(body["stats"]["tables"], 1)
                self.assertTrue(body["files"]["pdf"])
                data["file"] = (io.BytesIO(page(charset).encode(encoding)), name)
                preview = client.post("/api/analyze", data=data, headers={"Origin": exam.SITE_ORIGIN}).get_json()["preview"]
                self.assertIn("一、選擇題", "".join(preview))


if __name__ == "__main__":
    unittest.main()
