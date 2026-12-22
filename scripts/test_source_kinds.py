"""網頁格式 .doc、副檔名寫錯的檔案都要有正確結果。沒有 LibreOffice 時只略過實際轉檔。"""
from __future__ import annotations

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
            "other": [b"MIME-Version: 1.0\n", b'<?xml version="1.0"?><w:wordDocument/>', "純文字".encode()],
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
