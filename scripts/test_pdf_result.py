import base64
import io
import shutil
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import app as exam
from docx import Document


class PdfResultTests(unittest.TestCase):
    def setUp(self):
        session_dir = self.enterContext(tempfile.TemporaryDirectory())
        self.enterContext(patch.multiple(exam, UPLOAD_DIR=Path(session_dir) / "uploads",
                                         GENERATED_DIR=Path(session_dir) / "out"))
        self.alerts = self.enterContext(patch.object(exam, "send_google_chat"))
        self.enterContext(patch.object(exam, "recently_alerted", return_value=False))
        self.usage = self.enterContext(patch.object(exam, "log_usage"))

    def convert(self):
        doc = Document()
        doc.add_paragraph("Synthetic exam: 2 + 2 = ____")
        buf = io.BytesIO()
        doc.save(buf)
        buf.seek(0)
        with exam.app.test_client() as client:
            response = client.post("/api/convert", headers={"Origin": exam.SITE_ORIGIN}, data={
                "file": (buf, "synthetic-test.docx"), "profile": "b4-vertical", "target_pages": "2",
            })
        self.assertEqual(response.status_code, 200, response.json)
        return response.json

    def assert_partial(self, result, category):
        self.assertIsNone(result["pdf"])
        self.assertIsNone(result["pdf_pages"])
        self.assertIsNone(result["files"]["pdf"])
        self.assertTrue(result["warnings"])
        self.assertEqual(self.usage.call_args.kwargs["pdf_error"], category)
        self.assertTrue(Document(io.BytesIO(base64.b64decode(result["files"]["docx"]["data"]))).paragraphs)

    def test_exporter_rejects_generated_docx_without_blaming_upload_password(self):
        with patch.object(exam, "export_docx_to_pdf", side_effect=RuntimeError(
            "LibreOffice: source file could not be loaded; file may have a password"
        )):
            result = self.convert()
        self.assert_partial(result, "generated_docx_unreadable")
        alert = " ".join(self.alerts.call_args.args[0])
        self.assertIn("PDF_EXPORT_FAILED", alert)
        self.assertNotIn("password", alert)
        self.assertNotIn("密碼", alert)

    def test_invalid_pdf_is_not_offered_for_download(self):
        def broken_export(path):
            pdf = path.with_suffix(".pdf")
            pdf.write_bytes(b"not a PDF")
            return pdf
        with patch.object(exam, "export_docx_to_pdf", side_effect=broken_export):
            self.assert_partial(self.convert(), "page_check_failed")

    @unittest.skipUnless(shutil.which("soffice") or shutil.which("libreoffice"), "LibreOffice unavailable")
    def test_real_libreoffice_produces_downloadable_pdf(self):
        self.enterContext(patch.object(exam, "export_docx_to_pdf",
                                       side_effect=lambda path: exam.convert_with_libreoffice(path, ".pdf")))
        result = self.convert()
        self.assertGreater(result["pdf_pages"], 0)
        self.assertFalse(result["warnings"])
        self.assertTrue(base64.b64decode(result["files"]["pdf"]["data"]).startswith(b"%PDF-"))
        self.assertIsNone(self.usage.call_args.kwargs["pdf_error"])
        self.alerts.assert_not_called()


if __name__ == "__main__":
    unittest.main()
