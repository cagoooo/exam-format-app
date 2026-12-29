"""前後端 UI/UX 與壓縮效率改良的後端單元測試。"""
import datetime
import io
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from docx import Document
from docx.shared import Inches
from PIL import Image

import app as exam


class PageFitEfficiencyTests(unittest.TestCase):
    def _candidate(self, level: int, pages: int, preserved: bool = True, fill: float = 0.15) -> dict:
        return {
            "level": level,
            "profile": exam.compact_profile(exam.PROFILES["b4-horizontal"], level),
            "stats": {"preserved": preserved, "preserve_reason": "objects" if preserved else "", "paragraphs": 40, "tables": 0},
            "folder": Path(f"/tmp/.level{level}"),
            "docx": Path(f"/tmp/.level{level}/out.docx"),
            "pdf": Path(f"/tmp/.level{level}/out.pdf"),
            "pdf_pages": pages,
            "error": None,
            "pdf_error": None,
            "_fill": fill,
        }

    def test_preserved_layout_skips_middle_levels_and_keeps_level0_when_zero_pages_saved(self):
        # 原樣保留考卷超頁一點點（fill=0.15）：舊程式會跑 [0, 1, 2, 3] 四遍還回傳壓扁的第 3 級。
        # 新程式應直接先試第 3 級 [0, 3]，發現一頁也沒少就直接保留舒服的第 0 級。
        pages_by_level = {0: 3, 1: 3, 2: 3, 3: 3}
        with patch.object(exam, "build_page_candidate", side_effect=lambda _s, _o, _p, _f, lv: self._candidate(lv, pages_by_level[lv], preserved=True)), \
             patch.object(exam, "estimate_last_page_fill", return_value=0.15):
            chosen, tried = exam.choose_page_candidate(Path("a.docx"), Path("b.docx"), exam.PROFILES["b4-horizontal"], {}, target_pages=2)
        self.assertEqual([c["level"] for c in tried], [0, 3])
        self.assertEqual(chosen["level"], 0)
        self.assertEqual(chosen["pdf_pages"], 3)

    def test_preserved_layout_level3_fits_then_picks_lightest_fitting_level(self):
        pages_by_level = {0: 3, 3: 2, 2: 2, 1: 3}
        with patch.object(exam, "build_page_candidate", side_effect=lambda _s, _o, _p, _f, lv: self._candidate(lv, pages_by_level[lv], preserved=True)), \
             patch.object(exam, "estimate_last_page_fill", return_value=0.15):
            chosen, tried = exam.choose_page_candidate(Path("a.docx"), Path("b.docx"), exam.PROFILES["b4-horizontal"], {}, target_pages=2)
        self.assertEqual([c["level"] for c in tried], [0, 3, 2, 1])
        self.assertEqual(chosen["level"], 2)
        self.assertEqual(chosen["pdf_pages"], 2)

    def test_unfit_level3_is_kept_when_it_genuinely_reduces_page_count(self):
        pages_by_level = {0: 5, 3: 4}
        with patch.object(exam, "build_page_candidate", side_effect=lambda _s, _o, _p, _f, lv: self._candidate(lv, pages_by_level[lv], preserved=False)), \
             patch.object(exam, "estimate_last_page_fill", return_value=0.8):
            chosen, tried = exam.choose_page_candidate(Path("a.docx"), Path("b.docx"), exam.PROFILES["b4-horizontal"], {}, target_pages=2)
        self.assertEqual([c["level"] for c in tried], [0, 3])
        self.assertEqual(chosen["level"], 3)
        self.assertEqual(chosen["pdf_pages"], 4)

    def test_unfit_normal_reflow_with_zero_page_reduction_falls_back_to_level0(self):
        pages_by_level = {0: 3, 1: 3, 2: 3, 3: 3}
        with patch.object(exam, "build_page_candidate", side_effect=lambda _s, _o, _p, _f, lv: self._candidate(lv, pages_by_level[lv], preserved=False)), \
             patch.object(exam, "estimate_last_page_fill", return_value=0.2):
            chosen, tried = exam.choose_page_candidate(Path("a.docx"), Path("b.docx"), exam.PROFILES["b4-horizontal"], {}, target_pages=2)
        self.assertEqual([c["level"] for c in tried], [0, 1, 2, 3])
        self.assertEqual(chosen["level"], 0)
        self.assertEqual(chosen["pdf_pages"], 3)

    def test_report_explains_comfortable_output_when_unfit_kept_at_level0(self):
        profile = exam.PROFILES["b4-horizontal"]
        stats = {"paragraphs": 60, "tables": 0, "preserved": True, "preserve_reason": "objects"}
        page_fit = {"target": 2, "fits": False, "min_pages": 7, "last_page_fill": 0.4, "levels_tried": [0, 3]}
        report = exam.build_report(profile, stats, pdf_pages=7, target_pages=2, compact_level=0, page_fit=page_fit)
        joined = "\n".join(report)
        self.assertIn("放不進 2 頁", joined)
        self.assertIn("不用重轉", joined)
        self.assertNotIn("把目標頁數改成 7 頁，系統會用最少的壓縮", joined)


class AnalyzeSummaryTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        root = Path(self.tmp.name)
        p1 = patch.object(exam, "UPLOAD_DIR", root / "uploads")
        p2 = patch.object(exam, "GENERATED_DIR", root / "out")
        p3 = patch.object(exam, "log_usage")
        for p in (p1, p2, p3):
            p.start()
            self.addCleanup(p.stop)

    def _post_analyze(self, doc: Document, extra_data: dict | None = None) -> dict:
        buf = io.BytesIO()
        doc.save(buf)
        buf.seek(0)
        data = {"file": (buf, "sample.docx"), "profile": "b4-horizontal", **(extra_data or {})}
        with exam.app.test_client() as client:
            res = client.post("/api/analyze", headers={"Origin": exam.SITE_ORIGIN}, data=data)
        self.assertEqual(res.status_code, 200, res.json)
        return res.json

    def test_analyze_previews_kept_title_and_preserved_layout(self):
        img_path = Path(self.tmp.name) / "fig.png"
        Image.new("RGB", (40, 40)).save(img_path)
        doc = Document()
        doc.add_paragraph("測試國民小學 一百一十五學年度上學期期末評量")
        doc.add_paragraph("四年＿＿班　座號＿＿　姓名＿＿＿＿")
        doc.add_paragraph("一、選擇題")
        doc.add_picture(str(img_path), width=Inches(1))
        payload = self._post_analyze(doc)
        summary = "\n".join(payload.get("summary") or [])
        self.assertEqual(payload.get("header"), "kept")
        self.assertEqual(payload.get("preserve_reason"), "objects")
        self.assertIn("已有標題", summary)
        self.assertIn("圖片或公式", summary)
        self.assertEqual(payload.get("diagnostics"), [])

    def test_analyze_previews_system_header_for_plain_exam(self):
        doc = Document()
        doc.add_paragraph("一、選擇題（每題二分）")
        doc.add_paragraph("1. 下列何者正確？")
        payload = self._post_analyze(doc)
        summary = "\n".join(payload.get("summary") or [])
        self.assertEqual(payload.get("header"), "system")
        self.assertIn("系統表頭", summary)
        self.assertIn("完整重套", summary)

    def test_analyze_respects_keep_header_mode(self):
        doc = Document()
        doc.add_paragraph("快樂單元小考")
        doc.add_paragraph("1. 請作答")
        payload = self._post_analyze(doc, {"header_mode": "keep"})
        summary = "\n".join(payload.get("summary") or [])
        self.assertEqual(payload.get("header"), "kept")
        self.assertIn("保留我的標題", summary)


class DailySummaryClientErrorTests(unittest.TestCase):
    def _http_entry(self, path: str, ts: str, status: int = 200) -> dict:
        return {
            "timestamp": ts,
            "httpRequest": {
                "requestMethod": "POST",
                "requestUrl": f"https://exam-format-api.run.app{path}",
                "status": status,
                "latency": "0.5s",
                "remoteIp": "1.2.3.4",
                "referer": "https://cagoooo.github.io/exam-format-app/",
            },
        }

    def _client_error_log(self, ts: str, recovered: bool = False) -> dict:
        payload = {
            "event": "client_error",
            "from_site": True,
            "kind": "server" if recovered else "file",
            "notified": not recovered,
        }
        if recovered:
            payload["recovered"] = True
        return {"timestamp": ts, "jsonPayload": payload}

    def test_recovered_client_errors_are_separated_from_real_errors(self):
        day = datetime.date(2026, 12, 28)
        entries = [
            self._http_entry("/api/client-error", "2026-12-28T05:00:00Z"),
            self._client_error_log("2026-12-28T05:00:00Z", recovered=False),
            self._http_entry("/api/client-error", "2026-12-28T06:00:00Z"),
            self._client_error_log("2026-12-28T06:00:00Z", recovered=True),
            self._http_entry("/api/client-error", "2026-12-28T07:00:00Z"),
            self._client_error_log("2026-12-28T07:00:00Z", recovered=True),
        ]
        fetch = lambda f: [] if "httpRequest.status=200" in f else entries
        lines = exam.build_daily_summary(day, fetch=fetch)
        error_line = next(line for line in lines if "網頁錯誤回報" in line)
        self.assertIn("網頁錯誤回報 1 則（另有自動重試救回 2 次）", error_line)

    def test_no_recovered_errors_keeps_clean_single_number(self):
        day = datetime.date(2026, 12, 28)
        entries = [
            self._http_entry("/api/client-error", "2026-12-28T05:00:00Z"),
            self._client_error_log("2026-12-28T05:00:00Z", recovered=False),
        ]
        fetch = lambda f: [] if "httpRequest.status=200" in f else entries
        lines = exam.build_daily_summary(day, fetch=fetch)
        error_line = next(line for line in lines if "網頁錯誤回報" in line)
        self.assertIn("網頁錯誤回報 1 則", error_line)
        self.assertNotIn("自動重試救回", error_line)


if __name__ == "__main__":
    unittest.main()
