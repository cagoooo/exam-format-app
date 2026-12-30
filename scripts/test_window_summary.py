"""三小時匿名後端摘要：全部用合成日誌，不連 Cloud Logging、不送 Google Chat。"""
import contextlib
import io
import json
import unittest
import urllib.error
from datetime import datetime, timedelta, timezone
from unittest.mock import patch

import app as exam

TPE = timezone(timedelta(hours=8))
SITE = "https://cagoooo.github.io/exam-format-app/"
REVISION = "exam-format-api-00099-abc"
BROWSER = "Mozilla/5.0 (Windows NT 10.0) Chrome/140.0 Safari/537.36"
# 故意塞進合成日誌的假個資；任何一個出現在摘要、回應或送出紀錄都算失敗。
SECRETS = ("203.0.113.77", "王測試", "機密段考卷", "someone@example.com", "Traceback", "secret-token")


def at(text: str) -> datetime:
    return datetime.strptime(text, "%Y-%m-%d %H:%M:%S").replace(tzinfo=TPE)


def stamp(when: datetime) -> str:
    return when.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.%f") + "123Z"


class FakeLogs:
    """依時間範圍回傳合成日誌，模擬 Cloud Logging 的 timestamp 篩選。"""

    def __init__(self):
        self.entries = []
        self.filters = []
        self.serial = 0

    def add(self, when, **body):
        self.serial += 1
        entry = {"timestamp": stamp(when), "insertId": f"id{self.serial}",
                 "resource": {"labels": {"revision_name": REVISION}}, **body}
        self.entries.append(entry)
        return entry

    def http(self, when, path="/api/convert", status=200, referer=SITE, ua=BROWSER):
        return self.add(when, httpRequest={
            "requestMethod": "POST", "requestUrl": f"https://api.example{path}?teacher=王測試", "status": status,
            "latency": "3.2s", "remoteIp": SECRETS[0], "referer": referer, "userAgent": ua,
        })

    def usage(self, when, event="convert", **fields):
        payload = {"event": event, "from_site": True, "ok": True, "elapsed": 3, "warnings": 0, "pdf_kb": 80,
                   "detail": "Traceback 機密段考卷 someone@example.com secret-token", **fields}
        return self.add(when, jsonPayload={k: v for k, v in payload.items() if v is not None})

    def convert(self, when, status=200, **fields):
        self.http(when, status=status)
        self.usage(when + timedelta(seconds=3), **fields)

    def __call__(self, filter_text):
        self.filters.append(filter_text)
        low, high = (datetime.fromisoformat(filter_text.split(mark)[1].split('"')[0])
                     for mark in ('timestamp>="', 'timestamp<"'))
        found = [e for e in self.entries if low <= exam.parse_log_time(e["timestamp"]) < high]
        if exam.WINDOW_LEDGER_EVENT in filter_text:
            found = [e for e in found if (e.get("jsonPayload") or {}).get("event") == exam.WINDOW_LEDGER_EVENT]
        return found


class WindowSummaryTests(unittest.TestCase):
    def setUp(self):
        self.logs = FakeLogs()
        self.sent = []
        self.chat_ok = True
        self.now = at("2026-12-30 06:10:00")
        self.start = at("2026-12-30 03:00:00")
        exam._WINDOW_SENT.clear()
        exam._WINDOW_FAILURE_NOTICED.clear()
        self.enterContext(patch.object(exam, "send_google_chat", side_effect=self._send))
        self.enterContext(patch.object(exam, "WINDOW_QUERY_RETRY_SECONDS", 0))

    def enterContext(self, cm):  # Python 3.10 還沒有內建 enterContext
        value = cm.__enter__()
        self.addCleanup(cm.__exit__, None, None, None)
        return value

    def _send(self, lines):
        self.sent.append("\n".join(lines))
        return self.chat_ok

    def run_window(self, start=None, now=None, dry_run=False, fetch=None):
        """跑一次並把印到標準輸出的送出紀錄收回合成日誌，模擬 Cloud Logging 收錄。"""
        now = now or self.now
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            body, status = exam.run_window_summary(start or self.start, now, dry_run=dry_run, fetch=fetch or self.logs)
        printed = [json.loads(line) for line in out.getvalue().splitlines() if line.startswith("{")]
        for payload in printed:
            self.logs.add(now, jsonPayload=payload)
        combined = json.dumps(body, ensure_ascii=False) + json.dumps(printed, ensure_ascii=False) + "\n".join(self.sent)
        for secret in SECRETS:
            self.assertNotIn(secret, combined)
        return body, status

    def previous_sent(self):
        """先讓上一段正常送出，避免每個測試都多一行「上一段沒有送出紀錄」。"""
        self.run_window(self.start - timedelta(hours=3), self.now - timedelta(hours=3))
        self.sent.clear()

    # ---- 內容 ----

    def test_zero_events_is_reported_as_no_data_not_failure(self):
        body, status = self.run_window()
        self.assertEqual((status, body["status"], body["sent"]), (200, "NO_DATA", True))
        self.assertIn("EXAM3H-20261230-03", body["text"])
        self.assertIn("2026-12-30 03:00–06:00", body["text"])
        self.assertIn("查核完成：2026-12-30", body["text"])
        self.assertIn("不是查詢失敗", body["text"])
        self.assertIn("無法核實", body["text"])

    def test_success(self):
        self.logs.convert(at("2026-12-30 04:00:00"))
        body, _ = self.run_window()
        self.assertEqual(body["status"], "OK")
        self.assertIn("轉檔嘗試 1 次：成功 1、失敗 0", body["text"])
        self.assertIn("Word＋PDF 齊全 1", body["text"])
        self.assertIn("僅 Word／缺 PDF 0", body["text"])
        self.assertIn(f"{REVISION}（1 筆）", body["text"])
        self.assertIn("不代表文件內容或排版正確", body["text"])

    def test_failures_split_4xx_5xx_and_error_types(self):
        self.logs.convert(at("2026-12-30 04:00:00"), status=400, ok=False, code="CONVERT_FAILED")
        self.logs.http(at("2026-12-30 04:10:00"), status=504)
        self.logs.http(at("2026-12-30 04:20:00"), path="/api/analyze", status=413)
        self.logs.usage(at("2026-12-30 04:30:00"), event="client_error", kind="timeout")
        self.logs.usage(at("2026-12-30 04:31:00"), event="client_error", kind="timeout", recovered=True)
        self.logs.usage(at("2026-12-30 04:40:00"), event="analyze", ok=False, code="王測試")
        text = self.run_window()[0]["text"]
        self.assertIn("轉檔嘗試 2 次：成功 0、失敗 2", text)
        self.assertIn("4xx 2 次（400×1、413×1）", text)
        self.assertIn("5xx 1 次（504×1）", text)
        self.assertIn("CONVERT_FAILED×1", text)
        self.assertIn("網頁等待逾時×1", text)
        self.assertIn("OTHER×1", text)

    def test_missing_pdf_is_not_counted_as_complete(self):
        self.logs.convert(at("2026-12-30 04:00:00"))
        self.logs.convert(at("2026-12-30 04:10:00"), warnings=1, pdf_kb=None, pdf_error="converter_timeout")
        self.logs.http(at("2026-12-30 04:20:00"))  # 有回應 200，但沒有對應的統計紀錄
        text = self.run_window()[0]["text"]
        self.assertIn("成功 3、失敗 0", text)
        self.assertIn("Word＋PDF 齊全 1", text)
        self.assertIn("僅 Word／缺 PDF 1", text)
        self.assertIn("無法確認 1", text)
        self.assertIn("converter_timeout×1", text)

    def test_site_synthetic_warmup_and_blocked_are_separate(self):
        when = at("2026-12-30 04:00:00")
        self.logs.convert(when)
        self.logs.http(when, referer="", ua="python-requests/2.32")
        self.logs.usage(when, from_site=False)
        self.logs.http(when, status=500, ua="Mozilla/5.0 HeadlessChrome/140.0")
        self.logs.usage(when, automated=True, ok=False, code="CONVERT_FAILED")
        self.logs.http(when, path="/api/warmup")
        self.logs.usage(when, event="warmup", from_site=None, warmed=True, reason="warmed")
        self.logs.usage(when, event="warmup", from_site=None, warmed=False, reason="failed")
        self.logs.http(when, status=403, referer="https://evil.example/")
        text = self.run_window()[0]["text"]
        self.assertIn("🌐 正式網站｜轉檔嘗試 1 次：成功 1、失敗 0", text)
        self.assertIn("🧪 合成測試｜轉檔嘗試 2 次：成功 1、失敗 1", text)
        self.assertIn("🔥 暖機｜呼叫 1 次：實際暖機 1、略過 0、失敗 1", text)
        self.assertIn("⛔ 被擋下（403）｜1 次", text)
        site = next(line for line in text.splitlines() if line.startswith("🚦"))
        self.assertIn("5xx 0 次", site)

    def test_request_without_revision_label_is_still_data(self):
        self.logs.http(at("2026-12-30 04:00:00"))["resource"] = {}
        body, _ = self.run_window()
        self.assertEqual(body["status"], "OK")
        self.assertIn("無法核實", body["text"])

    # ---- 去重、邊界、遲到 ----

    def test_duplicate_log_entries_count_once(self):
        self.logs.convert(at("2026-12-30 04:00:00"))
        self.logs.entries += [dict(e) for e in self.logs.entries]
        self.assertIn("轉檔嘗試 1 次：成功 1", self.run_window()[0]["text"])

    def test_boundaries_across_midnight(self):
        self.logs.convert(at("2026-12-29 23:59:58"))  # 前一天開始，跨過午夜才寫統計
        self.logs.http(at("2026-12-30 00:00:00"), status=500)
        self.logs.http(at("2026-12-30 03:00:00"), status=500)
        night = self.run_window(at("2026-12-29 21:00:00"), at("2026-12-30 00:10:00"))[0]
        self.assertEqual(night["window_id"], "EXAM3H-20261229-21")
        self.assertIn("2026-12-29 21:00–24:00", night["text"])
        self.assertIn("成功 1、失敗 0", night["text"])
        self.assertIn("Word＋PDF 齊全 1", night["text"])
        dawn = self.run_window(at("2026-12-30 00:00:00"), at("2026-12-30 03:10:00"))[0]
        self.assertEqual(dawn["window_id"], "EXAM3H-20261230-00")
        self.assertIn("轉檔嘗試 1 次：成功 0、失敗 1", dawn["text"])
        self.assertNotIn("更正", dawn["text"])

    def test_retry_does_not_send_twice_even_on_another_instance(self):
        self.assertTrue(self.run_window()[0]["sent"])
        again = self.run_window()[0]
        self.assertEqual((again["duplicate"], again["sent"]), (True, False))
        exam._WINDOW_SENT.clear()  # 換一台機器：記憶體沒有了，只能靠送出紀錄
        again = self.run_window()[0]
        self.assertEqual((again["duplicate"], again["sent"]), (True, False))
        self.assertEqual(len(self.sent), 1)

    def test_late_log_is_corrected_in_next_window(self):
        self.previous_sent()
        self.logs.convert(at("2026-12-30 01:00:00"))  # 上一段送出後才收到的日誌
        text = self.run_window()[0]["text"]
        self.assertIn("🔁 上一段更正（EXAM3H-20261230-00）：轉檔嘗試 0→1、成功 0→1", text)
        self.assertEqual(len(self.sent), 1)

    def test_no_correction_when_previous_unchanged(self):
        self.logs.convert(at("2026-12-30 01:00:00"))
        self.previous_sent()
        text = self.run_window()[0]["text"]
        self.assertNotIn("更正", text)
        self.assertNotIn("沒有送出紀錄", text)

    def test_missing_previous_summary_is_backfilled(self):
        self.logs.convert(at("2026-12-30 01:00:00"))
        text = self.run_window()[0]["text"]
        self.assertIn("上一段（EXAM3H-20261230-00）查不到送出紀錄", text)
        self.assertIn("嘗試 1、成功 1", text)

    # ---- 失敗 ----

    def test_query_failure_is_distinct_and_retryable(self):
        def broken(_filter):
            raise urllib.error.HTTPError("https://logging.example/secret-token", 403, "王測試", {}, None)
        body, status = self.run_window(fetch=broken)
        self.assertEqual((status, body["status"], body["ok"]), (503, "QUERY_FAILED", False))
        self.assertIn("狀態：QUERY_FAILED｜查詢失敗", self.sent[0])
        self.assertNotIn("NO_DATA", self.sent[0])
        self.assertIn("HTTP 403", self.sent[0])
        self.assertNotIn("轉檔嘗試", self.sent[0])
        self.run_window(fetch=broken)
        self.assertEqual(len(self.sent), 1, "同一段的失敗通知只送一次")
        recovered, status = self.run_window()  # 排程重試成功，用同一識別碼補上
        self.assertEqual((status, recovered["status"], recovered["sent"]), (200, "NO_DATA", True))

    def test_transient_query_error_recovers_without_failure_notice(self):
        calls = []

        def flaky(filter_text):
            calls.append(1)
            if len(calls) == 1:
                raise TimeoutError
            return self.logs(filter_text)
        self.assertEqual(self.run_window(fetch=flaky)[1], 200)
        self.assertEqual(len(self.sent), 1)

    def test_chat_failure_asks_scheduler_to_retry(self):
        self.chat_ok = False
        body, status = self.run_window()
        self.assertEqual((status, body["sent"]), (502, False))
        self.chat_ok = True
        self.assertTrue(self.run_window()[0]["sent"])

    def test_truncated_query_raises_only_in_strict_mode(self):
        class Page(io.BytesIO):
            pass
        page = json.dumps({"entries": [{"a": 1}], "nextPageToken": "more"}).encode()
        meta = lambda path: '{"access_token": "x"}' if "token" in path else "p"
        with patch.object(exam, "_metadata", side_effect=meta), \
                patch.object(exam.urllib.request, "urlopen", side_effect=lambda *a, **k: Page(page)):
            self.assertEqual(len(exam.fetch_log_entries("f", max_pages=2)), 2)
            with self.assertRaises(exam.LogQueryIncomplete):
                exam.fetch_log_entries("f", max_pages=2, strict=True)

    def test_dry_run_sends_and_records_nothing(self):
        body, status = self.run_window(dry_run=True)
        self.assertEqual((status, body["sent"], self.sent), (200, False, []))
        self.assertEqual(self.logs.entries, [])

    # ---- 區間選擇與端點 ----

    def test_window_selection_waits_for_logs_to_settle(self):
        pick = lambda text: exam.latest_closed_window(at(text)).strftime("%m-%d %H")
        self.assertEqual(pick("2026-12-30 03:10:00"), "12-30 00")
        self.assertEqual(pick("2026-12-30 03:02:00"), "12-29 21")
        self.assertEqual(pick("2026-12-30 00:10:00"), "12-29 21")
        self.assertEqual(pick("2027-01-01 00:10:00"), "12-31 21")

    def _post(self, authorized=True, headers=None, **body):
        captured = {}

        def fake_run(start, now, dry_run=False):
            captured.update(start=start, dry_run=dry_run)
            return {"ok": True}, 200
        with patch.object(exam, "summary_caller_ok", return_value=authorized), \
                patch.object(exam, "run_window_summary", side_effect=fake_run), exam.app.test_client() as client:
            res = client.post("/tasks/window-summary", json=body, headers=headers or {})
        return res.status_code, captured

    def test_endpoint_requires_scheduler_token(self):
        self.assertEqual(self._post(authorized=False), (403, {}))

    def test_endpoint_uses_schedule_time_so_late_retry_keeps_window(self):
        scheduled = (datetime.now(TPE) - timedelta(hours=4)).replace(microsecond=0)
        header = {"X-CloudScheduler-ScheduleTime": scheduled.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")}
        self.assertEqual(self._post(headers=header)[1]["start"], exam.latest_closed_window(scheduled))

    def test_endpoint_ignores_bad_schedule_time(self):
        for value in ("garbage", "2001-01-01T00:00:00Z", "2099-01-01T00:00:00Z"):
            status, got = self._post(headers={"X-CloudScheduler-ScheduleTime": value})
            self.assertEqual(status, 200)
            self.assertLess(datetime.now(TPE) - got["start"], timedelta(hours=6, minutes=10))

    def test_endpoint_validates_explicit_window(self):
        yesterday = (datetime.now(TPE) - timedelta(days=1)).strftime("%Y-%m-%d")
        status, got = self._post(window=f"{yesterday}T06", dry_run=True)
        self.assertEqual((status, got["start"].hour, got["dry_run"]), (200, 6, True))
        too_old = (datetime.now(TPE) - timedelta(days=40)).strftime("%Y-%m-%d")
        for bad in (f"{yesterday}T07", "abc", "2099-01-01T00", f"{too_old}T00"):
            self.assertEqual(self._post(window=bad)[0], 400, bad)

    # ---- 不影響既有功能 ----

    def test_daily_summary_ignores_window_ledger(self):
        day = at("2026-12-30 00:00:00").date()
        self.logs.convert(at("2026-12-30 04:00:00"))
        before = exam.build_daily_summary(day, fetch=self.logs)
        self.run_window()
        self.assertEqual(exam.build_daily_summary(day, fetch=self.logs), before)

    def test_daily_dry_run_never_sends(self):
        with patch.object(exam, "summary_caller_ok", return_value=True), \
                patch.object(exam, "build_daily_summary", return_value=["內容"]), exam.app.test_client() as client:
            for body, query, sends in (({"dry_run": True}, "", 0), ({"dry_run": "true"}, "", 0), ({"dry_run": 1}, "", 0),
                                       ({}, "?dry_run=true", 0), ({"dry_run": False}, "", 1), ({"dry_run": "false"}, "", 1), ({}, "", 1)):
                self.sent.clear()
                res = client.post(f"/tasks/daily-summary{query}", json=body)
                self.assertEqual((res.status_code, res.get_json()["sent"], len(self.sent)), (200, bool(sends), sends), (body, query))

    def test_log_line_is_written_in_one_piece(self):
        # 本文和換行分兩次寫，兩件同時完成時會黏成一行，Cloud Logging 就認不出來（2026-12-28 實際發生）。
        writes = []

        class Recorder(io.StringIO):
            def write(self, text):
                writes.append(text)
                return len(text)
        with contextlib.redirect_stdout(Recorder()):
            exam.write_log_line({"event": "a"})
        self.assertEqual(writes, ['{"event": "a"}\n'])

    def test_usage_log_marks_automation_without_storing_user_agent(self):
        for ua, expected in ((BROWSER, None), ("Mozilla/5.0 HeadlessChrome/140.0", True)):
            out = io.StringIO()
            with exam.app.test_request_context(headers={"User-Agent": ua, "Referer": SITE}), contextlib.redirect_stdout(out):
                exam.log_usage("convert", ok=True)
            self.assertEqual(json.loads(out.getvalue()).get("automated"), expected)
            self.assertNotIn("Mozilla", out.getvalue())


if __name__ == "__main__":
    unittest.main()
