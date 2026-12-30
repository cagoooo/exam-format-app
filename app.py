from __future__ import annotations

import base64
import json
import os
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import traceback
import urllib.error
import urllib.parse
import urllib.request
import uuid
import zipfile
from collections import Counter
from copy import deepcopy
from dataclasses import dataclass, replace
from datetime import datetime, timedelta, timezone
from email import message_from_bytes
from io import BytesIO
from pathlib import Path

from flask import Flask, jsonify, render_template, request, send_file
from werkzeug.exceptions import HTTPException
from werkzeug.utils import secure_filename

from docx import Document
from lxml import etree, html as lxml_html
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.text.run import Run
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.part import Part
from docx.oxml import OxmlElement
from docx.oxml.ns import nsmap, qn
from docx.shared import Inches, Pt, Twips


ROOT = Path(__file__).resolve().parent
DATA_DIR = Path(os.environ.get("EXAM_FORMAT_DATA_DIR", ROOT))
UPLOAD_DIR = DATA_DIR / "uploads"
GENERATED_DIR = DATA_DIR / "generated"
CONFIG_DIR = ROOT / "config"
PROFILE_PATH = CONFIG_DIR / "profiles.json"
VERSION_PATH = ROOT / "version.json"
ALLOWED_EXT = {".doc", ".docx"}
MAX_UPLOAD_BYTES = 25 * 1024 * 1024
JOB_TTL_SECONDS = int(os.environ.get("JOB_TTL_SECONDS", "1800"))
SCHOOL_NAME = "桃園市龍潭區石門國民小學"
APP_TITLE = "考卷格式自動校正系統"
APP_DESCRIPTION = "固定版面、頁數檢查、Word 與 PDF 輸出的考卷格式標準化工具。"
ASSET_VERSION = "20260706-og1"
# 轉換結果直接放在回應裡（base64），避免 Cloud Run 多台機器時下載被分到別台而找不到檔案。
INLINE_RESULT_MAX_BYTES = 24 * 1024 * 1024
MAX_PREVIEW_PAGES = 4


@dataclass(frozen=True)
class ExamProfile:
    key: str
    label: str
    width: int
    height: int
    margins: dict[str, int]
    columns: int = 2
    column_space: int = 425
    column_separator: bool = True
    header_footer: tuple[int, int] = (851, 992)
    title_size: int = 16
    body_size: int = 11
    question_size: int = 11
    line_spacing: int = 15
    table_font_size: int = 9
    font: str = "標楷體"


def load_profiles() -> dict[str, ExamProfile]:
    raw = json.loads(PROFILE_PATH.read_text(encoding="utf-8"))
    profiles: dict[str, ExamProfile] = {}
    for key, value in raw.items():
        profiles[key] = ExamProfile(
            key=key,
            label=value["label"],
            width=value["width"],
            height=value["height"],
            margins=value["margins"],
            columns=value.get("columns", 2),
            column_space=value.get("column_space", 425),
            column_separator=value.get("column_separator", True),
            header_footer=tuple(value.get("header_footer", [851, 992])),
            title_size=value.get("title_size", 16),
            body_size=value.get("body_size", 11),
            question_size=value.get("question_size", 11),
            line_spacing=value.get("line_spacing", 15),
            table_font_size=value.get("table_font_size", 9),
            font=value.get("font", "標楷體"),
        )
    return profiles


def load_app_version() -> str:
    try:
        return json.loads(VERSION_PATH.read_text(encoding="utf-8")).get("version", ASSET_VERSION)
    except Exception:
        return ASSET_VERSION


PROFILES: dict[str, ExamProfile] = load_profiles()


app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD_BYTES


ALLOWED_ORIGINS = {"https://cagoooo.github.io"}
_LOCAL_ORIGIN = re.compile(r"^http://(localhost|127\.0\.0\.1)(:\d+)?$")


def origin_allowed(origin: str | None) -> bool:
    """只允許正式網站與本機開發呼叫 API。"""
    return bool(origin) and (origin in ALLOWED_ORIGINS or bool(_LOCAL_ORIGIN.match(origin)))


@app.before_request
def block_foreign_origins():
    # 跨網域設定（CORS）只能讓別的網站「讀不到回應」，伺服器還是會照做；
    # 所以 POST /api/* 在門口就檢查來源，不是正式網站來的一律不處理。
    if request.method != "POST" or not request.path.startswith("/api/"):
        return None
    origin = request.headers.get("Origin")
    if origin_allowed(origin):
        return None
    notify_blocked_origin(origin)
    return error_response("這個服務只接受考卷格式自動校正系統網站的請求。", 403, "ORIGIN_NOT_ALLOWED")


@app.after_request
def add_cors_headers(response):
    origin = request.headers.get("Origin")
    if origin_allowed(origin):
        response.headers["Access-Control-Allow-Origin"] = origin
        response.headers["Access-Control-Allow-Methods"] = "GET, POST, OPTIONS"
        response.headers["Access-Control-Allow-Headers"] = "Content-Type"
    response.headers["Vary"] = "Origin"
    return response


def ensure_work_dirs() -> None:
    UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    GENERATED_DIR.mkdir(parents=True, exist_ok=True)


def cleanup_expired_jobs() -> None:
    now = time.time()
    for root in (UPLOAD_DIR, GENERATED_DIR):
        if not root.exists():
            continue
        for job_dir in root.iterdir():
            if not job_dir.is_dir():
                continue
            try:
                age = now - job_dir.stat().st_mtime
            except FileNotFoundError:
                continue
            if age > JOB_TTL_SECONDS:
                shutil.rmtree(job_dir, ignore_errors=True)


def create_job_dirs() -> tuple[str, Path, Path]:
    ensure_work_dirs()
    cleanup_expired_jobs()
    job_id = uuid.uuid4().hex
    upload_dir = UPLOAD_DIR / job_id
    generated_dir = GENERATED_DIR / job_id
    upload_dir.mkdir(parents=True, exist_ok=False)
    generated_dir.mkdir(parents=True, exist_ok=False)
    return job_id, upload_dir, generated_dir


def resolve_job_file(root: Path, job_id: str, filename: str) -> Path | None:
    if not re.fullmatch(r"[0-9a-f]{32}", job_id):
        return None
    job_dir = (root / job_id).resolve()
    root_resolved = root.resolve()
    if job_dir.parent != root_resolved or not job_dir.exists():
        return None
    if time.time() - job_dir.stat().st_mtime > JOB_TTL_SECONDS:
        shutil.rmtree(job_dir, ignore_errors=True)
        return None
    path = (job_dir / filename).resolve()
    if path.parent != job_dir or not path.exists():
        return None
    os.utime(job_dir, None)
    return path


def public_file_path(kind: str, job_id: str, filename: str) -> str:
    return f"/{kind}/{job_id}/{filename}"


def error_response(message: str, status: int = 400, code: str = "REQUEST_ERROR", details: list[str] | None = None):
    return jsonify({"ok": False, "error": message, "code": code, "details": details or []}), status


# ---------- Google Chat 即時通知（老師回報、轉檔錯誤、前端錯誤） ----------
# webhook 網址只放在 Cloud Run 的 Secret Manager（環境變數 GOOGLE_CHAT_WEBHOOK_URL），不進原始碼。

TAIPEI_TZ = timezone(timedelta(hours=8))
FEEDBACK_CATEGORIES = ("轉檔結果有誤", "網站出錯或卡住", "功能建議", "其他")
CLIENT_ERROR_KINDS = {
    "network": "連不上轉檔伺服器",
    "timeout": "等待逾時",
    "server": "伺服器回應異常",
    "script": "網頁程式錯誤",
    "file": "手機或電腦讀不到所選檔案",
}
CLIENT_ACTIONS = {"select": "選擇檔案", "analyze": "分析原始檔", "convert": "校正並輸出", "clear": "清除", "page": "瀏覽網頁", "feedback": "送出回報"}
PAGE_STATES = {"visible": "一直在前景", "hidden": "失敗時在背景", "went-hidden": "途中曾切到背景（切 App、鎖螢幕）"}
_notify_lock = threading.Lock()
_rate_hits: dict[str, list[float]] = {}
_recent_alerts: dict[str, float] = {}
_CONTROL_CHARS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f�]")


def clean_text(value, limit: int) -> str:
    """去掉控制字元與亂碼符號，避免通知被塞奇怪內容；超過長度就截斷。"""
    text = _CONTROL_CHARS.sub("", str(value or "")).strip()
    return text if len(text) <= limit else text[: limit - 1] + "…"


def client_ip() -> str:
    forwarded = request.headers.get("X-Forwarded-For", "")
    return (forwarded.split(",")[0].strip() if forwarded else "") or (request.remote_addr or "")


def mask_ip(ip: str) -> str:
    if "." in ip:
        parts = ip.split(".")
        return ".".join(parts[:2] + ["*", "*"]) if len(parts) == 4 else "未知"
    if ":" in ip:
        return ":".join(ip.split(":")[:2]) + ":*"
    return "未知"


def short_user_agent(ua: str) -> str:
    ua = ua or ""
    browser = next(
        # App 內建瀏覽器要排在一般瀏覽器前面（它們的 UA 也含 Safari/Chrome）；Threads 的內部代號是 Barcelona。
        (name for key, name in (("Line/", "LINE 內建瀏覽器"), ("Barcelona", "Threads 內建瀏覽器"),
                                ("Instagram", "Instagram 內建瀏覽器"), ("MicroMessenger", "微信內建瀏覽器"),
                                ("Messenger", "Messenger 內建瀏覽器"), ("FBAN", "Facebook 內建瀏覽器"),
                                ("FBAV", "Facebook 內建瀏覽器"), ("FB_IAB", "Facebook 內建瀏覽器"), ("KAKAOTALK", "KakaoTalk 內建瀏覽器"),
                                ("GSA/", "Google App 內建瀏覽器"), ("Edg/", "Edge"), ("OPR/", "Opera"), ("SamsungBrowser", "Samsung 瀏覽器"), ("Firefox/", "Firefox"),
                                ("CriOS", "Chrome"), ("Chrome/", "Chrome"), ("Safari/", "Safari")) if key in ua),
        "其他瀏覽器",
    )
    system = next(
        (name for key, name in (("iPad", "iPad"), ("iPhone", "iPhone"), ("Android", "Android"), ("Windows", "Windows"),
                                ("Mac OS X", "Mac"), ("CrOS", "Chromebook"), ("Linux", "Linux")) if key in ua),
        "未知系統",
    )
    return f"{browser} / {system}"


def rate_limited(key: str, limit: int, window_seconds: int) -> bool:
    now = time.time()
    with _notify_lock:
        hits = [t for t in _rate_hits.get(key, []) if now - t < window_seconds]
        if len(hits) >= limit:
            _rate_hits[key] = hits
            return True
        hits.append(now)
        _rate_hits[key] = hits
        if len(_rate_hits) > 2000:
            _rate_hits.clear()
    return False


def recently_alerted(key: str, window_seconds: int = 600) -> bool:
    """同一個錯誤 10 分鐘內只通知一次，避免一直洗版。"""
    now = time.time()
    with _notify_lock:
        last = _recent_alerts.get(key)
        if last and now - last < window_seconds:
            return True
        _recent_alerts[key] = now
        if len(_recent_alerts) > 2000:
            _recent_alerts.clear()
    return False


def taipei_now() -> str:
    return datetime.now(TAIPEI_TZ).strftime("%Y-%m-%d %H:%M:%S")


def send_google_chat(lines: list[str]) -> bool:
    webhook = os.environ.get("GOOGLE_CHAT_WEBHOOK_URL", "").strip()
    if not webhook.startswith("https://chat.googleapis.com/"):
        app.logger.warning("Google Chat webhook 未設定，通知只寫入紀錄：%s", " | ".join(lines)[:500])
        return False
    body = json.dumps({"text": "\n".join(lines)[:3800]}, ensure_ascii=False).encode("utf-8")
    req = urllib.request.Request(webhook, data=body, headers={"Content-Type": "application/json; charset=UTF-8"}, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=3) as res:
            return 200 <= res.status < 300
    except Exception as exc:  # 通知失敗不能影響老師轉檔
        app.logger.warning("Google Chat 通知失敗：%s", exc)
        return False


def request_context_lines() -> list[str]:
    return [
        f"🕒 時間：{taipei_now()}（台北）",
        f"🏷️ 版本：{load_app_version()}",
        f"🌐 來源：{mask_ip(client_ip())}｜{short_user_agent(request.headers.get('User-Agent', ''))}",
    ]


def upload_context_lines(file, elapsed: float | None = None) -> list[str]:
    lines = []
    if file is not None and file.filename:
        size = request.content_length or 0
        size_text = f"{size / 1024 / 1024:.1f} MB" if size >= 1024 * 1024 else f"{max(1, round(size / 1024))} KB"
        lines.append(f"📄 檔名：{clean_text(file.filename, 80)}（約 {size_text}）")
    profile_key = request.form.get("profile", "")
    profile = PROFILES.get(profile_key)
    lines.append(f"📐 版面：{profile.label if profile else '未指定'}｜目標頁數：{clean_text(request.form.get('target_pages', ''), 4) or '不限'}")
    if elapsed is not None:
        lines.append(f"⏱️ 耗時：{elapsed:.1f} 秒")
    return lines


_PATH_PATTERN = re.compile(r"(?:[A-Za-z]:\\|/(?:tmp|app|usr|home|var|opt)/)(?:[^\s'\"\\/]+[\\/])*([^\s'\"\\/]+)")
ERROR_HINTS = (
    (("PackageNotFoundError", "BadZipFile", "File is not a zip file"), "檔案不是真正的 .docx（可能是舊版 .doc、WPS 或其他格式改了副檔名，或檔案已損毀）。"),
    (("TimeoutExpired", "轉檔逾時"), "LibreOffice 處理太久，常見原因是圖片很多或很大。"),
    (("MemoryError", "Killed", "memory"), "伺服器記憶體不足，可能是檔案太大或同時太多人轉檔。"),
    (("password", "encrypt", "加密"), "檔案可能設了密碼保護。"),
    (("LibreOffice",), "LibreOffice 轉檔失敗，檔案格式可能較特殊。"),
)


def hide_paths(text: str) -> str:
    """錯誤訊息裡的伺服器路徑只留檔名，避免通知裡出現內部資料夾結構。"""
    return _PATH_PATTERN.sub(lambda m: m.group(1), text)


def error_hint(text: str) -> str:
    lowered = text.lower()
    for keys, hint in ERROR_HINTS:
        if any(key.lower() in lowered for key in keys):
            return hint
    return ""


def short_traceback(exc: BaseException) -> str:
    frames = traceback.extract_tb(exc.__traceback__)
    where = ""
    if frames:
        last = frames[-1]
        where = f"（{Path(last.filename).name}:{last.lineno} {last.name}）"
    return clean_text(hide_paths(f"{type(exc).__name__}: {exc}") + where, 600)


def notify_server_error(title: str, code: str, exc: BaseException | None = None, detail: str = "", file=None, elapsed: float | None = None) -> None:
    detail = detail or (short_traceback(exc) if exc else "")
    if exc is not None:
        app.logger.error("%s %s\n%s", code, detail, "".join(traceback.format_exception(type(exc), exc, exc.__traceback__))[-4000:])
    key = f"{code}|{detail[:120]}|{getattr(file, 'filename', '')}"
    if recently_alerted(key):
        return
    # PDF export reads a server-generated DOCX, not the teacher's original upload.
    hint = "" if code == "PDF_EXPORT_FAILED" else error_hint(detail)
    send_google_chat(
        [f"🔴 *{title}｜{APP_TITLE}*", f"🧩 錯誤代碼：{code}", f"🔍 細節：{detail or '（無）'}"]
        + ([f"💡 可能原因：{hint}"] if hint else [])
        + upload_context_lines(file, elapsed)
        + request_context_lines()
    )


def allowed_file(filename: str) -> bool:
    return Path(filename).suffix.lower() in ALLOWED_EXT


def safe_upload_name(filename: str) -> str:
    ext = Path(filename).suffix.lower()
    stem = secure_filename(Path(filename).stem) or "exam"
    return f"{stem}-{uuid.uuid4().hex[:8]}{ext}"


def find_soffice() -> str | None:
    for command in ("soffice", "libreoffice"):
        resolved = shutil.which(command)
        if resolved:
            return resolved
    return None


_USAGE_LOCK = threading.Lock()
_ACTIVE_JOBS = {"analyze": 0, "convert": 0}
_LO_TIMER = threading.local()


def track_active(kind: str, delta: int) -> int:
    """回傳變動後同一台機器上正在處理的件數，用來判斷變慢是不是因為大家同時轉檔。"""
    with _USAGE_LOCK:
        _ACTIVE_JOBS[kind] = max(0, _ACTIVE_JOBS[kind] + delta)
        return _ACTIVE_JOBS["analyze"] + _ACTIVE_JOBS["convert"]


def reset_lo_timer() -> None:
    _LO_TIMER.seconds = 0.0
    _LO_TIMER.runs = 0
    _LO_TIMER.source_kind = None


_LOG_LINE_LOCK = threading.Lock()


def write_log_line(record: dict) -> None:
    """寫一行 JSON 紀錄。本文和換行必須一次寫出，否則兩件同時完成會黏成一行，Cloud Logging 認不出來而漏記。"""
    line = json.dumps(record, ensure_ascii=False) + "\n"
    with _LOG_LINE_LOCK:
        sys.stdout.write(line)
        sys.stdout.flush()


# 自動化測試工具的瀏覽器標記。只用來判斷「是不是測試」，紀錄裡只留是／否，不留原始字串。
AUTOMATED_UA = re.compile(
    r"HeadlessChrome|Playwright|Puppeteer|Selenium|PhantomJS|python-requests|python-urllib|curl/|Wget/|PostmanRuntime|node-fetch|undici",
    re.IGNORECASE,
)


def log_usage(event: str, **fields) -> None:
    """每次使用寫一行 JSON 到標準輸出，Cloud Logging 會解析成 jsonPayload。

    只記數字與設定（耗時、頁數、檔案大小、同時處理件數），不記檔名、教師姓名或考卷內容。
    """
    record = {"severity": "INFO", "message": f"usage {event}", "event": event}
    # 從正式網站送來的才算老師使用；測試程式沒有 Referer，每日摘要會排除。
    record["from_site"] = request.headers.get("Referer", "").startswith(SITE_ORIGIN + "/")
    if AUTOMATED_UA.search(request.headers.get("User-Agent", "")):
        record["automated"] = True
    record.update({key: value for key, value in fields.items() if value is not None})
    write_log_line(record)


# LibreOffice 設定檔夾「輪流借用」：第一次用一個新設定檔夾要多花好幾秒建立。
# 用「最後還回來的先借出」（LIFO），剛用過、已經熱好的那一份會優先給下一位老師；
# 暖機（/api/warmup）熱好的也是這一份。數量等於 gunicorn 執行緒數，同時轉檔不會共用同一份而卡住。
LO_PROFILE_SLOTS = 4
_LO_PROFILE_POOL: "queue.LifoQueue[int]" = queue.LifoQueue()
for _slot in reversed(range(LO_PROFILE_SLOTS)):
    _LO_PROFILE_POOL.put(_slot)
_LAST_LO_RUN = {"at": 0.0}


class LibreOfficeCrash(RuntimeError):
    """LibreOffice 自己當掉（不是檔案格式的問題），值得再試一次。"""


def lo_profile_dir(slot: int | None) -> Path:
    # 同時轉檔的每一件各用一份 LibreOffice 設定檔夾，避免多位老師同時轉檔時互相卡住或沒產出檔案。
    name = f"slot{slot}" if slot is not None else f"thread{threading.get_ident()}"
    return Path(tempfile.gettempdir()) / f"exam-format-lo-profile-{name}"


def convert_with_libreoffice(path: Path, target_ext: str, html_source: bool = False) -> Path:
    lo_started = time.time()
    try:
        slot = _LO_PROFILE_POOL.get(timeout=150)
    except queue.Empty:
        slot = None
    try:
        try:
            return _convert_with_libreoffice(path, target_ext, slot, html_source)
        except LibreOfficeCrash:
            # 剛啟動時偶爾會當掉（同時轉檔、設定檔夾還沒建好），換乾淨的設定檔夾再跑一次通常就好。
            write_log_line({"severity": "INFO", "message": "libreoffice crashed, retrying", "event": "lo_crash_retry"})
            shutil.rmtree(lo_profile_dir(slot), ignore_errors=True)
            return _convert_with_libreoffice(path, target_ext, slot, html_source)
    finally:
        if slot is not None:
            _LO_PROFILE_POOL.put(slot)
        _LAST_LO_RUN["at"] = time.time()
        _LO_TIMER.seconds = getattr(_LO_TIMER, "seconds", 0.0) + (time.time() - lo_started)
        _LO_TIMER.runs = getattr(_LO_TIMER, "runs", 0) + 1


def _convert_with_libreoffice(path: Path, target_ext: str, slot: int | None = None, html_source: bool = False) -> Path:
    soffice = find_soffice()
    if not soffice:
        raise RuntimeError("線上轉檔需要 LibreOffice；目前執行環境找不到 soffice/libreoffice。")

    out_dir = path.parent
    before = {p.name for p in out_dir.glob(f"*{target_ext}")}
    profile_dir = lo_profile_dir(slot)
    # 網頁格式預設會用「Writer/Web」開啟，那個模式不能存成 docx（no export filter），要指定用一般 Writer 開。
    in_filter = ["--infilter=HTML (StarWriter)"] if html_source else []
    out_format = "docx:MS Word 2007 XML" if html_source and target_ext == ".docx" else target_ext.lstrip(".")
    try:
        subprocess.run(
            [
                soffice,
                f"-env:UserInstallation={profile_dir.as_uri()}",
                "--headless",
                "--nologo",
                "--nofirststartwizard",
                *in_filter,
                "--convert-to",
                out_format,
                "--outdir",
                str(out_dir),
                str(path),
            ],
            check=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            timeout=120,
        )
    except subprocess.TimeoutExpired as exc:
        raise RuntimeError("轉檔逾時。檔案可能太大、內容過於複雜，請先移除大型圖片或分成較小份考卷後再試。") from exc
    except subprocess.CalledProcessError as exc:
        stderr = exc.stderr.decode("utf-8", errors="ignore") if exc.stderr else ""
        crashed = exc.returncode < 0 or "terminate called" in stderr
        raise (LibreOfficeCrash if crashed else RuntimeError)(f"LibreOffice 轉檔失敗。請確認檔案沒有加密、損毀或仍被 Word 開啟。{stderr[:200]}") from exc
    expected = path.with_suffix(target_ext)
    if expected.exists():
        return expected
    after = [p for p in out_dir.glob(f"*{target_ext}") if p.name not in before]
    if after:
        return after[0]
    raise RuntimeError(f"LibreOffice 已執行，但沒有產生 {target_ext} 檔。")


def convert_doc_to_docx(path: Path) -> Path:
    if sys.platform != "win32":
        return convert_with_libreoffice(path, ".docx")
    out = path.with_suffix(".docx")
    try:
        import win32com.client  # type: ignore

        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        doc = word.Documents.Open(str(path))
        doc.SaveAs(str(out), FileFormat=16)
        doc.Close(False)
        word.Quit()
        return out
    except Exception:
        return convert_with_libreoffice(path, ".docx")


IMAGE_REL_XPATH = ".//a:blip | .//*[local-name()='imagedata']"
IMAGE_REL_ATTRS = (qn("r:embed"), qn("r:id"))


def collect_image_rels(element, part) -> list[dict]:
    """收集段落或表格內所有圖片（新式 DrawingML 與舊式 VML 圖片都算）。"""
    images: list[dict] = []
    seen: set[str] = set()
    for node in element.xpath(IMAGE_REL_XPATH):
        for attr in IMAGE_REL_ATTRS:
            rel_id = node.get(attr)
            if not rel_id or rel_id in seen:
                continue
            related = part.related_parts.get(rel_id)
            if related is None or not str(related.content_type).startswith("image/"):
                continue
            seen.add(rel_id)
            images.append(
                {
                    "rel_id": rel_id,
                    "blob": related.blob,
                    "content_type": related.content_type,
                    "filename": Path(related.partname).name,
                }
            )
    return images


def collect_external_links(element, part) -> dict[str, str]:
    """收集超連結網址，保留原始 XML 時要在新文件重新建立連結關係。"""
    links: dict[str, str] = {}
    for node in element.xpath(".//w:hyperlink"):
        rel_id = node.get(qn("r:id"))
        rel = part.rels.get(rel_id) if rel_id else None
        if rel is not None and rel.is_external:
            links[rel_id] = rel.target_ref
    return links


def paragraph_runs(paragraph: Paragraph) -> list[dict]:
    """依序讀出段落文字片段（含超連結裡的文字），保留粗體、斜體、底線。"""
    runs: list[dict] = []
    for item in paragraph.iter_inner_content():
        for run in getattr(item, "runs", None) or [item]:
            run_text = run.text
            if run_text:
                runs.append(
                    {
                        "text": run_text,
                        "bold": bool(run.bold),
                        "italic": bool(run.italic),
                        "underline": bool(run.underline),
                    }
                )
    return runs


def looks_like_word_family(path: Path) -> bool:
    """用檔頭判斷是不是 LibreOffice 能正確讀的文書格式，避免把真正壞掉的檔案當純文字硬轉。"""
    with path.open("rb") as handle:
        head = handle.read(512)
    if head.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):  # 舊版 Word / WPS（OLE 複合文件）
        return True
    if head.startswith(b"{\\rtf"):  # RTF
        return True
    if zipfile.is_zipfile(path):  # ODT 等其他文書壓縮格式
        return True
    lowered = head.lstrip(b"\xef\xbb\xbf \r\n\t").lower()
    return lowered.startswith((b"<html", b"<!doctype html", b"<?xml", b"mime-version"))  # Word 另存的網頁格式 .doc


class UnsupportedSourceError(RuntimeError):
    """檔案內容不是考卷 Word 檔；訊息直接給老師看，要寫清楚怎麼處理。"""


HTML_START = re.compile(r"<(?:!doctype\s+html|html|head|body|meta|title|style|table|div|p|span|center|font)\b", re.IGNORECASE)
WRONG_TYPE_MESSAGE = "這個檔案的內容其實是 {kind}，只是副檔名寫成 Word。請用原本的程式開啟，另存成 Word 的 .docx 後再上傳。"


def decode_html(data: bytes) -> str:
    for bom, encoding in ((b"\xef\xbb\xbf", "utf-8-sig"), (b"\xff\xfe", "utf-16"), (b"\xfe\xff", "utf-16")):
        if data.startswith(bom):
            return data.decode(encoding, errors="replace")
    declared = re.search(rb"charset\s*=\s*[\"']?\s*([A-Za-z0-9_-]+)", data[:4096], re.IGNORECASE)
    encodings = [declared.group(1).decode("ascii").lower()] if declared else []
    # 網頁常寫 big5，實際上多半是微軟的 cp950（多了一些符號）。
    encodings = ["cp950" if name in ("big5", "x-x-big5") else name for name in encodings] + ["utf-8", "cp950"]
    for encoding in encodings:
        try:
            return data.decode(encoding)
        except (UnicodeDecodeError, LookupError):
            continue
    return data.decode("utf-8", errors="replace")


def detect_source_kind(path: Path) -> str:
    """看檔案內容（不看副檔名）判斷真正的格式。"""
    with path.open("rb") as handle:
        head = handle.read(4096)
    if head.lstrip().startswith(b"%PDF"):
        return "pdf"
    if head.startswith((b"\xff\xd8\xff", b"\x89PNG\r\n", b"GIF8")):
        return "image"
    if head.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
        data = path.read_bytes()
        has = lambda name: name.encode("utf-16-le") in data  # noqa: E731  OLE 內部的資料流名稱是 UTF-16
        if has("WordDocument"):
            return "doc"
        if has("EncryptedPackage"):
            return "encrypted"
        if has("PowerPoint Document"):
            return "powerpoint"
        return "excel" if has("Workbook") else "ole"
    if zipfile.is_zipfile(path):
        with zipfile.ZipFile(path) as archive:
            names = archive.namelist()
        if any(name.startswith("word/") for name in names):
            return "docx"
        if any(name.startswith("xl/") for name in names):
            return "excel"
        return "powerpoint" if any(name.startswith("ppt/") for name in names) else "zip"
    if head.startswith(b"{\\rtf"):
        return "rtf"
    start = decode_html(head).lstrip("\ufeff \r\n\t")
    start = re.sub(r"^<\?xml[^>]*\?>\s*", "", start)
    start = re.sub(r"^(?:<!--.*?-->\s*)+", "", start, flags=re.DOTALL)
    if HTML_START.match(start):
        return "html"
    # Word 的「單一檔案網頁」（.mht）：LibreOffice 會把整份原始碼當成內文，要自己拆。
    if re.match(r"(?:[A-Za-z-]+:[^\n]*\n(?:[ \t][^\n]*\n)*)*?MIME-Version:", start, re.IGNORECASE):
        return "mht"
    return "other"


def reject_wrong_type(kind: str) -> None:
    if kind == "encrypted":
        raise UnsupportedSourceError("這個檔案設有密碼保護，系統打不開。請在 Word 取消密碼、重新存檔後再上傳。")
    label = {"pdf": "PDF", "image": "圖片", "excel": "Excel 試算表", "powerpoint": "PowerPoint 簡報"}.get(kind)
    if label:
        raise UnsupportedSourceError(WRONG_TYPE_MESSAGE.format(kind=label))


_HTML_DROP_TAGS = ("script", "link", "iframe", "frame", "object", "embed", "base", "video", "audio", "source")


def read_mht(path: Path) -> tuple[str, dict[str, str]]:
    """拆開單一檔案網頁，回傳網頁內容，以及「圖片名稱 → data 網址」對照。"""
    message = message_from_bytes(path.read_bytes().lstrip())
    page = None
    images: dict[str, str] = {}
    for part in message.walk():
        data = part.get_payload(decode=True)
        if not data:
            continue
        kind = part.get_content_type()
        if kind == "text/html" and page is None:
            charset = part.get_content_charset()
            page = data.decode("cp950", errors="replace") if charset == "big5" else decode_html(data)
        elif kind in ("image/png", "image/jpeg", "image/gif", "image/bmp"):
            uri = f"data:{kind};base64,{base64.b64encode(data).decode('ascii')}"
            location = urllib.parse.unquote(part.get("Content-Location", "")).replace("\\", "/").strip()
            if location:
                images[location.rsplit("/", 1)[-1].lower()] = uri
            if part.get("Content-ID"):
                images["cid:" + part["Content-ID"].strip(" <>").lower()] = uri
    if page is None:
        raise UnsupportedSourceError("這個檔案是網頁封存格式，但找不到內文。請用 Word 開啟，另存成 .docx 後再上傳。")
    return page, images


def write_safe_html(path: Path, mht: bool = False) -> Path:
    """另存一份 UTF-8 網頁給 LibreOffice，並拿掉所有外部連結資源，避免伺服器替檔案去讀外部網址或本機檔案。"""
    source, images = read_mht(path) if mht else (decode_html(path.read_bytes()), {})
    text = re.sub(r"^\s*<\?xml[^>]*\?>", "", source.lstrip("\ufeff"))
    tree = lxml_html.document_fromstring(text)
    for node in list(tree.iter()):
        if not isinstance(node.tag, str):
            if node.getparent() is not None:
                node.drop_tree()  # 註解（含 Word 專用設定）
            continue
        tag = node.tag.lower()
        if tag in _HTML_DROP_TAGS or (tag == "meta" and (node.get("http-equiv") or node.get("charset"))):
            if node.getparent() is not None:
                node.drop_tree()
            continue
        if tag == "style" and re.search(r"url\s*\(|@import|\\\\", node.text or "", re.IGNORECASE):
            node.text = ""
        if tag == "img" and images:
            src = urllib.parse.unquote(node.get("src") or "").replace("\\", "/").strip().lower()
            embedded = images.get(src) or images.get(src.rsplit("/", 1)[-1])
            if embedded:
                node.set("src", embedded)
        for name, value in list(node.attrib.items()):
            lowered = value.strip().lower()
            if name.lower() in ("src", "background", "data", "srcset", "dynsrc", "lowsrc") and not lowered.startswith("data:image/"):
                del node.attrib[name]
            elif name.lower() == "style" and re.search(r"url\s*\(|\\\\", lowered):
                del node.attrib[name]
        if tag == "img" and not node.get("src") and node.getparent() is not None:
            node.drop_tree()
    body = lxml_html.tostring(tree, encoding="unicode")
    out = path.with_name(f"{path.stem}-web.html")
    out.write_text('<meta http-equiv="Content-Type" content="text/html; charset=utf-8">' + body, encoding="utf-8")
    return out


def prepare_source(path: Path) -> Path:
    kind = detect_source_kind(path)
    _LO_TIMER.source_kind = kind
    reject_wrong_type(kind)
    if kind in ("html", "mht"):
        return convert_with_libreoffice(write_safe_html(path, mht=kind == "mht"), ".docx", html_source=True)
    return _prepare_word_source(path)


def _prepare_word_source(path: Path) -> Path:
    """回傳可讀取的 .docx：.doc 先轉檔；副檔名是 .docx 但內容其實是舊版 .doc／RTF 時，也交給 LibreOffice 轉成真正的 .docx。"""
    if path.suffix.lower() == ".doc":
        return convert_doc_to_docx(path)
    try:
        Document(str(path))
        return path
    except Exception as exc:
        if not looks_like_word_family(path):
            raise RuntimeError(f"檔案不是有效的 Word 文件，可能已損毀或只是改了副檔名（{type(exc).__name__}）。") from exc
        # 副檔名是 .docx，內容卻是舊版 .doc／RTF／網頁格式 Word／其他文書壓縮檔 → 改名成 .doc 讓 LibreOffice 依內容判斷格式。
        legacy = path.with_name(f"{path.stem}-legacy.doc")
        shutil.copyfile(path, legacy)
        try:
            return convert_doc_to_docx(legacy)
        except Exception as convert_exc:
            raise RuntimeError(f"無法讀取這個 Word 檔：{type(exc).__name__}；LibreOffice 也無法轉換（{convert_exc}）") from exc


def body_elements(document: Document) -> list:
    """內文最上層的元素（不含最後的版面設定），標題偵測與內容讀取用同一套編號。"""
    return [child for child in document.element.body if child.tag != qn("w:sectPr")]


def find_all(element, expression: str) -> list:
    """內文最上層可能有 python-docx 不認得的元素（書籤、內容控制項），要自己帶命名空間才查得動。"""
    return etree._Element.xpath(element, expression, namespaces=nsmap)


# ---------- Word 自動編號 ----------
# 自動編號的題號不在文字裡，是 Word 開檔時照「編號設定」算出來的，只抄文字題號就會整個不見。
# 作法是把編號設定一起帶到新文件，題號仍由 Word 計算，老師之後增刪題目也會自動重編。
# 縮排可用長度（twips）或「幾個字」設定；中文版 Word 常留下「0 個字」代表沒設定，LibreOffice 卻會當成縮排歸零。
INDENT_SIDES = (
    (("w:left", "w:start"), ("w:leftChars", "w:startChars")),
    (("w:hanging", "w:firstLine"), ("w:hangingChars", "w:firstLineChars")),
)
# 只用來判斷「這一段像不像大題標題或題目」，不需要算出真正的號碼。
SAMPLE_DIGITS = {
    "decimal": "1", "decimalZero": "1", "decimalFullWidth": "1", "decimalHalfWidth": "1",
    "taiwaneseCounting": "一", "taiwaneseCountingThousand": "一", "taiwaneseDigital": "一",
    "chineseCounting": "一", "chineseCountingThousand": "一", "ideographDigital": "一", "japaneseCounting": "一",
    "ideographLegalTraditional": "壹", "chineseLegalSimplified": "壹",
    "ideographTraditional": "甲", "none": "",
}


@dataclass(frozen=True)
class ParagraphNumber:
    num_id: str
    level: str
    indent: dict  # 換算好的實際縮排
    sample: str  # 題號的樣子（例如「一、」「1.」），看不到題號時是空字串
    bold: bool


def numbering_part(document: Document):
    return next((rel.target_part for rel in document.part.rels.values() if rel.reltype == RT.NUMBERING), None)


def child_value(parent, tag: str) -> str | None:
    node = parent.find(qn(tag)) if parent is not None else None
    return node.get(qn("w:val")) if node is not None else None


def is_on(parent, tag: str) -> bool:
    node = parent.find(qn(tag)) if parent is not None else None
    return node is not None and node.get(qn("w:val")) not in ("0", "false", "off")


def sample_label(level) -> str:
    formats = [node.get(qn("w:val")) for node in level.iter(qn("w:numFmt"))]
    digit = SAMPLE_DIGITS.get(formats[-1] if formats else "decimal", "A")
    return re.sub(r"%\d", digit, child_value(level, "w:lvlText") or "")


def effective_indent(nodes: list) -> dict:
    """由近到遠（段落、樣式、編號設定）找出真正生效的左邊縮排與題號凸排。"""
    indent: dict = {}
    for lengths, chars in INDENT_SIDES:
        cancelled = False
        for node in nodes:
            length = next((name for name in lengths if node.get(qn(name)) is not None), None)
            char = next((name for name in chars if node.get(qn(name)) is not None), None)
            if length:
                indent[length.replace("start", "left")] = node.get(qn(length))
                break
            if char and node.get(qn(char)) != "0" and not cancelled:
                indent[char.replace("start", "left")] = node.get(qn(char))
                break
            cancelled = cancelled or bool(char)
    return indent


def twips(value: str | None) -> int:
    return int(value) if re.fullmatch(r"-?\d+", value or "") else 0


def keep_number_inside(indent: dict, own_level: dict) -> dict:
    """題號不可以凸出欄位左邊（雙欄時會壓到隔壁欄）；凸出去時改回編號設定原本的縮排。"""
    hanging = twips(indent.get("w:hanging"))
    if "w:leftChars" in indent or twips(indent.get("w:left")) >= hanging:
        return indent
    return {**indent, "w:left": str(max(hanging, twips(own_level.get("w:left"))))}


class Numbering:
    """查出每一段實際套用的編號：可能直接設在段落上，也可能由樣式帶進來。"""

    def __init__(self, document: Document):
        part = numbering_part(document)
        root = part.element if part is not None else None
        found = (lambda tag: root.findall(qn(tag))) if root is not None else (lambda tag: [])
        self.nums = {node.get(qn("w:numId")): node for node in found("w:num")}
        self.abstracts = {node.get(qn("w:abstractNumId")): node for node in found("w:abstractNum")}
        self.styles = {node.get(qn("w:styleId")): node for node in document.styles.element.findall(qn("w:style"))}
        self.default_style = next(
            (key for key, node in self.styles.items()
             if node.get(qn("w:type")) == "paragraph" and node.get(qn("w:default")) in ("1", "true", "on")),
            None,
        )

    def linked_abstract(self, abstract):
        """編號設定可能只寫「照某個清單樣式」，真正的內容在那個樣式指到的地方。"""
        style = self.styles.get(child_value(abstract, "w:numStyleLink"))
        num_ids = style.xpath("./w:pPr/w:numPr/w:numId/@w:val") if style is not None else []
        num = self.nums.get(num_ids[0]) if num_ids else None
        return self.abstracts.get(child_value(num, "w:abstractNumId"))

    def levels(self, num_id: str) -> dict:
        num = self.nums.get(num_id)
        abstract = self.abstracts.get(child_value(num, "w:abstractNumId"))
        if abstract is None:
            return {}
        if not abstract.findall(qn("w:lvl")):
            linked = self.linked_abstract(abstract)
            abstract = linked if linked is not None else abstract
        levels = {level.get(qn("w:ilvl")): level for level in abstract.findall(qn("w:lvl"))}
        levels.update({level.get(qn("w:ilvl")): level for level in num.findall(f"{qn('w:lvlOverride')}/{qn('w:lvl')}")})
        return levels

    def style_chain(self, p_pr) -> list[tuple[str, object]]:
        chain = []
        style_id = child_value(p_pr, "w:pStyle") or self.default_style
        while style_id in self.styles and style_id not in [key for key, _props in chain]:
            style = self.styles[style_id]
            chain.append((style_id, style.find(qn("w:pPr"))))
            style_id = child_value(style, "w:basedOn")
        return chain

    def of(self, paragraph_xml) -> ParagraphNumber | None:
        own = paragraph_xml.find(qn("w:pPr"))
        num_id = level = None
        indents: list = []
        styles: list[str] = []
        for style_id, props in [(None, own), *self.style_chain(own)]:
            if style_id:
                styles.append(style_id)
            if props is None:
                continue
            indents += props.findall(qn("w:ind"))
            num_pr = props.find(qn("w:numPr"))
            level = level or child_value(num_pr, "w:ilvl")
            num_id = child_value(num_pr, "w:numId")
            if num_id:
                break
        levels = self.levels(num_id) if num_id and num_id != "0" else {}
        # 由樣式帶編號時，第幾層以「編號設定裡綁定這個樣式的那一層」為準。
        by_style = next((key for name in styles for key, node in levels.items() if child_value(node, "w:pStyle") == name), None)
        level = by_style or level or "0"
        if level not in levels:
            return None
        own_level = levels[level].findall(f"{qn('w:pPr')}/{qn('w:ind')}")
        indent = keep_number_inside(effective_indent(indents + own_level), effective_indent(own_level))
        mark = own.find(qn("w:rPr")) if own is not None else None
        return ParagraphNumber(num_id, level, indent, sample_label(levels[level]), is_on(mark, "w:b"))


def write_number(paragraph_xml, number: ParagraphNumber | None) -> None:
    """把查到的編號直接寫在段落上；換到新文件後，原本的樣式不一定還在。"""
    p_pr = paragraph_xml.get_or_add_pPr()
    if number is None:
        # 指到不存在的編號時拿掉，免得接到新文件的其他編號；0 代表「刻意不要編號」，要留著。
        if p_pr.numPr is not None and child_value(p_pr.numPr, "w:numId") != "0":
            p_pr.remove(p_pr.numPr)
        return
    num_pr = p_pr.get_or_add_numPr()
    num_pr.get_or_add_ilvl().val = int(number.level)
    num_pr.get_or_add_numId().val = int(number.num_id)
    if not number.indent:
        return
    ind = p_pr.get_or_add_ind()
    for name in (name for side in INDENT_SIDES for names in side for name in names):
        ind.attrib.pop(qn(name), None)
    if p_pr.pStyle is not None:
        # 還掛著原本樣式的段落，要明寫 0 個字，才不會被樣式裡的「縮排 2 個字」蓋過去。
        ind.set(qn("w:leftChars"), "0")
        ind.set(qn("w:firstLineChars"), "0")
    for name, value in number.indent.items():
        ind.set(qn(name), value)


def copy_with_numbers(element, numbering: Numbering):
    """複製段落或表格，裡面每一段的編號都直接寫明。"""
    copied = deepcopy(element)
    for source, target in zip(element.iter(qn("w:p")), copied.iter(qn("w:p"))):
        number = numbering.of(source)
        if number or source.find(f"{qn('w:pPr')}/{qn('w:numPr')}") is not None:
            write_number(target, number)
    return copied


def used_num_ids(blocks: list[dict]) -> set[str]:
    ids = {block["number"].num_id for block in blocks if block.get("number")}
    for block in blocks:
        if block.get("xml") is not None:
            ids.update(block["xml"].xpath(".//w:numPr/w:numId/@w:val"))
    return ids - {"0"}


def import_numbering(document: Document, source: Document) -> None:
    """整份編號設定換成原檔的；新文件自帶的編號（1 號是黑點）用不到。"""
    source_part = numbering_part(source)
    if source_part is None:
        return
    numbering = Numbering(source)
    root = deepcopy(source_part.element)
    for abstract in root.findall(qn("w:abstractNum")):
        if not abstract.findall(qn("w:lvl")):
            linked = numbering.linked_abstract(abstract)
            abstract.extend(deepcopy(level) for level in (linked.findall(qn("w:lvl")) if linked is not None else []))
    # 這些設定指向原檔的樣式與圖片，新文件沒有，留著會讓 Word 找不到對象。
    for tag in ("numPicBullet", "numStyleLink", "styleLink", "lvlPicBulletId", "pStyle"):
        for node in list(root.iter(qn(f"w:{tag}"))):
            node.getparent().remove(node)
    numbering_part(document)._element = root
    for node in document.styles.element.xpath(".//w:pPr/w:numPr"):
        node.getparent().remove(node)


def follow_text_font(document: Document, num_ids: set[str]) -> None:
    """題號的字型字級改成跟著題目文字，否則文字縮成 11pt、題號還是原檔的大字。項目符號的字型要留著，不然符號會變。"""
    numbering = Numbering(document)
    for num_id in num_ids:
        for level in numbering.levels(num_id).values():
            props = level.find(qn("w:rPr"))
            if props is None:
                continue
            tags = ["w:sz", "w:szCs"] + ([] if child_value(level, "w:numFmt") == "bullet" else ["w:rFonts"])
            for tag in tags:
                for node in props.findall(qn(tag)):
                    props.remove(node)


def set_number_font(paragraph: Paragraph, font: str, size: int, bold: bool | None = None) -> None:
    """題號的字型字級看段落結尾的標記，要跟文字設成一樣。"""
    p_pr = paragraph._p.get_or_add_pPr()
    mark = p_pr.find(qn("w:rPr"))
    holder = Run(OxmlElement("w:r"), paragraph)
    holder._r.append(mark if mark is not None else OxmlElement("w:rPr"))
    set_run_font(holder, font, size)
    if bold:
        holder.bold = True
    p_pr.insert_element_before(holder._r.rPr, "w:sectPr", "w:pPrChange")


def has_number(paragraph: Paragraph) -> bool:
    p_pr = paragraph._p.pPr
    return p_pr is not None and p_pr.numPr is not None and child_value(p_pr.numPr, "w:numId") != "0"


def iter_docx_blocks(path: Path) -> list[dict]:
    doc = Document(str(path))
    numbering = Numbering(doc)
    blocks: list[dict] = []

    for index, child in enumerate(body_elements(doc)):
        if child.tag == qn("w:p"):
            paragraph = Paragraph(child, doc)
            text = normalize_text(paragraph.text)
            has_formula = bool(child.xpath(".//m:oMath | .//m:oMathPara"))
            has_ruby = bool(child.xpath(".//w:ruby"))
            has_textbox = bool(child.xpath(".//w:txbxContent"))
            # MathType 公式（OLE 物件）與舊式 VML 圖片：保留成圖片，否則會整個消失。
            has_object = not has_textbox and bool(child.xpath(".//w:object | .//w:pict"))
            # 公式、注音、文字方塊、舊式物件無法用純文字重建，整段保留原始 XML。
            preserve_xml = has_formula or has_ruby or has_textbox or has_object
            images = collect_image_rels(child, doc.part)
            number = numbering.of(child)
            # 只有題號、留給學生寫的空白題也要留著，不然後面的題號會全部往前跳。
            if text or images or preserve_xml or (number and number.sample):
                blocks.append(
                    {
                        "type": "paragraph",
                        "index": index,
                        "text": text,
                        "runs": paragraph_runs(paragraph),
                        "images": images,
                        "xml": copy_with_numbers(child, numbering) if preserve_xml else None,
                        "number": number,
                        "preserve_xml": preserve_xml,
                        "has_formula": has_formula,
                        "has_ruby": has_ruby,
                        "has_textbox": has_textbox,
                        "has_object": has_object,
                        "links": collect_external_links(child, doc.part) if preserve_xml else {},
                    }
                )
        elif child.tag == qn("w:tbl"):
            table = Table(child, doc)
            rows: list[list[str]] = []
            for row in table.rows:
                cells = [normalize_text(cell.text) for cell in row.cells]
                if any(cells):
                    rows.append(cells)
            table_images = {image["rel_id"]: image for image in collect_image_rels(child, doc.part)}
            if rows or table_images:
                blocks.append(
                    {
                        "type": "table",
                        "index": index,
                        "rows": rows or [[""]],
                        "xml": copy_with_numbers(child, numbering),
                        "images": table_images,
                        "links": collect_external_links(child, doc.part),
                    }
                )

    return blocks


def image_native_width_inches(image: dict) -> float | None:
    try:
        from PIL import Image

        with Image.open(BytesIO(image["blob"])) as img:
            return img.width / 96
    except Exception:
        return None


def analyze_layout_risks(blocks: list[dict], profile: ExamProfile, limit: int = 8) -> list[str]:
    risks: list[tuple[int, str]] = []
    content_width = content_width_inches(profile)
    paragraph_index = 0
    table_index = 0
    image_index = 0

    for block in blocks:
        if block["type"] == "paragraph":
            paragraph_index += 1
            text = normalize_text(block.get("text", ""))
            text_len = len(text)
            if text_len >= 420:
                risks.append((90, f"第 {paragraph_index} 段文字很長（約 {text_len} 字），可能形成長題組或閱讀題而推擠頁數。"))
            elif text_len >= 260:
                risks.append((60, f"第 {paragraph_index} 段文字偏長（約 {text_len} 字），建議檢查是否可分題或調整段距。"))
            if block.get("has_formula"):
                risks.append((55, f"第 {paragraph_index} 段含 Word 公式，已保留公式 XML；若仍超頁，建議檢查公式所在題目是否可縮小行距。"))
            if block.get("has_ruby"):
                risks.append((55, f"第 {paragraph_index} 段含國語注音 ruby，已保留注音 XML；注音會增加行高，可能影響頁數。"))
            if block.get("has_textbox"):
                risks.append((75, f"第 {paragraph_index} 段含文字方塊或圖案，已原樣保留；文字方塊位置不會隨版面重新排列，請下載後檢查是否重疊。"))
            if block.get("has_object"):
                risks.append((50, f"第 {paragraph_index} 段含 MathType 公式或舊式圖片物件，已轉成圖片保留；輸出檔中無法再雙擊編輯，要修改請改原始檔。"))
            for image in block.get("images", []):
                image_index += 1
                native_width = image_native_width_inches(image)
                if native_width and native_width > content_width * 1.15:
                    risks.append((85, f"第 {image_index} 張圖片原始寬度約 {native_width:.1f} 吋，超過目前欄寬 {content_width:.1f} 吋，已等比例縮放但仍可能造成換頁。"))
                else:
                    risks.append((35, f"第 {image_index} 張圖片會佔用獨立段落空間，若頁數超出可優先檢查圖片尺寸。"))
        elif block["type"] == "table":
            table_index += 1
            rows = block.get("rows", [])
            row_count = len(rows)
            col_count = max((len(row) for row in rows), default=0)
            max_cell_len = max((len(cell) for row in rows for cell in row), default=0)
            if col_count >= 7:
                risks.append((95, f"第 {table_index} 個表格有 {col_count} 欄，可能超過欄寬，是最常見跑版來源。"))
            elif col_count >= 5:
                risks.append((65, f"第 {table_index} 個表格有 {col_count} 欄，建議檢查欄寬與表格內距。"))
            if row_count >= 14:
                risks.append((80, f"第 {table_index} 個表格有 {row_count} 列，可能跨頁或擠壓後續題目。"))
            elif row_count >= 8:
                risks.append((50, f"第 {table_index} 個表格有 {row_count} 列，若超頁可先檢查這個表格。"))
            if max_cell_len >= 80:
                risks.append((70, f"第 {table_index} 個表格內有較長文字儲存格（約 {max_cell_len} 字），可能撐高列高。"))
            for image in block.get("images", {}).values():
                image_index += 1
                native_width = image_native_width_inches(image)
                if native_width and native_width > content_width * 1.15:
                    risks.append((85, f"第 {table_index} 個表格內的第 {image_index} 張圖片原始寬度約 {native_width:.1f} 吋，可能撐寬表格。"))

    if not risks:
        return ["未偵測到明顯高風險段落、表格或圖片；若仍超頁，建議檢查頁首、頁尾或 Word 印表機版面差異。"]
    ranked = sorted(risks, key=lambda item: item[0], reverse=True)
    return [message for _score, message in ranked[:limit]]


def preview_blocks(blocks: list[dict], limit: int = 8) -> list[str]:
    lines: list[str] = []
    for block in blocks:
        if block["type"] == "paragraph":
            lines.append(block["text"])
        elif block["type"] == "table":
            for row in block["rows"][:4]:
                text = " | ".join(cell for cell in row if cell)
                if text:
                    lines.append(text)
        if len(lines) >= limit:
            break
    return lines[:limit]


def normalize_text(text: str) -> str:
    text = text.replace("\u3000", " ")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def looks_like_question(text: str) -> bool:
    return bool(re.match(r"^([一二三四五六七八九十]+、|\d+[\.、)]|[（(]\d+[）)])", text.strip()))


def looks_like_section_heading(text: str) -> bool:
    stripped = text.strip()
    if len(stripped) > 40:
        return False
    patterns = [
        r"^[一二三四五六七八九十]+[、.．]",
        r"^[壹貳參肆伍陸柒捌玖拾]+[、.．]",
        r"^第[一二三四五六七八九十\d]+[大]?題",
        r"^(閱讀|作文|聽力|選擇|填充|問答|計算|題組)",
        r"^\d+[、.．)]",
    ]
    return any(re.match(pattern, stripped) for pattern in patterns)


def set_on_off(parent, tag: str, enabled: bool = True) -> None:
    if not enabled:
        return
    node = parent.find(qn(tag))
    if node is None:
        parent.append(OxmlElement(tag))


def apply_paragraph_keep_options(paragraph: Paragraph, keep_next: bool = False, keep_lines: bool = False) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    set_on_off(p_pr, "w:keepNext", keep_next)
    set_on_off(p_pr, "w:keepLines", keep_lines)


def compact_table_cell_margin(compact_level: int) -> int:
    return max(20, 60 - compact_level * 12)


def compact_image_factor(compact_level: int) -> float:
    return max(0.82, 1 - compact_level * 0.06)


def set_cell_text(cell, text: str, font: str, size: int, bold: bool = False) -> None:
    cell.text = ""
    paragraph = cell.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run(text)
    run.bold = bold
    set_run_font(run, font, size)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER


def set_run_font(run, font: str, size: int) -> None:
    run.font.name = font
    run.font.size = Pt(size)
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font)


def add_styled_runs(paragraph, runs: list[dict], fallback_text: str, font: str, size: int) -> None:
    if not runs:
        run = paragraph.add_run(fallback_text)
        set_run_font(run, font, size)
        return
    for source_run in runs:
        run = paragraph.add_run(source_run["text"])
        set_run_font(run, font, size)
        run.bold = source_run.get("bold", False)
        run.italic = source_run.get("italic", False)
        run.underline = source_run.get("underline", False)


def content_width_inches(profile: ExamProfile) -> float:
    total_twips = profile.width - profile.margins["left"] - profile.margins["right"]
    if profile.columns > 1:
        total_twips = (total_twips - profile.column_space * (profile.columns - 1)) / profile.columns
    return max(1.0, total_twips / 1440)


def image_display_width_inches(image: dict, profile: ExamProfile, compact_level: int = 0) -> float:
    max_width = content_width_inches(profile)
    try:
        from PIL import Image

        with Image.open(BytesIO(image["blob"])) as img:
            native_width = img.width / 96
            return min(max_width, max(1.0, native_width)) * compact_image_factor(compact_level)
    except Exception:
        return max_width * compact_image_factor(compact_level)


def add_block_images(document: Document, profile: ExamProfile, images: list[dict], compact_level: int = 0) -> None:
    for image in images:
        paragraph = document.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.space_before = Pt(2)
        paragraph.paragraph_format.space_after = Pt(2)
        apply_paragraph_keep_options(paragraph, keep_lines=True)
        run = paragraph.add_run()
        try:
            run.add_picture(BytesIO(image["blob"]), width=Inches(image_display_width_inches(image, profile, compact_level)))
        except Exception:
            fallback = paragraph.add_run(f"[圖片無法插入：{image.get('filename', 'unknown')}]")
            set_run_font(fallback, profile.font, max(8, profile.body_size - 1))


def add_image_part(document: Document, image: dict) -> str:
    """把圖片加入新文件並回傳 relationship id；EMF/WMF 等 python-docx 不認得的格式改用原始檔直接複製。"""
    try:
        rel_id, _image = document.part.get_or_add_image(BytesIO(image["blob"]))
        return rel_id
    except Exception:
        ext = Path(image.get("filename") or "image.bin").suffix.lower() or ".bin"
        # 不能用 image%d 命名：python-docx 自己的圖片編號看不到這些檔案，之後的 PNG 會撞到同一個檔名，
        # 產生兩個同名檔，LibreOffice 會整份打不開（source file could not be loaded）。
        partname = document.part.package.next_partname(f"/word/media/raw%d{ext}")
        part = Part(partname, image.get("content_type") or "application/octet-stream", image["blob"], document.part.package)
        return document.part.relate_to(part, RT.IMAGE)


R_NS_PREFIX = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
# 指向原文件其他部分（分節頁首、腳註、章節附註、註解）的標記：新文件沒有對應內容，留著會整份打不開。
DANGLING_XPATH = (
    ".//w:sectPr | .//w:footnoteReference | .//w:endnoteReference"
    " | .//w:commentReference | .//w:commentRangeStart | .//w:commentRangeEnd"
)


def relink_xml(document: Document, xml, images: dict[str, dict], links: dict[str, str] | None = None) -> None:
    """把原文件的圖片、超連結關係接到新文件；接不到的關係（如 MathType 的 OLE 本體）拿掉，避免 Word 開檔說檔案損毀。"""
    for node in xml.xpath(DANGLING_XPATH):
        node.getparent().remove(node)
    # 新文件沒有的段落樣式也拿掉：Word 會當成內文，LibreOffice 則會連自動編號的題號一起不顯示。
    known_styles = {style.style_id for style in document.styles}
    for node in xml.xpath(".//w:pStyle"):
        if node.get(qn("w:val")) not in known_styles:
            p_pr = node.getparent()
            p_pr.remove(node)
            for ind in p_pr.findall(qn("w:ind")):
                for name in ("w:leftChars", "w:firstLineChars"):
                    if ind.get(qn(name)) == "0":  # 樣式不在了，用來蓋過樣式的「0 個字」也不需要
                        del ind.attrib[qn(name)]
    # 記「哪個節點的哪個屬性已接好」，不能只比對編號：原檔的舊編號可能剛好等於新圖片的編號，
    # 沒接到的 OLE 本體就會指到圖片，Word 回報檔案損毀（同一行有多個公式物件時最容易發生）。
    linked: set[tuple] = set()
    image_map: dict[str, str] = {}
    for node in xml.xpath(IMAGE_REL_XPATH):
        for attr in IMAGE_REL_ATTRS:
            old_rel_id = node.get(attr)
            if not old_rel_id or old_rel_id not in images:
                continue
            if old_rel_id not in image_map:
                image_map[old_rel_id] = add_image_part(document, images[old_rel_id])
            node.set(attr, image_map[old_rel_id])
            linked.add((node, attr))
    link_map: dict[str, str] = {}
    for node in xml.xpath(".//w:hyperlink"):
        old_rel_id = node.get(qn("r:id"))
        if old_rel_id and links and old_rel_id in links:
            if old_rel_id not in link_map:
                link_map[old_rel_id] = document.part.relate_to(links[old_rel_id], RT.HYPERLINK, is_external=True)
            node.set(qn("r:id"), link_map[old_rel_id])
            linked.add((node, qn("r:id")))
    for node in list(xml.iter()):
        if not isinstance(node.tag, str):
            continue
        for attr in [key for key in node.attrib if key.startswith(R_NS_PREFIX)]:
            if (node, attr) in linked:
                continue
            if node.tag.endswith(("}OLEObject", "}control")):
                # MathType 等 OLE 物件只保留顯示用的圖片，拿掉無法帶過來的可編輯本體。
                parent = node.getparent()
                if parent is not None:
                    parent.remove(node)
                break
            del node.attrib[attr]


def insert_paragraph_xml(
    document: Document,
    paragraph_xml,
    profile: ExamProfile,
    images: list[dict] | None = None,
    links: dict[str, str] | None = None,
    number: ParagraphNumber | None = None,
) -> Paragraph:
    relink_xml(document, paragraph_xml, {image["rel_id"]: image for image in images or [] if image.get("rel_id")}, links)
    body = document._body._element
    sect_pr = body.sectPr
    if sect_pr is not None:
        body.insert(body.index(sect_pr), paragraph_xml)
    else:
        body.append(paragraph_xml)
    paragraph = Paragraph(paragraph_xml, document)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    paragraph.paragraph_format.line_spacing = Pt(profile.line_spacing)
    source_text = normalize_text(paragraph.text)
    apply_paragraph_keep_options(
        paragraph,
        keep_next=looks_like_section_heading((number.sample if number else "") + source_text),
        keep_lines=bool(block_text_len := len(source_text)) and block_text_len <= 180,
    )
    for run in paragraph.runs:
        if run.text:
            set_run_font(run, profile.font, profile.body_size)
    if number:
        set_number_font(paragraph, profile.font, profile.body_size)
    return paragraph


def apply_table_keep_options(table: Table, repeat_header: bool = True) -> None:
    for row_idx, row in enumerate(table.rows):
        tr_pr = row._tr.get_or_add_trPr()
        set_on_off(tr_pr, "w:cantSplit", True)
        if row_idx == 0 and repeat_header:
            set_on_off(tr_pr, "w:tblHeader", True)


def apply_table_cell_margins(table: Table, compact_level: int = 0) -> None:
    margin = str(compact_table_cell_margin(compact_level))
    for row in table.rows:
        for cell in row.cells:
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_mar = tc_pr.find(qn("w:tcMar"))
            if tc_mar is None:
                tc_mar = OxmlElement("w:tcMar")
                tc_pr.append(tc_mar)
            for side in ("top", "left", "bottom", "right"):
                node = tc_mar.find(qn(f"w:{side}"))
                if node is None:
                    node = OxmlElement(f"w:{side}")
                    tc_mar.append(node)
                node.set(qn("w:w"), margin)
                node.set(qn("w:type"), "dxa")


def insert_table_xml(
    document: Document,
    table_xml,
    profile: ExamProfile,
    images: dict | None = None,
    compact_level: int = 0,
    links: dict[str, str] | None = None,
) -> Table:
    relink_xml(document, table_xml, images or {}, links)
    body = document._body._element
    sect_pr = body.sectPr
    if sect_pr is not None:
        body.insert(body.index(sect_pr), table_xml)
    else:
        body.append(table_xml)
    table = Table(table_xml, document)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:type"), "pct")
    tbl_w.set(qn("w:w"), "5000")
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.space_before = Pt(0)
                paragraph.paragraph_format.space_after = Pt(0)
                paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
                paragraph.paragraph_format.line_spacing = Pt(max(10, profile.line_spacing - compact_level))
                for run in paragraph.runs:
                    set_run_font(run, profile.font, profile.table_font_size)
                if has_number(paragraph):
                    set_number_font(paragraph, profile.font, profile.table_font_size)
    apply_table_cell_margins(table, compact_level)
    apply_table_keep_options(table)
    return table


def set_paragraph_font(paragraph, font: str, size: int, bold: bool = False) -> None:
    for run in paragraph.runs:
        set_run_font(run, font, size)
        run.bold = bold


def set_document_defaults(document: Document, profile: ExamProfile) -> None:
    styles = document.styles
    normal = styles["Normal"]
    normal.font.name = profile.font
    normal.font.size = Pt(profile.body_size)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), profile.font)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    normal.paragraph_format.line_spacing = Pt(profile.line_spacing)


# w:cols 在 OOXML CT_SectPr 裡必須排在這些元素之前，順序錯了 Word 可能打不開。
AFTER_COLS_TAGS = tuple(qn(f"w:{name}") for name in (
    "formProt", "vAlign", "noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange",
))


def section_columns(sect_pr):
    cols = sect_pr.find(qn("w:cols"))
    if cols is None:
        cols = OxmlElement("w:cols")
        after = next((child for child in sect_pr if child.tag in AFTER_COLS_TAGS), None)
        if after is None:
            sect_pr.append(cols)
        else:
            after.addprevious(cols)
    return cols


def set_columns(sect_pr, count: int, space: int, separator: bool = False) -> None:
    """改成等寬分欄；原檔若設過「各欄不同寬」要先清掉，否則新的欄數不會生效。"""
    cols = section_columns(sect_pr)
    for child in list(cols):
        cols.remove(child)
    for name in ("equalWidth", "sep"):
        cols.attrib.pop(qn(f"w:{name}"), None)
    cols.set(qn("w:num"), str(count))
    cols.set(qn("w:space"), str(space))
    if separator:
        cols.set(qn("w:sep"), "1")


def set_section(profile: ExamProfile, document: Document, section=None) -> None:
    section = section or document.sections[0]
    section.orientation = WD_ORIENT.PORTRAIT
    section.page_width = Twips(profile.width)
    section.page_height = Twips(profile.height)
    section.top_margin = Twips(profile.margins["top"])
    section.right_margin = Twips(profile.margins["right"])
    section.bottom_margin = Twips(profile.margins["bottom"])
    section.left_margin = Twips(profile.margins["left"])
    section.header_distance = Twips(profile.header_footer[0])
    section.footer_distance = Twips(profile.header_footer[1])

    set_columns(section._sectPr, profile.columns, profile.column_space, profile.column_separator)


def apply_table_grid(table: Table) -> None:
    """套用文件的 Table Grid 樣式；若文件未定義該樣式則改寫明確格線框。"""
    has_table_grid = any(
        style.name == "Table Grid" and style.type == WD_STYLE_TYPE.TABLE
        for style in table.part.styles
    )
    if has_table_grid:
        table.style = "Table Grid"
        return

    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        # 依 OOXML CT_TblPr 順序放在 shd / tblLayout / tblCellMar / tblLook 之前。
        after_tags = {qn("w:shd"), qn("w:tblLayout"), qn("w:tblCellMar"), qn("w:tblLook")}
        insert_at = next((i for i, child in enumerate(tbl_pr) if child.tag in after_tags), None)
        if insert_at is None:
            tbl_pr.append(borders)
        else:
            tbl_pr.insert(insert_at, borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        border = borders.find(qn(f"w:{edge}"))
        if border is None:
            border = OxmlElement(f"w:{edge}")
            borders.append(border)
        for attr, value in (("val", "single"), ("sz", "4"), ("space", "0"), ("color", "auto")):
            border.set(qn(f"w:{attr}"), value)


def add_exam_header(document: Document, profile: ExamProfile, form: dict) -> None:
    school = form.get("school") or SCHOOL_NAME
    semester = form.get("semester") or "一百一十五學年度上學期"
    exam_name = form.get("exam_name") or "定期評量"
    subject = form.get("subject") or "科別"
    teacher = form.get("teacher") or "命題教師"
    grade = form.get("grade") or "年"
    class_name = form.get("class_name") or "班"
    duration = form.get("duration") or "時間"

    p = document.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(school)
    set_run_font(r, profile.font, profile.title_size)
    r.bold = True

    p = document.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(f"{semester}{exam_name}")
    set_run_font(r, profile.font, profile.title_size - 1)
    r.bold = True

    table = document.add_table(rows=2, cols=8)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    # The table lives inside one text column, not across the whole page.
    # Explicit grid and cell widths prevent LibreOffice expanding it past the page.
    section = document.sections[0]
    cols = section._sectPr.xpath("./w:cols")
    count = int(cols[0].get(qn("w:num")) or 1) if cols else 1
    spacing = int(cols[0].get(qn("w:space")) or 0) if cols else 0
    available = section.page_width.twips - section.left_margin.twips - section.right_margin.twips
    column_width = (available - spacing * (count - 1)) // count
    cell_width = column_width // 8
    table.autofit = False
    for column in table.columns:
        column.width = Twips(cell_width)
    for row in table.rows:
        for cell in row.cells:
            cell.width = Twips(cell_width)
    apply_table_grid(table)
    headers = ["科別", "命題教師", "班級", "座號", "姓名", "時間", "成績", "家長簽章"]
    values = [subject, teacher, f"{grade} {class_name}", "號", "", duration, "分", ""]
    for idx, text in enumerate(headers):
        set_cell_text(table.cell(0, idx), text, profile.font, 9, True)
    for idx, text in enumerate(values):
        set_cell_text(table.cell(1, idx), text, profile.font, 10)

    for row in table.rows:
        row.height = Twips(420)
        for cell in row.cells:
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_mar = OxmlElement("w:tcMar")
            for side in ("top", "left", "bottom", "right"):
                node = OxmlElement(f"w:{side}")
                node.set(qn("w:w"), "60")
                node.set(qn("w:type"), "dxa")
                tc_mar.append(node)
            tc_pr.append(tc_mar)

    document.add_paragraph()


def add_body(document: Document, profile: ExamProfile, blocks: list[dict], compact_level: int = 0) -> None:
    if not blocks:
        document.add_paragraph("請在此輸入試題內容。")
        return

    for block in blocks:
        if block["type"] == "paragraph":
            if block.get("preserve_xml") and block.get("xml") is not None:
                insert_paragraph_xml(document, deepcopy(block["xml"]), profile, block.get("images"), block.get("links"), block.get("number"))
                continue
            text = normalize_text(block.get("text", ""))
            number = block.get("number")
            if text or number:
                # 段落內的換行（Shift+Enter）保留成同一段裡的換行，不再拆段，避免整段文字被重複輸出。
                first_line = (number.sample if number else "") + normalize_text((text.splitlines() or [""])[0])
                p = document.add_paragraph()
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
                p.paragraph_format.line_spacing = Pt(profile.line_spacing)
                is_question = looks_like_question(first_line)
                size = profile.question_size if is_question else profile.body_size
                if number:
                    write_number(p._p, number)  # 縮排由編號設定決定，題號和文字才不會疊在一起
                elif is_question:
                    p.paragraph_format.first_line_indent = Twips(-280)
                    p.paragraph_format.left_indent = Twips(280)
                else:
                    p.paragraph_format.first_line_indent = Twips(0)
                apply_paragraph_keep_options(
                    p,
                    keep_next=looks_like_section_heading(first_line),
                    keep_lines=len(text) <= 180,
                )
                if text:
                    add_styled_runs(p, block.get("runs", []), text, profile.font, size)
                if number:
                    set_number_font(p, profile.font, size, number.bold)
            add_block_images(document, profile, block.get("images", []), compact_level)
        elif block["type"] == "table":
            if block.get("xml") is not None:
                insert_table_xml(document, deepcopy(block["xml"]), profile, block.get("images"), compact_level, block.get("links"))
                continue
            rows = block["rows"]
            cols = max(len(row) for row in rows)
            table = document.add_table(rows=len(rows), cols=cols)
            apply_table_grid(table)
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            for row_idx, row in enumerate(rows):
                for col_idx in range(cols):
                    text = row[col_idx] if col_idx < len(row) else ""
                    set_cell_text(table.cell(row_idx, col_idx), text, profile.font, profile.table_font_size, row_idx == 0)
            apply_table_cell_margins(table, compact_level)
            apply_table_keep_options(table)


def add_document_guards(document: Document) -> None:
    settings = document.settings.element
    for tag in ("w:doNotAutoFitConstrainedTables", "w:compat"):
        if not settings.xpath(f"./{tag}"):
            settings.append(OxmlElement(tag))


def export_docx_to_pdf(docx_path: Path) -> Path:
    pdf_path = docx_path.with_suffix(".pdf")
    try:
        import win32com.client  # type: ignore

        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        doc = word.Documents.Open(str(docx_path.resolve()))
        doc.SaveAs(str(pdf_path.resolve()), FileFormat=17)
        doc.Close(False)
        word.Quit()
        return pdf_path
    except Exception:
        return convert_with_libreoffice(docx_path, ".pdf")


def count_pdf_pages(pdf_path: Path) -> int:
    from pypdf import PdfReader

    reader = PdfReader(str(pdf_path))
    return len(reader.pages)


def render_pdf_preview(pdf_path: Path) -> Path | None:
    try:
        import fitz  # type: ignore

        doc = fitz.open(str(pdf_path))
        if doc.page_count == 0:
            return None
        page = doc.load_page(0)
        pix = page.get_pixmap(matrix=fitz.Matrix(0.8, 0.8), alpha=False)
        preview_path = pdf_path.with_suffix(".page1.png")
        pix.save(str(preview_path))
        doc.close()
        return preview_path
    except Exception:
        return None


def render_pdf_page_images(pdf_path: Path, max_pages: int = MAX_PREVIEW_PAGES) -> list[str]:
    """把 PDF 前幾頁轉成 JPEG（base64），讓老師不用下載就能逐頁檢查。"""
    try:
        import fitz  # type: ignore

        pages: list[str] = []
        with fitz.open(str(pdf_path)) as doc:
            for index in range(min(doc.page_count, max_pages)):
                pix = doc.load_page(index).get_pixmap(matrix=fitz.Matrix(1.0, 1.0), alpha=False)
                pages.append(base64.b64encode(pix.tobytes(output="jpeg", jpg_quality=80)).decode("ascii"))
        return pages
    except Exception:
        return []


def compact_profile(profile: ExamProfile, level: int) -> ExamProfile:
    if level <= 0:
        return profile
    margin_cut = min(90 * level, 240)
    margins = {
        key: max(360, value - margin_cut)
        for key, value in profile.margins.items()
    }
    return replace(
        profile,
        margins=margins,
        body_size=max(9, profile.body_size - level),
        question_size=max(9, profile.question_size - level),
        table_font_size=max(8, profile.table_font_size - level),
        line_spacing=max(12, profile.line_spacing - level),
        column_space=max(320, profile.column_space - 25 * level) if profile.columns > 1 else 0,
    )


HEADER_NOTES = {
    "kept": "考卷標題：照原樣保留您檔案裡的標題，沒有另外加上系統表頭（校名、科別等欄位這次沒有套用）；想換成系統表頭，請在「考卷標題」選「改用系統表頭」再轉一次。",
    "replaced": "考卷標題：已把原檔開頭的標題換成系統表頭；想留住原本的標題，請在「考卷標題」選「保留我的標題」再轉一次。",
    "system": "考卷標題：已加上系統表頭；如果原檔已有標題、因此出現兩個，請在「考卷標題」選「保留我的標題」再轉一次。",
}
PRESERVE_REASONS = {
    "objects": "這份考卷已有圖片或公式物件",
    "vertical": "這是直書考卷",
    "title": "這份考卷的標題和題目連在一起，沒辦法只分開標題",
}


def build_adjustment_summary(base_profile: ExamProfile, profile: ExamProfile, stats: dict, compact_level: int) -> list[str]:
    header_note = HEADER_NOTES.get(stats.get("header"))
    header_lines = [header_note] if header_note else []
    if stats.get("preserved"):
        reason = PRESERVE_REASONS.get(stats.get("preserve_reason"), PRESERVE_REASONS["objects"])
        summary = [*header_lines, f"{reason}，保留原本的排版（題號、空白作答區、圖的位置），只套用紙張大小、頁邊距、欄距與中文字型。"]
        if compact_level > 0:
            summary.append("頁數鎖定：只縮小頁邊距與欄距，字級與行距維持原樣。")
        return summary
    summary = [
        *header_lines,
        "已重新套用固定頁面、欄距、頁邊距、中文字型、題號縮排與 PDF 頁數檢查。",
        "已套用大題不斷頁：大題標題盡量與下一段同頁，短題目段落盡量不拆行，表格列盡量不跨頁切開。",
    ]
    if stats.get("formulas") or stats.get("ruby"):
        summary.append(f"已保留特殊內容：Word 公式 {stats.get('formulas', 0)} 段、注音 ruby {stats.get('ruby', 0)} 段。")
    if stats.get("numbered"):
        summary.append(f"已保留 Word 自動編號 {stats['numbered']} 段，題號照原檔的格式；之後在 Word 增刪題目，題號會自動重排。")
    if stats.get("textboxes"):
        summary.append(f"已原樣保留文字方塊或圖案 {stats['textboxes']} 段，請下載後確認位置沒有重疊。")
    if stats.get("objects"):
        summary.append(f"已將 MathType 公式或舊式圖片物件 {stats['objects']} 段轉成圖片保留，列印效果不變但無法在輸出檔中編輯。")
    if compact_level <= 0:
        summary.append("兩頁鎖定：未啟動額外壓縮，輸出已符合目標或未設定目標頁數。")
        return summary
    if profile.body_size != base_profile.body_size:
        summary.append(f"文字字級：本文 {base_profile.body_size}pt -> {profile.body_size}pt，題目 {base_profile.question_size}pt -> {profile.question_size}pt。")
    if profile.line_spacing != base_profile.line_spacing:
        summary.append(f"行距：{base_profile.line_spacing}pt -> {profile.line_spacing}pt。")
    if profile.table_font_size != base_profile.table_font_size:
        summary.append(f"表格字級：{base_profile.table_font_size}pt -> {profile.table_font_size}pt。")
    if profile.column_space != base_profile.column_space:
        summary.append(f"欄距：{base_profile.column_space} twips -> {profile.column_space} twips。")
    if profile.margins != base_profile.margins:
        summary.append("頁邊距：已依兩頁鎖定模式縮小可用範圍限制，增加可排版空間。")
    summary.append(f"圖片策略：圖片最大寬度再乘以 {compact_image_factor(compact_level):.0%}，降低圖片造成換頁的機率。")
    summary.append(f"表格策略：表格內距壓縮到 {compact_table_cell_margin(compact_level)} twips，並同步縮小表格行距。")
    return summary


def page_overflow_advice(profile: ExamProfile, pdf_pages: int, target_pages: int, page_fit: dict | None, compact_level: int = 1) -> list[str]:
    fill = (page_fit or {}).get("last_page_fill")
    fill_text = f"，最後一頁約用了 {round(fill * 10)} 成" if fill is not None else ""
    if compact_level <= 0:
        lines = [
            f"目標頁數：已嘗試最大壓縮仍放不進 {target_pages} 頁（最少需要 {pdf_pages} 頁{fill_text}），因壓縮也無法再減少頁數，已保留原本較好讀的標準字級與邊界，不用重轉就能直接下載"
        ]
    else:
        lines = [f"目標頁數：已用最大壓縮仍放不進 {target_pages} 頁，最少需要 {pdf_pages} 頁{fill_text}"]
    if fill is not None and fill <= 0.3 and pdf_pages == target_pages + 1:
        lines.append("建議：最後一頁只多一點點，刪掉一兩題或縮小一張圖，就可能放進目標頁數")
    if compact_level > 0:
        lines.append(f"建議：把目標頁數改成 {pdf_pages} 頁，系統會用最少的壓縮排成 {pdf_pages} 頁、字比較大")
    if profile.key.startswith("a4"):
        lines.append("建議：改用 B4 版面，同樣內容需要的頁數通常比較少")
    elif profile.key.startswith("b4"):
        lines.append("建議：學校能印 A3 的話，改用 A3 版面，同樣內容需要的頁數通常比較少")
    return lines


def build_report(profile: ExamProfile, stats: dict, pdf_pages: int | None, target_pages: int | None, compact_level: int, page_fit: dict | None = None) -> list[str]:
    report = [
        f"套用模板：{profile.label}",
        f"頁面尺寸：{profile.width} x {profile.height} twips",
        (f"欄數設定：{profile.columns} 欄，欄距 {profile.column_space} twips" if profile.columns > 1 else "欄數設定：1 欄"),
        f"內容統計：段落 {stats['paragraphs']}，表格 {stats['tables']}",
    ]
    if stats.get("formulas") or stats.get("ruby"):
        report.append(f"特殊內容：公式 {stats.get('formulas', 0)} 段，注音 ruby {stats.get('ruby', 0)} 段")
    if pdf_pages is not None:
        report.append(f"PDF 頁數：{pdf_pages} 頁")
    if target_pages:
        if pdf_pages is None:
            report.append("頁數鎖定：未執行，因為 PDF 匯出失敗")
        elif pdf_pages <= target_pages:
            report.append(f"目標頁數：已符合 {target_pages} 頁以內")
        else:
            report.extend(page_overflow_advice(profile, pdf_pages, target_pages, page_fit, compact_level))
    if compact_level:
        report.append(f"自動壓縮：已套用第 {compact_level} 級壓縮")
    adjustments = stats.get("adjustments") or []
    if adjustments:
        report.append("轉換前後差異摘要：")
        report.extend(f"- {item}" for item in adjustments)
    diagnostics = stats.get("diagnostics") or []
    if diagnostics:
        report.append("超頁診斷：")
        report.extend(f"- {item}" for item in diagnostics)
    return report


# 有圖片、圖形、公式物件或文字方塊的考卷，視為老師已經排好版：重新打字會丟掉空白作答區、自動題號與圖的相對位置。
LAYOUT_OBJECT_XPATH = ".//wp:inline | .//wp:anchor | .//w:object | .//w:pict | .//w:txbxContent"


def has_finished_layout(document: Document) -> bool:
    return bool(document.element.body.xpath(LAYOUT_OBJECT_XPATH))


def has_own_title(document: Document) -> bool:
    """開頭幾行已經有校名與評量名稱時，不再插入系統表頭，避免出現兩個標題。"""
    head = "".join(p.text for p in document.paragraphs[:6])
    return bool(re.search(r"(國民小學|國小|國中|中學)", head) and re.search(r"(評量|考|測驗|試卷)", head))


# ---------- 原檔標題（各校固定格式） ----------
# 很多學校規定標題表格的格式不能動。以前不管原檔有沒有標題都另外加系統表頭，
# 原本的標題又被當成一般內文縮成小字，結果一張考卷出現兩個標題。
HEADER_MODES = ("auto", "keep", "system")
TITLE_SCHOOL = re.compile(r"(國民小學|國民中學|國小|國中|小學|中學)")
TITLE_EXAM = re.compile(r"(學年度|學期|評量|測驗|考試|考卷|試卷|試題|檢測|學習單|[期段月]考|期[中末])")
TITLE_LABELS = re.compile(r"(姓名|座號|班級|年[_＿]*班|科別|命題|審題|得分|成績|分數|簽章|簽名)")
SENTENCE_MARKS = re.compile(r"[，。？！?!；]")
TITLE_SCAN_ELEMENTS = 12
TITLE_LINE_MAX = 80
TITLE_TABLE_MAX = 160
TITLE_TABLE_ROWS = 12
VERTICAL_TEXT = {"tbRl", "tbRlV", "tbV"}


@dataclass(frozen=True)
class OwnTitle:
    """原檔開頭的標題：前 end 個元素屬於標題區，marks 是其中確定是標題的元素。"""
    end: int = 0
    marks: tuple[int, ...] = ()
    embedded: bool = False  # 標題和題目做在同一個大表格，無法分開處理


def title_text(element) -> str:
    """去掉所有空白的文字（標題常用空白撐開，例如「姓　名」）；文字方塊的相容備份內容不重複計算。"""
    nodes = find_all(element, ".//w:t[not(ancestor::*[local-name()='Fallback'])]")
    return re.sub(r"\s+", "", "".join(node.text or "" for node in nodes))


def title_labels(text: str) -> int:
    return len(set(TITLE_LABELS.findall(text)))


def is_title_like(text: str) -> bool:
    if SENTENCE_MARKS.search(text) and title_labels(text) < 2:
        return False  # 有逗號、句號的多半是題目或說明，不是標題
    return bool(TITLE_SCHOOL.search(text) or TITLE_EXAM.search(text) or title_labels(text))


def is_title_complete(text: str) -> bool:
    """看到「校名＋考試名稱」、學年度，或兩個以上的姓名／座號類欄位，才算真的有標題。"""
    return bool(TITLE_SCHOOL.search(text) and TITLE_EXAM.search(text)) or "學年度" in text or title_labels(text) >= 2


def find_own_title(document: Document) -> OwnTitle | None:
    elements = body_elements(document)
    numbering = Numbering(document)
    seen = ""
    end = 0
    marks: list[int] = []
    for index, element in enumerate(elements[:TITLE_SCAN_ELEMENTS]):
        text = title_text(element)
        if not text:
            continue
        if element.tag == qn("w:tbl"):
            rows = element.xpath("./w:tr")
            if len(text) > TITLE_TABLE_MAX or len(rows) > TITLE_TABLE_ROWS:
                head = "".join(title_text(row) for row in rows[:3])
                if len(head) <= TITLE_TABLE_MAX and is_title_like(head) and is_title_complete(seen + head):
                    return OwnTitle(embedded=True)
                break
            if not is_title_like(text):
                break
        elif len(text) > TITLE_LINE_MAX or looks_like_question(text) or looks_like_section_heading(text) or numbering.of(element):
            break  # 有自動編號的是大題或題目，不是標題
        elif not is_title_like(text):
            continue
        seen += text
        marks.append(index)
        if is_title_complete(seen):
            end = index + 1
    if end:
        marks = [index for index in marks if index < end]
        # 標題自成一個區段時，把緊接在後的分節段落一起算進標題區。
        for index in range(end, len(elements)):
            if elements[index].tag != qn("w:p") or title_text(elements[index]) or find_all(elements[index], LAYOUT_OBJECT_XPATH):
                break
            if find_all(elements[index], "./w:pPr/w:sectPr"):
                end = index + 1
                marks.append(index)
                break
        return OwnTitle(end=end, marks=tuple(marks))
    for section in document.sections:
        header = section.header
        if not header.is_linked_to_previous and is_title_complete(title_text(header._element)):
            return OwnTitle()
    return None


def is_vertical_text(document: Document) -> bool:
    return any(node.get(qn("w:val")) in VERTICAL_TEXT for node in document.element.body.xpath(".//w:sectPr/w:textDirection"))


def section_text_width(sect_pr) -> int:
    """這個區段裡一欄有多寬（twips）。"""
    size, margin = sect_pr.find(qn("w:pgSz")), sect_pr.find(qn("w:pgMar"))
    if size is None or margin is None:
        return 0
    width = int(size.get(qn("w:w")) or 0) - sum(int(float(margin.get(qn(f"w:{side}")) or 0)) for side in ("left", "right"))
    cols = sect_pr.find(qn("w:cols"))
    count = int(cols.get(qn("w:num")) or 1) if cols is not None else 1
    space = int(cols.get(qn("w:space")) or 0) if cols is not None else 0
    return max(0, (width - space * (count - 1)) // count)


def fit_title_table(table_xml, old_width: int, new_width: int, paper_changed: bool) -> None:
    """標題表格原樣保留；只有超出新紙張，或換了紙張大小時，才等比例調整欄寬。"""
    columns = table_xml.xpath("./w:tblGrid/w:gridCol")
    total = sum(int(column.get(qn("w:w")) or 0) for column in columns)
    if not total or not old_width or not new_width:
        return
    if total > new_width * 1.01:
        target = new_width
    elif paper_changed and total >= old_width * 0.85:
        target = min(new_width, round(new_width * total / old_width))
    else:
        return
    ratio = target / total
    for node in columns:
        node.set(qn("w:w"), str(int(int(node.get(qn("w:w")) or 0) * ratio)))
    for node in table_xml.xpath("./w:tblPr/w:tblW | ./w:tr/w:tc/w:tcPr/w:tcW"):
        if node.get(qn("w:type")) == "dxa":
            node.set(qn("w:w"), str(int(float(node.get(qn("w:w")) or 0) * ratio)))


def governing_section(elements: list, index: int, document: Document):
    """第 index 個元素屬於哪一個區段的版面設定。"""
    for element in elements[max(0, index):]:
        found = find_all(element, "./w:pPr/w:sectPr")
        if found:
            return found[0]
    return document.element.body.sectPr


def fit_title_region(document: Document, title: OwnTitle, old_widths: dict[int, tuple[int, int]], page_width: int) -> None:
    elements = body_elements(document)
    for index, (old_width, old_page) in old_widths.items():
        new_width = section_text_width(governing_section(elements, index, document))
        fit_title_table(elements[index], old_width, new_width, abs(old_page - page_width) > 200)


def title_table_widths(document: Document, title: OwnTitle | None) -> dict[int, tuple[int, int]]:
    """改版面之前先記下標題表格所在區段的欄寬與紙張寬度。"""
    if not title:
        return {}
    elements = body_elements(document)
    widths = {}
    for index in range(title.end):
        if elements[index].tag != qn("w:tbl"):
            continue
        sect_pr = governing_section(elements, index, document)
        size = sect_pr.find(qn("w:pgSz"))
        widths[index] = (section_text_width(sect_pr), int(size.get(qn("w:w")) or 0) if size is not None else 0)
    return widths


def plan_header(mode: str | None, document: Document, preserved: bool) -> tuple[str, OwnTitle | None, str]:
    """決定標題怎麼處理。回傳（kept 保留原標題／system 加系統表頭／replaced 換成系統表頭, 標題位置, 整份照原樣保留的原因）。"""
    mode = mode if mode in HEADER_MODES else "auto"
    title = find_own_title(document)
    if mode == "system":
        header = "replaced" if title and title.marks else "system"
    elif mode == "keep" or title or (preserved and has_own_title(document)):
        header = "kept"
    else:
        header = "system"
    reason = ""
    if preserved:
        reason = "objects"
    elif header == "kept" and is_vertical_text(document):
        reason = "vertical"
    elif header == "kept" and (title is None or title.embedded):
        reason = "title"
    return header, title, reason


def remove_own_title(document: Document, title: OwnTitle) -> None:
    elements = body_elements(document)
    for index in title.marks:
        elements[index].getparent().remove(elements[index])


# 卷末常用一長串空行把「寫完請檢查」推到頁底；老師電腦的 Word 只要比伺服器多排幾行，這句就單獨掉到多出來的一頁。
CLOSING_NOTE_PATTERN = r"(寫完|檢查|作答結束|試題結束|試題完)"
CLOSING_BLANK_LINES = 6


def trim_closing_blank_lines(document: Document) -> int:
    """只收掉結尾提醒語正上方多餘的空行；題目後的作答空間至少保留 CLOSING_BLANK_LINES 行。"""
    body = document.element.body
    children = [child for child in body if child.tag != qn("w:sectPr")]

    def text_of(element) -> str:
        return "".join(node.text or "" for node in element.iter(qn("w:t"))).strip()

    last = next((i for i in range(len(children) - 1, -1, -1) if text_of(children[i])), None)
    if last is None:
        return 0
    note = text_of(children[last])
    if len(note) > 20 or not re.search(CLOSING_NOTE_PATTERN, note):
        return 0
    blanks = []  # 由靠近提醒語的那一行往上收集
    for element in reversed(children[:last]):
        if element.tag != qn("w:p") or text_of(element) or element.xpath(
            ".//w:drawing | .//w:object | .//w:pict | .//w:br[@w:type] | ./w:pPr/w:sectPr"
        ):
            break
        blanks.append(element)
    surplus = blanks[: max(0, len(blanks) - CLOSING_BLANK_LINES)]
    for element in surplus:
        body.remove(element)
    return len(surplus)


def build_preserved_docx(
    source: Path, output: Path, profile: ExamProfile, form: dict, header: str = "system", title: OwnTitle | None = None,
) -> None:
    """沿用原檔內容與排版，只套用紙張大小、邊界、欄距與中文字型；標題區的字型也維持原樣。"""
    document = Document(str(source))
    kept_title = title if header == "kept" else None
    old_widths = title_table_widths(document, kept_title)
    for section in document.sections:
        # 直書橫放的考卷（國語科常見）要維持橫放，轉成直放會整份擠壞。
        landscape = section.page_width > section.page_height and section._sectPr.xpath(
            "./w:textDirection[@w:val='tbRl' or @w:val='tbRlV' or @w:val='tbV']"
        )
        section.page_width = Twips(profile.height if landscape else profile.width)
        section.page_height = Twips(profile.width if landscape else profile.height)
        section.top_margin = Twips(profile.margins["top"])
        section.right_margin = Twips(profile.margins["right"])
        section.bottom_margin = Twips(profile.margins["bottom"])
        section.left_margin = Twips(profile.margins["left"])
        # 單欄的標題區維持單欄，只調整原本就分欄的區段。
        for cols in section._sectPr.xpath("./w:cols"):
            if int(cols.get(qn("w:num")) or 1) > 1:
                cols.set(qn("w:num"), str(profile.columns))
                cols.set(qn("w:space"), str(profile.column_space))
    title_end = kept_title.end if kept_title else 0
    for element in body_elements(document)[title_end:]:
        for fonts in element.iter(qn("w:rFonts")):
            if fonts.get(qn("w:eastAsia")):
                fonts.set(qn("w:eastAsia"), profile.font)
    if old_widths and not is_vertical_text(document):
        fit_title_region(document, kept_title, old_widths, profile.width)
    trim_closing_blank_lines(document)
    if header == "replaced" and title:
        remove_own_title(document, title)
    if header != "kept":
        body = document.element.body
        before = len(body)
        add_exam_header(document, profile, form)
        added = list(body)[before - 1:-1]  # 新內容接在最後的 sectPr 之前
        for index, element in enumerate(added):
            body.insert(index, element)
    document.save(str(output))


def build_titled_docx(source: Path, output: Path, profile: ExamProfile, blocks: list[dict], title: OwnTitle, compact_level: int = 0) -> None:
    """標題區照原檔保留（橫跨整頁），後面的題目重新套用固定格式與分欄。"""
    document = Document(str(source))
    old_widths = title_table_widths(document, title)
    elements = body_elements(document)
    region = elements[:title.end]
    title_sect = governing_section(elements, title.end - 1, document) if region else None
    own_section = any(find_all(element, "./w:pPr/w:sectPr") for element in region)
    title_cols = title_sect.find(qn("w:cols")) if title_sect is not None else None
    single_column = title_cols is None or int(title_cols.get(qn("w:num")) or 1) <= 1
    title_sect = deepcopy(title_sect) if title_sect is not None else None
    for element in elements[title.end:]:
        element.getparent().remove(element)
    if region and not own_section and single_column and profile.columns > 1:
        # 標題原本橫跨整頁：替它單獨開一個單欄區段，題目才從下方開始分兩欄。
        holder = region[-1]
        if holder.tag != qn("w:p"):
            spacer = Paragraph(OxmlElement("w:p"), document)
            holder.addnext(spacer._p)
            spacer.paragraph_format.space_before = spacer.paragraph_format.space_after = Pt(0)
            spacer.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            spacer.paragraph_format.line_spacing = Pt(4)
            holder = spacer._p
        section_columns(title_sect).set(qn("w:num"), "1")
        holder.get_or_add_pPr().append(title_sect)
        own_section = True
    for section in document.sections[:-1]:
        columns = int(section_columns(section._sectPr).get(qn("w:num")) or 1)
        set_section(profile, document, section)
        set_columns(section._sectPr, columns, profile.column_space, columns > 1 and profile.column_separator)
    body_section = document.sections[-1]
    set_section(profile, document, body_section)
    if own_section:
        body_section.start_type = WD_SECTION.CONTINUOUS
        for grid in body_section._sectPr.xpath("./w:docGrid[@w:type]"):
            del grid.attrib[qn("w:type")]  # 題目用固定行高，不跟著原檔的格線對齊
    fit_title_region(document, title, old_widths, profile.width)
    follow_text_font(document, used_num_ids(blocks))
    if blocks:
        add_body(document, profile, blocks, compact_level)
    else:
        document.add_paragraph()
    add_document_guards(document)
    document.save(str(output))


def build_exam_docx(source: Path, output: Path, profile: ExamProfile, form: dict, compact_level: int = 0, base_profile: ExamProfile | None = None) -> dict:
    source_for_read = prepare_source(source)
    blocks = iter_docx_blocks(source_for_read)
    source_document = Document(str(source_for_read))
    preserved = has_finished_layout(source_document)
    header, title, preserve_reason = plan_header(form.get("header_mode"), source_document, preserved)
    if preserve_reason:
        build_preserved_docx(source_for_read, output, profile, form, header, title)
    elif header == "kept" and title:
        blocks = [block for block in blocks if block["index"] >= title.end]
        build_titled_docx(source_for_read, output, profile, blocks, title, compact_level)
    else:
        if header == "replaced" and title:
            blocks = [block for block in blocks if block["index"] not in title.marks]
        document = Document()
        set_document_defaults(document, profile)
        set_section(profile, document)
        import_numbering(document, source_document)
        follow_text_font(document, used_num_ids(blocks))
        add_exam_header(document, profile, form)
        add_body(document, profile, blocks, compact_level)
        add_document_guards(document)
        document.save(str(output))
    preserved = bool(preserve_reason)
    stats = {
        "paragraphs": sum(1 for b in blocks if b["type"] == "paragraph"),
        "tables": sum(1 for b in blocks if b["type"] == "table"),
        "formulas": sum(1 for b in blocks if b.get("has_formula")),
        "ruby": sum(1 for b in blocks if b.get("has_ruby")),
        "textboxes": sum(1 for b in blocks if b.get("has_textbox")),
        "objects": sum(1 for b in blocks if b.get("has_object")),
        "numbered": sum(1 for b in blocks if b.get("number") and b["number"].sample)
        + sum(len(b["xml"].xpath(".//w:numPr[w:numId/@w:val != '0']")) for b in blocks if b["type"] == "table"),
        "diagnostics": analyze_layout_risks(blocks, profile),
        "header": header,
    }
    if preserved:
        stats["preserved"] = True
        stats["preserve_reason"] = preserve_reason
        stats["diagnostics"] = []
    stats["adjustments"] = build_adjustment_summary(base_profile or profile, profile, stats, compact_level)
    return stats


# 第 0 級超出不多（最後一頁只多一點點）時由輕到重試；超出很多時先試最重的第 3 級，
# 第 3 級也放不下就直接告訴老師最少幾頁，不再白跑第 1、2 級（實例：鎖 2 頁、原本 4 頁，舊做法跑 4 遍 25 秒）。
MAX_COMPACT_LEVEL = 3
SMALL_OVERFLOW_PAGES = 0.35


def estimate_last_page_fill(pdf_path: Path) -> float | None:
    """估計最後一頁大約用了幾成（0～1）：以文字與圖片所占面積，對照其他頁的中位數。只是概估。"""
    try:
        import fitz  # type: ignore

        def used_area(page) -> float:
            total = 0.0
            for block in page.get_text("blocks"):
                x0, y0, x1, y1 = block[:4]
                total += max(0.0, x1 - x0) * max(0.0, y1 - y0)
            for image in page.get_image_info():
                x0, y0, x1, y1 = image["bbox"]
                total += max(0.0, x1 - x0) * max(0.0, y1 - y0)
            return total

        with fitz.open(str(pdf_path)) as doc:
            if doc.page_count == 0:
                return None
            last = used_area(doc[doc.page_count - 1])
            if doc.page_count >= 2:
                others = sorted(used_area(doc[i]) for i in range(doc.page_count - 1))
                reference = others[len(others) // 2]
            else:
                rect = doc[0].rect
                reference = rect.width * rect.height * 0.75
            if reference <= 0:
                return None
            return max(0.05, min(1.0, last / reference))
    except Exception:
        return None


def pdf_failure_category(exc: Exception, stage: str) -> str:
    """Log a bounded classification, never the document name or converter output."""
    if stage == "page_check":
        return "page_check_failed"
    message = str(exc).lower()
    if "source file could not be loaded" in message:
        return "generated_docx_unreadable"
    if isinstance(exc.__cause__, subprocess.TimeoutExpired):
        return "converter_timeout"
    return "pdf_export_failed"


def build_page_candidate(source: Path, output: Path, profile: ExamProfile, form: dict, level: int) -> dict:
    """在獨立資料夾產生某一級壓縮的 Word 與 PDF，方便跳級嘗試後挑最適合的一份。"""
    folder = output.parent / f".level{level}"
    shutil.rmtree(folder, ignore_errors=True)
    folder.mkdir(parents=True, exist_ok=True)
    candidate_profile = compact_profile(profile, level)
    docx_path = folder / output.name
    stats = build_exam_docx(source, docx_path, candidate_profile, form, level, profile)
    pdf_path = None
    pdf_pages = None
    error = None
    pdf_error = None
    stage = "export"
    try:
        pdf_path = export_docx_to_pdf(docx_path)
        stage = "page_check"
        pdf_pages = count_pdf_pages(pdf_path)
        if not pdf_pages:
            raise ValueError("No pages found in generated PDF")
    except Exception as exc:
        pdf_error = pdf_failure_category(exc, stage)
        pdf_path = None
        pdf_pages = None
        error = {
            "generated_docx_unreadable": "PDF 轉檔器無法讀取伺服器產生的 Word 檔，尚未確認 Word 可正常開啟。",
            "converter_timeout": "PDF 轉檔逾時，未能確認頁數。",
            "page_check_failed": "產生的 PDF 未通過頁數檢查，未提供下載。",
            "pdf_export_failed": "無法產生 PDF，未能確認頁數。",
        }[pdf_error]
    return {
        "level": level, "profile": candidate_profile, "stats": stats, "folder": folder,
        "docx": docx_path, "pdf": pdf_path, "pdf_pages": pdf_pages, "error": error, "pdf_error": pdf_error,
    }


def page_levels_to_try(first: dict, target_pages: int) -> list[int]:
    # 原樣保留考卷只縮頁邊距與欄距，先試最重的第 3 級，放不進就立刻停，不再白跑第 1、2 級。
    if first["stats"].get("preserved"):
        return list(range(MAX_COMPACT_LEVEL, 0, -1))
    fill = estimate_last_page_fill(first["pdf"]) if first["pdf"] else None
    overflow = (first["pdf_pages"] - target_pages - 1) + (fill if fill is not None else 1.0)
    if overflow <= SMALL_OVERFLOW_PAGES:
        return list(range(1, MAX_COMPACT_LEVEL + 1))
    return list(range(MAX_COMPACT_LEVEL, 0, -1))


def choose_page_candidate(source: Path, output: Path, profile: ExamProfile, form: dict, target_pages: int | None) -> tuple[dict, list[dict]]:
    def fits(candidate: dict) -> bool:
        return candidate["pdf_pages"] is not None and candidate["pdf_pages"] <= target_pages

    def best_unfit() -> dict:
        # 都放不進目標時，選頁數最少的一份；頁數一樣就回傳壓縮最輕（優先第 0 級）的一份，不白白壓扁邊界與字級。
        return min(
            (c for c in tried if c["pdf_pages"] is not None),
            key=lambda c: (c["pdf_pages"], c["level"]),
            default=tried[-1],
        )

    first = build_page_candidate(source, output, profile, form, 0)
    tried = [first]
    if not target_pages or first["pdf_pages"] is None or fits(first):
        return first, tried
    order = page_levels_to_try(first, target_pages)
    if order[0] == 1:
        # 由輕到重：第一個放得下的就是壓縮最少的。
        for level in order:
            candidate = build_page_candidate(source, output, profile, form, level)
            tried.append(candidate)
            if fits(candidate) or candidate["pdf_pages"] is None:
                return candidate, tried
        return best_unfit(), tried
    # 由重到輕：第 3 級放不下就停；放得下再往輕的試，選「還放得下」裡壓縮最少的。
    best = None
    for level in order:
        candidate = build_page_candidate(source, output, profile, form, level)
        tried.append(candidate)
        if candidate["pdf_pages"] is None:
            return best or candidate, tried
        if not fits(candidate):
            break
        best = candidate
    return best or best_unfit(), tried


def build_with_page_check(source: Path, output: Path, profile: ExamProfile, form: dict, target_pages: int | None = None) -> dict:
    # .doc 只轉一次 .docx，壓縮重試時不必每一級都再轉檔。
    source = prepare_source(source)
    try:
        chosen, tried = choose_page_candidate(source, output, profile, form, target_pages)
        shutil.move(str(chosen["docx"]), str(output))
        pdf_path = None
        if chosen["pdf"] and chosen["pdf"].exists():
            pdf_path = output.with_suffix(".pdf")
            shutil.move(str(chosen["pdf"]), str(pdf_path))
    finally:
        for folder in output.parent.glob(".level*"):
            shutil.rmtree(folder, ignore_errors=True)
    preview_path = render_pdf_preview(pdf_path) if pdf_path else None
    pdf_pages = chosen["pdf_pages"]
    page_fit = None
    if target_pages and pdf_pages is not None:
        page_fit = {"target": target_pages, "fits": pdf_pages <= target_pages, "levels_tried": [c["level"] for c in tried]}
        if not page_fit["fits"]:
            page_fit["min_pages"] = pdf_pages
            fill = estimate_last_page_fill(pdf_path) if pdf_path else None
            if fill is not None:
                page_fit["last_page_fill"] = round(fill, 2)
    return {
        "stats": chosen["stats"],
        "pdf": pdf_path.name if pdf_path else None,
        "pdf_pages": pdf_pages,
        "preview": preview_path.name if preview_path else None,
        "pdf_path": pdf_path,
        "compact_level": chosen["level"],
        "warnings": [chosen["error"]] if chosen["error"] else [],
        "pdf_error": chosen["pdf_error"],
        "page_fit": page_fit,
        "report": build_report(chosen["profile"], chosen["stats"], pdf_pages, target_pages, chosen["level"], page_fit),
    }


@app.get("/")
def index():
    site_url = os.environ.get("PUBLIC_SITE_URL") or request.url_root
    if not site_url.endswith("/"):
        site_url += "/"
    return render_template(
        "index.html",
        profiles=PROFILES,
        app_title=APP_TITLE,
        app_description=APP_DESCRIPTION,
        school_name=SCHOOL_NAME,
        site_url=site_url,
        asset_version=ASSET_VERSION,
        app_version=load_app_version(),
    )


@app.get("/sw.js")
def service_worker():
    response = send_file(ROOT / "sw.js", mimetype="application/javascript")
    response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    return response


@app.get("/version.json")
def version_json():
    response = send_file(VERSION_PATH, mimetype="application/json")
    response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    return response


@app.post("/api/analyze")
def analyze():
    if request.method == "OPTIONS":
        return ("", 204)
    ensure_work_dirs()
    file = request.files.get("file")
    if not file or not allowed_file(file.filename):
        notify_invalid_upload(file)
        return error_response("請上傳 .doc 或 .docx 檔案。", 400, "INVALID_FILE")
    job_id, upload_dir, generated_dir = create_job_dirs()
    upload_path = upload_dir / safe_upload_name(file.filename)
    file.save(upload_path)
    started = time.time()
    busy = track_active("analyze", 1)
    reset_lo_timer()
    usage = {"ext": Path(file.filename).suffix.lower(), "in_kb": round(upload_path.stat().st_size / 1024), "busy": busy}
    try:
        read_path = prepare_source(upload_path)
        blocks = iter_docx_blocks(read_path)
        source_document = Document(str(read_path))
        preserved = has_finished_layout(source_document)
        header_mode = request.form.get("header_mode") if request.form.get("header_mode") in HEADER_MODES else "auto"
        header, _title, preserve_reason = plan_header(header_mode, source_document, preserved)
        preview = preview_blocks(blocks)
        profile_key = request.form.get("profile", "b4-horizontal")
        profile = PROFILES.get(profile_key, PROFILES["b4-horizontal"])
        diagnostics = [] if preserve_reason else analyze_layout_risks(blocks, profile)
        numbered = (
            sum(1 for b in blocks if b.get("number") and b["number"].sample)
            + sum(len(b["xml"].xpath(".//w:numPr[w:numId/@w:val != '0']")) for b in blocks if b["type"] == "table")
        )
        formulas = sum(1 for b in blocks if b.get("has_formula"))
        ruby = sum(1 for b in blocks if b.get("has_ruby"))
        summary = []
        if header == "kept":
            if header_mode == "keep":
                summary.append("原檔標題：已選「保留我的標題」，轉換時會照原樣保留（下方系統表頭欄位不用填）。")
            else:
                summary.append("原檔標題：偵測到原檔已有標題，轉換時會照原樣保留（下方系統表頭欄位不用填）。")
        elif header == "replaced":
            summary.append("原檔標題：已選「改用系統表頭」，轉換時會替換掉原檔開頭的標題。")
        else:
            summary.append("原檔標題：原檔未偵測到標題，轉換時會自動加上系統表頭（可展開下方「系統表頭欄位」填寫）。")
        if preserve_reason:
            reason_text = PRESERVE_REASONS.get(preserve_reason, PRESERVE_REASONS["objects"])
            summary.append(f"排版模式：{reason_text}，轉換時會保留原本排版與作答空間，只套用紙張大小、頁邊距、欄距與中文字型。")
        else:
            summary.append("排版模式：純文字或一般表格考卷，轉換時會完整重套字型、行距、題號縮排與分欄。")
        if numbered:
            summary.append(f"自動編號：偵測到 {numbered} 段 Word 自動編號，轉換後會保留自動編號。")
        if formulas or ruby:
            summary.append(f"特殊內容：偵測到公式 {formulas} 段、注音 ruby {ruby} 段，轉換後會保留。")
        log_usage("analyze", ok=True, source_kind=_LO_TIMER.source_kind, blocks=len(blocks), elapsed=round(time.time() - started, 2),
                  lo_seconds=round(_LO_TIMER.seconds, 2), **usage)
        return jsonify(
            {
                "ok": True,
                "job_id": job_id,
                "expires_in_seconds": JOB_TTL_SECONDS,
                "filename": file.filename,
                "blocks": len(blocks),
                "header": header,
                "preserve_reason": preserve_reason or None,
                "summary": summary,
                "preview": preview,
                "diagnostics": diagnostics,
            }
        )
    except Exception as exc:
        log_usage("analyze", ok=False, code="ANALYZE_FAILED", source_kind=_LO_TIMER.source_kind, elapsed=round(time.time() - started, 2), **usage)
        notify_server_error("分析原始檔失敗", "ANALYZE_FAILED", exc, file=file)
        if isinstance(exc, UnsupportedSourceError):
            return error_response(str(exc), 400, "ANALYZE_FAILED")
        return error_response("分析失敗，請確認 Word 檔沒有加密或損毀。", 400, "ANALYZE_FAILED", [hide_paths(str(exc))])
    finally:
        track_active("analyze", -1)
        # 分析不需要留下任何檔案，回應後立即刪除。
        remove_job(job_id)


@app.post("/api/convert")
def convert():
    if request.method == "OPTIONS":
        return ("", 204)
    ensure_work_dirs()
    file = request.files.get("file")
    profile_key = request.form.get("profile", "b4-horizontal")
    if profile_key not in PROFILES:
        return error_response("找不到指定的格式設定，請重新選擇 A3/B4/A4 或直式/橫式模板。", 400, "INVALID_PROFILE")
    if not file or not allowed_file(file.filename):
        notify_invalid_upload(file)
        return error_response("請上傳 .doc 或 .docx 檔案。", 400, "INVALID_FILE")

    job_id, upload_dir, generated_dir = create_job_dirs()
    upload_path = upload_dir / safe_upload_name(file.filename)
    file.save(upload_path)
    out_name = f"{Path(file.filename).stem}-格式校正-{uuid.uuid4().hex[:6]}.docx"
    output_path = generated_dir / out_name
    target_pages_raw = request.form.get("target_pages", "").strip()
    target_pages = int(target_pages_raw) if target_pages_raw.isdigit() else None

    started = time.time()
    busy = track_active("convert", 1)
    reset_lo_timer()
    usage = {
        "profile": profile_key,
        "header_mode": request.form.get("header_mode") if request.form.get("header_mode") in HEADER_MODES else None,
        "target_pages": target_pages,
        "ext": Path(file.filename).suffix.lower(),
        "in_kb": round(upload_path.stat().st_size / 1024),
        "busy": busy,
    }
    try:
        result = build_with_page_check(upload_path, output_path, PROFILES[profile_key], request.form, target_pages)
    except Exception as exc:
        remove_job(job_id)
        track_active("convert", -1)
        log_usage("convert", ok=False, code="CONVERT_FAILED", source_kind=_LO_TIMER.source_kind, elapsed=round(time.time() - started, 2),
                  lo_seconds=round(_LO_TIMER.seconds, 2), lo_runs=_LO_TIMER.runs, **usage)
        notify_server_error("轉檔失敗", "CONVERT_FAILED", exc, file=file, elapsed=time.time() - started)
        if isinstance(exc, UnsupportedSourceError):
            return error_response(str(exc), 400, "CONVERT_FAILED")
        return error_response("轉換失敗。請確認檔案沒有加密、損毀，或嘗試先移除大型圖片後再上傳。", 400, "CONVERT_FAILED", [hide_paths(str(exc))])
    finally:
        # 原始上傳檔用完就刪，不在伺服器留存考卷。
        shutil.rmtree(upload_dir, ignore_errors=True)

    payload = {
        "ok": True,
        "job_id": job_id,
        "expires_in_seconds": JOB_TTL_SECONDS,
        "download": public_file_path("download", job_id, out_name),
        "pdf": public_file_path("download", job_id, result["pdf"]) if result["pdf"] else None,
        "preview": public_file_path("preview", job_id, result["preview"]) if result["preview"] else None,
        "stats": result["stats"],
        "pdf_pages": result["pdf_pages"],
        "compact_level": result["compact_level"],
        "page_fit": result["page_fit"],
        "warnings": result["warnings"],
        "report": result["report"],
        "elapsed_seconds": round(time.time() - started, 1),
    }
    if result["warnings"]:
        # 轉檔有完成，但 PDF 匯出或頁數檢查出問題：老師拿得到 Word，仍通知我們追查。
        notify_server_error(
            "轉檔完成但 PDF 檢查失敗", "PDF_EXPORT_FAILED", detail=clean_text("；".join(result["warnings"]), 600),
            file=file, elapsed=time.time() - started,
        )
    try:
        out_kb = round(output_path.stat().st_size / 1024)
        pdf_path = result.get("pdf_path")
        pdf_kb = round(pdf_path.stat().st_size / 1024) if pdf_path and pdf_path.exists() else None
        inline = build_inline_files(output_path, pdf_path)
        if inline:
            # 檔案已隨回應送到老師瀏覽器，伺服器端立即刪除，下載不會再因為換機器或過期而失敗。
            payload["files"] = inline
            payload["expires_in_seconds"] = 0
            remove_job(job_id)
    finally:
        track_active("convert", -1)
    stats = result["stats"]
    page_fit = result["page_fit"] or {}
    log_usage(
        "convert", ok=True, source_kind=_LO_TIMER.source_kind, fits=page_fit.get("fits"), levels_tried=page_fit.get("levels_tried"), elapsed=round(time.time() - started, 2),
        lo_seconds=round(_LO_TIMER.seconds, 2), lo_runs=_LO_TIMER.runs,
        pdf_pages=result["pdf_pages"], compact_level=result["compact_level"],
        out_kb=out_kb, pdf_kb=pdf_kb, inline=bool(inline), warnings=len(result["warnings"]),
        pdf_error=result["pdf_error"],
        paragraphs=stats.get("paragraphs"), tables=stats.get("tables"), formulas=stats.get("formulas"),
        textboxes=stats.get("textboxes"), objects=stats.get("objects"),
        header=stats.get("header"), preserve_reason=stats.get("preserve_reason"), numbered=stats.get("numbered"), **usage,
    )
    return jsonify(payload)


def remove_job(job_id: str) -> None:
    for root in (UPLOAD_DIR, GENERATED_DIR):
        shutil.rmtree(root / job_id, ignore_errors=True)


def build_inline_files(docx_path: Path, pdf_path: Path | None) -> dict | None:
    total = docx_path.stat().st_size + (pdf_path.stat().st_size if pdf_path and pdf_path.exists() else 0)
    if total > INLINE_RESULT_MAX_BYTES:
        return None
    files = {
        "docx": {"name": docx_path.name, "data": base64.b64encode(docx_path.read_bytes()).decode("ascii")},
        "pdf": None,
        "pages": [],
    }
    if pdf_path and pdf_path.exists():
        files["pdf"] = {"name": pdf_path.name, "data": base64.b64encode(pdf_path.read_bytes()).decode("ascii")}
        files["pages"] = render_pdf_page_images(pdf_path)
    return files


@app.get("/download/<job_id>/<path:filename>")
def download(job_id: str, filename: str):
    path = resolve_job_file(GENERATED_DIR, job_id, filename)
    if not path:
        return error_response("檔案不存在或下載連結已過期，請重新轉換一次。", 404, "FILE_EXPIRED")
    return send_file(path, as_attachment=True, download_name=filename)


@app.get("/preview/<job_id>/<path:filename>")
def preview_file(job_id: str, filename: str):
    path = resolve_job_file(GENERATED_DIR, job_id, filename)
    if not path or path.suffix.lower() != ".png":
        return error_response("預覽圖不存在或已過期，請重新轉換一次。", 404, "PREVIEW_EXPIRED")
    return send_file(path, mimetype="image/png")


@app.post("/api/clear")
def clear_generated():
    # 只清除「這位老師自己」的轉換檔與過期檔，不可以把其他老師正在下載的檔案一起刪掉。
    job_id = (request.form.get("job_id") or request.args.get("job_id") or "").strip()
    if re.fullmatch(r"[0-9a-f]{32}", job_id):
        remove_job(job_id)
    cleanup_expired_jobs()
    return jsonify({"ok": True})


# 暖機：老師一打開網頁就叫醒伺服器並先跑一次很小的轉檔，等老師填完資料按下轉換時 LibreOffice 已經熱好。
# 實測冷的第一次轉檔光 LibreOffice 就要 7.5～8.1 秒，熱的只要 1～2 秒。
# 刻意在請求裡同步做完才回應：Cloud Run 回應送出後 CPU 會被降速，丟到背景做反而熱不起來。
WARM_FRESH_SECONDS = 600
_WARM_LOCK = threading.Lock()


def run_warmup_conversion() -> None:
    with tempfile.TemporaryDirectory(prefix="exam-format-warm-") as tmp:
        document = Document()
        paragraph = document.add_paragraph()
        run = paragraph.add_run("暖機測試：一、選擇題 ABC 123")
        run.font.name = "標楷體"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "標楷體")
        path = Path(tmp) / "warmup.docx"
        document.save(str(path))
        convert_with_libreoffice(path, ".pdf")


@app.post("/api/warmup")
def warmup():
    def done(warmed: bool, reason: str, seconds: float | None = None):
        write_log_line({"severity": "INFO", "message": f"usage warmup {reason}", "event": "warmup",
                          "warmed": warmed, "reason": reason, "seconds": seconds})
        return jsonify({"ok": True, "warmed": warmed, "reason": reason})

    if time.time() - _LAST_LO_RUN["at"] < WARM_FRESH_SECONDS:
        return done(False, "already-warm")
    if _ACTIVE_JOBS["convert"] > 0 or rate_limited(f"warmup:{client_ip()}", 6, 600):
        return done(False, "busy")
    if not find_soffice():
        return done(False, "no-libreoffice")
    if not _WARM_LOCK.acquire(blocking=False):
        return done(False, "in-progress")
    started = time.time()
    try:
        run_warmup_conversion()
        return done(True, "warmed", round(time.time() - started, 2))
    except Exception as exc:
        # 暖機失敗不影響老師，真的轉檔時會再試；只寫紀錄，不發通知。
        write_log_line({"severity": "WARNING", "message": f"warmup failed: {exc}", "event": "warmup",
                          "warmed": False, "reason": "failed"})
        return jsonify({"ok": False, "warmed": False, "reason": "failed"})
    finally:
        _WARM_LOCK.release()


@app.get("/api/health")
def health():
    return jsonify({"ok": True, "version": load_app_version(), "libreoffice": bool(find_soffice())})


# 社群平台、搜尋引擎的預覽／索引爬蟲：會打開網頁並觸發暖機，照樣擋下但不通知（例：2026-12-06 meta-externalads）。
KNOWN_CRAWLER_UA = re.compile(
    r"facebookexternalhit|meta-externalads|meta-externalagent|facebookcatalog|Googlebot|Google-InspectionTool|"
    r"AdsBot-Google|bingbot|Applebot|Twitterbot|LinkedInBot|Slackbot|Discordbot|TelegramBot|WhatsApp|"
    r"Line-Poker|LineBot|YandexBot|Baiduspider|DuckDuckBot|PetalBot|GPTBot|ClaudeBot|bytespider",
    re.IGNORECASE,
)


def notify_blocked_origin(origin: str | None) -> None:
    user_agent = request.headers.get("User-Agent", "")
    if KNOWN_CRAWLER_UA.search(user_agent):
        write_log_line({"severity": "INFO", "message": "blocked known crawler", "event": "crawler_blocked",
                          "path": request.path, "ua": clean_text(user_agent, 160)})
        return
    source = clean_text(origin, 120) or "（沒有來源標記，可能是程式直接呼叫）"
    if rate_limited(f"blocked:{client_ip()}", 1, 600) or recently_alerted(f"blocked|{source}", 1800):
        return
    send_google_chat(
        [
            f"⛔ *被擋下的呼叫｜{APP_TITLE}*",
            f"🚪 來源網站：{source}",
            f"🔗 呼叫的功能：{clean_text(request.path, 60)}",
            "💡 不是從正式網站來的請求，已拒絕且沒有處理；同一來源 30 分鐘內只通知一次。",
        ]
        + request_context_lines()
    )


def notify_invalid_upload(file) -> None:
    name = clean_text(getattr(file, "filename", "") or "（沒有檔案）", 80)
    if rate_limited(f"invalid:{client_ip()}", 3, 600) or recently_alerted(f"invalid|{name}"):
        return
    send_google_chat(
        [f"⚠️ *上傳格式不符｜{APP_TITLE}*", f"📄 檔名：{name}", "💡 老師上傳的不是 .doc / .docx，可能需要教學提醒。"]
        + request_context_lines()
    )


def read_json_body() -> dict:
    data = request.get_json(force=True, silent=True)
    return data if isinstance(data, dict) else {}


@app.post("/api/feedback")
def feedback():
    data = read_json_body()
    if clean_text(data.get("website"), 50):
        # 機器人才會填的隱藏欄位，直接假裝成功。
        return jsonify({"ok": True})
    category = data.get("category") if data.get("category") in FEEDBACK_CATEGORIES else "其他"
    message = clean_text(data.get("message"), 1000)
    if len(message) < 2:
        return error_response("請寫一下遇到的狀況，至少 2 個字。", 400, "FEEDBACK_EMPTY")
    if rate_limited(f"feedback:{client_ip()}", 5, 600):
        return error_response("回報太頻繁了，請 10 分鐘後再試，或直接聯繫阿凱老師。", 429, "FEEDBACK_RATE_LIMITED")
    contact = clean_text(data.get("contact"), 100)
    context = data.get("context") if isinstance(data.get("context"), dict) else {}
    lines = [
        f"📣 *老師回報問題｜{APP_TITLE}*",
        f"🗂️ 類型：{category}",
        f"💬 內容：{message}",
        f"🙋 聯絡方式：{contact or '（未填）'}",
    ]
    if context:
        tech = [
            f"頁面版本 {clean_text(context.get('version'), 30) or '未知'}",
            f"版面 {clean_text(context.get('profile'), 30) or '未選'}",
            f"選擇檔案 {clean_text(context.get('file'), 80) or '無'}",
        ]
        lines.append("🧰 技術資訊：" + "｜".join(tech))
        status_text = clean_text(context.get("status"), 200)
        if status_text:
            lines.append(f"📟 畫面狀態：{status_text}")
        last_error = clean_text(context.get("last_error"), 400)
        if last_error:
            lines.append(f"🧯 最近錯誤：{last_error}")
    else:
        lines.append("🧰 技術資訊：老師選擇不附上")
    lines += request_context_lines()
    delivered = send_google_chat(lines)
    return jsonify({"ok": True, "delivered": delivered})


@app.post("/api/client-error")
def client_error():
    data = read_json_body()
    kind = data.get("kind") if data.get("kind") in CLIENT_ERROR_KINDS else None
    if not kind:
        return error_response("未知的錯誤類型。", 400, "CLIENT_ERROR_INVALID")
    message = clean_text(data.get("message"), 400) or "（沒有訊息）"
    raw = clean_text(data.get("raw"), 200)
    try:
        elapsed_ms = max(0, min(int(data.get("elapsed_ms")), 3_600_000)) if data.get("elapsed_ms") not in (None, "") else None
    except (TypeError, ValueError):
        elapsed_ms = None
    page_state = PAGE_STATES.get(data.get("page_state"))
    online = data.get("online") if isinstance(data.get("online"), bool) else None
    ua_text = short_user_agent(request.headers.get("User-Agent", ""))
    recovered = data.get("recovered") is True
    throttled = rate_limited(f"client-error:{client_ip()}", 10, 600)
    duplicate = not throttled and not recovered and recently_alerted(f"client|{kind}|{message[:120]}")
    # 每一筆都寫進紀錄（不含檔名與 IP），被「10 分鐘只通知一次」略過的也查得到細節。
    log_usage(
        "client_error", kind=kind, action=data.get("action") if data.get("action") in CLIENT_ACTIONS else "other",
        detail=message, raw=raw or None, status=clean_text(data.get("status"), 10) or None,
        source=clean_text(data.get("source"), 160) or None, client_version=clean_text(data.get("version"), 20) or None,
        elapsed_ms=elapsed_ms, page_state=data.get("page_state") if page_state else None,
        online=online, browser=ua_text, delayed=bool(data.get("delayed")) or None,
        recovered=recovered or None, notified=not (throttled or duplicate or recovered),
    )
    if throttled or duplicate or recovered:
        return jsonify({"ok": True, "skipped": True})
    action = CLIENT_ACTIONS.get(data.get("action"), "其他操作")
    lines = [
        f"🟠 *網頁端錯誤｜{APP_TITLE}*",
        f"🧩 類型：{CLIENT_ERROR_KINDS[kind]}（{action}）",
        f"🔍 細節：{message}",
    ]
    if raw:
        lines.append(f"🔬 瀏覽器原始錯誤：{raw}")
    timing = []
    if elapsed_ms is not None:
        timing.append(f"按下後 {elapsed_ms / 1000:.1f} 秒失敗")
    if page_state:
        timing.append(f"畫面：{page_state}")
    if online is not None:
        timing.append("網路：" + ("裝置顯示有連線" if online else "裝置顯示離線"))
    if timing:
        lines.append("⏳ " + "｜".join(timing))
    if "內建瀏覽器" in ua_text:
        lines.append("📱 老師用的是 App 內建瀏覽器，上傳／下載本來就容易中斷；網頁已提示改用一般瀏覽器開啟。")
    status = clean_text(data.get("status"), 10)
    if status:
        lines.append(f"📡 HTTP 狀態：{status}")
    where = clean_text(data.get("source"), 160)
    if where:
        lines.append(f"📍 位置：{where}")
    file_name = clean_text(data.get("file"), 80)
    if file_name:
        lines.append(f"📄 檔名：{file_name}")
    if data.get("delayed"):
        lines.append("📨 這筆是網路恢復後補送的（發生當下連不上伺服器）。")
    lines.append(f"🏷️ 頁面版本：{clean_text(data.get('version'), 30) or '未知'}")
    lines += request_context_lines()
    send_google_chat(lines)
    return jsonify({"ok": True})


# ===== 每日使用摘要（Cloud Scheduler 每天早上呼叫，彙整前一天的紀錄送到 Google Chat）=====

SITE_ORIGIN = "https://cagoooo.github.io"
METADATA_URL = "http://metadata.google.internal/computeMetadata/v1"
WEEKDAY_NAMES = "一二三四五六日"


def _metadata(path: str) -> str:
    req = urllib.request.Request(f"{METADATA_URL}/{path}", headers={"Metadata-Flavor": "Google"})
    with urllib.request.urlopen(req, timeout=3) as res:
        return res.read().decode("utf-8")


class LogQueryIncomplete(RuntimeError):
    """紀錄太多、讀到頁數上限還沒讀完；這時的數字會偏少，不能當成完整結果。"""


def fetch_log_entries(filter_text: str, max_pages: int = 20, strict: bool = False) -> list[dict]:
    """用 Cloud Run 自己的服務帳戶讀 Cloud Logging（不需要另外的金鑰或套件）。

    strict=True 時，沒讀完會丟出 LogQueryIncomplete，而不是默默回傳部分結果。
    """
    token = json.loads(_metadata("instance/service-accounts/default/token"))["access_token"]
    project = _metadata("project/project-id")
    entries: list[dict] = []
    page_token = None
    for _ in range(max_pages):
        body = {"resourceNames": [f"projects/{project}"], "filter": filter_text, "orderBy": "timestamp asc", "pageSize": 1000}
        if page_token:
            body["pageToken"] = page_token
        req = urllib.request.Request(
            "https://logging.googleapis.com/v2/entries:list",
            data=json.dumps(body).encode("utf-8"),
            headers={"Authorization": f"Bearer {token}", "Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=30) as res:
            data = json.loads(res.read().decode("utf-8"))
        entries.extend(data.get("entries", []))
        page_token = data.get("nextPageToken")
        if not page_token:
            break
    if strict and page_token:
        raise LogQueryIncomplete
    return entries


def parse_log_time(value: str) -> datetime:
    # Cloud Logging 的時間可能到奈秒（9 位小數），Python 只吃 6 位。
    match = re.match(r"(\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2})(?:\.(\d+))?", value or "")
    if not match:
        return datetime.fromtimestamp(0, timezone.utc)
    micro = int((match.group(2) or "0")[:6].ljust(6, "0"))
    return datetime.strptime(match.group(1), "%Y-%m-%dT%H:%M:%S").replace(tzinfo=timezone.utc, microsecond=micro)


def _log_window(start: datetime, end: datetime) -> str:
    service = os.environ.get("K_SERVICE", "exam-format-api")
    return (
        f'resource.type="cloud_run_revision" AND resource.labels.service_name="{service}" '
        f'AND timestamp>="{start.astimezone(timezone.utc).isoformat()}" AND timestamp<"{end.astimezone(timezone.utc).isoformat()}"'
    )


def _median(values: list[float]) -> float:
    ordered = sorted(values)
    mid = len(ordered) // 2
    return ordered[mid] if len(ordered) % 2 else (ordered[mid - 1] + ordered[mid]) / 2


def build_daily_summary(day, fetch=fetch_log_entries) -> list[str]:
    start = datetime(day.year, day.month, day.day, tzinfo=TAIPEI_TZ)
    end = start + timedelta(days=1)
    entries = fetch(_log_window(start, end) + ' AND (httpRequest.requestUrl:"/api/" OR jsonPayload.event:*)')
    history_entries = fetch(
        _log_window(start - timedelta(days=6), start)
        + ' AND httpRequest.requestMethod="POST" AND httpRequest.requestUrl:"/api/convert" AND httpRequest.status=200'
    )

    requests_ = []
    usage = []
    warmups = []
    client_error_events = []
    for entry in entries:
        http = entry.get("httpRequest")
        if http:
            path = urllib.parse.urlsplit(http.get("requestUrl", "")).path
            if http.get("requestMethod") != "POST" or not path.startswith("/api/"):
                continue
            requests_.append({
                "path": path,
                "status": int(http.get("status") or 0),
                "latency": float(str(http.get("latency", "0s")).rstrip("s") or 0),
                "ip": http.get("remoteIp", ""),
                "from_site": str(http.get("referer", "")).startswith(SITE_ORIGIN + "/"),
                "time": parse_log_time(entry.get("timestamp", "")).astimezone(TAIPEI_TZ),
            })
        elif isinstance(entry.get("jsonPayload"), dict) and entry["jsonPayload"].get("event"):
            payload = entry["jsonPayload"]
            if payload.get("event") == "warmup":
                warmups.append(payload)
            elif payload.get("from_site") and payload.get("event") == "client_error":
                client_error_events.append(payload)
            elif payload.get("from_site") and payload.get("event") in ("analyze", "convert"):
                usage.append({**payload, "_time": parse_log_time(entry.get("timestamp", "")).astimezone(TAIPEI_TZ)})

    blocked = sum(1 for r in requests_ if r["status"] == 403)
    teacher = [r for r in requests_ if r["from_site"] and r["status"] != 403]
    converts = [r for r in teacher if r["path"] == "/api/convert"]
    analyzes = [r for r in teacher if r["path"] == "/api/analyze"]
    convert_ok = [r for r in converts if r["status"] == 200]
    feedback = sum(1 for r in teacher if r["path"] == "/api/feedback" and r["status"] == 200)
    http_client_errors = sum(1 for r in teacher if r["path"] == "/api/client-error" and r["status"] == 200)
    if client_error_events:
        recovered_errors = sum(1 for e in client_error_events if e.get("recovered"))
        client_errors = sum(1 for e in client_error_events if not e.get("recovered"))
    else:
        recovered_errors = 0
        client_errors = http_client_errors
    ips = {r["ip"] for r in teacher if r["path"] in ("/api/convert", "/api/analyze") and r["ip"]}

    lines = [
        "📊 每日使用摘要｜考卷格式自動校正系統",
        f"📅 {day.isoformat()}（週{WEEKDAY_NAMES[day.weekday()]}，台北時間全天）",
    ]
    if not converts and not analyzes:
        lines.append("😴 這一天沒有老師使用。")
    else:
        lines.append(f"📝 轉檔 {len(converts)} 次：成功 {len(convert_ok)}、失敗 {len(converts) - len(convert_ok)}｜分析 {len(analyzes)} 次")
        # 回應 200 只代表老師拿到 Word；PDF 匯出或頁數檢查失敗時統計紀錄會有 warnings，要另外列出來，不能當成完全成功。
        pdf_missing = sorted(
            (u for u in usage if u.get("event") == "convert" and u.get("ok") and (u.get("warnings") or 0) > 0),
            key=lambda u: u["_time"],
        )
        if pdf_missing:
            times = "、".join(u["_time"].strftime("%H:%M") for u in pdf_missing[:6])
            more = " 等" if len(pdf_missing) > 6 else ""
            lines.append(f"📄 其中 PDF 沒產出 {len(pdf_missing)} 次（老師只拿到 Word）：{times}{more}")
        lines.append(f"👥 不同網路位址約 {len(ips)} 個（同校老師常共用同一個）")
        if convert_ok:
            latencies = [r["latency"] for r in convert_ok]
            slow = sum(1 for value in latencies if value > 20)
            lines.append(f"⏱️ 轉檔耗時：一般 {_median(latencies):.1f} 秒｜最慢 {max(latencies):.1f} 秒｜超過 20 秒 {slow} 次")
        hours = Counter(r["time"].hour for r in converts)
        if hours:
            top = "、".join(f"{hour:02d} 點 {count} 次" for hour, count in sorted(hours.items(), key=lambda item: (-item[1], item[0]))[:3])
            lines.append(f"🕘 最忙時段：{top}")

        convert_usage = [u for u in usage if u.get("event") == "convert"]
        done = [u for u in convert_usage if u.get("ok")]
        if done:
            profiles = Counter(u.get("profile") for u in done)
            profile_text = "、".join(
                f"{PROFILES[key].label if key in PROFILES else key} {count}" for key, count in profiles.most_common()
            )
            lines.append(f"📐 版面：{profile_text}")
            locked = sum(1 for u in done if u.get("target_pages"))
            compacted = sum(1 for u in done if (u.get("compact_level") or 0) > 0)
            old_doc = sum(1 for u in convert_usage if u.get("ext") == ".doc")
            not_fit = sum(1 for u in done if u.get("fits") is False)
            not_fit_text = f"、放不進目標 {not_fit} 次" if not_fit else ""
            lines.append(f"🔒 頁數鎖定 {locked} 次（其中自動壓縮 {compacted} 次{not_fit_text}）｜舊版 .doc {old_doc} 次")
            busy = max((u.get("busy") or 0) for u in usage)
            lo_values = [u.get("lo_seconds") or 0 for u in done]
            warmed = [w.get("seconds") or 0 for w in warmups if w.get("warmed")]
            warm_text = f"｜開網頁先暖機 {len(warmed)} 次（一般 {_median(warmed):.1f} 秒）" if warmed else ""
            lines.append(f"🧮 同一台同時最多處理 {busy} 件｜轉檔程式一般 {_median(lo_values):.1f} 秒{warm_text}")
        failures = Counter(u.get("code") or "UNKNOWN" for u in usage if not u.get("ok"))
        if failures:
            lines.append("❌ 失敗原因：" + "、".join(f"{code} {count}" for code, count in failures.most_common()))
        if converts and len(convert_usage) < len(converts):
            lines.append(f"ℹ️ 詳細統計涵蓋 {len(convert_usage)}/{len(converts)} 次轉檔（統計紀錄 2026-12-01 17:36 起才開始）。")

    recovered_text = f"（另有自動重試救回 {recovered_errors} 次）" if recovered_errors else ""
    lines.append(f"🛡️ 被擋下的呼叫 {blocked} 次｜💬 老師回報 {feedback} 則｜⚠️ 網頁錯誤回報 {client_errors} 則{recovered_text}")
    per_day = Counter(parse_log_time(e.get("timestamp", "")).astimezone(TAIPEI_TZ).date() for e in history_entries
                      if str((e.get("httpRequest") or {}).get("referer", "")).startswith(SITE_ORIGIN + "/"))
    per_day[day] = len(convert_ok)
    trend = "｜".join(f"{(day - timedelta(days=i)).month}/{(day - timedelta(days=i)).day} {per_day.get(day - timedelta(days=i), 0)}" for i in range(6, -1, -1))
    lines.append(f"📈 近 7 天成功轉檔：{trend}")
    lines.append(f"🏷️ 版本：{load_app_version()}")
    return lines


def summary_caller_ok() -> bool:
    """只接受 Cloud Scheduler 以指定服務帳戶簽發、對象是本服務的 OIDC 權杖。"""
    expected_email = os.environ.get("SUMMARY_INVOKER_EMAIL", "").strip()
    audience = os.environ.get("SUMMARY_AUDIENCE", "").strip()
    auth = request.headers.get("Authorization", "")
    if not expected_email or not audience or not auth.startswith("Bearer "):
        return False
    if rate_limited(f"summary:{client_ip()}", 10, 600):
        return False
    body = urllib.parse.urlencode({"id_token": auth[7:].strip()}).encode("ascii")
    try:
        req = urllib.request.Request("https://oauth2.googleapis.com/tokeninfo", data=body, method="POST")
        with urllib.request.urlopen(req, timeout=5) as res:
            info = json.loads(res.read().decode("utf-8"))
    except Exception:
        return False
    return (
        info.get("aud") == audience
        and info.get("email") == expected_email
        and str(info.get("email_verified")).lower() == "true"
        and info.get("iss") in ("https://accounts.google.com", "accounts.google.com")
        and int(info.get("exp") or 0) > time.time()
    )


def is_dry_run(value) -> bool:
    """JSON 的 true、字串 "true"／"1"、數字 1 都算試跑（只看內容、不發送）。"""
    return str(value).strip().lower() in ("1", "true")


@app.post("/tasks/daily-summary")
def daily_summary_task():
    if not summary_caller_ok():
        return error_response("未授權。", 403, "FORBIDDEN")
    data = request.get_json(silent=True) or {}
    raw_date = str(data.get("date") or request.args.get("date") or "").strip()
    try:
        day = datetime.strptime(raw_date, "%Y-%m-%d").date() if raw_date else (datetime.now(TAIPEI_TZ) - timedelta(days=1)).date()
    except ValueError:
        return error_response("date 格式要是 YYYY-MM-DD。", 400, "INVALID_DATE")
    dry_run = is_dry_run(data.get("dry_run") or request.args.get("dry_run"))
    try:
        lines = build_daily_summary(day)
    except Exception as exc:
        notify_server_error("每日使用摘要產生失敗", "DAILY_SUMMARY_FAILED", exc)
        return error_response("每日摘要產生失敗。", 500, "DAILY_SUMMARY_FAILED")
    sent = False if dry_run else send_google_chat(lines)
    return jsonify({"ok": True, "date": day.isoformat(), "sent": sent, "text": "\n".join(lines)})


# ===== 三小時匿名後端摘要（給無法登入 Cloud Console 的巡檢用；沒有排程呼叫就不會執行）=====
#
# 和每日摘要共用服務帳戶、授權檢查與 Google Chat webhook。輸出只由「數字、固定清單裡的代碼、修訂版本名稱」組成，
# 不讀也不轉送 IP、檔名、錯誤原文；不在清單裡的代碼一律顯示 OTHER。

WINDOW_HOURS = 3
# 區間結束後至少等這麼久才統計：最長的請求 240 秒，加上紀錄約 1 分鐘才查得到。
WINDOW_SETTLE = timedelta(minutes=5)
# 統計紀錄在轉檔「做完」才寫，跨過區間尾巴的要往後多撈一點，再用「完成時間－耗時」放回開始的那一段。
WINDOW_LATE_MARGIN = timedelta(minutes=10)
# Cloud Logging 預設只留 30 天，太舊的區間查起來會像「沒有資料」，直接拒絕。
WINDOW_MAX_AGE = timedelta(days=29)
WINDOW_QUERY_RETRY_SECONDS = 2
WINDOW_LEDGER_EVENT = "window_summary"
WINDOW_ERROR_CODES = {
    "ANALYZE_FAILED", "CONVERT_FAILED", "generated_docx_unreadable", "converter_timeout", "page_check_failed", "pdf_export_failed",
}
WINDOW_CLIENT_ERRORS = {
    "network": "網頁連不上伺服器", "timeout": "網頁等待逾時", "server": "網頁收到異常回應", "script": "網頁程式錯誤", "file": "網頁讀不到檔案",
}
# 寫進送出紀錄、下一段用來比對「有沒有遲到日誌」的數字。
WINDOW_COMPARE = {"attempts": "轉檔嘗試", "success": "成功", "failed": "失敗", "word_only": "缺 PDF", "4xx": "4xx", "5xx": "5xx"}
_WINDOW_LOCK = threading.Lock()
_WINDOW_SENT: set[str] = set()
_WINDOW_FAILURE_NOTICED: set[str] = set()


def window_id(start: datetime) -> str:
    return f"EXAM3H-{start.astimezone(TAIPEI_TZ):%Y%m%d-%H}"


def latest_closed_window(base: datetime) -> datetime:
    """base 當下已經結束、紀錄也到齊的最近一個三小時區間（回傳台北時間的起點）。"""
    settled = (base - WINDOW_SETTLE).astimezone(TAIPEI_TZ)
    end = settled.replace(hour=settled.hour // WINDOW_HOURS * WINDOW_HOURS, minute=0, second=0, microsecond=0)
    return end - timedelta(hours=WINDOW_HOURS)


def _as_float(value) -> float:
    try:
        return float(value or 0)
    except (TypeError, ValueError):
        return 0.0


def collect_window_stats(entries: list[dict], start: datetime) -> dict:
    """把原始紀錄變成只有數字與固定代碼的統計；離開這個函式之後就沒有任何個資。"""
    end = start + timedelta(hours=WINDOW_HOURS)
    traffic = {
        name: {"attempts": 0, "success": 0, "analyze": 0, "http": Counter(), "logged_ok": 0, "word_only": 0, "errors": Counter()}
        for name in ("site", "synthetic")
    }
    warmup = Counter()
    revisions = Counter()
    blocked = 0
    has_data = False
    seen = set()
    for entry in entries:
        # Cloud Logging 以「時間＋insertId」認定重複。
        key = (entry.get("timestamp"), entry.get("insertId"))
        if key[1]:
            if key in seen:
                continue
            seen.add(key)
        when = parse_log_time(entry.get("timestamp", ""))
        http = entry.get("httpRequest")
        payload = entry.get("jsonPayload")
        if http:
            path = urllib.parse.urlsplit(http.get("requestUrl", "")).path
            if http.get("requestMethod") != "POST" or not path.startswith("/api/") or not start <= when < end:
                continue
            has_data = True
            revision = str(((entry.get("resource") or {}).get("labels") or {}).get("revision_name") or "")
            if re.fullmatch(r"[a-z][a-z0-9-]{0,62}", revision):
                revisions[revision] += 1
            status = int(http.get("status") or 0)
            if status == 403:
                blocked += 1
                continue
            if path == "/api/warmup":
                warmup["calls"] += 1
                warmup["http_errors"] += status >= 400
                continue
            from_site = str(http.get("referer", "")).startswith(SITE_ORIGIN + "/")
            automated = bool(AUTOMATED_UA.search(str(http.get("userAgent", ""))))
            group = traffic["site" if from_site and not automated else "synthetic"]
            if status >= 400:
                group["http"][status] += 1
            if path == "/api/convert":
                group["attempts"] += 1
                group["success"] += status == 200
            elif path == "/api/analyze":
                group["analyze"] += 1
        elif isinstance(payload, dict):
            event = payload.get("event")
            if event in ("analyze", "convert"):
                when -= timedelta(seconds=min(300.0, max(0.0, _as_float(payload.get("elapsed")))))
            if not start <= when < end:
                continue
            has_data = has_data or event in ("analyze", "convert", "client_error", "warmup")
            if event == "warmup":
                warmup["warmed" if payload.get("warmed") else "failed" if payload.get("reason") == "failed" else "skipped"] += 1
                continue
            group = traffic["site" if payload.get("from_site") and not payload.get("automated") else "synthetic"]
            if event == "client_error" and not payload.get("recovered"):
                group["errors"][WINDOW_CLIENT_ERRORS.get(payload.get("kind"), "OTHER")] += 1
            elif event in ("analyze", "convert") and not payload.get("ok"):
                code = payload.get("code")
                group["errors"][code if code in WINDOW_ERROR_CODES else "OTHER"] += 1
            elif event == "convert":
                group["logged_ok"] += 1
                if payload.get("pdf_error") or _as_float(payload.get("warnings")) > 0 or payload.get("pdf_kb") is None:
                    group["word_only"] += 1
                    code = payload.get("pdf_error")
                    group["errors"][code if code in WINDOW_ERROR_CODES else "OTHER"] += 1
    for group in traffic.values():
        group["failed"] = group["attempts"] - group["success"]
        group["4xx"] = sum(n for status, n in group["http"].items() if status < 500)
        group["5xx"] = sum(n for status, n in group["http"].items() if status >= 500)
        # 只有統計紀錄能證明 PDF 真的有產出；回應 200 卻沒對到統計的，不能算齊全。
        group["complete"] = max(0, min(group["success"], group["logged_ok"]) - group["word_only"])
        group["unknown"] = max(0, group["success"] - group["logged_ok"])
    return {**traffic, "warmup": warmup, "revisions": revisions, "blocked": blocked, "has_data": has_data}


def _status_text(group: dict, low: int, high: int) -> str:
    codes = "、".join(f"{status}×{count}" for status, count in sorted(group["http"].items()) if low <= status < high)
    return f"（{codes}）" if codes else ""


def _counter_text(counter: Counter, limit: int = 5) -> str:
    return "、".join(f"{name}×{count}" for name, count in sorted(counter.items(), key=lambda item: (-item[1], item[0]))[:limit])


def window_header(start: datetime, status: str) -> list[str]:
    start = start.astimezone(TAIPEI_TZ)
    end = start + timedelta(hours=WINDOW_HOURS)
    return [
        "🕒 三小時後端摘要｜考卷格式自動校正系統",
        f"🆔 {window_id(start)}（同一識別碼重複出現時，以最後一則為準）",
        f"📅 區間：{start:%Y-%m-%d %H:%M}–{end.hour or 24:02d}:00（台北，含起點不含終點）",
        f"🔎 狀態：{status}",
        f"⏲️ 查核完成：{taipei_now()}（台北）",
    ]


def format_window_summary(start: datetime, stats: dict, previous: dict, previous_sent: dict | None) -> list[str]:
    lines = window_header(
        start, "OK｜查詢成功，有資料" if stats["has_data"] else "NO_DATA｜查詢成功，這段時間沒有任何 API 呼叫（不是查詢失敗）"
    )
    for name, title in (("site", "🌐 正式網站"), ("synthetic", "🧪 合成測試")):
        group = stats[name]
        lines.append(f"{title}｜轉檔嘗試 {group['attempts']} 次：成功 {group['success']}、失敗 {group['failed']}｜分析 {group['analyze']} 次")
        if name == "synthetic" and not (group["attempts"] or group["analyze"] or group["http"] or group["errors"] or group["logged_ok"]):
            continue
        lines.append(f"📄 成功內容：Word＋PDF 齊全 {group['complete']}、僅 Word／缺 PDF {group['word_only']}、無法確認 {group['unknown']}")
        lines.append(
            f"🚦 HTTP：4xx {group['4xx']} 次{_status_text(group, 400, 500)}｜5xx {group['5xx']} 次{_status_text(group, 500, 600)}"
        )
        lines.append(f"❌ 主要錯誤：{_counter_text(group['errors']) or '無'}")
    warmup = stats["warmup"]
    http_errors = f"、HTTP 異常 {warmup['http_errors']}" if warmup["http_errors"] else ""
    lines.append(f"🔥 暖機｜呼叫 {warmup['calls']} 次：實際暖機 {warmup['warmed']}、略過 {warmup['skipped']}、失敗 {warmup['failed']}{http_errors}")
    lines.append(f"⛔ 被擋下（403）｜{stats['blocked']} 次")
    revisions = "、".join(f"{name}（{count} 筆）" for name, count in stats["revisions"].most_common(4))
    lines.append(f"🏷️ 實際處理的 revision：{revisions or '無法核實（這段沒有請求）'}")

    if previous_sent is None:
        site = previous["site"]
        lines.append(
            f"⚠️ 上一段（{window_id(start - timedelta(hours=WINDOW_HOURS))}）查不到送出紀錄，補充正式網站數字："
            f"嘗試 {site['attempts']}、成功 {site['success']}、失敗 {site['failed']}、缺 PDF {site['word_only']}、4xx {site['4xx']}、5xx {site['5xx']}"
        )
    else:
        changes = [
            f"{label} {int(_as_float(previous_sent[key]))}→{previous['site'][key]}"
            for key, label in WINDOW_COMPARE.items()
            if key in previous_sent and int(_as_float(previous_sent[key])) != previous["site"][key]
        ]
        if changes:
            lines.append(f"🔁 上一段更正（{window_id(start - timedelta(hours=WINDOW_HOURS))}）：" + "、".join(changes))
    lines.append("ℹ️ HTTP 200 只代表回應已送出，不代表文件內容或排版正確")
    return lines


def _query_failure_label(exc: Exception) -> str:
    # 只回報分類，不帶錯誤原文（可能含網址或內部資訊）。
    if isinstance(exc, LogQueryIncomplete):
        return "紀錄太多沒讀完"
    if isinstance(exc, urllib.error.HTTPError):
        return f"HTTP {int(exc.code)}"
    if isinstance(exc, OSError):
        return "連線失敗或逾時"
    return "未預期錯誤"


def _query_window_logs(start: datetime, now: datetime, fetch) -> tuple[list[dict], dict[str, dict]]:
    """回傳（上一段＋這一段的紀錄, 已送出的摘要）；瞬間斷線先重試一次再放棄。"""
    span = timedelta(hours=WINDOW_HOURS)
    for attempt in range(2):
        try:
            entries = fetch(
                _log_window(start - span, start + span + WINDOW_LATE_MARGIN)
                + ' AND (httpRequest.requestUrl:"/api/" OR jsonPayload.event:*)'
            )
            ledger = fetch(_log_window(start, now + timedelta(minutes=1)) + f' AND jsonPayload.event="{WINDOW_LEDGER_EVENT}"')
            break
        except Exception:
            if attempt:
                raise
            time.sleep(WINDOW_QUERY_RETRY_SECONDS)
    sent = {}
    for entry in ledger:
        payload = entry.get("jsonPayload") or {}
        if payload.get("window_id"):
            sent[payload["window_id"]] = payload.get("counts") or {}
    return entries, sent


def run_window_summary(start: datetime, now: datetime, dry_run: bool = False, fetch=None) -> tuple[dict, int]:
    """產生並送出一段摘要。回傳非 2xx 代表請排程重試；同一段已送過就不再送。"""
    fetch = fetch or (lambda filter_text: fetch_log_entries(filter_text, strict=True))
    wid = window_id(start)
    with _WINDOW_LOCK:
        if not dry_run and wid in _WINDOW_SENT:
            return {"ok": True, "window_id": wid, "status": "ALREADY_SENT", "sent": False, "duplicate": True}, 200
        try:
            entries, sent_windows = _query_window_logs(start, now, fetch)
            stats = collect_window_stats(entries, start)
            previous_start = start - timedelta(hours=WINDOW_HOURS)
            previous = collect_window_stats(entries, previous_start)
            lines = format_window_summary(start, stats, previous, sent_windows.get(window_id(previous_start)))
        except Exception as exc:
            label = _query_failure_label(exc)
            app.logger.error("WINDOW_SUMMARY_FAILED %s %s %s", wid, type(exc).__name__, label)
            if not dry_run and wid not in _WINDOW_FAILURE_NOTICED:
                notice = window_header(start, f"QUERY_FAILED｜查詢失敗（{label}），這段的成果未知，不可當成沒有資料")
                if send_google_chat(notice + ["🔁 之後若重試成功，會用同一識別碼補送"]):
                    _WINDOW_FAILURE_NOTICED.add(wid)
            return {"ok": False, "window_id": wid, "status": "QUERY_FAILED", "sent": False, "error": label}, 503
        body = {"ok": True, "window_id": wid, "status": "OK" if stats["has_data"] else "NO_DATA", "sent": False, "duplicate": False,
                "text": "\n".join(lines)}
        if dry_run:
            return body, 200
        if wid in sent_windows:
            _WINDOW_SENT.add(wid)
            return {**body, "status": "ALREADY_SENT", "duplicate": True}, 200
        if not send_google_chat(lines):
            return {**body, "ok": False, "error": "Google Chat 沒有確認收到"}, 502
        _WINDOW_SENT.add(wid)
        # 送出紀錄：換機器時靠它認出已送過，下一段也靠它比對遲到日誌。
        write_log_line({"severity": "INFO", "message": f"window summary sent {wid}", "event": WINDOW_LEDGER_EVENT, "window_id": wid,
                          "counts": {key: stats["site"][key] for key in WINDOW_COMPARE}})
        return {**body, "sent": True}, 200


def _scheduled_time(now: datetime) -> datetime:
    """排程原定時間在重試時不會變，用它決定區間，晚到的重試才不會跳到下一段。"""
    try:
        planned = datetime.fromisoformat(request.headers.get("X-CloudScheduler-ScheduleTime", "").replace("Z", "+00:00"))
        if planned.tzinfo and timedelta(0) <= now - planned <= timedelta(days=1):
            return planned
    except ValueError:
        pass
    return now


@app.post("/tasks/window-summary")
def window_summary_task():
    if not summary_caller_ok():
        return error_response("未授權。", 403, "FORBIDDEN")
    data = request.get_json(silent=True)
    data = data if isinstance(data, dict) else {}
    now = datetime.now(TAIPEI_TZ)
    raw = str(data.get("window") or "").strip()
    if raw:
        try:
            start = datetime.strptime(raw, "%Y-%m-%dT%H").replace(tzinfo=TAIPEI_TZ)
        except ValueError:
            start = None
        if start is None or start.hour % WINDOW_HOURS or start > latest_closed_window(now) or now - start > WINDOW_MAX_AGE:
            return error_response("window 要是 29 天內、已結束 5 分鐘以上的三小時起點，例如 2026-12-30T03。", 400, "INVALID_WINDOW")
    else:
        start = latest_closed_window(_scheduled_time(now))
    body, status = run_window_summary(start, now, dry_run=is_dry_run(data.get("dry_run")))
    return jsonify(body), status


@app.errorhandler(413)
def too_large(_error):
    return error_response("檔案超過 25MB 上限，請先壓縮圖片或分成兩份後再上傳。", 413, "FILE_TOO_LARGE")


@app.errorhandler(Exception)
def unexpected_error(exc):
    if isinstance(exc, HTTPException):
        return exc
    notify_server_error("伺服器未預期錯誤", "UNEXPECTED_ERROR", exc, file=request.files.get("file") if request.files else None)
    return error_response("系統發生未預期的錯誤，我們已收到通知，請稍後再試。", 500, "UNEXPECTED_ERROR")


if __name__ == "__main__":
    ensure_work_dirs()
    port = int(os.environ.get("PORT", "5127"))
    debug = os.environ.get("FLASK_DEBUG", "1") == "1"
    app.run(host="0.0.0.0", port=port, debug=debug)
