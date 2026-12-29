// LINE／Threads／臉書等 App 內建瀏覽器的跳轉與提示，放在 index.html <head> 最前面處理。

// 記錄畫面最後一次切到背景的時間：iPhone 切 App 或鎖螢幕時，進行中的上傳會被系統中斷。
let lastHiddenAt = document.visibilityState === "hidden" ? Date.now() : 0;
document.addEventListener("visibilitychange", () => {
  if (document.visibilityState === "hidden") lastHiddenAt = Date.now();
});

const form = document.querySelector("#convertForm");
const fileInput = document.querySelector("#fileInput");
const fileLabel = document.querySelector("#fileLabel");
const dropzone = document.querySelector(".dropzone");
const statusBox = document.querySelector("#status");
const preview = document.querySelector("#preview");
const downloadLink = document.querySelector("#downloadLink");
const pdfLink = document.querySelector("#pdfLink");
const pdfPreview = document.querySelector("#pdfPreview");
const pageBadge = document.querySelector("#pageBadge");
const report = document.querySelector("#report");
const analyzeBtn = document.querySelector("#analyzeBtn");
const convertBtn = document.querySelector("#convertBtn");
const clearBtn = document.querySelector("#clearBtn");
const systemHeaderDetails = document.querySelector("#systemHeaderDetails");
const staleNotice = document.querySelector("#staleNotice");
const pageChips = [...document.querySelectorAll(".pages-chip")];
const API_BASE = (window.EXAM_FORMAT_API_BASE || "").replace(/\/$/, "");
const REQUEST_TIMEOUT_MS = 240000;
const MAX_UPLOAD_BYTES = 25 * 1024 * 1024;
const STORAGE_KEY = "examFormat.fields.v1";
const REMEMBERED_FIELDS = ["school", "exam_name", "subject", "teacher", "grade", "class_name", "duration", "target_pages", "profile", "header_mode"];
const RADIO_FIELDS = ["profile", "header_mode"];

let pageGallery = document.querySelector("#pageGallery");
if (!pageGallery && pdfPreview) {
  pageGallery = document.createElement("div");
  pageGallery.id = "pageGallery";
  pageGallery.className = "page-gallery";
  pageGallery.hidden = true;
  pdfPreview.insertAdjacentElement("afterend", pageGallery);
}

// 頁數放不進目標時，在頁數提示下方給一個「改成 N 頁重新轉換」的按鈕。
let pageFix = document.querySelector("#pageFix");
if (!pageFix && pageBadge) {
  pageFix = document.createElement("div");
  pageFix.id = "pageFix";
  pageFix.className = "page-fix";
  pageFix.hidden = true;
  pageBadge.insertAdjacentElement("afterend", pageFix);
}

// 檔案在選好之後被改過或移走時，在狀態下方給「重新選擇」與「用選檔時的內容繼續」兩個按鈕。
let fileChoice = document.querySelector("#fileChoice");
if (!fileChoice && statusBox) {
  fileChoice = document.createElement("div");
  fileChoice.id = "fileChoice";
  fileChoice.className = "page-fix";
  fileChoice.hidden = true;
  statusBox.insertAdjacentElement("afterend", fileChoice);
}

let objectUrls = [];
let lastJobId = "";
let busy = false;
let lastConvertedSnapshot = null;

function scrollToStatusIfNeeded() {
  const target = statusBox?.closest?.(".status-panel") || statusBox;
  if (!target || typeof target.scrollIntoView !== "function") return;
  const rect = typeof target.getBoundingClientRect === "function" ? target.getBoundingClientRect() : null;
  const viewH = window.innerHeight || document.documentElement?.clientHeight || 0;
  if (rect && viewH > 0 && rect.top >= 0 && rect.top < viewH * 0.65) return;
  target.scrollIntoView({ behavior: "smooth", block: "start" });
}

function currentSettingsSnapshot() {
  const profileInput = form.querySelector?.('input[name="profile"]:checked');
  const headerInput = form.querySelector?.('input[name="header_mode"]:checked');
  const profile = profileInput?.value || "";
  const profileLabel = profileInput?.closest?.("label")?.querySelector?.("span")?.textContent || profile || "原設定";
  const headerMode = headerInput?.value || "auto";
  const targetPages = String(form.target_pages?.value || "").trim();
  const key = `${profile}|${headerMode}|${targetPages}`;
  const pagesLabel = targetPages ? `目標 ${targetPages} 頁` : "不限頁數";
  return { key, label: `${profileLabel}（${pagesLabel}）` };
}

function updateStaleNotice() {
  if (!staleNotice) return;
  if (busy || !lastConvertedSnapshot || downloadLink.hidden) {
    staleNotice.hidden = true;
    staleNotice.textContent = "";
    return;
  }
  const now = currentSettingsSnapshot();
  if (now.key !== lastConvertedSnapshot.key) {
    staleNotice.textContent = `⚠️ 您已更改版面、標題或頁數設定，下方仍是剛剛「${lastConvertedSnapshot.label}」的檔案，請再按一次「校正並輸出 Word」更新！`;
    staleNotice.hidden = false;
  } else {
    staleNotice.hidden = true;
    staleNotice.textContent = "";
  }
}

function syncPagePresets() {
  const value = String(form.target_pages?.value || "").trim();
  pageChips.forEach((chip) => {
    chip.setAttribute("aria-pressed", chip.dataset.pages === value ? "true" : "false");
  });
}

function syncHeaderDetails(explicitChange = false) {
  if (!systemHeaderDetails) return;
  const mode = form.querySelector?.('input[name="header_mode"]:checked')?.value || "auto";
  if (mode === "system") {
    systemHeaderDetails.open = true;
  } else if (explicitChange && mode === "keep") {
    systemHeaderDetails.open = false;
  }
}

function apiUrl(path) {
  if (!API_BASE) return path;
  return `${API_BASE}${path}`;
}

function assetUrl(path) {
  if (!path || !API_BASE || !path.startsWith("/")) return path;
  return `${API_BASE}${path}`;
}

function setStatus(message, mode = "idle") {
  statusBox.textContent = message;
  statusBox.className = `status ${mode}`;
}

function validInlineFile(file) {
  if (!file || typeof file.data !== "string" || !file.data || typeof file.name !== "string" || !file.name) return false;
  try { return atob(file.data).length > 0; } catch { return false; }
}

function conversionStatus(json) {
  const inline = validInlineFile(json?.files?.docx);
  const hasWord = inline || (typeof json?.download === "string" && json.download.trim().length > 0);
  const hasPdf = inline ? validInlineFile(json.files.pdf) : (typeof json?.pdf === "string" && json.pdf.trim().length > 0);
  const stats = json?.stats;
  const hasStats = Number.isFinite(stats?.paragraphs) && Number.isFinite(stats?.tables);
  if (!hasWord) return { message: "伺服器回應缺少可下載的 Word 檔，無法確認轉換結果。請重試。", mode: "error" };
  const statsText = hasStats ? `（段落 ${stats.paragraphs}、表格 ${stats.tables}）` : "";
  if (!hasPdf) {
    return {
      message: `已產出 Word 檔${statsText}，但無法產生 PDF，未能確認頁數。請先開啟 Word 檔檢查內容，確認可正常開啟後再列印。${hasStats ? "" : "伺服器未提供完整統計資料。"}${formatExpiry(json.expires_in_seconds)}`,
      mode: "warn",
    };
  }
  const pageText = json.pdf_pages ? `，PDF ${json.pdf_pages} 頁` : "";
  const compactText = json.compact_level ? `，已套用第 ${json.compact_level} 級壓縮` : "";
  const titleText = stats?.header === "kept" ? "已保留您原本的標題。" : "";
  if (!hasStats) return { message: `已收到 Word 與 PDF，但伺服器未提供完整統計資料，請檢查檔案內容。${formatExpiry(json.expires_in_seconds)}`, mode: "warn" };
  return { message: `轉換完成：段落 ${stats.paragraphs}、表格 ${stats.tables}${pageText}${compactText}。${titleText}${formatExpiry(json.expires_in_seconds)}`, mode: "ok" };
}

function setBusy(isBusy) {
  busy = isBusy;
  [analyzeBtn, convertBtn, clearBtn].forEach((button) => {
    if (button) button.disabled = isBusy;
  });
  form.setAttribute("aria-busy", isBusy ? "true" : "false");
}

// 等待時每秒更新秒數，讓老師知道系統還在處理、沒有當掉。
function startProgress(message, hint) {
  const started = Date.now();
  const render = () => {
    const seconds = Math.floor((Date.now() - started) / 1000);
    setStatus(`${message}已等待 ${seconds} 秒${hint ? `（${hint}）` : ""}`, "busy");
  };
  render();
  const timer = setInterval(render, 1000);
  return () => clearInterval(timer);
}

function currentFormData() {
  const data = new FormData(form);
  if (fileInput.files[0]) data.set("file", fileInput.files[0]);
  return data;
}

const FILE_UNREADABLE_MESSAGE = "讀不到剛剛選的檔案，所以還沒有上傳。請再選一次檔案（選好之後又在 Word 存過檔，也要重新選）；若仍失敗，請先把 Word 檔下載到這台手機或電腦，再從「下載」資料夾選取。";

const FILE_MISSING_MESSAGE = "找不到剛剛選的檔案，可能改了檔名、換了資料夾或已刪除，所以還沒有上傳。請重新選擇檔案。";

// 瀏覽器規定：選好檔案後，只要檔案又被存過（例如回 Word 改一下再存檔），原本選的那一份就不准再讀。
// 1. 電腦版 Chrome／Edge 有「檔案把手」，每次按下按鈕都重新讀硬碟上最新的內容，不用重選。
// 2. 其他瀏覽器在選檔當下先留一份在記憶體，之後讀不到時讓老師決定要重選，還是用選檔時的內容。
let pickedHandle = null;
let pickedCopy = null;
let selectionId = 0;
let newerSave = false;

async function readWholeFile(file) {
  const content = await file.arrayBuffer();
  if (content.byteLength !== file.size) throw new Error(`size mismatch ${content.byteLength}/${file.size}`);
  return new File([content], file.name, { type: file.type, lastModified: file.lastModified });
}

async function readLatestFile() {
  if (!pickedHandle) return readWholeFile(fileInput.files[0]);
  let lastError;
  // Word 存檔的那一瞬間會暫時讀不到或是空的，隔一下再試。
  for (const delay of [0, 400, 1200]) {
    if (delay) await new Promise((resolve) => setTimeout(resolve, delay));
    try {
      const file = await readWholeFile(await pickedHandle.getFile());
      if (file.size) return file;
      lastError = new Error("empty file");
    } catch (error) {
      lastError = error;
    }
  }
  throw lastError;
}

function unreadableError(error, elapsedMs) {
  const wrapped = new Error(error.name === "NotFoundError" ? FILE_MISSING_MESSAGE : FILE_UNREADABLE_MESSAGE);
  wrapped.kind = "file";
  wrapped.raw = `${error.name || "Error"}: ${error.message || ""}`.slice(0, 200);
  wrapped.elapsedMs = elapsedMs;
  wrapped.online = navigator.onLine;
  return wrapped;
}

// 上傳前先把整份讀進記憶體；讀不到就明講是檔案的問題，不要看起來像連不上伺服器。
async function readUploadData() {
  const data = currentFormData();
  const startedAt = Date.now();
  newerSave = false;
  try {
    const file = await readLatestFile();
    newerSave = Boolean(pickedHandle && pickedCopy && pickedCopy.file.lastModified !== file.lastModified);
    // 讀到 Word 新存好的內容時同步更新備份，避免下次換版面又重複提示，也確保備份不是舊檔。
    if (pickedHandle && (!pickedCopy || newerSave)) {
      pickedCopy = { file, at: new Date() };
    }
    data.set("file", file);
  } catch (error) {
    throw unreadableError(error, Date.now() - startedAt);
  }
  return data;
}

async function keepCopy(file) {
  const id = selectionId;
  try {
    const copy = await readWholeFile(file);
    if (id === selectionId) pickedCopy = { file: copy, at: new Date() };
  } catch (error) {
    // 選檔當下就讀不到：立刻請老師重選，不要等到按下轉換才發現。
    if (id === selectionId && !busy) showUnreadable(unreadableError(error, 0), "select");
  }
}

// 清掉讀不到的檔案，老師再選同一個檔案時瀏覽器才會重新讀取。
function forgetUnreadableFile() {
  fileInput.value = "";
  pickedHandle = null;
  fileLabel.textContent = "請重新選擇考卷 Word 檔";
}

function hideFileChoice() {
  if (!fileChoice) return;
  fileChoice.hidden = true;
  fileChoice.innerHTML = "";
}

function showUnreadable(error, action, retry) {
  setStatus(`${error.message}${HELP_HINT}`, "error");
  if (typeof scrollToStatusIfNeeded === "function") scrollToStatusIfNeeded();
  reportFailure(action, { error });
  forgetUnreadableFile();
  hideFileChoice();
  if (!fileChoice || !retry || !pickedCopy) return;
  const copy = pickedCopy;
  const time = copy.at.toLocaleTimeString("zh-TW", { hour: "2-digit", minute: "2-digit", hour12: false });
  const note = document.createElement("p");
  note.textContent = `選好檔案之後有在 Word 改過、存過檔，請按「重新選擇檔案」；沒有改過的話，可以直接用 ${time} 選檔時的內容繼續。`;
  const again = document.createElement("button");
  again.type = "button";
  again.className = "primary";
  again.textContent = "重新選擇檔案";
  again.addEventListener("click", () => fileInput.click());
  const useCopy = document.createElement("button");
  useCopy.type = "button";
  useCopy.className = "secondary";
  useCopy.textContent = `用 ${time} 選檔時的內容繼續`;
  useCopy.addEventListener("click", () => {
    if (busy) return;
    setInputFile(copy.file);
    fileLabel.textContent = copy.file.name;
    hideFileChoice();
    retry();
  });
  fileChoice.append(note, again, useCopy);
  fileChoice.hidden = false;
}

async function fetchWithTimeout(url, options = {}) {
  const controller = new AbortController();
  const timeout = setTimeout(() => controller.abort(), REQUEST_TIMEOUT_MS);
  const startedAt = Date.now();
  try {
    return await fetch(url, { ...options, signal: controller.signal });
  } catch (error) {
    const elapsedMs = Date.now() - startedAt;
    const pageState = document.visibilityState === "hidden"
      ? "hidden"
      : (lastHiddenAt >= startedAt ? "went-hidden" : "visible");
    const online = navigator.onLine;
    const isTimeout = error.name === "AbortError";
    const wrapped = isTimeout
      ? new Error("線上轉換等待逾時。檔案可能太大或圖片太多，請稍後再試，或先壓縮圖片後重新上傳。")
      : new Error(networkErrorMessage({ elapsedMs, pageState, online }));
    wrapped.kind = isTimeout ? "timeout" : "network";
    // 給開發者看的細節：瀏覽器原始錯誤、按下後幾毫秒失敗、畫面有沒有被切到背景、手機是否顯示有網路。
    wrapped.raw = `${error.name || "Error"}: ${error.message || ""}`.slice(0, 200);
    wrapped.elapsedMs = elapsedMs;
    wrapped.pageState = pageState;
    wrapped.online = online;
    throw wrapped;
  } finally {
    clearTimeout(timeout);
  }
}

function networkErrorMessage({ elapsedMs, pageState, online }) {
  if (online === false) {
    return "目前裝置沒有網路連線，請確認 Wi-Fi 或行動網路後再試一次。";
  }
  if (pageState === "hidden" || pageState === "went-hidden") {
    return "轉檔途中畫面切到背景或休眠，連線被中斷。請停留在這個頁面再按一次即可。";
  }
  if (typeof elapsedMs === "number" && elapsedMs < 3000 && online === true) {
    return "送出檔案時連線被瀏覽器中斷，請重新選取一次檔案或稍候幾秒再試（若剛切換 Wi-Fi／行動網路，重整頁面通常就會恢復）。";
  }
  return "連不上轉換伺服器，請確認網路連線後再試一次。";
}

async function readJsonResponse(res) {
  try {
    return await res.json();
  } catch (error) {
    // 留下解析失敗的原因（例如回應被截斷），回報時一起送給開發者。
    const parseError = `${error.name || "Error"}: ${error.message || ""}`.slice(0, 120);
    if (res.status === 413) return { error: "檔案超過 25MB 上限，請先壓縮圖片或分成兩份後再上傳。", _parseError: parseError };
    return { error: "伺服器回應格式不正確，請稍後再試。", _parseError: parseError };
  }
}

// 伺服器已經做完、結果卻在傳回來的路上斷掉（回應不完整）時，自動再送一次，老師不用自己重按。
async function sendAndRead(path, body, onRetry = () => {}) {
  const send = async () => {
    const res = await fetchWithTimeout(apiUrl(path), { method: "POST", body });
    return { res, json: await readJsonResponse(res) };
  };
  const first = await send();
  if (!first.res.ok || !first.json?._parseError) return first;
  onRetry();
  const second = await send();
  if (second.res.ok && !second.json?._parseError) {
    window.ExamFeedback?.reportRecovered?.({
      action: path.split("/").pop(), message: "回應不完整，自動重試後成功",
      status: first.res.status, raw: describeResponse(first.res, first.json),
    });
  }
  return second;
}

const HELP_HINT = "若一直失敗，可按右下角「💬 回報問題」告訴我們。";

// 描述伺服器回應長什麼樣子（狀態、大小、有哪些欄位、Word 資料多長），不含檔名與考卷內容。
function describeResponse(res, json) {
  const parts = [`HTTP ${res?.status ?? "?"}`];
  const type = res?.headers?.get?.("Content-Type");
  const length = res?.headers?.get?.("Content-Length");
  if (type) parts.push(`type=${type.split(";")[0]}`);
  if (length) parts.push(`len=${length}`);
  if (!json || typeof json !== "object") {
    parts.push(`json=${json === null ? "null" : typeof json}`);
  } else {
    if (json._parseError) parts.push(`parse=${json._parseError}`);
    const keys = Object.keys(json).filter((key) => key !== "_parseError");
    parts.push(`keys=${keys.slice(0, 12).join(",") || "(none)"}`);
    if (json.files && typeof json.files === "object") {
      const docx = json.files.docx;
      const size = (file) => (typeof file?.data === "string" ? file.data.length : typeof file?.data);
      parts.push(`files=${Object.keys(json.files).join(",") || "(none)"}`);
      parts.push(`docx=${docx ? size(docx) : "missing"}`);
      if (json.files.pdf) parts.push(`pdf=${size(json.files.pdf)}`);
    }
  }
  return parts.join(" ").slice(0, 200);
}

// 失敗時通知開發者：後端已自己通知的錯誤只記錄；連不上、逾時、閘道錯誤等後端看不到的，由網頁回報。
function reportFailure(action, { error, res, json, message } = {}) {
  const feedback = window.ExamFeedback;
  if (!feedback) return;
  const file = fileInput.files[0]?.name || "";
  if (error) {
    feedback.reportError({
      kind: error.kind || "network", action, message: error.message, file,
      raw: error.raw, elapsedMs: error.elapsedMs, pageState: error.pageState, online: error.online,
    });
  } else if (res && !json?.code) {
    feedback.reportError({
      kind: "server", action, message: message || json?.error || "伺服器回應異常", status: res.status, file,
      raw: describeResponse(res, json),
    });
  } else {
    feedback.recordError(`${json?.error || ""} ${(json?.details || []).join(" ")}`.trim());
  }
}

function formatExpiry(seconds) {
  if (!seconds) return "";
  const minutes = Math.round(seconds / 60);
  return `下載連結約 ${minutes} 分鐘內有效。`;
}

// ---------- 學年度自動帶入與欄位記憶 ----------

function rocNumberToChinese(n) {
  const digits = "零一二三四五六七八九";
  if (n < 100 || n > 199) return String(n);
  const tens = Math.floor((n % 100) / 10);
  const ones = n % 10;
  let text = "一百";
  if (tens === 0) {
    if (ones) text += `零${digits[ones]}`;
  } else {
    text += `${digits[tens]}十`;
    if (ones) text += digits[ones];
  }
  return text;
}

function currentSemesterText(date = new Date()) {
  const year = date.getFullYear();
  const month = date.getMonth() + 1;
  // 8 月起為新學年上學期；1 月仍屬上學期；2～7 月為下學期。
  const rocYear = month >= 8 ? year - 1911 : year - 1912;
  const term = month >= 8 || month === 1 ? "上學期" : "下學期";
  return `${rocNumberToChinese(rocYear)}學年度${term}`;
}

function restoreFields() {
  if (form.semester) form.semester.value = currentSemesterText();
  let saved = {};
  try {
    saved = JSON.parse(localStorage.getItem(STORAGE_KEY) || "{}");
  } catch {
    saved = {};
  }
  REMEMBERED_FIELDS.forEach((name) => {
    if (!(name in saved)) return;
    if (RADIO_FIELDS.includes(name)) {
      const radio = form.querySelector(`input[name="${name}"][value="${CSS.escape(saved[name])}"]`);
      if (radio) radio.checked = true;
      return;
    }
    if (form[name]) form[name].value = saved[name];
  });
}

function saveFields() {
  const data = {};
  REMEMBERED_FIELDS.forEach((name) => {
    if (RADIO_FIELDS.includes(name)) {
      const checked = form.querySelector(`input[name="${name}"]:checked`);
      if (checked) data[name] = checked.value;
      return;
    }
    if (form[name]) data[name] = form[name].value;
  });
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(data));
  } catch {
    // 無痕模式等情況無法儲存，不影響轉換。
  }
}

restoreFields();
syncPagePresets();
syncHeaderDetails(false);
pageChips.forEach((chip) => {
  chip.addEventListener("click", () => {
    if (form.target_pages) form.target_pages.value = chip.dataset.pages || "";
    syncPagePresets();
    saveFields();
    updateStaleNotice();
  });
});
form.addEventListener("input", (event) => {
  if (event.target !== fileInput) {
    if (event.target === form.target_pages) syncPagePresets();
    saveFields();
    updateStaleNotice();
  }
});
form.addEventListener("change", (event) => {
  if (event.target !== fileInput) {
    if (event.target.name === "header_mode") syncHeaderDetails(true);
    if (event.target === form.target_pages) syncPagePresets();
    saveFields();
    updateStaleNotice();
  }
});

// ---------- 選檔與拖曳 ----------

function validateFile(file) {
  if (!file) return "請先選擇 Word 檔。";
  if (!/\.docx?$/i.test(file.name)) return "只支援 .docx 或 .doc 檔，請在 Word 另存新檔後再上傳。";
  if (file.size > MAX_UPLOAD_BYTES) return `檔案約 ${(file.size / 1024 / 1024).toFixed(1)}MB，超過 25MB 上限，請先壓縮圖片或分成兩份。`;
  return "";
}

// ---------- 暖機 ----------
// 伺服器閒置一陣子後，第一次轉檔要多等 6～7 秒。改成「選好有效 Word 檔」才在背景叫醒它，
// 避免只逛網頁的訪客（例如 Threads 導流）或無效檔案白白觸發暖機；
// 伺服器自己也會判斷「最近剛熱過」就立刻回應，不會重複做。失敗也不影響使用，不顯示任何訊息。
const WARMUP_INTERVAL_MS = 5 * 60 * 1000;
let lastWarmupAt = 0;

function warmUpServer() {
  if (Date.now() - lastWarmupAt < WARMUP_INTERVAL_MS) return;
  if (!API_BASE && !/^(localhost|127\.0\.0\.1)$/.test(location.hostname)) return;
  lastWarmupAt = Date.now();
  fetch(apiUrl("/api/warmup"), { method: "POST", keepalive: false }).catch(() => {});
}

function onFileSelected() {
  const file = fileInput.files[0];
  selectionId += 1;
  pickedCopy = null;
  fileLabel.textContent = file ? file.name : "拖曳或選擇考卷 Word 檔";
  resetResult();
  const problem = file ? validateFile(file) : "";
  if (problem) {
    setStatus(problem, "error");
  } else {
    if (file) {
      warmUpServer();
      keepCopy(file);
    }
    setStatus(file ? "已選擇檔案，可以分析或直接轉換" : "尚未選擇檔案");
  }
}

fileInput.addEventListener("change", () => {
  pickedHandle = null;
  onFileSelected();
});

// 電腦版 Chrome／Edge 改用新式選檔視窗：拿得到檔案把手，之後在 Word 再存檔也不用重選。
// 手機與其他瀏覽器照舊用原本的選檔視窗。
const IS_MOBILE = /Android|iPhone|iPad|iPod/i.test(navigator.userAgent)
  || (/Macintosh/.test(navigator.userAgent) && navigator.maxTouchPoints > 1);
const PICKER_OPTIONS = {
  id: "exam-word",
  types: [{
    description: "Word 考卷",
    accept: {
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document": [".docx"],
      "application/msword": [".doc"],
    },
  }],
};
let canPickHandle = typeof window.showOpenFilePicker === "function" && !IS_MOBILE;
let picking = false;

function setInputFile(file) {
  const transfer = new DataTransfer();
  transfer.items.add(file);
  fileInput.files = transfer.files;
}

fileInput.addEventListener("click", async (event) => {
  if (!canPickHandle) return;
  event.preventDefault();
  if (picking) return;
  picking = true;
  let handle = null;
  try {
    [handle] = await window.showOpenFilePicker(PICKER_OPTIONS);
  } catch (error) {
    if (error.name !== "AbortError") {
      // 學校電腦的管理設定可能擋掉新式選檔視窗，退回原本的方式。
      canPickHandle = false;
      fileInput.click();
    }
  } finally {
    picking = false;
  }
  if (!handle) return;
  try {
    setInputFile(await handle.getFile());
    pickedHandle = handle;
    onFileSelected();
  } catch (error) {
    showUnreadable(unreadableError(error, 0), "select");
  }
});

// 重新整理網頁後，瀏覽器會自動帶回剛剛選的檔案，畫面也要跟著顯示，不能還寫「尚未選擇檔案」。
window.addEventListener("pageshow", () => {
  if (fileInput.files[0] && selectionId === 0) onFileSelected();
});

// 避免檔案拖到框外時，瀏覽器直接把 Word 檔打開或下載。
["dragover", "drop"].forEach((type) => {
  window.addEventListener(type, (event) => {
    if (event.dataTransfer && [...event.dataTransfer.types].includes("Files")) event.preventDefault();
  });
});

if (dropzone) {
  ["dragenter", "dragover"].forEach((type) => {
    dropzone.addEventListener(type, (event) => {
      event.preventDefault();
      dropzone.classList.add("dragging");
    });
  });
  ["dragleave", "dragend"].forEach((type) => {
    dropzone.addEventListener(type, () => dropzone.classList.remove("dragging"));
  });
  dropzone.addEventListener("drop", (event) => {
    event.preventDefault();
    dropzone.classList.remove("dragging");
    const file = event.dataTransfer?.files?.[0];
    if (!file || busy) return;
    const handleRequest = canPickHandle ? event.dataTransfer.items?.[0]?.getAsFileSystemHandle?.() : null;
    setInputFile(file);
    pickedHandle = null;
    onFileSelected();
    const id = selectionId;
    Promise.resolve(handleRequest).then((handle) => {
      if (handle?.kind === "file" && id === selectionId) pickedHandle = handle;
    }).catch(() => {});
  });
}

// ---------- 分析與轉換 ----------

analyzeBtn.addEventListener("click", async () => {
  if (busy) return;
  const problem = validateFile(fileInput.files[0]);
  if (problem) {
    setStatus(problem, "error");
    scrollToStatusIfNeeded();
    return;
  }
  preview.innerHTML = "";
  report.innerHTML = "";
  report.hidden = true;
  hideFileChoice();
  setBusy(true);
  let stop = startProgress("正在分析原始檔內容…", "通常 1～5 秒");
  scrollToStatusIfNeeded();
  let res, json;
  try {
    const body = await readUploadData();
    ({ res, json } = await sendAndRead("/api/analyze", body, () => {
      stop();
      stop = startProgress("剛剛結果沒有傳完整，正在重新分析…", "通常 1～5 秒");
    }));
  } catch (error) {
    stop();
    setBusy(false);
    if (error.kind === "file") {
      showUnreadable(error, "analyze", () => analyzeBtn.click());
      return;
    }
    setStatus(`${error.message || "分析失敗。"}${HELP_HINT}`, "error");
    reportFailure("analyze", { error });
    return;
  }
  stop();
  setBusy(false);
  if (!res.ok) {
    setStatus(`${json.error || "分析失敗。"}${HELP_HINT}`, "error");
    showDetails(json.details);
    reportFailure("analyze", { res, json });
    return;
  }
  setStatus(`分析完成：共讀到 ${json.blocks} 個內容區塊。`, "ok");
  preview.innerHTML = (json.preview || []).map((line) => `<p>${escapeHtml(line)}</p>`).join("");
  const reportItems = [];
  if (json.summary?.length) {
    reportItems.push("轉換前預告：", ...json.summary.map((item) => `- ${item}`));
  }
  if (json.diagnostics?.length) {
    reportItems.push("超頁診斷：", ...json.diagnostics.map((item) => `- ${item}`));
  }
  if (reportItems.length) {
    report.innerHTML = reportItems.map((item) => `<p>${escapeHtml(item)}</p>`).join("");
    report.hidden = false;
  }
});

form.addEventListener("submit", async (event) => {
  event.preventDefault();
  if (busy) return;
  const problem = validateFile(fileInput.files[0]);
  if (problem) {
    setStatus(problem, "error");
    if (typeof scrollToStatusIfNeeded === "function") scrollToStatusIfNeeded();
    return;
  }
  saveFields();
  resetResult({ keepPreview: true });
  setBusy(true);
  let stop = startProgress("正在套用固定格式並產生 Word 與 PDF…", "通常 5～30 秒，請勿關閉頁面");
  if (typeof scrollToStatusIfNeeded === "function") scrollToStatusIfNeeded();
  let res, json;
  try {
    const body = await readUploadData();
    ({ res, json } = await sendAndRead("/api/convert", body, () => {
      stop();
      stop = startProgress("剛剛結果沒有傳完整，正在重新轉換…", "通常 5～30 秒，請勿關閉頁面");
    }));
  } catch (error) {
    stop();
    setBusy(false);
    if (error.kind === "file") {
      showUnreadable(error, "convert", submitForm);
      return;
    }
    setStatus(`${error.message || "轉換失敗。"}${HELP_HINT}`, "error");
    reportFailure("convert", { error });
    return;
  }
  stop();
  setBusy(false);
  if (!res.ok || !json || json.ok === false || json.error) {
    setStatus(`${json?.error || "轉換失敗。"}${HELP_HINT}`, "error");
    showDetails(json?.details);
    reportFailure("convert", { res, json });
    return;
  }
  lastJobId = json.job_id || "";
  const targetPages = Number(form.target_pages.value || 0);
  const { message, mode } = conversionStatus(json);
  setStatus(`${message}${newerSave ? "這次用的是您剛剛在 Word 存好的最新內容。" : ""}`, mode);
  if (mode === "error") {
    reportFailure("convert", { res, json, message });
    return;
  }

  if (validInlineFile(json.files?.docx)) {
    // 新版：檔案已隨回應送到瀏覽器，直接在本機下載，不會因為伺服器換機器而找不到檔案。
    setBlobLink(downloadLink, json.files.docx, "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
    if (validInlineFile(json.files.pdf)) setBlobLink(pdfLink, json.files.pdf, "application/pdf");
    showPageGallery(json.files.pages || []);
  } else {
    downloadLink.href = assetUrl(json.download);
    downloadLink.removeAttribute("download");
    downloadLink.hidden = false;
    if (json.pdf) {
      pdfLink.href = assetUrl(json.pdf);
      pdfLink.removeAttribute("download");
      pdfLink.hidden = false;
    }
    if (json.preview) {
      pdfPreview.src = assetUrl(json.preview);
      pdfPreview.hidden = false;
    }
  }
  if (typeof currentSettingsSnapshot === "function") {
    lastConvertedSnapshot = currentSettingsSnapshot();
    if (typeof updateStaleNotice === "function") updateStaleNotice();
  }
  if (mode === "ok" && json.pdf_pages) {
    const over = targetPages > 0 && json.pdf_pages > targetPages;
    const minPages = json.page_fit?.min_pages;
    const compactLevel = Number(json.compact_level || 0);
    pageBadge.textContent = over
      ? minPages
        ? compactLevel === 0
          ? `PDF 共 ${json.pdf_pages} 頁：無法壓進 ${targetPages} 頁，已保留標準好讀版面`
          : `PDF 共 ${json.pdf_pages} 頁：已用最大壓縮，仍放不進 ${targetPages} 頁`
        : `PDF 共 ${json.pdf_pages} 頁，超過目標 ${targetPages} 頁，請看下方超頁診斷`
      : `PDF 共 ${json.pdf_pages} 頁${targetPages > 0 ? `，符合目標 ${targetPages} 頁` : ""}`;
    pageBadge.className = over ? "page-badge warn" : "page-badge ok";
    pageBadge.hidden = false;
    if (over && minPages) {
      const profile = form.querySelector?.('input[name="profile"]:checked')?.value || "";
      showPageFix(minPages, json.page_fit.last_page_fill, {
        targetPages,
        preserved: Boolean(json.stats?.preserved),
        preserveReason: json.stats?.preserve_reason || "",
        compactLevel,
        tables: Number(json.stats?.tables || 0),
        profile,
      });
    }
  }
  if (json.report?.length || json.warnings?.length) {
    const items = [...(json.report || []), ...(json.warnings || []).map((item) => `提醒：${item}`)];
    report.innerHTML = items.map((item) => `<p>${escapeHtml(item)}</p>`).join("");
    report.hidden = false;
  }
});

clearBtn.addEventListener("click", async () => {
  if (busy) return;
  const jobId = lastJobId;
  fileInput.value = "";
  selectionId += 1;
  pickedHandle = null;
  pickedCopy = null;
  fileLabel.textContent = "拖曳或選擇考卷 Word 檔";
  resetResult();
  lastJobId = "";
  setStatus("已清除這次的檔案與結果，可以重新選擇考卷。", "ok");
  if (!jobId) return;
  try {
    const data = new FormData();
    data.set("job_id", jobId);
    await fetchWithTimeout(apiUrl("/api/clear"), { method: "POST", body: data });
  } catch {
    // 伺服器端檔案本來就會在 30 分鐘內自動刪除，清除失敗不影響使用。
  }
});

// ---------- 結果顯示 ----------

function base64ToBlob(base64, type) {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) bytes[i] = binary.charCodeAt(i);
  return new Blob([bytes], { type });
}

function trackUrl(url) {
  objectUrls.push(url);
  return url;
}

function setBlobLink(link, file, type) {
  link.href = trackUrl(URL.createObjectURL(base64ToBlob(file.data, type)));
  link.download = file.name;
  link.hidden = false;
}

function showPageGallery(pages) {
  if (!pageGallery || !pages.length) return;
  pageGallery.innerHTML = "";
  pages.forEach((data, index) => {
    const url = trackUrl(URL.createObjectURL(base64ToBlob(data, "image/jpeg")));
    const figure = document.createElement("figure");
    figure.className = "page-thumb";
    const link = document.createElement("a");
    link.href = url;
    link.target = "_blank";
    link.rel = "noopener";
    link.title = `在新分頁放大第 ${index + 1} 頁`;
    const img = document.createElement("img");
    img.src = url;
    img.alt = `PDF 第 ${index + 1} 頁預覽`;
    img.loading = "lazy";
    link.appendChild(img);
    const caption = document.createElement("figcaption");
    caption.textContent = `第 ${index + 1} 頁（點圖放大）`;
    figure.append(link, caption);
    pageGallery.appendChild(figure);
  });
  pageGallery.hidden = false;
}

function pageOverflowHint({ targetPages, minPages, lastPageFill, preserved, preserveReason, tables, profile } = {}) {
  const goal = Number(targetPages || 0);
  const goalText = goal > 0 ? `${goal} 頁` : "目標頁數";
  const barelyOver = goal > 0 && minPages === goal + 1 && typeof lastPageFill === "number" && lastPageFill <= 0.35;
  const biggerOption = profile === "b4-vertical-single"
    ? "改用 B4 雙欄"
    : String(profile || "").startsWith("a4")
      ? "改選 B4 版面"
      : String(profile || "").startsWith("b4")
        ? "改選 A3 版面"
        : "";
  if (preserved) {
    if (preserveReason === "vertical") {
      if (barelyOver) {
        return `💡 想維持 ${goalText}：最後一頁只多出一點點；這是直書考卷，系統保留原本字級與版面方向，回 Word 拿掉多餘空行、稍微縮短作答空白，或把行距調緊一點，就有機會收進 ${goalText}。`;
      }
      return `💡 想維持 ${goalText}：這是直書考卷，系統保留原本字級與版面方向；可回 Word 刪掉多餘空行、略調字級或行距${biggerOption ? `，也可以試試${biggerOption}` : ""}。`;
    }
    if (preserveReason === "title") {
      if (barelyOver) {
        return `💡 想維持 ${goalText}：最後一頁只多出一點點；因原檔標題和題目連在一起，系統保留原本字級與排版，回 Word 拿掉多餘空行，或在上方「考卷標題」試試「改用系統表頭」，就有機會收進 ${goalText}。`;
      }
      return `💡 想維持 ${goalText}：因原檔標題和題目連在一起，系統保留原本字級與排版；可回 Word 刪掉多餘空行或略調行距，或在上方「考卷標題」改選「改用系統表頭」讓系統重新排版${biggerOption ? `，也可以試試${biggerOption}` : ""}。`;
    }
    if (barelyOver) {
      return `💡 想維持 ${goalText}：最後一頁只多出一點點；因考卷含圖片或公式，系統保留原本字級與圖片大小，回 Word 稍微縮小圖片高度、拿掉多餘空行，或把行距調緊 1pt，就有機會收進 ${goalText}。`;
    }
    return `💡 想維持 ${goalText}：因考卷含圖片或公式，系統保留原本字級與圖片大小；可回 Word 縮減圖片高度、刪掉多餘空行、略調字級或行距${biggerOption ? `，也可以試試${biggerOption}` : ""}。`;
  }
  if (barelyOver) {
    const extra = Number(tables || 0) > 0 ? "、縮短作答空白或表格列高" : "、縮短作答空白行";
    return `💡 想維持 ${goalText}：最後一頁只多出一點點！回 Word 拿掉多餘空行${extra}，或微調 1～2 題，就有機會剛好收進 ${goalText}。`;
  }
  const extra = Number(tables || 0) > 0 ? "或縮減表格與作答空白高度" : "或縮短作答空白行";
  return `💡 想維持 ${goalText}：系統已壓到最小字級，建議回 Word 精簡題量、拿掉多餘空行${extra}${biggerOption ? `，也可以試試${biggerOption}` : ""}。`;
}

function submitForm() {
  form.requestSubmit ? form.requestSubmit() : form.dispatchEvent(new Event("submit", { cancelable: true }));
}

function showPageFix(minPages, lastPageFill, options = {}) {
  if (!pageFix) return;
  pageFix.innerHTML = "";
  const note = document.createElement("p");
  const fillText = typeof lastPageFill === "number" ? `，最後一頁約用了 ${Math.round(lastPageFill * 10)} 成` : "";
  const alreadyComfortable = options.compactLevel === 0;
  note.textContent = alreadyComfortable
    ? `這份考卷最少需要 ${minPages} 頁${fillText}。壓縮也無法再減少頁數，系統已直接保留原本好讀的標準字級與邊界，不用重轉就能直接下載。`
    : `這份考卷最少需要 ${minPages} 頁${fillText}。改成 ${minPages} 頁會用最少的壓縮，字比較大、比較好讀。`;
  const tip = document.createElement("p");
  tip.className = "page-fix-tip";
  tip.textContent = pageOverflowHint({
    targetPages: options.targetPages ?? Number(form?.target_pages?.value || 0),
    minPages,
    lastPageFill,
    preserved: options.preserved,
    preserveReason: options.preserveReason,
    tables: options.tables,
    profile: options.profile,
  });
  if (alreadyComfortable) {
    pageFix.append(note, tip);
  } else {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "secondary";
    button.textContent = `改成 ${minPages} 頁重新轉換`;
    button.addEventListener("click", () => {
      if (busy) return;
      form.target_pages.value = String(minPages);
      if (typeof syncPagePresets === "function") syncPagePresets();
      submitForm();
    });
    pageFix.append(note, tip, button);
  }
  pageFix.hidden = false;
}

function resetResult(options = {}) {
  hideFileChoice();
  lastConvertedSnapshot = null;
  if (staleNotice) {
    staleNotice.hidden = true;
    staleNotice.textContent = "";
  }
  if (pageFix) {
    pageFix.hidden = true;
    pageFix.innerHTML = "";
  }
  downloadLink.hidden = true;
  pdfLink.hidden = true;
  pdfPreview.hidden = true;
  pageBadge.hidden = true;
  report.hidden = true;
  report.innerHTML = "";
  if (pageGallery) {
    pageGallery.hidden = true;
    pageGallery.innerHTML = "";
  }
  objectUrls.forEach((url) => URL.revokeObjectURL(url));
  objectUrls = [];
  if (!options.keepPreview) preview.innerHTML = "";
}

function showDetails(details = []) {
  if (!details?.length) return;
  report.innerHTML = details.map((item) => `<p>${escapeHtml(item)}</p>`).join("");
  report.hidden = false;
}

function escapeHtml(value) {
  return String(value ?? "").replace(/[&<>"']/g, (char) => ({
    "&": "&amp;",
    "<": "&lt;",
    ">": "&gt;",
    '"': "&quot;",
    "'": "&#039;",
  })[char]);
}
