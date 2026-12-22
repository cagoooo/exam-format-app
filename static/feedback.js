// 右下角「回報問題」按鈕，以及網頁端錯誤自動回報（透過後端轉發到 Google Chat，webhook 不放在前端）。
(function () {
  const API_BASE = (window.EXAM_FORMAT_API_BASE || "").replace(/\/$/, "");
  const VERSION = document.documentElement.dataset.appVersion || "";
  const PENDING_KEY = "examFormat.pendingErrors.v1";
  const CATEGORIES = ["轉檔結果有誤", "網站出錯或卡住", "功能建議", "其他"];
  let lastError = "";
  let scriptReports = 0;

  function apiUrl(path) {
    return API_BASE ? `${API_BASE}${path}` : path;
  }

  // 用純文字送 JSON：屬於「簡單請求」，不必先跑 CORS 預檢，連線不穩時比較容易送達。
  async function postJson(path, payload) {
    const res = await fetch(apiUrl(path), { method: "POST", body: JSON.stringify(payload) });
    let json = {};
    try {
      json = await res.json();
    } catch {
      json = {};
    }
    return { ok: res.ok, status: res.status, json };
  }

  function loadPending() {
    try {
      const list = JSON.parse(localStorage.getItem(PENDING_KEY) || "[]");
      return Array.isArray(list) ? list : [];
    } catch {
      return [];
    }
  }

  function savePending(payload) {
    try {
      const list = loadPending();
      list.push({ ...payload, delayed: true });
      localStorage.setItem(PENDING_KEY, JSON.stringify(list.slice(-5)));
    } catch {
      // 無法存就算了，不影響老師使用。
    }
  }

  async function flushPending() {
    const list = loadPending();
    if (!list.length) return;
    try {
      localStorage.removeItem(PENDING_KEY);
    } catch {
      return;
    }
    for (const payload of list) {
      try {
        await postJson("/api/client-error", payload);
      } catch {
        savePending(payload);
        return;
      }
    }
  }

  function nowText() {
    return new Date().toLocaleTimeString("zh-TW", { hour12: false });
  }

  // 伺服器已經自己通知過的錯誤（例如轉檔失敗），這裡只記下來，回報表單會帶入。
  function recordError(message) {
    lastError = `${nowText()} ${String(message || "").slice(0, 300)}`;
  }

  // 伺服器看不到的錯誤（連不上、逾時、回應異常、網頁程式錯誤），由網頁主動回報。
  function reportError({
    kind, action = "page", message = "", status = "", file = "", source = "",
    raw = "", elapsedMs = null, pageState = "", online = null,
  }) {
    recordError(`${message}${status ? `（HTTP ${status}）` : ""}`);
    const payload = {
      kind,
      action,
      message: String(message || "").slice(0, 400),
      status: status ? String(status) : "",
      file: String(file || "").slice(0, 80),
      source: String(source || "").slice(0, 160),
      raw: String(raw || "").slice(0, 200),
      elapsed_ms: Number.isFinite(elapsedMs) ? Math.round(elapsedMs) : null,
      page_state: pageState || "",
      online: typeof online === "boolean" ? online : null,
      version: VERSION,
    };
    postJson("/api/client-error", payload).catch(() => savePending(payload));
  }

  // 自動重試後成功的狀況：老師沒受影響，只留紀錄給開發者看趨勢，不發通知。
  function reportRecovered({ action, message, status, raw }) {
    postJson("/api/client-error", {
      kind: "server", action, message, status: String(status || ""), raw: String(raw || "").slice(0, 200),
      version: VERSION, recovered: true,
    }).catch(() => {});
  }

  window.addEventListener("error", (event) => {
    // 只回報本網站自己的程式錯誤；瀏覽器外掛或跨網域腳本的錯誤略過。
    if (!event.filename || !event.filename.startsWith(window.location.origin)) return;
    // Threads／臉書／IG 等 App 內建瀏覽器會把自己的程式塞進網頁，iPhone 回報時檔名是網頁本身、行號 1
    // （例：undefined is not an object (evaluating 'window.webkit.messageHandlers')）。
    // 本站網頁第 1 行是 <!doctype html>，不會有程式，所以這類錯誤略過不回報。
    const pageUrl = window.location.href.split(/[?#]/)[0];
    const isPageItself = event.filename.split(/[?#]/)[0] === pageUrl;
    if (isPageItself && (event.lineno || 0) <= 1) return;
    if (/webkit\.messageHandlers|__gCrWeb|_AutofillCallbackHandler/.test(String(event.message || ""))) return;
    if (scriptReports >= 3) return;
    scriptReports += 1;
    const file = event.filename.split("/").pop().split("?")[0] || "index.html";
    reportError({ kind: "script", message: event.message, source: `${file}:${event.lineno}:${event.colno}` });
  });

  window.addEventListener("unhandledrejection", (event) => {
    const reason = event.reason || {};
    const stack = String(reason.stack || "");
    if (!stack.includes(window.location.origin)) return;
    if (scriptReports >= 3) return;
    scriptReports += 1;
    reportError({
      kind: "script",
      message: `未處理的錯誤：${reason.message || String(reason)}`,
      source: (stack.split("\n").find((line) => line.includes(window.location.origin)) || "").trim(),
    });
  });

  window.addEventListener("online", flushPending);
  setTimeout(flushPending, 3000);

  // ---------- 回報按鈕與表單 ----------

  const fab = document.createElement("button");
  fab.type = "button";
  fab.className = "feedback-fab";
  fab.setAttribute("aria-haspopup", "dialog");
  fab.innerHTML = '<span aria-hidden="true">💬</span><span class="feedback-fab-text">回報問題</span>';
  fab.title = "回報問題或建議給阿凱老師";

  const dialog = document.createElement("dialog");
  dialog.className = "feedback-dialog";
  dialog.setAttribute("aria-labelledby", "feedbackTitle");
  dialog.innerHTML = `
    <form class="feedback-form" novalidate>
      <div class="feedback-head">
        <h2 id="feedbackTitle">回報問題給阿凱老師</h2>
        <button type="button" class="feedback-close" aria-label="關閉">×</button>
      </div>
      <p class="feedback-hint">轉檔跑版、網站出錯，或有改善建議都可以告訴我們，送出後開發者會立即收到通知。</p>
      <fieldset class="feedback-categories">
        <legend>問題類型</legend>
        ${CATEGORIES.map((name, index) => `
          <label class="feedback-chip"><input type="radio" name="category" value="${name}" ${index === 0 ? "checked" : ""}><span>${name}</span></label>`).join("")}
      </fieldset>
      <label class="feedback-field">
        <span>狀況說明</span>
        <textarea name="message" rows="5" maxlength="1000" required placeholder="例如：第二大題的表格跑到下一頁、按下轉換後一直轉圈圈、希望多一種版面……"></textarea>
      </label>
      <label class="feedback-field">
        <span>聯絡方式（選填）</span>
        <input name="contact" maxlength="100" autocomplete="name" placeholder="姓名、班級或 Email，方便我們回覆您">
      </label>
      <label class="feedback-check">
        <input type="checkbox" name="attach" checked>
        <span>附上技術資訊（版本、版面、檔名、畫面狀態與最近一次錯誤；不含考卷內容）</span>
      </label>
      <input class="feedback-hp" name="website" tabindex="-1" autocomplete="off" aria-hidden="true">
      <p class="feedback-result" role="status" aria-live="polite"></p>
      <div class="feedback-actions">
        <button type="button" class="secondary feedback-cancel">取消</button>
        <button type="submit" class="primary feedback-submit">送出回報</button>
      </div>
    </form>`;

  document.body.append(fab, dialog);

  const feedbackForm = dialog.querySelector("form");
  const resultBox = dialog.querySelector(".feedback-result");
  const submitBtn = dialog.querySelector(".feedback-submit");

  function closeDialog() {
    if (dialog.open) dialog.close();
    fab.focus();
  }

  function openDialog() {
    resultBox.textContent = "";
    resultBox.className = "feedback-result";
    const preferred = lastError ? "網站出錯或卡住" : "轉檔結果有誤";
    const radio = feedbackForm.querySelector(`input[name="category"][value="${preferred}"]`);
    if (radio && !feedbackForm.message.value) radio.checked = true;
    const teacher = document.querySelector('#convertForm [name="teacher"]');
    if (!feedbackForm.contact.value && teacher && teacher.value.trim()) feedbackForm.contact.value = teacher.value.trim();
    if (typeof dialog.showModal === "function") {
      dialog.showModal();
    } else {
      dialog.setAttribute("open", "");
    }
    feedbackForm.message.focus();
  }

  function collectContext() {
    const profile = document.querySelector('#convertForm input[name="profile"]:checked');
    const profileLabel = profile ? profile.closest("label")?.querySelector("span")?.textContent : "";
    const fileInput = document.querySelector("#fileInput");
    return {
      version: VERSION,
      profile: profileLabel || "",
      file: fileInput && fileInput.files && fileInput.files[0] ? fileInput.files[0].name : "",
      status: document.querySelector("#status")?.textContent || "",
      last_error: lastError,
    };
  }

  fab.addEventListener("click", openDialog);
  dialog.querySelector(".feedback-close").addEventListener("click", closeDialog);
  dialog.querySelector(".feedback-cancel").addEventListener("click", closeDialog);
  dialog.addEventListener("click", (event) => {
    if (event.target === dialog) closeDialog();
  });

  feedbackForm.addEventListener("submit", async (event) => {
    event.preventDefault();
    const message = feedbackForm.message.value.trim();
    if (message.length < 2) {
      resultBox.textContent = "請寫一下遇到的狀況（至少 2 個字）。";
      resultBox.className = "feedback-result error";
      feedbackForm.message.focus();
      return;
    }
    const payload = {
      category: feedbackForm.querySelector('input[name="category"]:checked')?.value || "其他",
      message,
      contact: feedbackForm.contact.value.trim(),
      website: feedbackForm.website.value,
      context: feedbackForm.attach.checked ? collectContext() : null,
    };
    submitBtn.disabled = true;
    resultBox.textContent = "送出中…";
    resultBox.className = "feedback-result";
    try {
      const { ok, json } = await postJson("/api/feedback", payload);
      if (!ok) throw new Error(json.error || "送出失敗，請稍後再試。");
      resultBox.textContent = "已送出，謝謝您的回報！我們會盡快處理。";
      resultBox.className = "feedback-result ok";
      feedbackForm.message.value = "";
      setTimeout(closeDialog, 1800);
    } catch (error) {
      const offline = error instanceof TypeError;
      resultBox.textContent = offline ? "目前連不上伺服器，請確認網路後再按一次送出。" : error.message;
      resultBox.className = "feedback-result error";
    } finally {
      submitBtn.disabled = false;
    }
  });

  window.ExamFeedback = { reportError, reportRecovered, recordError, open: openDialog };
})();
