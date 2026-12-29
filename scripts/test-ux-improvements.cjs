const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");
const { test } = require("node:test");

const appSource = fs.readFileSync("static/app.js", "utf8");

test("index.html 與 templates/index.html 都具備收合式系統表頭與獨立目標頁數區", () => {
  for (const file of ["index.html", "templates/index.html"]) {
    const html = fs.readFileSync(file, "utf8");
    assert.match(html, /<details[^>]+id="systemHeaderDetails"/, `${file} 缺少收合式系統表頭`);
    assert.doesNotMatch(html, /<details[^>]+id="systemHeaderDetails"[^>]*\bopen\b/, `${file} 系統表頭預設應收合`);
    assert.match(html, /class="pages-section"/, `${file} 缺少獨立目標頁數區塊`);
    assert.match(html, /data-pages=""/, `${file} 缺少不限頁數快捷鈕`);
    assert.match(html, /data-pages="2"/, `${file} 缺少 2 頁快捷鈕`);
    assert.match(html, /data-pages="4"/, `${file} 缺少 4 頁快捷鈕`);
    assert.match(html, /<input[^>]+name="target_pages"[^>]+value=""/, `${file} 預設目標頁數應為不限（留空）`);
  }
});

test("scrollToStatusIfNeeded 只在狀態區超出可視畫面時自動捲動", () => {
  const start = appSource.indexOf("function scrollToStatusIfNeeded(");
  assert.ok(start >= 0, "app.js 缺少 scrollToStatusIfNeeded");
  const end = appSource.indexOf("\nfunction ", start + 1);
  assert.ok(end > start);

  function runWithTop(top, innerHeight) {
    let scrolled = 0;
    const panel = {
      getBoundingClientRect: () => ({ top }),
      scrollIntoView: () => { scrolled += 1; },
    };
    const context = {
      statusBox: { closest: () => panel },
      window: { innerHeight },
      document: { documentElement: { clientHeight: innerHeight } },
    };
    vm.runInNewContext(appSource.slice(start, end), context);
    context.scrollToStatusIfNeeded();
    return scrolled;
  }

  assert.equal(runWithTop(900, 700), 1, "手機版結果區在下方時應該自動捲過去");
  assert.equal(runWithTop(-120, 700), 1, "結果區在畫面上方被捲過頭時應該捲回");
  assert.equal(runWithTop(40, 800), 0, "電腦版右欄原本就在眼前時不應亂捲");
});

test("表單設定變更時能偵測舊下載結果已過期並提示重新轉換", () => {
  const start = appSource.indexOf("function currentSettingsSnapshot(");
  assert.ok(start >= 0, "app.js 缺少 currentSettingsSnapshot");
  const end = appSource.indexOf("\nfunction ", appSource.indexOf("function updateStaleNotice(", start) + 1);
  assert.ok(end > start);

  const staleNotice = { hidden: true, textContent: "" };
  const downloadLink = { hidden: false };
  let profile = "b4-horizontal";
  let headerMode = "auto";
  const form = {
    target_pages: { value: "2" },
    querySelector(sel) {
      if (sel.includes('name="profile"')) {
        return { value: profile, closest: () => ({ querySelector: () => ({ textContent: profile === "b4-horizontal" ? "B4 橫式雙欄" : "A3 橫式雙欄" }) }) };
      }
      if (sel.includes('name="header_mode"')) return { value: headerMode };
      return null;
    },
  };
  const context = { form, staleNotice, downloadLink, busy: false, lastConvertedSnapshot: null };
  vm.runInNewContext(appSource.slice(start, end), context);

  context.lastConvertedSnapshot = context.currentSettingsSnapshot();
  context.updateStaleNotice();
  assert.equal(staleNotice.hidden, true);

  profile = "a3-horizontal";
  context.updateStaleNotice();
  assert.equal(staleNotice.hidden, false);
  assert.match(staleNotice.textContent, /B4 橫式雙欄/);
  assert.match(staleNotice.textContent, /校正並輸出 Word/);

  profile = "b4-horizontal";
  context.updateStaleNotice();
  assert.equal(staleNotice.hidden, true);
});
