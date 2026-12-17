const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");
const { test } = require("node:test");

const source = fs.readFileSync("static/app.js", "utf8");
const start = source.indexOf("function networkErrorMessage(");
const end = source.indexOf("async function readJsonResponse(", start);
assert.ok(start >= 0 && end > start);

const context = {};
vm.runInNewContext(source.slice(start, end), context);
const { networkErrorMessage } = context;

test("offline device gets clear offline guidance", () => {
  const msg = networkErrorMessage({ elapsedMs: 200, pageState: "visible", online: false });
  assert.match(msg, /沒有網路連線/);
});

test("backgrounded page gets stay-on-page guidance", () => {
  for (const pageState of ["hidden", "went-hidden"]) {
    const msg = networkErrorMessage({ elapsedMs: 12000, pageState, online: true });
    assert.match(msg, /切到背景或休眠/);
  }
});

test("fast failure while online and visible suggests re-picking file or refreshing", () => {
  const msg = networkErrorMessage({ elapsedMs: 500, pageState: "visible", online: true });
  assert.match(msg, /重新選取一次檔案/);
  assert.match(msg, /重整頁面/);
});

test("slow network failure keeps generic server unreachable message", () => {
  const msg = networkErrorMessage({ elapsedMs: 8500, pageState: "visible", online: true });
  assert.match(msg, /連不上轉換伺服器/);
});
