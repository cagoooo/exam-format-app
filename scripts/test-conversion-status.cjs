const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");
const { test } = require("node:test");

const source = fs.readFileSync("static/app.js", "utf8");
const start = source.indexOf("function conversionStatus(");
const end = source.indexOf("function setBusy(", start);
assert.ok(start >= 0 && end > start);
const status = vm.runInNewContext(source.slice(start, end) + "\nconversionStatus", { formatExpiry: () => "" });
const fixture = { stats: { paragraphs: 52, tables: 0 }, pdf_pages: 2 };

test("inline or download PDF is a full success", () => {
  for (const result of [{ files: { docx: "test", pdf: "test" } }, { pdf: "/download/test.pdf" }]) {
    const output = status({ ...fixture, ...result });
    assert.equal(output.mode, "ok");
    assert.match(output.message, /PDF 2 頁/);
  }
});

test("missing PDF preserves Word as a partial result without claiming a page count", () => {
  for (const result of [{ files: { docx: "test" }, pdf: "/stale" }, { pdf: null }]) {
    const output = status({ ...fixture, ...result });
    assert.equal(output.mode, "warn");
    assert.match(output.message, /已產出 Word 檔/);
    assert.match(output.message, /無法產生 PDF，未能確認頁數/);
    assert.doesNotMatch(output.message, /轉換完成|PDF 2 頁/);
  }
});