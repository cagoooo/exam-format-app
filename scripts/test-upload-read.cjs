const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");
const { test } = require("node:test");

const source = fs.readFileSync("static/app.js", "utf8");
const start = source.indexOf("const FILE_UNREADABLE_MESSAGE");
const end = source.indexOf("async function fetchWithTimeout(", start);
assert.ok(start >= 0 && end > start);

function load(file) {
  const sent = new FormData();
  const context = {
    fileInput: { files: [file], value: "picked" },
    fileLabel: { textContent: file.name },
    currentFormData: () => sent,
    navigator: { onLine: true },
    File,
  };
  vm.runInNewContext(source.slice(start, end), context);
  return context;
}

test("readable file is uploaded from an in-memory copy", async () => {
  const file = new File(["exam"], "測試卷.docx");
  const data = await load(file).readUploadData();
  assert.equal(data.get("file").name, "測試卷.docx");
  assert.equal(await data.get("file").text(), "exam");
});

test("unreadable file asks the teacher to pick it again", async () => {
  const failures = [
    async () => { throw Object.assign(new Error("permission lost"), { name: "NotReadableError" }); },
    async () => new ArrayBuffer(1),
  ];
  for (const arrayBuffer of failures) {
    const context = load({ name: "測試卷.docx", size: 4, type: "", arrayBuffer });
    const error = await context.readUploadData().catch((caught) => caught);
    assert.equal(error.kind, "file");
    assert.match(error.message, /請再選一次檔案/);
    context.forgetUnreadableFile(error);
    assert.equal(context.fileInput.value, "");
  }
});

test("network errors keep the selected file", () => {
  const context = load(new File(["exam"], "測試卷.docx"));
  context.forgetUnreadableFile({ kind: "network" });
  assert.equal(context.fileInput.value, "picked");
});
