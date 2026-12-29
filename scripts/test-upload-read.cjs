const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");
const { test } = require("node:test");

const source = fs.readFileSync("static/app.js", "utf8");
const start = source.indexOf("const FILE_UNREADABLE_MESSAGE");
const end = source.indexOf("async function fetchWithTimeout(", start);
assert.ok(start >= 0 && end > start);

const notReadable = () => Object.assign(new Error("permission lost"), { name: "NotReadableError" });

function element(tag) {
  return { tag, listeners: {}, addEventListener(name, fn) { this.listeners[name] = fn; } };
}

function load(file) {
  const state = { status: "", reports: [], buttons: [], clicks: 0 };
  const context = {
    fileInput: { files: [file], value: "picked", click() { state.clicks += 1; } },
    fileLabel: { textContent: file.name },
    fileChoice: { hidden: true, innerHTML: "", append(...nodes) { state.buttons = nodes.slice(1); state.note = nodes[0].textContent; } },
    document: { createElement: element },
    currentFormData: () => new FormData(),
    setStatus: (message) => { state.status = message; },
    setInputFile: (picked) => { context.fileInput.files = [picked]; },
    reportFailure: (action, { error }) => state.reports.push({ action, raw: error.raw }),
    HELP_HINT: "",
    busy: false,
    navigator: { onLine: true },
    setTimeout: (fn) => setImmediate(fn),
    File,
  };
  vm.runInNewContext(`${source.slice(start, end)}
    this.setHandle = (handle) => { pickedHandle = handle; };
    this.getCopy = () => pickedCopy;
    this.isNewer = () => newerSave;`, context);
  return { context, state };
}

test("readable file is uploaded from an in-memory copy", async () => {
  const file = new File(["exam"], "測試卷.docx");
  const data = await load(file).context.readUploadData();
  assert.equal(data.get("file").name, "測試卷.docx");
  assert.equal(await data.get("file").text(), "exam");
});

test("with a file handle, a later Word save is picked up without choosing again", async () => {
  const stale = { name: "測試卷.docx", size: 4, type: "", lastModified: 1, arrayBuffer: async () => { throw notReadable(); } };
  const { context } = load(new File(["old!"], "測試卷.docx", { lastModified: 1 }));
  await context.keepCopy(context.fileInput.files[0]);
  context.fileInput.files = [stale];
  context.setHandle({ getFile: async () => new File(["new content"], "測試卷.docx", { lastModified: 2 }) });
  const data = await context.readUploadData();
  assert.equal(await data.get("file").text(), "new content");
  assert.equal(context.isNewer(), true);
  // 同一份剛存好的檔案再按一次轉換（例如改版面），不該重複提示「剛剛在 Word 存好」，且備份已更新到新版。
  const second = await context.readUploadData();
  assert.equal(await second.get("file").text(), "new content");
  assert.equal(context.isNewer(), false);
  assert.equal(context.getCopy().file.lastModified, 2);
});

test("a save in progress is retried, not reported", async () => {
  const { context } = load(new File(["old"], "測試卷.docx"));
  const answers = [() => { throw notReadable(); }, () => new File([], "測試卷.docx"), () => new File(["done"], "測試卷.docx")];
  context.setHandle({ getFile: async () => answers.shift()() });
  const data = await context.readUploadData();
  assert.equal(await data.get("file").text(), "done");
});

test("a moved or renamed file is explained as missing", async () => {
  const { context } = load(new File(["old"], "測試卷.docx"));
  context.setHandle({ getFile: async () => { throw Object.assign(new Error("gone"), { name: "NotFoundError" }); } });
  const error = await context.readUploadData().catch((caught) => caught);
  assert.equal(error.kind, "file");
  assert.match(error.message, /改了檔名/);
});

test("unreadable file without a copy asks the teacher to pick it again", async () => {
  const failures = [
    async () => { throw notReadable(); },
    async () => new ArrayBuffer(1),
  ];
  for (const arrayBuffer of failures) {
    const { context, state } = load({ name: "測試卷.docx", size: 4, type: "", arrayBuffer });
    const error = await context.readUploadData().catch((caught) => caught);
    assert.equal(error.kind, "file");
    context.showUnreadable(error, "convert", () => {});
    assert.match(state.status, /請再選一次檔案/);
    assert.equal(context.fileInput.value, "");
    assert.equal(state.buttons.length, 0);
    assert.equal(state.reports.length, 1);
  }
});

test("without a handle, the teacher decides between a new pick and the earlier content", async () => {
  const { context, state } = load(new File(["first"], "測試卷.docx"));
  await context.keepCopy(context.fileInput.files[0]);
  context.fileInput.files = [{ name: "測試卷.docx", size: 5, type: "", arrayBuffer: async () => { throw notReadable(); } }];
  const error = await context.readUploadData().catch((caught) => caught);
  let retried = 0;
  context.showUnreadable(error, "convert", () => { retried += 1; });
  assert.equal(retried, 0); // 不可以默默拿舊內容去轉
  assert.equal(context.fileChoice.hidden, false);
  state.buttons[0].listeners.click();
  assert.equal(state.clicks, 1);
  state.buttons[1].listeners.click();
  assert.equal(retried, 1);
  const data = await context.readUploadData();
  assert.equal(await data.get("file").text(), "first");
});

test("a file that cannot be read when picked is reported right away", async () => {
  const { context, state } = load({ name: "測試卷.docx", size: 4, type: "", arrayBuffer: async () => { throw notReadable(); } });
  await context.keepCopy(context.fileInput.files[0]);
  assert.deepEqual(state.reports.map((item) => item.action), ["select"]);
  assert.equal(context.getCopy(), null);
});
