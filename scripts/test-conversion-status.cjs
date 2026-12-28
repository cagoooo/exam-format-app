const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const { test } = require('node:test');
const source = fs.readFileSync('static/app.js', 'utf8');
const statusCode = source.slice(source.indexOf('function validInlineFile('), source.indexOf('function setBusy('));
const sendCode = source.slice(source.indexOf('async function sendAndRead('), source.indexOf('const HELP_HINT ='));
const start = source.indexOf('form.addEventListener("submit"');
const end = source.indexOf('clearBtn.addEventListener(', start);
assert.ok(start >= 0 && end > start);
const inline = { name: 'synthetic.docx', data: 'UEsDBA==' };
const pdf = { name: 'synthetic.pdf', data: 'JVBERg==' };
async function submit(json, ok = true, newerSave = false) {
  let handler, state, reports = 0, stopped = false, reads = 0, recovered = 0;
  const links = [];
  const context = {
    atob, Number, Boolean, formatExpiry: () => '',
    form: { target_pages: { value: '2' }, addEventListener: (_event, fn) => { handler = fn; } },
    fileInput: { files: [{name: 'synthetic.docx'}] }, busy: false,
    validateFile: () => '', saveFields: () => {}, resetResult: () => {}, setBusy: () => {},
    startProgress: () => () => { stopped = true; }, readUploadData: async () => ({}),
    fetchWithTimeout: async () => ({ok, status: ok ? 200 : 400}), apiUrl: x => x,
    readJsonResponse: async () => (Array.isArray(json) ? json[Math.min(reads++, json.length - 1)] : json),
    window: {ExamFeedback: {reportRecovered: () => { recovered++; }}}, describeResponse: () => '', setStatus: (message, mode) => { state = {message, mode}; },
    HELP_HINT: '', showDetails: () => {}, reportFailure: () => { reports++; },
    showUnreadable: () => {}, submitForm: () => {}, newerSave, lastJobId: '',
    downloadLink: {removeAttribute() {}, hidden: true}, pdfLink: {removeAttribute() {}, hidden: true},
    pdfPreview: {}, pageBadge: {}, report: {}, assetUrl: x => x,
    setBlobLink: (link, file) => { link.hidden = false; links.push(file.name); }, showPageGallery: () => {},
    showPageFix: () => {}, escapeHtml: x => x,
  };
  vm.runInNewContext(statusCode + '\n' + sendCode + '\n' + source.slice(start, end), context);
  await handler({preventDefault() {}});
  return {state, links, reports, stopped, context, reads, recovered};
}
const stats = {paragraphs: 2, tables: 0};
test('ordinary success exposes both outputs and stops progress', async () => {
  const r = await submit({ok:true, stats, files:{docx:inline,pdf}, pdf_pages:1});
  assert.equal(r.state.mode, 'ok'); assert.match(r.state.message, /段落 2、表格 0/);
  assert.deepEqual(r.links, ['synthetic.docx','synthetic.pdf']); assert.equal(r.stopped, true);
});
test('kept title and a newer Word save are mentioned to the teacher', async () => {
  const r = await submit({ok:true, stats:{...stats, header:'kept'}, files:{docx:inline,pdf}, pdf_pages:1}, true, true);
  assert.match(r.state.message, /已保留您原本的標題/); assert.match(r.state.message, /最新內容/);
  const plain = await submit({ok:true, stats:{...stats, header:'system'}, files:{docx:inline,pdf}, pdf_pages:1});
  assert.doesNotMatch(plain.state.message, /標題|最新內容/);
});
test('missing stats retains valid downloads with warning', async () => {
  for (const result of [{files:{docx:inline,pdf}}, {download:'/download/test.docx',pdf:'/download/test.pdf'}]) {
    const r = await submit({ok:true,...result});
    assert.equal(r.state.mode,'warn'); assert.match(r.state.message,/未提供完整統計/);
    assert.equal(r.context.downloadLink.hidden,false); assert.equal(r.context.pdfLink.hidden,false);
    assert.equal(r.stopped,true);
  }
});
test('missing PDF warns and retains Word', async () => {
  const r = await submit({ok:true,stats,files:{docx:inline},pdf:'/stale'});
  assert.equal(r.state.mode,'warn'); assert.match(r.state.message,/無法產生 PDF/);
  assert.deepEqual(r.links,['synthetic.docx']); assert.equal(r.context.pdfLink.hidden,true);
});
test('missing or malformed Word never exposes a false download', async () => {
  for (const result of [{}, {files:{docx:{name:'x',data:'%%%'}}}, {pdf:'/download/test.pdf'}]) {
    const r = await submit({ok:true,stats,...result});
    assert.equal(r.state.mode,'error'); assert.equal(r.context.downloadLink.hidden,true);
    assert.equal(r.reports,1); assert.equal(r.stopped,true);
  }
});
test('HTTP and application errors preserve server message', async () => {
  for (const [payload,ok] of [[{ok:false,error:'合成錯誤'},false],[{ok:false,error:'合成錯誤'},true],[null,true]]) {
    const r = await submit(payload,ok); assert.equal(r.state.mode,'error');
    if(payload) assert.match(r.state.message,/合成錯誤/);
    assert.equal(r.context.downloadLink.hidden,true); assert.equal(r.stopped,true);
  }
});
const broken = {error: '伺服器回應格式不正確，請稍後再試。', _parseError: 'SyntaxError'};
test('truncated success response is retried once and recovers', async () => {
  const r = await submit([broken, {ok:true,stats,files:{docx:inline,pdf},pdf_pages:1}]);
  assert.equal(r.state.mode,'ok'); assert.equal(r.reads,2); assert.equal(r.recovered,1); assert.equal(r.reports,0);
  assert.equal(r.stopped,true);
});
test('truncated twice reports failure without a third attempt', async () => {
  const r = await submit([broken, broken, broken]);
  assert.equal(r.state.mode,'error'); assert.equal(r.reads,2); assert.equal(r.reports,1); assert.equal(r.recovered,0);
});
test('unreadable error responses are not retried', async () => {
  const r = await submit([broken], false);
  assert.equal(r.state.mode,'error'); assert.equal(r.reads,1); assert.equal(r.reports,1);
});
