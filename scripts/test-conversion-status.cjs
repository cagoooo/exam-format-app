const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const { test } = require('node:test');
const source = fs.readFileSync('static/app.js', 'utf8');
const statusCode = source.slice(source.indexOf('function validInlineFile('), source.indexOf('function setBusy('));
const start = source.indexOf('form.addEventListener("submit"');
const end = source.indexOf('clearBtn.addEventListener(', start);
assert.ok(start >= 0 && end > start);
const inline = { name: 'synthetic.docx', data: 'UEsDBA==' };
const pdf = { name: 'synthetic.pdf', data: 'JVBERg==' };
async function submit(json, ok = true) {
  let handler, state, reports = 0, stopped = false;
  const links = [];
  const context = {
    atob, Number, Boolean, formatExpiry: () => '',
    form: { target_pages: { value: '2' }, addEventListener: (_event, fn) => { handler = fn; } },
    fileInput: { files: [{name: 'synthetic.docx'}] }, busy: false,
    validateFile: () => '', saveFields: () => {}, resetResult: () => {}, setBusy: () => {},
    startProgress: () => () => { stopped = true; }, readUploadData: async () => ({}),
    fetchWithTimeout: async () => ({ok, status: ok ? 200 : 400}), apiUrl: x => x,
    readJsonResponse: async () => json, setStatus: (message, mode) => { state = {message, mode}; },
    HELP_HINT: '', showDetails: () => {}, reportFailure: () => { reports++; },
    forgetUnreadableFile: () => {}, lastJobId: '',
    downloadLink: {removeAttribute() {}, hidden: true}, pdfLink: {removeAttribute() {}, hidden: true},
    pdfPreview: {}, pageBadge: {}, report: {}, assetUrl: x => x,
    setBlobLink: (link, file) => { link.hidden = false; links.push(file.name); }, showPageGallery: () => {},
    showPageFix: () => {}, escapeHtml: x => x,
  };
  vm.runInNewContext(statusCode + '\n' + source.slice(start, end), context);
  await handler({preventDefault() {}});
  return {state, links, reports, stopped, context};
}
const stats = {paragraphs: 2, tables: 0};
test('ordinary success exposes both outputs and stops progress', async () => {
  const r = await submit({ok:true, stats, files:{docx:inline,pdf}, pdf_pages:1});
  assert.equal(r.state.mode, 'ok'); assert.match(r.state.message, /段落 2、表格 0/);
  assert.deepEqual(r.links, ['synthetic.docx','synthetic.pdf']); assert.equal(r.stopped, true);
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
