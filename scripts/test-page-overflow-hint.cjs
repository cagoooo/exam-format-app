const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const { test } = require('node:test');

const source = fs.readFileSync('static/app.js', 'utf8');

function loadPageFixHelpers() {
  const hintStart = source.indexOf('function pageOverflowHint(');
  const resetStart = source.indexOf('function resetResult(');
  assert.ok(hintStart >= 0, 'pageOverflowHint function should exist in static/app.js');
  assert.ok(resetStart > hintStart, 'resetResult should follow showPageFix');

  const children = [];
  const makeEl = (tag) => ({
    tag,
    className: '',
    textContent: '',
    type: '',
    listeners: {},
    addEventListener(name, fn) { this.listeners[name] = fn; },
  });
  let submitted = false;
  const pageFix = {
    innerHTML: '',
    hidden: true,
    append(...nodes) { children.push(...nodes); },
  };
  const context = {
    Math,
    Number,
    Boolean,
    busy: false,
    pageFix,
    form: {
      target_pages: { value: '2' },
      requestSubmit() { submitted = true; },
    },
    document: { createElement: makeEl },
  };
  vm.runInNewContext(source.slice(hintStart, resetStart), context);
  return {
    pageOverflowHint: context.pageOverflowHint,
    showPageFix: context.showPageFix,
    pageFix,
    children,
    wasSubmitted: () => submitted,
    targetValue: () => context.form.target_pages.value,
  };
}

test('preserved layout barely over explains original font/image size kept', () => {
  const { pageOverflowHint } = loadPageFixHelpers();
  const tip = pageOverflowHint({ targetPages: 2, minPages: 3, lastPageFill: 0.2, preserved: true, tables: 0, profile: 'b4-horizontal' });
  assert.match(tip, /想維持 2 頁/);
  assert.match(tip, /圖片或公式/);
  assert.match(tip, /圖片高度/);
  assert.match(tip, /空行/);
});

test('preserved layout far over on A4 also suggests B4', () => {
  const { pageOverflowHint } = loadPageFixHelpers();
  const tip = pageOverflowHint({ targetPages: 2, minPages: 4, lastPageFill: 0.7, preserved: true, tables: 1, profile: 'a4-vertical' });
  assert.match(tip, /圖片或公式/);
  assert.match(tip, /改選 B4 版面/);
});

test('normal reflow barely over with tables mentions empty lines and tables without misleading font advice', () => {
  const { pageOverflowHint } = loadPageFixHelpers();
  const tip = pageOverflowHint({ targetPages: 2, minPages: 3, lastPageFill: 0.3, preserved: false, tables: 2, profile: 'b4-horizontal' });
  assert.match(tip, /只多出一點點/);
  assert.match(tip, /多餘空行/);
  assert.match(tip, /表格/);
  assert.doesNotMatch(tip, /調整字級|把行距調緊/);
});

test('normal reflow far over on single-column B4 suggests two-column B4', () => {
  const { pageOverflowHint } = loadPageFixHelpers();
  const tip = pageOverflowHint({ targetPages: 2, minPages: 4, lastPageFill: 0.8, preserved: false, tables: 0, profile: 'b4-vertical-single' });
  assert.match(tip, /已壓到最小字級/);
  assert.match(tip, /改用 B4 雙欄/);
});

test('normal reflow far over on B4 suggests A3, while A3 does not suggest bigger paper', () => {
  const { pageOverflowHint } = loadPageFixHelpers();
  const b4Tip = pageOverflowHint({ targetPages: 2, minPages: 3, lastPageFill: 0.65, preserved: false, tables: 0, profile: 'b4-vertical' });
  const a3Tip = pageOverflowHint({ targetPages: 2, minPages: 3, lastPageFill: 0.65, preserved: false, tables: 0, profile: 'a3-horizontal' });
  assert.match(b4Tip, /改選 A3 版面/);
  assert.doesNotMatch(a3Tip, /改選|改用/);
});

test('showPageFix renders note, tailored tip, and working retry button', () => {
  const h = loadPageFixHelpers();
  h.showPageFix(3, 0.2, { targetPages: 2, preserved: true, tables: 1, profile: 'b4-horizontal' });
  assert.equal(h.pageFix.hidden, false);
  assert.equal(h.children.length, 3);
  assert.match(h.children[0].textContent, /最少需要 3 頁，最後一頁約用了 2 成/);
  assert.equal(h.children[1].className, 'page-fix-tip');
  assert.match(h.children[1].textContent, /想維持 2 頁/);
  assert.equal(h.children[2].tag, 'button');
  assert.equal(h.children[2].textContent, '改成 3 頁重新轉換');
  h.children[2].listeners.click();
  assert.equal(h.targetValue(), '3');
  assert.equal(h.wasSubmitted(), true);
});

test('vertical preserved exam does not falsely mention images or formulas', () => {
  const { pageOverflowHint } = loadPageFixHelpers();
  const tip = pageOverflowHint({ targetPages: 2, minPages: 3, lastPageFill: 0.2, preserved: true, preserveReason: 'vertical', tables: 0, profile: 'a3-horizontal' });
  assert.match(tip, /直書考卷/);
  assert.doesNotMatch(tip, /圖片或公式|圖片高度/);
});

test('title-embedded preserved exam suggests system header instead of image shrinking', () => {
  const { pageOverflowHint } = loadPageFixHelpers();
  const tip = pageOverflowHint({ targetPages: 3, minPages: 4, lastPageFill: 0.6, preserved: true, preserveReason: 'title', tables: 0, profile: 'a4-horizontal' });
  assert.match(tip, /標題和題目連在一起/);
  assert.match(tip, /改用系統表頭/);
  assert.doesNotMatch(tip, /圖片或公式|圖片高度/);
});

test('showPageFix omits redundant reconvert button when compactLevel is already 0', () => {
  const h = loadPageFixHelpers();
  h.showPageFix(7, 0.4, { targetPages: 2, preserved: true, preserveReason: 'objects', compactLevel: 0, tables: 0, profile: 'a4-horizontal' });
  assert.equal(h.pageFix.hidden, false);
  assert.equal(h.children.length, 2);
  assert.match(h.children[0].textContent, /不用重轉/);
  assert.equal(h.children[1].className, 'page-fix-tip');
});
