const {test} = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const root = 'https://cagoooo.github.io/exam-format-app/';
const read = path => fs.readFileSync(path, 'utf8');
const hub = read('resources/index.html');
const urls = [...read('sitemap.xml').matchAll(/<loc>([^<]+)<\/loc>/g)].map(m=>m[1]);

test('試卷圖文教學連結與搜尋資料一致', () => {
  assert.equal(urls.length, new Set(urls).size);
  const guides = urls.filter(url=>url.startsWith(root+'resources/') && url!==root+'resources/');
  assert.ok(guides.length>=7);
  for (const url of guides) {
    const path = url.slice(root.length);
    const html = read(path+'index.html');
    assert.ok(hub.includes('href="'+path.slice('resources/'.length)+'"'));
    assert.ok(html.includes('<link rel="canonical" href="'+url+'">'));
    assert.ok(html.includes('href="https://cagoooo.github.io/Akai/"'));
    const data = JSON.parse(html.match(/<script type="application\/ld\+json">([\s\S]+?)<\/script>/)[1]);
    const article = data['@graph'].find(e=>e['@type']==='TechArticle');
    assert.equal(article.url,url);
    assert.ok(html.includes('<h1>'+article.headline+'</h1>'));
    for (const text of ['llms.txt','llms-full.txt']) assert.ok(read(text).includes(url));
    for (const [,ref] of html.matchAll(/(?:src|href)="([^"]+)"/g)) {
      const target = new URL(ref,url);
      if (!target.href.startsWith(root)) continue;
      const file = target.pathname.slice('/exam-format-app/'.length);
      assert.ok(fs.existsSync(file && !file.endsWith('/') ? file : file+'index.html'), url+' '+ref);
    }
  }
});
