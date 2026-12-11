const {test} = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const html = fs.readFileSync('index.html','utf8');
const version = JSON.parse(fs.readFileSync('version.json','utf8')).version;
const sw = fs.readFileSync('sw.js','utf8');
test('page, visible version, manifest and worker agree', () => {
  assert.equal(html.match(/data-app-version="([^"]+)"/)[1],version);
  assert.equal(html.match(/<p class="version-tag">v([^<]+)<\/p>/)[1],version);
  assert.equal(sw.match(/const BUILD_VERSION = '([^']+)'/)[1],version);
});
async function simulate(remote) {
  const events={}, elements={}; let reloads=0, skips=0;
  const reg={waiting:null,installing:null,addEventListener(){},update:async()=>{}};
  const serviceWorker={controller:{},register:async()=>reg,addEventListener(){}};
  const body={appendChild(el){elements[el.id]=el; for(const id of ['sw-update-now','sw-update-dismiss']) elements[id]={addEventListener(_e,fn){this.fn=fn}};}};
  const document={documentElement:{dataset:{appVersion:version}},visibilityState:'visible',body,
    createElement:()=>({setAttribute(){},remove(){delete elements['sw-update-toast'];}}),getElementById:id=>elements[id]||null,
    addEventListener:(name,fn)=>events['document:'+name]=fn};
  const window={addEventListener:(name,fn)=>events[name]=fn,location:{reload(){reloads++}}};
  const context={navigator:{serviceWorker},document,window,fetch:async()=>({ok:true,json:async()=>({version:remote})}),
    setTimeout:()=>{},setInterval:()=>{},console,Date};
  vm.runInNewContext(fs.readFileSync('static/sw-update.js','utf8'),context);
  await events.load(); await new Promise(setImmediate); await events.focus();
  return {elements,events,reloads,skips};
}
test('matching current release remains quiet on focus',async()=>{const r=await simulate(version);assert.equal(r.elements['sw-update-toast'],undefined)});
test('new release still prompts on focus',async()=>{const r=await simulate('2099.01.01-1');assert.ok(r.elements['sw-update-toast'])});
