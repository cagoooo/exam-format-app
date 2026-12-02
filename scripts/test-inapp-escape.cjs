const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

function simulate(html, ua, url, initial = {}) {
  const code = [...html.matchAll(/<script\b[^>]*>([\s\S]*?)<\/script>/gi)].map(m => m[1]).find(s => s.includes('iabEscapeTried') && s.includes('openExternalBrowser'));
  assert.ok(code, '缺少防護腳本');
  const original = new URL(url), navigation = [], ready = [], timers = [], nodes = {};
  const values = new Map(Object.entries(initial));
  const location = {host:original.host, pathname:original.pathname, search:original.search, hash:original.hash, protocol:original.protocol, href:original.href, replace: url => navigation.push(url)};
  const context = {navigator:{userAgent:ua}, location:new Proxy(location,{set(obj,key,value){if(key==='href') navigation.push(value); obj[key]=value; return true;}}), sessionStorage:{getItem:k => values.get(k) || null,setItem:(k,v) => values.set(k,v)},setTimeout:fn => timers.push(fn),document:{addEventListener:(name,fn) => {if(name==='DOMContentLoaded') ready.push(fn);},createElement:() => ({style:{},setAttribute(){},remove(){}}),getElementById:id => nodes[id] || (id==='inapp-guide-dismiss' ? {addEventListener(){}} : null),body:{appendChild:el => {nodes[el.id]=el;},insertBefore:el => {nodes[el.id]=el;}}}};
  context.window=context; vm.runInNewContext(code,context); const before=navigation.slice(); ready.forEach(fn=>fn()); timers.forEach(fn=>fn()); return {navigation,before,nodes};
}
const href='https://cagoooo.github.io/exam-format-app/?x=1#test';
const android='Mozilla/5.0 (Linux; Android 14) Chrome/129 Mobile Safari/537.36 ';
const iphone='Mozilla/5.0 (iPhone; CPU iPhone OS 18_0) AppleWebKit/605 Mobile ';
for (const file of ['index.html','templates/index.html']) {
 const html=fs.readFileSync(file,'utf8'); let r;
 r=simulate(html,android+'[FB_IAB/FB4A;FBAV/480]',href); assert.equal(r.before.length,0); assert.ok(r.nodes['inapp-browser-guide']); assert.match(r.navigation[0],/^intent:\/\//); assert.ok(r.navigation[0].includes('x=1#test#Intent;')); assert.ok(r.navigation[0].includes('iabEscape%3D1'));
 r=simulate(html,iphone+'[FBAN/FBIOS;FBAV/480]',href); assert.equal(r.navigation.length,0); assert.ok(r.nodes['inapp-browser-guide']); assert.ok(!r.nodes['inapp-browser-guide'].innerHTML.includes('inapp-open-chrome'));
 r=simulate(html,android+'Line/14.0',href); assert.equal(r.navigation[0], 'https://cagoooo.github.io/exam-format-app/?x=1&openExternalBrowser=1#test');
 r=simulate(html,iphone+'Line/14.0',href.replace('?x=1','?x=1&openExternalBrowser=1')); assert.equal(r.navigation.length,0); assert.ok(r.nodes['inapp-browser-guide']); assert.ok(r.nodes['inapp-browser-guide'].innerHTML.includes('LINE'));
 r=simulate(html,android+'[FB_IAB/FB4A]',href.replace('?x=1','?x=1&iabEscape=1')); assert.equal(r.navigation.length,0); assert.ok(r.nodes['inapp-browser-guide']);
 r=simulate(html,android+'[FB_IAB/FB4A]',href,{iabEscapeTried:'1'}); assert.equal(r.navigation.length,0); assert.ok(r.nodes['inapp-browser-guide']);
 r=simulate(html,iphone+'Instagram Barcelona',href); assert.ok(r.nodes['inapp-browser-guide'].innerHTML.includes('Threads'));
 r=simulate(html,android,href); assert.equal(r.navigation.length,0); assert.equal(Object.keys(r.nodes).length,0);
 console.log(file + '：8 種內建瀏覽器情境通過');
}
