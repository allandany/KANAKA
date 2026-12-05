// Memuat berkas .gs KANAKA apa adanya dan menjalankannya dengan shim Google Apps Script.
const fs = require('fs');
const path = require('path');
const {createEnv} = require('./shim');

const VENDOR = {
  'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js': 'kanaka://app/vendor/xlsx.full.min.js',
  'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js': 'kanaka://app/vendor/pdf.min.js',
  'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js': 'kanaka://app/vendor/pdf.worker.min.js'
};

const BRIDGE = `<script>(function(){
function mk(ok,fail){return new Proxy({},{get:function(t,name){
 if(name==='withSuccessHandler')return function(f){return mk(f,fail)};
 if(name==='withFailureHandler')return function(f){return mk(ok,f)};
 if(name==='withUserObject')return function(){return mk(ok,fail)};
 return function(){var args=Array.prototype.slice.call(arguments);
  window.__kanakaBridge.call(name,args).then(function(r){
   if(r.ok){if(ok)ok(r.r)}else{if(fail)fail(new Error(r.e));else console.error(r.e)}
  },function(e){if(fail)fail(new Error(String(e&&e.message||e)))})}}})}
window.google={script:{run:mk(null,null)}};
var _open=window.open;
window.open=function(u){
 if(u&&u!==''&&u!=='about:blank')return _open.apply(window,arguments);
 var buf=[];var w={document:{write:function(h){buf.push(String(h))},writeln:function(h){buf.push(String(h)+' ')},close:function(){}},focus:function(){},close:function(){},
  print:function(){var h=buf.join('');if(window.__kanakaBridge&&window.__kanakaBridge.preview)window.__kanakaBridge.preview(h).then(function(r){if(r&&!r.ok&&window.showToast)window.showToast('Gagal membuat pratinjau: '+r.e,'error')})}};
 return w;
};
document.addEventListener('DOMContentLoaded',function(){var i=document.querySelector('input[name=linkL2Usia]');if(i){var g=i.closest('.form-grid');if(g){var p=g.previousElementSibling,t=p&&p.previousElementSibling;[t,p,g].forEach(function(e){e&&(e.style.display='none')})}}var b=document.querySelector('.l2s-box');if(b)b.style.display='none'});})();</script>`;

function loadGas(gasDir, dataDir) {
  const {env, store, ss, logs} = createEnv(dataDir);
  const read = n => fs.readFileSync(path.join(gasDir, n + '.html'), 'utf8');
  const applyVendor = s => Object.keys(VENDOR).reduce((a, k) => a.split(k).join(VENDOR[k]), s);
  env.HtmlService = {
    createHtmlOutputFromFile: n => ({getContent: () => applyVendor(read(n))}),
    createTemplateFromFile: n => ({evaluate: () => ({getContent: () => applyVendor(read(n)).replace(/<\?!=\s*include\('([A-Za-z0-9_]+)'\);?\s*\?>/g, (m, f) => applyVendor(read(f)))})})
  };
  const names = Object.keys(env);
  const files = fs.readdirSync(gasDir).filter(f => f.endsWith('.gs')).sort();
  const src = files.map(f => '\n// ---- ' + f + '\n' + fs.readFileSync(path.join(gasDir, f), 'utf8')).join('\n');
  const body = src + `
;return function __call(n, a) {
  if (!/^[A-Za-z][A-Za-z0-9]*$/.test(n)) throw new Error('Nama fungsi tidak valid.');
  let f; try { f = eval(n); } catch (e) { throw new Error('Fungsi tidak ditemukan: ' + n); }
  if (typeof f !== 'function') throw new Error('Fungsi tidak ditemukan: ' + n);
  return f.apply(null, a || []);
};`;
  const call = new Function(...names, body)(...names.map(k => env[k]));
  const sanitize = r => (r === undefined ? null : JSON.parse(JSON.stringify(r)));
  // Susunan awal (sheet bawaan) saat pertama kali dijalankan.
  if (!store.data.sheets.length) { try { call('setupKanaka', []); } catch (e) { logs.push('setup: ' + e.message); } store.flush(); }
  return {
    call: (fn, args) => sanitize(call(fn, args)),
    page: () => BRIDGE_HTML(env.HtmlService.createTemplateFromFile('Index').evaluate().getContent()),
    store, logs
  };
}
function BRIDGE_HTML(html) { return html.replace(/<head>/i, '<head>' + BRIDGE); }

module.exports = {loadGas, VENDOR};
