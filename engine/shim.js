// Mesin pengganti Google Apps Script: menyediakan SpreadsheetApp, LockService, Utilities, dll.
// Data disimpan di satu berkas JSON di komputer pengguna (ditulis atomik, dengan cadangan harian).
const fs = require('fs');
const path = require('path');

const MAXROWS = 5000, MAXCOLS = 60;

function pad(n, l = 2) { return String(n).padStart(l, '0'); }
function formatDate(d, tz, fmt) {
  const M = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];
  const map = {yyyy: d.getFullYear(), MMMM: M[d.getMonth()], MM: pad(d.getMonth() + 1), dd: pad(d.getDate()), HH: pad(d.getHours()), mm: pad(d.getMinutes()), ss: pad(d.getSeconds()), yy: pad(d.getFullYear() % 100), M: d.getMonth() + 1, d: d.getDate()};
  return String(fmt).replace(/yyyy|MMMM|MM|dd|HH|mm|ss|yy|M|d/g, t => map[t]);
}

class Store {
  constructor(file) { this.file = file; this.data = {sheets: []}; this.timer = null; this.load(); }
  load() {
    try {
      const raw = fs.readFileSync(this.file, 'utf8');
      this.data = JSON.parse(raw, (k, v) => (v && typeof v === 'object' && v.$d ? new Date(v.$d) : v));
    } catch (e) { if (e.code !== 'ENOENT') { try { fs.copyFileSync(this.file, this.file + '.rusak-' + Date.now()); } catch (_) {} } this.data = {sheets: []}; }
  }
  save() { clearTimeout(this.timer); this.timer = setTimeout(() => this.flush(), 400); }
  flush() {
    clearTimeout(this.timer);
    const tmp = this.file + '.tmp';
    fs.mkdirSync(path.dirname(this.file), {recursive: true});
    fs.writeFileSync(tmp, JSON.stringify(this.data, (k, v) => (v instanceof Date ? {$d: v.toISOString()} : v)));
    fs.renameSync(tmp, this.file);
  }
  backupDaily(dir, keep = 30) {
    try {
      fs.mkdirSync(dir, {recursive: true});
      const name = 'kanaka-' + formatDate(new Date(), '', 'yyyy-MM-dd') + '.json', dst = path.join(dir, name);
      if (!fs.existsSync(dst) && fs.existsSync(this.file)) fs.copyFileSync(this.file, dst);
      const all = fs.readdirSync(dir).filter(f => /^kanaka-\d{4}-\d{2}-\d{2}\.json$/.test(f)).sort();
      all.slice(0, Math.max(0, all.length - keep)).forEach(f => fs.unlinkSync(path.join(dir, f)));
    } catch (e) { /* cadangan bersifat best-effort */ }
  }
}

const isEmpty = v => v === '' || v === null || v === undefined;
const toDisplay = v => (isEmpty(v) ? '' : v instanceof Date ? formatDate(v, '', 'yyyy-MM-dd') : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v));

class Range {
  constructor(sheet, r, c, nr, nc) { this.sh = sheet; this.r = r; this.c = c; this.nr = nr; this.nc = nc; }
  _cell(i, j) { const row = this.sh.rows[this.r - 1 + i]; const v = row ? row[this.c - 1 + j] : undefined; return v === undefined ? '' : v; }
  getValues() { const o = []; for (let i = 0; i < this.nr; i++) { const row = []; for (let j = 0; j < this.nc; j++) row.push(this._cell(i, j)); o.push(row); } return o; }
  getDisplayValues() { return this.getValues().map(r => r.map(toDisplay)); }
  getValue() { return this._cell(0, 0); }
  getDisplayValue() { return toDisplay(this._cell(0, 0)); }
  setValues(vals) {
    if (!Array.isArray(vals) || vals.length !== this.nr || (vals[0] || []).length !== this.nc) throw new Error('Jumlah baris/kolom data tidak sama dengan jangkauan (' + this.nr + 'x' + this.nc + ').');
    for (let i = 0; i < this.nr; i++) {
      const ri = this.r - 1 + i; while (this.sh.rows.length <= ri) this.sh.rows.push([]);
      const row = this.sh.rows[ri];
      for (let j = 0; j < this.nc; j++) { const ci = this.c - 1 + j; while (row.length <= ci) row.push(''); const v = vals[i][j]; row[ci] = v === undefined || v === null ? '' : v; }
    }
    this.sh.touch(); return this;
  }
  setValue(v) { const a = []; for (let i = 0; i < this.nr; i++) a.push(new Array(this.nc).fill(v)); return this.setValues(a); }
  clearContents() { return this.clearContent(); }
  clear() { return this.clearContent(); }
  clearContent() { for (let i = 0; i < this.nr; i++) { const row = this.sh.rows[this.r - 1 + i]; if (!row) continue; for (let j = 0; j < this.nc; j++) if (this.c - 1 + j < row.length) row[this.c - 1 + j] = ''; } this.sh.touch(); return this; }
}
['setNumberFormat', 'setNumberFormats', 'setFontWeight', 'setFontColor', 'setBackground', 'setWrap', 'setHorizontalAlignment', 'setVerticalAlignment', 'setFontSize', 'setFontFamily', 'setBorder', 'merge'].forEach(m => { Range.prototype[m] = function () { return this; }; });

class Sheet {
  constructor(store, o) { this.store = store; this.o = o; this.rows = o.rows; }
  touch() { this.store.save(); }
  getName() { return this.o.name; }
  getLastRow() { for (let i = this.rows.length - 1; i >= 0; i--) if (this.rows[i].some(v => !isEmpty(v))) return i + 1; return 0; }
  getLastColumn() { let m = 0; this.rows.forEach(r => { for (let j = r.length - 1; j >= m; j--) if (!isEmpty(r[j])) { m = j + 1; break; } }); return m; }
  getMaxRows() { return Math.max(MAXROWS, this.rows.length); }
  getMaxColumns() { return MAXCOLS; }
  getRange(r, c, nr, nc) {
    if (typeof r === 'string') throw new Error('Notasi A1 belum didukung: ' + r);
    return new Range(this, r, c || 1, nr || 1, nc || 1);
  }
  getDataRange() { return new Range(this, 1, 1, Math.max(1, this.getLastRow()), Math.max(1, this.getLastColumn())); }
  appendRow(vals) { const r = this.getLastRow() + 1; this.getRange(r, 1, 1, vals.length).setValues([vals]); return this; }
  clearContents() { this.rows.length = 0; this.touch(); return this; }
  clear() { return this.clearContents(); }
  deleteRow(i) { this.rows.splice(i - 1, 1); this.touch(); return this; }
  deleteRows(i, n) { this.rows.splice(i - 1, n); this.touch(); return this; }
  insertRowsAfter(i, n) { for (let k = 0; k < n; k++) this.rows.splice(i, 0, []); this.touch(); return this; }
  insertRowBefore(i) { this.rows.splice(i - 1, 0, []); this.touch(); return this; }
  setFrozenRows() { return this; } setColumnWidth() { return this; } setRowHeight() { return this; } autoResizeColumns() { return this; } setTabColor() { return this; } hideSheet() { return this; } showSheet() { return this; }
}

class Spreadsheet {
  constructor(store) { this.store = store; }
  _wrap(o) { if (!o._w) Object.defineProperty(o, '_w', {value: new Sheet(this.store, o), enumerable: false}); return o._w; }
  getSheets() { return this.store.data.sheets.map(o => this._wrap(o)); }
  getSheetByName(n) { const o = this.store.data.sheets.find(s => s.name === n); return o ? this._wrap(o) : null; }
  insertSheet(n) { if (this.getSheetByName(n)) throw new Error('Sheet dengan nama "' + n + '" sudah ada.'); const o = {name: n, rows: []}; this.store.data.sheets.push(o); this.store.save(); return this._wrap(o); }
  deleteSheet(sh) { const i = this.store.data.sheets.indexOf(sh.o); if (i >= 0) this.store.data.sheets.splice(i, 1); this.store.save(); }
  getName() { return 'KANAKA'; }
  getId() { return 'lokal'; }
  getUrl() { return ''; }
  getSpreadsheetTimeZone() { return 'Asia/Jakarta'; }
}

function createEnv(dataDir) {
  const store = new Store(path.join(dataDir, 'kanaka-data.json'));
  const ss = new Spreadsheet(store);
  store.backupDaily(path.join(dataDir, 'cadangan'));
  const logs = [];
  const env = {
    SpreadsheetApp: {
      openById: () => ss, openByUrl: () => { throw new Error('Fitur ini memerlukan Google Sheets dan tidak tersedia di aplikasi desktop.'); },
      getActiveSpreadsheet: () => ss, getActive: () => ss, flush: () => store.flush()
    },
    LockService: {getScriptLock: () => ({waitLock() {}, tryLock: () => true, releaseLock() {}, hasLock: () => true}), getDocumentLock() { return this.getScriptLock(); }},
    Utilities: {formatDate: formatDate, sleep() {}, getUuid: () => require('crypto').randomUUID()},
    Session: {getScriptTimeZone: () => 'Asia/Jakarta', getActiveUser: () => ({getEmail: () => ''})},
    Logger: {log: (...a) => logs.push(a.join(' '))},
    PropertiesService: (() => { const m = store.data.props || (store.data.props = {}); const o = {getProperty: k => (k in m ? m[k] : null), setProperty: (k, v) => { m[k] = String(v); store.save(); return o; }, deleteProperty: k => { delete m[k]; store.save(); return o; }}; return {getScriptProperties: () => o, getUserProperties: () => o, getDocumentProperties: () => o}; })(),
    CacheService: (() => { const m = {}; const o = {get: k => (k in m ? m[k] : null), put: (k, v) => { m[k] = v; }, remove: k => { delete m[k]; }}; return {getScriptCache: () => o, getUserCache: () => o}; })(),
    UrlFetchApp: {fetch: () => { throw new Error('Akses internet melalui UrlFetchApp tidak tersedia di aplikasi desktop.'); }}
  };
  return {env, store, ss, logs};
}

module.exports = {createEnv, Store, formatDate};
