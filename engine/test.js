const os = require('os'), path = require('path'), fs = require('fs');
const {loadGas} = require('./loader');
const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'kanaka-'));
const g = loadGas(path.join(__dirname, '..', 'gas'), dir);
const ok = (n, c) => console.log((c ? 'OK   ' : 'FAIL ') + n);
ok('sheets dibuat saat pertama', g.store.data.sheets.length > 0);
console.log('sheets:', g.store.data.sheets.map(s => s.name).join(', '));
const html = g.page(); ok('halaman memuat bridge & tanpa scriptlet', /__kanakaBridge/.test(html) && !/<\?!=/.test(html) && !/cdn\.jsdelivr|cdnjs/.test(html));
console.log('html bytes', html.length);
try { g.call('saveDataKua', [{kuaKecamatan: 'SLAHUNG', kabupatenKota: 'PONOROGO', provinsi: 'JAWA TIMUR', namaKepalaKua: 'NUR KOLIS', desa1: 'CRABAK', desa2: 'SLAHUNG', linkL2Usia: ''}]); } catch (e) { console.log('saveDataKua err', e.message); }
const d = g.call('getDataKua', []); ok('Data KUA tersimpan', d.kuaKecamatan === 'SLAHUNG' && d.desa1 === 'CRABAK');
// BOP
try {
  g.call('saveBopAnggaran', [{tahun: 2027, total: '12.000.000', bulan: new Array(12).fill(1000000)}]);
  let b = g.call('getBopData', ['2027-03']); ok('BOP dana otomatis dari anggaran', b.totals && b.anggaranBulan === 1000000);
  g.call('saveBopItem', [{periode: '2027-03', jenis: 'BELANJA', akun: '522111', uraian: 'Listrik', tanggal: '2027-03-05', toko: 'X', jumlah: '200.000', noBukti: 1}]);
  b = g.call('getBopData', ['2027-03']); ok('BOP saldo', JSON.stringify(b.totals).includes('800000'));
  const doc = g.call('getBopDokumen', ['2027-03']); ok('BOP dokumen', !!doc && !!doc.ledger);
} catch (e) { console.log('BOP err', e.stack.split('\n').slice(0, 3).join(' | ')); }
// laporan: isi MASTER DATA langsung lalu bundle
try {
  const ss = g.store; const sh = g.store.data.sheets.find(s => s.name === 'MASTER DATA');
  console.log('MASTER DATA ada:', !!sh, sh ? sh.rows.length : '');
  const r = g.call('getReportBundle', [{type: 'bulanan', year: '2026', start: '2026-10-01', end: '2026-10-31', issued: '2026-11-09', reports: ['l2usia', 'bawahumur', 'l1']}]);
  ok('bundle laporan', r && r.data && r.data.l2usia && r.data.bawahumur);
  console.log('warnings:', (r.warnings || []).slice(0, 3));
} catch (e) { console.log('bundle err', e.stack.split('\n').slice(0, 3).join(' | ')); }
try { const c = g.call('getMarriageCalendar', [2026, 10]); ok('kalender', !!c); } catch (e) { console.log('cal err', e.message); }
try { const p = g.call('getMasterDataPreview', ['']); ok('preview master', !!p); } catch (e) { console.log('prev err', e.message); }
try { g.call('getStokData', []); console.log('stok ok'); } catch (e) { console.log('stok:', e.message.slice(0, 100)); }
g.store.flush(); ok('berkas data ditulis', fs.existsSync(path.join(dir, 'kanaka-data.json')));
const jsSrc = fs.readFileSync(path.join(__dirname, '..', 'gas', 'JS.html'), 'utf8');
const re = /google\.script\.run(?:\s*\.\s*with\w+\((?:[^()]|\((?:[^()]|\([^()]*\))*\))*\))*\s*\.\s*(\w+)\(/g;
const used = [...new Set([...jsSrc.matchAll(re)].map(m => m[1]))].filter(n => !/^with/.test(n));
const missing = used.filter(n => { try { g.call(n, []); return false; } catch (e) { return /^Fungsi tidak ditemukan/.test(e.message); } });
console.log('fungsi klien dicek:', used.length, '| tidak ditemukan:', missing);
