/**
 * Kirim L.2 Usia ke spreadsheet rekap kabupaten.
 * Baris KUA di tab bulan yang sesuai diisi (kolom C..K): Jumlah Perkawinan + 8 kolom usia (laki-laki & perempuan).
 * Link spreadsheet disimpan di Data KUA (kunci linkL2Usia) dan diganti tiap tahun.
 */
const L2S_BULAN = [['JAN', 'JANUARI'], ['FEB', 'PEB', 'FEBRUARI', 'PEBRUARI'], ['MAR', 'MART', 'MARET'], ['APR', 'APRIL'], ['MEI'], ['JUN', 'JUNI'], ['JUL', 'JULI'],
  ['AGU', 'AGS', 'AGT', 'AGUSTUS'], ['SEP', 'SEPT', 'SEPTEMBER'], ['OKT', 'OKTOBER'], ['NOV', 'NOP', 'NOPEMBER', 'NOVEMBER'], ['DES', 'DESEMBER']];

function l2sNorm_(s) { return String(s || '').toUpperCase().replace(/\b(KUA|KECAMATAN|KEC)\b/g, ' ').replace(/[^A-Z0-9]/g, ''); }

function l2sFindTab_(ss, year, monthIdx) {
  const alias = L2S_BULAN[monthIdx];
  const hits = ss.getSheets().filter(sh => {
    const name = sh.getName().toUpperCase(); if (name.indexOf(String(year)) < 0) return false;
    const tok = (name.match(/[A-Z]+/) || [''])[0]; return alias.indexOf(tok) >= 0;
  });
  return hits[0] || null;
}

function l2sFindRow_(sh, kec) {
  const n = Math.min(sh.getLastRow(), 80); if (n < 1) return 0;
  const col = sh.getRange(1, 2, n, 1).getValues();
  for (let i = 0; i < col.length; i++) if (l2sNorm_(col[i][0]) === kec) return i + 1;
  return 0;
}

/** apply=false: pratinjau (angka baru vs lama). apply=true: tulis ke spreadsheet. */
function kirimL2Usia(config, apply) {
  config = config || {};
  if (config.type !== 'bulanan') throw new Error('Pilih periode "Bulanan" untuk mengirim L.2 Usia.');
  const kua = getDataKua();
  const link = String(kua.linkL2Usia || '').trim();
  if (!link) throw new Error('Link spreadsheet L.2 Usia belum diisi di menu Data KUA.');
  const kec = l2sNorm_(kua.kuaKecamatan);
  if (!kec) throw new Error('Nama KUA/kecamatan belum diisi di Data KUA.');
  const ctx = rptContext_(config);
  const start = isoToDate_(config.start), year = start.getFullYear(), mi = start.getMonth();
  const data = rptL2Usia_(ctx);
  const baru = data.total.map(Number); // [jumlah, L(-19,19-21,21-30,30+), P(...)]
  let ss;
  try { ss = /^https?:/i.test(link) ? SpreadsheetApp.openByUrl(link) : SpreadsheetApp.openById(link); }
  catch (e) { throw new Error('Spreadsheet L.2 tidak bisa dibuka. Pastikan akun pemilik KANAKA punya akses Editor. (' + e.message + ')'); }
  const sh = l2sFindTab_(ss, year, mi);
  if (!sh) throw new Error('Tab bulan ' + BULAN_ID_[mi] + ' ' + year + ' tidak ditemukan di spreadsheet L.2. Buat tab bulannya dulu (nama memuat singkatan bulan dan tahun, mis. "DES ' + year + '").');
  const row = l2sFindRow_(sh, kec);
  if (!row) throw new Error('Baris "' + kua.kuaKecamatan + '" tidak ditemukan di kolom B tab "' + sh.getName() + '".');
  const rng = sh.getRange(row, 3, 1, 9);
  const lama = rng.getDisplayValues()[0];
  const out = {tab: sh.getName(), baris: row, bulan: BULAN_ID_[mi] + ' ' + year, baru: baru, lama: lama, warnings: ctx.warnings.filter(w => /Umur/.test(w)), spreadsheet: ss.getName()};
  if (apply) { rng.setValues([baru]); out.tersimpan = true; }
  return out;
}
