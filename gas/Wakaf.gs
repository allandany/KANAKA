/**
 * KANAKA — Wakaf.gs
 * Tiga tool pencatatan yang menjadi sumber Model A (bagian tempat ibadah, PM, Bazis, perwakafan) dan Model F7:
 *   - DATA RUMAH IBADAH : Masjid / Langgar / Musholla / PM per desa
 *   - DATA WAKAF        : tanah wakaf per desa (bidang, luas, status sertifikat / AIW)
 *   - DATA BAZIS        : Bazis tingkat Kabupaten / Kecamatan / Desa (ditata di halaman Wakaf)
 * Desa mengikuti daftar desa di Data KUA, jadi KUA lain otomatis memakai desanya sendiri.
 * Kolom "Tanggal" opsional: bila diisi, data hanya dihitung pada laporan yang periodenya berakhir pada atau setelah tanggal itu.
 * Kolom "Jumlah" / "Bidang" boleh lebih dari 1 untuk mencatat sekaligus beberapa unit (saldo awal).
 *
 * Memakai: getSpreadsheet_, getDataKua, rptDesaKey_, stokDate_, styleHeader_, normalizeHeader_.
 */

const TOOL_STATUS_WAKAF = ['BERSERTIFIKAT', 'BER AIW', 'BELUM AIW'];
const TOOL_TINGKAT_BAZIS = ['KABUPATEN', 'KECAMATAN', 'DESA'];
const TOOL_JENIS_IBADAH = ['MASJID', 'LANGGAR', 'MUSHOLLA', 'PM'];

const TOOL_DEFS = {
  wakaf: {sheet: 'DATA WAKAF', keys: ['tanggal', 'desa', 'nama', 'bidang', 'luas', 'status', 'keterangan'],
    headers: ['Tanggal', 'Desa', 'Nama / Lokasi', 'Bidang', 'Luas (m2)', 'Status', 'Keterangan', 'Waktu Input']},
  bazis: {sheet: 'DATA BAZIS', keys: ['tanggal', 'desa', 'tingkat', 'nama', 'jumlah', 'keterangan'],
    headers: ['Tanggal', 'Desa', 'Tingkat', 'Nama', 'Jumlah', 'Keterangan', 'Waktu Input']},
  ibadah: {sheet: 'DATA RUMAH IBADAH', keys: ['tanggal', 'desa', 'jenis', 'nama', 'jumlah', 'keterangan'],
    headers: ['Tanggal', 'Desa', 'Jenis', 'Nama', 'Jumlah', 'Keterangan', 'Waktu Input']}
};

function toolDef_(kind) {
  const d = TOOL_DEFS[kind];
  if (!d) throw new Error('Jenis tool tidak dikenal.');
  return d;
}

function toolDesaList_() {
  const kua = getDataKua();
  const out = [];
  for (let i = 1; i <= 60; i++) { const v = String(kua['desa' + i] || '').trim().toUpperCase(); if (v) out.push(v); }
  return out;
}

function ensureToolSheet_(ss, kind) {
  const def = toolDef_(kind);
  let sh = ss.getSheetByName(def.sheet);
  if (!sh) sh = ss.insertSheet(def.sheet);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, def.headers.length).setValues([def.headers]);
    try { styleHeader_(sh, def.headers.length); sh.setFrozenRows(1); } catch (e) {}
  }
  return sh;
}

function toolNum_(v) {
  if (typeof v === 'number') return v;
  let s = String(v == null ? '' : v).trim();
  if (!s) return NaN;
  if (/,/.test(s) && /\./.test(s)) s = s.replace(/\./g, '').replace(',', '.');   // 1.234,56
  else s = s.replace(',', '.');
  return Number(s);
}

function toolIso_(v) {
  const d = stokDate_(v);
  return d ? d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0') : '';
}

// ---------------------------------------------------------------- CRUD

/** Daftar catatan sebuah tool untuk halaman review/edit. */
function getToolRecords(kind) {
  const def = toolDef_(kind);
  const sh = ensureToolSheet_(getSpreadsheet_(), kind);
  const records = [];
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, def.headers.length).getValues().forEach((r, i) => {
      if (r.every(x => x === '' || x == null)) return;
      const rec = {row: i + 2};
      def.keys.forEach((k, ci) => { rec[k] = (k === 'tanggal') ? toolIso_(r[ci]) : (typeof r[ci] === 'number' ? r[ci] : String(r[ci] == null ? '' : r[ci])); });
      records.push(rec);
    });
  }
  return {desaList: toolDesaList_(), records: records};
}

function toolClean_(kind, data) {
  if (!data || typeof data !== 'object') throw new Error('Data tidak valid.');
  const desaList = toolDesaList_();
  if (!desaList.length) throw new Error('Daftar desa belum diisi di menu Data KUA.');
  const desa = rptDesaKey_(data.desa, desaList);
  if (!desa) throw new Error('Pilih desa yang ada di Data KUA.');
  const tanggal = String(data.tanggal || '').trim();
  if (tanggal && !stokDate_(tanggal)) throw new Error('Tanggal tidak valid.');
  const out = {tanggal: tanggal ? toolIso_(tanggal) : '', desa: desa, nama: String(data.nama || '').trim(), keterangan: String(data.keterangan || '').trim()};
  if (kind === 'wakaf') {
    const bidang = Math.floor(toolNum_(data.bidang === '' || data.bidang == null ? 1 : data.bidang));
    const luas = toolNum_(data.luas === '' || data.luas == null ? 0 : data.luas);
    const status = String(data.status || '').toUpperCase().trim();
    if (!(bidang >= 1)) throw new Error('Jumlah bidang minimal 1.');
    if (!(luas >= 0)) throw new Error('Luas tidak valid.');
    if (TOOL_STATUS_WAKAF.indexOf(status) < 0) throw new Error('Pilih status tanah wakaf.');
    out.bidang = bidang; out.luas = Math.round(luas * 100) / 100; out.status = status;
  } else {
    const jumlah = Math.floor(toolNum_(data.jumlah === '' || data.jumlah == null ? 1 : data.jumlah));
    if (!(jumlah >= 1)) throw new Error('Jumlah minimal 1.');
    out.jumlah = jumlah;
    if (kind === 'bazis') {
      const t = String(data.tingkat || '').toUpperCase().trim();
      if (TOOL_TINGKAT_BAZIS.indexOf(t) < 0) throw new Error('Pilih tingkat Bazis.');
      out.tingkat = t;
    } else {
      const j = String(data.jenis || '').toUpperCase().trim();
      if (TOOL_JENIS_IBADAH.indexOf(j) < 0) throw new Error('Pilih jenis rumah ibadah.');
      out.jenis = j;
    }
  }
  return out;
}

function toolRowValues_(kind, c, waktu) {
  const def = toolDef_(kind);
  return def.keys.map(k => c[k] === undefined ? '' : c[k]).concat([waktu || new Date()]);
}

function saveToolRecord(kind, data, row) {
  const def = toolDef_(kind);
  const c = toolClean_(kind, data);
  const sh = ensureToolSheet_(getSpreadsheet_(), kind);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    let r = Number(row) || 0, waktu = null;
    if (r) {
      if (r < 2 || r > sh.getLastRow()) throw new Error('Data tidak ditemukan; muat ulang daftar.');
      waktu = sh.getRange(r, def.headers.length).getValue();
    } else r = sh.getLastRow() + 1;
    sh.getRange(r, 1, 1, 1).setNumberFormat('@');
    sh.getRange(r, 1, 1, def.headers.length).setValues([toolRowValues_(kind, c, waktu)]);
  } finally { lock.releaseLock(); }
  return {success: true, message: Number(row) ? 'Perubahan disimpan.' : 'Data berhasil ditambahkan.'};
}

function deleteToolRecord(kind, row) {
  const def = toolDef_(kind);
  const r = Number(row);
  if (!Number.isInteger(r) || r < 2) throw new Error('Baris tidak valid.');
  const sh = ensureToolSheet_(getSpreadsheet_(), kind);
  if (r > sh.getLastRow()) throw new Error('Data tidak ditemukan; muat ulang daftar.');
  sh.deleteRow(r);
  return {success: true, message: 'Data dihapus.'};
}

// ---------------------------------------------------------------- agregasi untuk laporan

/**
 * Hitung per desa sampai tanggal akhir periode (end). Catatan tanpa tanggal selalu ikut dihitung.
 * Hasil: {wakaf:{DESA:{sert:[bidang,luas], aiw:[..], belum:[..]}}, bazis:{DESA:{KABUPATEN,KECAMATAN,DESA}}, ibadah:{DESA:{MASJID,..}}, has:{wakaf,bazis,ibadah}}
 */
function toolAggregate_(ss, desaList, end) {
  const res = {wakaf: {}, bazis: {}, ibadah: {}, has: {wakaf: false, bazis: false, ibadah: false}};
  ['wakaf', 'bazis', 'ibadah'].forEach(kind => {
    const def = TOOL_DEFS[kind];
    const sh = ss.getSheetByName(def.sheet);
    if (!sh || sh.getLastRow() < 2) return;
    sh.getRange(2, 1, sh.getLastRow() - 1, def.headers.length).getValues().forEach(r => {
      if (r.every(x => x === '' || x == null)) return;
      const rec = {}; def.keys.forEach((k, i) => { rec[k] = r[i]; });
      const d = stokDate_(rec.tanggal);
      if (d && end && d > end) return;
      const desa = rptDesaKey_(rec.desa, desaList); if (!desa) return;
      if (kind === 'wakaf') {
        const st = String(rec.status || '').toUpperCase().trim();
        const slot = st === 'BERSERTIFIKAT' ? 'sert' : st === 'BER AIW' ? 'aiw' : st === 'BELUM AIW' ? 'belum' : null; if (!slot) return;
        const o = res.wakaf[desa] = res.wakaf[desa] || {sert: [0, 0], aiw: [0, 0], belum: [0, 0]};
        o[slot][0] += Number(rec.bidang) || 0; o[slot][1] += Number(rec.luas) || 0;
        res.has.wakaf = true;
      } else if (kind === 'bazis') {
        const t = String(rec.tingkat || '').toUpperCase().trim(); if (TOOL_TINGKAT_BAZIS.indexOf(t) < 0) return;
        const o = res.bazis[desa] = res.bazis[desa] || {KABUPATEN: 0, KECAMATAN: 0, DESA: 0};
        o[t] += Number(rec.jumlah) || 0; res.has.bazis = true;
      } else {
        const j = String(rec.jenis || '').toUpperCase().trim(); if (TOOL_JENIS_IBADAH.indexOf(j) < 0) return;
        const o = res.ibadah[desa] = res.ibadah[desa] || {MASJID: 0, LANGGAR: 0, MUSHOLLA: 0, PM: 0};
        o[j] += Number(rec.jumlah) || 0; res.has.ibadah = true;
      }
    });
  });
  return res;
}

// ---------------------------------------------------------------- saldo awal

/** Pindahkan isi sheet DATA DESA lama (masjid, langgar, musholla, PM, Bazis) menjadi catatan di tool. Hanya bila tool masih kosong. */
function importToolFromDataDesa() {
  const ss = getSpreadsheet_();
  const old = ss.getSheetByName('DATA DESA');
  if (!old || old.getLastRow() < 2) throw new Error('Sheet DATA DESA lama tidak ditemukan.');
  const desaList = toolDesaList_();
  const ib = ensureToolSheet_(ss, 'ibadah'), bz = ensureToolSheet_(ss, 'bazis');
  if (ib.getLastRow() > 1 || bz.getLastRow() > 1) throw new Error('Tool Rumah Ibadah/Bazis sudah berisi data. Impor dibatalkan agar tidak ganda.');
  const ibRows = [], bzRows = [], skipped = [];
  const label = 'Saldo awal (dari DATA DESA)';
  old.getDataRange().getValues().slice(1).forEach(r => {
    const desa = rptDesaKey_(r[0], desaList);
    if (!desa) { if (String(r[0] || '').trim()) skipped.push(String(r[0]).trim()); return; }
    [['MASJID', r[1]], ['LANGGAR', r[2]], ['MUSHOLLA', r[3]], ['PM', r[4]]].forEach(([j, n]) => { n = Math.floor(Number(n) || 0); if (n > 0) ibRows.push(['', desa, j, label, n, '', new Date()]); });
    [['KABUPATEN', r[5]], ['KECAMATAN', r[6]], ['DESA', r[7]]].forEach(([t, n]) => { n = Math.floor(Number(n) || 0); if (n > 0) bzRows.push(['', desa, t, label, n, '', new Date()]); });
  });
  if (ibRows.length) ib.getRange(2, 1, ibRows.length, 7).setValues(ibRows);
  if (bzRows.length) bz.getRange(2, 1, bzRows.length, 7).setValues(bzRows);
  return {success: true, message: 'Dipindahkan: ' + ibRows.length + ' catatan rumah ibadah dan ' + bzRows.length + ' catatan Bazis.' + (skipped.length ? ' Desa tidak ada di Data KUA, dilewati: ' + skipped.join(', ') + '.' : '')};
}

// Saldo awal tanah wakaf KUA Slahung dari contoh Model F7 Oktober 2026: [desa, bidang sertifikat, luas, bidang AIW, luas]
const TOOL_WAKAF_SEED_SLAHUNG = [
  ['TUGUREJO', 9, 2121.00, 22, 4769.10], ['SENEPO', 1, 130.00, 16, 5687.00], ['SLAHUNG', 40, 7915.50, 8, 11322.10],
  ['CALUK', 0, 0, 7, 2010.40], ['BROTO', 3, 684.00, 5, 3811.00], ['MENGGARE', 0, 0, 4, 1512.00],
  ['WATES', 12, 2632.00, 19, 3789.00], ['KAMBENG', 6, 4733.00, 11, 4438.23], ['NGILO-ILO', 12, 3435.90, 19, 10239.35],
  ['DURI', 3, 1093.00, 23, 6729.30], ['NGLONING', 3, 3227.50, 2, 439.63], ['PLANCUNGAN', 1, 3269.00, 8, 1628.26],
  ['JEBENG', 2, 636.60, 13, 1892.15], ['GALAK', 3, 4385.00, 8, 2479.98], ['TRUNENG', 2, 982.50, 4, 760.25],
  ['SIMO', 6, 532.00, 9, 4139.35], ['CRABAK', 4, 664.00, 10, 5638.51], ['MOJOPITU', 2, 708.00, 5, 1526.40],
  ['GUNDIK', 4, 2620.00, 15, 13213.62], ['NAILAN', 5, 5444.00, 6, 14850.00], ['GOMBANG', 3, 2155.00, 3, 1265.40],
  ['JANTI', 6, 4427.00, 17, 4639.67]
];

function seedWakafSlahung() {
  if (!/slahung/i.test(String(getDataKua().kuaKecamatan || ''))) throw new Error('Saldo awal contoh ini khusus KUA Slahung.');
  const ss = getSpreadsheet_();
  const sh = ensureToolSheet_(ss, 'wakaf');
  if (sh.getLastRow() > 1) throw new Error('Tool Wakaf sudah berisi data. Saldo awal dibatalkan agar tidak ganda.');
  const desaList = toolDesaList_(), rows = [], skipped = [];
  const label = 'Saldo awal (contoh F7 Oktober 2026)';
  TOOL_WAKAF_SEED_SLAHUNG.forEach(s => {
    const desa = rptDesaKey_(s[0], desaList);
    if (!desa) { skipped.push(s[0]); return; }
    if (s[1] > 0) rows.push(['', desa, label, s[1], s[2], 'BERSERTIFIKAT', '', new Date()]);
    if (s[3] > 0) rows.push(['', desa, label, s[3], s[4], 'BER AIW', '', new Date()]);
  });
  if (rows.length) sh.getRange(2, 1, rows.length, 8).setValues(rows);
  return {success: true, message: rows.length + ' catatan saldo awal dimasukkan.' + (skipped.length ? ' Desa tidak ada di Data KUA, dilewati: ' + skipped.join(', ') + '.' : '')};
}
