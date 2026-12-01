/**
 * KANAKA — Stok.gs
 * Stok formulir buku nikah sebagai BUKU BESAR (ledger), bukan saldo berjalan.
 *
 *  - Yang dicatat user hanya STOK MASUK (sheet "STOK MASUK"): tiap kiriman/batch satu baris.
 *  - Pemakaian TIDAK diinput: dihitung otomatis dari MASTER DATA (akad) dan INPUT DUPLIKAT.
 *  - Karena dihitung ulang dari awal untuk setiap periode, laporan bulan lalu / triwulan / semester / tahun
 *    selalu konsisten, dan mengimpor ulang data tidak membuat stok berkurang dua kali.
 *
 * Aturan pemakaian:
 *  - Tiap akad: 1 N, 1 NB, 2 NA (dua nomor porporasi berurutan, dalam batch yang sama).
 *  - Tiap duplikat atau buku rusak (INPUT DUPLIKAT, kolom Jenis): 1 NA saja (tidak memakai N/NB).
 *  - Batch NA dipakai berurutan. Jika sisa batch tinggal 1 nomor, akad berikutnya pindah ke batch berikutnya,
 *    dan 1 nomor itu disimpan khusus untuk duplikat.
 *  - Duplikat lebih dulu memakai nomor sisa tunggal tersebut; bila tidak ada, memakai nomor berikutnya pada urutan.
 *  - Kolom MASUK pada laporan = saldo awal periode + stok yang masuk pada periode itu.
 *
 * Memakai: getSpreadsheet_, parseKanakaDate_, normalizeHeader_, rptDay_, styleHeader_.
 */

const STOCK_TYPES = ['N', 'NA', 'NB', 'DN', 'KN'];
const STOK_MASUK_SHEET = 'STOK MASUK';
const STOK_MASUK_HEADERS = ['Tanggal Masuk', 'Jenis', 'Jumlah', 'Seri', 'Porporasi Awal', 'Porporasi Akhir', 'Keterangan', 'Waktu Input'];

function ensureStokMasuk_(ss) {
  let sh = ss.getSheetByName(STOK_MASUK_SHEET);
  if (!sh) sh = ss.insertSheet(STOK_MASUK_SHEET);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, STOK_MASUK_HEADERS.length).setValues([STOK_MASUK_HEADERS]);
    try { styleHeader_(sh, STOK_MASUK_HEADERS.length); sh.setFrozenRows(1); } catch (e) {}
  }
  return sh;
}

function stokDate_(v) {
  if (v instanceof Date) return rptDay_(v);
  return rptDay_(parseKanakaDate_(v));
}
function stokNum_(v) { const n = parseInt(String(v == null ? '' : v).replace(/\D/g, ''), 10); return isNaN(n) ? null : n; }
function stokSeriText_(seri, a, b) { return seri + ' ' + a + '\ns.d\n' + seri + ' ' + b; }

// ---------------------------------------------------------------- input stok masuk

function getStockBatches() {
  const sh = ensureStokMasuk_(getSpreadsheet_());
  if (sh.getLastRow() < 2) return [];
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, STOK_MASUK_HEADERS.length).getValues();
  return v.map((r, i) => {
    const d = stokDate_(r[0]);
    return {row: i + 2, tanggal: d ? fmtDMY_(d) : String(r[0] || ''), jenis: String(r[1] || ''), jumlah: Number(r[2]) || 0,
      seri: String(r[3] || ''), awal: r[4] === '' ? '' : Number(r[4]), akhir: r[5] === '' ? '' : Number(r[5]), keterangan: String(r[6] || '')};
  }).filter(b => b.jenis);
}

function addStockBatch(data) {
  if (!data || typeof data !== 'object') throw new Error('Data stok tidak valid.');
  const jenis = String(data.jenis || '').toUpperCase();
  if (STOCK_TYPES.indexOf(jenis) < 0) throw new Error('Pilih jenis stok yang valid.');
  const tgl = stokDate_(data.tanggal);
  if (!tgl) throw new Error('Tanggal masuk wajib diisi.');
  let jumlah = Math.floor(Number(data.jumlah) || 0), seri = '', awal = '', akhir = '';
  if (jenis === 'NA') {
    seri = String(data.seri || 'JT').trim().toUpperCase() || 'JT';
    awal = Math.floor(Number(data.awal) || 0); akhir = Math.floor(Number(data.akhir) || 0);
    if (awal < 1 || akhir < 1) throw new Error('Porporasi awal dan akhir NA wajib diisi.');
    if (akhir < awal) throw new Error('Porporasi akhir NA tidak boleh lebih kecil dari porporasi awal.');
    jumlah = akhir - awal + 1;
    getStockBatches().filter(b => b.jenis === 'NA' && b.seri === seri).forEach(b => {
      if (awal <= b.akhir && akhir >= b.awal) throw new Error('Rentang porporasi ini beririsan dengan stok NA yang sudah dicatat (' + b.awal + '–' + b.akhir + ').');
    });
  } else if (jumlah < 1) throw new Error('Jumlah stok masuk minimal 1.');
  const sh = ensureStokMasuk_(getSpreadsheet_());
  const row = sh.getLastRow() + 1;
  sh.getRange(row, 1, 1, 1).setNumberFormat('@');
  sh.getRange(row, 1, 1, STOK_MASUK_HEADERS.length).setValues([[
    tgl.getFullYear() + '-' + String(tgl.getMonth() + 1).padStart(2, '0') + '-' + String(tgl.getDate()).padStart(2, '0'),
    jenis, jumlah, seri, awal, akhir, String(data.keterangan || ''), new Date()]]);
  return {success: true, message: 'Stok masuk ' + jenis + ' (' + jumlah + ') berhasil dicatat.'};
}

function deleteStockBatch(rowNumber) {
  const row = Number(rowNumber);
  if (!Number.isInteger(row) || row < 2) throw new Error('Baris tidak valid.');
  const sh = ensureStokMasuk_(getSpreadsheet_());
  if (row > sh.getLastRow()) throw new Error('Data tidak ditemukan.');
  sh.deleteRow(row);
  return {success: true, message: 'Catatan stok masuk dihapus.'};
}

// ---------------------------------------------------------------- baca data

function stokReadBatches_(ss, warnings) {
  const sh = ss.getSheetByName(STOK_MASUK_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getValues().slice(1);
  const out = [];
  v.forEach((r, i) => {
    const jenis = String(r[1] || '').trim().toUpperCase();
    if (!jenis) return;
    const date = stokDate_(r[0]);
    if (!date) { if (warnings) warnings.push('STOK MASUK baris ' + (i + 2) + ': tanggal masuk tidak terbaca, baris diabaikan.'); return; }
    if (STOCK_TYPES.indexOf(jenis) < 0) return;
    const b = {row: i + 2, date: date, type: jenis, qty: Number(r[2]) || 0, seri: String(r[3] || '').trim() || 'JT', ket: String(r[6] || '')};
    if (jenis === 'NA') {
      b.awal = stokNum_(r[4]); b.akhir = stokNum_(r[5]);
      if (b.awal == null || b.akhir == null || b.akhir < b.awal) { if (warnings) warnings.push('STOK MASUK baris ' + (i + 2) + ': porporasi NA tidak valid, baris diabaikan.'); return; }
      b.qty = b.akhir - b.awal + 1; b.p = b.awal;
    }
    out.push(b);
  });
  out.sort((a, b) => (a.date - b.date) || (a.row - b.row));
  return out;
}

// Peristiwa pemakaian: akad (MASTER DATA) dan duplikat (INPUT DUPLIKAT), urut menurut tanggal.
function stokReadEvents_(ss, warnings) {
  const ev = [];
  const m = ss.getSheetByName('MASTER DATA');
  if (m && m.getLastRow() > 1) {
    const v = m.getDataRange().getValues();
    const h = v[0].map(normalizeHeader_); const ix = n => h.indexOf(normalizeHeader_(n));
    const cA = ix('Tanggal Akad'), cN = ix('NO AKTA NIKAH');
    if (cA >= 0) v.slice(1).forEach((r, i) => {
      const d = stokDate_(r[cA]); if (!d) return;
      ev.push({date: d, kind: 'akad', ord: 0, key: String(cN >= 0 ? r[cN] : '').replace(/\D/g, ''), i: i});
    });
  }
  const dsh = ss.getSheetByName('INPUT DUPLIKAT');
  if (dsh && dsh.getLastRow() > 1) {
    const v = dsh.getDataRange().getValues();
    const h = v[0].map(normalizeHeader_); const ix = n => h.indexOf(normalizeHeader_(n));
    const cT = ix('Tanggal Permohonan'), cW = ix('Waktu Input'), cJ = ix('Jenis');
    v.slice(1).forEach((r, i) => {
      if (r.every(x => x === '' || x == null)) return;
      const d = (cT >= 0 ? stokDate_(r[cT]) : null) || (cW >= 0 ? stokDate_(r[cW]) : null);
      if (!d) { if (warnings) warnings.push('INPUT DUPLIKAT baris ' + (i + 2) + ': tanggal permohonan tidak terbaca, tidak dihitung memakai NA.'); return; }
      ev.push({date: d, kind: 'dup', rusak: cJ >= 0 && /RUSAK/i.test(String(r[cJ])), ord: 1, key: '', i: i});
    });
  }
  ev.sort((a, b) => (a.date - b.date) || (a.ord - b.ord) || (a.key < b.key ? -1 : a.key > b.key ? 1 : 0) || (a.i - b.i));
  return ev;
}

// ---------------------------------------------------------------- hitung

/**
 * Hitung mutasi stok untuk periode [start, end] (objek Date tanggal-saja).
 * Hasil: {N:{masuk,keluar,sisa}, NB:{...}, DN:{...}, KN:{...}, NA:{batches:[{masuk,keluar,sisa,seriMasuk,seriKeluar,seriSisa,ket}], firstUsed}}
 */
function stokCompute_(ss, start, end, warnings) {
  warnings = warnings || [];
  const batches = stokReadBatches_(ss, warnings);
  const events = stokReadEvents_(ss, warnings);
  const res = {};
  const sameDay = (a, b) => a.getTime() === b.getTime();

  // --- jenis berbasis jumlah (N, NB, DN, KN)
  ['N', 'NB', 'DN', 'KN'].forEach(type => {
    const bs = batches.filter(b => b.type === type);
    if (!bs.length) { res[type] = {masuk: 0, keluar: 0, sisa: 0, ada: false}; return; }
    const earliest = bs[0].date;
    const usesAkad = type === 'N' || type === 'NB';
    const akadCount = (from, to) => usesAkad ? events.filter(e => e.kind === 'akad' && e.date >= from && e.date >= earliest && e.date <= to).length : 0;
    const before = new Date(start.getTime() - 86400000);
    const opening = bs.filter(b => b.date < start).reduce((s, b) => s + b.qty, 0) - akadCount(new Date(0), before);
    const arrive = bs.filter(b => b.date >= start && b.date <= end).reduce((s, b) => s + b.qty, 0);
    const keluar = akadCount(start, end);
    const masuk = Math.max(0, opening) + arrive;
    res[type] = {masuk: masuk, keluar: keluar, sisa: masuk - keluar, ada: true};
    if (masuk - keluar < 0) warnings.push('Stok ' + type + ' kurang ' + (keluar - masuk) + ' pada periode ini. Periksa catatan stok masuk di menu Stok.');
  });

  // --- NA: simulasi pemakaian per batch
  const na = batches.filter(b => b.type === 'NA').map(b => Object.assign({}, b, {p: b.awal, openP: null, dups: []}));
  const out = {batches: [], ada: na.length > 0, firstUsed: null};
  if (na.length) {
    const earliest = na[0].date;
    let snap = false, shortage = 0, early = 0;
    const takeSnap = () => { na.forEach(b => { b.openP = b.p; }); snap = true; };
    for (let k = 0; k < events.length; k++) {
      const e = events[k];
      if (e.date < earliest) continue;
      if (e.date > end) break;
      if (!snap && e.date >= start) takeSnap();
      const inPeriod = e.date >= start;
      const rem = b => b.akhir - b.p + 1;
      let b = null;
      if (e.kind === 'akad') {
        b = na.find(x => x.date <= e.date && rem(x) >= 2);
        if (!b) { b = na.find(x => rem(x) >= 2); if (b) early++; }
        if (!b) { shortage += 2; continue; }
        b.p += 2;
      } else {
        b = na.find(x => x.date <= e.date && rem(x) === 1) || na.find(x => x.date <= e.date && rem(x) >= 1) || na.find(x => rem(x) >= 1);
        if (!b) { shortage += 1; continue; }
        if (inPeriod) b.dups.push({n: b.p, rusak: !!e.rusak});
        b.p += 1;
      }
    }
    if (!snap) takeSnap();
    if (shortage) warnings.push('Stok NA kurang ' + shortage + ' buku untuk akad dan duplikat sampai ' + fmtDMY_(end) + '. Tambahkan stok masuk NA di menu Stok.');
    if (early) warnings.push(early + ' akad terjadi sebelum tanggal masuk stok NA berikutnya; nomor diambil dari stok yang ada. Periksa tanggal masuk di menu Stok.');
    na.forEach(b => {
      if (b.date > end) return;
      const open = b.openP;
      const masuk = b.akhir - open + 1;
      if (masuk <= 0) return;
      const keluar = b.p - open, sisa = b.akhir - b.p + 1;
      const row = {masuk: masuk, keluar: keluar, sisa: sisa,
        seriMasuk: stokSeriText_(b.seri, open, b.akhir),
        seriKeluar: keluar > 0 ? stokSeriText_(b.seri, open, b.p - 1) : '',
        seriSisa: sisa > 0 ? stokSeriText_(b.seri, b.p, b.akhir) : '',
        ket: stokKet_(b),
        seri: b.seri, firstKeluar: keluar > 0 ? open : null};
      out.batches.push(row);
      if (row.firstKeluar != null && (out.firstUsed == null || row.firstKeluar < out.firstUsed)) out.firstUsed = row.firstKeluar;
    });
  }
  res.NA = out;
  return res;
}

function stokKet_(b) {
  const part = (list, label) => list.length ? list.length + ' ' + label + ' : ' + list.map(x => b.seri + ' ' + x.n).join(', ') : '';
  return [part(b.dups.filter(x => !x.rusak), 'Duplikat'), part(b.dups.filter(x => x.rusak), 'Buku Rusak')].filter(Boolean).join('; ');
}

// Posisi stok saat ini (sampai hari ini), dipakai dashboard dan halaman Stok.
function getStockData() {
  const ss = getSpreadsheet_();
  const today = rptDay_(new Date());
  const batches = stokReadBatches_(ss, null);
  const first = batches.length ? batches[0].date : today;
  const c = stokCompute_(ss, first, today, []);
  return STOCK_TYPES.map(type => {
    if (type === 'NA') {
      const bs = c.NA.batches;
      const ready = bs.filter(b => b.sisa > 0);
      const incoming = bs.reduce((s, b) => s + b.masuk, 0), used = bs.reduce((s, b) => s + b.keluar, 0);
      return {type: type, incoming: incoming, used: used, available: bs.reduce((s, b) => s + b.sisa, 0),
        readyStart: '', readyEnd: '', ready: ready.map(b => b.seriSisa.replace(/\n/g, ' ')), updated: ''};
    }
    const x = c[type];
    return {type: type, incoming: x.masuk, used: x.keluar, available: x.sisa, readyStart: '', readyEnd: '', ready: [], updated: ''};
  });
}
