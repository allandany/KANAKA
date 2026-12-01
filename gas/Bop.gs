/**
 * KANAKA - Laporan BOP / keuangan KUA.
 * Data belanja disimpan di sheet "BOP BELANJA"; pengaturan per bulan di "BOP PERIODE".
 * Kop, penandatangan, DIPA dsb. diambil dari Data KUA. Dokumen cetak disusun di sisi klien (JS.html).
 */
const BOP_SHEET = 'BOP BELANJA';
const BOP_PERIOD_SHEET = 'BOP PERIODE';
const BOP_ANGGARAN_SHEET = 'BOP ANGGARAN';
const BOP_ANGGARAN_HEADERS = ['Tahun', 'Total Tahunan', 'Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
const BOP_HEADERS = ['ID', 'Periode', 'Jenis', 'Tanggal', 'Uraian', 'Akun', 'No Bukti', 'Nama Toko', 'Jumlah', 'Untuk Pembayaran', 'Dicatat'];
const BOP_PERIOD_HEADERS = ['Periode', 'Tanggal Rencana', 'Tanggal Laporan', 'Pajak', 'Lain-lain'];

// pos = nomor pos pada Rencana Penggunaan; sub = nama baris di bawah pos.
const BOP_JENIS = [
  {id: 'Belanja Keperluan Perkantoran', akun: '522111', pos: 1, sub: 'Keperluan Perkantoran', ikon: '📁'},
  {id: 'Belanja Internet', akun: '522111', pos: 1, sub: 'Internet', ikon: '📶'},
  {id: 'Belanja Alat Rumah Tangga', akun: '522111', pos: 1, sub: 'Alat Rumah Tangga', ikon: '🧽'},
  {id: 'Belanja Jamuan Tamu', akun: '522111', pos: 1, sub: 'Jamuan Tamu', ikon: '🍵'},
  {id: 'Belanja Biaya Fotocopy', akun: '522111', pos: 1, sub: 'Fotocopy', ikon: '🖨️'},
  {id: 'Belanja Biaya Penjilidan', akun: '522111', pos: 1, sub: 'Penjilidan', ikon: '📚'},
  {id: 'Belanja Langganan Listrik', akun: '522111', pos: 2, sub: 'Belanja Langganan Listrik', ikon: '⚡'},
  {id: 'Belanja Langganan Telepon', akun: '522112', pos: 3, sub: 'Belanja Langganan Telepon', ikon: '📞'},
  {id: 'Belanja Langganan Air', akun: '522113', pos: 4, sub: 'Belanja Langganan Air', ikon: '💧'}
];
const BOP_POS = {1: 'Belanja Keperluan Perkantoran', 2: 'Belanja Langganan Listrik', 3: 'Belanja Langganan Telepon', 4: 'Belanja Langganan Air'};
const BOP_POS_AKUN = {1: '522111', 2: '522111', 3: '522112', 4: '522113'};

function bopSheet_(name, headers) {
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    styleHeader_(sh, headers.length);
    sh.getRange(1, 1, sh.getMaxRows(), 4).setNumberFormat('@');
  }
  return sh;
}

function bopPeriodeOk_(p) {
  p = String(p || '').trim();
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(p)) throw new Error('Periode tidak valid. Pilih bulan dan tahun.');
  return p;
}

function bopNum_(v) {
  if (typeof v === 'number') return isFinite(v) ? Math.round(v) : 0;
  const n = Number(String(v == null ? '' : v).replace(/,-$|\.-$/, '').replace(/\D/g, ''));
  return isFinite(n) ? n : 0;
}

function bopIso_(v) {
  if (v instanceof Date) return v.getFullYear() + '-' + pad2_(v.getMonth() + 1) + '-' + pad2_(v.getDate());
  const s = String(v || '').trim();
  return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : '';
}

function bopJenisDef_(uraian) {
  const u = String(uraian || '').trim().toLowerCase();
  return BOP_JENIS.filter(j => j.id.toLowerCase() === u)[0] || null;
}

/** Baca semua baris satu periode. */
/** Anggaran BOP satu tahun: total tahunan dan pembagian per bulan (null bila belum diisi). */
function bopAnggaran_(tahun) {
  const sh = bopSheet_(BOP_ANGGARAN_SHEET, BOP_ANGGARAN_HEADERS);
  if (sh.getLastRow() < 2) return null;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, BOP_ANGGARAN_HEADERS.length).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).replace(/\D/g, '') === String(tahun)) {
      const bulan = []; for (let m = 0; m < 12; m++) bulan.push(bopNum_(rows[i][2 + m]));
      return {tahun: Number(tahun), total: bopNum_(rows[i][1]), bulan: bulan, row: i + 2};
    }
  }
  return null;
}

function getBopAnggaran(tahun) {
  tahun = Number(String(tahun || '').replace(/\D/g, ''));
  if (tahun < 2000 || tahun > 2100) throw new Error('Tahun tidak valid.');
  const a = bopAnggaran_(tahun);
  return {tahun: tahun, total: a ? a.total : 0, bulan: a ? a.bulan : new Array(12).fill(0), tersimpan: !!a};
}

/** Simpan anggaran tahunan; jumlah 12 bulan harus sama dengan total tahunan. */
function saveBopAnggaran(data) {
  data = data || {};
  const tahun = Number(String(data.tahun || '').replace(/\D/g, ''));
  if (tahun < 2000 || tahun > 2100) throw new Error('Tahun tidak valid.');
  const total = bopNum_(data.total);
  if (total <= 0) throw new Error('Total dana BOP setahun belum diisi.');
  const bulan = []; for (let m = 0; m < 12; m++) bulan.push(bopNum_((data.bulan || [])[m]));
  const sum = bulan.reduce((s, v) => s + v, 0);
  if (sum !== total) throw new Error('Jumlah 12 bulan (Rp ' + sum.toLocaleString('id-ID') + ') harus sama dengan total tahunan (Rp ' + total.toLocaleString('id-ID') + '). Selisih Rp ' + Math.abs(total - sum).toLocaleString('id-ID') + (sum > total ? ' berlebih.' : ' belum dibagi.'));
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = bopSheet_(BOP_ANGGARAN_SHEET, BOP_ANGGARAN_HEADERS);
    const a = bopAnggaran_(tahun);
    const row = [String(tahun), total].concat(bulan);
    if (a) sh.getRange(a.row, 1, 1, row.length).setValues([row]); else sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setValues([row]);
    return {message: 'Anggaran BOP ' + tahun + ' tersimpan. Dana tiap bulan otomatis muncul di Laporan BOP.'};
  } finally { lock.releaseLock(); }
}

function bopLoad_(periode) {
  const sh = bopSheet_(BOP_SHEET, BOP_HEADERS);
  const items = [];
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, BOP_HEADERS.length).getValues().forEach(r => {
      if (String(r[1]) !== periode || !r[0]) return;
      items.push({id: String(r[0]), periode: periode, jenis: String(r[2]), tanggal: bopIso_(r[3]), uraian: String(r[4] || ''), akun: String(r[5] || ''),
        noBukti: r[6] === '' ? '' : Number(r[6]), toko: String(r[7] || ''), jumlah: bopNum_(r[8]), rincian: String(r[9] || '')});
    });
  }
  items.sort((a, b) => {
    const pa = a.jenis === 'PENCAIRAN' ? 0 : 1, pb = b.jenis === 'PENCAIRAN' ? 0 : 1;
    if (pa !== pb) return pa - pb;
    if (a.tanggal !== b.tanggal) return a.tanggal < b.tanggal ? -1 : 1;
    return (Number(a.noBukti) || 0) - (Number(b.noBukti) || 0);
  });
  const psh = bopSheet_(BOP_PERIOD_SHEET, BOP_PERIOD_HEADERS);
  let meta = null;
  if (psh.getLastRow() > 1) {
    psh.getRange(2, 1, psh.getLastRow() - 1, 5).getValues().forEach(r => {
      if (String(r[0]) === periode) meta = {tglRencana: bopIso_(r[1]), tglLaporan: bopIso_(r[2]), pajak: bopNum_(r[3]), lain: bopNum_(r[4])};
    });
  }
  const y = Number(periode.slice(0, 4)), m = Number(periode.slice(5, 7));
  // Dana diterima otomatis dari anggaran tahunan bila bulan ini belum punya pencairan yang diinput manual.
  const ang = bopAnggaran_(y);
  if (ang && ang.bulan[m - 1] > 0 && !items.some(it => it.jenis === 'PENCAIRAN')) {
    items.unshift({id: 'ANGGARAN', periode: periode, jenis: 'PENCAIRAN', tanggal: periode + '-01', uraian: 'Pencairan Dana BOP', akun: '', noBukti: 0, toko: '', jumlah: ang.bulan[m - 1], rincian: '', otomatis: true});
  }
  const defaults = {tglRencana: periode + '-01', tglLaporan: new Date(y, m, 9).getFullYear() + '-' + pad2_(new Date(y, m, 9).getMonth() + 1) + '-09', pajak: 0, lain: 0};
  meta = Object.assign(defaults, meta || {});
  let saldo = 0, diterima = 0, dipakai = 0;
  items.forEach(it => {
    if (it.jenis === 'PENCAIRAN') { it.debet = it.jumlah; it.kredit = 0; diterima += it.jumlah; saldo += it.jumlah; }
    else { it.debet = 0; it.kredit = it.jumlah; dipakai += it.jumlah; saldo -= it.jumlah; }
    it.saldo = saldo;
  });
  return {items: items, meta: meta, totals: {diterima: diterima, dipakai: dipakai, sisa: diterima - dipakai}};
}

function getBopData(periode) {
  periode = bopPeriodeOk_(periode);
  const d = bopLoad_(periode);
  const sh = bopSheet_(BOP_SHEET, BOP_HEADERS);
  const tokoSet = {};
  if (sh.getLastRow() > 1) sh.getRange(2, 8, sh.getLastRow() - 1, 1).getValues().forEach(r => { const t = String(r[0] || '').trim(); if (t) tokoSet[t] = (tokoSet[t] || 0) + 1; });
  const toko = Object.keys(tokoSet).sort((a, b) => tokoSet[b] - tokoSet[a]).slice(0, 40);
  let maxBukti = 0;
  d.items.forEach(it => { if (it.jenis !== 'PENCAIRAN' && Number(it.noBukti) > maxBukti) maxBukti = Number(it.noBukti); });
  return {periode: periode, jenis: BOP_JENIS, items: d.items, meta: d.meta, totals: d.totals, anggaranBulan: (d.items[0] && d.items[0].otomatis) ? d.items[0].jumlah : 0, toko: toko, nextBukti: maxBukti + 1};
}

/** Simpan (tambah/ubah) satu baris: pencairan dana atau belanja. */
function saveBopItem(data) {
  data = data || {};
  const periode = bopPeriodeOk_(data.periode);
  const jenis = data.jenis === 'PENCAIRAN' ? 'PENCAIRAN' : 'BELANJA';
  const tanggal = bopIso_(data.tanggal);
  if (!tanggal) throw new Error('Tanggal belum diisi.');
  if (jenis === 'BELANJA' && tanggal.slice(0, 7) !== periode) throw new Error('Tanggal harus berada di bulan ' + BULAN_ID_[Number(periode.slice(5, 7)) - 1] + ' ' + periode.slice(0, 4) + '.');
  const jumlah = bopNum_(data.jumlah);
  if (jumlah <= 0) throw new Error('Jumlah harus lebih dari nol.');
  let uraian = String(data.uraian || '').trim(), akun = String(data.akun || '').trim(), noBukti = '', toko = String(data.toko || '').trim();
  if (jenis === 'PENCAIRAN') { uraian = 'Pencairan Dana BOP'; akun = ''; noBukti = 0; toko = ''; }
  else {
    if (!uraian) throw new Error('Pilih jenis belanja.');
    const def = bopJenisDef_(uraian);
    if (def) { uraian = def.id; akun = def.akun; }
    else if (!/^\d{6}$/.test(akun)) throw new Error('Jenis belanja lain memerlukan nomor akun 6 digit.');
    if (!toko) throw new Error('Nama toko belum diisi.');
    noBukti = bopNum_(data.noBukti);
    if (noBukti < 1) throw new Error('Nomor bukti belum valid.');
  }
  const sh = bopSheet_(BOP_SHEET, BOP_HEADERS);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    let row = 0, id = String(data.id || '');
    if (id && sh.getLastRow() > 1) {
      const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) { row = i + 2; break; }
      if (!row) throw new Error('Data tidak ditemukan; muat ulang daftar.');
    }
    if (!row) {
      id = 'B' + new Date().getTime().toString(36) + Math.floor(Math.random() * 1296).toString(36);
      row = sh.getLastRow() + 1;
    }
    sh.getRange(row, 1, 1, 4).setNumberFormat('@');
    sh.getRange(row, 1, 1, BOP_HEADERS.length).setValues([[id, periode, jenis, tanggal, uraian, akun, noBukti, toko, jumlah, String(data.rincian || '').trim(), new Date()]]);
  } finally { lock.releaseLock(); }
  return {success: true, message: data.id ? 'Perubahan disimpan.' : (jenis === 'PENCAIRAN' ? 'Dana BOP dicatat.' : 'Belanja ditambahkan.')};
}

function deleteBopItem(id) {
  const sh = bopSheet_(BOP_SHEET, BOP_HEADERS);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (sh.getLastRow() < 2) throw new Error('Data tidak ditemukan.');
    const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) { sh.deleteRow(i + 2); return {success: true, message: 'Data dihapus.'}; }
  } finally { lock.releaseLock(); }
  throw new Error('Data tidak ditemukan; muat ulang daftar.');
}

/** Simpan tanggal rencana, tanggal laporan, pajak dan lain-lain untuk satu bulan. */
function saveBopPeriode(data) {
  data = data || {};
  const periode = bopPeriodeOk_(data.periode);
  const row = [periode, bopIso_(data.tglRencana), bopIso_(data.tglLaporan), bopNum_(data.pajak), bopNum_(data.lain)];
  const sh = bopSheet_(BOP_PERIOD_SHEET, BOP_PERIOD_HEADERS);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    let r = 0;
    if (sh.getLastRow() > 1) {
      const ps = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
      for (let i = 0; i < ps.length; i++) if (String(ps[i][0]) === periode) { r = i + 2; break; }
    }
    if (!r) r = sh.getLastRow() + 1;
    sh.getRange(r, 1, 1, 3).setNumberFormat('@');
    sh.getRange(r, 1, 1, 5).setValues([row]);
  } finally { lock.releaseLock(); }
  return {success: true, message: 'Pengaturan dokumen disimpan.'};
}

// ---------------------------------------------------------------- terbilang
function bopTerbilang_(n) {
  n = Math.floor(Math.abs(Number(n) || 0));
  const sat = ['', 'satu', 'dua', 'tiga', 'empat', 'lima', 'enam', 'tujuh', 'delapan', 'sembilan', 'sepuluh', 'sebelas'];
  const f = x => {
    if (x < 12) return sat[x];
    if (x < 20) return f(x - 10) + ' belas';
    if (x < 100) return f(Math.floor(x / 10)) + ' puluh' + (x % 10 ? ' ' + f(x % 10) : '');
    if (x < 200) return 'seratus' + (x - 100 ? ' ' + f(x - 100) : '');
    if (x < 1000) return f(Math.floor(x / 100)) + ' ratus' + (x % 100 ? ' ' + f(x % 100) : '');
    if (x < 2000) return 'seribu' + (x - 1000 ? ' ' + f(x - 1000) : '');
    if (x < 1e6) return f(Math.floor(x / 1000)) + ' ribu' + (x % 1000 ? ' ' + f(x % 1000) : '');
    if (x < 1e9) return f(Math.floor(x / 1e6)) + ' juta' + (x % 1e6 ? ' ' + f(x % 1e6) : '');
    if (x < 1e12) return f(Math.floor(x / 1e9)) + ' miliar' + (x % 1e9 ? ' ' + f(x % 1e9) : '');
    return String(x);
  };
  const t = n === 0 ? 'nol' : f(n);
  return t.replace(/\b\w/g, c => c.toUpperCase()) + ' Rupiah';
}

// ---------------------------------------------------------------- bahan dokumen cetak
function bopTitle_(s) { return String(s || '').toLowerCase().replace(/(^|[\s.,(-])([a-z])/g, (m, a, b) => a + b.toUpperCase()); }

function getBopDokumen(periode) {
  periode = bopPeriodeOk_(periode);
  const d = bopLoad_(periode);
  const kua = getDataKua();
  const y = Number(periode.slice(0, 4)), m = Number(periode.slice(5, 7));
  const kec = String(kua.kuaKecamatan || '').replace(/^\s*(kantor urusan agama|kua)?\s*(kecamatan)?\s*/i, '').trim();
  const kab = String(kua.kabupatenKota || '').replace(/^\s*(kabupaten|kab\.?|kota)\s+/i, '').trim();
  const tgl = iso => iso ? fmtIndo_(isoToDate_(iso)) : '';
  const belanja = d.items.filter(it => it.jenis !== 'PENCAIRAN');
  if (!belanja.length && !d.totals.diterima) throw new Error('Belum ada data BOP untuk bulan ini. Isi dulu di Input Belanja.');

  // Rencana: nominal per pos dan sub-pos; pos/sub tanpa belanja tidak ditampilkan.
  const posMap = {}, order = [];
  belanja.forEach(it => {
    const def = bopJenisDef_(it.uraian);
    let pos, sub;
    if (def) { pos = def.pos; sub = def.sub; }
    else { pos = Number(Object.keys(BOP_POS_AKUN).filter(k => BOP_POS_AKUN[k] === it.akun)[0]) || 1; sub = it.uraian; }
    if (!posMap[pos]) { posMap[pos] = {pos: pos, label: BOP_POS[pos], akun: BOP_POS_AKUN[pos], subs: {}, subOrder: []}; order.push(pos); }
    const p = posMap[pos];
    if (!p.subs[sub]) { p.subs[sub] = 0; p.subOrder.push(sub); }
    p.subs[sub] += it.jumlah;
  });
  const defOrder = ['Internet', 'Keperluan Perkantoran', 'Alat Rumah Tangga', 'Jamuan Tamu', 'Fotocopy', 'Penjilidan'];
  const rencana = order.sort((a, b) => a - b).map((k, i) => {
    const p = posMap[k];
    const subs = p.subOrder.sort((a, b) => {
      const ia = defOrder.indexOf(a), ib = defOrder.indexOf(b);
      return (ia < 0 ? 99 : ia) - (ib < 0 ? 99 : ib);
    }).map((s, j) => ({huruf: String.fromCharCode(97 + j), label: s, jumlah: p.subs[s]}));
    return {no: i + 1, label: p.label, akun: p.akun, subs: subs, total: subs.reduce((t, s) => t + s.jumlah, 0)};
  });

  // Realisasi: urut tanggal seperti di Input Belanja.
  const realisasi = belanja.map((it, i) => ({no: i + 1, tanggal: tgl(it.tanggal), uraian: it.uraian, akun: it.akun, toko: it.toko, jumlah: it.jumlah}));

  const kwitansi = belanja.map(it => ({noBukti: it.noBukti, tanggal: tgl(it.tanggal), uraian: it.uraian + (it.rincian ? ' (' + it.rincian + ')' : ''), toko: it.toko,
    jumlah: it.jumlah, terbilang: bopTerbilang_(it.jumlah)}));

  const nm = (n, nip) => ({nama: String(n || ''), nip: String(nip || '')});
  const ledger = d.items.map((it, i) => ({no: i + 1, tanggal: it.tanggal ? Number(it.tanggal.slice(8)) + '/' + Number(it.tanggal.slice(5, 7)) + '/' + it.tanggal.slice(0, 4) : '',
    noBukti: it.noBukti, uraian: it.uraian, debet: it.debet, kredit: it.kredit, saldo: it.saldo}));
  const t = d.totals;
  return {
    periode: periode, bulan: BULAN_ID_[m - 1], tahun: y, label: BULAN_ID_[m - 1].toUpperCase() + ' ' + y,
    tempat: kab || kec, tglRencana: tgl(d.meta.tglRencana), tglLaporan: tgl(d.meta.tglLaporan),
    kua: {
      kecamatan: kec, kecamatanUpper: kec.toUpperCase(), kabupaten: kab, kabupatenUpper: kab.toUpperCase(), provinsi: String(kua.provinsi || ''),
      alamat: String(kua.alamatKua || ''), telepon: String(kua.teleponKua || ''), email: String(kua.emailKua || ''),
      kepala: nm(kua.namaKepalaKua, kua.nipKepalaKua), kasi: nm(kua.namaKasiBimais, kua.nipKasiBimais), ppk: nm(kua.namaPpk, kua.nipPpk),
      pelaksana: nm(kua.namaPelaksanaBop, kua.nipPelaksanaBop),
      kppn: String(kua.kppn || ''), kodeKppn: String(kua.kodeKppn || ''), nomorDipa: String(kua.nomorDipa || ''), tanggalDipa: String(kua.tanggalDipa || ''),
      satker: String(kua.namaSatker || '') || (kab ? 'Kantor Kementerian Agama ' + (/^\s*kota\b/i.test(String(kua.kabupatenKota || '')) ? 'Kota ' : 'Kabupaten ') + bopTitle_(kab) : ''), kodeSatker: String(kua.kodeSatker || ''),
      kodeKab: String(kua.kodeKabupaten || ''), kodeUnit: String(kua.kodeUnitKua || '')
    },
    ledger: ledger, totals: t, pajak: d.meta.pajak, lain: d.meta.lain, dikelola: t.diterima - d.meta.pajak - d.meta.lain,
    diterimaTerbilang: bopTerbilang_(t.diterima), dipakaiTerbilang: bopTerbilang_(t.dipakai), sisaTerbilang: bopTerbilang_(t.sisa),
    rencana: rencana, rencanaTotal: rencana.reduce((s, p) => s + p.total, 0), realisasi: realisasi, kwitansi: kwitansi, logo: KEMENAG_LOGO_DATA
  };
}
