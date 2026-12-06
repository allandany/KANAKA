/**
 * KANAKA — Laporan.gs
 * Mesin laporan: satu periode, banyak laporan sekaligus, semuanya dihitung dari MASTER DATA
 * (ditambah INPUT CERAI, LAPORAN BIMBINGAN, LAPORAN PENDAFTARAN, STOK, DATA DESA).
 * File ini hanya MEMBACA data; satu-satunya penulisan adalah membuat sheet DATA DESA bila belum ada.
 * Memakai fungsi bantu dari Code.gs: getSpreadsheet_, parseKanakaDate_, normalizeHeader_, getDataKua,
 * getStockData, isoToDate_, fmtDMY_, fmtIndo_, BULAN_ID_.
 */

const RPT_TARIF = 600000;          // PNBP per akad di luar KUA
const RPT_BANK_DEFAULT = 'BRI';    // bank penerima bila NAMA BANK di MASTER DATA bukan nama bank
const RPT_KEYS = ['l1','l2pend','l2usia','l3','l4','l5','modela','f7','ntcr','pencatatan','daftarpenghulu','pendaftaranbd','realisasi','penerimaan','rekap','bawahumur'];

// Data tetap per desa untuk Model A (tempat ibadah, wakaf, luas). Awal diisi dari contoh cetak September 2026.
// Urutan: [masjid, musholla, lokasi wakaf, bersertifikat, ber-AIW, luas m2]

// ---------------------------------------------------------------- titik masuk

function getReportBundle(config) {
  const ctx = rptContext_(config);
  const keys = (config.reports && config.reports.length ? config.reports : RPT_KEYS).filter(k => RPT_KEYS.indexOf(k) >= 0);
  const builders = rptBuilders_();
  const data = {};
  keys.forEach(k => {
    try { data[k] = builders[k](ctx); }
    catch (err) { data[k] = {error: String(err && err.message || err)}; ctx.warnings.push('Laporan ' + k + ' gagal dibuat: ' + (err && err.message || err)); }
  });
  if (keys.indexOf('realisasi') >= 0 || keys.indexOf('penerimaan') >= 0 || keys.indexOf('rekap') >= 0) {
    if (ctx.bankKosong) ctx.warnings.push('Bank penerima: ' + ctx.bankKosong + ' akad sudah setor tetapi kolom NAMA BANK di MASTER DATA kosong, sehingga dihitung ' + RPT_BANK_DEFAULT + '. Impor ulang Laporan SIMPONI atau isi kolom NAMA BANK.');
    if (ctx.bankLain) ctx.warnings.push('Bank selain MANDIRI/BRI/BNI (masuk kolom "Bank lain"): ' + Object.keys(ctx.bankLain).map(k => k + ' (' + ctx.bankLain[k] + ')').join(', ') + '.');
  }
  return {meta: ctx.meta, data: data, warnings: ctx.warnings.filter((w, i, a) => a.indexOf(w) === i), count: ctx.rows.length};
}

function rptBuilders_() {
  return {l1: rptL1_, l2pend: rptL2Pend_, l2usia: rptL2Usia_, l3: rptL3_, l4: rptL4_, l5: rptL5_, modela: rptModelA_, f7: rptF7_, ntcr: rptNtcr_,
    pencatatan: rptPencatatan_, daftarpenghulu: rptDaftarPenghulu_, pendaftaranbd: rptPendaftaranBd_, realisasi: rptRealisasi_,
    penerimaan: rptPenerimaan_, rekap: rptRekap_, bawahumur: rptBawahUmur_};
}

// ---------------------------------------------------------------- konteks

function rptContext_(config) {
  if (!config || !config.start || !config.end || !config.issued) throw new Error('Rentang tanggal dan tanggal laporan belum lengkap.');
  const start = isoToDate_(config.start), end = isoToDate_(config.end), issued = isoToDate_(config.issued);
  if (isNaN(start.getTime()) || isNaN(end.getTime()) || isNaN(issued.getTime()) || start > end) throw new Error('Rentang tanggal tidak valid.');
  const kua = getDataKua();
  const desaList = [];
  for (let i = 1; i <= 60; i++) { const v = String(kua['desa' + i] || '').trim().toUpperCase(); if (v) desaList.push(v); }
  if (!desaList.length) throw new Error('Daftar desa belum diisi di menu Data KUA.');

  const sub = Number(config.subperiod) || 0;
  let periode;
  if (config.type === 'bulanan') periode = 'BULAN ' + BULAN_ID_[start.getMonth()].toUpperCase() + ' TAHUN ' + start.getFullYear();
  else if (config.type === 'triwulan') periode = 'TRIWULAN ' + (sub || Math.floor(start.getMonth() / 3) + 1) + ' TAHUN ' + start.getFullYear();
  else if (config.type === 'semester') periode = 'SEMESTER ' + (sub || Math.floor(start.getMonth() / 6) + 1) + ' TAHUN ' + start.getFullYear();
  else periode = 'TAHUN ' + start.getFullYear();
  let rentang;
  if (start.getFullYear() !== end.getFullYear()) rentang = fmtIndo_(start) + ' s.d ' + fmtIndo_(end);
  else if (start.getMonth() !== end.getMonth()) rentang = start.getDate() + ' ' + BULAN_ID_[start.getMonth()] + ' s.d ' + end.getDate() + ' ' + BULAN_ID_[end.getMonth()] + ' ' + end.getFullYear();
  else rentang = start.getDate() + ' s.d ' + end.getDate() + ' ' + BULAN_ID_[end.getMonth()] + ' ' + end.getFullYear();

  const kecamatan = String(kua.kuaKecamatan || '').trim();
  const meta = {
    kecamatan: kecamatan.toUpperCase(), tempat: kecamatan, kabupaten: String(kua.kabupatenKota || ''),
    periode: periode, rentang: rentang, bulan: BULAN_ID_[start.getMonth()].toUpperCase(), tahun: String(start.getFullYear()),
    tertanggal: fmtIndo_(issued), kepala: String(kua.namaKepalaKua || ''), nip: String(kua.nipKepalaKua || ''),
    kemenagNama: String(kua.namaKepalaKemenag || ''), kemenagNip: String(kua.nipKepalaKemenag || ''),
    kemenagJabatan: (String(kua.pltKepalaKemenag || 'Ya').toLowerCase() === 'tidak' ? 'Kepala Kantor Kementerian Agama' : 'Plt Kepala Kantor Kementerian Agama'),
    tarif: RPT_TARIF, bank: RPT_BANK_DEFAULT, desaList: desaList
  };
  const ctx = {config: config, start: start, end: end, issued: issued, kua: kua, desaList: desaList, meta: meta,
    ss: getSpreadsheet_(), warnings: [], rows: [], cerai: [], penghuluBase: {}};
  [kua.namaKepalaKua, kua.namaPenghulu1, kua.namaPenghulu2, kua.namaPenghulu3].forEach(n => { const b = rptBaseName_(n); if (b) ctx.penghuluBase[b] = String(n).trim(); });
  ctx.rows = rptReadMaster_(ctx);
  ctx.cerai = rptReadCerai_(ctx);
  ctx.duplikat = rptReadDuplikat_(ctx);
  return ctx;
}

function rptDay_(d) { return d ? new Date(d.getFullYear(), d.getMonth(), d.getDate()) : null; }
function rptBaseName_(n) { return String(n || '').toUpperCase().split(',')[0].replace(/[^A-Z ]/g, ' ').replace(/\s+/g, ' ').trim(); }
function rptDigits_(v) { return String(v == null ? '' : v).replace(/\D/g, ''); }
function rptKey_(v) { return String(v == null ? '' : v).toUpperCase().replace(/[^A-Z0-9]/g, ''); }

function rptDesaKey_(text, list) {
  const k = rptKey_(text); if (!k) return '';
  for (let i = 0; i < list.length; i++) if (rptKey_(list[i]) === k) return list[i];
  let best = '';
  list.forEach(d => { const dk = rptKey_(d); if (dk.length > best.length && k.indexOf(dk) >= 0) best = d; });
  return best;
}

function rptReadMaster_(ctx) {
  const sh = ctx.ss.getSheetByName('MASTER DATA');
  if (!sh || sh.getLastRow() < 2) { ctx.warnings.push('MASTER DATA masih kosong.'); return []; }
  const values = sh.getDataRange().getValues();
  const h = values[0].map(normalizeHeader_);
  const col = n => h.indexOf(normalizeHeader_(n));
  const need = ['Tanggal Akad', 'Nama Desa / Kelurahan', 'Nama Suami', 'Nama Istri'];
  need.forEach(n => { if (col(n) < 0) throw new Error('Kolom "' + n + '" tidak ada di MASTER DATA.'); });
  const c = {
    akad: col('Tanggal Akad'), desa: col('Nama Desa / Kelurahan'), suami: col('Nama Suami'), istri: col('Nama Istri'),
    nikS: col('NIK Suami'), nikI: col('NIK Istri'), umS: col('Umur Suami'), umI: col('Umur Istri'),
    pdS: col('PENDIDIKAN SUAMI'), pdI: col('PENDIDIKAN ISTRI'), stS: col('Status Suami'), stI: col('Status Istri'),
    wgS: col('Warganegara Suami'), wgI: col('Warganegara Istri'),
    wali: col('Status Wali'), nWali: col('Nama Lengkap Wali'), pHadir: col('Nama Penghulu Hadir'), pPeriksa: col('Nama Penghulu Pemeriksa'),
    akta: col('NO AKTA NIKAH'), daftar: col('No Pendaftaran'), jam: col('Jam Akad'), ntpn: col('No NTPN'), setor: col('TANGGAL SETOR'),
    di: col('Nikah Di'), bank: col('NAMA BANK'), porf: col('No Perforasi'), seri: col('No Seri Huruf')
  };
  const get = (r, k) => c[k] < 0 ? '' : r[c[k]];
  const txt = (r, k) => String(get(r, k) == null ? '' : get(r, k)).trim();
  const out = [];
  const unknown = {};
  values.slice(1).forEach((r, i) => {
    const akad = rptDay_(parseKanakaDate_(get(r, 'akad')));
    if (!akad || akad < ctx.start || akad > ctx.end) return;
    const di = txt(r, 'di').toUpperCase();
    const desaRaw = txt(r, 'desa').toUpperCase();
    const desaKey = rptDesaKey_(desaRaw, ctx.desaList);
    if (!desaKey) unknown[desaRaw || '(kosong)'] = (unknown[desaRaw || '(kosong)'] || 0) + 1;
    const num = v => { const n = parseInt(String(v).replace(/\D/g, ''), 10); return isNaN(n) ? null : n; };
    const setorRaw = txt(r, 'setor');
    const bankTxt = txt(r, 'bank').toUpperCase();
    out.push({
      i: i, akad: akad, desa: desaKey, desaRaw: desaRaw,
      suami: txt(r, 'suami').toUpperCase(), istri: txt(r, 'istri').toUpperCase(), nikS: txt(r, 'nikS'), nikI: txt(r, 'nikI'),
      umurS: num(get(r, 'umS')), umurI: num(get(r, 'umI')), pendS: txt(r, 'pdS').toUpperCase(), pendI: txt(r, 'pdI').toUpperCase(),
      statS: txt(r, 'stS').toUpperCase(), statI: txt(r, 'stI').toUpperCase(), wargaS: txt(r, 'wgS').toUpperCase(), wargaI: txt(r, 'wgI').toUpperCase(),
      statusWali: txt(r, 'wali').toUpperCase(), namaWali: txt(r, 'nWali'), penghulu: txt(r, 'pHadir') || txt(r, 'pPeriksa'),
      noAkta: txt(r, 'akta'), noDaftar: txt(r, 'daftar'), jam: txt(r, 'jam'), ntpn: txt(r, 'ntpn'),
      setor: rptDay_(parseKanakaDate_(setorRaw)), setorRaw: setorRaw,
      luar: di.indexOf('LUAR') >= 0 || di.indexOf('BEDOL') >= 0,
      bank: rptBank_(bankTxt, ctx, setorRaw),
      porf: num(get(r, 'porf')), seri: txt(r, 'seri')
    });
  });
  Object.keys(unknown).forEach(k => ctx.warnings.push('Desa "' + k + '" (' + unknown[k] + ' akad) tidak ada di daftar desa Data KUA, sehingga tidak masuk rekap per desa.'));
  out.sort(rptCmpAkad_);
  return out;
}

function rptCmpAkad_(a, b) {
  return (a.akad - b.akad) || (rptDigits_(a.noAkta) < rptDigits_(b.noAkta) ? -1 : rptDigits_(a.noAkta) > rptDigits_(b.noAkta) ? 1 : 0) || (a.i - b.i);
}

// Cerai/talak dari INPUT CERAI, dihitung menurut bulan Tanggal Akta Cerai (cadangan: Tanggal Putusan).
function rptReadCerai_(ctx) {
  const sh = ctx.ss.getSheetByName('INPUT CERAI');
  if (!sh || sh.getLastRow() < 2) return [];
  const values = sh.getRange(2, 1, sh.getLastRow() - 1, 13).getValues();
  const out = [];
  const kec = ctx.meta.kecamatan;
  const find = text => {
    const re = new RegExp('(?:DESA|KELURAHAN|KEL\\.|DS\\.?)\\s+([A-Z\\-\\. ]+?)\\s+KECAMATAN\\s+' + kec.replace(/[^A-Z]/g, ''), 'g');
    const t = String(text || '').toUpperCase();
    let m, last = '';
    while ((m = re.exec(t)) !== null) { const k = rptDesaKey_(m[1], ctx.desaList); if (k) { last = k; break; } }
    return last;
  };
  values.forEach(r => {
    if (!r.some(v => String(v).trim() !== '')) return;
    const tgl = rptDay_(parseKanakaDate_(r[12])) || rptDay_(parseKanakaDate_(r[3]));
    if (!tgl || tgl < ctx.start || tgl > ctx.end) return;
    const ket = String(r[11] || '');
    const part = label => { const m = ket.match(new RegExp(label + ':\\s*([^|]*)', 'i')); return m ? m[1].trim() : ''; };
    const talak = /TALAK/i.test(String(r[1]));
    const aS = part('Alamat suami'), aI = part('Alamat istri');
    const desa = talak ? (find(aS) || find(aI)) : (find(aI) || find(aS));
    if (!desa) ctx.warnings.push('Perkara cerai ' + r[2] + ': desa tidak terbaca dari alamat, tidak masuk rekap per desa.');
    out.push({talak: talak, perkara: String(r[2]), desa: desa, hukum: part('Hukum').toUpperCase(), keadaan: part('Keadaan').toUpperCase(), sebab: part('Sebab').toUpperCase(), tgl: tgl});
  });
  return out;
}

// Duplikat buku nikah (bukan buku rusak) pada rentang Tanggal Permohonan. Desa dicari dari MASTER DATA
// lewat Nomor Akta Nikah atau nama suami + istri; bila tidak ketemu, dihitung pada desa pertama dan diberi peringatan.
function rptReadDuplikat_(ctx) {
  const sh = ctx.ss.getSheetByName('INPUT DUPLIKAT');
  if (!sh || sh.getLastRow() < 2) return [];
  const dv = sh.getDataRange().getValues();
  const dh = dv[0].map(normalizeHeader_);
  const ix = n => dh.indexOf(normalizeHeader_(n));
  const iDs = ix('Desa'), iT = ix('Tanggal Permohonan'), iW = ix('Waktu Input'), iJ = ix('Jenis'), iA = ix('Nomor Akta Nikah'), iS = ix('Nama Suami'), iI = ix('Nama Istri'), iN = ix('Nomor Duplikat');
  const byAkta = {}, byNama = {};
  const ms = ctx.ss.getSheetByName('MASTER DATA');
  if (ms && ms.getLastRow() > 1) {
    const mv = ms.getDataRange().getValues(), mh = mv[0].map(normalizeHeader_);
    const mc = n => mh.indexOf(normalizeHeader_(n));
    const cD = mc('Nama Desa / Kelurahan'), cA = mc('NO AKTA NIKAH'), cS = mc('Nama Suami'), cI = mc('Nama Istri');
    mv.slice(1).forEach(r => {
      const desa = cD < 0 ? '' : rptDesaKey_(r[cD], ctx.desaList);
      if (!desa) return;
      if (cA >= 0 && rptKey_(r[cA])) byAkta[rptKey_(r[cA])] = desa;
      if (cS >= 0 && cI >= 0) byNama[rptKey_(r[cS]) + '|' + rptKey_(r[cI])] = desa;
    });
  }
  const out = [];
  dv.slice(1).forEach(r => {
    if (r.every(x => x === '' || x == null)) return;
    if (iJ >= 0 && /rusak/i.test(String(r[iJ]))) return;
    const tgl = rptDay_((iT >= 0 ? parseKanakaDate_(r[iT]) : null) || (iW >= 0 ? parseKanakaDate_(r[iW]) : null));
    if (!tgl || tgl < ctx.start || tgl > ctx.end) return;
    let desa = (iDs >= 0 && rptDesaKey_(r[iDs], ctx.desaList)) || (iA >= 0 && byAkta[rptKey_(r[iA])]) || (iS >= 0 && iI >= 0 && byNama[rptKey_(r[iS]) + '|' + rptKey_(r[iI])]) || '';
    if (!desa) ctx.warnings.push('Duplikat ' + (iN >= 0 ? r[iN] : '') + ' (' + (iS >= 0 ? r[iS] : '') + '): desa belum dipilih di Input Duplikat, dihitung pada ' + ctx.desaList[0] + '.');
    out.push({desa: desa || ctx.desaList[0], tgl: tgl});
  });
  return out;
}

// ---------------------------------------------------------------- bantu hitung

function rptZeros_(n) { const a = []; for (let i = 0; i < n; i++) a.push(0); return a; }
function rptByDesa_(ctx, width) {
  const map = {}; const rows = ctx.desaList.map((d, i) => { const row = {no: i + 1, desa: d, v: rptZeros_(width)}; map[d] = row; return row; });
  return {map: map, rows: rows};
}
function rptTotals_(rows, width) { const t = rptZeros_(width); rows.forEach(r => r.v.forEach((x, i) => { t[i] += x; })); return t; }

function rptEdu_(s) {
  const t = String(s || '').toUpperCase();
  if (!t) return -1;
  if (/STRATA[\s-]*(III|3)(?!I)|\bS[\s-]*3\b|DOKTOR/.test(t)) return 5;
  if (/STRATA[\s-]*(II|2)(?!I)|\bS[\s-]*2\b|MAGISTER/.test(t)) return 4;
  if (/DIPLOMA|AKADEMI|SARJANA|STRATA[\s-]*(I|1)\b|\bS[\s-]*1\b/.test(t)) return 3;
  if (/SLTA|SMA|SMK|\bMA\b|ALIYAH/.test(t)) return 2;
  if (/SLTP|SMP|MTS|TSANAWIYAH/.test(t)) return 1;
  if (/\bSD\b|\bMI\b|SEKOLAH DASAR|IBTIDAIYAH|TIDAK|BELUM/.test(t)) return 0;
  return -1;
}
function rptAge_(n) { if (n == null) return -1; if (n < 19) return 0; if (n <= 21) return 1; if (n <= 30) return 2; return 3; }

// Jenis wali. Status Wali kosong dianggap NASAB kecuali nama wali sama dengan nama penghulu (berarti wali hakim).
function rptWali_(r, ctx) {
  const s = r.statusWali;
  if (/ADHAL|ADLAL/.test(s)) return {k: 'adhal', reason: 'c', inferred: false};
  if (/HAKIM/.test(s)) {
    let reason = 'f';
    if (/MAFQUD|MAFKUD/.test(s)) reason = 'b'; else if (/TIDAK ADA/.test(s)) reason = 'a'; else if (/IKHROM|IHRAM/.test(s)) reason = 'e'; else if (/TIDAK BISA|HADIR/.test(s)) reason = 'd';
    return {k: 'hakim', reason: reason, inferred: false};
  }
  if (/NASAB/.test(s)) return {k: 'nasab', inferred: false};
  const w = rptBaseName_(r.namaWali);
  if (w && (ctx.penghuluBase[w] || w === rptBaseName_(r.penghulu))) return {k: 'hakim', reason: 'f', inferred: true};
  return {k: 'nasab', inferred: true};
}
function rptNoteWaliInferred_(ctx) {
  if (ctx._waliNoted) return; ctx._waliNoted = true;
  const n = ctx.rows.filter(r => !r.statusWali).length;
  if (n) ctx.warnings.push('Status Wali kosong pada ' + n + ' akad; dihitung dari nama wali (NASAB, kecuali wali sama dengan penghulu = Hakim lain-lain). Lengkapi Laporan Pendaftaran agar pasti.');
}
function rptPoligami_(r) { return /BERISTRI|POLIGAMI/.test(r.statS); }
function rptAsing_(w) { return !!w && !/^(WNI|INDONESIA|INDONESIA \(WNI\))$/.test(w); }

function rptFmtJam_(s) {
  const m = String(s || '').match(/(\d{1,2})[:.](\d{2})(?:[:.](\d{2}))?/);
  return m ? (m[1].length < 2 ? '0' + m[1] : m[1]) + ':' + m[2] + ':' + (m[3] || '00') : '';
}

// ---------------------------------------------------------------- laporan

// L1: kolom 3..25 → indeks 0..22
function rptL1_(ctx) {
  rptNoteWaliInferred_(ctx);
  const d = rptByDesa_(ctx, 23);
  ctx.rows.forEach(r => {
    const row = d.map[r.desa]; if (!row) return; const v = row.v;
    v[0]++;
    const w = rptWali_(r, ctx);
    if (w.k === 'nasab') v[1]++; else if (w.k === 'adhal') v[2]++; else v[3]++;
    if (rptAsing_(r.wargaS) && !rptAsing_(r.wargaI)) v[5]++;
    else if (rptAsing_(r.wargaI) && !rptAsing_(r.wargaS)) v[6]++;
    if (rptPoligami_(r)) { v[7]++; ctx.warnings.push('Poligami terdeteksi pada ' + r.suami + ' (dihitung Poligami II); periksa jumlah istri.'); }
    if (r.luar) v[11]++; else v[10]++;
  });
  ctx.cerai.forEach(c => { const row = d.map[c.desa]; if (!row) return; if (c.talak) row.v[16]++; else row.v[19]++; });
  (ctx.duplikat || []).forEach(x => { const row = d.map[x.desa]; if (row) row.v[15]++; });
  return {rows: d.rows, total: rptTotals_(d.rows, 23)};
}

function rptL2Pend_(ctx) {
  const d = rptByDesa_(ctx, 13);
  const bad = {};
  ctx.rows.forEach(r => {
    const row = d.map[r.desa]; if (!row) return; const v = row.v;
    v[0]++;
    const a = rptEdu_(r.pendS), b = rptEdu_(r.pendI);
    if (a >= 0) v[1 + a]++; else bad[r.pendS || '(kosong)'] = 1;
    if (b >= 0) v[7 + b]++; else bad[r.pendI || '(kosong)'] = 1;
  });
  Object.keys(bad).forEach(k => ctx.warnings.push('Pendidikan "' + k + '" tidak dikenali untuk L2 Pendidikan, tidak dihitung.'));
  return {rows: d.rows, total: rptTotals_(d.rows, 13)};
}

function rptL2Usia_(ctx) {
  const d = rptByDesa_(ctx, 9);
  let missing = 0;
  ctx.rows.forEach(r => {
    const row = d.map[r.desa]; if (!row) return; const v = row.v;
    v[0]++;
    const a = rptAge_(r.umurS), b = rptAge_(r.umurI);
    if (a >= 0) v[1 + a]++; else missing++;
    if (b >= 0) v[5 + b]++; else missing++;
  });
  if (missing) ctx.warnings.push('Umur kosong pada ' + missing + ' data suami/istri; tidak dihitung di L2 Usia.');
  return {rows: d.rows, total: rptTotals_(d.rows, 9)};
}

// L3: mutasi stok formulir, dihitung dari buku besar stok (Stok.gs): STOK MASUK + akad (MASTER DATA) + INPUT DUPLIKAT.
function rptL3_(ctx) {
  const c = stokCompute_(ctx.ss, ctx.start, ctx.end, ctx.warnings);
  if (!c.N.ada && !c.NB.ada && !c.NA.ada) ctx.warnings.push('Stok masuk belum dicatat, sehingga L3 kosong. Isi stok masuk di menu Stok (tanggal masuk = tanggal mulai dicatat di Kanaka).');
  else {
    if (!c.NA.ada) ctx.warnings.push('Stok masuk NA belum dicatat di menu Stok.');
    if (!c.N.ada) ctx.warnings.push('Stok masuk N belum dicatat di menu Stok.');
    if (!c.NB.ada) ctx.warnings.push('Stok masuk NB belum dicatat di menu Stok.');
  }
  const line = x => ({masuk: x.masuk, seriMasuk: '', keluar: x.keluar, seriKeluar: '', sisa: x.sisa, seriSisa: '', ket: ''});
  const blank = () => ({masuk: 0, seriMasuk: '', keluar: 0, seriKeluar: '', sisa: 0, seriSisa: '', ket: ''});
  const naBatches = c.NA.batches.length ? c.NA.batches : [blank()];
  // Periksa silang dengan No Perforasi di MASTER DATA (hanya peringatan).
  const porf = ctx.rows.map(r => r.porf).filter(x => x != null);
  if (porf.length && c.NA.firstUsed != null && Math.min.apply(null, porf) !== c.NA.firstUsed) {
    ctx.warnings.push('Nomor porporasi pertama yang keluar menurut hitungan stok (' + c.NA.firstUsed + ') berbeda dengan No Perforasi terkecil di MASTER DATA (' + Math.min.apply(null, porf) + '). Periksa urutan stok masuk, tanggal masuk, atau data duplikat.');
  }
  return {rows: [
    {no: 1, nama: 'Model N', batches: [line(c.N)], ket: ''},
    {no: 2, nama: 'Model NB', batches: [line(c.NB)], ket: ''},
    {no: 3, nama: 'Model NA', batches: naBatches, ket: ''},
    {no: 4, nama: 'Model DN', batches: [line(c.DN)], ket: ''},
    {no: 5, nama: 'Model KN', batches: [line(c.KN)], ket: ''}
  ]};
}

// L4 mengikuti aturan yang sama dengan getL4Report: satu baris per pasangan akad luar KUA.
function rptL4_(ctx) {
  const rows = ctx.rows.filter(r => r.luar).map((r, i) => ({no: i + 1, desa: r.desa || r.desaRaw, jumlah: 1,
    tglSetor: r.setor ? fmtDMY_(r.setor) : r.setorRaw, jumlahSetor: RPT_TARIF, tglNikah: fmtDMY_(r.akad), penyetor: r.istri, ket: ''}));
  ctx.rows.filter(r => r.luar).forEach((r, i) => {
    const lab = 'L4 baris ' + (i + 1) + ' (' + (r.desa || r.desaRaw) + ', ' + r.istri + ')';
    if (!r.setor) ctx.warnings.push(lab + ': tanggal setor kosong atau tidak terbaca.');
    else { const gap = Math.round((r.akad - r.setor) / 86400000); if (gap < 0 || gap > 120) ctx.warnings.push(lab + ': tanggal setor ' + fmtDMY_(r.setor) + ' janggal terhadap tanggal nikah ' + fmtDMY_(r.akad) + '.'); }
  });
  return {rows: rows};
}

function rptBimwin_(ctx) {
  const sh = ctx.ss.getSheetByName('LAPORAN BIMBINGAN');
  const res = {byAkta: {}, byDaftar: {}, byNik: {}, ok: false};
  if (!sh || sh.getLastRow() < 2) return res;
  const values = sh.getDataRange().getValues();
  const h = values[0].map(normalizeHeader_);
  const ix = n => h.indexOf(normalizeHeader_(n));
  const c = {daftar: ix('No Daftar'), akta: ix('No Akta'), nikS: ix('NIK Calon Suami'), nikI: ix('NIK Calon Istri'), stS: ix('Status Bimwin Suami'), stI: ix('Status Bimwin Istri')};
  if (c.stS < 0 || c.stI < 0) return res;
  res.ok = true;
  values.slice(1).forEach(r => {
    const rec = {s: /SELESAI|SUDAH|LULUS|SERTIFIKAT/i.test(String(r[c.stS])), i: /SELESAI|SUDAH|LULUS|SERTIFIKAT/i.test(String(r[c.stI]))};
    if (c.akta >= 0 && rptDigits_(r[c.akta])) res.byAkta[rptDigits_(r[c.akta])] = rec;
    if (c.daftar >= 0 && rptKey_(r[c.daftar])) res.byDaftar[rptKey_(r[c.daftar])] = rec;
    if (c.nikS >= 0 && rptDigits_(r[c.nikS])) res.byNik[rptDigits_(r[c.nikS])] = rec;
    if (c.nikI >= 0 && rptDigits_(r[c.nikI])) res.byNik[rptDigits_(r[c.nikI])] = rec;
  });
  return res;
}

function rptL5_(ctx) {
  const b = rptBimwin_(ctx);
  if (!b.ok) ctx.warnings.push('Sheet LAPORAN BIMBINGAN kosong atau kolom statusnya tidak ditemukan; sertifikat Bimwin di L5 dihitung 0.');
  const d = rptByDesa_(ctx, 3);
  let miss = 0;
  ctx.rows.forEach(r => {
    const row = d.map[r.desa]; if (!row) return;
    row.v[0]++;
    const rec = b.byAkta[rptDigits_(r.noAkta)] || b.byDaftar[rptKey_(r.noDaftar)] || b.byNik[rptDigits_(r.nikS)] || b.byNik[rptDigits_(r.nikI)];
    if (!rec) { miss++; return; }
    if (rec.s) row.v[1]++;
    if (rec.i) row.v[2]++;
  });
  if (b.ok && miss) ctx.warnings.push(miss + ' pasangan tidak ditemukan di LAPORAN BIMBINGAN (tidak dihitung punya sertifikat Bimwin).');
  return {rows: d.rows, total: rptTotals_(d.rows, 3)};
}

// Sheet DATA DESA lama (hanya dibaca bila masih ada dan tool belum diisi). Tidak lagi dibuat otomatis.
function rptDataDesaLegacy_(ctx) {
  const sh = ctx.ss.getSheetByName('DATA DESA');
  if (!sh || sh.getLastRow() < 2) return null;
  const map = {};
  sh.getDataRange().getValues().slice(1).forEach(r => { const k = rptDesaKey_(r[0], ctx.desaList); if (k) map[k] = r.slice(1).map(x => Number(x) || 0); });
  return map;
}

const rptR2_ = x => Math.round((Number(x) || 0) * 100) / 100;

// Kolom Model A 3..25 → indeks 0..22. Tempat ibadah, PM, Bazis, dan wakaf diambil dari tool (Wakaf.gs);
// bila tool belum diisi dan DATA DESA lama masih ada, DATA DESA dipakai sementara.
function rptModelA_(ctx) {
  const agg = toolAggregate_(ctx.ss, ctx.desaList, ctx.end);
  const legacy = rptDataDesaLegacy_(ctx);
  const z = rptZeros_(12);
  const d = rptByDesa_(ctx, 23);
  ctx.rows.forEach(r => {
    const row = d.map[r.desa]; if (!row) return; const v = row.v;
    v[0]++;
    if (rptPoligami_(r)) v[1]++;
    if ((r.umurS != null && r.umurS < 19) || (r.umurI != null && r.umurI < 19)) v[2]++;
  });
  ctx.cerai.forEach(c => { const row = d.map[c.desa]; if (row) row.v[3]++; });
  [['ibadah', 'Rumah Ibadah (masjid, langgar, musholla, PM)', 'menu Rumah Ibadah'], ['bazis', 'Bazis', 'menu Wakaf & Bazis'], ['wakaf', 'Perwakafan dan luas tanah', 'menu Wakaf & Bazis']].forEach(([k, label, menu]) => {
    if (agg.has[k]) return;
    ctx.warnings.push(legacy ? 'Model A: ' + label + ' masih memakai sheet DATA DESA lama. Isi ' + menu + ' agar data bisa dikelola di aplikasi.' : 'Model A: ' + label + ' kosong (dihitung 0). Isi ' + menu + '.');
  });
  d.rows.forEach(row => {
    const v = row.v, s = (legacy && legacy[row.desa]) || z;
    const ib = agg.has.ibadah ? (agg.ibadah[row.desa] || {}) : {MASJID: s[0], LANGGAR: s[1], MUSHOLLA: s[2], PM: s[3]};
    const bz = agg.has.bazis ? (agg.bazis[row.desa] || {}) : {KABUPATEN: s[4], KECAMATAN: s[5], DESA: s[6]};
    let wk;
    if (agg.has.wakaf) { const w = agg.wakaf[row.desa] || {sert: [0, 0], aiw: [0, 0], belum: [0, 0]}; wk = {lokasi: w.sert[0] + w.aiw[0] + w.belum[0], sert: w.sert[0], aiw: w.aiw[0], belum: w.belum[0], luas: rptR2_(w.sert[1] + w.aiw[1] + w.belum[1])}; }
    else wk = {lokasi: s[7], sert: s[8], aiw: s[9], belum: s[10], luas: s[11]};
    v[4] = 0;                 // rujuk (belum ada sumber data)
    v[5] = v[0] + v[4];       // jumlah
    v[6] = v[0];              // penasihatan perkawinan
    v[7] = 0;                 // perselisihan
    v[8] = v[3];              // penasihatan perceraian
    v[9] = 0;                 // penyelesaian kasus
    v[10] = ib.MASJID || 0; v[11] = ib.LANGGAR || 0; v[12] = ib.MUSHOLLA || 0; v[13] = v[10] + v[11] + v[12];
    v[14] = ib.PM || 0;
    v[15] = bz.KABUPATEN || 0; v[16] = bz.KECAMATAN || 0; v[17] = bz.DESA || 0;
    v[18] = wk.lokasi; v[19] = wk.sert; v[20] = wk.aiw; v[21] = wk.belum;
    v[22] = wk.luas;
  });
  const total = rptTotals_(d.rows, 23); total[22] = rptR2_(total[22]);
  return {rows: d.rows, total: total};
}

// Model F7: jumlah tanah wakaf menurut bidang, luas, dan status (bersertifikat / ber-AIW / belum ber-AIW) per desa, dari tool Wakaf.
function rptF7_(ctx) {
  const agg = toolAggregate_(ctx.ss, ctx.desaList, ctx.end);
  if (!agg.has.wakaf) ctx.warnings.push('Model F7: tool Wakaf belum berisi data. Isi di menu Wakaf & Bazis (bisa mulai dari saldo awal).');
  const d = rptByDesa_(ctx, 8);
  d.rows.forEach(row => {
    const w = agg.wakaf[row.desa]; if (!w) return;
    row.v = [w.sert[0], rptR2_(w.sert[1]), w.aiw[0], rptR2_(w.aiw[1]), w.belum[0], rptR2_(w.belum[1]),
      w.sert[0] + w.aiw[0] + w.belum[0], rptR2_(w.sert[1] + w.aiw[1] + w.belum[1])];
  });
  const total = rptTotals_(d.rows, 8).map((x, i) => i % 2 ? rptR2_(x) : x);
  return {rows: d.rows, total: total};
}

function rptSebab_(s) {
  if (/TINGGAL|MENINGGALKAN/.test(s)) return 0; if (/EKONOMI/.test(s)) return 1; if (/BIOLOGIS/.test(s)) return 2;
  if (/DIMADU|POLIGAMI/.test(s)) return 3; if (/MORIL/.test(s)) return 4; if (/POLITIS/.test(s)) return 5; return 6;
}

function rptNtcr_(ctx) {
  rptNoteWaliInferred_(ctx);
  const z = n => rptZeros_(n);
  const o = {nasab: 0, hakim: 0, poligami: z(3), umurS: z(4), umurI: z(4), dimadu: {perawan: 0, janda: 0}, perawan: 0,
    janda: {cerai: 0, wafat: 0}, talak: z(3), sebab: z(7), macam: z(5), cerai: 0, rujuk: z(2),
    mono: {jp: 0, dp: 0, jj: 0, dj: 0}, hakimKarena: z(6), miskin: z(4), bedolan: 0};
  ctx.rows.forEach(r => {
    const w = rptWali_(r, ctx);
    if (w.k === 'nasab') o.nasab++;
    else { o.hakim++; o.hakimKarena['abcdef'.indexOf(w.reason)]++; }
    const pol = rptPoligami_(r);
    if (pol) o.poligami[0]++;
    if (r.umurS != null) o.umurS[rptAge_(r.umurS)]++;
    if (r.umurI != null) o.umurI[rptAge_(r.umurI)]++;
    const istriJanda = /CERAI/.test(r.statI), istriPerawan = /BELUM/.test(r.statI);
    if (istriPerawan) o.perawan++;
    if (istriJanda) { if (/MATI|WAFAT/.test(r.statI)) o.janda.wafat++; else o.janda.cerai++; }
    if (pol) { if (istriPerawan) o.dimadu.perawan++; else if (istriJanda) o.dimadu.janda++; }
    else {
      const duda = /CERAI/.test(r.statS);
      if (!duda && !istriJanda) o.mono.jp++; else if (duda && !istriJanda) o.mono.dp++; else if (!duda && istriJanda) o.mono.jj++; else o.mono.dj++;
    }
    if (r.luar) o.bedolan++;
  });
  ctx.cerai.forEach(c => {
    if (!c.talak) { o.cerai++; return; }
    o.talak[0]++;
    o.sebab[rptSebab_(c.sebab)]++;
    if (/QOBLA|QABLA/.test(c.keadaan)) o.macam[0]++; else if (c.keadaan) o.macam[1]++;
    if (/RAJ/.test(c.hukum)) o.macam[2]++; else if (/KUBR/.test(c.hukum)) o.macam[4]++; else if (c.hukum) o.macam[3]++;
  });
  return o;
}

function rptPencatatan_(ctx) {
  const list = ctx.rows.slice().sort((a, b) => rptDigits_(a.noAkta) < rptDigits_(b.noAkta) ? -1 : rptDigits_(a.noAkta) > rptDigits_(b.noAkta) ? 1 : a.akad - b.akad);
  return {rows: list.map((r, i) => ({no: i + 1, suami: r.suami, nikS: r.nikS, istri: r.istri, nikI: r.nikI, akta: (r.noAkta || '') + ' - ' + fmtDMY_(r.akad), alamat: r.desa || r.desaRaw}))};
}

// Nikah di bawah umur: salah satu/kedua catin berusia kurang dari 19 tahun (batas minimal UU No. 16 Tahun 2019) saat akad.
const RPT_UMUR_MIN = 19;
/** Bank penerima dari kolom NAMA BANK (nama singkat atau lengkap). Kosong = default dengan peringatan. */
function rptBank_(t, ctx, setorRaw) {
  t = String(t || '').toUpperCase();
  if (/MANDIRI|\b008\b/.test(t)) return 'MANDIRI';
  if (/\bBNI\b|NEGARA\s+INDONESIA|\b009\b|BNI46/.test(t)) return 'BNI';
  if (/\bBRI\b|RAKYAT\s+INDONESIA|\b002\b|BRIVA/.test(t)) return 'BRI';
  if (t.trim()) { ctx.bankLain = ctx.bankLain || {}; ctx.bankLain[t.trim()] = (ctx.bankLain[t.trim()] || 0) + 1; return 'LAIN'; }
  if (setorRaw) ctx.bankKosong = (ctx.bankKosong || 0) + 1;   // sudah setor tetapi banknya tidak tercatat
  return RPT_BANK_DEFAULT;
}

function rptBawahUmur_(ctx) {
  const list = ctx.rows.filter(r => (r.umurS != null && r.umurS < RPT_UMUR_MIN) || (r.umurI != null && r.umurI < RPT_UMUR_MIN));
  const noAge = ctx.rows.filter(r => r.umurS == null && r.umurI == null).length;
  if (noAge) ctx.warnings.push('Nikah di Bawah Umur: ' + noAge + ' akad tidak punya Umur Suami/Istri di MASTER DATA sehingga tidak bisa diperiksa. Impor Laporan Akta bila belum.');
  return {min: RPT_UMUR_MIN, total: ctx.rows.length, rows: list.map((r, i) => ({no: i + 1, tgl: fmtDMY_(r.akad), desa: r.desa || r.desaRaw,
    suami: r.suami, umurS: r.umurS, nikS: r.nikS, bdS: r.umurS != null && r.umurS < RPT_UMUR_MIN,
    istri: r.istri, umurI: r.umurI, nikI: r.nikI, bdI: r.umurI != null && r.umurI < RPT_UMUR_MIN}))};
}

function rptDaftarPenghulu_(ctx) {
  const list = ctx.rows.filter(r => r.luar).sort((a, b) => a.akad - b.akad || (rptDigits_(a.noAkta) < rptDigits_(b.noAkta) ? -1 : 1));
  return {rows: list.map((r, i) => ({no: i + 1, akta: r.noAkta, tgl: fmtDMY_(r.akad), penghulu: r.penghulu, suami: r.suami, istri: r.istri, alamat: r.desa || r.desaRaw}))};
}

// Desa dari "Alamat Akad Nikah" SIMPONI, mis. "RT 002 RW 001 DS. CRABAK KEC. SLAHUNG ..." atau "... DS/KEC. SLAHUNG ...".
function rptDesaFromAlamat_(text, list, kecamatan) {
  const t = String(text || '').toUpperCase().replace(/\s+/g, ' ').trim();
  if (!t) return '';
  if (kecamatan && /\bDE?S\.?\s*\/\s*KEC/.test(t)) return rptDesaKey_(String(kecamatan).toUpperCase(), list);          // desa = kecamatan
  let m = t.match(/\bDE?S(?:A)?\.?\s+([A-Z][A-Z\- ]*?)\s+KEC/);
  if (m) { const k = rptDesaKey_(m[1], list); if (k) return k; }
  const sebelumKec = t.split(/\bKEC/)[0];                                             // cadangan: nama desa di sebelum "KEC"
  return rptDesaKey_(sebelumKec, list);
}

// Laporan Pendaftaran Nikah Luar Kantor: dihitung dari LAPORAN SIMPONI menurut "Tanggal dan Jam Setor" pada periode laporan.
// Sheet SIMPONI boleh berisi banyak bulan (mis. 3 bulan); hanya baris yang setornya jatuh di periode yang dihitung.
function rptPendaftaranBd_(ctx) {
  const d = rptByDesa_(ctx, 10);
  const sh = ctx.ss.getSheetByName('LAPORAN SIMPONI');
  if (!sh || sh.getLastRow() < 2) { ctx.warnings.push('Sheet LAPORAN SIMPONI kosong; Laporan Pendaftaran Nikah Luar Kantor tidak dapat dihitung.'); return {rows: d.rows, total: rptTotals_(d.rows, 10)}; }
  const values = sh.getDataRange().getValues();
  const h = values[0].map(normalizeHeader_); const ix = n => h.indexOf(normalizeHeader_(n));
  const cT = ix('Tanggal dan Jam Setor'), cA = ix('Alamat Akad Nikah'), cDi = ix('Nikah Di'), cN = ix('No NTPN'), cB = ix('No Billing'), cNom = ix('Nominal Setor');
  const cBank = h.findIndex(x => /BANK/.test(String(x).toUpperCase()));
  if (cBank < 0) ctx.warnings.push('Pendaftaran Nikah Luar Kantor: kolom bank tidak ada di LAPORAN SIMPONI, semua dihitung ' + RPT_BANK_DEFAULT + '.');
  if (cT < 0) throw new Error('Kolom "Tanggal dan Jam Setor" tidak ada di LAPORAN SIMPONI.');
  if (cA < 0) throw new Error('Kolom "Alamat Akad Nikah" tidak ada di LAPORAN SIMPONI.');
  let unresolved = 0, total = 0, outside = 0; const seen = {}; const bad = [];
  values.slice(1).forEach(r => {
    if (r.every(x => x === '' || x == null)) return;
    const t = rptDay_(parseKanakaDate_(r[cT]));
    if (!t) return;
    if (t < ctx.start || t > ctx.end) { outside++; return; }
    if (cDi >= 0 && /KUA|KANTOR/i.test(String(r[cDi])) && !/LUAR|BEDOL/i.test(String(r[cDi]))) return;
    const dupKey = (cN >= 0 && r[cN] ? 'N' + r[cN] : '') || (cB >= 0 && r[cB] ? 'B' + r[cB] : '');
    if (dupKey) { if (seen[dupKey]) return; seen[dupKey] = true; }      // data SIMPONI yang terimpor dobel dihitung sekali
    total++;
    const k = rptDesaFromAlamat_(r[cA], ctx.desaList, ctx.meta.kecamatan);
    const row = k ? d.map[k] : null;
    if (!row) { unresolved++; bad.push(String(r[cA] || '(alamat kosong)')); return; }
    row.v[0]++; row.v[1]++;      // sudah setor (ada di SIMPONI) = setor ke bank
    const bk = cBank >= 0 ? rptBank_(r[cBank], ctx, true) : RPT_BANK_DEFAULT;
    row.v[bk === 'MANDIRI' ? 4 : bk === 'BNI' ? 6 : bk === 'LAIN' ? 7 : 5]++;
    row.v[8]++;
  });
  if (unresolved) ctx.warnings.push('Pendaftaran Nikah Luar Kantor: ' + unresolved + ' dari ' + total + ' baris SIMPONI tidak terbaca desanya (tidak masuk rekap): ' + bad.slice(0, 3).join(' | ') + (bad.length > 3 ? ' ...' : '') + '. Pastikan nama desa ada di Data KUA.');
  if (!total) ctx.warnings.push('Pendaftaran Nikah Luar Kantor: tidak ada baris LAPORAN SIMPONI dengan "Tanggal dan Jam Setor" pada periode ' + fmtDMY_(ctx.start) + ' s.d. ' + fmtDMY_(ctx.end) + ' (' + outside + ' baris di luar periode).');
  return {rows: d.rows, total: rptTotals_(d.rows, 10)};
}

function rptRealisasi_(ctx) {
  const rows = ctx.rows.map((r, i) => ({no: i + 1, ntpn: r.ntpn, tglSetor: r.setor ? fmtDMY_(r.setor) : '', tglAkad: fmtDMY_(r.akad),
    nama: r.suami + ' - ' + r.istri, kantor: r.luar ? 0 : 1, luar: r.luar ? 1 : 0, bank: r.luar ? r.bank : '', penghulu: r.penghulu, jam: rptFmtJam_(r.jam)}));
  ctx.rows.forEach((r, i) => { if (r.luar && !r.ntpn) ctx.warnings.push('Realisasi PNBP baris ' + (i + 1) + ' (' + r.suami + '): No NTPN kosong.'); });
  // Rekap penghulu yang menghadiri
  const names = [];
  const add = n => { const b = rptBaseName_(n); if (b && !names.some(x => x.base === b)) names.push({base: b, nama: String(n).trim(), kantor: 0, luar: 0}); };
  add(ctx.kua.namaKepalaKua); add(ctx.kua.namaPenghulu1); add(ctx.kua.namaPenghulu2); add(ctx.kua.namaPenghulu3);
  ctx.rows.forEach(r => { add(r.penghulu); });
  ctx.rows.forEach(r => { const p = names.find(x => x.base === rptBaseName_(r.penghulu)); if (!p) return; if (r.luar) p.luar++; else p.kantor++; });
  return {rows: rows, penghulu: names.map(p => ({nama: p.nama, kantor: p.kantor, luar: p.luar}))};
}

function rptPenerimaan_(ctx) {
  const d = rptByDesa_(ctx, 12);   // 0 total,1 kantor,2 luar,3 nonSKTM,4 SKTM,5 bencana,6 mandiri,7 BRI,8 BNI,9 lain,10 jumlah,11 rupiah
  ctx.rows.forEach(r => {
    const row = d.map[r.desa]; if (!row) return; const v = row.v;
    v[0]++;
    if (!r.luar) { v[1]++; return; }
    v[2]++; v[3]++;
    v[r.bank === 'MANDIRI' ? 6 : r.bank === 'BNI' ? 8 : r.bank === 'LAIN' ? 9 : 7]++;
  });
  d.rows.forEach(row => { row.v[10] = row.v[3]; row.v[11] = row.v[3] * RPT_TARIF; });
  return {rows: d.rows, total: rptTotals_(d.rows, 12)};
}

function rptRekap_(ctx) {
  const list = ctx.rows.filter(r => r.luar);
  const rows = list.map((r, i) => ({no: i + 1, daftar: r.noDaftar, tglTransfer: r.setor ? fmtDMY_(r.setor) : r.setorRaw, biaya: RPT_TARIF, suami: r.suami, istri: r.istri, ntpn: r.ntpn, alamat: r.desa || r.desaRaw}));
  return {rows: rows, total: rows.length * RPT_TARIF};
}
