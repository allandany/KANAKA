/**
 * Dokumen per perkara / per calon pengantin:
 *  - Model T (Buku Pendaftaran Cerai Talak) dan Model C (Buku Pendaftaran Cerai Gugat) dari INPUT CERAI (data ALIP)
 *  - Model N8 (Berita Acara Pemeriksaan) dari MASTER DATA
 * Data yang tidak ada di ALIP (tempat/tgl lahir, pekerjaan, talak ke-, iddah, keadaan istri) diisi otomatis
 * dari aturan yang ditetapkan pengguna dan dapat diubah; perubahan disimpan di sheet CERAI TAMBAHAN.
 */

const CERAI_EXTRA_SHEET = 'CERAI TAMBAHAN';
const CERAI_EXTRA_HEADERS = ['Nomor Perkara', 'TTL Suami', 'Pekerjaan Suami', 'TTL Istri', 'Pekerjaan Istri', 'Talak Ke', 'Keadaan Istri', 'Iddah', 'Waktu Ubah'];
const DOK_HARI_ = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
const DOK_ROMAWI_ = ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X', 'XI', 'XII'];
const DOK_PEKERJAAN_DEFAULT = 'Wiraswasta';
const DOK_IDDAH_HARI = 90;

// Kode kabupaten/kota (4 digit pertama NIK) → tempat lahir. Yang tidak ada di daftar dikosongkan dan bisa diisi lewat tombol Edit.
const DOK_KAB_NIK_ = {
  '3501': 'Pacitan', '3502': 'Ponorogo', '3503': 'Trenggalek', '3504': 'Tulungagung', '3505': 'Blitar', '3506': 'Kediri',
  '3507': 'Malang', '3508': 'Lumajang', '3509': 'Jember', '3510': 'Banyuwangi', '3511': 'Bondowoso', '3512': 'Situbondo',
  '3513': 'Probolinggo', '3514': 'Pasuruan', '3515': 'Sidoarjo', '3516': 'Mojokerto', '3517': 'Jombang', '3518': 'Nganjuk',
  '3519': 'Madiun', '3520': 'Magetan', '3521': 'Ngawi', '3522': 'Bojonegoro', '3523': 'Tuban', '3524': 'Lamongan',
  '3525': 'Gresik', '3526': 'Bangkalan', '3527': 'Sampang', '3528': 'Pamekasan', '3529': 'Sumenep',
  '3571': 'Kediri', '3572': 'Blitar', '3573': 'Malang', '3574': 'Probolinggo', '3575': 'Pasuruan', '3576': 'Mojokerto',
  '3577': 'Madiun', '3578': 'Surabaya', '3579': 'Batu'
};

function dokDateStr_(d) { return d ? pad2_(d.getDate()) + '-' + pad2_(d.getMonth() + 1) + '-' + d.getFullYear() : ''; }
function dokIndo_(d) { return d ? pad2_(d.getDate()) + ' ' + BULAN_ID_[d.getMonth()] + ' ' + d.getFullYear() : ''; }
function dokCfg_(config) {
  if (!config || !config.start || !config.end) throw new Error('Periode laporan belum lengkap.');
  const start = isoToDate_(config.start), end = isoToDate_(config.end);
  if (isNaN(start.getTime()) || isNaN(end.getTime()) || start > end) throw new Error('Rentang tanggal tidak valid.');
  return {start: start, end: end};
}
function dokDay_(v) { const d = parseKanakaDate_(v); return d ? new Date(d.getFullYear(), d.getMonth(), d.getDate()) : null; }

function dokMeta_(kua) {
  const kecamatan = String(kua.kuaKecamatan || '').replace(/^\s*(kantor urusan agama|kua)?\s*(kecamatan)?\s*/i, '').trim();
  return {
    kecamatan: kecamatan.toUpperCase(), kabupaten: String(kua.kabupatenKota || '').toUpperCase(),
    provinsi: String(kua.provinsi || '').toUpperCase(), kepala: String(kua.namaKepalaKua || ''), nip: String(kua.nipKepalaKua || ''),
    alamat: String(kua.alamatKua || '')
  };
}

// Pengaturan Surat Tugas (logo Kemenag, jabatan, teks placeholder tanda tangan elektronik), disimpan permanen.
function getSuratTugasSetting() {
  const P = PropertiesService.getScriptProperties();
  let o = {};
  try { o = JSON.parse(P.getProperty('SURAT_TUGAS') || '{}') || {}; } catch (e) { o = {}; }
  return {simkahUrl: o.simkahUrl || 'https://simkah4.kemenag.go.id/8514c12f-8ebb-4cbb-9455-232994372954?no_daftar=', logo: o.logo || '', jabatan: o.jabatan || 'Penghulu Ahli Madya', ttd: o.ttd === undefined ? '${ttd_pengirim}' : o.ttd, nomor: o.nomor === undefined ? '${nomor_naskah}' : o.nomor};
}
function saveSuratTugasSetting(d) {
  d = d || {};
  if (d.logo && String(d.logo).length > 400000) throw new Error('Gambar logo terlalu besar (maksimal sekitar 300 KB).');
  const cur = getSuratTugasSetting();
  ['logo', 'jabatan', 'ttd', 'nomor', 'simkahUrl'].forEach(k => { if (d[k] !== undefined) cur[k] = String(d[k]); });
  PropertiesService.getScriptProperties().setProperty('SURAT_TUGAS', JSON.stringify(cur));
  return {success: true, setting: cur};
}

// ------------------------------------------------------------ NIK
function dokNikInfo_(nik) {
  const s = String(nik || '').replace(/\D/g, '');
  if (s.length !== 16) return {lahir: null, tempat: ''};
  let dd = Number(s.substr(6, 2)); const mm = Number(s.substr(8, 2)), yy = Number(s.substr(10, 2));
  if (dd > 40) dd -= 40; // NIK perempuan: tanggal lahir + 40
  if (dd < 1 || dd > 31 || mm < 1 || mm > 12) return {lahir: null, tempat: DOK_KAB_NIK_[s.substr(0, 4)] || ''};
  const nowYY = new Date().getFullYear() % 100;
  const year = (yy > nowYY ? 1900 : 2000) + yy;
  return {lahir: new Date(year, mm - 1, dd), tempat: DOK_KAB_NIK_[s.substr(0, 4)] || ''};
}
function dokTtl_(nik) {
  const i = dokNikInfo_(nik);
  if (!i.lahir) return i.tempat ? i.tempat : '';
  return (i.tempat ? i.tempat + ', ' : '') + i.lahir.getDate() + ' ' + BULAN_ID_[i.lahir.getMonth()] + ' ' + i.lahir.getFullYear();
}

// ------------------------------------------------------------ teks ALIP
function dokSplitName_(full) {
  const t = String(full || '').trim().replace(/\s+/g, ' ');
  const m = t.match(/^(.*?)\s+(?:bin|binti|bt\.?|bte\.?)\s+(.+)$/i);
  return m ? {nama: m[1].trim(), bin: m[2].trim()} : {nama: t, bin: ''};
}
function dokAddr_(s) {
  let t = String(s || '').trim();
  // Alamat sesuai KTP (domestik) yang dipakai; keterangan "sekarang di ..." / "Alamat Luar Negeri" dibuang.
  t = t.replace(/[,;.\s]*sekarang\s+di\s[\s\S]*$/i, '').replace(/[,;.\s]*alamat\s+luar\s+negeri[\s\S]*$/i, '').replace(/[;,.\s]+$/, '');
  return t.replace(/\bDusun\b/gi, 'Dsn.').replace(/\bDukuh\b/gi, 'Dkh.').replace(/\bDesa\b/gi, 'Ds.').replace(/\bKecamatan\b/gi, 'Kec.').replace(/\bKabupaten\b/gi, 'Kab.');
}
function dokTalakKe_(hukum) {
  const h = String(hukum || '').toLowerCase();
  if (/kubr/.test(h)) return '3';
  if (/raj/.test(h)) return '1';
  if (/ba.?in|sughr|sugr/.test(h)) return '2';
  return '';
}
function dokBainText_(hukum) {
  const h = String(hukum || '').toLowerCase();
  if (/kubr/.test(h)) return 'BAIN KUBRO';
  if (/raj/.test(h)) return "RAJ'I";
  return 'BAIN SUGHRA';
}

// ------------------------------------------------------------ data tambahan (hasil edit)
function dokReadExtras_() {
  const sh = getSpreadsheet_().getSheetByName(CERAI_EXTRA_SHEET);
  const map = {};
  if (!sh || sh.getLastRow() < 2) return map;
  sh.getRange(2, 1, sh.getLastRow() - 1, CERAI_EXTRA_HEADERS.length).getDisplayValues().forEach(r => {
    if (r[0]) map[String(r[0]).trim().toLowerCase()] = {ttlS: r[1], kerjaS: r[2], ttlI: r[3], kerjaI: r[4], talakKe: r[5], keadaanI: r[6], iddah: r[7]};
  });
  return map;
}

function saveCeraiExtra(nomorPerkara, f) {
  const key = String(nomorPerkara || '').trim();
  if (!key) throw new Error('Nomor perkara kosong.');
  f = f || {};
  const ss = getSpreadsheet_();
  const sh = ensureSheet_(ss, CERAI_EXTRA_SHEET, CERAI_EXTRA_HEADERS);
  const clean = v => String(v == null ? '' : v).trim().slice(0, 200);
  const row = [key, clean(f.ttlS), clean(f.kerjaS), clean(f.ttlI), clean(f.kerjaI), clean(f.talakKe), clean(f.keadaanI), clean(f.iddah), new Date()];
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    let at = 0;
    if (sh.getLastRow() > 1) {
      const keys = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues();
      for (let i = 0; i < keys.length; i++) if (String(keys[i][0]).trim().toLowerCase() === key.toLowerCase()) { at = i + 2; break; }
    }
    if (!at) at = Math.max(sh.getLastRow(), 1) + 1;
    sh.getRange(at, 1, 1, row.length).setValues([row]);
  } finally { lock.releaseLock(); }
  return {success: true, message: 'Data perkara ' + key + ' disimpan.'};
}

// ------------------------------------------------------------ Model T / Model C
function getCeraiDokumen(config) {
  const p = dokCfg_(config);
  const ss = getSpreadsheet_();
  const kua = getDataKua();
  const meta = dokMeta_(kua);
  const warnings = [];
  const sh = ss.getSheetByName('INPUT CERAI');
  if (!sh || sh.getLastRow() < 2) return {meta: meta, items: [], warnings: ['Belum ada data cerai. Input file ALIP di menu Input Cerai.'], total: 0};
  const extras = dokReadExtras_();
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 13).getValues();
  const all = [];
  rows.forEach(r => {
    if (!r.some(v => String(v).trim() !== '')) return;
    const tglAkta = dokDay_(r[12]), tglPutus = dokDay_(r[3]);
    const tgl = tglAkta || tglPutus;
    if (!tgl) return;
    const talak = /TALAK/i.test(String(r[1]));
    all.push({r: r, talak: talak, tgl: tgl, putus: tglPutus, akta: tglAkta, surat: tglPutus || tgl, perkara: String(r[2] || '').trim()});
  });
  // Nomor urut dan tanggal pendaftaran mengikuti tanggal putusan/penetapan PA; pemilihan bulan laporan tetap tanggal akta cerai.
  all.sort((a, b) => a.surat - b.surat || a.perkara.localeCompare(b.perkara, 'id', {numeric: true}));
  // Nomor urut: per jenis (talak / gugat), per tahun, dan per bulan.
  // Nomor awal manual (menu "Atur nomor awal"): mulai bulan tertentu, nomor tahunan melanjutkan nomor terakhir buku sebelumnya.
  const anchors = dokReadAnchors_();
  const yearCount = {}, afterCount = {}, monthCount = {}, firstMonth = {};
  all.forEach(x => {
    const y = x.surat.getFullYear(), mo = x.surat.getMonth();
    const ky = (x.talak ? 'T' : 'G') + y, km = ky + '-' + mo, an = anchors[ky];
    if (firstMonth[ky] === undefined || mo < firstMonth[ky]) firstMonth[ky] = mo;
    x.seqMonth = monthCount[km] = (monthCount[km] || 0) + 1;
    if (an && mo >= an.bulan) x.seqYear = an.nomor + (afterCount[ky] = (afterCount[ky] || 0) + 1);
    else x.seqYear = yearCount[ky] = (yearCount[ky] || 0) + 1;
    x.noAnchor = !an;
  });
  const warnedYear = {};

  const items = [];
  all.forEach(x => {
    if (x.tgl < p.start || x.tgl > p.end) return;
    const wy = (x.talak ? 'T' : 'G') + x.surat.getFullYear();
    if (x.noAnchor && firstMonth[wy] > 0 && !warnedYear[wy]) {
      warnedYear[wy] = true;
      warnings.push('Nomor urut ' + (x.talak ? 'talak' : 'gugat') + ' tahun ' + x.surat.getFullYear() + ' dihitung dari data yang masuk (mulai bulan ' + BULAN_ID_[firstMonth[wy]] + '). Bila buku Anda sudah berjalan, klik "Atur nomor awal" agar nomor sesuai kenyataan.');
    }
    const r = x.r, ket = String(r[11] || '');
    const part = label => { const m = ket.match(new RegExp(label + ':\\s*([^|]*)', 'i')); return m ? m[1].trim() : ''; };
    const ex = extras[x.perkara.toLowerCase()] || {};
    const hukum = part('Hukum'), keadaan = part('Keadaan'), sebab = part('Sebab');
    const sp = dokSplitName_(r[4]), ip = dokSplitName_(r[6]);
    const kuaNikah = (String(r[10] || '').match(/KUA\s+([A-Za-z\-\. ]+?)(?:,|$)/i) || [])[1] || meta.kecamatan;
    const tglAkad = dokDay_(r[8]);
    const idd = new Date(x.surat.getTime()); idd.setDate(idd.getDate() + DOK_IDDAH_HARI);
    const qobla = /qobl|qabl/i.test(keadaan);
    const iddahAuto = qobla ? '-' : DOK_IDDAH_HARI + ' hari (s.d. ' + dokDateStr_(idd) + ')';
    const talakKeAuto = dokTalakKe_(hukum);
    const it = {
      key: x.perkara, jenis: x.talak ? 'talak' : 'gugat',
      nomor: x.seqYear + '/' + x.seqMonth + '/' + DOK_ROMAWI_[x.surat.getMonth()] + '/' + x.surat.getFullYear(), folio: x.seqYear,
      hari: DOK_HARI_[x.surat.getDay()], tanggal: pad2_(x.surat.getDate()), bulan: BULAN_ID_[x.surat.getMonth()], tahun: String(x.surat.getFullYear()),
      tglIso: toIsoDate_(x.surat),
      pa: meta.kabupaten, tglPutusan: dokDateStr_(x.putus), noPutusan: x.perkara,
      ikrar: dokDateStr_(x.putus), talakKe: ex.talakKe || talakKeAuto, talakKeAuto: talakKeAuto,
      qobla: qobla ? 'QOBLADDUKHUL' : "BA'DADDUKHUL",
      bain: dokBainText_(hukum), sebab: sebab.toUpperCase(),
      suami: {nama: sp.nama, bin: sp.bin, ttl: ex.ttlS || dokTtl_(r[5]), ttlAuto: dokTtl_(r[5]), warga: 'WNI', agama: 'Islam',
        kerja: ex.kerjaS || DOK_PEKERJAAN_DEFAULT, alamat: dokAddr_(part('Alamat suami')), nik: String(r[5] || '')},
      istri: {nama: ip.nama, bin: ip.bin, ttl: ex.ttlI || dokTtl_(r[7]), ttlAuto: dokTtl_(r[7]), warga: 'WNI', agama: 'Islam',
        kerja: ex.kerjaI || DOK_PEKERJAAN_DEFAULT, alamat: dokAddr_(part('Alamat istri')), nik: String(r[7] || '')},
      kuaNikah: String(kuaNikah).trim().toUpperCase(), tglAkad: dokDateStr_(tglAkad), noAkta: String(r[9] || ''),
      keadaanIstri: (ex.keadaanI || 'SUCI').toUpperCase(),
      iddah: ex.iddah || iddahAuto, iddahAuto: iddahAuto,
      noAktaCerai: part('Akta Cerai'),
      label: (sp.nama + ' & ' + ip.nama)
    };
    if (!it.sebab) warnings.push(x.perkara + ': sebab perceraian kosong di ALIP.');
    if (!it.suami.ttl) warnings.push(x.perkara + ': tempat/tanggal lahir suami tidak terbaca dari NIK, isi lewat Edit.');
    if (!it.istri.ttl) warnings.push(x.perkara + ': tempat/tanggal lahir istri tidak terbaca dari NIK, isi lewat Edit.');
    if (!it.noAktaCerai) warnings.push(x.perkara + ': nomor akta cerai kosong (belum terbit di ALIP).');
    items.push(it);
  });
  items.sort((a, b) => (a.jenis === b.jenis ? 0 : (a.jenis === 'talak' ? -1 : 1)) || a.folio - b.folio);
  return {meta: meta, items: items, warnings: warnings, total: items.length};
}
function toIsoDate_(d) { return d.getFullYear() + '-' + pad2_(d.getMonth() + 1) + '-' + pad2_(d.getDate()); }

// ------------------------------------------------------------ Model N8
function dokJam_(s) {
  const m = String(s || '').match(/(\d{1,2})[:.](\d{2})/);
  return m ? pad2_(Number(m[1])) + '.' + m[2] + ' WIB' : String(s || '').trim();
}

function getN8Dokumen(config) {
  const p = dokCfg_(config);
  const ss = getSpreadsheet_();
  const kua = getDataKua();
  const meta = dokMeta_(kua);
  const warnings = [];
  const sh = ss.getSheetByName('MASTER DATA');
  if (!sh || sh.getLastRow() < 2) return {meta: meta, items: [], warnings: ['MASTER DATA masih kosong. Input data SIMKAH dulu.'], total: 0};
  // Daftar petugas dari Data KUA (untuk NIP), dicocokkan lewat nama tanpa gelar.
  const staff = {};
  [['namaKepalaKua', 'nipKepalaKua', 'pangkatKepalaKua'], ['namaPenghulu1', 'nipPenghulu1', 'pangkatPenghulu1'], ['namaPenghulu2', 'nipPenghulu2', 'pangkatPenghulu2'], ['namaPenghulu3', 'nipPenghulu3', 'pangkatPenghulu3']].forEach(pair => {
    const n = String(kua[pair[0]] || '').trim(); if (n) staff[rptBaseName_(n)] = {nama: n, nip: String(kua[pair[1]] || '').trim(), pangkat: String(kua[pair[2]] || '').trim()};
  });
  const v = sh.getDataRange().getValues();
  const h = v[0].map(normalizeHeader_);
  const col = n => h.indexOf(normalizeHeader_(n));
  const c = {
    akad: col('Tanggal Akad'), daftar: col('Tanggal Daftar'), noP: col('No Pemeriksaan'), noD: col('No Pendaftaran'), suami: col('Nama Suami'), istri: col('Nama Istri'),
    wali: col('Nama Lengkap Wali'), jam: col('Jam Akad'), alamat: col('Alamat Akad Nikah'), di: col('Nikah Di'),
    pPer: col('Nama Penghulu Pemeriksa'), pHad: col('Nama Penghulu Hadir'), nipPer: col('NIP/NIK Penghulu Pemeriksa'), nipHad: col('NIP/NIK Penghulu Hadir')
  };
  ['akad', 'suami', 'istri'].forEach(k => { if (c[k] < 0) throw new Error('Kolom ' + k + ' tidak ada di MASTER DATA.'); });
  const t = (r, k) => c[k] < 0 ? '' : String(r[c[k]] == null ? '' : r[c[k]]).trim();
  const items = [];
  const noNip = {}, noPetugas = [];
  v.slice(1).forEach((r, i) => {
    const akad = dokDay_(c.akad < 0 ? '' : r[c.akad]);
    if (!akad || akad < p.start || akad > p.end) return;
    const periksa = dokDay_(c.daftar < 0 ? '' : r[c.daftar]) || akad;
    const petugasRaw = t(r, 'pPer') || t(r, 'pHad');
    let nip = t(r, 'pPer') ? t(r, 'nipPer') : t(r, 'nipHad');
    let petugas = petugasRaw, pangkat = '';
    const base = rptBaseName_(petugasRaw);
    if (base && staff[base]) { petugas = staff[base].nama; if (!nip) nip = staff[base].nip; pangkat = staff[base].pangkat || ''; }
    if (!petugas) noPetugas.push(t(r, 'suami') + ' & ' + t(r, 'istri'));
    else if (!nip) noNip[petugas] = true;
    const di = t(r, 'di').toUpperCase();
    const luar = di.indexOf('LUAR') >= 0 || di.indexOf('BEDOL') >= 0;
    const alamat = t(r, 'alamat');
    items.push({
      key: (t(r, 'noP') || t(r, 'noD') || ('row' + (i + 2))) + '#' + (i + 2),
      noPemeriksaan: t(r, 'noP'), noDaftar: t(r, 'noD'), suami: t(r, 'suami').toUpperCase(), istri: t(r, 'istri').toUpperCase(), wali: t(r, 'wali').toUpperCase(),
      hariAkad: DOK_HARI_[akad.getDay()].toUpperCase(), tglAkad: dokIndo_(akad), tglAkadIso: toIsoDate_(akad),
      waktu: dokJam_(c.jam < 0 ? '' : r[c.jam]), tempat: luar && alamat ? alamat.toUpperCase() : 'KUA KECAMATAN ' + meta.kecamatan,
      petugas: petugas, nip: nip, pangkat: pangkat, alamatAkad: alamat,
      hariPeriksa: DOK_HARI_[periksa.getDay()], tglPeriksa: dokIndo_(periksa), tglPeriksaIso: toIsoDate_(periksa),
      label: t(r, 'suami').toUpperCase() + ' & ' + t(r, 'istri').toUpperCase()
    });
  });
  items.sort((a, b) => a.tglAkadIso < b.tglAkadIso ? -1 : a.tglAkadIso > b.tglAkadIso ? 1 : (a.waktu < b.waktu ? -1 : 1));
  if (noPetugas.length) warnings.push(noPetugas.length + ' calon pengantin belum ada nama penghulu pemeriksa di data (kolom Penghulu Pemeriksa/Hadir MASTER DATA kosong): ' + noPetugas.slice(0, 5).join('; ') + (noPetugas.length > 5 ? ', dst.' : '') + '.');
  Object.keys(noNip).forEach(n => warnings.push('NIP "' + n + '" tidak ada di data nikah dan tidak cocok dengan daftar penghulu di Data KUA. Lengkapi nama dan NIP penghulu di menu Data KUA agar NIP tercetak.'));
  return {meta: meta, items: items, warnings: warnings, total: items.length};
}


// ------------------------------------------------------------ nomor awal manual
const NOMOR_AWAL_SHEET = 'NOMOR AWAL CERAI';
const NOMOR_AWAL_HEADERS = ['Jenis', 'Tahun', 'Mulai Bulan', 'Nomor Terakhir Sebelumnya', 'Diperbarui'];
function dokReadAnchors_() {
  const sh = getSpreadsheet_().getSheetByName(NOMOR_AWAL_SHEET);
  const map = {};
  if (!sh || sh.getLastRow() < 2) return map;
  sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach(r => {
    const j = /talak/i.test(String(r[0])) ? 'T' : (/gugat/i.test(String(r[0])) ? 'G' : '');
    const y = Number(r[1]), b = Number(r[2]), n = Number(r[3]);
    if (j && y && b >= 1 && b <= 12 && isFinite(n) && n >= 0) map[j + y] = {bulan: b - 1, nomor: n};
  });
  return map;
}
function getNomorAwal() {
  const a = dokReadAnchors_(), out = [];
  Object.keys(a).forEach(k => out.push({jenis: k[0] === 'T' ? 'talak' : 'gugat', tahun: Number(k.slice(1)), bulan: a[k].bulan + 1, nomor: a[k].nomor}));
  return out;
}
/** rows: [{jenis:'talak'|'gugat', tahun, bulan(1-12), nomor}], nomor kosong = hapus pengaturan jenis+tahun itu. */
function saveNomorAwal(rows) {
  if (!Array.isArray(rows)) throw new Error('Data nomor awal tidak valid.');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const ss = getSpreadsheet_();
    const sh = ensureSheet_(ss, NOMOR_AWAL_SHEET, NOMOR_AWAL_HEADERS);
    const cur = dokReadAnchors_();
    rows.forEach(r => {
      const j = /talak/i.test(String(r.jenis)) ? 'T' : (/gugat/i.test(String(r.jenis)) ? 'G' : '');
      const y = Number(r.tahun);
      if (!j || !y) throw new Error('Jenis atau tahun tidak valid.');
      const blank = r.nomor === '' || r.nomor == null;
      if (blank) { delete cur[j + y]; return; }
      const b = Number(r.bulan), n = Number(r.nomor);
      if (!(b >= 1 && b <= 12)) throw new Error('Bulan harus 1 sampai 12.');
      if (!isFinite(n) || n < 0 || Math.floor(n) !== n) throw new Error('Nomor terakhir harus bilangan bulat 0 atau lebih.');
      cur[j + y] = {bulan: b - 1, nomor: n};
    });
    const out = Object.keys(cur).sort().map(k => [k[0] === 'T' ? 'Talak' : 'Gugat', Number(k.slice(1)), cur[k].bulan + 1, cur[k].nomor, new Date()]);
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, NOMOR_AWAL_HEADERS.length).clearContent();
    if (out.length) sh.getRange(2, 1, out.length, NOMOR_AWAL_HEADERS.length).setValues(out);
  } finally { lock.releaseLock(); }
  return {success: true, message: 'Nomor awal disimpan. Pratinjau memakai nomor baru.'};
}
