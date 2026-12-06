// KANAKA Code.gs - versi perbaikan pemetaan MASTER DATA
// Perbaikan: pemetaan sinonim kolom dan pencocokan pelengkap yang lebih aman.
const CONFIG = {
  SPREADSHEET_ID: '1OmmUxM_XJnpLl_jLOxpG0au3tmmfsiR2_DMqAek9vNA',
  APP_NAME: 'KANAKA'
};

const IMPORT_TYPES = {
  L1: 'L1',
  L2: 'L2',
  L3: 'L3',
  L4: 'L4',
  L5: 'L5',
  PENDAFTARAN: 'LAPORAN PENDAFTARAN',
  PERISTIWA: 'LAPORAN PERISTIWA',
  AKTA: 'LAPORAN AKTA',
  SIMPONI: 'LAPORAN SIMPONI',
  BIMBINGAN: 'LAPORAN BIMBINGAN'
};

const CERAI_HEADERS = [
  'Waktu Input', 'Jenis Cerai', 'Nomor Perkara', 'Tanggal Putusan',
  'Nama Suami', 'NIK Suami', 'Nama Istri', 'NIK Istri',
  'Tanggal Akad', 'Nomor Akta Nikah', 'Pengadilan', 'Keterangan', 'Tanggal Akta Cerai'
];

const DUPLIKAT_HEADERS = [
  'Waktu Input', 'Nomor Duplikat', 'Tanggal Permohonan',
  'Nama Suami', 'NIK Suami', 'Nama Istri', 'NIK Istri',
  'Tanggal Akad', 'Nomor Akta Nikah', 'Alasan', 'Petugas', 'Keterangan', 'Jenis', 'Desa'
];

function doGet() {
  const out = HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle(CONFIG.APP_NAME + ' | Sistem Pelaporan')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  if (APP_FAVICON_URL) { try { out.setFaviconUrl(APP_FAVICON_URL); } catch (e) {} }
  return out;
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getSpreadsheet_() {
  return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
}

function setupKanaka() {
  const ss = getSpreadsheet_();
  Object.values(IMPORT_TYPES).forEach(name => ensureSheet_(ss, name, ['Data']));
  ensureSheet_(ss, 'INPUT CERAI', CERAI_HEADERS);
  ensureSheet_(ss, 'INPUT DUPLIKAT', DUPLIKAT_HEADERS);
  ensureStokMasuk_(ss);
  return {
    success: true,
    message: 'Setup KANAKA selesai.',
    spreadsheet: ss.getName(),
    sheets: ss.getSheets().map(s => s.getName())
  };
}

function ensureSheet_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    styleHeader_(sheet, headers.length);
  }
  return sheet;
}

/** Pastikan kolom tanggal akta cerai tersedia dan pindahkan tanggal lama dari Keterangan bila ada. */
function ensureCeraiSheet_() {
  const sh = ensureSheet_(getSpreadsheet_(), 'INPUT CERAI', CERAI_HEADERS);
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const headers = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(v => String(v || '').trim());
  let dateCol = headers.findIndex(h => normalizeHeader_(h) === normalizeHeader_('Tanggal Akta Cerai')) + 1;
  if (!dateCol) {
    dateCol = lastCol + 1;
    sh.getRange(1, dateCol).setValue('Tanggal Akta Cerai');
    styleHeader_(sh, dateCol);
  }
  const ketCol = headers.findIndex(h => normalizeHeader_(h) === normalizeHeader_('Keterangan')) + 1;
  if (ketCol && sh.getLastRow() > 1) {
    const count = sh.getLastRow() - 1;
    const dates = sh.getRange(2, dateCol, count, 1).getDisplayValues();
    const notes = sh.getRange(2, ketCol, count, 1).getDisplayValues();
    let dateChanged = false, noteChanged = false;
    for (let i = 0; i < count; i++) {
      const note = String(notes[i][0] || '');
      const m = note.match(/Tanggal Akta Cerai:\s*(\d{4}-\d{2}-\d{2}|\d{1,2}[\/.-]\d{1,2}[\/.-]\d{4})/i);
      if (m && !String(dates[i][0] || '').trim()) { dates[i][0] = m[1]; dateChanged = true; }
      if (m) {
        notes[i][0] = note.replace(/\s*\|?\s*Tanggal Akta Cerai:\s*(?:\d{4}-\d{2}-\d{2}|\d{1,2}[\/.-]\d{1,2}[\/.-]\d{4})/i, '').replace(/^\s*\|\s*|\s*\|\s*$/g, '').trim();
        noteChanged = true;
      }
    }
    if (dateChanged) sh.getRange(2, dateCol, count, 1).setValues(dates);
    if (noteChanged) sh.getRange(2, ketCol, count, 1).setValues(notes);
  }
  return sh;
}

function styleHeader_(sheet, width) {
  sheet.getRange(1, 1, 1, width)
    .setFontWeight('bold')
    .setBackground('#17365D')
    .setFontColor('#FFFFFF')
    .setVerticalAlignment('middle');
  sheet.setFrozenRows(1);
}

function getDashboardData() {
  const ss = getSpreadsheet_();
  const imports = Object.entries(IMPORT_TYPES).map(([key, name]) => {
    const sheet = ss.getSheetByName(name);
    let rows = sheet ? Math.max(0, sheet.getLastRow() - 1) : 0;
    if (sheet && sheet.getLastRow() === 1 &&
        sheet.getLastColumn() === 1 &&
        sheet.getRange(1, 1).getDisplayValue() === 'Data') rows = 0;
    return {key: key, name: name, rows: rows};
  });
  const cerai = ss.getSheetByName('INPUT CERAI');
  const duplikat = ss.getSheetByName('INPUT DUPLIKAT');
  return {
    success: true,
    spreadsheetName: ss.getName(),
    imports: imports,
    totalRows: imports.reduce((sum, item) => sum + item.rows, 0),
    totalCerai: cerai ? Math.max(0, cerai.getLastRow() - 1) : 0,
    totalDuplikat: duplikat ? Math.max(0, duplikat.getLastRow() - 1) : 0
  };
}

/**
 * mode "append": menambahkan baris baru tanpa menghapus data lama.
 * mode "replace": mengganti isi sheet tujuan setelah konfirmasi di antarmuka.
 */
// Jenis berkas yang membentuk MASTER DATA; setiap impor salah satunya membangun ulang MASTER.
const MASTER_SOURCE_TYPES_ = ['PERISTIWA', 'PENDAFTARAN', 'AKTA', 'SIMPONI', 'BIMBINGAN'];

/** Dipanggil sekali di akhir impor banyak berkas. */
function rebuildMasterNow() {
  const ss = getSpreadsheet_();
  const sh = ss.getSheetByName(IMPORT_TYPES.PERISTIWA);
  if (!sh || sh.getLastRow() <= 1) return {success: true, totalBarisMaster: 0, message: 'LAPORAN PERISTIWA belum ada, MASTER DATA belum dibangun.'};
  const r = rebuildMasterDataByPeristiwa();
  return {success: true, totalBarisMaster: r.totalBarisMaster, message: 'MASTER DATA diperbarui (' + r.totalBarisMaster + ' baris).'};
}

function importExcelData(type, filename, rows, mode, skipRebuild) {
  if (!Object.prototype.hasOwnProperty.call(IMPORT_TYPES, type)) {
    throw new Error('Kategori berkas tidak dikenal.');
  }
  if (!Array.isArray(rows) || rows.length < 1 || !Array.isArray(rows[0])) {
    throw new Error('Berkas tidak memiliki tabel yang dapat diimpor.');
  }
  if (rows.length > 20001) {
    throw new Error('Maksimal 20.000 baris data per impor. Silakan pecah file.');
  }

  const cleanRows = rows.map(row => {
    if (!Array.isArray(row)) throw new Error('Format baris Excel tidak valid.');
    return row.map(value => {
      if (value === null || value === undefined) return '';
      if (typeof value === 'object') return String(value);
      return value;
    });
  });

  const headers = cleanRows[0].map(v => String(v == null ? '' : v).trim());
  while (headers.length && headers[headers.length - 1] === '') headers.pop();
  if (!headers.length) throw new Error('Baris header Excel kosong.');

  const body = cleanRows.slice(1)
    .filter(row => row.some(v => String(v == null ? '' : v).trim() !== ''))
    .map(row => {
      const normalized = row.slice(0, headers.length);
      while (normalized.length < headers.length) normalized.push('');
      return normalized;
    });

  const ss = getSpreadsheet_();
  const sheetName = IMPORT_TYPES[type];
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) sheet = ss.insertSheet(sheetName);

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    markIdentifierColumnsText_(sheet, headers, body.length);
    const isReplace = mode === 'replace';
    let skippedRows = 0, insertedRows = body.length;
    if (isReplace) {
      sheet.clearContents();
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      styleHeader_(sheet, headers.length);
      if (body.length) sheet.getRange(2, 1, body.length, headers.length).setValues(body);
    } else {
      const isPlaceholder = sheet.getLastRow() === 1 &&
        sheet.getLastColumn() === 1 &&
        sheet.getRange(1, 1).getDisplayValue() === 'Data';

      if (sheet.getLastRow() === 0 || isPlaceholder) {
        sheet.clearContents();
        sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
        styleHeader_(sheet, headers.length);
        if (body.length) sheet.getRange(2, 1, body.length, headers.length).setValues(body);
      } else {
        const existingHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn())
          .getDisplayValues()[0].map(v => String(v).trim());
        if (existingHeaders.join('\u001f') !== headers.join('\u001f')) {
          throw new Error(
            'Header file tidak sama dengan header sheet "' + sheetName +
            '". Impor dibatalkan agar data lama tidak tercampur. Pilih mode Ganti hanya jika memang ingin mengganti data.'
          );
        }
        // Baris yang persis sama dengan data tersimpan dilewati, supaya mengimpor ulang bulan yang tumpang-tindih tidak menggandakan data.
        const lastR = sheet.getLastRow();
        const norm = v => String(v == null ? '' : v).replace(/\s+/g, ' ').trim().toLowerCase();
        const seen = new Set();
        if (lastR > 1) sheet.getRange(2, 1, lastR - 1, headers.length).getDisplayValues().forEach(r => seen.add(r.map(norm).join('\u001f')));
        const fresh = body.filter(r => { const k = r.map(norm).join('\u001f'); if (seen.has(k)) return false; seen.add(k); return true; });
        skippedRows = body.length - fresh.length;
        insertedRows = fresh.length;
        if (fresh.length) sheet.getRange(lastR + 1, 1, fresh.length, headers.length).setValues(fresh);
      }
    }

    // Jika impor SIMPONI berhasil, langsung bangun ulang MASTER DATA.
    // Baris MASTER tetap mengikuti LAPORAN PERISTIWA; SIMPONI hanya melengkapi.
    let masterUpdate = null;
    if (!skipRebuild && MASTER_SOURCE_TYPES_.indexOf(type) >= 0) {
      try {
        const peristiwaSheet = ss.getSheetByName(IMPORT_TYPES.PERISTIWA);
        if (peristiwaSheet && peristiwaSheet.getLastRow() > 1) masterUpdate = rebuildMasterDataByPeristiwa();
      } catch (err) {
        throw new Error(
          'Data SIMPONI sudah tersimpan, tetapi MASTER DATA gagal diperbarui otomatis. ' +
          'Periksa LAPORAN PERISTIWA dan jalankan rebuildMasterDataByPeristiwa. Detail: ' +
          (err && err.message ? err.message : err)
        );
      }
    }

    return {
      success: true,
      message: (isReplace ? 'Isi sheet tujuan berhasil diganti.' : 'Data berhasil diimpor.') +
        (skippedRows ? ' ' + skippedRows + ' baris yang sudah ada dilewati.' : '') +
        (masterUpdate ? ' MASTER DATA otomatis diperbarui (' + masterUpdate.totalBarisMaster + ' baris).' : ''),
      sheet: sheetName,
      rows: insertedRows,
      filename: String(filename || ''),
      masterUpdated: !!masterUpdate,
      totalBarisMaster: masterUpdate ? masterUpdate.totalBarisMaster : null
    };
  } finally {
    lock.releaseLock();
  }
}

function saveCerai(data) {
  if (!data || !['Cerai Talak', 'Cerai Gugat'].includes(data.jenis)) {
    throw new Error('Pilih jenis cerai yang valid.');
  }
  if (!String(data.nomorPerkara || '').trim()) throw new Error('Nomor perkara wajib diisi.');
  if (!String(data.namaSuami || '').trim()) throw new Error('Nama suami wajib diisi.');
  if (!String(data.namaIstri || '').trim()) throw new Error('Nama istri wajib diisi.');

  const sheet = ensureCeraiSheet_();
  sheet.appendRow([
    new Date(), data.jenis, data.nomorPerkara || '', data.tanggalPutusan || '',
    data.namaSuami || '', data.nikSuami || '', data.namaIstri || '',
    data.nikIstri || '', data.tanggalAkad || '', data.nomorAkta || '',
    data.pengadilan || '', data.keterangan || '', data.tanggalAktaCerai || ''
  ]);
  return {success: true, message: 'Data cerai berhasil disimpan.'};
}


/** Bulan (yyyy-mm) sebuah perkara menurut Tanggal Akta Cerai; cadangan Tanggal Putusan. */
function ceraiMonthKey_(aktaCerai, putusan) {
  const d = parseKanakaDate_(aktaCerai) || parseKanakaDate_(putusan);
  if (!d || isNaN(d.getTime())) return 'tanpa-tanggal';
  return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0');
}

function ceraiValidate_(records) {
  if (!Array.isArray(records) || !records.length) throw new Error('Tidak ada data perkara untuk diimpor.');
  const clean = [], seen = new Set(); let rejected = 0, dupInFile = 0;
  records.forEach(r => {
    const key = String(r && r.nomorPerkara || '').trim().toLowerCase();
    if (!key || !['Cerai Talak', 'Cerai Gugat'].includes(r.jenis) || !r.namaSuami || !r.namaIstri) { rejected++; return; }
    if (seen.has(key)) { dupInFile++; return; }
    seen.add(key); clean.push({key: key, r: r, month: ceraiMonthKey_(r.tanggalAktaCerai, r.tanggalPutusan)});
  });
  if (rejected) throw new Error(rejected + ' data tidak lengkap/jenis tidak dikenali. Tidak ada data yang disimpan; periksa format PDF ALIP.');
  return {clean: clean, dupInFile: dupInFile};
}

/**
 * Pratinjau impor ALIP: bulan apa saja yang ada di file (menurut Tanggal Akta Cerai) dan apakah bulan itu
 * sudah pernah diisi. Dipakai antarmuka untuk menampilkan konfirmasi sebelum data diganti.
 */
function previewCeraiImport(records) {
  const v = ceraiValidate_(records);
  const sh = ensureCeraiSheet_();
  const existingByMonth = {}, existingKeys = {};
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, CERAI_HEADERS.length).getDisplayValues().forEach(row => {
    const m = ceraiMonthKey_(row[12], row[3]);
    existingByMonth[m] = (existingByMonth[m] || 0) + 1;
    const k = String(row[2] || '').trim().toLowerCase(); if (k) existingKeys[k] = m;
  });
  const months = {};
  v.clean.forEach(c => { months[c.month] = months[c.month] || {key: c.month, incoming: 0, existing: existingByMonth[c.month] || 0}; months[c.month].incoming++; });
  const list = Object.keys(months).sort().map(k => months[k]);
  const monthSet = {}; list.forEach(m => { if (m.existing > 0) monthSet[m.key] = true; });
  let elsewhere = 0;
  v.clean.forEach(c => { if (existingKeys[c.key] !== undefined && !monthSet[existingKeys[c.key]]) elsewhere++; });
  return {total: v.clean.length, months: list, conflicts: list.filter(m => m.existing > 0), elsewhere: elsewhere};
}

/**
 * Impor perkara dari PDF ALIP. Bulan ditentukan otomatis dari Tanggal Akta Cerai.
 * replaceMonths: daftar bulan (yyyy-mm) yang SUDAH pernah diisi dan disetujui untuk diganti (seluruh data bulan itu dihapus,
 * lalu diisi dari file). Perkara yang nomornya sama dengan data lama (mis. akta cerai baru terbit sehingga bulannya bergeser)
 * juga diganti. Bulan lain tidak tersentuh dan tetap tersimpan sebagai riwayat.
 */
function importCeraiFromAlip(records, fileName, replaceMonths) {
  const v = ceraiValidate_(records);
  const sh = ensureCeraiSheet_();
  const sourceName = Array.isArray(fileName) ? fileName.join(', ') : String(fileName || 'file PDF');
  const rep = {}; (Array.isArray(replaceMonths) ? replaceMonths : []).forEach(m => { rep[String(m)] = true; });
  const fileKeys = {}; v.clean.forEach(c => { fileKeys[c.key] = true; });
  const makeRow = r => {
    const keterangan = [r.keterangan || '', 'Sumber: ALIP PDF - ' + sourceName].filter(Boolean).join(' | ');
    return [new Date(), r.jenis, r.nomorPerkara, r.tanggalPutusan || '', r.namaSuami || '', r.nikSuami || '', r.namaIstri || '', r.nikIstri || '', r.tanggalAkad || '', r.nomorAkta || '', r.pengadilan || 'KUA Slahung, Kabupaten Ponorogo', keterangan, r.tanggalAktaCerai || ''];
  };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const last = sh.getLastRow();
    let keep = [], deleted = 0;
    if (last > 1) {
      const raw = sh.getRange(2, 1, last - 1, CERAI_HEADERS.length).getValues();
      const disp = sh.getRange(2, 1, last - 1, CERAI_HEADERS.length).getDisplayValues();
      raw.forEach((row, i) => {
        const d = disp[i];
        const k = String(d[2] || '').trim().toLowerCase();
        const m = ceraiMonthKey_(d[12], d[3]);
        if (rep[m] || (k && fileKeys[k])) { deleted++; return; }
        keep.push(d.map((x, ci) => ci === 0 ? row[0] : x));
      });
    }
    const fresh = v.clean.map(c => makeRow(c.r));
    const all = keep.concat(fresh);
    markIdentifierColumnsText_(sh, CERAI_HEADERS, all.length);
    if (last > 1) sh.getRange(2, 1, last - 1, CERAI_HEADERS.length).clearContent();
    sh.getRange(2, 1, all.length, CERAI_HEADERS.length).setValues(all);
    return {success: true, inserted: fresh.length, replaced: deleted, duplicatesInFile: v.dupInFile, message: 'Impor ALIP selesai.'};
  } finally {
    lock.releaseLock();
  }
}

function deleteCeraiRecord(rowNumber) {
  const row = Number(rowNumber);
  if (!Number.isInteger(row) || row < 2) throw new Error('Baris data tidak valid.');
  const sh = ensureCeraiSheet_();
  if (row > sh.getLastRow()) throw new Error('Data tidak ditemukan.');
  sh.deleteRow(row);
  return {success:true, message:'Data cerai berhasil dihapus.'};
}

// Pastikan sheet INPUT DUPLIKAT punya kolom "Jenis" (Duplikat / Buku Rusak), juga pada sheet lama.
function ensureDuplikatSheet_() {
  const sh = ensureSheet_(getSpreadsheet_(), 'INPUT DUPLIKAT', DUPLIKAT_HEADERS);
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const headers = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(v => normalizeHeader_(v));
  if (headers.indexOf(normalizeHeader_('Jenis')) < 0) {
    const col = lastCol + 1;
    sh.getRange(1, col).setValue('Jenis');
    try { styleHeader_(sh, col); } catch (e) {}
    if (sh.getLastRow() > 1) sh.getRange(2, col, sh.getLastRow() - 1, 1).setValue('Duplikat');   // data lama = duplikat
  }
  if (headers.indexOf(normalizeHeader_('Desa')) < 0) {
    const col2 = sh.getLastColumn() + 1;
    sh.getRange(1, col2).setValue('Desa');
    try { styleHeader_(sh, col2); } catch (e) {}
  }
  return sh;
}
function getDuplikatDesaList() {
  const kua = getDataKua(), out = [];
  for (let i = 1; i <= 60; i++) { const v = String(kua['desa' + i] || '').trim().toUpperCase(); if (v) out.push(v); }
  return out;
}

// Jenis: "Duplikat" atau "Buku Rusak". Keduanya memakai 1 NA; stok dihitung otomatis oleh Stok.gs.
// Kolom teks (nomor, NIK) ditulis sebagai teks agar angka panjang tidak berubah bentuk.
const DUP_FIELDS_ = [
  ['nomorDuplikat', 'Nomor Duplikat', true], ['tanggalPermohonan', 'Tanggal Permohonan', false],
  ['namaSuami', 'Nama Suami', false], ['nikSuami', 'NIK Suami', true], ['namaIstri', 'Nama Istri', false], ['nikIstri', 'NIK Istri', true],
  ['tanggalAkad', 'Tanggal Akad', false], ['nomorAkta', 'Nomor Akta Nikah', true], ['alasan', 'Alasan', false],
  ['petugas', 'Petugas', false], ['keterangan', 'Keterangan', false], ['jenis', 'Jenis', false], ['desa', 'Desa', false]
];
function dupColumns_(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0].map(v => normalizeHeader_(v));
  const idx = {};
  DUP_FIELDS_.forEach(f => { idx[f[0]] = headers.indexOf(normalizeHeader_(f[1])); });
  return idx;
}
function dupValidate_(data) {
  if (!data || !String(data.namaSuami || '').trim() || !String(data.namaIstri || '').trim()) throw new Error('Nama suami dan nama istri wajib diisi.');
  return /rusak/i.test(String(data.jenis || '')) ? 'Buku Rusak' : 'Duplikat';
}
function dupWrite_(sheet, rowNum, data, jenis) {
  const idx = dupColumns_(sheet);
  DUP_FIELDS_.forEach(f => {
    const col = idx[f[0]]; if (col < 0) return;
    const cell = sheet.getRange(rowNum, col + 1);
    if (f[2]) cell.setNumberFormat('@');
    cell.setValue(f[0] === 'jenis' ? jenis : String(data[f[0]] == null ? '' : data[f[0]]).trim());
  });
}
function saveDuplikat(data) {
  const jenis = dupValidate_(data);
  const sheet = ensureDuplikatSheet_();
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const rowNum = Math.max(sheet.getLastRow(), 1) + 1;
    sheet.getRange(rowNum, 1).setValue(new Date());
    dupWrite_(sheet, rowNum, data, jenis);
  } finally { lock.releaseLock(); }
  return {success: true, message: (jenis === 'Buku Rusak' ? 'Data buku rusak' : 'Data duplikat') + ' berhasil disimpan. Stok NA dihitung otomatis (berkurang 1).'};
}
function getDuplikatRecords() {
  const sheet = ensureDuplikatSheet_();
  if (sheet.getLastRow() < 2) return [];
  const idx = dupColumns_(sheet), last = sheet.getLastRow();
  const vals = sheet.getRange(2, 1, last - 1, sheet.getLastColumn()).getValues();
  const iso = v => { if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd'); const d = parseKanakaDate_(v); return d ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(v || ''); };
  const out = [];
  vals.forEach((r, i) => {
    if (!r.some(v => String(v).trim() !== '')) return;
    const rec = {row: i + 2};
    DUP_FIELDS_.forEach(f => { const c = idx[f[0]]; const v = c >= 0 ? r[c] : ''; rec[f[0]] = (f[0] === 'tanggalPermohonan' || f[0] === 'tanggalAkad') ? iso(v) : (v == null ? '' : String(v)); });
    if (!rec.jenis) rec.jenis = 'Duplikat';
    out.push(rec);
  });
  out.sort((a, b) => String(b.tanggalPermohonan).localeCompare(String(a.tanggalPermohonan)) || b.row - a.row);
  return out;
}
function updateDuplikat(rowNum, data) {
  const jenis = dupValidate_(data);
  const sheet = ensureDuplikatSheet_();
  const row = Number(rowNum);
  if (!(row >= 2 && row <= sheet.getLastRow())) throw new Error('Baris data tidak ditemukan. Muat ulang daftar lalu coba lagi.');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try { dupWrite_(sheet, row, data, jenis); } finally { lock.releaseLock(); }
  return {success: true, message: 'Perubahan data ' + (jenis === 'Buku Rusak' ? 'buku rusak' : 'duplikat') + ' disimpan.'};
}
function deleteDuplikat(rowNum) {
  const sheet = ensureDuplikatSheet_();
  const row = Number(rowNum);
  if (!(row >= 2 && row <= sheet.getLastRow())) throw new Error('Baris data tidak ditemukan. Muat ulang daftar lalu coba lagi.');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try { sheet.deleteRow(row); } finally { lock.releaseLock(); }
  return {success: true, message: 'Data dihapus. Stok NA dihitung ulang otomatis.'};
}

/* =========================================================
   KANAKA - MASTER DATA BUILDER
   Tempelkan seluruh kode ini di bagian PALING BAWAH Code.gs.
   Setelah disimpan, jalankan fungsi rebuildMasterData().
   ========================================================= */

const MASTER_HEADERS = [
  'NO','Nama KUA','No Seri Huruf','No Perforasi','No Pemeriksaan','NO AKTA NIKAH',
  'No Pendaftaran','Tanggal Daftar','NIK Suami','Nama Suami','Umur Suami',
  'Warganegara Suami','PENDIDIKAN SUAMI','Pekerjaan Suami','Alamat Suami',
  'Status Suami','Nama Ayah Suami','Nama Ibu Suami','NIK Istri','Nama Istri',
  'Umur Istri','Warganegara Istri','PENDIDIKAN ISTRI','Pekerjaan Istri',
  'Alamat Istri','Status Istri','Nama Ayah Istri','Nama Ibu Istri','Tanggal Akad',
  'Jam Akad','Alamat Akad Nikah','Nama Desa / Kelurahan',
  'NIP/NIK Penghulu Pemeriksa','Nama Penghulu Pemeriksa',
  'NIP/NIK Penghulu Hadir','Nama Penghulu Hadir','Mas Kawin','No Billing',
  'No NTPN','Status Wali','Nama Lengkap Wali','Kewarganegaraan Wali',
  'Agama Wali','Nama Saksi Satu','Nama Saksi Dua','TANGGAL SETOR','Nikah Di','NAMA BANK'
];

/**
 * Membuat sheet MASTER DATA dengan header final.
 * Tidak menghapus atau mengubah sheet sumber.
 */
function setupMasterData() {
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName('MASTER DATA');
  if (!sh) sh = ss.insertSheet('MASTER DATA');
  sh.getRange(1, 1, 1, MASTER_HEADERS.length).setValues([MASTER_HEADERS]);
  sh.getRange(1, 1, 1, MASTER_HEADERS.length)
    .setFontWeight('bold').setBackground('#17365D').setFontColor('#FFFFFF')
    .setWrap(true).setVerticalAlignment('middle');
  sh.setFrozenRows(1);
  sh.setRowHeight(1, 42);
  sh.autoResizeColumns(1, MASTER_HEADERS.length);
  return {success:true, message:'Sheet MASTER DATA siap dengan '+MASTER_HEADERS.length+' kolom.'};
}

/**
 * Membangun ulang MASTER DATA dari sheet sumber.
 * Data MASTER DATA saja yang diganti; 10 sheet sumber tetap utuh.
 */
function rebuildMasterData() {
  const ss = getSpreadsheet_();
  const sources = {
    akta: findSourceSheet_(ss, ['LAPORAN AKTA','Laporan Akta Nikah']),
    pendaftaran: findSourceSheet_(ss, ['LAPORAN PENDAFTARAN','Laporan Pendaftaran Nikah']),
    peristiwa: findSourceSheet_(ss, ['LAPORAN PERISTIWA','Laporan Peristiwa Nikah']),
    simponi: findSourceSheet_(ss, ['LAPORAN SIMPONI','Laporan Simponi']),
    bimwin: findSourceSheet_(ss, ['LAPORAN BIMBINGAN','Laporan Bimwin']),
    l3: findSourceSheet_(ss, ['L3','Laporan Model L3']),
    l5: findSourceSheet_(ss, ['L5','Laporan Model L5'])
  };

  if (!sources.akta && !sources.pendaftaran && !sources.peristiwa) {
    throw new Error('Sheet sumber belum ditemukan. Impor dahulu file Laporan Akta, Pendaftaran, atau Peristiwa.');
  }

  const data = {};
  const byAkta = {};
  const byDaftar = {};
  const byNikPair = {};
  let unmatchedL3 = 0;
  let unmatchedL5 = 0;

  function ensureRecord(akta, daftar, nikSuami, nikIstri) {
    const a = cleanKey_(akta);
    const d = cleanKey_(daftar);
    const pair = nikPairKey_(nikSuami, nikIstri);
    let rec = (a && byAkta[a]) || (d && byDaftar[d]) || (pair && byNikPair[pair]);
    if (!rec) {
      const id = 'r' + (Object.keys(data).length + 1);
      rec = {id:id, values:{}, source:{}};
      data[id] = rec;
    }
    if (a) byAkta[a] = rec;
    if (d) byDaftar[d] = rec;
    if (pair) byNikPair[pair] = rec;
    return rec;
  }

  function readRows(sheet) {
    if (!sheet || sheet.getLastRow() < 2) return [];
    const values = sheet.getDataRange().getDisplayValues();
    const headers = values[0].map(normalizeHeader_);
    return values.slice(1).filter(row => row.some(v => String(v).trim() !== '')).map(row => {
      const obj = {};
      headers.forEach((h,i) => { if (h) obj[h] = row[i] == null ? '' : row[i]; });
      return obj;
    });
  }

  function get(row, aliases) {
    for (const alias of aliases) {
      const key = normalizeHeader_(alias);
      if (row[key] !== undefined && String(row[key]).trim() !== '') return row[key];
    }
    return '';
  }

  function put(rec, target, value, sourceName, overwrite) {
    if (value === undefined || value === null || String(value).trim() === '') return;
    if (overwrite || !String(rec.values[target] == null ? '' : rec.values[target]).trim()) {
      rec.values[target] = value;
      rec.source[target] = sourceName;
    }
  }

  // 1. Akta adalah sumber inti dan kunci utama.
  readRows(sources.akta).forEach(r => {
    const akta = get(r, ['No. Akta Baru','No Akta Baru','Nomor Akta Nikah','No Akta Nikah','No. Akta']);
    const daftar = get(r, ['No. Daftar','No Daftar','No Pendaftaran','Nomor Daftar']);
    const rec = ensureRecord(akta, daftar, get(r,['NIK Suami']), get(r,['NIK Istri']));
    const map = {
      'NO AKTA NIKAH': [akta],
      'No Pendaftaran': [daftar],
      'No Pemeriksaan': [get(r,['No. Pemeriksaan','No Pemeriksaan'])],
      'NIK Suami': [get(r,['NIK Suami'])],
      'Nama Suami': [get(r,['Nama Suami'])],
      'Umur Suami': [get(r,['Umur Suami'])],
      'Nama Ayah Suami': [get(r,['Nama Ayah Suami'])],
      'Nama Ibu Suami': [get(r,['Nama Ibu Suami'])],
      'NIK Istri': [get(r,['NIK Istri'])],
      'Nama Istri': [get(r,['Nama Istri'])],
      'Umur Istri': [get(r,['Umur Istri'])],
      'Nama Ayah Istri': [get(r,['Nama Ayah Istri'])],
      'Nama Ibu Istri': [get(r,['Nama Ibu Istri'])],
      'Nama Lengkap Wali': [get(r,['Nama Wali','Nama Lengkap Wali'])],
      'Nama Saksi Satu': [get(r,['Nama Saksi 1','Nama Saksi Satu'])],
      'Nama Saksi Dua': [get(r,['Nama Saksi 2','Nama Saksi Dua'])],
      'No Billing': [get(r,['No. Billing','No Billing'])],
      'Alamat Akad Nikah': [get(r,['Lokasi Akad','Alamat Akad Nikah'])],
      'Tanggal Akad': [get(r,['Tanggal Akad'])],
      'Jam Akad': [get(r,['Jam Akad'])],
      'Tanggal Daftar': [get(r,['Tanggal Pendaftaran','Tanggal Daftar'])],
      'Nikah Di': [get(r,['Lokasi Nikah','Nikah Di'])]
    };
    Object.keys(map).forEach(k => put(rec,k,map[k][0],'akta',true));
    put(rec,'Nama KUA',defaultNamaKua_(),'default',false);
  });

  // 2. Pendaftaran melengkapi data administratif dan wali.
  readRows(sources.pendaftaran).forEach(r => {
    const akta = get(r,['Nomor Akta Nikah','No Akta Nikah','No. Akta Baru']);
    const daftar = get(r,['Nomor Daftar','No. Daftar','No Daftar']);
    const rec = ensureRecord(akta, daftar, get(r,['NIK Suami']), get(r,['NIK Istri']));
    const pairs = {
      'NO AKTA NIKAH': ['Nomor Akta Nikah','No Akta Nikah'],
      'No Pendaftaran': ['Nomor Daftar','No Daftar'],
      'Tanggal Daftar': ['Tanggal Daftar'],
      'NIK Suami': ['NIK Suami'], 'Nama Suami': ['Nama Suami'],
      'NIK Istri': ['NIK Istri'], 'Nama Istri': ['Nama Istri'],
      'Alamat Suami': ['Alamat Suami'], 'Alamat Istri': ['Alamat Istri'],
      'Status Wali': ['Status Wali'], 'Nama Lengkap Wali': ['Nama Wali','Nama Lengkap Wali'],
      'Tanggal Akad': ['Tanggal Akad'], 'Jam Akad': ['Jam Akad'],
      'Nikah Di': ['Nikah Di'], 'Nama KUA': ['KUA'],
      'Alamat Akad Nikah': ['Alamat Akad','Lokasi Akad'],
      'No Perforasi': ['Nomor Porporasi','Nomor Perforasi'],
      'Nama Penghulu Pemeriksa': ['Penghulu']
    };
    Object.keys(pairs).forEach(k => put(rec,k,get(r,pairs[k]),'pendaftaran',false));
  });

  // 3. Peristiwa nikah melengkapi umur, pendidikan, pekerjaan, status, alamat.
  readRows(sources.peristiwa).forEach(r => {
    const akta = get(r,['Nomor Akta Nikah','No Akta Nikah','No Akta']);
    const daftar = get(r,['No. Daftar','No Daftar','No Pendaftaran']);
    const rec = ensureRecord(akta, daftar, get(r,['NIK Suami']), get(r,['NIK Istri']));
    const pairs = {
      'NO AKTA NIKAH':['Nomor Akta Nikah','No Akta Nikah'],
      'No Pendaftaran':['No. Daftar','No Daftar'],
      'NIK Suami':['NIK Suami'],'Nama Suami':['Nama Suami'],'Umur Suami':['Usia Suami','Umur Suami'],
      'PENDIDIKAN SUAMI':['Pendidikan Suami'],'Pekerjaan Suami':['Pekerjaan Suami'],
      'Alamat Suami':['Alamat Suami'],'Status Suami':['Status Suami'],
      'NIK Istri':['NIK Istri'],'Nama Istri':['Nama Istri'],'Umur Istri':['Usia Istri','Umur Istri'],
      'PENDIDIKAN ISTRI':['Pendidikan Istri'],'Pekerjaan Istri':['Pekerjaan Istri'],
      'Alamat Istri':['Alamat Istri'],'Status Istri':['Status Istri'],
      'Tanggal Akad':['Tanggal Nikah','Tanggal Akad'],
      'Alamat Akad Nikah':['Tempat Nikah','Alamat Akad Nikah'],
      'Nama Desa / Kelurahan':['Kelurahan'],
      'Nama Penghulu Pemeriksa':['Petugas'],
      'No Perforasi':['No Porforasi Suami','No Perforasi']
    };
    Object.keys(pairs).forEach(k => put(rec,k,get(r,pairs[k]),'peristiwa',false));
  });

  // 4. SIMPONI menjadi sumber nomor billing, NTPN, bank, setoran, penghulu hadir.
  readRows(sources.simponi).forEach(r => {
    const akta = get(r,['No Akta Nikah','Nomor Akta Nikah']);
    const daftar = get(r,['No Pendaftaran','No Daftar']);
    const rec = ensureRecord(akta, daftar, get(r,['NIK Suami']), get(r,['NIK Istri']));
    const pairs = {
      'Nama KUA':['Nama KUA'],'NO AKTA NIKAH':['No Akta Nikah','Nomor Akta Nikah'],
      'No Pendaftaran':['No Pendaftaran'],'Tanggal Daftar':['Tanggal Daftar'],
      'NIK Suami':['NIK Suami'],'Nama Suami':['Nama Suami'],
      'NIK Istri':['NIK Istri'],'Nama Istri':['Nama Istri'],
      'No Seri Huruf':['No Seri Huruf'],'No Perforasi':['No Perforasi'],
      'No Pemeriksaan':['No Pemeriksaan'],'No Billing':['No Billing'],
      'No NTPN':['No NTPN'],'TANGGAL SETOR':['Tanggal dan Jam Setor'],
      'Nama Penghulu Hadir':['Nama Penghulu Hadir'],
      'Alamat Akad Nikah':['Alamat Akad Nikah'],'Tanggal Akad':['Tanggal Akad'],
      'Jam Akad':['Jam Akad'],'Nikah Di':['Nikah Di'],
      'Nama Desa / Kelurahan':['Nama Kelurahan'],
      'NAMA BANK':['Nama Bank Persepsi','Nama Bank','Bank Persepsi','Bank Penerima','Nama Bank Penerima','Bank Penerima PNBP','Bank']
    };
    Object.keys(pairs).forEach(k => put(rec,k,get(r,pairs[k]),'simponi',false));
  });

  // 5. Bimwin: data identitas dan sumber status bimbingan tidak punya kolom khusus di MASTER DATA.
  readRows(sources.bimwin).forEach(r => {
    const akta = get(r,['No Akta','No Akta Nikah']);
    const daftar = get(r,['No Daftar','No Pendaftaran']);
    const rec = ensureRecord(akta, daftar, get(r,['NIK Calon Suami']), get(r,['NIK Calon Istri']));
    put(rec,'NO AKTA NIKAH',akta,'bimwin',false);
    put(rec,'No Pendaftaran',daftar,'bimwin',false);
    put(rec,'NIK Suami',get(r,['NIK Calon Suami']),'bimwin',false);
    put(rec,'Nama Suami',get(r,['Nama Calon Suami']),'bimwin',false);
    put(rec,'NIK Istri',get(r,['NIK Calon Istri']),'bimwin',false);
    put(rec,'Nama Istri',get(r,['Nama Calon Istri']),'bimwin',false);
  });

  // 6. L3 dicocokkan dengan nomor perforasi terlebih dahulu, lalu nama + tanggal.
  const l3Rows = readRows(sources.l3);
  l3Rows.forEach(r => {
    const perforasi = cleanKey_(get(r,['Nomor Perforasi','No Perforasi']));
    const names = splitCoupleNames_(get(r,['Nama Catin']));
    const date = normalizeDateText_(get(r,['Tanggal Akad']));
    let rec = Object.values(data).find(x =>
      perforasi && cleanKey_(x.values['No Perforasi']) === perforasi);
    if (!rec && names) {
      rec = Object.values(data).find(x =>
        coupleNamesMatch_(names, x.values['Nama Suami'], x.values['Nama Istri']) &&
        (!date || !x.values['Tanggal Akad'] || normalizeDateText_(x.values['Tanggal Akad']) === date));
    }
    if (rec) {
      put(rec,'No Seri Huruf',get(r,['Huruf Seri']),'l3',false);
      put(rec,'No Perforasi',get(r,['Nomor Perforasi']),'l3',false);
    } else if (perforasi) unmatchedL3++;
  });

  // 7. L5 hanya dipasangkan dengan NIK pasangan yang cocok; nama saja tidak cukup.
  readRows(sources.l5).forEach(r => {
    const nikS = get(r,['NIK Calon Suami','NIK Suami']);
    const nikI = get(r,['NIK Calon Istri','NIK Istri']);
    const pair = nikPairKey_(nikS, nikI);
    const rec = pair ? byNikPair[pair] : null;
    if (rec) {
      put(rec,'Alamat Suami',get(r,['Alamat Calon Suami','Alamat Suami']),'l5',false);
      put(rec,'Alamat Istri',get(r,['Alamat Calon Istri','Alamat Istri']),'l5',false);
    } else if (nikS || nikI) unmatchedL5++;
  });

  // Keluaran final: urutan persis sesuai MASTER_HEADERS.
  const records = Object.values(data).filter(rec => {
    return rec.values['NO AKTA NIKAH'] || rec.values['No Pendaftaran'] ||
      rec.values['NIK Suami'] || rec.values['NIK Istri'];
  });
  records.sort((a,b) => {
    const da = String(a.values['Tanggal Akad'] || '');
    const db = String(b.values['Tanggal Akad'] || '');
    return da.localeCompare(db, 'id');
  });
  const output = records.map((rec, index) => MASTER_HEADERS.map(h => {
    if (h === 'NO') return index + 1;
    if (h === 'Warganegara Suami' || h === 'Warganegara Istri' ||
        h === 'Kewarganegaraan Wali' || h === 'Agama Wali' ||
        h === 'Mas Kawin' || h === 'NIP/NIK Penghulu Pemeriksa' ||
        h === 'NIP/NIK Penghulu Hadir') return rec.values[h] || '';
    return rec.values[h] || '';
  }));

  let master = ss.getSheetByName('MASTER DATA');
  if (!master) master = ss.insertSheet('MASTER DATA');
  master.clearContents();
  master.getRange(1,1,1,MASTER_HEADERS.length).setValues([MASTER_HEADERS]);
  if (output.length) { markIdentifierColumnsText_(master, MASTER_HEADERS, output.length); master.getRange(2,1,output.length,MASTER_HEADERS.length).setValues(output); }
  master.getRange(1,1,1,MASTER_HEADERS.length)
    .setFontWeight('bold').setBackground('#17365D').setFontColor('#FFFFFF')
    .setWrap(true).setVerticalAlignment('middle');
  master.setFrozenRows(1);
  master.setRowHeight(1,42);
  master.getRange(1,1,Math.max(1,output.length+1),MASTER_HEADERS.length).setVerticalAlignment('middle');
  master.autoResizeColumns(1,MASTER_HEADERS.length);

  return {
    success:true,
    message:'MASTER DATA berhasil dibangun ulang.',
    total:output.length,
    unmatchedL3:unmatchedL3,
    unmatchedL5:unmatchedL5,
    columns:MASTER_HEADERS.length
  };
}

function findSourceSheet_(ss, names) {
  for (const name of names) {
    const sheet = ss.getSheetByName(name);
    if (sheet) return sheet;
  }
  return null;
}

function normalizeHeader_(value) {
  return String(value == null ? '' : value)
    .toLowerCase()
    .replace(/[\u00a0]/g,' ')
    .replace(/[._/\\-]+/g,' ')
    .replace(/\s+/g,' ')
    .trim();
}

function cleanKey_(value) {
  return String(value == null ? '' : value).toUpperCase().replace(/[^A-Z0-9]/g,'');
}

function nikPairKey_(nikSuami, nikIstri) {
  const a = cleanKey_(nikSuami), b = cleanKey_(nikIstri);
  return a && b ? a + '|' + b : '';
}

function normalizeDateText_(value) {
  const s = String(value == null ? '' : value).trim();
  if (!s) return '';
  const m = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
  if (m) return m[3] + '-' + m[2].padStart(2,'0') + '-' + m[1].padStart(2,'0');
  const iso = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (iso) return iso[1] + '-' + iso[2].padStart(2,'0') + '-' + iso[3].padStart(2,'0');
  return s.toUpperCase();
}

function splitCoupleNames_(value) {
  const s = String(value == null ? '' : value).trim();
  if (!s) return null;
  const parts = s.split(/\s[-–—]\s/);
  if (parts.length < 2) return null;
  return [normalizeName_(parts[0]), normalizeName_(parts.slice(1).join(' - '))];
}

function normalizeName_(value) {
  return String(value == null ? '' : value).toUpperCase()
    .replace(/[.,]/g,'').replace(/\s+/g,' ').trim();
}

function coupleNamesMatch_(names, husband, wife) {
  if (!names) return false;
  const h = normalizeName_(husband), w = normalizeName_(wife);
  return (names[0] === h && names[1] === w) || (names[0] === w && names[1] === h);
}
/* UPDATE MASTER DATA KANAKA
 * Patokan dan jumlah baris hanya dari LAPORAN PERISTIWA.
 * Tempelkan di PALING BAWAH Code.gs lama.
 * Jalankan rebuildMasterDataByPeristiwa().
 */
function rebuildMasterDataByPeristiwa() {
  const ss = getSpreadsheet_();
  const headers = ['NO','Nama KUA','No Seri Huruf','No Perforasi','No Pemeriksaan','NO AKTA NIKAH','No Pendaftaran','Tanggal Daftar','NIK Suami','Nama Suami','Umur Suami','Warganegara Suami','PENDIDIKAN SUAMI','Pekerjaan Suami','Alamat Suami','Status Suami','Nama Ayah Suami','Nama Ibu Suami','NIK Istri','Nama Istri','Umur Istri','Warganegara Istri','PENDIDIKAN ISTRI','Pekerjaan Istri','Alamat Istri','Status Istri','Nama Ayah Istri','Nama Ibu Istri','Tanggal Akad','Jam Akad','Alamat Akad Nikah','Nama Desa / Kelurahan','NIP/NIK Penghulu Pemeriksa','Nama Penghulu Pemeriksa','NIP/NIK Penghulu Hadir','Nama Penghulu Hadir','Mas Kawin','No Billing','No NTPN','Status Wali','Nama Lengkap Wali','Kewarganegaraan Wali','Agama Wali','Nama Saksi Satu','Nama Saksi Dua','TANGGAL SETOR','Nikah Di','NAMA BANK'];

  const eventSheet = findSourceSheet_(ss, ['LAPORAN PERISTIWA','Laporan Peristiwa Nikah','PERISTIWA NIKAH']);
  if (!eventSheet) throw new Error('Sheet LAPORAN PERISTIWA tidak ditemukan. Pastikan nama sheet sumber benar.');

  const sources = {
    pendaftaran: findSourceSheet_(ss,['LAPORAN PENDAFTARAN','Laporan Pendaftaran Nikah']),
    akta: findSourceSheet_(ss,['LAPORAN AKTA','Laporan Akta Nikah']),
    simponi: findSourceSheet_(ss,['LAPORAN SIMPONI','Laporan Simponi']),
    bimwin: findSourceSheet_(ss,['LAPORAN BIMBINGAN','Laporan Bimwin']),
    l3: findSourceSheet_(ss,['L3','Laporan Model L3'])
  };
  const normHeader = v => String(v == null ? '' : v).toLowerCase().replace(/[\u00a0]/g,' ').replace(/[._/\\-]+/g,' ').replace(/\s+/g,' ').trim();
  const key = v => String(v == null ? '' : v).toUpperCase().replace(/[^A-Z0-9]/g,'');
  const normName = v => String(v == null ? '' : v).toUpperCase().replace(/[.,]/g,'').replace(/\s+/g,' ').trim();
  function dateKey(v) {
    const s = String(v == null ? '' : v).trim();
    let m = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
    if (m) return m[3]+'-'+m[2].padStart(2,'0')+'-'+m[1].padStart(2,'0');
    m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (m) return m[1]+'-'+m[2].padStart(2,'0')+'-'+m[3].padStart(2,'0');
    return s.toUpperCase();
  }
  function readRows(sheet) {
    if (!sheet || sheet.getLastRow() < 2) return [];
    const matrix = sheet.getDataRange().getDisplayValues(), hs = matrix[0].map(normHeader);
    return matrix.slice(1).filter(row => row.some(v => String(v).trim())).map(row => {
      const o = {}; hs.forEach((h,i) => { if (h) o[h] = row[i] == null ? '' : row[i]; }); return o;
    });
  }
  function val(row, aliases) {
    for (const a of aliases) { const k = normHeader(a); if (row[k] !== undefined && String(row[k]).trim() !== '') return row[k]; }
    return '';
  }
  function put(rec, target, value, overwrite) {
    if (value === undefined || value === null || String(value).trim() === '') return;
    if (overwrite || String(rec[target] == null ? '' : rec[target]).trim() === '') rec[target] = value;
  }
  function ident(row) {
    return {
      akta:key(val(row,['No. Akta Baru','No Akta Baru','Nomor Akta Nikah','No Akta Nikah','No. Akta','No Akta'])),
      daftar:key(val(row,['No. Daftar','No Daftar','No Pendaftaran','Nomor Daftar','Nomor Pendaftaran'])),
      nikS:key(val(row,['NIK Suami','NIK Calon Suami'])), nikI:key(val(row,['NIK Istri','NIK Calon Istri'])),
      namaS:normName(val(row,['Nama Suami','Nama Calon Suami'])), namaI:normName(val(row,['Nama Istri','Nama Calon Istri'])),
      tanggal:dateKey(val(row,['Tanggal Akad','Tanggal Nikah','Tanggal Pernikahan']))
    };
  }
  function match(a,b) {
    if (a.akta && b.akta && a.akta === b.akta) return true;
    if (a.daftar && b.daftar && a.daftar === b.daftar) return true;
    if (a.nikS && a.nikI && b.nikS && b.nikI && a.nikS === b.nikS && a.nikI === b.nikI) return true;
    const names = a.namaS && a.namaI && b.namaS && b.namaI &&
      ((a.namaS === b.namaS && a.namaI === b.namaI) || (a.namaS === b.namaI && a.namaI === b.namaS));
    return !!(names && (!a.tanggal || !b.tanggal || a.tanggal === b.tanggal));
  }

  // HANYA baris LAPORAN PERISTIWA yang boleh membuat baris MASTER DATA.
  // PENTING: setiap baris sumber dipertahankan; jangan deduplikasi di sini.
  // Ini memastikan jumlah baris MASTER DATA mengikuti jumlah baris peristiwa.
  const records = [];
  readRows(eventSheet).forEach(row => {
    const id = ident(row);
    const rec = {}, map = {
      'Nama KUA':['Nama KUA','KUA'],'No Seri Huruf':['Huruf Seri','No Seri Huruf'],
      'No Perforasi':['No Porforasi Suami','No Perforasi','Nomor Perforasi','Nomor Porporasi'],
      'No Pemeriksaan':['No Pemeriksaan','Nomor Pemeriksaan'],
      'NO AKTA NIKAH':['No. Akta Baru','No Akta Baru','Nomor Akta Nikah','No Akta Nikah','No. Akta','No Akta'],
      'No Pendaftaran':['No. Daftar','No Daftar','No Pendaftaran','Nomor Daftar'],
      'Tanggal Daftar':['Tanggal Pendaftaran','Tanggal Daftar'],'NIK Suami':['NIK Suami','NIK Calon Suami'],
      'Nama Suami':['Nama Suami','Nama Calon Suami'],'Umur Suami':['Usia Suami','Umur Suami'],
      'Warganegara Suami':['Warganegara Suami','Kewarganegaraan Suami'],'PENDIDIKAN SUAMI':['Pendidikan Suami'],
      'Pekerjaan Suami':['Pekerjaan Suami'],'Alamat Suami':['Alamat Suami','Alamat Calon Suami','Alamat Lengkap Suami','Alamat Tempat Tinggal Suami'],
      'Status Suami':['Status Suami'],'Nama Ayah Suami':['Nama Ayah Suami','Nama Ayah Calon Suami'],
      'Nama Ibu Suami':['Nama Ibu Suami','Nama Ibu Calon Suami'],'NIK Istri':['NIK Istri','NIK Calon Istri'],
      'Nama Istri':['Nama Istri','Nama Calon Istri'],'Umur Istri':['Usia Istri','Umur Istri'],
      'Warganegara Istri':['Warganegara Istri','Kewarganegaraan Istri'],'PENDIDIKAN ISTRI':['Pendidikan Istri'],
      'Pekerjaan Istri':['Pekerjaan Istri'],'Alamat Istri':['Alamat Istri','Alamat Calon Istri','Alamat Lengkap Istri','Alamat Tempat Tinggal Istri'],
      'Status Istri':['Status Istri'],'Nama Ayah Istri':['Nama Ayah Istri','Nama Ayah Calon Istri'],
      'Nama Ibu Istri':['Nama Ibu Istri','Nama Ibu Calon Istri'],'Tanggal Akad':['Tanggal Akad','Tanggal Nikah','Tanggal Pernikahan'],
      'Jam Akad':['Jam Akad','Waktu Akad'],'Alamat Akad Nikah':['Tempat Nikah','Alamat Akad Nikah','Lokasi Akad'],
      'Nama Desa / Kelurahan':['Kelurahan','Desa','Nama Desa','Nama Kelurahan'],
      'NIP/NIK Penghulu Pemeriksa':['NIP Penghulu Pemeriksa','NIP/NIK Penghulu Pemeriksa'],
      'Nama Penghulu Pemeriksa':['Nama Penghulu Pemeriksa','Penghulu Pemeriksa'],
      'NIP/NIK Penghulu Hadir':['NIP Penghulu Hadir','NIP/NIK Penghulu Hadir'],'Nama Penghulu Hadir':['Petugas','Nama Penghulu Hadir','Penghulu Hadir'],
      'Mas Kawin':['Mas Kawin','Mahar'],'No Billing':['No Billing','Nomor Billing'],'No NTPN':['No NTPN','NTPN'],
      'Status Wali':['Status Wali'],'Nama Lengkap Wali':['Nama Wali','Nama Lengkap Wali'],
      'Kewarganegaraan Wali':['Kewarganegaraan Wali'],'Agama Wali':['Agama Wali'],
      'Nama Saksi Satu':['Nama Saksi 1','Nama Saksi Satu'],'Nama Saksi Dua':['Nama Saksi 2','Nama Saksi Dua'],
      'TANGGAL SETOR':['Tanggal Setor','Tanggal dan Jam Setor'],'Nikah Di':['Nikah Di','Lokasi Nikah'],
      'NAMA BANK':['Nama Bank Persepsi','Nama Bank','Bank Persepsi','Bank Penerima','Nama Bank Penerima','Bank Penerima PNBP','Bank']
    };
    Object.keys(map).forEach(h => put(rec,h,val(row,map[h]),true));
    if (!rec['Nama KUA']) rec['Nama KUA'] = defaultNamaKua_();
    records.push({id,rec});
  });

  // Sumber pelengkap hanya boleh memperbarui record yang sudah ada.
  const supplements = [
    {sheet:sources.pendaftaran, map:{
      'NO AKTA NIKAH':['Nomor Akta Nikah','No Akta Nikah','No. Akta Baru'],'No Pendaftaran':['Nomor Daftar','No Daftar','No Pendaftaran'],
      'Tanggal Daftar':['Tanggal Daftar'],'Alamat Suami':['Alamat Suami'],'Alamat Istri':['Alamat Istri'],
      'Status Wali':['Status Wali'],'Nama Lengkap Wali':['Nama Wali','Nama Lengkap Wali'],
      'No Perforasi':['Nomor Perforasi','Nomor Porporasi'],'Nama Penghulu Pemeriksa':['Penghulu','Nama Penghulu Pemeriksa'],
      'Tanggal Akad':['Tanggal Akad'],'Jam Akad':['Jam Akad'],'Alamat Akad Nikah':['Alamat Akad','Lokasi Akad'],'Nikah Di':['Nikah Di']
    }},
    {sheet:sources.akta, map:{
      'NO AKTA NIKAH':['No. Akta Baru','No Akta Baru','Nomor Akta Nikah','No Akta Nikah','No. Akta'],
      'No Pendaftaran':['No. Daftar','No Daftar','No Pendaftaran'],'No Pemeriksaan':['No. Pemeriksaan','No Pemeriksaan'],
      'NIK Suami':['NIK Suami'],'Nama Suami':['Nama Suami'],'Umur Suami':['Umur Suami'],'NIK Istri':['NIK Istri'],
      'Nama Istri':['Nama Istri'],'Umur Istri':['Umur Istri'],'Nama Ayah Suami':['Nama Ayah Suami'],'Nama Ibu Suami':['Nama Ibu Suami'],
      'Nama Ayah Istri':['Nama Ayah Istri'],'Nama Ibu Istri':['Nama Ibu Istri'],'Nama Lengkap Wali':['Nama Wali','Nama Lengkap Wali'],
      'Nama Saksi Satu':['Nama Saksi 1','Nama Saksi Satu'],'Nama Saksi Dua':['Nama Saksi 2','Nama Saksi Dua'],
      'No Billing':['No Billing'],'Tanggal Akad':['Tanggal Akad'],'Jam Akad':['Jam Akad']
    }},
    {sheet:sources.simponi, map:{
      'NO AKTA NIKAH':['No Akta Nikah','Nomor Akta Nikah'],'No Billing':['No Billing'],'No NTPN':['No NTPN','NTPN'],
      'TANGGAL SETOR':['Tanggal dan Jam Setor','Tanggal Setor'],'Nama Desa / Kelurahan':['Nama Kelurahan','Kelurahan'],'NAMA BANK':['Nama Bank Persepsi','Nama Bank','Bank Persepsi','Bank Penerima','Nama Bank Penerima','Bank Penerima PNBP','Bank'],
      'No Seri Huruf':['No Seri Huruf'],'No Perforasi':['No Perforasi'],'Nama KUA':['Nama KUA'],'Nikah Di':['Nikah Di']
    }},
    {sheet:sources.bimwin, map:{
      'NIK Suami':['NIK Calon Suami','NIK Suami'],'Nama Suami':['Nama Calon Suami','Nama Suami'],
      'NIK Istri':['NIK Calon Istri','NIK Istri'],'Nama Istri':['Nama Calon Istri','Nama Istri']
    }}
  ];
  // Pemetaan tambahan: judul kolom yang sama otomatis dicocokkan,
  // lalu sinonim umum dipetakan ke kolom MASTER DATA. Nilai sumber kosong
  // tidak pernah menimpa nilai yang sudah terisi.
  const genericAliases = {
    'Nama KUA':['KUA','Nama Kantor Urusan Agama'],
    'No Seri Huruf':['Huruf Seri','Seri Huruf'],
    'No Perforasi':['Nomor Perforasi','Nomor Porporasi','No Porforasi Suami','Porporasi'],
    'No Pemeriksaan':['Nomor Pemeriksaan','No. Pemeriksaan'],
    'NO AKTA NIKAH':['Nomor Akta Nikah','No Akta Nikah','No. Akta Baru','No Akta Baru','Nomor Akta'],
    'No Pendaftaran':['Nomor Pendaftaran','Nomor Daftar','No Daftar','No. Daftar'],
    'Tanggal Daftar':['Tanggal Pendaftaran','Tgl Daftar'],
    'NIK Suami':['NIK Calon Suami','Nomor Induk Kependudukan Suami'],
    'Nama Suami':['Nama Calon Suami','Nama Lengkap Suami'],
    'Umur Suami':['Usia Suami'],
    'Warganegara Suami':['Kewarganegaraan Suami'],
    'PENDIDIKAN SUAMI':['Pendidikan Terakhir Suami'],
    'Pekerjaan Suami':['Mata Pencaharian Suami'],
    'Alamat Suami':['Alamat Calon Suami','Alamat Lengkap Suami','Alamat Tempat Tinggal Suami'],
    'Status Suami':['Status Perkawinan Suami'],
    'Nama Ayah Suami':['Nama Ayah Calon Suami','Ayah Suami'],
    'Nama Ibu Suami':['Nama Ibu Calon Suami','Ibu Suami'],
    'NIK Istri':['NIK Calon Istri','Nomor Induk Kependudukan Istri'],
    'Nama Istri':['Nama Calon Istri','Nama Lengkap Istri'],
    'Umur Istri':['Usia Istri'],
    'Warganegara Istri':['Kewarganegaraan Istri'],
    'PENDIDIKAN ISTRI':['Pendidikan Terakhir Istri'],
    'Pekerjaan Istri':['Mata Pencaharian Istri'],
    'Alamat Istri':['Alamat Calon Istri','Alamat Lengkap Istri','Alamat Tempat Tinggal Istri'],
    'Status Istri':['Status Perkawinan Istri'],
    'Nama Ayah Istri':['Nama Ayah Calon Istri','Ayah Istri'],
    'Nama Ibu Istri':['Nama Ibu Calon Istri','Ibu Istri'],
    'Tanggal Akad':['Tanggal Nikah','Tanggal Pernikahan'],
    'Jam Akad':['Waktu Akad','Jam Pernikahan'],
    'Alamat Akad Nikah':['Tempat Nikah','Lokasi Akad','Alamat Akad','Tempat Pelaksanaan Akad'],
    'Nama Desa / Kelurahan':['Nama Kelurahan','Kelurahan','Desa','Nama Desa'],
    'NIP/NIK Penghulu Pemeriksa':['NIP Penghulu Pemeriksa','NIP/NIK Pemeriksa'],
    'Nama Penghulu Pemeriksa':['Penghulu','Petugas Pemeriksa'],
    'NIP/NIK Penghulu Hadir':['NIP Penghulu Hadir','NIP/NIK Penghulu'],
    'Nama Penghulu Hadir':['Penghulu Hadir','Petugas'],
    'Mas Kawin':['Mahar'],
    'No Billing':['Nomor Billing'],
    'No NTPN':['NTPN'],
    'Status Wali':['Status Wali Nikah'],
    'Nama Lengkap Wali':['Nama Wali','Nama Wali Nikah'],
    'Kewarganegaraan Wali':['Warganegara Wali'],
    'Nama Saksi Satu':['Nama Saksi 1','Saksi Satu','Nama Saksi Pertama'],
    'Nama Saksi Dua':['Nama Saksi 2','Saksi Dua','Nama Saksi Kedua'],
    'TANGGAL SETOR':['Tanggal Setor','Tanggal dan Jam Setor'],
    'Nikah Di':['Lokasi Nikah','Tempat Nikah'],
    'NAMA BANK':['Nama Bank Persepsi','Nama Bank','Bank Persepsi','Bank Penerima','Nama Bank Penerima','Bank Penerima PNBP','Bank']
  };
  function matchTargetRecord(id) {
    // Kunci paling kuat didahulukan; bila nomor cocok tetapi nama pasangan
    // sama-sama tersedia dan bertentangan, jangan memasangkan baris itu.
    const candidates = records.filter(x => {
      const a=x.id, hasAkta=id.akta && a.akta && id.akta===a.akta;
      const hasDaftar=id.daftar && a.daftar && id.daftar===a.daftar;
      const hasNik=id.nikS && id.nikI && a.nikS && a.nikI && id.nikS===a.nikS && id.nikI===a.nikI;
      const hasNames=id.namaS && id.namaI && a.namaS && a.namaI &&
        ((id.namaS===a.namaS && id.namaI===a.namaI)||(id.namaS===a.namaI && id.namaI===a.namaS));
      const namesConflict=id.namaS && id.namaI && a.namaS && a.namaI && !hasNames;
      if ((hasAkta || hasDaftar) && namesConflict) return false;
      return !!(hasAkta || hasDaftar || hasNik || (hasNames && (!id.tanggal || !a.tanggal || id.tanggal===a.tanggal)));
    });
    if (!candidates.length) return null;
    // Prioritas NIK pasangan > nomor akta > nomor daftar > nama+tanggal.
    candidates.sort((x,y) => {
      const score = r => (id.nikS && id.nikI && r.id.nikS===id.nikS && r.id.nikI===id.nikI ? 8 : 0) +
        (id.akta && r.id.akta===id.akta ? 4 : 0) + (id.daftar && r.id.daftar===id.daftar ? 2 : 0) +
        (id.namaS && id.namaI && (r.id.namaS===id.namaS || r.id.namaS===id.namaI) ? 1 : 0);
      return score(y)-score(x);
    });
    return candidates[0];
  }
  supplements.forEach(src => readRows(src.sheet).forEach(row => {
    const id = ident(row), target = matchTargetRecord(id);
    if (!target) return; // Sumber pelengkap tidak pernah menambah baris MASTER.
    // Pertama gunakan pemetaan eksplisit dari sumber tersebut.
    Object.keys(src.map).forEach(h => put(target.rec,h,val(row,src.map[h]),false));
    // Kemudian gunakan judul kolom langsung dan daftar sinonim.
    const sourceHeaders = Object.keys(row);
    headers.forEach(targetHeader => {
      const aliases = [targetHeader].concat(genericAliases[targetHeader] || []);
      const value = val(row, aliases);
      if (String(value == null ? '' : value).trim() !== '') put(target.rec,targetHeader,value,false);
      // Judul sumber yang setara setelah normalisasi juga diperiksa.
      if (!String(target.rec[targetHeader] == null ? '' : target.rec[targetHeader]).trim()) {
        const normalizedTarget = normHeader(targetHeader);
        const sourceKey = sourceHeaders.find(k => normHeader(k) === normalizedTarget);
        if (sourceKey) put(target.rec,targetHeader,row[sourceKey],false);
      }
    });
  }));

  // L3 hanya melengkapi record yang cocok.
  readRows(sources.l3).forEach(row => {
    const perforasi = key(val(row,['Nomor Perforasi','No Perforasi']));
    const couple = String(val(row,['Nama Catin','Nama Calon Pengantin']) || '');
    const parts = couple.split(/\s[-–—]\s/).map(normName);
    const tgl = dateKey(val(row,['Tanggal Akad']));
    const target = records.find(x => {
      if (perforasi && key(x.rec['No Perforasi']) === perforasi) return true;
      if (parts.length < 2) return false;
      const namesMatch = (parts[0] === normName(x.rec['Nama Suami']) && parts[1] === normName(x.rec['Nama Istri'])) ||
        (parts[1] === normName(x.rec['Nama Suami']) && parts[0] === normName(x.rec['Nama Istri']));
      return namesMatch && (!tgl || !x.rec['Tanggal Akad'] || tgl === dateKey(x.rec['Tanggal Akad']));
    });
    if (target) {
      put(target.rec,'No Seri Huruf',val(row,['Huruf Seri']),false);
      put(target.rec,'No Perforasi',val(row,['Nomor Perforasi']),false);
    }
  });

  const output = records.map((item,i) => headers.map(h => h === 'NO' ? i+1 : (item.rec[h] || '')));
  let master = ss.getSheetByName('MASTER DATA');
  if (!master) master = ss.insertSheet('MASTER DATA');
  master.clearContents();
  master.getRange(1,1,1,headers.length).setValues([headers]);
  if (output.length) { markIdentifierColumnsText_(master, headers, output.length); master.getRange(2,1,output.length,headers.length).setValues(output); }
  master.getRange(1,1,1,headers.length).setFontWeight('bold').setBackground('#17365D').setFontColor('#FFFFFF').setWrap(true).setVerticalAlignment('middle');
  master.setFrozenRows(1); master.setRowHeight(1,42); master.autoResizeColumns(1,headers.length);

  const result = {success:true,message:'MASTER DATA dibangun berdasarkan LAPORAN PERISTIWA.',totalPeristiwa:records.length,totalBarisMaster:output.length,columns:headers.length};
  Logger.log(JSON.stringify(result));
  return result;
}


/* =========================================================
   KANAKA PLUS: MASTER REVIEW, CLEAR IMPORTS, DATA KUA, REPORT PREVIEW
   ========================================================= */
const DATA_KUA_SHEET = 'DATA KUA';

// Stok: lihat Stok.gs (buku besar stok masuk; pemakaian dihitung dari data).

/**
 * Ringkasan dashboard. range = {start:'yyyy-mm-dd', end:'yyyy-mm-dd'} (opsional); tanpa range = semua data tersimpan.
 * Nikah menurut Tanggal Akad; cerai menurut Tanggal Akta Cerai (cadangan Tanggal Putusan); duplikat menurut Tanggal Permohonan.
 */
function getDashboardMarriageSummary(range) {
  const ss=getSpreadsheet_();
  const rng=(range&&range.start&&range.end)?{s:new Date(range.start+'T00:00:00'),e:new Date(range.end+'T23:59:59')}:null;
  const inRng=d=>!rng||(d&&d>=rng.s&&d<=rng.e);
  const master=ss.getSheetByName('MASTER DATA');
  const cerai=ss.getSheetByName('INPUT CERAI');
  if (cerai) ensureCeraiSheet_();
  const monthNames=['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];
  const months={}; let total=0, luar=0, kua=0, ceraiTalak=0, ceraiGugat=0;
  function monthRecord(d) {
    const key=d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0');
    if(!months[key]) months[key]={key:key,year:d.getFullYear(),month:d.getMonth()+1,label:monthNames[d.getMonth()]+' '+d.getFullYear(),total:0,luar:0,kua:0,ceraiTalak:0,ceraiGugat:0};
    return months[key];
  }
  if(master && master.getLastRow()>1){
    const values=master.getDataRange().getDisplayValues();
    const headers=values[0].map(h=>normalizeHeader_(h));
    const idxDate=headers.findIndex(h=>h===normalizeHeader_('Tanggal Akad'));
    const idxWhere=headers.findIndex(h=>h===normalizeHeader_('Nikah Di'));
    values.slice(1).forEach(row=>{
      if(!row.some(v=>String(v).trim())) return;
      const d=parseKanakaDate_(idxDate>=0?row[idxDate]:''); if(!d||!inRng(d))return;
      const m=monthRecord(d), dest=String(idxWhere>=0?row[idxWhere]:'').toUpperCase();
      const isLuar=dest.includes('LUAR')||dest.includes('BEDOL')||dest.includes('LUAR KUA');
      m.total++; total++;
      if(isLuar){m.luar++;luar++;} else {m.kua++;kua++;}
    });
  }
  let ceraiTanpaTanggal=0;
  if(cerai && cerai.getLastRow()>1){
    // getValues (bukan getDisplayValues) agar sel tanggal terbaca sebagai Date,
    // tidak bergantung pada format tampilan/lokal spreadsheet.
    const values=cerai.getDataRange().getValues(), h=values[0].map(x=>normalizeHeader_(x));
    const idxType=h.findIndex(x=>x===normalizeHeader_('Jenis Cerai'));
    const idxAkta=h.findIndex(x=>x===normalizeHeader_('Tanggal Akta Cerai'));
    const idxPutus=h.findIndex(x=>x===normalizeHeader_('Tanggal Putusan'));
    values.slice(1).forEach(row=>{
      if(idxType<0)return;
      const type=String(row[idxType]||'').toLowerCase();
      const isTalak=type.includes('talak'), isGugat=type.includes('gugat');
      if(!isTalak&&!isGugat)return;
      // Bulan: Tanggal Akta Cerai; bila kosong, Tanggal Putusan.
      const d=parseKanakaDate_(idxAkta>=0?row[idxAkta]:'')||parseKanakaDate_(idxPutus>=0?row[idxPutus]:'');
      if(rng){ if(!inRng(d))return; }
      if(isTalak)ceraiTalak++; else ceraiGugat++;
      if(!d){ceraiTanpaTanggal++;return;}
      const m=monthRecord(d);
      if(isTalak)m.ceraiTalak++; else m.ceraiGugat++;
    });
  }
  const list=Object.values(months).sort((a,b)=>b.key.localeCompare(a.key));
  // Duplikat dan buku rusak menurut Tanggal Permohonan (bila ada rentang).
  let totalDuplikat=0,totalRusak=0;
  const dsh=ss.getSheetByName('INPUT DUPLIKAT');
  if(dsh&&dsh.getLastRow()>1){
    const dv=dsh.getDataRange().getValues(), dh=dv[0].map(x=>normalizeHeader_(x));
    const iT=dh.indexOf(normalizeHeader_('Tanggal Permohonan')), iW=dh.indexOf(normalizeHeader_('Waktu Input')), iJ=dh.indexOf(normalizeHeader_('Jenis'));
    dv.slice(1).forEach(r=>{
      if(r.every(x=>x===''||x==null))return;
      const d=(iT>=0?parseKanakaDate_(r[iT]):null)||(iW>=0?parseKanakaDate_(r[iW]):null);
      if(rng&&!inRng(d))return;
      if(iJ>=0&&/rusak/i.test(String(r[iJ])))totalRusak++; else totalDuplikat++;
    });
  }
  return {totalManten:total,totalLuar:luar,totalKua:kua,totalCeraiTalak:ceraiTalak,totalCeraiGugat:ceraiGugat,totalCeraiTanpaTanggal:ceraiTanpaTanggal,totalDuplikat:totalDuplikat,totalRusak:totalRusak,months:list,stocks:getStockData()};
}

/** Daftar catatan cerai untuk halaman review/edit. */
function getCeraiRecords() {
  const sh=ensureCeraiSheet_();
  if(sh.getLastRow()<2)return [];
  const values=sh.getRange(2,1,sh.getLastRow()-1,CERAI_HEADERS.length).getDisplayValues();
  return values.map((r,i)=>({rowNumber:i+2,values:r}));
}

/** Memperbarui satu baris catatan cerai yang sudah ada. */
function updateCeraiRecord(rowNumber,data) {
  const row=Number(rowNumber);
  if(!Number.isInteger(row)||row<2)throw new Error('Baris data tidak valid.');
  if(!data||!['Cerai Talak','Cerai Gugat'].includes(data.jenis))throw new Error('Jenis cerai tidak valid.');
  if(!String(data.nomorPerkara||'').trim()||!String(data.namaSuami||'').trim()||!String(data.namaIstri||'').trim())throw new Error('Nomor perkara, nama suami, dan nama istri wajib diisi.');
  const sh=ensureCeraiSheet_();
  if(row>sh.getLastRow())throw new Error('Data cerai tidak ditemukan.');
  const old=sh.getRange(row,1,1,CERAI_HEADERS.length).getValues()[0];
  sh.getRange(row,1,1,CERAI_HEADERS.length).setValues([[
    old[0],data.jenis,data.nomorPerkara||'',data.tanggalPutusan||'',
    data.namaSuami||'',data.nikSuami||'',data.namaIstri||'',data.nikIstri||'',
    data.tanggalAkad||'',data.nomorAkta||'',data.pengadilan||'',data.keterangan||'',data.tanggalAktaCerai||''
  ]]);
  return {success:true,message:'Catatan cerai berhasil diperbarui.'};
}

function parseKanakaDate_(value) {
  if(value instanceof Date && !isNaN(value.getTime())) return value;
  const s=String(value||'').trim(); if(!s)return null;
  let m=s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/);
  if(m){const d=new Date(Number(m[3]),Number(m[2])-1,Number(m[1]));return isNaN(d.getTime())?null:d;}
  m=s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if(m){const d=new Date(Number(m[1]),Number(m[2])-1,Number(m[3]));return isNaN(d.getTime())?null:d;}
  const d=new Date(s); return isNaN(d.getTime())?null:d;
}
// Contoh daftar desa KUA Slahung; hanya dipakai bila Data KUA berisi kecamatan Slahung dan desa belum diisi.
const DATA_KUA_DEFAULT_VILLAGES = ['TUGUREJO','SENEPO','SLAHUNG','CALUK','BROTO','MENGGARE','WATES','KAMBENG','NGILO-ILO','DURI','NGLONING','PLANCUNGAN','JEBENG','GALAK','TRUNENG','SIMO','CRABAK','MOJOPITU','GUNDIK','NAILAN','GOMBANG','JANTI'];

function getMasterDataPreview(query) {
  const ss = getSpreadsheet_();
  const sh = ss.getSheetByName('MASTER DATA');
  if (!sh || sh.getLastRow() < 1) return {headers:[], rows:[], total:0, all:0, query:''};
  const values = sh.getDataRange().getDisplayValues();
  const headers = values[0] || [];
  const body = values.slice(1).filter(row => row.some(v => String(v).trim() !== ''));
  const q = String(query || '').toLowerCase().trim();
  const words = q ? q.split(/\s+/) : [];
  const found = words.length ? body.filter(row => { const line = row.join(' | ').toLowerCase(); return words.every(w => line.indexOf(w) > -1); }) : body;
  return {headers:headers, all:body.length, total:found.length, query:q, rows:found.slice(0,100).map(v => ({headers:headers, values:v}))};
}

function clearImportedDataForReimport() {
  const ss = getSpreadsheet_();
  const names = [...new Set(Object.values(IMPORT_TYPES).concat(['MASTER DATA']))];
  const cleared = [];
  names.forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh) return;
    const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
    if (lastRow > 1 && lastCol > 0) sh.getRange(2,1,lastRow-1,lastCol).clearContent();
    if (name === 'MASTER DATA' && lastRow === 0) {
      sh.getRange(1,1,1,MASTER_HEADERS.length).setValues([MASTER_HEADERS]);
      styleHeader_(sh, MASTER_HEADERS.length);
    }
    cleared.push(name);
  });
  return {success:true, message:'Data impor dan MASTER DATA telah dikosongkan. Header, Data KUA, Cerai, dan Duplikat tetap dipertahankan.', sheets:cleared};
}

function getDataKua() {
  const ss = getSpreadsheet_();
  const sh = ss.getSheetByName(DATA_KUA_SHEET);
  if (!sh || sh.getLastRow() < 2) return {};
  const rows = sh.getRange(1,1,sh.getLastRow(),2).getDisplayValues();
  const result = {};
  rows.slice(1).forEach(row => { if (row[0]) result[row[0]] = row[1] || ''; });
  if (/^\s*(kua\s+)?(kecamatan\s+)?slahung\s*$/i.test(String(result.kuaKecamatan || ''))) {
    DATA_KUA_DEFAULT_VILLAGES.forEach((v,i) => { const key='desa'+(i+1); if (!(key in result)) result[key]=v; });
  }
  return result;
}

// ---------- Identitas aplikasi: nama KUA bawaan dan logo ----------
let KUA_NAME_CACHE_ = null;
function defaultNamaKua_() {
  if (KUA_NAME_CACHE_ === null) {
    try {
      const kec = String(getDataKua().kuaKecamatan || '').replace(/^\s*(kantor urusan agama|kua)?\s*(kecamatan)?\s*/i, '').trim();
      KUA_NAME_CACHE_ = kec ? 'KUA ' + kec.toUpperCase() : 'KUA';
    } catch (e) { KUA_NAME_CACHE_ = 'KUA'; }
  }
  return KUA_NAME_CACHE_;
}
function getBranding() {
  const kua = getDataKua();
  return {logo: APP_LOGO_DATA, kecamatan: String(kua.kuaKecamatan || '').trim()};
}

function saveDataKua(data) {
  if (!data || typeof data !== 'object' || Array.isArray(data)) {
    throw new Error('Data KUA tidak valid.');
  }

  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName(DATA_KUA_SHEET);
  if (!sh) sh = ss.insertSheet(DATA_KUA_SHEET);

  // Susunan baku mengikuti formulir Data KUA di web.
  // Desa/kelurahan selalu diletakkan setelah identitas dan diurutkan berdasarkan nomor.
  const fixedKeys = [
    'kuaKecamatan','nomorKecamatan','tipologiKua','kabupatenKota','provinsi',
    'teleponKua','emailKua','alamatKua',
    'pltKepalaKemenag','namaKepalaKemenag','nipKepalaKemenag','pangkatKepalaKemenag',
    'namaKepalaKua','nipKepalaKua','pangkatKepalaKua',
    'namaKepalaKuaTanpaGelar','nomorSuratTengah',
    'namaKasiBimais','nipKasiBimais','namaPpk','nipPpk','namaPelaksanaBop','nipPelaksanaBop',
    'kppn','kodeKppn','nomorDipa','tanggalDipa','namaSatker','kodeSatker','kodeKabupaten','kodeUnitKua','linkL2Usia',
    'namaPenghulu1','nipPenghulu1','pangkatPenghulu1',
    'namaPenghulu2','nipPenghulu2','pangkatPenghulu2',
    'namaPenghulu3','nipPenghulu3','pangkatPenghulu3'
  ];
  const input = {};
  Object.keys(data).forEach(key => {
    const cleanKey = String(key || '').trim();
    if (cleanKey) input[cleanKey] = String(data[key] == null ? '' : data[key]).trim();
  });

  const villageKeys = Object.keys(input)
    .filter(key => /^desa\d+$/.test(key))
    .sort((a,b) => Number(a.replace('desa','')) - Number(b.replace('desa','')));
  const orderedKeys = fixedKeys.concat(villageKeys);
  // Kunci tak dikenal tetap dipertahankan di bagian akhir agar data tambahan tidak hilang.
  Object.keys(input).filter(key => !orderedKeys.includes(key))
    .sort((a,b) => a.localeCompare(b, 'id'))
    .forEach(key => orderedKeys.push(key));

  // Satu baris per kunci, urut konsisten. Menulis ulang tabel mencegah baris lama
  // tertinggal atau bertambah setiap kali pengguna memperbarui Data KUA.
  const seen = new Set();
  const entries = orderedKeys
    .filter(key => !seen.has(key) && seen.add(key))
    .map(key => [key, input[key]]);

  sh.clearContents();
  sh.getRange(1,1,1,2).setValues([['Kunci','Nilai']]);
  if (entries.length) sh.getRange(2,1,entries.length,2).setValues(entries);
  sh.getRange(1,1,1,2).setFontWeight('bold').setBackground('#17365D').setFontColor('#FFFFFF');
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1,2);

  return {
    success:true,
    message:'Data KUA berhasil diperbarui. Data ditulis ulang dengan urutan rapi tanpa menambah baris duplikat.',
    totalKunci:entries.length
  };
}

function getReportPreview(config) {
  if (!config || !config.start || !config.end) throw new Error('Rentang tanggal laporan belum lengkap.');
  const start = new Date(config.start + 'T00:00:00');
  const end = new Date(config.end + 'T23:59:59');
  if (isNaN(start.getTime()) || isNaN(end.getTime()) || start > end) throw new Error('Rentang tanggal tidak valid.');
  const ss = getSpreadsheet_();
  const sh = ss.getSheetByName('MASTER DATA');
  if (!sh || sh.getLastRow() < 2) return {headers:MASTER_HEADERS,rows:[]};
  const values = sh.getDataRange().getValues();
  const display = sh.getDataRange().getDisplayValues();
  const headers = display[0];
  const dateIndex = headers.findIndex(h => normalizeHeader_(h) === normalizeHeader_('Tanggal Akad'));
  if (dateIndex < 0) throw new Error('Kolom Tanggal Akad tidak ditemukan di MASTER DATA.');
  const rows=[];
  for (let i=1;i<values.length;i++) {
    const raw=values[i][dateIndex];
    // parseKanakaDate_ membaca teks dd-mm-yyyy dengan benar (new Date() membacanya sebagai bulan-hari).
    const parsed=parseKanakaDate_(raw);
    const d = parsed ? new Date(parsed.getFullYear(),parsed.getMonth(),parsed.getDate()) : null;
    if (d && d >= new Date(start.getFullYear(),start.getMonth(),start.getDate()) && d <= new Date(end.getFullYear(),end.getMonth(),end.getDate())) rows.push(display[i]);
  }
  return {headers:headers,rows:rows};
}

// ---------- L4 Bedol (Laporan Peristiwa PNBP Perkawinan atau Rujuk) ----------
// Aturan (sesuai contoh cetak resmi): satu baris per PASANGAN yang akadnya di luar KUA/bedol,
// diurutkan menurut tanggal nikah, "Jumlah Nikah" selalu 1 per baris, tanpa baris total,
// desa tanpa akad tidak ditampilkan, "Penyetor" = nama istri.
const L4_TARIF_SETOR = 600000;
const BULAN_ID_ = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];

function isoToDate_(s) { const p = String(s).split('-').map(Number); return new Date(p[0], p[1] - 1, p[2]); }
function pad2_(n) { return (n < 10 ? '0' : '') + n; }
function fmtDMY_(d) { return d ? pad2_(d.getDate()) + '-' + pad2_(d.getMonth() + 1) + '-' + d.getFullYear() : ''; }
function fmtIndo_(d) { return d.getDate() + ' ' + BULAN_ID_[d.getMonth()] + ' ' + d.getFullYear(); }

function getL4Report(config) {
  if (!config || !config.start || !config.end || !config.issued) throw new Error('Rentang tanggal dan tanggal laporan belum lengkap.');
  const start = isoToDate_(config.start), end = isoToDate_(config.end), issued = isoToDate_(config.issued);
  if (isNaN(start.getTime()) || isNaN(end.getTime()) || start > end) throw new Error('Rentang tanggal tidak valid.');

  // Judul periode dan teks rentang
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

  // Identitas dari Data KUA
  const kua = getDataKua();
  const kecamatan = String(kua.kuaKecamatan || '').replace(/^\s*(kantor urusan agama|kua)?\s*(kecamatan)?\s*/i, '').trim();

  const sh = getSpreadsheet_().getSheetByName('MASTER DATA');
  const base = {
    kecamatan: kecamatan.toUpperCase(), tempat: kecamatan, periode: periode, rentang: rentang,
    tertanggal: fmtIndo_(issued), kepala: String(kua.namaKepalaKua || ''), nip: String(kua.nipKepalaKua || ''),
    rows: [], peringatan: []
  };
  if (!sh || sh.getLastRow() < 2) return base;

  const values = sh.getDataRange().getValues();
  const h = values[0].map(normalizeHeader_);
  const ix = n => h.indexOf(normalizeHeader_(n));
  const cT = ix('Tanggal Akad'), cD = ix('Nama Desa / Kelurahan'), cI = ix('Nama Istri'), cDi = ix('Nikah Di'), cS = ix('TANGGAL SETOR');
  if ([cT, cD, cI, cDi].some(x => x < 0)) throw new Error('Kolom MASTER DATA untuk L4 tidak lengkap (Tanggal Akad, Nama Desa / Kelurahan, Nama Istri, Nikah Di).');
  const dayOnly = d => d ? new Date(d.getFullYear(), d.getMonth(), d.getDate()) : null;

  const list = [];
  values.slice(1).forEach((r, i) => {
    const di = String(r[cDi]).toUpperCase();
    if (!(di.includes('LUAR') || di.includes('BEDOL'))) return;
    const t = dayOnly(parseKanakaDate_(r[cT]));
    if (!t || t < start || t > end) return;
    list.push({
      idx: i, t: t, s: cS >= 0 ? dayOnly(parseKanakaDate_(r[cS])) : null, rawS: cS >= 0 ? String(r[cS]).trim() : '',
      desa: String(r[cD]).trim().toUpperCase(), istri: String(r[cI]).trim().toUpperCase()
    });
  });
  list.sort((a, b) => a.t - b.t || a.idx - b.idx);

  list.forEach((x, n) => {
    const label = 'Baris ' + (n + 1) + ' (' + (x.desa || '-') + ', ' + (x.istri || '-') + ')';
    if (!x.desa) base.peringatan.push(label + ': desa kosong.');
    if (!x.s) base.peringatan.push(label + ': tanggal setor kosong atau tidak terbaca.');
    else {
      const gap = Math.round((x.t - x.s) / 86400000);
      if (gap < 0 || gap > 120) base.peringatan.push(label + ': tanggal setor ' + fmtDMY_(x.s) + ' terhadap tanggal nikah ' + fmtDMY_(x.t) + ' janggal; kemungkinan hari dan bulan tertukar.');
    }
  });

  base.rows = list.map((x, n) => ({
    no: n + 1, desa: x.desa, jumlah: 1, tglSetor: x.s ? fmtDMY_(x.s) : x.rawS,
    jumlahSetor: L4_TARIF_SETOR, tglNikah: fmtDMY_(x.t), penyetor: x.istri, ket: ''
  }));
  return base;
}


/**
 * Menjadikan kolom nomor/identitas (NIK, nomor akta, nomor daftar, billing, register) berformat TEKS
 * sebelum data ditulis. Tanpa ini, Google Sheets mengubah teks 16 digit menjadi ANGKA dan
 * angka lebih dari 15 digit bisa kehilangan digit terakhirnya. Harus dipanggil SEBELUM setValues.
 */
function markIdentifierColumnsText_(sheet, headers, extraRows) {
  const rows = Math.max(1, sheet.getLastRow() + (extraRows || 0));
  const need = rows + 1;
  if (sheet.getMaxRows() < need) sheet.insertRowsAfter(sheet.getMaxRows(), need - sheet.getMaxRows());
  headers.forEach((h, i) => {
    const n = String(h == null ? '' : h).toLowerCase().replace(/[^a-z0-9]/g, '');
    if (/^nik(?!ah)/.test(n) || /(noakta|nomorakta|aktanikah|nodaftar|nomordaftar|billing|noregister|nomorregister)/.test(n)) {
      sheet.getRange(2, i + 1, rows, 1).setNumberFormat('@');
    }
  });
}

/**
 * CEK KESIAPAN DATA — jalankan dari editor Apps Script (pilih cekKesiapanData lalu Run),
 * lihat hasilnya di Execution log. Hanya membaca; tidak mengubah data apa pun.
 */
function cekKesiapanData() {
  const ss = getSpreadsheet_();
  const out = [];
  const warn = [];
  const nikBad = v => { const s = String(v == null ? '' : v).replace(/\D/g,''); return String(v||'').trim() !== '' && s.length !== 16; };

  out.push('== SHEET SUMBER ==');
  Object.entries(IMPORT_TYPES).forEach(([key, name]) => {
    const sh = ss.getSheetByName(name);
    const n = sh ? Math.max(0, sh.getLastRow() - 1) : 0;
    out.push(name + ': ' + n + ' baris' + (sh ? '' : ' (sheet belum ada)'));
  });

  out.push('');
  out.push('== MASTER DATA ==');
  const master = ss.getSheetByName('MASTER DATA');
  const peristiwa = ss.getSheetByName(IMPORT_TYPES.PERISTIWA);
  if (!master || master.getLastRow() < 2) {
    warn.push('MASTER DATA kosong. Impor LAPORAN PERISTIWA dahulu.');
  } else {
    const v = master.getDataRange().getValues();
    const h = v[0].map(normalizeHeader_);
    const col = name => h.indexOf(normalizeHeader_(name));
    const rows = [], rowNos = [];
    v.slice(1).forEach((r, i) => { if (r.some(x => String(x).trim() !== '')) { rows.push(r); rowNos.push(i + 2); } });
    out.push('Jumlah baris MASTER DATA: ' + rows.length);
    const nPer = peristiwa ? Math.max(0, peristiwa.getLastRow() - 1) : 0;
    out.push('Jumlah baris LAPORAN PERISTIWA: ' + nPer);
    if (rows.length !== nPer) warn.push('Jumlah baris MASTER DATA (' + rows.length + ') tidak sama dengan LAPORAN PERISTIWA (' + nPer + ').');

    const cAkta = col('NO AKTA NIKAH'), cTgl = col('Tanggal Akad'), cNikS = col('NIK Suami'), cNikI = col('NIK Istri');
    const cNamaS = col('Nama Suami'), cNamaI = col('Nama Istri'), cNikahDi = col('Nikah Di'), cBill = col('No Billing'), cDesa = col('Nama Desa / Kelurahan');
    const empty = idx => idx < 0 ? rows.length : rows.filter(r => String(r[idx]).trim() === '').length;
    [['NO AKTA NIKAH', cAkta], ['Tanggal Akad', cTgl], ['Nama Suami', cNamaS], ['Nama Istri', cNamaI],
     ['Nikah Di', cNikahDi], ['No Billing', cBill], ['Nama Desa / Kelurahan', cDesa]].forEach(([label, idx]) => {
      const e = empty(idx);
      out.push('Kosong - ' + label + ': ' + e);
      if (e > 0 && label !== 'No Billing') warn.push(e + ' baris MASTER DATA tanpa "' + label + '".');
    });
    const tglBad = cTgl < 0 ? 0 : rows.filter(r => String(r[cTgl]).trim() !== '' && !parseKanakaDate_(r[cTgl])).length;
    if (tglBad) warn.push(tglBad + ' baris dengan Tanggal Akad yang tidak terbaca.');
    const nikBadCount = rows.filter(r => (cNikS >= 0 && nikBad(r[cNikS])) || (cNikI >= 0 && nikBad(r[cNikI]))).length;
    if (nikBadCount) warn.push(nikBadCount + ' baris dengan NIK suami/istri yang bukan 16 digit (cek juga NIK yang berubah jadi notasi ilmiah).');
    if (cAkta >= 0) {
      const seen = {}, dup = [];
      rows.forEach((r, i) => { const k = cleanKey_(r[cAkta]); if (!k) return; (seen[k] = seen[k] || []).push(rowNos[i]); });
      Object.keys(seen).forEach(k => { if (seen[k].length > 1) dup.push('"' + k + '" di baris ' + seen[k].join(' dan ')); });
      if (dup.length) warn.push(dup.length + ' nomor akta nikah ganda: ' + dup.slice(0, 5).join('; ') + '. Cari barisnya langsung di MASTER DATA (bukan dengan Ctrl+F, karena angka panjang bisa tampil sebagai 3,5E+15).');
      const aktaAngka = rows.filter(r => typeof r[cAkta] === 'number').length;
      if (aktaAngka) warn.push(aktaAngka + ' nomor akta nikah tersimpan sebagai ANGKA, bukan teks. Angka lebih dari 15 digit bisa terpotong jadi nol; jadikan kolom berformat teks sebelum impor.');
    }
    if (cTgl >= 0) {
      const perBulan = {};
      rows.forEach(r => { const d = parseKanakaDate_(r[cTgl]); if (!d) return; const k = d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0'); perBulan[k] = (perBulan[k] || 0) + 1; });
      out.push('Peristiwa per bulan akad: ' + (Object.keys(perBulan).sort().map(k => k + ' = ' + perBulan[k]).join(', ') || '-'));
    }
    if (cNikahDi >= 0) {
      const luar = rows.filter(r => { const s = String(r[cNikahDi]).toUpperCase(); return s.includes('LUAR') || s.includes('BEDOL'); }).length;
      out.push('Akad Luar KUA/Bedol: ' + luar + ' | Di KUA: ' + (rows.length - luar));
      const nilai = {};
      rows.forEach(r => { const s = String(r[cNikahDi]).trim() || '(kosong)'; nilai[s] = (nilai[s] || 0) + 1; });
      out.push('Isi kolom "Nikah Di" (nilai = jumlah baris): ' + Object.keys(nilai).map(k => '"' + k + '" = ' + nilai[k]).join(', '));
      const sumberNikahDi = ss.getSheetByName(IMPORT_TYPES.PERISTIWA);
      if (sumberNikahDi && sumberNikahDi.getLastRow() > 1) {
        const sh0 = sumberNikahDi.getRange(1, 1, 1, sumberNikahDi.getLastColumn()).getDisplayValues()[0].map(normalizeHeader_);
        const ni = sh0.indexOf(normalizeHeader_('Nikah Di'));
        out.push('Kolom "Nikah Di" di LAPORAN PERISTIWA: ' + (ni >= 0 ? 'ada' : 'TIDAK ADA (nilai berasal dari sumber lain)'));
      }
    }
    if (cNikahDi >= 0) {
      const aneh = rows.filter(r => { const s = String(r[cNikahDi]).toUpperCase(); return s && !s.includes('KUA') && !s.includes('LUAR') && !s.includes('BEDOL'); }).length;
      if (aneh) warn.push(aneh + ' baris "Nikah Di" bernilai selain KUA/Luar/Bedol; hitungan Di KUA vs Luar KUA di dasbor bisa meleset.');
    }
  }

  out.push('');
  out.push('== DATA CERAI ==');
  const cerai = ss.getSheetByName('INPUT CERAI');
  if (!cerai || cerai.getLastRow() < 2) {
    out.push('Belum ada data cerai.');
  } else {
    ensureCeraiSheet_();
    const v = cerai.getDataRange().getValues();
    const h = v[0].map(normalizeHeader_);
    const col = name => h.indexOf(normalizeHeader_(name));
    const rows = [], rowNos = [];
    v.slice(1).forEach((r, i) => { if (r.some(x => String(x).trim() !== '')) { rows.push(r); rowNos.push(i + 2); } });
    const digitCount = x => String(x == null ? '' : x).replace(/\D/g,'').length;
    const cJenis = col('Jenis Cerai'), cNo = col('Nomor Perkara'), cPut = col('Tanggal Putusan'), cAk = col('Tanggal Akta Cerai');
    const cNikS = col('NIK Suami'), cNikI = col('NIK Istri');
    out.push('Jumlah perkara: ' + rows.length);
    out.push('Cerai Talak: ' + rows.filter(r => String(r[cJenis]).toLowerCase().includes('talak')).length +
      ' | Cerai Gugat: ' + rows.filter(r => String(r[cJenis]).toLowerCase().includes('gugat')).length);
    const tanpaAk = rows.filter(r => !parseKanakaDate_(r[cAk])).length;
    const tanpaSemua = rows.filter(r => !parseKanakaDate_(r[cAk]) && !parseKanakaDate_(r[cPut])).length;
    out.push('Tanpa Tanggal Akta Cerai: ' + tanpaAk + ' | Tanpa tanggal sama sekali: ' + tanpaSemua);
    const withNo = rows.map((r, i) => ({r: r, no: rowNos[i]}));
    if (tanpaSemua) {
      const daftar = withNo.filter(x => !parseKanakaDate_(x.r[cAk]) && !parseKanakaDate_(x.r[cPut])).map(x => 'baris ' + x.no + ' (' + x.r[cNo] + ')');
      warn.push(tanpaSemua + ' perkara cerai tanpa tanggal akta cerai dan tanpa tanggal putusan: ' + daftar.join('; ') + '. Lengkapi lewat tombol Edit.');
    }
    const nikBadRows = withNo.filter(x => nikBad(x.r[cNikS]) || nikBad(x.r[cNikI]));
    if (nikBadRows.length) warn.push(nikBadRows.length + ' perkara cerai dengan NIK bukan 16 digit: ' +
      nikBadRows.map(x => 'baris ' + x.no + ' (' + x.r[cNo] + '; digit suami ' + digitCount(x.r[cNikS]) + ', istri ' + digitCount(x.r[cNikI]) + ')').join('; ') + '.');
    const seen = {}, dup = [];
    rows.forEach(r => { const k = String(r[cNo]).trim().toLowerCase(); if (!k) return; if (seen[k]) dup.push(r[cNo]); seen[k] = true; });
    if (dup.length) warn.push(dup.length + ' nomor perkara cerai ganda.');
  }

  out.push('');
  out.push(warn.length ? '== PERLU DIPERIKSA (' + warn.length + ') ==' : '== SEMUA PEMERIKSAAN LULUS ==');
  warn.forEach((w, i) => out.push((i + 1) + '. ' + w));
  const text = out.join('\n');
  Logger.log(text);
  return {ok: warn.length === 0, peringatan: warn, laporan: text};
}

/**
 * CEK L4 vs MASTER DATA — jalankan dari editor Apps Script (pilih cekL4VsMaster lalu Run),
 * lihat hasilnya di Execution log. Hanya membaca; tidak mengubah data apa pun.
 * Mencocokkan daftar akad luar KUA/bedol di sheet L4 (dari SIMKAH) dengan MASTER DATA:
 * jumlah per desa dan pasangan (nama suami / istri).
 */
function cekL4VsMaster() {
  const ss = getSpreadsheet_();
  const l4 = ss.getSheetByName('L4'), master = ss.getSheetByName('MASTER DATA');
  const out = [];
  const selesai = () => { const t = out.join('\n'); Logger.log(t); return {laporan: t}; };
  if (!l4 || l4.getLastRow() < 2 || !master || master.getLastRow() < 2) { out.push('Sheet L4 atau MASTER DATA masih kosong.'); return selesai(); }

  const norm = s => String(s == null ? '' : s).toUpperCase().replace(/[^A-Z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim();
  const lv = l4.getDataRange().getDisplayValues();
  const lh = lv[0].map(x => String(normalizeHeader_(x)).toLowerCase());
  const lDesa = lh.findIndex(x => x.includes('desa')), lPeny = lh.findIndex(x => x.includes('penyetor'));
  const lJum = lh.findIndex(x => x.includes('jumlah') && x.includes('nikah'));
  if (lDesa < 0 || lPeny < 0) { out.push('Kolom Desa/Kelurahan atau Penyetor tidak ditemukan di sheet L4. Header terbaca: ' + lv[0].join(' | ')); return selesai(); }

  const l4Rows = [];
  let jumlahNaif = 0;
  lv.slice(1).forEach((r, i) => {
    const peny = String(r[lPeny]).trim();
    if (lJum >= 0) jumlahNaif += Number(String(r[lJum]).replace(/\D/g, '')) || 0;
    if (!peny) return;
    l4Rows.push({baris: i + 2, desa: norm(r[lDesa]), key: peny.split('/').map(norm).join('|')});
  });

  const mv = master.getDataRange().getValues();
  const mh = mv[0].map(normalizeHeader_);
  const mc = name => mh.indexOf(normalizeHeader_(name));
  const cDesa = mc('Nama Desa / Kelurahan'), cDi = mc('Nikah Di'), cS = mc('Nama Suami'), cI = mc('Nama Istri');
  if (cDesa < 0 || cDi < 0 || cS < 0 || cI < 0) { out.push('Kolom MASTER DATA yang dibutuhkan tidak lengkap.'); return selesai(); }
  const mRows = [];
  mv.slice(1).forEach((r, i) => {
    const di = String(r[cDi]).toUpperCase();
    if (!(di.includes('LUAR') || di.includes('BEDOL'))) return;
    mRows.push({baris: i + 2, desa: norm(r[cDesa]), key: norm(r[cS]) + '|' + norm(r[cI])});
  });

  out.push('== L4 vs MASTER DATA ==');
  out.push('Pasangan di L4 (baris berisi penyetor): ' + l4Rows.length);
  out.push('Akad Luar KUA/Bedol di MASTER DATA: ' + mRows.length);
  if (lJum >= 0) out.push('Kolom "Jumlah Nikah" L4 bila dijumlahkan biasa: ' + jumlahNaif + ' (angka yang benar: ' + l4Rows.length + ')');

  const hitung = list => { const o = {}; list.forEach(x => o[x.desa] = (o[x.desa] || 0) + 1); return o; };
  const cL = hitung(l4Rows), cM = hitung(mRows);
  const semuaDesa = Object.keys(Object.assign({}, cL, cM)).sort();
  const bedaDesa = semuaDesa.filter(d => (cL[d] || 0) !== (cM[d] || 0));
  out.push('');
  out.push(bedaDesa.length ? 'Desa dengan jumlah berbeda (L4 / MASTER DATA):' : 'Jumlah pasangan per desa SAMA di L4 dan MASTER DATA.');
  bedaDesa.forEach(d => out.push('- ' + d + ': ' + (cL[d] || 0) + ' / ' + (cM[d] || 0)));

  const kunciM = {}; mRows.forEach(x => kunciM[x.key] = x);
  const kunciL = {}; l4Rows.forEach(x => kunciL[x.key] = x);
  const hanyaL4 = l4Rows.filter(x => !kunciM[x.key]);
  const hanyaMaster = mRows.filter(x => !kunciL[x.key]);
  out.push('');
  out.push(hanyaL4.length ? 'Ada di L4 tetapi tidak cocok di MASTER DATA (periksa ejaan nama/gelar):' : 'Semua pasangan L4 ditemukan di MASTER DATA.');
  hanyaL4.forEach(x => out.push('- L4 baris ' + x.baris + ' (' + x.desa + '): ' + x.key.replace('|', ' / ')));
  out.push(hanyaMaster.length ? 'Ada di MASTER DATA tetapi tidak cocok di L4:' : 'Semua akad luar KUA di MASTER DATA ditemukan di L4.');
  hanyaMaster.forEach(x => out.push('- MASTER DATA baris ' + x.baris + ' (' + x.desa + '): ' + x.key.replace('|', ' / ')));
  return selesai();
}


/** Kalender dashboard: akad nikah per tanggal pada bulan tertentu (dari MASTER DATA). */
function getMarriageCalendar(year, month) {
  year = Number(year); month = Number(month);
  const sh = getSpreadsheet_().getSheetByName('MASTER DATA');
  const out = {year: year, month: month, days: {}, total: 0};
  if (!sh || sh.getLastRow() < 2) return out;
  const values = sh.getDataRange().getDisplayValues();
  const h = values[0].map(x => normalizeHeader_(x));
  const ix = name => h.findIndex(x => x === normalizeHeader_(name));
  const iD = ix('Tanggal Akad'), iJ = ix('Jam Akad'), iW = ix('Nikah Di'), iS = ix('Nama Suami'), iI = ix('Nama Istri'), iV = ix('Nama Desa / Kelurahan');
  if (iD < 0) return out;
  values.slice(1).forEach(row => {
    const d = parseKanakaDate_(row[iD]);
    if (!d || d.getFullYear() !== year || d.getMonth() + 1 !== month) return;
    const where = String(iW >= 0 ? row[iW] : '').toUpperCase();
    const k = d.getDate();
    (out.days[k] = out.days[k] || []).push({suami: String(row[iS] || ''), istri: String(row[iI] || ''), jam: String(iJ >= 0 ? row[iJ] : ''), luar: /LUAR|BEDOL/.test(where), desa: String(iV >= 0 ? row[iV] : '')});
    out.total++;
  });
  Object.keys(out.days).forEach(k => out.days[k].sort((a, b) => a.jam < b.jam ? -1 : 1));
  return out;
}
