// KANAKA Desktop: menjalankan kode KANAKA di dalam aplikasi, data disimpan di komputer pengguna.
const {app, BrowserWindow, Menu, protocol, ipcMain, dialog, shell, net, session} = require('electron');
const path = require('path');
const fs = require('fs');
const {pathToFileURL} = require('url');
const os = require('os');
const {loadGas} = require('./engine/loader');

protocol.registerSchemesAsPrivileged([{scheme: 'kanaka', privileges: {standard: true, secure: true, supportFetchAPI: true, corsEnabled: true}}]);
if (!app.requestSingleInstanceLock()) app.quit();

const dataDir = () => path.join(app.getPath('userData'), 'data');
let engine, win;

const VENDOR_FILES = {
  'xlsx.full.min.js': () => require.resolve('xlsx/dist/xlsx.full.min.js'),
  'pdf.min.js': () => path.join(path.dirname(require.resolve('pdfjs-dist/package.json')), 'build', 'pdf.min.js'),
  'pdf.worker.min.js': () => path.join(path.dirname(require.resolve('pdfjs-dist/package.json')), 'build', 'pdf.worker.min.js')
};

function startEngine() { engine = loadGas(path.join(__dirname, 'gas'), dataDir()); }

function createWindow() {
  win = new BrowserWindow({
    width: 1440, height: 900, minWidth: 1000, minHeight: 640, title: 'KANAKA',
    icon: path.join(__dirname, 'build', 'icon.png'), backgroundColor: '#F4F7FC',
    webPreferences: {preload: path.join(__dirname, 'engine', 'preload.js'), contextIsolation: true, nodeIntegration: false, sandbox: true}
  });
  win.loadURL('kanaka://app/index.html');
  win.webContents.setWindowOpenHandler(({url}) => {
    if (!url || url === 'about:blank') return {action: 'allow', overrideBrowserWindowOptions: {autoHideMenuBar: true, width: 1100, height: 800}};
    if (/^https?:/i.test(url)) shell.openExternal(url);
    return {action: 'deny'};
  });
  win.webContents.on('will-navigate', (e, url) => { if (!url.startsWith('kanaka://')) { e.preventDefault(); if (/^https?:/i.test(url)) shell.openExternal(url); } });
}

function menu() {
  Menu.setApplicationMenu(Menu.buildFromTemplate([
    {label: 'Berkas', submenu: [
      {label: 'Cadangkan data...', click: backup}, {label: 'Pulihkan data dari cadangan...', click: restore},
      {label: 'Buka folder data', click: () => shell.openPath(dataDir())}, {type: 'separator'},
      {label: 'Cek pembaruan', click: () => checkUpdate(true)}, {type: 'separator'}, {role: 'quit', label: 'Keluar'}]},
    {label: 'Tampilan', submenu: [
      {label: 'Muat ulang', accelerator: 'F5', click: () => win && win.webContents.reload()},
      {label: 'Layar penuh', accelerator: 'F11', click: () => win && win.setFullScreen(!win.isFullScreen())},
      {role: 'zoomIn', label: 'Perbesar'}, {role: 'zoomOut', label: 'Perkecil'}, {role: 'resetZoom', label: 'Ukuran normal'}]},
    {label: 'Bantuan', submenu: [{label: 'Tentang KANAKA v' + app.getVersion(), click: () => dialog.showMessageBox({type: 'info', message: 'KANAKA v' + app.getVersion(), detail: 'Aplikasi pelaporan KUA.\nData tersimpan di komputer ini:\n' + dataDir()})}]}
  ]));
}

async function backup() {
  engine.store.flush();
  const name = 'cadangan-kanaka-' + new Date().toISOString().slice(0, 10) + '.json';
  const r = await dialog.showSaveDialog(win, {defaultPath: name, filters: [{name: 'Cadangan KANAKA', extensions: ['json']}]});
  if (r.canceled || !r.filePath) return;
  fs.copyFileSync(path.join(dataDir(), 'kanaka-data.json'), r.filePath);
  dialog.showMessageBox(win, {type: 'info', message: 'Cadangan tersimpan.', detail: r.filePath});
}
async function restore() {
  const r = await dialog.showOpenDialog(win, {properties: ['openFile'], filters: [{name: 'Cadangan KANAKA', extensions: ['json']}]});
  if (r.canceled || !r.filePaths[0]) return;
  try {
    const j = JSON.parse(fs.readFileSync(r.filePaths[0], 'utf8'));
    if (!j || !Array.isArray(j.sheets)) throw new Error('Bukan berkas cadangan KANAKA.');
  } catch (e) { dialog.showErrorBox('Berkas tidak valid', e.message); return; }
  const ok = await dialog.showMessageBox(win, {type: 'warning', buttons: ['Pulihkan', 'Batal'], defaultId: 1, cancelId: 1, message: 'Data sekarang akan diganti dengan isi cadangan.', detail: 'Salinan data sekarang disimpan dulu di folder cadangan.'});
  if (ok.response !== 0) return;
  engine.store.flush();
  const cur = path.join(dataDir(), 'kanaka-data.json');
  if (fs.existsSync(cur)) fs.copyFileSync(cur, path.join(dataDir(), 'sebelum-pulih-' + Date.now() + '.json'));
  fs.copyFileSync(r.filePaths[0], cur);
  app.relaunch(); app.exit(0);
}

// ---- pembaruan otomatis (berkas pembaruan dihosting di Cloudflare Pages) ----
let updater = null;
function setupUpdater() {
  if (!app.isPackaged) return;
  try {
    updater = require('electron-updater').autoUpdater;
    updater.autoDownload = true; updater.autoInstallOnAppQuit = true;
    updater.on('update-downloaded', info => {
      dialog.showMessageBox(win, {type: 'info', buttons: ['Mulai ulang sekarang', 'Nanti'], defaultId: 0, message: 'Versi baru KANAKA ' + info.version + ' siap dipasang.', detail: 'Data Anda aman dan tidak berubah.'}).then(r => { if (r.response === 0) updater.quitAndInstall(); });
    });
    updater.on('error', () => {});
    checkUpdate(false); setInterval(() => checkUpdate(false), 4 * 3600 * 1000);
  } catch (e) { /* tanpa pembaruan */ }
}
function checkUpdate(manual) {
  if (!updater) { if (manual) dialog.showMessageBox(win, {type: 'info', message: 'Pembaruan hanya tersedia pada aplikasi yang sudah terpasang.'}); return; }
  updater.checkForUpdates().then(r => { if (manual && (!r || !r.updateInfo || r.updateInfo.version === app.getVersion())) dialog.showMessageBox(win, {type: 'info', message: 'KANAKA sudah versi terbaru (' + app.getVersion() + ').'}); })
    .catch(() => { if (manual) dialog.showMessageBox(win, {type: 'warning', message: 'Tidak bisa memeriksa pembaruan.', detail: 'Periksa koneksi internet.'}); });
}

app.on('second-instance', () => { if (win) { if (win.isMinimized()) win.restore(); win.focus(); } });
app.whenReady().then(() => {
  startEngine();
  protocol.handle('kanaka', req => {
    const u = new URL(req.url);
    if (u.pathname === '/' || u.pathname === '/index.html') return new Response(engine.page(), {headers: {'content-type': 'text/html; charset=utf-8'}});
    const m = u.pathname.match(/^\/vendor\/([A-Za-z0-9._-]+)$/);
    if (m && VENDOR_FILES[m[1]]) return net.fetch(pathToFileURL(VENDOR_FILES[m[1]]()).toString());
    return new Response('Tidak ditemukan', {status: 404});
  });
  ipcMain.handle('gas', (e, fn, args) => {
    try { return {ok: true, r: engine.call(String(fn), Array.isArray(args) ? args : [])}; }
    catch (err) { return {ok: false, e: String(err && err.message || err)}; }
  });
  ipcMain.handle('preview', async (e, html) => {
    let hidden = null;
    try {
      const tmp = path.join(os.tmpdir(), 'kanaka-cetak'); fs.mkdirSync(tmp, {recursive: true});
      const stamp = Date.now();
      const htmlFile = path.join(tmp, 'laporan-' + stamp + '.html'), pdfFile = path.join(tmp, 'laporan-' + stamp + '.pdf');
      fs.writeFileSync(htmlFile, String(html), 'utf8');
      hidden = new BrowserWindow({show: false, webPreferences: {sandbox: true, javascript: true}});
      await hidden.loadFile(htmlFile);
      await new Promise(r => setTimeout(r, 400));
      const pdf = await hidden.webContents.printToPDF({preferCSSPageSize: true, printBackground: true});
      fs.writeFileSync(pdfFile, pdf);
      hidden.destroy(); hidden = null;
      const v = new BrowserWindow({width: 1100, height: 850, title: 'Pratinjau cetak KANAKA', autoHideMenuBar: true, parent: win, webPreferences: {plugins: true, sandbox: true}});
      v.loadURL(pathToFileURL(pdfFile).toString());
      return {ok: true};
    } catch (err) { if (hidden) try { hidden.destroy(); } catch (x) {} return {ok: false, e: String(err && err.message || err)}; }
  });
  let simkahWin = null;
  ipcMain.handle('simkah:open', () => {
    if (simkahWin && !simkahWin.isDestroyed()) { simkahWin.focus(); return {ok: true}; }
    simkahWin = new BrowserWindow({width: 1200, height: 850, title: 'SIMKAH - login di sini, lalu kembali ke KANAKA', autoHideMenuBar: true, webPreferences: {partition: 'persist:simkah', sandbox: true}});
    simkahWin.loadURL('https://simkah4.kemenag.go.id/');
    return {ok: true};
  });
  ipcMain.handle('simkah:download', async (e, items, opts) => {
    const {stampPdf} = require('./engine/stamp');
    opts = opts || {};
    const base = String(opts.base || '');
    if (!/^https:\/\/simkah4\.kemenag\.go\.id\/.+no_daftar=$/.test(base)) return {ok: false, e: 'Tautan unduh SIMKAH belum benar. Isi dengan tautan satu surat tugas sampai "no_daftar=".'};
    const pick = await dialog.showOpenDialog(win, {title: 'Pilih folder untuk menyimpan surat tugas', properties: ['openDirectory', 'createDirectory']});
    if (pick.canceled || !pick.filePaths[0]) return {ok: false, e: 'Dibatalkan.'};
    const dir = pick.filePaths[0];
    const ses = session.fromPartition('persist:simkah');
    const out = [], parts = [];
    for (const it of items) {
      const res = {label: it.label, ok: false};
      try {
        if (!it.noDaftar) throw new Error('No Pendaftaran kosong di MASTER DATA');
        const r = await ses.fetch(base + encodeURIComponent(it.noDaftar), {credentials: 'include'});
        const buf = Buffer.from(await r.arrayBuffer());
        if (buf.slice(0, 4).toString() !== '%PDF') throw new Error(r.status === 200 || (r.status >= 300 && r.status < 400) ? 'SIMKAH belum login atau tautan salah (bukan PDF)' : 'SIMKAH menjawab status ' + r.status);
        const outBuf = opts.text ? await stampPdf(buf, opts.text) : buf;
        parts.push(outBuf);
        res.ok = true;
      } catch (err) { res.e = String(err && err.message || err); }
      out.push(res);
    }
    if (!parts.length) return {ok: true, dir, results: out};
    const {PDFDocument} = require('pdf-lib');
    const merged = await PDFDocument.create();
    for (const b of parts) { const src = await PDFDocument.load(b); (await merged.copyPages(src, src.getPageIndices())).forEach(pg => merged.addPage(pg)); }
    const nama = String(opts.name || 'Surat Tugas Penghulu').replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim();
    let f = path.join(dir, nama + '.pdf'), n = 2;
    while (fs.existsSync(f)) f = path.join(dir, nama + ' (' + (n++) + ').pdf');
    fs.writeFileSync(f, Buffer.from(await merged.save()));
    shell.showItemInFolder(f);
    return {ok: true, dir, file: f, results: out};
  });
  menu(); createWindow(); setupUpdater();
});
app.on('before-quit', () => { try { engine && engine.store.flush(); } catch (e) {} });
app.on('window-all-closed', () => app.quit());
