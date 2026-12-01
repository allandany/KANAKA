// KANAKA Desktop: menjalankan kode KANAKA di dalam aplikasi, data disimpan di komputer pengguna.
const {app, BrowserWindow, Menu, protocol, ipcMain, dialog, shell, net} = require('electron');
const path = require('path');
const fs = require('fs');
const {pathToFileURL} = require('url');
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
  menu(); createWindow(); setupUpdater();
});
app.on('before-quit', () => { try { engine && engine.store.flush(); } catch (e) {} });
app.on('window-all-closed', () => app.quit());
