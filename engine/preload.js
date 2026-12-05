const {contextBridge, ipcRenderer} = require('electron');
contextBridge.exposeInMainWorld('__kanakaBridge', {
  call: (fn, args) => ipcRenderer.invoke('gas', fn, args),
  preview: html => ipcRenderer.invoke('preview', html),
  simkahOpen: () => ipcRenderer.invoke('simkah:open'),
  simkahDownload: (items, opts) => ipcRenderer.invoke('simkah:download', items, opts)
});
