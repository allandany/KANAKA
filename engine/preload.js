const {contextBridge, ipcRenderer} = require('electron');
contextBridge.exposeInMainWorld('__kanakaBridge', {
  call: (fn, args) => ipcRenderer.invoke('gas', fn, args)
});
