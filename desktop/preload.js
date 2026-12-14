const { contextBridge, ipcRenderer } = require('electron');
contextBridge.exposeInMainWorld('paker', {
  initialFile: () => ipcRenderer.invoke('initial-file'),
  savePdf: (name) => ipcRenderer.invoke('save-pdf', name),
  onOpen: (cb) => ipcRenderer.on('open-file', (e, f) => cb(f)),
});
