const { contextBridge, ipcRenderer } = require('electron');
contextBridge.exposeInMainWorld('paker', {
  initialFile: () => ipcRenderer.invoke('initial-file'),
  onOpen: (cb) => ipcRenderer.on('open-file', (e, f) => cb(f)),
});
