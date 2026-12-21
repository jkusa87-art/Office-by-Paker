const { contextBridge, ipcRenderer } = require('electron');
contextBridge.exposeInMainWorld('paker', {
  initialFile: () => ipcRenderer.invoke('initial-file'),
  savePdf: (name, background) => ipcRenderer.invoke('save-pdf', name, background),
  printers: () => ipcRenderer.invoke('printers'),
  printerProps: (name) => ipcRenderer.invoke('printer-props', name),
  print: (options) => ipcRenderer.invoke('print', options),
  pdf: (options) => ipcRenderer.invoke('pdf', options),
  share: (file) => ipcRenderer.invoke('share', file),
  onOpen: (cb) => ipcRenderer.on('open-file', (e, f) => cb(f)),
});
