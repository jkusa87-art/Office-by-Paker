const { contextBridge, ipcRenderer } = require('electron');
let saveBeforeClose;
ipcRenderer.on('save-before-close', async (_event, discard) => {
  let saved = false;
  try { saved = await saveBeforeClose?.(discard) === true; }
  finally { ipcRenderer.send('close-save-result', saved); }
});
contextBridge.exposeInMainWorld('paker', {
  setLang: (lang) => ipcRenderer.send('lang', lang),
  onSaveBeforeClose: (callback) => { saveBeforeClose = callback; },
  saveDocument: (name, data, session, reuse) => ipcRenderer.invoke('save-document', name, data, session, reuse),
  initialFile: () => ipcRenderer.invoke('initial-file'),
  savePdf: (name, background) => ipcRenderer.invoke('save-pdf', name, background),
  printers: () => ipcRenderer.invoke('printers'),
  printerProps: (name) => ipcRenderer.invoke('printer-props', name),
  print: (options) => ipcRenderer.invoke('print', options),
  pdf: (options) => ipcRenderer.invoke('pdf', options),
  share: (file) => ipcRenderer.invoke('share', file),
  onOpen: (cb) => ipcRenderer.on('open-file', (e, f) => cb(f)),
});
