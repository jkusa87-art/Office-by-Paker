const { app, BrowserWindow, Menu, shell, ipcMain } = require('electron');
const path = require('path');
const fs = require('fs');

let win = null;
const OK_URL = /^(https?:|mailto:)/i;
const EXTS = /\.(docx|odt|txt|html?|md|xlsx|ods|csv|tsv|pptx|odp)$/i;

// Plik przekazany w wierszu poleceń (dwuklik, „Otwórz za pomocą”).
function fileFromArgs(argv) {
  return argv.slice(1).find((a) => !a.startsWith('-') && EXTS.test(a) && fs.existsSync(a)) || null;
}
const readFile = (p) => ({ name: path.basename(p), data: new Uint8Array(fs.readFileSync(p)) });

function createWindow() {
  win = new BrowserWindow({
    width: 1280, height: 820, minWidth: 800, minHeight: 560, backgroundColor: '#edf2f7',
    title: 'Office by Paker', icon: path.join(__dirname, 'icon.png'),
    webPreferences: { preload: path.join(__dirname, 'preload.js'), contextIsolation: true, nodeIntegration: false, sandbox: true },
  });
  win.loadFile(path.join(__dirname, 'app', 'index.html'));
  win.webContents.setWindowOpenHandler(({ url }) => { if (OK_URL.test(url)) shell.openExternal(url); return { action: 'deny' }; });
  win.webContents.on('will-navigate', (e, url) => { if (!url.startsWith('file:')) { e.preventDefault(); if (OK_URL.test(url)) shell.openExternal(url); } });
}

Menu.setApplicationMenu(null);
if (!app.requestSingleInstanceLock()) app.quit();
else {
  const initial = fileFromArgs(process.argv);
  ipcMain.handle('initial-file', () => (initial ? readFile(initial) : null));
  app.on('second-instance', (e, argv) => {
    if (win) { if (win.isMinimized()) win.restore(); win.focus(); }
    const f = fileFromArgs(argv);
    if (f && win) win.webContents.send('open-file', readFile(f));
  });
  app.whenReady().then(createWindow);
  app.on('window-all-closed', () => app.quit());
}
