const { app, BrowserWindow, Menu, shell, ipcMain, dialog } = require('electron');
const path = require('path');
const fs = require('fs');

let win = null;
const OK_URL = /^(https?:|mailto:)/i;
const EXTS = /\.(docx|docm|dotx|odt|txt|html?|md|xlsx|xlsm|xltx|ods|csv|tsv|pptx|pptm|potx|ppsx|odp)$/i;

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
  // Polska pisownia (słowniki pobiera Chromium przy pierwszym użyciu; na Windows działa też systemowa).
  try { win.webContents.session.setSpellCheckerLanguages(['pl', 'en-US']); } catch { /* brak słownika */ }
  win.webContents.on('context-menu', (_e, params) => {
    const items = [];
    for (const w of params.dictionarySuggestions || []) items.push({ label: w, click: () => win.webContents.replaceMisspelling(w) });
    if (params.misspelledWord) {
      if (!items.length) items.push({ label: '(brak podpowiedzi)', enabled: false });
      items.push({ label: `Dodaj „${params.misspelledWord}” do słownika`, click: () => win.webContents.session.addWordToSpellCheckerDictionary(params.misspelledWord) }, { type: 'separator' });
    }
    if (params.isEditable) items.push({ role: 'cut', label: 'Wytnij' }, { role: 'copy', label: 'Kopiuj' }, { role: 'paste', label: 'Wklej' }, { role: 'selectAll', label: 'Zaznacz wszystko' });
    else if (params.selectionText) items.push({ role: 'copy', label: 'Kopiuj' });
    if (items.length) Menu.buildFromTemplate(items).popup({ window: win });
  });
  win.loadFile(path.join(__dirname, 'app', 'index.html'));
  // Strona ostrzega o niezapisanych zmianach (beforeunload); w Electronie bez tej obsługi okno w ogóle się nie zamyka.
  win.webContents.on('will-prevent-unload', (e) => {
    const r = dialog.showMessageBoxSync(win, { type: 'question', buttons: ['Zamknij bez zapisywania', 'Wróć do pliku'], defaultId: 1, cancelId: 1, title: 'Office by Paker', message: 'Masz niezapisane zmiany.', detail: 'Jeśli zamkniesz program teraz, zmiany zostaną utracone.' });
    if (r === 0) e.preventDefault();
  });
  win.webContents.setWindowOpenHandler(({ url }) => { if (OK_URL.test(url)) shell.openExternal(url); return { action: 'deny' }; });
  win.webContents.on('will-navigate', (e, url) => { if (!url.startsWith('file:')) { e.preventDefault(); if (OK_URL.test(url)) shell.openExternal(url); } });
}

Menu.setApplicationMenu(null);
if (!app.requestSingleInstanceLock()) app.quit();
else {
  const initial = fileFromArgs(process.argv);
  ipcMain.handle('initial-file', () => (initial ? readFile(initial) : null));
  ipcMain.handle('save-pdf', async (e, name) => {
    const safe = String(name || 'dokument.pdf').replace(/[^\w.\- ąćęłńóśźżĄĆĘŁŃÓŚŹŻ]+/g, '_');
    const r = await dialog.showSaveDialog(win, { defaultPath: path.join(app.getPath('documents'), safe.endsWith('.pdf') ? safe : safe + '.pdf'), filters: [{ name: 'PDF', extensions: ['pdf'] }] });
    if (r.canceled || !r.filePath) return false;
    const data = await win.webContents.printToPDF({ printBackground: true, preferCSSPageSize: true });
    fs.writeFileSync(r.filePath, data);
    return true;
  });
  app.on('second-instance', (e, argv) => {
    if (win) { if (win.isMinimized()) win.restore(); win.focus(); }
    const f = fileFromArgs(argv);
    if (f && win) win.webContents.send('open-file', readFile(f));
  });
  app.whenReady().then(createWindow);
  app.on('window-all-closed', () => app.quit());
}
