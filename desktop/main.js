const { app, BrowserWindow, Menu, shell, ipcMain, dialog } = require('electron');
require('./starsze.js'); // Electron 22 w wydaniu dla starszych Windows
const path = require('path');
const fs = require('fs');
const { execFile, spawn } = require('child_process');

let win = null;
let openReady = false;
const pendingOpen = [];
// Okna i menu systemowe: brak podpowiedzi, dodaj do słownika, wytnij, kopiuj, wklej, zaznacz wszystko, pytanie o zapis, zapisz, nie zapisuj, anuluj.
const TEXTS = {
  pl: ['(brak podpowiedzi)', 'Dodaj „{0}” do słownika', 'Wytnij', 'Kopiuj', 'Wklej', 'Zaznacz wszystko', 'Czy zapisać zmiany przed zamknięciem?', 'Zapisz', 'Nie zapisuj', 'Anuluj'],
  en: ['(no suggestions)', 'Add “{0}” to dictionary', 'Cut', 'Copy', 'Paste', 'Select all', 'Save changes before closing?', 'Save', 'Don’t save', 'Cancel'],
  de: ['(keine Vorschläge)', '„{0}“ zum Wörterbuch hinzufügen', 'Ausschneiden', 'Kopieren', 'Einfügen', 'Alles markieren', 'Änderungen vor dem Schließen speichern?', 'Speichern', 'Nicht speichern', 'Abbrechen'],
  fr: ['(aucune suggestion)', 'Ajouter « {0} » au dictionnaire', 'Couper', 'Copier', 'Coller', 'Tout sélectionner', 'Enregistrer les modifications avant de fermer ?', 'Enregistrer', 'Ne pas enregistrer', 'Annuler'],
  es: ['(sin sugerencias)', 'Añadir «{0}» al diccionario', 'Cortar', 'Copiar', 'Pegar', 'Seleccionar todo', '¿Guardar los cambios antes de cerrar?', 'Guardar', 'No guardar', 'Cancelar'],
  it: ['(nessun suggerimento)', 'Aggiungi «{0}» al dizionario', 'Taglia', 'Copia', 'Incolla', 'Seleziona tutto', 'Salvare le modifiche prima di chiudere?', 'Salva', 'Non salvare', 'Annulla'],
  pt: ['(sem sugestões)', 'Adicionar «{0}» ao dicionário', 'Cortar', 'Copiar', 'Colar', 'Selecionar tudo', 'Guardar as alterações antes de fechar?', 'Guardar', 'Não guardar', 'Cancelar'],
  nl: ['(geen suggesties)', '‘{0}’ aan woordenboek toevoegen', 'Knippen', 'Kopiëren', 'Plakken', 'Alles selecteren', 'Wijzigingen opslaan voor het sluiten?', 'Opslaan', 'Niet opslaan', 'Annuleren'],
  cs: ['(žádné návrhy)', 'Přidat „{0}“ do slovníku', 'Vyjmout', 'Kopírovat', 'Vložit', 'Vybrat vše', 'Uložit změny před zavřením?', 'Uložit', 'Neukládat', 'Zrušit'],
  sk: ['(žiadne návrhy)', 'Pridať „{0}“ do slovníka', 'Vystrihnúť', 'Kopírovať', 'Vložiť', 'Vybrať všetko', 'Uložiť zmeny pred zatvorením?', 'Uložiť', 'Neukladať', 'Zrušiť'],
  uk: ['(немає підказок)', 'Додати «{0}» до словника', 'Вирізати', 'Копіювати', 'Вставити', 'Виділити все', 'Зберегти зміни перед закриттям?', 'Зберегти', 'Не зберігати', 'Скасувати'],
  ru: ['(нет подсказок)', 'Добавить «{0}» в словарь', 'Вырезать', 'Копировать', 'Вставить', 'Выделить всё', 'Сохранить изменения перед закрытием?', 'Сохранить', 'Не сохранять', 'Отмена'],
  tr: ['(öneri yok)', '“{0}” sözcüğünü sözlüğe ekle', 'Kes', 'Kopyala', 'Yapıştır', 'Tümünü seç', 'Kapatmadan önce değişiklikler kaydedilsin mi?', 'Kaydet', 'Kaydetme', 'İptal'],
  zh: ['（无建议）', '将“{0}”添加到词典', '剪切', '复制', '粘贴', '全选', '关闭前是否保存更改？', '保存', '不保存', '取消'],
};
let lang = 'pl';
const fromOffice=e=>!!win && e.sender===win.webContents;
ipcMain.on('lang', (e, value) => { if (fromOffice(e) && Object.prototype.hasOwnProperty.call(TEXTS, value)) lang = value; });
const OK_URL = /^(https?:|mailto:)/i;
const EXTS = /\.(docx|docm|dotx|dotm|odt|ott|txt|html?|md|xlsx|xlsm|xltx|xltm|ods|ots|csv|tsv|pptx|pptm|potx|ppsx|ppsm|odp|otp)$/i;

// Plik przekazany w wierszu poleceń (dwuklik, „Otwórz za pomocą”).
function filesFromArgs(argv) {
  return argv.slice(1).filter((a) => {
    if (typeof a !== 'string' || a.startsWith('-') || !EXTS.test(a)) return false;
    try { return fs.statSync(a).isFile(); } catch { return false; }
  });
}
const FILE_READ_ERROR = {
  pl:'Nie udało się otworzyć pliku:', en:'Could not open file:', de:'Datei konnte nicht geöffnet werden:', fr:'Impossible d’ouvrir le fichier :', es:'No se pudo abrir el archivo:', it:'Impossibile aprire il file:', pt:'Não foi possível abrir o ficheiro:', nl:'Kan bestand niet openen:', cs:'Soubor nelze otevřít:', sk:'Súbor sa nepodarilo otvoriť:', uk:'Не вдалося відкрити файл:', ru:'Не удалось открыть файл:', tr:'Dosya açılamadı:', zh:'无法打开文件：'
};
function readFile(p) {
  try {
    if(!fs.statSync(p).isFile())throw Error('Not a regular file');
    return { name: path.basename(p), data: new Uint8Array(fs.readFileSync(p)) };
  }
  catch { dialog.showErrorBox('Office by Paker', FILE_READ_ERROR[lang] + ' ' + path.basename(p)); return null; }
}
function flushOpen() {
  if (!openReady || !win || win.isDestroyed() || win.webContents.isDestroyed()) return;
  while (pendingOpen.length && openReady) {
    const file = readFile(pendingOpen.shift());
    if (file) win.webContents.send('open-file', file);
  }
}
function safeLeaf(name, fallback) {
  const clean = path.basename(String(name || fallback)).replace(/[\\/:*?"<>|\x00-\x1f]+/g, '_').replace(/[. ]+$/g, '');
  if (!clean || clean === '.' || clean === '..') return fallback;
  return process.platform === 'win32' && /^(?:con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\.|$)/i.test(clean) ? '_' + clean : clean;
}

/* Po aktualizacji: otwórz od razu ten sam moduł; treść czeka w szkicu (src/navigation.ts, pakerZapiszPrace). */
const reopenFile = () => path.join(app.getPath('userData'), 'wznow.json');
function reopenRoute() {
  if (pendingOpen.length) return ''; // plik otwarty dwuklikiem ma pierwszeństwo, a zapamiętana praca czeka w szkicu
  try {
    const saved = JSON.parse(fs.readFileSync(reopenFile(), 'utf8')); fs.unlinkSync(reopenFile());
    if (Date.now() - saved.at < 86400000 && /^\/(dokumenty|tabele|prezentacje)\b/.test(saved.route)) return saved.route;
  } catch { /* zwykłe uruchomienie */ }
  return '';
}
async function saveWork() {
  if (!win || win.isDestroyed()) return true;
  const route = await win.webContents.executeJavaScript('window.pakerZapiszPrace ? window.pakerZapiszPrace() : null');
  if (typeof route !== 'string') return false;
  win.webContents.session.flushStorageData();
  await win.webContents.session.cookies.flushStore();
  await new Promise((r) => setTimeout(r, 1000)); // Chromium zapisuje localStorage na dysk w osobnym procesie
  fs.writeFileSync(reopenFile(), JSON.stringify({ route: route.replace(/^#/, ''), at: Date.now() }));
  return true;
}

function createWindow() {
  win = new BrowserWindow({
    width: 1280, height: 820, minWidth: 800, minHeight: 560, backgroundColor: '#ffffff', // inny kolor okna trafia na marginesy wydruku i PDF
    title: 'Office by Paker', icon: path.join(__dirname, 'icon.png'),
    webPreferences: { preload: path.join(__dirname, 'preload.js'), contextIsolation: true, nodeIntegration: false, sandbox: true },
  });
  // Polska pisownia (słowniki pobiera Chromium przy pierwszym użyciu; na Windows działa też systemowa).
  try { win.webContents.session.setSpellCheckerLanguages(['pl', 'en-US']); } catch { /* brak słownika */ }
  win.webContents.on('context-menu', (_e, params) => {
    const items = [], t = TEXTS[lang];
    for (const w of params.dictionarySuggestions || []) items.push({ label: w, click: () => win.webContents.replaceMisspelling(w) });
    if (params.misspelledWord) {
      if (!items.length) items.push({ label: t[0], enabled: false });
      items.push({ label: t[1].replace('{0}', () => params.misspelledWord), click: () => win.webContents.session.addWordToSpellCheckerDictionary(params.misspelledWord) }, { type: 'separator' });
    }
    if (params.isEditable) items.push({ role: 'cut', label: t[2] }, { role: 'copy', label: t[3] }, { role: 'paste', label: t[4] }, { role: 'selectAll', label: t[5] });
    else if (params.selectionText) items.push({ role: 'copy', label: t[3] });
    if (items.length) Menu.buildFromTemplate(items).popup({ window: win });
  });
  win.loadFile(path.join(__dirname, 'app', 'index.html'), { hash: reopenRoute() });
  // Strona ostrzega o niezapisanych zmianach (beforeunload); w Electronie bez tej obsługi okno w ogóle się nie zamyka.
  let savingOnClose = false;
  win.webContents.on('will-prevent-unload', (e) => {
    if (savingOnClose) return;
    const choice = dialog.showMessageBoxSync(win, {
      type: 'question', noLink: true, title: 'Office by Paker',
      message: TEXTS[lang][6],
      buttons: TEXTS[lang].slice(7), defaultId: 0, cancelId: 2,
    });
    if (choice === 0 || choice === 1) {
      savingOnClose = true;
      setImmediate(() => { if (!win.isDestroyed()) win.webContents.send('save-before-close', choice === 1); });
    }
  });
  ipcMain.on('close-save-result', (e, saved) => {
    if (!savingOnClose || e.sender !== win.webContents) return;
    savingOnClose = false;
    if (saved === true) win.close(); // beforeunload checks for newer edits again
  });
  win.webContents.on('did-start-loading', () => { savingOnClose = false; openReady = false; });
  win.webContents.setWindowOpenHandler(({ url }) => { if (OK_URL.test(url)) shell.openExternal(url); return { action: 'deny' }; });
  win.webContents.on('will-navigate', (e, url) => {
    if(typeof url==='string' && url.startsWith('file:')){
      try{if(path.resolve(require('url').fileURLToPath(url))===path.resolve(__dirname,'app','index.html'))return;}catch{}
    }
    e.preventDefault();if(typeof url==='string'&&OK_URL.test(url))shell.openExternal(url);
  });
}

const OLD = parseInt(process.versions.electron, 10) === 22; // wydanie dla starszych Windows: Windows 7 ma PowerShell 2.0
const powershell = (command, env) => new Promise((res) => {
  execFile('powershell.exe', ['-NoProfile', '-NonInteractive', '-STA', '-Command', command], { env: { ...process.env, ...env }, windowsHide: true, encoding: 'utf8', timeout: 20000 },
    (err, out) => res({ ok: !err, out: String(out || '').trim() }));
});
async function defaultPrinter() {
  if (process.platform === 'win32') return (await powershell("[Console]::OutputEncoding=[Text.Encoding]::UTF8; (" + (OLD ? 'Get-WmiObject' : 'Get-CimInstance') + " Win32_Printer -Filter 'Default=TRUE').Name")).out;
  return new Promise((res) => execFile('lpstat', ['-d'], (err, out) => res(err ? '' : String(out).split(':').slice(1).join(':').trim())));
}

const SHARE_URL = { messenger: 'https://www.messenger.com/', gmail: 'https://mail.google.com/mail/?view=cm&fs=1', mail: 'mailto:' };

function registerPrintAndShare() {
  ipcMain.handle('printers', async (e) => {
    if(!fromOffice(e))throw Error('Nieprawidłowe wywołanie drukowania.');
    const list = (await win.webContents.getPrintersAsync()).map((p) => ({ name: p.name, displayName: p.displayName }));
    const def = await defaultPrinter();
    return { list, def: list.some((p) => p.name === def) ? def : (list[0]?.name ?? ''), props: process.platform === 'win32' };
  });
  // Okno „Preferencje drukowania” sterownika: ustawienia zapamiętuje system i obowiązują przy wydruku.
  ipcMain.handle('printer-props', async (e, name) => {
    if (!fromOffice(e) || process.platform !== 'win32' || !(await win.webContents.getPrintersAsync()).some((p) => p.name === name)) return false;
    return new Promise(resolve => {
      try {
        const child = spawn('rundll32.exe', ['printui.dll,PrintUIEntry', '/e', '/n', name], { detached: true, stdio: 'ignore' });
        child.once('error', () => resolve(false));
        child.once('spawn', () => { child.unref(); resolve(true); });
      } catch { resolve(false); }
    });
  });
  // o === null: systemowe okno drukowania
  ipcMain.handle('print', (e, o) => new Promise((res) => {
    if(!fromOffice(e)){res({ok:false,reason:'Nieprawidłowe wywołanie drukowania.'});return;}
    const options = o ? { ...o, silent: true } : { silent: false, printBackground: true };
    if (o && !o.pageRanges) delete options.pageRanges;
    try { win.webContents.print(options, (ok, reason) => res({ ok, reason: reason || '' })); } catch (err) { res({ ok: false, reason: err.message }); }
  }));
  ipcMain.handle('pdf', (e, o) => {
    if(!fromOffice(e))throw Error('Nieprawidłowe wywołanie PDF.');
    return win.webContents.printToPDF({ printBackground: !o || o.printBackground !== false, preferCSSPageSize: true });
  });
  // Windows nie pozwala dołączyć pliku z zewnątrz, więc kopiujemy go do schowka (Ctrl+V w rozmowie lub wiadomości).
  ipcMain.handle('share', async (e, { name, data, target }) => {
    if (e.sender !== win.webContents || !(data instanceof Uint8Array) ||
      !(target === 'folder' || target === 'whatsapp' || Object.prototype.hasOwnProperty.call(SHARE_URL, target))) throw new Error('Nieprawidłowe udostępnianie.');
    // Clipboard paths must remain independent even if two documents have the same title.
    const dir = fs.mkdtempSync(path.join(app.getPath('temp'), 'paker-office-share-'));
    const file = path.join(dir, safeLeaf(name, 'plik'));
    try { fs.writeFileSync(file, Buffer.from(data), {flag:'wx', mode:0o600}); }
    catch (error) { fs.rmSync(dir, {recursive:true,force:true}); throw error; }
    if (target === 'folder') { shell.showItemInFolder(file); return { copied: false }; }
    const copied = process.platform === 'win32' && (await powershell(OLD ? "$ErrorActionPreference='Stop'; Add-Type -AssemblyName System.Windows.Forms; $c=New-Object System.Collections.Specialized.StringCollection; [void]$c.Add($env:PAKER_FILE); [System.Windows.Forms.Clipboard]::SetFileDropList($c)" : 'Set-Clipboard -LiteralPath $env:PAKER_FILE', { PAKER_FILE: file })).ok;
    if (!copied) shell.showItemInFolder(file);
    if (target === 'whatsapp') await shell.openExternal(app.getApplicationNameForProtocol('whatsapp://') ? 'whatsapp://' : 'https://web.whatsapp.com/');
    else if (SHARE_URL[target]) await shell.openExternal(SHARE_URL[target]);
    return { copied };
  });
}

Menu.setApplicationMenu(null);
if (!app.requestSingleInstanceLock()) app.quit();
else {
  pendingOpen.push(...filesFromArgs(process.argv));
  ipcMain.handle('initial-file', (e) => {
    if (e.sender !== win?.webContents || openReady) return null;
    openReady = true;
    let first = null;
    while (pendingOpen.length && !first) first = readFile(pendingOpen.shift());
    setImmediate(flushOpen);
    return first;
  });
  let target = null;
  let writing = false;
  async function fingerprint(file) {
    const stat = await fs.promises.stat(file, { bigint:true });
    return [stat.dev, stat.ino, stat.size, stat.mtimeNs, stat.ctimeNs].join(':');
  }
  ipcMain.handle('save-document', async (e, name, data, session, reuse) => {
    if (writing) return false;
    writing = true;
    try {
      return await saveDocument(e, name, data, session, reuse);
    } finally { writing = false; }
  });
  async function saveDocument(e, name, data, session, reuse) {
    if (e.sender !== win.webContents || !(data instanceof Uint8Array)) return false;
    if(typeof name!=='string')return false;
    const safe = safeLeaf(name,'dokument');
    if (!/\.(docx|odt|xlsx|ods|pptx|odp|txt|html|csv|tsv)$/i.test(safe)) return false;
    const ext = path.extname(safe).slice(1).toLowerCase();
    const previous = session && target?.session === session && target.ext === ext ? target : null;
    const matches = async () => previous && await fingerprint(previous.path).catch(() => null) === previous.stamp;
    const direct = reuse && await matches();
    const result = direct ? {filePath: previous.path} : await dialog.showSaveDialog(win, {
      defaultPath: previous ? path.join(path.dirname(previous.path), safe) : path.join(app.getPath('documents'), safe),
      filters: [{ name: ext.toUpperCase(), extensions: [ext] }],
    });
    if (result.canceled || !result.filePath) return false;
    if (!result.filePath.toLowerCase().endsWith('.' + ext)) throw new Error('Wybierz rozszerzenie .' + ext);
    const temp = path.join(path.dirname(result.filePath), '.paker-' + require('crypto').randomUUID() + '.tmp');
    const handle = await fs.promises.open(temp, 'wx', 0o600);
    try {
      try { await handle.writeFile(data); await handle.sync(); }
      finally { await handle.close(); }
      if (direct && !await matches()) throw new Error('Plik zmienił się na dysku. Użyj opcji Zapisz jako.');
      await fs.promises.rename(temp, result.filePath);
    } catch (error) {
      await fs.promises.unlink(temp).catch(() => {});
      throw error;
    }
    if (session) target = {session, ext, path: result.filePath, stamp: await fingerprint(result.filePath)};
    return true;
  }
  ipcMain.handle('save-pdf', async (e, name, background) => {
    if(!fromOffice(e)||writing)return false;
    writing=true;
    try{return await savePdf(e,name,background);}finally{writing=false;}
  });
  async function savePdf(e,name,background) {
    if (!fromOffice(e)) return false;
    const safe = safeLeaf(name, 'dokument.pdf');
    const r = await dialog.showSaveDialog(win, { defaultPath: path.join(app.getPath('documents'), safe.toLowerCase().endsWith('.pdf') ? safe : safe + '.pdf'), filters: [{ name: 'PDF', extensions: ['pdf'] }] });
    if (r.canceled || !r.filePath) return false;
    if (!r.filePath.toLowerCase().endsWith('.pdf')) throw new Error('Wybierz rozszerzenie .pdf');
    const data = await win.webContents.printToPDF({ printBackground: background !== false, preferCSSPageSize: true });
    // Never truncate an existing PDF if its replacement fails during writing or syncing.
    const tmp = path.join(path.dirname(r.filePath), '.paker-' + require('crypto').randomUUID() + '.tmp');
    const handle = await fs.promises.open(tmp, 'wx', 0o600);
    try {
      try { await handle.writeFile(data); await handle.sync(); }
      finally { await handle.close(); }
      await fs.promises.rename(tmp, r.filePath);
    } catch (error) { await fs.promises.unlink(tmp).catch(() => {}); throw error; }
    return true;
  }
  registerPrintAndShare();
  app.on('second-instance', (e, argv) => {
    if (win) { if (win.isMinimized()) win.restore(); win.focus(); }
    const files = filesFromArgs(argv);
    if (files.length) { pendingOpen.push(...files); flushOpen(); }
  });
  app.whenReady().then(() => { createWindow(); require('./wznowienie.js')(app, saveWork); });
  app.on('window-all-closed', () => app.quit());
}
