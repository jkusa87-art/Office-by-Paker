/* Wydanie dla starszych Windows: program startuje na Electronie 22, pokazuje okno i nie zgłasza błędów. Wspólny plik rodziny Paker.
   Użycie: <electron 22> win7-start.cjs <main.js programu>; OBRAZ=plik.png zapisuje zrzut okna. */
const { app, BrowserWindow } = require('electron'), fs = require('fs'), os = require('os'), path = require('path');
const file = process.argv.slice(1).filter((a) => /\.c?js$/.test(a) && !/win7-start/.test(a)).pop(), bad = [], wait = (ms) => new Promise((r) => setTimeout(r, ms));
const end = (code, t) => { console.log(t); app.exit(code); };
app.setPath('userData', fs.mkdtempSync(path.join(os.tmpdir(), 'win7-')));
process.on('unhandledRejection', (e) => bad.push('obietnica: ' + (e && e.stack || e))); process.on('uncaughtException', (e) => bad.push('wyjątek: ' + (e && e.stack || e)));
const err = console.error; console.error = (...a) => { if (/Error occurred in handler/.test(String(a[0]))) bad.push(a.map((x) => x && x.stack || x).join(' ')); err(...a); };
app.on('web-contents-created', (e, w) => {
  w.on('preload-error', (_e, p, x) => bad.push('preload: ' + (x && x.stack || x))); w.on('render-process-gone', (_e, d) => bad.push('okno: ' + d.reason));
  w.on('console-message', (_e, level, m, line, src) => { if (level > 2 && !/ResizeObserver loop|net::ERR|Failed to load resource|ERR_|CORS|status of \d/.test(m)) bad.push('strona: ' + m + ' (' + src + ':' + line + ')'); });
});
setTimeout(() => end(1, 'Za długo\n' + bad.join('\n')), 90000);
(async () => {
  if (parseInt(process.versions.electron, 10) !== 22 || (process.platform === 'win32' && process.arch !== 'ia32')) return end(1, 'To nie jest 32-bitowy Electron 22');
  require(path.resolve(file)); await app.whenReady(); let w;
  for (let i = 0; i < 100 && !(w && !w.webContents.isLoading()); i++) { await wait(300); w = BrowserWindow.getAllWindows().find((x) => x.isVisible()); }
  if (!w) return end(1, 'Brak okna\n' + bad.join('\n')); await wait(8000);
  const n = await w.webContents.executeJavaScript('[document.body.innerText.trim().length, document.querySelectorAll("button").length]');
  if (n[0] < 30 || !n[1]) bad.push('puste okno: ' + n); if (process.env.OBRAZ) fs.writeFileSync(process.env.OBRAZ, (await w.webContents.capturePage()).toPNG());
  end(bad.length ? 1 : 0, bad.length ? 'BŁĘDY:\n' + bad.join('\n') : 'Start na Electronie 22: OK, tekst ' + n[0] + ', przyciski ' + n[1]);
})();
