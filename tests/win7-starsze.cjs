/* Electron 22: zastępniki z starsze.js – własny adres (protocol.handle), net.fetch, Response, crypto. Wspólny plik rodziny Paker. Użycie: <electron 22> win7-starsze.cjs <starsze.js> */
const { app, BrowserWindow, protocol, net } = require('electron'), http = require('http'), fs = require('fs'), os = require('os'), path = require('path'), assert = require('assert'), { pathToFileURL } = require('url'), { Readable } = require('stream');
const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'st-')); app.setPath('userData', dir);
process.on('unhandledRejection', (e) => { console.error(e); process.exit(1); }); setTimeout(() => { console.error('Za długo'); process.exit(1); }, 60000);
protocol.registerSchemesAsPrivileged([{ scheme: 'proba', privileges: { standard: true, secure: true, supportFetchAPI: true, corsEnabled: true, stream: true } }]);
assert.equal(net.fetch, undefined); require(path.resolve(process.argv.slice(1).filter((a) => /starsze\.c?js$/.test(a) && !/win7-/.test(a)).pop()));
app.whenReady().then(async () => {
  assert.equal(typeof crypto.randomUUID(), 'string');
  const f = path.join(dir, 'ą b.html'); fs.writeFileSync(f, '<!doctype html><meta charset=utf-8><title>Żółć</title>');
  protocol.handle('proba', (rq) => { const p = new URL(rq.url).pathname; if (p === '/a.html') return net.fetch(pathToFileURL(f).href); if (p === '/r') { assert.equal(rq.headers.get('Range'), 'bytes=2-4'); return new Response(Readable.toWeb(fs.createReadStream(f, { start: 2, end: 4 })), { status: 206, headers: { 'Content-Type': 'text/plain', 'Content-Range': 'bytes 2-4/9', 'Content-Length': '3' } }); } if (p === '/zle') throw new Error('x'); return new Response('', { status: 404 }); });
  const w = new BrowserWindow({ show: false }); await w.loadURL('proba://x/a.html'); const js = (c) => w.webContents.executeJavaScript(c); assert.equal(await js('document.title'), 'Żółć');
  assert.deepEqual(await js("fetch('/r',{headers:{Range:'bytes=2-4'}}).then(async(r)=>[r.status,await r.text()])"), [206, 'doc']);
  assert.equal(await js("fetch('/nie').then((r)=>r.status)"), 404); assert.equal(await js("fetch('/zle').then((r)=>r.status)"), 500);
  const srv = http.createServer((q, s) => { if (q.url === '/dalej') { s.writeHead(302, { location: '/' }); return s.end(); } if (q.url === '/cisza') return; const c = []; q.on('data', (d) => c.push(d)); q.on('end', () => { s.writeHead(q.url === '/brak' ? 404 : 200, { 'X-Ile': '7' }); s.end(JSON.stringify([q.method, q.headers['x-a'], Buffer.concat(c).toString()])); }); });
  await new Promise((r) => srv.listen(0, '127.0.0.1', r)); const U = 'http://127.0.0.1:' + srv.address().port;
  const a = await net.fetch(U + '/', { method: 'POST', headers: { 'X-A': 'tak' }, body: 'zażółć', redirect: 'error', signal: AbortSignal.timeout(9000) }); assert.equal(a.headers.get('x-ile'), '7'); assert.deepEqual(await a.json(), ['POST', 'tak', 'zażółć']);
  const b = await net.fetch(U + '/', { method: 'PUT', body: new Uint8Array([65, 66]) }); assert.equal(Buffer.from(await b.arrayBuffer()).toString(), '["PUT",null,"AB"]');
  assert.equal((await net.fetch(U + '/brak')).ok, false); assert.equal((await net.fetch(U + '/dalej')).status, 200); await assert.rejects(net.fetch(U + '/dalej', { redirect: 'error' })); await assert.rejects(net.fetch(U + '/cisza', { signal: AbortSignal.timeout(400) }));
  srv.close(); console.log('Zastępniki dla Electrona 22: OK'); app.exit(0);
});
