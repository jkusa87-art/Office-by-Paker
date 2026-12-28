/* Braki Electrona 22 (wydanie dla starszych Windows). W nowszym Electronie nic nie zmienia. Włączane na samym początku main.js. Wspólny plik rodziny Paker. */
const { net, protocol } = require('electron'), fs = require('fs'), path = require('path'), { Readable } = require('stream'), { fileURLToPath } = require('url');
if (!globalThis.crypto) globalThis.crypto = require('crypto').webcrypto;
if (!Object.hasOwn) Object.hasOwn = (o, k) => Object.prototype.hasOwnProperty.call(o, k);
if (!Readable.toWeb) Readable.toWeb = (s) => s;

/* tyle z Headers i Response, ile używają programy */
class Head {
  constructor(o) { this.m = new Map(); for (const [k, v] of Object.entries(o || {})) this.m.set(k.toLowerCase(), Array.isArray(v) ? v.join(', ') : String(v)); }
  get(k) { const v = this.m.get(String(k).toLowerCase()); return v === undefined ? null : v; }
  has(k) { return this.m.has(String(k).toLowerCase()); }
  entries() { return this.m.entries(); }
  [Symbol.iterator]() { return this.m.entries(); }
}
class Answer {
  constructor(body, o) { o = o || {}; this.status = o.status || 200; this.ok = this.status >= 200 && this.status < 300; this.headers = new Head(o.headers); this.body = body == null ? null : body; this.url = o.url || ''; }
  async bytes_() { if (this.body === null) return Buffer.alloc(0); if (typeof this.body.pipe !== 'function') return Buffer.from(this.body); const c = []; for await (const x of this.body) c.push(x); return Buffer.concat(c); }
  async arrayBuffer() { const b = await this.bytes_(); return b.buffer.slice(b.byteOffset, b.byteOffset + b.length); }
  async text() { return (await this.bytes_()).toString('utf8'); }
  async json() { return JSON.parse(await this.text()); }
}
if (!globalThis.Response) globalThis.Response = Answer;

const MIME = { html: 'text/html; charset=utf-8', js: 'text/javascript; charset=utf-8', mjs: 'text/javascript; charset=utf-8', css: 'text/css; charset=utf-8', json: 'application/json', wasm: 'application/wasm', svg: 'image/svg+xml', png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', webp: 'image/webp', gif: 'image/gif', ico: 'image/x-icon', pdf: 'application/pdf', woff2: 'font/woff2', woff: 'font/woff', ttf: 'font/ttf', txt: 'text/plain; charset=utf-8' };
function oldFetch(url, o) {
  o = o || {}; url = String(url);
  if (/^file:/i.test(url)) return fs.promises.readFile(fileURLToPath(url)).then((b) => new Answer(b, { headers: { 'content-type': MIME[path.extname(fileURLToPath(url)).slice(1).toLowerCase()] || 'application/octet-stream', 'content-length': b.length } }));
  return new Promise((ok, no) => {
    const s = o.signal; if (s && s.aborted) return no(s.reason || new Error('aborted'));
    const r = net.request({ method: o.method || 'GET', url, redirect: o.redirect || 'follow', credentials: o.credentials === 'include' ? 'include' : 'omit' }); let done = false;
    const stop = () => { end(no, s.reason || new Error('aborted')); r.abort(); }, end = (f, v) => { if (done) return; done = true; if (s) s.removeEventListener('abort', stop); f(v); };
    if (s) s.addEventListener('abort', stop);
    for (const [k, v] of Object.entries(o.headers || {})) r.setHeader(k, String(v));
    r.on('error', (e) => end(no, e)); r.on('abort', () => end(no, new Error('aborted')));
    r.on('response', (a) => { const c = []; a.on('data', (d) => c.push(d)); a.on('error', (e) => end(no, e)); a.on('aborted', () => end(no, new Error('aborted'))); a.on('end', () => end(ok, new Answer(Buffer.concat(c), { status: a.statusCode, headers: a.headers, url }))); });
    if (o.body != null) r.write(typeof o.body === 'string' ? o.body : Buffer.from(o.body)); r.end();
  });
}
if (typeof net.fetch !== 'function') net.fetch = oldFetch;
if (typeof protocol.handle !== 'function') protocol.handle = (scheme, fn) => protocol.registerStreamProtocol(scheme, async (rq, cb) => {
  let a; try { a = await fn({ url: rq.url, method: rq.method, headers: new Head(rq.headers) }); } catch (e) { a = new Answer('', { status: 500 }); }
  cb({ statusCode: a.status, headers: Object.fromEntries(a.headers.entries()), data: a.body && typeof a.body.pipe === 'function' ? a.body : Readable.from(a.body === null || !a.body.length ? [] : [Buffer.from(a.body)]) });
});
module.exports = { oldFetch };
