/* Pliki ZIP w przeglądarce by Paker: odczyt, zapis, kompresja i rozpakowywanie napisane od zera
   według opisu formatu ZIP (APPNOTE) i RFC 1951 (pakersoft.com). Działa w całości w pamięci.

   const zip = await PakerZip.loadAsync(bajty);            // ArrayBuffer, Uint8Array albo Blob
   const tekst = await zip.file('a.xml')?.async('string'); // też 'uint8array', 'arraybuffer', 'base64'
   zip.file('a.xml', tekst); zip.file('b.png', bajty); zip.file('c', 'AAEC', { base64: true });
   const wynik = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });

   Pozycje zachowują kolejność dodania. Uszkodzona pozycja nie przeszkadza w odczycie pozostałych. */

const zly = (t) => new Error('ZIP: ' + t);

// ───── suma kontrolna ─────
const CRC = Array.from({ length: 4 }, () => new Uint32Array(256));
for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ c >>> 1 : c >>> 1; CRC[0][n] = c; }
for (let n = 0; n < 256; n++) for (let t = 1; t < 4; t++) CRC[t][n] = CRC[t - 1][n] >>> 8 ^ CRC[0][CRC[t - 1][n] & 255];
export function crc32(b, c = 0) {
  const [A, B, C, D] = CRC; let i = 0; c = ~c;
  for (const k = b.length - 3; i < k; i += 4) { c ^= b[i] | b[i + 1] << 8 | b[i + 2] << 16 | b[i + 3] << 24; c = D[c & 255] ^ C[c >>> 8 & 255] ^ B[c >>> 16 & 255] ^ A[c >>> 24]; }
  for (; i < b.length; i++) c = A[(c ^ b[i]) & 255] ^ c >>> 8;
  return ~c >>> 0;
}

// ───── tabele RFC 1951 ─────
const DL = [3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258];
const DLB = [0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0];
const OD = [1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577];
const ODB = [0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13];
const KOLEJ = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];
const STALE_L = new Uint8Array(288).fill(8, 0, 144).fill(9, 144, 256).fill(7, 256, 280).fill(8, 280), STALE_O = new Uint8Array(30).fill(5);
const KOD_DL = new Uint8Array(259); // długość powtórzenia -> numer kodu
for (let k = 0; k < 29; k++) for (let i = DL[k]; i < (k === 28 ? 259 : k === 27 ? 258 : DL[k] + (1 << DLB[k])); i++) KOD_DL[i] = k;
const KOD_OD = new Uint8Array(512); // odległość -> numer kodu; dalekie co 128
for (let k = 0; k < 30; k++) for (let i = OD[k]; i < OD[k] + (1 << ODB[k]); i++) { if (i <= 256) KOD_OD[i - 1] = k; else KOD_OD[256 + (i - 1 >> 7)] = k; }
const kodOd = (d) => d <= 256 ? KOD_OD[d - 1] : KOD_OD[256 + (d - 1 >> 7)];

// ───── rozpakowywanie ─────
// Tablica indeksowana następnymi bitami strumienia: wartość << 4 | długość kodu (0 = nie ma takiego kodu).
function tablica(dl) {
  let max = 0; const ile = new Uint16Array(16), nast = new Uint16Array(16);
  for (const d of dl) { ile[d]++; if (d > max) max = d; }
  if (!max) return { t: new Uint16Array(2), b: 1 };
  ile[0] = 0; let wolne = 1;
  for (let d = 1; d <= max; d++) { nast[d] = nast[d - 1] + ile[d - 1] << 1; wolne = wolne * 2 - ile[d]; if (wolne < 0) throw zly('uszkodzone dane'); }
  const t = new Uint16Array(1 << max);
  for (let v = 0; v < dl.length; v++) { const d = dl[v]; if (d) for (let o = odwroc(nast[d]++, d); o < t.length; o += 1 << d) t[o] = v << 4 | d; }
  return { t, b: max };
}
function odwroc(k, d) { let o = 0; while (d--) { o = o << 1 | k & 1; k >>= 1; } return o; }
let staleTab = null;

/** Rozpakowuje dane deflate bez nagłówka. Oddaje sterowanie po każdym bloku; najwyżej „limit” bajtów wyniku, potem błąd. */
function* rozpakuj(we, spodziewane, limit) {
  let p = 0, zap = 0, ile = 0, n = 0, wy = new Uint8Array(Math.min(limit, spodziewane || Math.max(1024, we.length * 4), we.length * 1032 + 1024));
  const uszkodzone = () => zly('uszkodzone dane');
  const rosnij = (x) => { if (n + x > limit) throw zly('za dużo danych'); const c = new Uint8Array(Math.min(limit, Math.max(wy.length * 2, n + x))); c.set(wy.subarray(0, n)); wy = c; };
  const bity = (x) => { while (ile < x) { if (p >= we.length) throw uszkodzone(); zap |= we[p++] << ile; ile += 8; } const v = zap & (1 << x) - 1; zap >>>= x; ile -= x; return v; };
  const znak = (k) => {
    while (ile < k.b && p < we.length) { zap |= we[p++] << ile; ile += 8; }
    const v = k.t[zap & (1 << k.b) - 1], d = v & 15; if (!d || d > ile) throw uszkodzone();
    zap >>>= d; ile -= d; return v >> 4;
  };
  function tresc(L, O) { // jeden blok; stan w zmiennych lokalnych, bo tu schodzi prawie cały czas
    const lt = L.t, lm = (1 << L.b) - 1, ot = O.t, om = (1 << O.b) - 1, kon = we.length;
    let P = p, z = zap, i = ile, N = n, w = wy;
    for (;;) {
      while (i < 15 && P < kon) { z |= we[P++] << i; i += 8; }
      let v = lt[z & lm], d = v & 15; if (!d || d > i) throw uszkodzone();
      z >>>= d; i -= d; v >>= 4;
      if (v < 256) { if (N === w.length) { n = N; rosnij(1); w = wy; } w[N++] = v; continue; }
      if (v === 256) break;
      if (v > 285) throw uszkodzone();
      let b = DLB[v - 257], dl = DL[v - 257];
      if (b) { while (i < b) { if (P >= kon) throw uszkodzone(); z |= we[P++] << i; i += 8; } dl += z & (1 << b) - 1; z >>>= b; i -= b; }
      while (i < 15 && P < kon) { z |= we[P++] << i; i += 8; }
      v = ot[z & om]; d = v & 15; if (!d || d > i) throw uszkodzone();
      z >>>= d; i -= d; v >>= 4; if (v > 29) throw uszkodzone();
      b = ODB[v]; let od = OD[v];
      if (b) { while (i < b) { if (P >= kon) throw uszkodzone(); z |= we[P++] << i; i += 8; } od += z & (1 << b) - 1; z >>>= b; i -= b; }
      if (od > N) throw uszkodzone();
      if (N + dl > w.length) { n = N; rosnij(dl); w = wy; }
      if (od >= dl && dl > 32) { w.copyWithin(N, N - od, N - od + dl); N += dl; } else for (const k = N + dl; N < k; N++) w[N] = w[N - od];
    }
    p = P; zap = z; ile = i; n = N;
  }
  for (let ostatni = 0; !ostatni;) {
    ostatni = bity(1); const typ = bity(2);
    if (typ === 3) throw uszkodzone();
    if (typ === 0) {
      bity(ile & 7); const dl = bity(16); if ((dl ^ bity(16)) !== 65535) throw uszkodzone();
      p -= ile >> 3; zap = ile = 0; if (p + dl > we.length) throw uszkodzone();
      if (n + dl > wy.length) rosnij(dl);
      wy.set(we.subarray(p, p + dl), n); n += dl; p += dl;
    } else if (typ === 1) { staleTab ||= [tablica(STALE_L), tablica(STALE_O)]; tresc(staleTab[0], staleTab[1]); }
    else {
      const nl = bity(5) + 257, no = bity(5) + 1, nk = bity(4) + 4, kk = new Uint8Array(19);
      if (nl > 286 || no > 30) throw uszkodzone();
      for (let i = 0; i < nk; i++) kk[KOLEJ[i]] = bity(3);
      const K = tablica(kk), dl = new Uint8Array(nl + no);
      for (let i = 0; i < dl.length;) {
        const z = znak(K); if (z < 16) { dl[i++] = z; continue; }
        if (z === 16 && !i) throw uszkodzone();
        const v = z === 16 ? dl[i - 1] : 0, r = z === 16 ? 3 + bity(2) : z === 17 ? 3 + bity(3) : 11 + bity(7);
        if (i + r > dl.length) throw uszkodzone();
        dl.fill(v, i, i += r);
      }
      if (!dl[256]) throw uszkodzone();
      tresc(tablica(dl.subarray(0, nl)), tablica(dl.subarray(nl)));
    }
    yield;
  }
  return n === wy.length ? wy : wy.slice(0, n);
}

// ───── kompresja ─────
// Długości kodów Huffmana z ograniczeniem do „max” bitów.
function dlugosci(czest, max) {
  const dl = new Uint8Array(czest.length), lis = [];
  for (let s = 0; s < czest.length; s++) if (czest[s]) lis.push(s);
  if (lis.length < 2) { for (const s of lis) dl[s] = 1; return dl; }
  lis.sort((a, b) => czest[a] - czest[b] || a - b);
  const m = lis.length, waga = new Float64Array(2 * m - 1), rodzic = new Int32Array(2 * m - 1), gleb = new Int32Array(2 * m - 1), ile = new Int32Array(Math.max(max, 1) + 1);
  for (let i = 0; i < m; i++) waga[i] = czest[lis[i]];
  for (let k = m, a = 0, b = m; k < 2 * m - 1; k++) { // dwie kolejki: liście i złączone węzły, obie rosnąco
    const c1 = b >= k || a < m && waga[a] <= waga[b] ? a++ : b++, c2 = b >= k || a < m && waga[a] <= waga[b] ? a++ : b++;
    waga[k] = waga[c1] + waga[c2]; rodzic[c1] = rodzic[c2] = k;
  }
  let nadmiar = 0;
  for (let k = 2 * m - 3; k >= 0; k--) { gleb[k] = gleb[rodzic[k]] + 1; if (k < m) ile[Math.min(gleb[k], max)]++; }
  for (let d = 1; d <= max; d++) nadmiar += ile[d] * 2 ** (max - d);
  for (nadmiar -= 2 ** max; nadmiar > 0; nadmiar--) { let d = max - 1; while (!ile[d]) d--; ile[d]--; ile[d + 1] += 2; ile[max]--; } // za długie kody skracamy kosztem krótszych
  for (let d = max, i = 0; d > 0; d--) for (let k = ile[d]; k > 0; k--) dl[lis[i++]] = d;
  return dl;
}
function kody(dl) {
  const ile = new Uint16Array(17), nast = new Uint16Array(17), k = new Uint16Array(dl.length);
  for (const d of dl) if (d) ile[d]++;
  for (let d = 1; d < 17; d++) nast[d] = nast[d - 1] + ile[d - 1] << 1;
  for (let s = 0; s < dl.length; s++) if (dl[s]) k[s] = odwroc(nast[dl[s]]++, dl[s]);
  return k;
}
const STALE_LK = kody(STALE_L), STALE_OK = kody(STALE_O);
const BLOK = 16384, OKNO = 32768, LANCUCH = 128, DOBRE = 8, LENIWE = 16, DOSYC = 128;

/** Kompresuje dane metodą deflate (bez nagłówka). Oddaje sterowanie po każdym bloku. */
function* spakuj(d) {
  const n = d.length, glowa = new Int32Array(32768).fill(-1), poprz = new Int32Array(OKNO);
  let wy = new Uint8Array(Math.max(256, (n >> 2) + 64)), o = 0, zap = 0, ile = 0;
  const sym = new Uint16Array(BLOK), odl = new Uint16Array(BLOK), fl = new Uint32Array(286), fo = new Uint32Array(30); let ns = 0;
  const pisz = (v, b) => { zap |= v << ile; ile += b; while (ile >= 8) { wy[o++] = zap; zap >>>= 8; ile -= 8; } };
  const miejsce = (x) => { if (o + x > wy.length) { const c = new Uint8Array(Math.max(wy.length * 2, o + x)); c.set(wy.subarray(0, o)); wy = c; } };
  const skrot = (i) => (d[i] << 10 ^ d[i + 1] << 5 ^ d[i + 2]) & 32767;
  let najOd = 0;
  function szukaj(i, k, mam) { // najdłuższe wcześniejsze powtórzenie dłuższe niż „mam”
    const gran = i - OKNO, max = Math.min(258, n - i); let naj = mam, lan = mam >= DOBRE ? LANCUCH >> 2 : LANCUCH;
    if (max <= naj) return 0;
    for (; k >= 0 && k > gran && lan--; k = poprz[k & 32767]) {
      if (d[k + naj] !== d[i + naj] || d[k] !== d[i] || d[k + 1] !== d[i + 1]) continue;
      let l = 2; while (l < max && d[k + l] === d[i + l]) l++;
      if (l > naj) { naj = l; najOd = i - k; if (l >= DOSYC || l === max) break; }
    }
    return naj > mam ? naj : 0;
  }
  function blok(od, kon, ostatni) { // wybiera najkrótszy z trzech sposobów zapisu
    fl[256] = 1;
    const ll = dlugosci(fl, 15), lo = dlugosci(fo, 15); let nl = 286, no = 30;
    while (nl > 257 && !ll[nl - 1]) nl--; while (no > 1 && !lo[no - 1]) no--;
    const wsz = new Uint8Array(nl + no), rle = [], fk = new Uint32Array(19); wsz.set(ll.subarray(0, nl)); wsz.set(lo.subarray(0, no), nl);
    for (let i = 0; i < wsz.length;) {
      const v = wsz[i]; let r = 1; while (i + r < wsz.length && wsz[i + r] === v) r++;
      i += r; if (v) { rle.push(v, 0, 0); r--; }
      while (r >= 3) { const k = Math.min(r, v ? 6 : 138); if (v) rle.push(16, k - 3, 2); else if (k < 11) rle.push(17, k - 3, 3); else rle.push(18, k - 11, 7); r -= k; }
      while (r-- > 0) rle.push(v, 0, 0);
    }
    for (let i = 0; i < rle.length; i += 3) fk[rle[i]]++;
    const lk = dlugosci(fk, 7); let nk = 19; while (nk > 4 && !lk[KOLEJ[nk - 1]]) nk--;
    let dyn = 14 + 3 * nk, sta = 0, dod = 0;
    for (let i = 0; i < rle.length; i += 3) dyn += lk[rle[i]] + rle[i + 2];
    for (let s = 0; s < 286; s++) { dyn += fl[s] * ll[s]; sta += fl[s] * STALE_L[s]; if (s > 256) dod += fl[s] * DLB[s - 257]; }
    for (let s = 0; s < 30; s++) { dyn += fo[s] * lo[s]; sta += fo[s] * 5; dod += fo[s] * ODB[s]; }
    dyn += dod; sta += dod; const dlug = kon - od, surowe = dlug * 8 + 40 * Math.max(1, Math.ceil(dlug / 65535));
    if (surowe < Math.min(dyn, sta)) {
      miejsce(dlug + 5 * Math.ceil(dlug / 65535) + 16);
      do { const k = Math.min(65535, kon - od), koniec = od + k === kon; pisz(ostatni && koniec ? 1 : 0, 3); if (ile) pisz(0, 8 - ile); pisz(k, 16); pisz(k ^ 65535, 16); wy.set(d.subarray(od, od + k), o); o += k; od += k; } while (od < kon);
    } else {
      miejsce((Math.min(dyn, sta) >> 3) + 16);
      const stal = sta <= dyn, LL = stal ? STALE_L : ll, LO = stal ? STALE_O : lo, KL = stal ? STALE_LK : kody(ll), KO = stal ? STALE_OK : kody(lo);
      pisz((ostatni ? 1 : 0) | (stal ? 2 : 4), 3);
      if (!stal) {
        const kk = kody(lk); pisz(nl - 257, 5); pisz(no - 1, 5); pisz(nk - 4, 4);
        for (let i = 0; i < nk; i++) pisz(lk[KOLEJ[i]], 3);
        for (let i = 0; i < rle.length; i += 3) { pisz(kk[rle[i]], lk[rle[i]]); if (rle[i + 2]) pisz(rle[i + 1], rle[i + 2]); }
      }
      for (let i = 0; i < ns; i++) {
        const s = sym[i], q = odl[i]; if (!q) { pisz(KL[s], LL[s]); continue; }
        const a = KOD_DL[s], b = kodOd(q); pisz(KL[a + 257], LL[a + 257]); if (DLB[a]) pisz(s - DL[a], DLB[a]);
        pisz(KO[b], LO[b]); if (ODB[b]) pisz(q - OD[b], ODB[b]);
      }
      pisz(KL[256], LL[256]);
    }
    ns = 0; fl.fill(0); fo.fill(0);
  }
  const litera = (v) => { sym[ns] = v; odl[ns++] = 0; fl[v]++; };
  let start = 0, mam = 0, mamOd = 0; // powtórzenie znalezione o bajt wcześniej; czekamy, czy następne nie będzie dłuższe
  let i = 0;
  while (i < n) {
    // „i” to następny bajt do zbadania; gdy „mam” > 0, bajt i-1 jeszcze nie jest zapisany
    let l = 0;
    if (i + 2 < n) { const h = skrot(i), k = glowa[h]; poprz[i & 32767] = k; glowa[h] = i; if (k >= 0 && mam < LENIWE) l = szukaj(i, k, Math.max(2, mam)); if (l === 3 && najOd > 4096) l = 0; }
    if (mam && !l) { // poprzednie było lepsze
      sym[ns] = mam; odl[ns++] = mamOd; fl[KOD_DL[mam] + 257]++; fo[kodOd(mamOd)]++;
      const kon = i - 1 + mam; for (i++; i < kon; i++) if (i + 2 < n) { const h = skrot(i); poprz[i & 32767] = glowa[h]; glowa[h] = i; }
      mam = 0;
    } else { if (mam) litera(d[i - 1]); if (l) { mam = l; mamOd = najOd; } else litera(d[i]); i++; }
    if (ns >= BLOK - 2 && i < n) { const kon = mam ? i - 1 : i; blok(start, kon, false); start = kon; yield; }
  }
  if (mam) litera(d[i - 1]);
  blok(start, n, true);
  if (ile) pisz(0, 8 - ile);
  return wy.slice(0, o);
}

const doKonca = (g) => { let r = g.next(); while (!r.done) r = g.next(); return r.value; };
export const deflate = (dane) => doKonca(spakuj(dane));
export const inflate = (dane, limit = Infinity) => doKonca(rozpakuj(dane, 0, limit));

// Długa praca co chwilę oddaje sterowanie, żeby okno nie stanęło.
const teraz = () => typeof performance === 'undefined' ? Date.now() : performance.now();
let odKiedy = 0;
function przerwa() {
  return new Promise((ok) => {
    if (typeof MessageChannel === 'undefined') { setTimeout(ok, 0); return; }
    const k = new MessageChannel(); k.port1.onmessage = () => { k.port1.close(); ok(); }; k.port2.postMessage(0);
  });
}
async function spokojnie(g) {
  for (;;) {
    const r = g.next(); if (r.done) return r.value;
    if (teraz() - odKiedy > 200) odKiedy = teraz(); else if (teraz() - odKiedy > 16) { await przerwa(); odKiedy = teraz(); }
  }
}

// ───── archiwum ─────
const koder = new TextEncoder(), dekoder = new TextDecoder('utf-8', { ignoreBOM: true });
function naBase64(b) { let s = ''; for (let i = 0; i < b.length; i += 24573) s += btoa(String.fromCharCode.apply(null, b.subarray(i, i + 24573))); return s; }
function zBase64(t) { const s = atob(t.replace(/^data:[^,]*,/, '').replace(/[^A-Za-z0-9+/=]/g, '')), b = new Uint8Array(s.length); for (let i = 0; i < b.length; i++) b[i] = s.charCodeAt(i); return b; }
async function naBajty(d) {
  d = await d; if (typeof d === 'string') return koder.encode(d);
  if (typeof Blob !== 'undefined' && d instanceof Blob) d = await new Response(d).arrayBuffer();
  if (ArrayBuffer.isView(d)) return new Uint8Array(d.buffer, d.byteOffset, d.byteLength);
  if (Object.prototype.toString.call(d) === '[object ArrayBuffer]') return new Uint8Array(d);
  throw zly('nieobsługiwany rodzaj danych');
}

class Pozycja {
  constructor(nazwa, dir, date) { this.name = nazwa; this.dir = dir; this.date = date; this.dane = null; this.spak = null; }
  async bajty(limit = Infinity) {
    if (this.dane) { const b = this.dane = await naBajty(this.dane); if (b.length > limit) throw zly('za dużo danych'); return b; }
    const s = this.spak; if (!s) return new Uint8Array(0);
    if (s.met === 0) { if (s.maly > limit) throw zly('za dużo danych'); return s.we; }
    const b = await spokojnie(rozpakuj(s.we, s.pelny, limit));
    if (b.length !== s.pelny) throw zly('niezgodny rozmiar pliku ' + this.name);
    return b;
  }
  /** limit: najwyżej tyle bajtów po rozpakowaniu, inaczej błąd. */
  async async(typ, limit) {
    const b = await this.bajty(limit);
    if (typ === 'string' || typ === 'text') return dekoder.decode(b);
    if (typ === 'base64') return naBase64(b);
    if (typ === 'uint8array') return b.slice();
    if (typ === 'arraybuffer') return b.slice().buffer;
    throw zly('nieznany rodzaj wyniku: ' + typ);
  }
}

// Ścieżka bez „..” i „.”, żeby wpis nie wychodził poza archiwum.
function sciezka(n) { const w = []; for (const c of n.replace(/\\/g, '/').split('/')) { if (c === '..') w.pop(); else if (c !== '.' && (c !== '' || !w.length)) w.push(c); } const s = w.join('/'); return n.endsWith('/') && s && !s.endsWith('/') ? s + '/' : s; }

export class PakerZip {
  constructor() { this.files = Object.create(null); }

  static async loadAsync(dane) {
    const b = await naBajty(dane), v = new DataView(b.buffer, b.byteOffset, b.byteLength), zip = new PakerZip(), U32 = 0xffffffff;
    const u64 = (o) => v.getUint32(o, true) + v.getUint32(o + 4, true) * 2 ** 32;
    try {
      let k = b.length - 22; while (k >= 0 && v.getUint32(k, true) !== 0x06054b50) k--;
      if (k < 0) throw zly('to nie jest archiwum');
      let ile = v.getUint16(k + 10, true), dlSpisu = v.getUint32(k + 12, true), spis = v.getUint32(k + 16, true), kon = k;
      if (k >= 20 && v.getUint32(k - 20, true) === 0x07064b50 && (ile === 65535 || dlSpisu === U32 || spis === U32)) { // ZIP64
        let z = u64(k - 12); if (z + 56 > b.length || v.getUint32(z, true) !== 0x06064b50) z = k - 76;
        if (z < 0 || v.getUint32(z, true) !== 0x06064b50) throw zly('uszkodzony koniec ZIP64');
        ile = u64(z + 32); dlSpisu = u64(z + 40); spis = u64(z + 48); kon = z;
      }
      const prze = kon - spis - dlSpisu > 0 && v.getUint32(spis, true) !== 0x02014b50 ? kon - spis - dlSpisu : 0; // dane doklejone przed archiwum
      let p = spis + prze;
      for (let i = 0; i < ile; i++) {
        if (p + 46 > b.length || v.getUint32(p, true) !== 0x02014b50) throw zly('uszkodzony spis plików');
        const flagi = v.getUint16(p + 8, true), met = v.getUint16(p + 10, true), nn = v.getUint16(p + 28, true), ne = v.getUint16(p + 30, true), atr = v.getUint32(p + 38, true);
        let maly = v.getUint32(p + 20, true), pelny = v.getUint32(p + 24, true), gdzie = v.getUint32(p + 42, true), nz = b.subarray(p + 46, p + 46 + nn);
        for (let x = p + 46 + nn, kx = x + ne; x + 4 <= kx;) {
          const id = v.getUint16(x, true), dl = v.getUint16(x + 2, true); let q = x + 4; x = q + dl; if (x > kx) break;
          if (id === 1) { const w = () => { if (q + 8 > x) throw zly('uszkodzone pole ZIP64'); q += 8; return u64(q - 8); }; if (pelny === U32) pelny = w(); if (maly === U32) maly = w(); if (gdzie === U32) gdzie = w(); }
          else if (id === 0x7075 && dl >= 5 && b[q] === 1 && v.getUint32(q + 1, true) === crc32(nz)) nz = b.subarray(q + 5, x);
        }
        const t = v.getUint16(p + 12, true), d = v.getUint16(p + 14, true); p += 46 + nn + ne + v.getUint16(p + 32, true);
        if (flagi & 1) throw zly('zaszyfrowane archiwum nie jest obsługiwane');
        const nazwa = sciezka(dekoder.decode(nz)), dir = nazwa.endsWith('/') || !!(atr & 16); if (!nazwa) continue;
        gdzie += prze; if (gdzie + 30 > b.length || v.getUint32(gdzie, true) !== 0x04034b50) throw zly('uszkodzony nagłówek pliku ' + nazwa);
        if (met !== 0 && met !== 8) throw zly('nieobsługiwana kompresja ' + met);
        const od = gdzie + 30 + v.getUint16(gdzie + 26, true) + v.getUint16(gdzie + 28, true); if (od + maly > b.length) throw zly('ucięty plik');
        const e = new Pozycja(nazwa, dir, new Date((d >> 9) + 1980, (d >> 5 & 15) - 1, d & 31, t >> 11, t >> 5 & 63, (t & 31) * 2));
        e.spak = { we: b.subarray(od, od + maly), met, maly, pelny }; zip.files[nazwa] = e;
      }
    } catch (x) { throw x instanceof RangeError ? zly('ucięty plik') : x; }
    return zip;
  }

  /** Bez danych: pozycja o tej nazwie albo null. Z danymi: dodaje lub podmienia i zwraca archiwum. */
  file(nazwa, dane, opcje = {}) {
    if (arguments.length === 1) { const e = this.files[nazwa]; return e && !e.dir ? e : null; }
    const e = new Pozycja(nazwa, false, opcje.date ?? new Date());
    if (dane === null || dane === undefined) throw zly('brak danych pliku ' + nazwa);
    e.dane = opcje.base64 ? zBase64(dane) : dane === '' ? new Uint8Array(0) : dane;
    e.stored = opcje.compression === 'STORE'; this.files[nazwa] = e; return this;
  }
  remove(nazwa) { for (const k of Object.keys(this.files)) if (k === nazwa || k.startsWith(nazwa.replace(/\/?$/, '/'))) delete this.files[k]; return this; }

  async generateAsync({ type = 'uint8array', compression = 'STORE', mimeType = 'application/zip' } = {}) {
    const czesci = [], spis = []; let p = 0, dlSpisu = 0;
    const lista = Object.values(this.files).filter((e) => !e.dir); if (lista.length > 65534) throw zly('za dużo plików');
    for (const e of lista) {
      const d = await e.bajty(), nazwa = koder.encode(e.name); let wy = d, met = 0;
      if (compression === 'DEFLATE' && !e.stored && d.length) { const s = await spokojnie(spakuj(d)); if (s.length < d.length) { wy = s; met = 8; } }
      const c = new Date(e.date), r = c.getFullYear(), ok = r >= 1980 && r < 2108, n = new Uint8Array(46 + nazwa.length), v = new DataView(n.buffer);
      v.setUint32(0, 0x02014b50, true); v.setUint16(4, 20, true); v.setUint16(6, 20, true); v.setUint16(8, nazwa.length === e.name.length ? 0 : 0x800, true); v.setUint16(10, met, true);
      v.setUint16(12, ok ? c.getHours() << 11 | c.getMinutes() << 5 | c.getSeconds() >> 1 : 0, true); v.setUint16(14, ok ? r - 1980 << 9 | c.getMonth() + 1 << 5 | c.getDate() : 33, true);
      v.setUint32(16, crc32(d), true); v.setUint32(20, wy.length, true); v.setUint32(24, d.length, true); v.setUint16(28, nazwa.length, true); v.setUint32(42, p, true); n.set(nazwa, 46);
      const l = new Uint8Array(30 + nazwa.length); new DataView(l.buffer).setUint32(0, 0x04034b50, true); l.set(n.subarray(6, 30), 4); l.set(nazwa, 30);
      czesci.push(l, wy); spis.push(n); p += l.length + wy.length; dlSpisu += n.length; if (p + dlSpisu > 0xfffffff0) throw zly('za duży plik');
    }
    const k = new Uint8Array(22), v = new DataView(k.buffer); v.setUint32(0, 0x06054b50, true); v.setUint16(8, spis.length, true); v.setUint16(10, spis.length, true); v.setUint32(12, dlSpisu, true); v.setUint32(16, p, true);
    const wy = new Uint8Array(p + dlSpisu + 22); let o = 0; for (const c of [...czesci, ...spis, k]) { wy.set(c, o); o += c.length; }
    if (type === 'uint8array') return wy;
    if (type === 'arraybuffer') return wy.buffer;
    if (type === 'blob') return new Blob([wy], { type: mimeType });
    if (type === 'base64') return naBase64(wy);
    throw zly('nieznany rodzaj wyniku: ' + type);
  }
}
export default PakerZip;
