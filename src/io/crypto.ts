// Otwieranie plików Office chronionych hasłem (OOXML, szyfrowanie „Agile", Office 2010+).
// Plik to kontener CFB z strumieniami EncryptionInfo i EncryptedPackage. Tylko odczyt.

const subtle = (): SubtleCrypto => globalThis.crypto.subtle;
const u8 = (b: ArrayBuffer | Uint8Array) => (b instanceof Uint8Array ? b : new Uint8Array(b));

export const isCfb = (buf: ArrayBuffer | Uint8Array) => {
  const b = u8(buf);
  return b.length > 8 && [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1].every((x, i) => b[i] === x);
};

/** Minimalny czytnik CFB (MS-CFB): zwraca strumienie po nazwie. */
export function readCfb(buf: ArrayBuffer | Uint8Array): Map<string, Uint8Array> {
  const b = u8(buf);
  const invalid = (reason: string): never => { throw new Unsupported('Uszkodzony kontener CFB: ' + reason); };
  const END = 0xfffffffe, FREE = 0xffffffff;
  if (b.length < 512 || !isCfb(b)) invalid('nagłówek');
  const dv = new DataView(b.buffer, b.byteOffset, b.byteLength);
  const major = dv.getUint16(26, true), secShift = dv.getUint16(30, true), miniShift = dv.getUint16(32, true);
  if (dv.getUint16(28, true) !== 0xfffe || !((major === 3 && secShift === 9) || (major === 4 && secShift === 12)) || miniShift !== 6)
    invalid('rozmiar sektora lub wersja');
  const ss = 2 ** secShift, ms = 2 ** miniShift;
  if (b.length < 2 * ss || b.length % ss !== 0) invalid('niepełny sektor');
  const sectorCount = b.length / ss - 1;
  const nFat = dv.getUint32(44, true), dirStart = dv.getUint32(48, true), miniCutoff = dv.getUint32(56, true);
  const miniFatStart = dv.getUint32(60, true), nMiniFat = dv.getUint32(64, true), difStart = dv.getUint32(68, true), nDif = dv.getUint32(72, true);
  if (!nFat || nFat > sectorCount || nDif > sectorCount || nMiniFat > sectorCount || miniCutoff !== 4096)
    invalid('liczba sektorów alokacji');
  const off = (s: number) => (s + 1) * ss;
  const sector = (s: number) => {
    if (!Number.isInteger(s) || s < 0 || s >= sectorCount) invalid('sektor poza plikiem');
    return b.subarray(off(s), off(s) + ss);
  };
  const view = (s: number) => { const data = sector(s); return new DataView(data.buffer, data.byteOffset, data.byteLength); };
  const fatSecs: number[] = [], allocation = new Set<number>();
  const addFat = (s: number) => {
    if (s === FREE) return;
    if (fatSecs.length >= nFat || allocation.has(s)) invalid('powtórzony lub nadmiarowy sektor FAT');
    sector(s); allocation.add(s); fatSecs.push(s);
  };
  for (let i = 0; i < 109; i++) addFat(dv.getUint32(76 + i * 4, true));
  let d = difStart;
  for (let k = 0; k < nDif; k++) {
    if (allocation.has(d)) invalid('cykl lub kolizja DIFAT');
    const sv = view(d); allocation.add(d);
    for (let i = 0; i < ss / 4 - 1; i++) addFat(sv.getUint32(i * 4, true));
    d = sv.getUint32(ss - 4, true);
  }
  if (fatSecs.length !== nFat || (nDif > 0 && d !== END)) invalid('niezgodny FAT/DIFAT');
  const fat: number[] = [];
  for (const s of fatSecs) { const sv = view(s); for (let i = 0; i < ss / 4; i++) fat.push(sv.getUint32(i * 4, true)); }
  const chain = (start: number, table: number[], limit: number, forbidden?: Set<number>) => {
    const out: number[] = [], seen = new Set<number>(); let s = start;
    while (s !== END) {
      if (!Number.isInteger(s) || s < 0 || s >= table.length || s >= limit || seen.has(s) || forbidden?.has(s))
        invalid('niepoprawny łańcuch sektorów');
      seen.add(s); out.push(s); s = table[s];
    }
    return out;
  };
  const readChain = (start: number, size?: number) => {
    if (size === 0) return new Uint8Array();
    const secs = chain(start, fat, sectorCount, allocation), capacity = secs.length * ss;
    const length = size ?? capacity;
    if (!Number.isSafeInteger(length) || length < 0 || length > capacity) invalid('niepełny strumień');
    const out = new Uint8Array(length);
    for (let i = 0; i < secs.length && i * ss < length; i++) out.set(sector(secs[i]).subarray(0, length - i * ss), i * ss);
    return out;
  };
  const dir = readChain(dirStart);
  const dd = new DataView(dir.buffer, dir.byteOffset, dir.byteLength);
  const ents: { name: string; type: number; start: number; size: number }[] = [];
  if (dir.length < 128 || dir[66] !== 5) invalid('brak katalogu głównego');
  for (let i = 0; i + 128 <= dir.length; i += 128) {
    const type = dir[i + 66];
    if (!type) continue;
    const nl = dd.getUint16(i + 64, true);
    if (nl < 2 || nl > 64 || nl % 2 !== 0 || dd.getUint16(i + nl - 2, true) !== 0) invalid('nazwa wpisu katalogu');
    let name = '';
    for (let k = 0; k < nl / 2 - 1; k++) {
      const ch = dd.getUint16(i + k * 2, true);
      if (!ch) invalid('nazwa wpisu katalogu');
      name += String.fromCharCode(ch);
    }
    const size = major === 3 ? dd.getUint32(i + 120, true) : Number(dd.getBigUint64(i + 120, true));
    if ((type === 2 || type === 5) && (!Number.isSafeInteger(size) || size > b.length)) invalid('rozmiar wpisu katalogu');
    ents.push({ name, type, start: dd.getUint32(i + 116, true), size });
  }
  const root = ents[0];
  const miniStream = readChain(root.start, root.size);
  const miniFat: number[] = [];
  if (nMiniFat) { const mf = readChain(miniFatStart, nMiniFat * ss); const mv = new DataView(mf.buffer, mf.byteOffset, mf.byteLength); for (let i = 0; i < mf.length / 4; i++) miniFat.push(mv.getUint32(i * 4, true)); }
  const out = new Map<string, Uint8Array>();
  for (const e of ents) {
    if (e.type !== 2) continue;
    if (!e.size) { out.set(e.name, new Uint8Array()); continue; }
    if (e.size < miniCutoff) {
      const secs = chain(e.start, miniFat, Math.floor(miniStream.length / ms));
      if (e.size > secs.length * ms) invalid('niepełny ministrumień');
      const o = new Uint8Array(e.size);
      for (let i = 0; i < secs.length && i * ms < e.size; i++) o.set(miniStream.subarray(secs[i] * ms, secs[i] * ms + Math.min(ms, e.size - i * ms)), i * ms);
      out.set(e.name, o);
    } else out.set(e.name, readChain(e.start, e.size));
  }
  return out;
}

const HASH: Record<string, string> = { SHA1: 'SHA-1', SHA256: 'SHA-256', SHA384: 'SHA-384', SHA512: 'SHA-512' };
const concat = (...a: Uint8Array[]) => { const o = new Uint8Array(a.reduce((n, x) => n + x.length, 0)); let p = 0; for (const x of a) { o.set(x, p); p += x.length; } return o; };
const le32 = (n: number) => new Uint8Array([n & 255, (n >>> 8) & 255, (n >>> 16) & 255, (n >>> 24) & 255]);
const b64 = (s: string) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));
const hash = async (alg: string, d: Uint8Array) => new Uint8Array(await subtle().digest(HASH[alg], d as BufferSource));
const fit = (d: Uint8Array, n: number) => { if (d.length >= n) return d.slice(0, n); const o = new Uint8Array(n).fill(0x36); o.set(d); return o; };

/** AES-CBC bez dopełnienia: dokładamy blok, który po odszyfrowaniu daje poprawne PKCS7. */
async function aesCbcNoPad(key: Uint8Array, iv: Uint8Array, data: Uint8Array): Promise<Uint8Array> {
  const k = await subtle().importKey('raw', key as BufferSource, 'AES-CBC', false, ['encrypt', 'decrypt']);
  const last = data.slice(data.length - 16);
  const extra = new Uint8Array(await subtle().encrypt({ name: 'AES-CBC', iv: last as BufferSource }, k, new Uint8Array(0))).slice(0, 16);
  return new Uint8Array(await subtle().decrypt({ name: 'AES-CBC', iv: iv as BufferSource }, k, concat(data, extra) as BufferSource));
}

export class WrongPassword extends Error { constructor() { super('Nieprawidłowe hasło.'); this.name = 'WrongPassword'; } }
export class Unsupported extends Error {}

const attr = (el: Element, n: string) => el.getAttribute(n) ?? '';

/** Zwraca zwykły plik (ZIP) odszyfrowany podanym hasłem. */
export async function decryptOoxml(buf: ArrayBuffer | Uint8Array, password: string): Promise<Uint8Array> {
  const streams = readCfb(buf);
  const info = streams.get('EncryptionInfo'), pkg = streams.get('EncryptedPackage');
  if (!info || !pkg) throw new Unsupported('To nie jest zaszyfrowany plik Office.');
  const major = info[0] | (info[1] << 8), minor = info[2] | (info[3] << 8);
  if (major !== 4 || minor !== 4) throw new Unsupported('Ten typ szyfrowania (starszy niż Office 2010) nie jest obsługiwany.');
  const xml = new TextDecoder().decode(info.subarray(8));
  const doc = new DOMParser().parseFromString(xml.slice(xml.indexOf('<')), 'application/xml');
  const kd = doc.getElementsByTagName('keyData')[0];
  const ke = Array.from(doc.getElementsByTagName('*')).find((e) => e.localName === 'encryptedKey');
  if (!kd || !ke) throw new Unsupported('Nie rozpoznano nagłówka szyfrowania.');
  const alg = attr(ke, 'hashAlgorithm'), spin = +attr(ke, 'spinCount'), keyBits = +attr(ke, 'keyBits'), block = +attr(ke, 'blockSize') || 16;
  if (!HASH[alg] || attr(ke, 'cipherAlgorithm') !== 'AES') throw new Unsupported('Nieobsługiwany algorytm szyfrowania.');
  const salt = b64(attr(ke, 'saltValue'));
  const pw = new Uint8Array(password.length * 2); for (let i = 0; i < password.length; i++) { pw[i * 2] = password.charCodeAt(i) & 255; pw[i * 2 + 1] = password.charCodeAt(i) >> 8; }
  let h = await hash(alg, concat(salt, pw));
  for (let i = 0; i < spin; i++) h = await hash(alg, concat(le32(i), h));
  const derive = async (blockKey: number[]) => fit(await hash(alg, concat(h, new Uint8Array(blockKey))), keyBits / 8);
  const iv = fit(salt, block);
  const vIn = await aesCbcNoPad(await derive([0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79]), iv, b64(attr(ke, 'encryptedVerifierHashInput')));
  const vVal = await aesCbcNoPad(await derive([0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e]), iv, b64(attr(ke, 'encryptedVerifierHashValue')));
  const want = await hash(alg, vIn.subarray(0, +attr(ke, 'saltSize') || vIn.length));
  const hs = +attr(ke, 'hashSize') || want.length;
  for (let i = 0; i < hs; i++) if (want[i] !== vVal[i]) throw new WrongPassword();
  const secret = (await aesCbcNoPad(await derive([0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6]), iv, b64(attr(ke, 'encryptedKeyValue')))).slice(0, keyBits / 8);
  const dAlg = attr(kd, 'hashAlgorithm'), dSalt = b64(attr(kd, 'saltValue')), dBlock = +attr(kd, 'blockSize') || 16;
  const size = Number(new DataView(pkg.buffer, pkg.byteOffset, 8).getBigUint64(0, true));
  const body = pkg.subarray(8), out = new Uint8Array(Math.ceil(body.length / 4096) * 4096);
  for (let i = 0, seg = 0; i < body.length; i += 4096, seg++) {
    const chunk = body.subarray(i, Math.min(i + 4096, body.length));
    const len = Math.floor(chunk.length / 16) * 16; if (!len) break;
    const siv = fit(await hash(dAlg, concat(dSalt, le32(seg))), dBlock);
    out.set(await aesCbcNoPad(secret, siv, chunk.subarray(0, len)), i);
  }
  return out.subarray(0, size);
}
