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
  const dv = new DataView(b.buffer, b.byteOffset, b.byteLength);
  const secShift = dv.getUint16(30, true), miniShift = dv.getUint16(32, true);
  const ss = 1 << secShift, ms = 1 << miniShift;
  const nFat = dv.getUint32(44, true), dirStart = dv.getUint32(48, true), miniCutoff = dv.getUint32(56, true);
  const miniFatStart = dv.getUint32(60, true), nMiniFat = dv.getUint32(64, true), difStart = dv.getUint32(68, true), nDif = dv.getUint32(72, true);
  const off = (s: number) => (s + 1) * ss;
  const sector = (s: number) => b.subarray(off(s), off(s) + ss);
  const fatSecs: number[] = [];
  for (let i = 0; i < 109 && fatSecs.length < nFat; i++) fatSecs.push(dv.getUint32(76 + i * 4, true));
  let d = difStart;
  for (let k = 0; k < nDif && d < 0xfffffffa; k++) {
    const sv = new DataView(b.buffer, b.byteOffset + off(d), ss);
    for (let i = 0; i < ss / 4 - 1 && fatSecs.length < nFat; i++) fatSecs.push(sv.getUint32(i * 4, true));
    d = sv.getUint32(ss - 4, true);
  }
  const fat: number[] = [];
  for (const s of fatSecs) { const sv = new DataView(b.buffer, b.byteOffset + off(s), ss); for (let i = 0; i < ss / 4; i++) fat.push(sv.getUint32(i * 4, true)); }
  const chain = (start: number, table: number[]) => { const out: number[] = []; let s = start; while (s < 0xfffffffa && out.length < table.length + 1) { out.push(s); s = table[s]; } return out; };
  const readChain = (start: number, size: number) => {
    const secs = chain(start, fat); const out = new Uint8Array(secs.length * ss);
    secs.forEach((s, i) => out.set(sector(s), i * ss)); return out.subarray(0, size);
  };
  const dir = readChain(dirStart, chain(dirStart, fat).length * ss);
  const dd = new DataView(dir.buffer, dir.byteOffset, dir.byteLength);
  const ents: { name: string; type: number; start: number; size: number }[] = [];
  for (let i = 0; i + 128 <= dir.length; i += 128) {
    const nl = dd.getUint16(i + 64, true);
    let name = ''; for (let k = 0; k < Math.max(0, nl / 2 - 1); k++) name += String.fromCharCode(dd.getUint16(i + k * 2, true));
    ents.push({ name, type: dir[i + 66], start: dd.getUint32(i + 116, true), size: dd.getUint32(i + 120, true) });
  }
  const root = ents[0];
  const miniStream = root ? readChain(root.start, root.size) : new Uint8Array();
  const miniFat: number[] = [];
  if (nMiniFat) { const mf = readChain(miniFatStart, chain(miniFatStart, fat).length * ss); const mv = new DataView(mf.buffer, mf.byteOffset, mf.byteLength); for (let i = 0; i < mf.length / 4; i++) miniFat.push(mv.getUint32(i * 4, true)); }
  const out = new Map<string, Uint8Array>();
  for (const e of ents) {
    if (e.type !== 2) continue;
    if (e.size < miniCutoff) {
      const secs = chain(e.start, miniFat); const o = new Uint8Array(secs.length * ms);
      secs.forEach((s, i) => o.set(miniStream.subarray(s * ms, s * ms + ms), i * ms)); out.set(e.name, o.subarray(0, e.size));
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
