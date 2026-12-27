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
    for (const sector of secs) allocation.add(sector);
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
  const out = new Map<string, Uint8Array>(), usedMini = new Set<number>();
  for (const e of ents) {
    if (e.type !== 2) continue;
    if (!e.size) { out.set(e.name, new Uint8Array()); continue; }
    if (e.size < miniCutoff) {
      const secs = chain(e.start, miniFat, Math.floor(miniStream.length / ms), usedMini);
      if (e.size > secs.length * ms) invalid('niepełny ministrumień');
      for (const sector of secs) usedMini.add(sector);
      const o = new Uint8Array(e.size);
      for (let i = 0; i < secs.length && i * ms < e.size; i++) o.set(miniStream.subarray(secs[i] * ms, secs[i] * ms + Math.min(ms, e.size - i * ms)), i * ms);
      out.set(e.name, o);
    } else out.set(e.name, readChain(e.start, e.size));
  }
  return out;
}

// Accept the spellings used by ECMA-376 producers and reject inherited object keys.
export function agileHash(value: string): { name: string; size: number } {
  switch (value) {
    case 'SHA1': case 'SHA-1': return {name:'SHA-1',size:20};
    case 'SHA256': case 'SHA-256': return {name:'SHA-256',size:32};
    case 'SHA384': case 'SHA-384': return {name:'SHA-384',size:48};
    case 'SHA512': case 'SHA-512': return {name:'SHA-512',size:64};
    default: throw new Unsupported('Nieobsługiwany algorytm skrótu.');
  }
}
function unsigned(value: string, label: string): number {
  if (!/^\d+$/.test(value)) throw new Unsupported('Niepoprawny parametr szyfrowania: ' + label);
  const n = Number(value);
  if (!Number.isSafeInteger(n)) throw new Unsupported('Niepoprawny parametr szyfrowania: ' + label);
  return n;
}
export function agileSpin(value: string): number {
  const n = unsigned(value, 'spinCount');
  if (n > 10000000) throw new Unsupported('Niepoprawny parametr szyfrowania: spinCount');
  return n;
}
export function agileCipher(get: (name:string)=>string) {
  const alg = agileHash(get('hashAlgorithm'));
  const bits = unsigned(get('keyBits'),'keyBits');
  const block = unsigned(get('blockSize'),'blockSize');
  const saltSize = unsigned(get('saltSize'),'saltSize');
  const hashSize = unsigned(get('hashSize'),'hashSize');
  if (get('cipherAlgorithm') !== 'AES' || get('cipherChaining') !== 'ChainingModeCBC' ||
      ![128,192,256].includes(bits) || block !== 16 || saltSize < 1 || saltSize > 65536 || hashSize !== alg.size)
    throw new Unsupported('Nieobsługiwane lub niepoprawne parametry szyfrowania AES-CBC.');
  const salt = b64(get('saltValue'));
  if (salt.length !== saltSize) throw new Unsupported('Niepoprawna długość soli szyfrowania.');
  return {alg:alg.name,bits,block,salt,hashSize,saltSize};
}
export function encryptedPackageSize(pkg: Uint8Array): number {
  if (pkg.length < 8) throw new Unsupported('Niepełny nagłówek zaszyfrowanego pakietu.');
  const size = Number(new DataView(pkg.buffer,pkg.byteOffset,8).getBigUint64(0,true));
  if (!Number.isSafeInteger(size) || size <= 0 || size > pkg.length - 8 ||
      Math.ceil(size / 16) * 16 !== pkg.length - 8)
    throw new Unsupported('Niepoprawny rozmiar zaszyfrowanego pakietu.');
  return size;
}
const concat = (...a: Uint8Array[]) => { const o = new Uint8Array(a.reduce((n, x) => n + x.length, 0)); let p = 0; for (const x of a) { o.set(x, p); p += x.length; } return o; };
const le32 = (n: number) => new Uint8Array([n & 255, (n >>> 8) & 255, (n >>> 16) & 255, (n >>> 24) & 255]);
const b64 = (s: string) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));
const hash = async (alg: string, d: Uint8Array) => new Uint8Array(await subtle().digest(agileHash(alg).name, d as BufferSource));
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

const ENCRYPTION_NS = 'http://schemas.microsoft.com/office/2006/encryption';
const PASSWORD_NS = 'http://schemas.microsoft.com/office/2006/keyEncryptor/password';
export function readAgileHeader(xml: string) {
  const doc = new DOMParser().parseFromString(xml, 'application/xml'), root = doc.documentElement;
  const children = (parent: Element, ns: string, name: string) =>
    Array.from(parent.children).filter(el => el.namespaceURI === ns && el.localName === name);
  if (doc.doctype || doc.getElementsByTagNameNS('*','parsererror').length ||
      root?.namespaceURI !== ENCRYPTION_NS || root.localName !== 'encryption')
    throw new Unsupported('Niepoprawny XML nagłówka szyfrowania.');
  const data = children(root, ENCRYPTION_NS, 'keyData');
  const containers = children(root, ENCRYPTION_NS, 'keyEncryptors');
  const integrity = children(root, ENCRYPTION_NS, 'dataIntegrity');
  if (data.length !== 1 || containers.length !== 1 || integrity.length > 1)
    throw new Unsupported('Niepoprawna struktura nagłówka szyfrowania.');
  const passwords = children(containers[0], ENCRYPTION_NS, 'keyEncryptor')
    .filter(el => attr(el,'uri') === PASSWORD_NS);
  const keys = passwords.flatMap(el => children(el, PASSWORD_NS, 'encryptedKey'));
  if (passwords.length !== 1 || keys.length !== 1)
    throw new Unsupported('Nie rozpoznano klucza szyfrowania hasłem.');
  return {kd:data[0],ke:keys[0],integrity:integrity[0]};
}
const padded = (n: number) => Math.ceil(n / 16) * 16;
function cipherBytes(value: string, lengths: number[], label: string): Uint8Array {
  const max = Math.max(...lengths);
  const compact = value.replace(/\s/g,'');
  if (!compact || compact.length > 4 * Math.ceil(max / 3))
    throw new Unsupported('Niepoprawna długość pola: ' + label);
  let bytes: Uint8Array;
  try { bytes = b64(compact); } catch { throw new Unsupported('Niepoprawne kodowanie pola: ' + label); }
  if (!lengths.includes(bytes.length)) throw new Unsupported('Niepoprawna długość pola: ' + label);
  return bytes;
}
export function readPasswordCiphertexts(ke: Element, saltSize: number, hashSize: number, dataBits: number) {
  return {
    verifier: cipherBytes(attr(ke,'encryptedVerifierHashInput'),[padded(saltSize)],'encryptedVerifierHashInput'),
    verifierHash: cipherBytes(attr(ke,'encryptedVerifierHashValue'),[padded(hashSize)],'encryptedVerifierHashValue'),
    key: cipherBytes(attr(ke,'encryptedKeyValue'),[padded(dataBits / 8)],'encryptedKeyValue'),
  };
}

/** Verify the complete encrypted stream, including its 8-byte length field, before exposing plaintext. */
async function verifyAgileIntegrity(secret: Uint8Array, alg: string, salt: Uint8Array, block: number,
  saltSize: number, hashSize: number, pkg: Uint8Array, integrity: Element): Promise<void> {
  // MS-OFFCRYPTO describes a salt-sized HMAC key; producers also use a hash-sized key.
  const lengths = [...new Set([saltSize,hashSize])];
  const encKey = cipherBytes(attr(integrity,'encryptedHmacKey'),lengths.map(padded),'encryptedHmacKey');
  const encValue = cipherBytes(attr(integrity,'encryptedHmacValue'),[padded(hashSize)],'encryptedHmacValue');
  const iv = async (key: number[]) => fit(await hash(alg,concat(salt,new Uint8Array(key))),block);
  const macKey = await aesCbcNoPad(secret,await iv([0x5f,0xb2,0xad,0x01,0x0c,0xb9,0xe1,0xf6]),encKey);
  const expected = (await aesCbcNoPad(secret,await iv([0xa0,0x67,0x7f,0x02,0xb2,0x2c,0x84,0x33]),encValue)).subarray(0,hashSize);
  for (const n of lengths) {
    if (padded(n) !== macKey.length) continue;
    const k = await subtle().importKey('raw',macKey.subarray(0,n) as BufferSource,{name:'HMAC',hash:alg},false,['verify']);
    if (await subtle().verify('HMAC',k,expected as BufferSource,pkg as BufferSource)) return;
  }
  throw new Unsupported('Niezgodna suma integralności zaszyfrowanego dokumentu.');
}


/** Zwraca zwykły plik (ZIP) odszyfrowany podanym hasłem. */
export async function decryptOoxml(buf: ArrayBuffer | Uint8Array, password: string): Promise<Uint8Array> {
  const streams = readCfb(buf);
  const info = streams.get('EncryptionInfo'), pkg = streams.get('EncryptedPackage');
  if (!info || !pkg) throw new Unsupported('To nie jest zaszyfrowany plik Office.');
  if (info.length < 8) throw new Unsupported('Niepełny nagłówek szyfrowania.');
  const size = encryptedPackageSize(pkg);
  const major = info[0] | (info[1] << 8), minor = info[2] | (info[3] << 8);
  if (major !== 4 || minor !== 4) throw new Unsupported('Ten typ szyfrowania (starszy niż Office 2010) nie jest obsługiwany.');
  const xml = new TextDecoder().decode(info.subarray(8));
  const {kd,ke,integrity} = readAgileHeader(xml.slice(xml.indexOf('<')));
  const {alg,bits:keyBits,block,salt,saltSize,hashSize} = agileCipher(n=>attr(ke,n));
  const {alg:dAlg,bits:dBits,block:dBlock,salt:dSalt,saltSize:dSaltSize,hashSize:dHashSize} = agileCipher(n=>attr(kd,n));
  if (alg !== dAlg) throw new Unsupported('Niezgodny algorytm skrótu nagłówka i pakietu.');
  const spin = agileSpin(attr(ke,'spinCount'));
  const fields = readPasswordCiphertexts(ke,saltSize,hashSize,dBits);
  const pw = new Uint8Array(password.length * 2); for (let i = 0; i < password.length; i++) { pw[i * 2] = password.charCodeAt(i) & 255; pw[i * 2 + 1] = password.charCodeAt(i) >> 8; }
  let h = await hash(alg, concat(salt, pw));
  for (let i = 0; i < spin; i++) h = await hash(alg, concat(le32(i), h));
  const derive = async (blockKey: number[]) => fit(await hash(alg, concat(h, new Uint8Array(blockKey))), keyBits / 8);
  const iv = fit(salt, block);
  const vIn = await aesCbcNoPad(await derive([0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79]), iv, fields.verifier);
  const vVal = await aesCbcNoPad(await derive([0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e]), iv, fields.verifierHash);
  const want = await hash(alg, vIn.subarray(0, saltSize));
  const hs = hashSize;
  if (vIn.length < saltSize || vVal.length < hs) throw new Unsupported('Niepełny weryfikator hasła.');
  for (let i = 0; i < hs; i++) if (want[i] !== vVal[i]) throw new WrongPassword();
  const secret = (await aesCbcNoPad(await derive([0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6]), iv, fields.key)).slice(0, dBits / 8);
  if (secret.length !== dBits / 8) throw new Unsupported('Niepełny klucz pakietu.');
  if (integrity) await verifyAgileIntegrity(secret,dAlg,dSalt,dBlock,dSaltSize,dHashSize,pkg,integrity);
  const body = pkg.subarray(8), out = new Uint8Array(body.length);
  for (let i = 0, seg = 0; i < body.length; i += 4096, seg++) {
    const chunk = body.subarray(i, Math.min(i + 4096, body.length));
    const len = Math.floor(chunk.length / 16) * 16; if (!len) break;
    const siv = fit(await hash(dAlg, concat(dSalt, le32(seg))), dBlock);
    out.set(await aesCbcNoPad(secret, siv, chunk.subarray(0, len)), i);
  }
  return out.subarray(0, size);
}
