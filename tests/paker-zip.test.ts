// @vitest-environment node
import { describe, expect, it } from 'vitest';
import zlib from 'node:zlib';
import JSZip from 'jszip';
import PakerZip, { crc32, deflate, inflate } from '../src/io/paker-zip.mjs';

// Własny ZIP porównany z niezależną biblioteką (tylko w testach) i z zlib.
let z = 11; const los = (n: number) => { z = (Math.imul(z, 1103515245) + 12345) >>> 0; return (z >>> 8) % n; };
const dane = (n: number, rodzaj: number) => {
  const d = new Uint8Array(n);
  for (let i = 0; i < n;) {
    if (rodzaj === 3 && i > 300) { const od = 1 + los(Math.min(i, 40000)), l = Math.min(n - i, 3 + los(300)); for (let k = 0; k < l; k++, i++) d[i] = d[i - od]; }
    else d[i++] = rodzaj === 0 ? los(256) : rodzaj === 1 ? 65 + los(4) : rodzaj === 2 ? 7 : 32 + los(60);
  }
  return d;
};
const te = new TextEncoder(), rowne = (a: Uint8Array, b: Uint8Array) => Buffer.compare(a, b) === 0;

describe('własny ZIP', () => {
  it('kompresuje i rozpakowuje zgodnie z zlib', () => {
    let nasze = 0, wzor = 0;
    for (let i = 0; i < 400; i++) {
      const d = dane(i < 100 ? i : los(i % 20 ? 4000 : 150000), i % 5), m = deflate(d), w = zlib.deflateRawSync(d); nasze += m.length; wzor += w.length;
      expect(rowne(zlib.inflateRawSync(m), d)).toBe(true); expect(rowne(inflate(m), d)).toBe(true); expect(rowne(inflate(w), d)).toBe(true);
      expect(rowne(inflate(zlib.deflateRawSync(d, { strategy: zlib.constants.Z_FIXED })), d)).toBe(true); expect(crc32(d)).toBe((zlib as any).crc32(d));
    }
    expect(nasze).toBeLessThan(wzor * 1.03);
  });
  it('czyta i zapisuje te same pozycje co niezależna biblioteka', async () => {
    const czesci: [string, string | Uint8Array][] = [['mimetype', 'application/vnd.oasis.opendocument.text'], ['content.xml', '<a>' + 'zażółć gęślą jaźń 😀 '.repeat(5000) + '</a>'], ['Pictures/żółw.png', dane(50000, 0)], ['puste.txt', ''], ['bom.xml', '\ufeff<x/>'], ['a b%20c.xml', dane(70000, 3)]];
    const nasz = new PakerZip(), obcy = new JSZip();
    for (const [n, d] of czesci) { const o = n === 'mimetype' ? { compression: 'STORE' as const } : {}; nasz.file(n, d, o); obcy.file(n, d, o); }
    nasz.file('b64.bin', 'AAEC/w==', { base64: true }); obcy.file('b64.bin', 'AAEC/w==', { base64: true });
    const a = await nasz.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }), b = await obcy.generateAsync({ type: 'uint8array', compression: 'DEFLATE', streamFiles: true });
    expect(new TextDecoder().decode(a.subarray(30, 77))).toBe('mimetypeapplication/vnd.oasis.opendocument.text'); // pierwszy i bez kompresji
    const [n1, o1, n2] = [await PakerZip.loadAsync(a), await JSZip.loadAsync(a, { checkCRC32: true }), await PakerZip.loadAsync(b)];
    for (const n of [...czesci.map((c) => c[0]), 'b64.bin']) {
      const w = await obcy.file(n)!.async('uint8array');
      for (const s of [n1, n2]) { expect(rowne(await s.file(n)!.async('uint8array'), w)).toBe(true); expect(await s.file(n)!.async('base64')).toBe(Buffer.from(w).toString('base64')); }
      expect(rowne(await o1.file(n)!.async('uint8array'), w)).toBe(true); expect(await n1.file(n)!.async('string')).toBe(await o1.file(n)!.async('string'));
    }
    expect(Object.keys(n1.files)).toEqual([...czesci.map((c) => c[0]), 'b64.bin']);
  });
  it('podmienia pozycję w miejscu, pomija foldery i zna ścieżki', async () => {
    const o = new JSZip(); o.file('word/document.xml', 'stary'); o.file('word/x.xml', 'x'); const s = await PakerZip.loadAsync(await o.generateAsync({ type: 'arraybuffer' }));
    expect(s.file('word/')).toBeNull(); expect(s.file('brak')).toBeNull(); s.file('word/document.xml', Promise.resolve('nowy'));
    const w = await PakerZip.loadAsync(new Blob([await s.generateAsync({ type: 'uint8array' })]));
    expect(await w.file('word/document.xml')!.async('string')).toBe('nowy'); expect(Object.keys(w.files)).toEqual(['word/document.xml', 'word/x.xml']);
    const q = new JSZip(); q.file('a/../../zly.txt', 'z'); expect(Object.keys((await PakerZip.loadAsync(await q.generateAsync({ type: 'uint8array' }))).files).some((n) => n.includes('..'))).toBe(false);
  });
  it('czyta archiwum z danymi z przodu i z komentarzem', async () => {
    const o = new JSZip(); o.file('a.txt', 'ala'); const b = await o.generateAsync({ type: 'uint8array', comment: 'komentarz' });
    const s = await PakerZip.loadAsync(Uint8Array.from([...te.encode('śmieci z przodu'), ...b])); expect(await s.file('a.txt')!.async('string')).toBe('ala');
  });
  it('czyta ZIP64', async () => {
    const nz = te.encode('a.txt'), d = te.encode('ala ma kota'), l = Buffer.alloc(30 + 5), c = Buffer.alloc(46 + 5 + 28), k = Buffer.alloc(56 + 20 + 22);
    l.writeUInt32LE(0x04034b50, 0); l.writeUInt16LE(5, 26); l.set(nz, 30);
    c.writeUInt32LE(0x02014b50, 0); c.writeUInt32LE(0xffffffff, 20); c.writeUInt32LE(0xffffffff, 24); c.writeUInt16LE(5, 28); c.writeUInt16LE(28, 30); c.writeUInt32LE(0xffffffff, 42); c.set(nz, 46);
    c.writeUInt16LE(1, 51); c.writeUInt16LE(24, 53); c.writeBigUInt64LE(11n, 55); c.writeBigUInt64LE(11n, 63); c.writeBigUInt64LE(0n, 71);
    const spis = l.length + d.length, kon = spis + c.length; k.writeUInt32LE(0x06064b50, 0); k.writeBigUInt64LE(44n, 4); k.writeBigUInt64LE(1n, 24); k.writeBigUInt64LE(1n, 32); k.writeBigUInt64LE(BigInt(c.length), 40); k.writeBigUInt64LE(BigInt(spis), 48);
    k.writeUInt32LE(0x07064b50, 56); k.writeBigUInt64LE(BigInt(kon), 64); k.writeUInt32LE(1, 72); k.writeUInt32LE(0x06054b50, 76); k.writeUInt16LE(65535, 84); k.writeUInt16LE(65535, 86); k.writeUInt32LE(0xffffffff, 88); k.writeUInt32LE(0xffffffff, 92);
    expect(await (await PakerZip.loadAsync(Buffer.concat([l, d, c, k]))).file('a.txt')!.async('string')).toBe('ala ma kota');
  });
  it('odrzuca uszkodzone dane bez zawieszenia', async () => {
    const o = new JSZip(); o.file('a.txt', dane(30000, 4)); o.file('b.txt', 'cały'); const b = await o.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    for (const zly of [new Uint8Array(0), te.encode('to nie zip'), b.slice(0, b.length - 30), b.slice(0, 500)]) await expect(PakerZip.loadAsync(zly)).rejects.toThrow('ZIP');
    const c = b.slice(); c.fill(255, 200, 260); const s = await PakerZip.loadAsync(c);
    await expect(s.file('a.txt')!.async('string').then((t) => { if (t.length) throw new Error('ZIP inna treść'); })).rejects.toThrow('ZIP'); expect(await s.file('b.txt')!.async('string')).toBe('cały');
    const szyfr = b.slice(), v = new DataView(szyfr.buffer), spis = v.getUint32(szyfr.length - 6, true); v.setUint16(spis + 8, v.getUint16(spis + 8, true) | 1, true); await expect(PakerZip.loadAsync(szyfr)).rejects.toThrow('zaszyfrowane');
  });
  it('nie rozpakowuje więcej niż limit', async () => {
    const o = new JSZip(); o.file('bomba', new Uint8Array(5_000_000)); const s = await PakerZip.loadAsync(await o.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
    await expect(s.file('bomba')!.async('uint8array', 256)).rejects.toThrow('za dużo danych'); expect(() => inflate(deflate(new Uint8Array(1000)), 999)).toThrow('za dużo danych');
  });
});
