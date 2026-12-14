import { describe, it, expect } from 'vitest';
import { readFileSync, existsSync } from 'node:fs';
import { decryptOoxml, isCfb, WrongPassword } from '../src/io/crypto';
import { importXlsx } from '../src/sheets/xlsx';
const f = '/tmp/enc/enc_test.xlsx';
describe.skipIf(!existsSync(f))('pliki z hasłem', () => {
  const buf = () => { const b = readFileSync(f); return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer; };
  it('rozpoznaje kontener i odszyfrowuje', async () => {
    expect(isCfb(buf())).toBe(true);
    const zip = await decryptOoxml(buf(), 'hasło123');
    expect(zip[0]).toBe(0x50);
    const wb = await importXlsx(zip.buffer.slice(zip.byteOffset, zip.byteOffset + zip.byteLength) as ArrayBuffer);
    expect(wb.sheets.length).toBeGreaterThan(0);
  }, 30000);
  it('odrzuca złe hasło', async () => { await expect(decryptOoxml(buf(), 'zle')).rejects.toBeInstanceOf(WrongPassword); }, 30000);
});
