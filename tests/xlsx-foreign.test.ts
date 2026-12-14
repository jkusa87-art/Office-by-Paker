import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';

describe('plik z obcymi wykresami (zewnętrzny)', () => {
  it('round trip', async () => {
    const wb = await importXlsx(readFileSync('tests/fixtures/obce-wykresy.xlsx'));
    const sh = wb.sheets[0];
    sh.name = 'Nowe dane';
    const out = await exportXlsx(wb); 
    const again = await importXlsx(out);
    const twice = await exportXlsx(again);
    expect(again.sheets[0].foreign?.length).toBe(sh.foreign!.length);
    expect(Object.keys((await JSZip.loadAsync(twice)).files).filter((n) => /charts\/.*\.xml$/.test(n)).length).toBe(6);
  });
});
