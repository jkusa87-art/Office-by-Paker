import { describe, it, expect } from 'vitest';
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { importOds, exportOds } from '../src/sheets/ods';

const f = '/tmp/ods/Oferty.ods';
describe.skipIf(!existsSync(f))('Oferty.ods – wierność', () => {
  it('obrazy, ramki, czcionki, wysokości wierszy', async () => {
    const wb = await importOds(readFileSync(f));
    const s0 = wb.sheets[0];
    expect(wb.sheets.length).toBe(6);
    expect(s0.images?.length).toBe(1);
    expect(s0.images![0].w).toBeGreaterThan(400);
    expect(Object.keys(s0.rowH ?? {}).length).toBeGreaterThan(5);
    const withBd = Object.values(s0.cells).filter((c) => c.s?.bd).length;
    expect(withBd).toBeGreaterThan(20);
    const fonts = new Set(Object.values(s0.cells).map((c) => c.s?.font).filter(Boolean));
    expect(fonts.has('Times New Roman')).toBe(true);
    const out = await exportOds(wb);
    writeFileSync('/tmp/ods/rt.ods', out);
    const wb2 = await importOds(out);
    expect(wb2.sheets[0].images?.length).toBe(1);
    expect(Object.values(wb2.sheets[0].cells).filter((c) => c.s?.bd).length).toBe(withBd);
    expect(wb2.sheets[0].rowH).toEqual(s0.rowH);
  });
});

import { importXlsx, exportXlsx } from '../src/sheets/xlsx';
describe.skipIf(!existsSync(f))('Oferty.ods → XLSX', () => {
  it('zapis do XLSX zachowuje obraz, ramki, czcionki, wysokości, ukryte wiersze', async () => {
    const wb = await importOds(readFileSync(f));
    wb.sheets[0].hidden = { 13: true };
    const x = await exportXlsx(wb); writeFileSync('/tmp/ods/rt.xlsx', x);
    const wb2 = await importXlsx(x);
    const a = wb.sheets[0], b = wb2.sheets[0];
    expect(b.images?.length).toBe(1);
    expect(Math.abs(b.images![0].w - a.images![0].w)).toBeLessThan(2);
    expect(Object.values(b.cells).filter((c) => c.s?.bd).length).toBe(Object.values(a.cells).filter((c) => c.s?.bd).length);
    expect(new Set(Object.values(b.cells).map((c) => c.s?.font).filter(Boolean)).has('Times New Roman')).toBe(true);
    expect(Object.keys(b.rowH ?? {}).length).toBeGreaterThan(5);
    expect(b.hidden).toEqual({ 13: true });
    expect(Object.values(b.cells).some((c) => c.s?.wrap)).toBe(true);
  });
});
