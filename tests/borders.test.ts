import { describe, it, expect } from 'vitest';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';
import { exportOds, importOds } from '../src/sheets/ods';
import type { Workbook } from '../src/sheets/model';

const wb = (): Workbook => ({ sheets: [{ name: 'A', colW: {}, merges: [], cells: {
  '0,0': { v: 1, s: { bd: 'tblr', bw: 'thick', bc: '#c00000' } },
  '1,0': { v: 2, s: { bd: 'b', bw: 'medium' } },
  '2,0': { v: 3, s: { bd: 'lr', bc: '#2b6cb0' } },
  '3,0': { v: 4, s: { bd: 't' } },
} }] });
const norm = (w: Workbook) => Object.entries(w.sheets[0].cells).map(([k, c]) => [k, [...(c.s?.bd ?? '')].sort().join(''), c.s?.bw ?? '', c.s?.bc ?? '']).sort();

describe('grubość i kolor ramek', () => {
  it('XLSX', async () => { expect(norm(await importXlsx(await exportXlsx(wb())))).toEqual(norm(wb())); });
  it('ODS', async () => { expect(norm(await importOds(await exportOds(wb())))).toEqual(norm(wb())); });
});
