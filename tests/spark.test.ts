import { describe, it, expect } from 'vitest';
import { writeFileSync } from 'node:fs';
import { newWorkbook, setCell } from '../src/sheets/model';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';
import { exportOds, importOds } from '../src/sheets/ods';
import { sparkSvg } from '../src/sheets/rules';

describe('minigrafy', () => {
  const mk = () => {
    const wb = newWorkbook(); const sh = wb.sheets[0];
    [[1, 5, 3, 8], [4, 2, 6, 1]].forEach((r, i) => r.forEach((v, j) => setCell(sh, i, j, { v })));
    sh.spark = [
      { r1: 0, c1: 4, r2: 0, c2: 4, src: { r1: 0, c1: 0, r2: 0, c2: 3 }, type: 'line', color: '#2b6cb0' },
      { r1: 1, c1: 4, r2: 1, c2: 4, src: { r1: 1, c1: 0, r2: 1, c2: 3 }, type: 'column', color: '#c05621' },
    ];
    return wb;
  };
  it('svg', () => { expect(sparkSvg([1, 2, 3], 'line', '#000')).toContain('polyline'); expect(sparkSvg([1, 2], 'column', '#000')).toContain('<rect'); expect(sparkSvg([], 'line', '#000')).toBe(''); });
  it('XLSX round-trip', async () => {
    const b = await exportXlsx(mk()); writeFileSync('/tmp/w/spark.xlsx', b);
    const wb = await importXlsx(b);
    expect(wb.sheets[0].spark).toEqual(mk().sheets[0].spark);
  });
  it('ODS round-trip minigrafów i ochrony', async () => {
    const w = mk(); w.sheets[0].protect = true;
    const b = await exportOds(w); writeFileSync('/tmp/w/spark.ods', b);
    const wb = await importOds(b);
    expect(wb.sheets[0].spark).toEqual(mk().sheets[0].spark);
    expect(wb.sheets[0].protect).toBe(true);
  });
});
