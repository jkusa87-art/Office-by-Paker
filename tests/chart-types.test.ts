import { describe, it, expect } from 'vitest';
import { writeFileSync, mkdirSync } from 'node:fs';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';
import * as ods from '../src/sheets/ods';
import { newWorkbook, setCell } from '../src/sheets/model';
import { chartSvg, readChartData } from '../src/sheets/chart';

const TYPES = ['bar', 'area', 'scatter'] as const;
function wb() {
  const w = newWorkbook(); const sh = w.sheets[0];
  [['x', 'y'], [1, 4], [2, 9], [3, 5], [5, 12]].forEach((r, i) => r.forEach((v, j) => setCell(sh, i, j, { v })));
  [['Miesiąc', 'Sprzedaż'], ['Sty', 10], ['Lut', 25], ['Mar', 15]].forEach((r, i) => r.forEach((v, j) => setCell(sh, i, 4 + j, { v })));
  sh.charts = TYPES.map((t, i) => ({ id: t, type: t, title: 'T-' + t, r1: 0, c1: t === 'scatter' ? 0 : 4, r2: t === 'scatter' ? 4 : 3, c2: t === 'scatter' ? 1 : 5, x: 400, y: 60 + i * 320, w: 440, h: 300 }));
  return w;
}
describe('nowe typy wykresów', () => {
  it('SVG rysuje wszystkie typy', () => {
    for (const t of TYPES) {
      const d = readChartData((r, c) => (r === 0 ? ['x', 'y'][c] : [[1, 4], [2, 9], [3, 5]][r - 1][c]), { r1: 0, c1: 0, r2: 3, c2: 1 });
      const svg = chartSvg({ type: t, title: 'x' }, d, 400, 300);
      expect(svg).toContain('<svg'); expect(svg.length).toBeGreaterThan(600);
    }
  });
  it('XLSX: zapis i odczyt', async () => {
    const bytes = await exportXlsx(wb());
    mkdirSync('/tmp/w', { recursive: true }); writeFileSync('/tmp/w/types.xlsx', bytes);
    const back = await importXlsx(bytes);
    expect(back.sheets[0].charts!.map((c) => c.type)).toEqual([...TYPES]);
  });
  it('ODS: zapis i odczyt', async () => {
    const f: any = (ods as any).exportOds ?? Object.values(ods).find((v: any) => /export/i.test(v?.name));
    const g: any = (ods as any).importOds ?? Object.values(ods).find((v: any) => /import/i.test(v?.name));
    const bytes = await f(wb());
    writeFileSync('/tmp/w/types.ods', bytes);
    const back = await g(bytes);
    expect(back.sheets[0].charts!.map((c: any) => c.type)).toEqual([...TYPES]);
  });
});
