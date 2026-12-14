import { describe, it, expect } from 'vitest';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';
import { newWorkbook, setCell } from '../src/sheets/model';
import { writeFileSync } from 'node:fs';
describe('wykresy i zamrożenie w XLSX', () => {
  it('zapis i odczyt zachowuje wykres, tytuł i zamrożenie', async () => {
    const wb = newWorkbook(); const sh = wb.sheets[0];
    const rows = [['Miesiąc', 'Sprzedaż', 'Koszt'], ['Sty', 10, 4], ['Lut', 25, 8], ['Mar', 15, 6]];
    rows.forEach((r, i) => r.forEach((v, j) => setCell(sh, i, j, { v })));
    sh.charts = [{ id: 'a', type: 'column', title: 'Wyniki', r1: 0, c1: 0, r2: 3, c2: 2, x: 400, y: 60, w: 440, h: 300 }, { id: 'b', type: 'pie', title: '', r1: 0, c1: 0, r2: 3, c2: 1, x: 400, y: 400, w: 300, h: 240 }];
    sh.freeze = { rows: 1, cols: 1 };
    const bytes = await exportXlsx(wb);
    writeFileSync('/tmp/obp/chart_test.xlsx', bytes);
    const back = await importXlsx(bytes);
    const s = back.sheets[0];
    expect(s.freeze).toEqual({ rows: 1, cols: 1 });
    expect(s.charts?.length).toBe(2);
    expect(s.charts![0]).toMatchObject({ type: 'column', title: 'Wyniki', r1: 0, c1: 0, r2: 3, c2: 2 });
    expect(s.charts![1].type).toBe('pie');
    expect(Math.round(s.charts![0].w)).toBe(440);
    expect(Math.round(s.charts![0].x)).toBe(400);
  });
});
