import { it, expect } from 'vitest';
import { existsSync, readFileSync } from 'node:fs';
import { key } from '../src/sheets/model';
import { Evaluator } from '../src/sheets/formula';
import { importXlsx } from '../src/sheets/xlsx';
import { importOds } from '../src/sheets/ods';

const files = { xlsx: '/tmp/obp/sx/lo/test.xlsx', ods: '/tmp/obp/sx/lo/test.ods' };
const check = (wb: any) => {
  const d = wb.sheets[0]; const e = new Evaluator(wb);
  expect(wb.sheets.map((s: any) => s.name)).toEqual(['Dane', 'Suma całkowita']);
  expect(d.cells[key(0, 0)].v).toBe('Towar'); expect(d.cells[key(0, 0)].s?.b).toBe(true);
  expect(d.cells[key(4, 0)].s?.color).toBe('#ff0000');
  expect(d.cells[key(1, 3)].f).toBe('B2*C2');
  expect(d.cells[key(1, 2)].s?.fmt).toContain('zł');
  expect(e.value(0, 4, 3)).toBeCloseTo(43.4);
  expect(d.cells[key(5, 3)].s?.fmt).toContain('%');
  expect(e.value(0, 7, 1)).toBe(42);
  expect(d.merges.length).toBe(1);
};
it.runIf(existsSync(files.xlsx))('importuje XLSX zapisany przez LibreOffice', async () => check(await importXlsx(readFileSync(files.xlsx))));
it.runIf(existsSync(files.ods))('importuje ODS zapisany przez LibreOffice', async () => check(await importOds(readFileSync(files.ods))));
