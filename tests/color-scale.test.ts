import { it, expect } from 'vitest';
import { readFileSync, existsSync } from 'node:fs';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';
import { newWorkbook } from '../src/sheets/model';
import { scaleColor } from '../src/sheets/rules';

it('skala kolorów: interpolacja', () => {
  expect(scaleColor(['#000000', '#ffffff'], 5, 0, 10)).toBe('#808080');
  expect(scaleColor(['#ff0000', '#ffff00', '#00ff00'], 10, 0, 10)).toBe('#00ff00');
  expect(scaleColor(['#ff0000', '#ffff00', '#00ff00'], 0, 0, 10)).toBe('#ff0000');
});
it('skala kolorów: zapis i odczyt XLSX', async () => {
  const wb = newWorkbook(); wb.sheets[0].cells['0,0'] = { v: 1 };
  wb.sheets[0].scales = [{ r1: 0, c1: 0, r2: 3, c2: 0, colors: ['#f8696b', '#ffeb84', '#63be7b'] }];
  const back = await importXlsx(await exportXlsx(wb));
  expect(back.sheets[0].scales?.[0].colors).toEqual(['#f8696b', '#ffeb84', '#63be7b']);
});
it('skala z Excela (openpyxl)', async () => {
  const wb = await importXlsx(readFileSync('tests/fixtures/excel-like.xlsx'));
  expect(wb.sheets[0].scales?.[0].colors).toEqual(['#ffffff', '#63be7b']);
  expect(wb.sheets[0].cf?.length).toBe(1);
});

import { exportOds, importOds } from '../src/sheets/ods';
it('skala kolorów: ODS zapis/odczyt oraz plik z LibreOffice', async () => {
  const wb = newWorkbook(); wb.sheets[0].cells['0,0'] = { v: 1 };
  wb.sheets[0].scales = [{ r1: 0, c1: 0, r2: 3, c2: 0, colors: ['#f8696b', '#ffeb84', '#63be7b'] }];
  const back = await importOds(await exportOds(wb));
  expect(back.sheets[0].scales?.[0].colors).toEqual(['#f8696b', '#ffeb84', '#63be7b']);
  if (existsSync('/tmp/w/fid/e.ods')) { const lo = await importOds(readFileSync('/tmp/w/fid/e.ods')); expect(lo.sheets[0].scales?.[0].colors).toEqual(['#ffffff', '#63be7b']); }
});
