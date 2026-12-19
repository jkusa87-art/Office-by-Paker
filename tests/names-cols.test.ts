import { describe, it, expect } from 'vitest';
import { writeFileSync } from 'node:fs';
import { newWorkbook, setCell } from '../src/sheets/model';
import { Evaluator } from '../src/sheets/formula';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';
import { exportOds, importOds } from '../src/sheets/ods';

function mk() {
  const wb = newWorkbook(); const sh = wb.sheets[0];
  [[1, 10], [2, 20], [3, 30]].forEach((r, i) => r.forEach((v, j) => setCell(sh, i, j, { v })));
  setCell(sh, 0, 3, { f: 'SUM(Przychody)' }); setCell(sh, 1, 3, { f: 'Stawka*2' });
  wb.names = [{ name: 'Przychody', ref: "'Arkusz1'!$B$1:$B$3" }, { name: 'Stawka', ref: 'A2' }];
  sh.hiddenCols = { 2: true }; sh.colW[1] = 150;
  return wb;
}
const check = (wb: any) => {
  const ev = new Evaluator(wb);
  expect(ev.value(0, 0, 3)).toBe(60); expect(ev.value(0, 1, 3)).toBe(4);
  expect(wb.sheets[0].hiddenCols).toEqual({ 2: true });
  expect(wb.names.map((n: any) => n.name).sort()).toEqual(['Przychody', 'Stawka']);
};
describe('nazwane zakresy i ukryte kolumny', () => {
  it('formuły z nazwami', () => check(mk()));
  it('nieznana nazwa', () => { const wb = mk(); setCell(wb.sheets[0], 5, 0, { f: 'Brak+1' }); expect(String(new Evaluator(wb).value(0, 5, 0))).toBe('#NAZWA?'); });
  it('XLSX', async () => { const b = await exportXlsx(mk()); writeFileSync('/tmp/w/names.xlsx', b); check(await importXlsx(b)); });
  it('ODS', async () => { const b = await exportOds(mk()); writeFileSync('/tmp/w/names.ods', b); check(await importOds(b)); });
});

it('ODS retains hidden rows and columns beyond populated cells', async () => {
  const wb = newWorkbook();
  wb.sheets[0].cells['0,0'] = {v:7};
  wb.sheets[0].hidden = {12:true};
  wb.sheets[0].hiddenCols = {8:true};
  const sheet = (await importOds(await exportOds(wb))).sheets[0];
  expect(sheet.hidden).toEqual({12:true});
  expect(sheet.hiddenCols).toEqual({8:true});
});
