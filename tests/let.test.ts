import { describe, it, expect } from 'vitest';
import { newWorkbook, setCell } from '../src/sheets/model';
import { Evaluator, xlLet } from '../src/sheets/formula';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';

describe('LET', () => {
  const mk = () => {
    const wb = newWorkbook(); const sh = wb.sheets[0];
    setCell(sh, 0, 0, { v: 5 });
    setCell(sh, 0, 1, { f: 'LET(x,A1*2,y,x+1,x*y)' });
    setCell(sh, 1, 1, { f: 'LET(a,10,LET(a,3,a)+a)' });
    setCell(sh, 2, 1, { f: 'ZMIENNA(t,"ab",t&t)' });
    setCell(sh, 3, 1, { f: 'a+1' });
    return wb;
  };
  it('liczy', () => {
    const ev = new Evaluator(mk());
    expect(ev.value(0, 0, 1)).toBe(110);
    expect(ev.value(0, 1, 1)).toBe(13);
    expect(ev.value(0, 2, 1)).toBe('abab');
    expect(String(ev.value(0, 3, 1))).toBe('#NAZWA?');
  });
  it('xlLet', () => {
    expect(xlLet('LET(x,A1*2,x+1)')).toBe('_xlfn.LET(_xlpm.x,A1*2,_xlpm.x+1)');
  });
  it('XLSX round-trip', async () => {
    const wb = await importXlsx(await exportXlsx(mk()));
    expect(new Evaluator(wb).value(0, 0, 1)).toBe(110);
    expect(wb.sheets[0].cells['0,1'].f).toBe('LET(x,A1*2,y,x+1,x*y)');
  });
});
