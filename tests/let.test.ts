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

describe('LAMBDA i funkcje pochodne', () => {
  const run = (f: string, setup?: (sh: any) => void) => {
    const wb = newWorkbook(); const sh = wb.sheets[0];
    [[1, 2, 3], [4, 5, 6]].forEach((r, i) => r.forEach((v, j) => setCell(sh, i, j, { v })));
    setup?.(sh); setCell(sh, 5, 0, { f }); const ev = new Evaluator(wb);
    return { ev, wb };
  };
  it('wywołanie bezpośrednie', () => { expect(run('LAMBDA(x,y,x+y)(3,4)').ev.value(0, 5, 0)).toBe(7); });
  it('LAMBDA w LET', () => { expect(run('LET(f,LAMBDA(x,x*2),f(5)+f(1))').ev.value(0, 5, 0)).toBe(12); });
  it('REDUCE', () => { expect(run('REDUCE(0,A1:C2,LAMBDA(a,v,a+v))').ev.value(0, 5, 0)).toBe(21); });
  it('MAP (rozlew)', () => {
    const { ev } = run('MAP(A1:C2,LAMBDA(v,v*10))');
    expect(ev.value(0, 5, 0)).toBe(10); expect(ev.value(0, 5, 2)).toBe(30); expect(ev.value(0, 6, 1)).toBe(50);
  });
  it('SCAN, BYROW, BYCOL, MAKEARRAY', () => {
    expect(run('SCAN(0,A1:C1,LAMBDA(a,v,a+v))').ev.value(0, 5, 2)).toBe(6);
    const b = run('BYROW(A1:C2,LAMBDA(r,SUM(r)))').ev; expect(b.value(0, 5, 0)).toBe(6); expect(b.value(0, 6, 0)).toBe(15);
    expect(run('BYCOL(A1:C2,LAMBDA(c,MAX(c)))').ev.value(0, 5, 2)).toBe(6);
    expect(run('MAKEARRAY(2,2,LAMBDA(i,j,i*10+j))').ev.value(0, 6, 1)).toBe(22);
  });
  it('błędy', () => {
    expect(String(run('LAMBDA(x,x)(1,2)').ev.value(0, 5, 0))).toBe('#ARG!');
    expect(String(run('LAMBDA(x,x)').ev.value(0, 5, 0))).toBe('#ARG!');
  });
  it('XLSX', async () => {
    expect(xlLet('LAMBDA(x,y,x+y)(3,4)')).toBe('_xlfn.LAMBDA(_xlpm.x,_xlpm.y,_xlpm.x+_xlpm.y)(3,4)');
    const { wb } = run('REDUCE(0,A1:C2,LAMBDA(a,v,a+v))');
    const back = await importXlsx(await exportXlsx(wb));
    expect(back.sheets[0].cells['5,0'].f).toBe('REDUCE(0,A1:C2,LAMBDA(a,v,a+v))');
    expect(new Evaluator(back).value(0, 5, 0)).toBe(21);
  });
});

import { describe as d2, it as i2, expect as e2 } from 'vitest';
import { newWorkbook as nw2, setCell as sc2 } from '../src/sheets/model';
import { Evaluator as Ev2 } from '../src/sheets/formula';
d2('polskie nazwy funkcji', () => {
  i2('REDUKUJ i MAPUJ', () => {
    const wb = nw2(); const sh = wb.sheets[0];
    [1, 2, 3].forEach((v, i) => sc2(sh, i, 0, { v }));
    sc2(sh, 0, 2, { f: 'REDUKUJ(0,A1:A3,LAMBDA(a,b,a+b))' });
    e2(new Ev2(wb).value(0, 0, 2)).toBe(6);
  });
});
