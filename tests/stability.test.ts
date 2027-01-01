import { expect, it, vi } from 'vitest';
import PakerZip from '../src/io/paker-zip.mjs';
import { packageImage } from '../src/io/package-image';
import { buildPivot } from '../src/sheets/pivot';
import { colName, newWorkbook, parseAddr } from '../src/sheets/model';
import { Evaluator, isErr } from '../src/sheets/formula';
import { cellsToRects } from '../src/sheets/rules';

it('shares decompression of repeated images and respects replacement', async () => {
  const zip = new PakerZip();
  zip.file('a.png',new Uint8Array([1]));
  const spy = vi.spyOn(zip.file('a.png')!, 'async');
  const [a,b] = await Promise.all([packageImage(zip,'a.png'),packageImage(zip,'./a.png')]);
  expect(a).toBe(b);
  expect(spy).toHaveBeenCalledTimes(1);
  zip.file('a.png',new Uint8Array([2]));
  expect(await packageImage(zip,'a.png')).not.toBe(a);
});
it('rejects invalid addresses before allocating rows', () => {
  expect(parseAddr('XFD1048576')).toEqual({r:1048575,c:16383});
  for (const bad of ['XFE1','A0','B1048577']) expect(parseAddr(bad)).toBeNull();
  expect(colName(Infinity)).toBe('');
});
it('bounds large formula matrices and outer products', () => {
  const wb = newWorkbook();
  wb.sheets[0].cells['0,0'] = { f:'SUM(B1:Z1048576)' };
  wb.sheets[0].cells['1,0'] = { f:'SEQUENCE(2000,1)+SEQUENCE(1,2000)' };
  const ev = new Evaluator(wb);
  for (const r of [0,1]) expect(isErr(ev.value(0,r,0))).toBe(true);
});
it('handles large validation blocks and pivot groups without argument spreading', () => {
  const cells = Array.from({length:150000},(_,i):[number,number] => [i,0]);
  expect(cellsToRects(cells)).toEqual([{r1:0,c1:0,r2:149999,c2:0}]);
  expect(buildPivot([['a','b'],...cells], {rowField:1,colField:null,valField:0,fn:'max'})[1][1]).toBe(149999);
});
it('keeps pivot keys distinct and limits oversized cross-products', () => {
  const spec = {rowField:0,colField:1,valField:2,fn:'sum' as const};
  const rows = buildPivot([['a','b','c'],['x\u0001y','z',1],['x','y\u0001z',2]],spec);
  expect(rows.slice(1,3).flatMap(r => r.slice(1,3)).filter(Boolean).sort()).toEqual([1,2]);
  expect(() => buildPivot(Array.from({length:1010},(_,i) => [i,i,i]),spec)).toThrow('milion');
});
it('aggregates large numeric arrays without call stack overflow', () => {
  const wb = newWorkbook();
  const formulas = ['MIN','MAX','PRODUCT','SUMSQ','VARP'];
  formulas.forEach((name,i) => { wb.sheets[0].cells[i+',0'] = {f:name+'(SEQUENCE(400,200,1,0),SEQUENCE(400,200,1,0))'}; });
  const ev = new Evaluator(wb);
  expect(formulas.map((_,i) => ev.value(0,i,0))).toEqual([1,1,1,160000,0]);
});
