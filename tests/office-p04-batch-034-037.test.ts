import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {normalizePage,defaultPage} from '../src/io/page';

function run(f:string, values:(string|number)[][]=[]){
  const wb=newWorkbook(),sh=wb.sheets[0];
  values.forEach((row,r)=>row.forEach((v,c)=>setCell(sh,r,c,{v})));
  setCell(sh,10,10,{f});
  return new Evaluator(wb).value(0,10,10);
}

it('P04-034 MATCH exact interprets comparison prefixes literally and respects escaped wildcards',()=>{
  const vals=[['Z'],['>A'],['AB'],['A*'],['Ax'],['a?'],['a~']];
  expect(run('MATCH(">A",A1:A7,0)',vals)).toBe(2);
  expect(run('MATCH("A~*",A1:A7,0)',vals)).toBe(4);
  expect(run('MATCH("A~?",A1:A7,0)',vals)).toBe(6);
  expect(run('MATCH("A~~",A1:A7,0)',vals)).toBe(7);
  expect(run('MATCH("a?",A1:A7,0)',vals)).toBe(3);
  expect(run('MATCH("a*",A1:A7,0)',vals)).toBe(3);
});

it('P04-035 MATCH rejects rectangular lookup ranges and unsupported modes',()=>{
  expect(String(run('MATCH(4,A1:B2,0)',[[1,2],[3,4]]))).toBe('#N/D!');
  expect(String(run('MATCH(2,A1:A3,2)',[[1],[2],[3]]))).toBe('#ARG!');
  expect(run('MATCH(2,A1:C1,0)',[[1,2,3]])).toBe(2);
  expect(run('MATCH(2,A1:A3,-1)',[[3],[2],[1]])).toBe(2);
});

it('P04-036 financial annuity calculations retain precision for tiny nonzero rates',()=>{
  expect(run('PMT(1E-18,12,1200)')).toBeCloseTo(-100,10);
  expect(run('FV(1E-18,12,-100,0)')).toBeCloseTo(1200,10);
  expect(run('PV(1E-18,12,-100,0)')).toBeCloseTo(1200,10);
  expect(run('PMT(0.01,12,1000)')).toBeCloseTo(-88.8487886783,8);
  expect(String(run('PMT(0,0,1000)'))).toBe('#DZIEL/0!');
});

it('P04-037 watermark never splits a supplementary Unicode character at the length limit',()=>{
  const base=defaultPage();
  const prefix='a'.repeat(59);
  expect(normalizePage({...base,watermark:prefix+'😀'}).watermark).toBe(prefix);
  expect(normalizePage({...base,watermark:'a'.repeat(58)+'😀Z'}).watermark).toBe('a'.repeat(58)+'😀');
});
