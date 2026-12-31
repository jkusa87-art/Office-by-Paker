import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
const calc=(f:string)=>{const wb=newWorkbook();setCell(wb.sheets[0],0,5,{f});return new Evaluator(wb).value(0,0,5);};

it('P19-037 CHOOSE handles array indices, selected ranges, bounds and native round trips',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 setCell(sh,0,0,{f:'CHOOSE({2,1;3,2},10,20,30)'});
 setCell(sh,0,3,{f:'CHOOSE(2,{1;2},{3;4})'});
 setCell(sh,0,5,{f:'CHOOSE({1,3},5,9)'});
 const check=(copy:typeof wb)=>{
  const e=new Evaluator(copy);
  expect([e.value(0,0,0),e.value(0,0,1),e.value(0,1,0),e.value(0,1,1)]).toEqual([20,10,30,20]);
  expect(e.arrayDims(0,0,0)).toEqual([2,2]);
  expect([e.value(0,0,3),e.value(0,1,3)]).toEqual([3,4]);
  expect(e.arrayDims(0,0,3)).toEqual([2,1]);
  expect(e.value(0,0,5)).toBe(5);expect(String(e.value(0,0,6))).toBe('#ARG!');
 };
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
 expect(calc('CHOOSE(1,42,1/0)')).toBe(42);
 expect(calc('SUM(CHOOSE(2,{1;2},{3;4}))')).toBe(7);
 expect(String(calc('CHOOSE(1,'+Array(255).fill('1').join(',')+')'))).toBe('#ARG!');
 expect(calc('CHOOSE(254,'+Array.from({length:254},(_,i)=>i+1).join(',')+')')).toBe(254);
});
it('P19-038 LARGE and SMALL reject invalid arity instead of ignoring extra arguments',()=>{
 expect(calc('LARGE({1,5,3},2)')).toBe(3);expect(calc('SMALL({1,5,3},2)')).toBe(3);
 for(const fn of ['LARGE','SMALL']){
  expect(String(calc(fn+'({1,5,3},2,99)'))).toBe('#ARG!');
  expect(String(calc(fn+'({1,5,3})'))).toBe('#ARG!');
  expect(String(calc(fn+'({1,5,3},0)'))).toBe('#LICZBA!');
 }
});
it('P19-039 ROUND family refuses additional or missing required arguments while keeping optional precision',()=>{
 for(const fn of ['ROUND','ROUNDUP','ROUNDDOWN']){
  expect(String(calc(fn+'(2.54,1,99)'))).toBe('#ARG!');
  expect(String(calc(fn+'()'))).toBe('#ARG!');
  // An omitted first token is a parser error, not a valid call with zero arguments.
  expect(String(calc(fn+'(,2)'))).toBe('#BŁĄD!');
 }
 expect(calc('ROUND(2.54,1)')).toBe(2.5);expect(calc('ROUNDUP(2.54,1)')).toBe(2.6);
 expect(calc('ROUNDDOWN(2.54,1)')).toBe(2.5);expect(calc('ROUND(2.54)')).toBe(3);
});
