import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';

it('P02-054 follow-up: forward spill-child dependencies keep anchor and children coherent, including both file formats',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 setCell(sh,0,0,{f:'SEQUENCE(2,1,IF(B2=0,1,9))'});
 setCell(sh,0,1,{f:'SEQUENCE(2,1,7)'});
 const check=(copy:typeof wb)=>{
  const e=new Evaluator(copy);
  expect(e.value(0,0,0)).toBe(9);expect(e.value(0,1,0)).toBe(10);
  expect(e.value(0,0,1)).toBe(7);expect(e.value(0,1,1)).toBe(8);
  expect(e.arrayDims(0,0,0)).toEqual([2,1]);
 };
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
});
it('P02-054 follow-up: several forward dependencies and a backward dependency resolve without order-dependent cache',()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 setCell(sh,0,0,{f:'SEQUENCE(2,1,B2)'});
 setCell(sh,0,1,{f:'SEQUENCE(2,1,C2)'});
 setCell(sh,0,2,{f:'SEQUENCE(2,1,7)'});
 setCell(sh,0,3,{f:'SEQUENCE(2,1,A2)'});
 const e=new Evaluator(wb);
 expect([0,1,2,3].map(c=>e.value(0,0,c))).toEqual([9,8,7,10]);
 expect([0,1,2,3].map(c=>e.value(0,1,c))).toEqual([10,9,8,11]);
});
it('P02-054 follow-up: non-convergent child dependency reports an error without corrupting unrelated arrays',()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 setCell(sh,0,0,{f:'SEQUENCE(2,1,B2)'});
 setCell(sh,0,1,{f:'SEQUENCE(2,1,A2)'});
 setCell(sh,0,3,{f:'SEQUENCE(2,1,21)'});
 const e=new Evaluator(wb);
 expect(String(e.value(0,0,0))).toBe('#BŁĄD!');
 expect(String(e.value(0,0,1))).toBe('#BŁĄD!');
 expect(e.arrayDims(0,0,0)).toBeNull();expect(e.value(0,1,0)).toBeNull();
 expect(e.value(0,0,3)).toBe(21);expect(e.value(0,1,3)).toBe(22);
});
