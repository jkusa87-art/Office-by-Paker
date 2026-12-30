import {it,expect} from 'vitest';
import {newWorkbook} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';

it('P11-021 N converts actual numeric and logical values, not numeric text, and propagates errors',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 sh.cells['0,0']={v:'123'};sh.cells['1,0']={v:true};sh.cells['2,0']={v:12.5};sh.cells['3,0']={f:'1/0'};
 ['N(A1)','N(A2)','N(A3)','N(A4)','N(A5)','N()','N(1,2)'].forEach((f,r)=>sh.cells[r+',1']={f});
 for(const copy of [wb,await importXlsx(await exportXlsx(wb)),await importOds(await exportOds(wb))]){
  const ev=new Evaluator(copy);
  expect([0,1,2,3,4,5,6].map(r=>String(ev.value(0,r,1)))).toEqual(['0','1','12.5','#DZIEL/0!','0','#ARG!','#ARG!']);
 }
});
it('P11-022 T retains literal text and errors, and returns empty text for other types',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 sh.cells['0,0']={v:'00123'};sh.cells['1,0']={v:false};sh.cells['2,0']={v:123};sh.cells['3,0']={f:'NA()'};
 ['T(A1)','T(A2)','T(A3)','T(A4)','T(A5)','T()','T("a","b")'].forEach((f,r)=>sh.cells[r+',1']={f});
 for(const copy of [wb,await importXlsx(await exportXlsx(wb)),await importOds(await exportOds(wb))]){
  const ev=new Evaluator(copy);
  expect([0,1,2,3,4,5,6].map(r=>String(ev.value(0,r,1)))).toEqual(['00123','','','#N/D!','','#ARG!','#ARG!']);
 }
});
