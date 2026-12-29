import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
it('P07-068: numerical aggregation treats one-cell references as one-cell ranges',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 setCell(sh,0,0,{v:'100'});setCell(sh,1,0,{v:true});setCell(sh,2,0,{v:8});setCell(sh,3,0,{f:'1/0'});
 wb.names=[{name:'TextCell',ref:'Arkusz1!A1'}];
 const cases:[string,number|string][]=[
 ['SUM(A1,A2,A3)',8],['SUM(A1:A3)',8],['SUM(TextCell,A3)',8],
 ['AVERAGE(A1,A2,A3)',8],['MEDIAN(A1,A2,A3)',8],['PRODUCT(A1,A2,A3)',8],
 ['MIN(A1,A2,A3)',8],['MAX(A1,A2,A3)',8],['SUM(A4)','#DZIEL/0!'],
 ['SUM("100",TRUE,8)',109]];
 cases.forEach(([f],i)=>setCell(sh,i,1,{f}));
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);cases.forEach(([f,want],i)=>{
  const v=e.value(0,i,1);if(typeof want==='number')expect(v,f).toBe(want);else expect(String(v),f).toBe(want);
 });};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
});
