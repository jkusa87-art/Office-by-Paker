import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
it('P07-067 RATE solves annuity rates, checks residuals and preserves formulas in XLSX/ODS',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 const cases:[string,number|string][]=[
 ['RATE(1,0,-100,110)',0.1],['RATE(12,-100,1200)',0],
 ['RATE(12,PMT(0.01,12,1000),1000)',0.01],
 ['RATE(12,PMT(-0.02,12,1000,0,1),1000,0,1,-0.01)',-0.02],
 ['RATE(12,100,1000)','#LICZBA!'],['RATE(0,-100,1000)','#LICZBA!'],
 ['RATE(12,-100,1000,0,2)','#LICZBA!'],['RATE(1,-100,100,0,1)','#LICZBA!'],
 ['RATE(2,-100,100,0,1,1e20)','#LICZBA!'],['RATE(1,100,-100,-100,0,-0.9999999999999)','#LICZBA!']];
 cases.forEach(([f],i)=>setCell(sh,i,0,{f}));
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);cases.forEach(([f,want],i)=>{
  expect(copy.sheets[0].cells[i+',0']?.f).toBe(f);
  const v=e.value(0,i,0);if(typeof want==='number'){expect(typeof v,f).toBe('number');expect(v,f).toBeCloseTo(want,9);}else expect(String(v),f).toBe(want);
 });};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
});
