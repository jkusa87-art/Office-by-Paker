import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
async function verify(cases:[string,number|string][],setup?:(wb:ReturnType<typeof newWorkbook>)=>void){
 const wb=newWorkbook();setup?.(wb);cases.forEach(([f],r)=>setCell(wb.sheets[0],r,4,{f}));
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);cases.forEach(([f,want],r)=>{
  expect(copy.sheets[0].cells[r+',4']?.f).toBe(f);
  const v=e.value(0,r,4);if(typeof want==='number')expect(v,f).toBeCloseTo(want,9);else expect(String(v),f).toBe(want);
 });};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P07-041 binomial interval probability avoids subtracting nearly equal cumulative probabilities',async()=>{
 await verify([['BINOM.DIST.RANGE(10,0.5,3,4)',330/1024],['BINOM.DIST.RANGE(10,0.5,3)',120/1024],
 ['BINOM.DIST.RANGE(10,0.5,0,10)',1],['BINOM.DIST.RANGE(3,0,0)',1],
 ['BINOM.DIST.RANGE(3,1,1,2)',0],['BINOM.DIST.RANGE(3,1,1,3)',1],
 ['BINOM.DIST.RANGE(3,0.5,2,1)','#LICZBA!'],['BINOM.DIST.RANGE(3,0.5,4)','#LICZBA!']]);
 const wb=newWorkbook();setCell(wb.sheets[0],0,0,{f:'BINOM.DIST.RANGE(100,0.5,100)'});
 const v=new Evaluator(wb).value(0,0,0);expect(typeof v).toBe('number');expect((v as number)/2**-100).toBeCloseTo(1,10);
});
it('P07-042 PROB validates matching probabilities and computes inclusive ranges across XLSX/ODS',async()=>{
 await verify([['PROB(A1:A4,B1:B4,2)',0.1],['PROB(A1:A4,B1:B4,1,3)',0.8],
 ['PROB(A1:A4,B1:B4)',1],['PROB(A1:A4,B1:B3,2)','#N/D!'],['PROB(A1:A3,B1:B3,2)','#LICZBA!'],
 ['PROB(A1:A4,C1:C4,2)','#LICZBA!']],wb=>{
 const sh=wb.sheets[0];[0,1,2,3].forEach((v,i)=>setCell(sh,i,0,{v}));
 [0.2,0.3,0.1,0.4].forEach((v,i)=>setCell(sh,i,1,{v}));
 [0,0.3,0.3,0.4].forEach((v,i)=>setCell(sh,i,2,{v}));
 });
});
