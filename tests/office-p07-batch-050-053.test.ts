import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
async function verify(cases:[string,number|string][],setup?:(wb:ReturnType<typeof newWorkbook>)=>void){
 const wb=newWorkbook();setup?.(wb);cases.forEach(([f],r)=>setCell(wb.sheets[0],r,4,{f}));
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);cases.forEach(([f,want],r)=>{
  expect(copy.sheets[0].cells[r+',4']?.f).toBe(f);
  const v=e.value(0,r,4);if(typeof want==='number'){
   if(want===0)expect(v,f).toBe(0);
   else {expect(typeof v,f).toBe('number');expect((v as number)/want,f).toBeCloseTo(1,8);}
  }else expect(String(v),f).toBe(want);
 });};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P07-050 beta distribution density and CDF on bounded intervals',async()=>{
 await verify([['BETA.DIST(0.5,2,2,TRUE)',0.5],['BETA.DIST(0.5,2,2,FALSE)',1.5],
 ['BETADIST(0.5,2,3)',0.6875],['BETA.DIST(3,2,2,FALSE,2,4)',0.75],
 ['BETA.DIST(2,1,2,FALSE,2,4)',1],['BETA.DIST(4,2,2,TRUE,2,4)',1],
 ['BETA.DIST(1E-200,0.5,1,TRUE)',1e-100],['BETA.DIST(2,2,2,TRUE)','#LICZBA!'],
 ['BETA.DIST(0.5,0,2,TRUE)','#LICZBA!']]);
});
it('P07-051 inverse beta distribution with interval scaling and validation',async()=>{
 await verify([['BETA.INV(0.5,2,2)',0.5],['BETAINV(0.75,1,2)',0.5],
 ['BETA.INV(0.5,2,2,2,4)',3],['BETA.INV(1,2,2,2,4)',4],
 ['BETA.INV(1E-100,0.5,1)',1e-200],['BETA.INV(0,2,2)','#LICZBA!'],
 ['BETA.INV(0.5,2,2,4,2)','#LICZBA!']]);
});
it('P07-052 Student t distribution supports density and one/two tails',async()=>{
 await verify([['T.DIST(1,1,TRUE)',0.75],['T.DIST(-1,1,TRUE)',0.25],
 ['T.DIST(1,1,FALSE)',1/(2*Math.PI)],['T.DIST.RT(-1,1)',0.75],
 ['T.DIST.2T(1,1)',0.5],['TDIST(1,1,2)',0.5],['T.DIST.RT(0,5)',0.5],
 ['T.DIST.RT(1E100,1)',1e-100/Math.PI],['T.DIST.2T(-1,1)','#LICZBA!'],
 ['TDIST(1,1,3)','#LICZBA!'],['T.DIST(1,0,TRUE)','#LICZBA!']]);
});
it('P07-053 F distribution supports density and direct survival probability',async()=>{
 await verify([['F.DIST(1,2,2,TRUE)',0.5],['F.DIST(1,2,2,FALSE)',0.25],
 ['F.DIST.RT(1,2,2)',0.5],['FDIST(1,2,2)',0.5],
 ['F.DIST.RT(1E100,2,2)',1e-100],['F.DIST(0,2,4,FALSE)',1],
 ['F.DIST(0,4,4,FALSE)',0],['F.DIST.RT(0,2,2)',1],
 ['F.DIST(-1,2,2,TRUE)','#LICZBA!'],['F.DIST.RT(1,0,2)','#LICZBA!']]);
});
