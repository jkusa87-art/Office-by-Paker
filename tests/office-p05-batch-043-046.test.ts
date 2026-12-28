import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';

async function verify(cases:[string,number|string][]){
 const wb=newWorkbook();cases.forEach(([f],i)=>setCell(wb.sheets[0],i,0,{f}));
 const check=(copy:typeof wb)=>{
  const ev=new Evaluator(copy);
  for (const [i,[f,want]] of cases.entries()){
   expect(copy.sheets[0].cells[i+',0']?.f,f).toBe(f);
   const got=ev.value(0,i,0);
   if(typeof want==='string')expect(String(got),f).toBe(want);
   else if(want===0)expect(got,f).toBe(0);
   else {expect(typeof got,f).toBe('number');expect((got as number)/want,f).toBeCloseTo(1,12);}
  }
 };
 check(wb); check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P05-043 COMBINA counts repeated combinations',async()=>{
 await verify([['COMBINA(4,3)',20],['COMBINA(10,3)',220],['COMBINA(4.9,3.8)',20],['COMBINA(0,0)',1],['COMBINA(2,3)','#LICZBA!'],['COMBINA(1/0,1)','#DZIEL/0!']]);
});
it('P05-044 exponential distribution density and CDF, legacy alias',async()=>{
 await verify([['EXPON.DIST(0.2,10,TRUE)',-Math.expm1(-2)],['EXPON.DIST(0.2,10,FALSE)',10*Math.exp(-2)],['EXPONDIST(0,10,FALSE)',10],['EXPON.DIST(1E-20,1,TRUE)',1e-20],['EXPON.DIST(-1,1,TRUE)','#LICZBA!'],['EXPON.DIST(1,0,TRUE)','#LICZBA!']]);
});
it('P05-045 CEILING.PRECISE and ISO.CEILING aliases use positive significance',async()=>{
 await verify([['CEILING.PRECISE(-4.3,-2)',-4],['CEILING.PRECISE(4.3)',5],['ISO.CEILING(4.3,-2)',6],['ISO.CEILING(1,0)',0],['CEILING.PRECISE(0.3,0.1)',0.3],['CEILING.PRECISE(1,2,3)','#ARG!']]);
});
it('P05-046 FLOOR.PRECISE floors with absolute significance',async()=>{
 await verify([['FLOOR.PRECISE(-3.2,-1)',-4],['FLOOR.PRECISE(3.2)',3],['FLOOR.PRECISE(0.3,0.1)',0.3],['FLOOR.PRECISE(2,0)',0],['FLOOR.PRECISE(1/0)','#DZIEL/0!']]);
});
