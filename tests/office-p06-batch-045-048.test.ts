import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';

async function verify(cases:[string,number|string,number?][]){
 const wb=newWorkbook(),sh=wb.sheets[0];
 cases.forEach(([f],r)=>setCell(sh,r,0,{f}));
 const check=(copy:typeof wb)=>{
  const e=new Evaluator(copy);
  cases.forEach(([f,want,tolerance],r)=>{
   expect(copy.sheets[0].cells[r+',0'].f).toBe(f);
   const v=e.value(0,r,0);
   if(typeof want==='string')expect(String(v)).toBe(want);
   else {
    expect(typeof v).toBe('number');
    expect(Math.abs((v as number)-want)).toBeLessThanOrEqual(tolerance??1e-10);
   }
  });
 };
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P06-045 normal CDF and density with arbitrary mean and scale',async()=>{
 await verify([['NORM.DIST(42,40,1.5,TRUE)',0.9087887802741321,1e-8],
 ['NORM.DIST(40,40,2,FALSE)',0.19947114020071635],
 ['NORMDIST(40,40,2,TRUE)',0.5],
 ['NORM.DIST(1,0,0,TRUE)','#LICZBA!'],['NORM.DIST(1,0,1,1/0)','#DZIEL/0!']]);
});
it('P06-046 standard normal CDF retains lower-tail probabilities',async()=>{
 await verify([['NORM.S.DIST(0,FALSE)',0.3989422804014327],
 ['NORM.S.DIST(-10,TRUE)',7.61985302416047e-24,1e-34],
 ['NORMSDIST(1)',0.8413447460685429],
 ['NORM.S.DIST(0,TRUE)',0.5],['NORM.S.DIST(0)','#ARG!']]);
});
it('P06-047 inverse normal with nonstandard scale and invalid arguments',async()=>{
 await verify([['NORM.INV(0.975,10,2)',13.919927969080108],
 ['NORMINV(0.5,40,1.5)',40],
 ['NORM.INV(0.5,1,-1)','#LICZBA!'],['NORM.INV(1,0,1)','#LICZBA!']]);
});
it('P06-048 inverse standard normal is symmetric and handles small probabilities',async()=>{
 await verify([['NORM.S.INV(0.025)',-1.959963984540054],
 ['NORMSINV(0.975)',1.959963984540054],
 ['NORM.S.INV(1E-20)',-9.262340089798409,1e-9],
 ['NORM.S.INV(0)','#LICZBA!'],['NORM.S.INV(1/0)','#DZIEL/0!']]);
});
