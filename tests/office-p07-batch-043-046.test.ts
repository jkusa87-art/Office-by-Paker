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
it('P07-043 gamma distribution evaluates density and cumulative probability with validation',async()=>{
 await verify([['GAMMA.DIST(4,2,2,TRUE)',1-3*Math.exp(-2)],['GAMMADIST(4,2,2,FALSE)',Math.exp(-2)],
 ['GAMMA.DIST(1,1,2,TRUE)',-Math.expm1(-0.5)],['GAMMA.DIST(0,1,2,FALSE)',0.5],
 ['GAMMA.DIST(0,2,2,FALSE)',0],['GAMMA.DIST(-1,2,2,TRUE)','#LICZBA!'],
 ['GAMMA.DIST(1E-200,0.5,1E200,TRUE)',2e-200/Math.sqrt(Math.PI)],
 ['GAMMA.DIST(2,0,1,TRUE)','#LICZBA!'],['GAMMA.DIST(2,1,0,TRUE)','#LICZBA!']]);
});
it('P07-044 chi-square density and cumulative/right-tail probabilities preserve small tails',async()=>{
 await verify([['CHISQ.DIST(4,2,TRUE)',-Math.expm1(-2)],['CHISQ.DIST(4,2,FALSE)',Math.exp(-2)/2],
 ['CHISQ.DIST.RT(100,2)',Math.exp(-50)],['CHIDIST(4,4)',3*Math.exp(-2)],
 ['CHISQ.DIST(0.5,1,TRUE)',0.5204998778130465],['CHISQ.DIST(2,3,FALSE)',Math.exp(-1)/Math.sqrt(Math.PI)],
 ['CHISQ.DIST.RT(0,2)',1],['CHISQ.DIST(-1,2,TRUE)','#LICZBA!'],['CHISQ.DIST.RT(1,0)','#LICZBA!']]);
});
it('P07-045 chi-square independence test uses paired frequencies and table degrees of freedom',async()=>{
 await verify([['CHISQ.TEST(A1:B2,A4:B5)',0.00156540225800255],['CHITEST(A1:B1,A4:B4)',0.0253473186774683],
 ['CHISQ.TEST(A4:B5,A4:B5)',1],['CHISQ.TEST(A1:B2,A4:B4)','#N/D!'],
 ['CHISQ.TEST(A1,A4)','#N/D!'],['CHISQ.TEST(A1:B1,A6:B6)','#DZIEL/0!']],wb=>{
 const s=wb.sheets[0];
 [[15,5],[5,15]].forEach((row,r)=>row.forEach((v,c)=>setCell(s,r,c,{v})));
 [[10,10],[10,10],[0,10]].forEach((row,r)=>row.forEach((v,c)=>setCell(s,r+3,c,{v})));
 });
});
it('P07-046 inverse gamma CDF uses a bounded search and handles tails and invalid parameters',async()=>{
 await verify([['GAMMA.INV(0.5,1,2)',2*Math.log(2)],['GAMMAINV(0.5,2,1)',1.67834699001666],
 ['GAMMA.INV(GAMMA.DIST(4,3,2,TRUE),3,2)',4],
 ['GAMMA.INV(0,2,2)',0],['GAMMA.INV(1,2,2)','#LICZBA!'],
 ['GAMMA.INV(-0.5,1,1)','#LICZBA!'],['GAMMA.INV(0.5,0,1)','#LICZBA!']]);
});
