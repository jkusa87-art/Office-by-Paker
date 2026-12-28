import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import JSZip from 'jszip';

async function verify(cases:[string,number|string][],fn:string) {
 const wb=newWorkbook();const sh=wb.sheets[0];
 cases.forEach(([f],i)=>setCell(sh,i,2,{f}));
 const check=(copy:typeof wb)=>{
  const e=new Evaluator(copy);
  cases.forEach(([,want],i)=>{
   const v=e.value(0,i,2);
   if(typeof want==='string')expect(String(v)).toBe(want);
   else {
    expect(typeof v).toBe('number');
    if(want===0)expect(Math.abs(v as number)).toBe(0);
    else expect((v as number)/want).toBeCloseTo(1,11);
   }
  });
 };
 check(wb);
 const bytes=await exportXlsx(wb);
 const zip=await JSZip.loadAsync(bytes);
 expect(await zip.file('xl/worksheets/sheet1.xml')!.async('string')).toContain('_xlfn.'+fn+'(');
 check(await importXlsx(bytes));check(await importOds(await exportOds(wb)));
}
it('P05-017 ACOTH computes inverse hyperbolic cotangent and validates domain',async()=>{
 await verify([['ACOTH(2)',Math.log(3)/2],['ACOTH(-2)',-Math.log(3)/2],['ACOTH(1e20)',1e-20],['ACOTH(1)','#LICZBA!'],['ACOTH(-1)','#LICZBA!'],['ACOTH(0)','#LICZBA!'],['ACOTH(1/0)','#DZIEL/0!'],['ACOTH()','#ARG!']],'ACOTH');
});
it('P05-018 COTH computes signed hyperbolic cotangent with bounds',async()=>{
 await verify([['COTH(2)',1/Math.tanh(2)],['COTH(-2)',-1/Math.tanh(2)],['COTH(1e-10)',1e10],['COTH(1000)',1],['COTH(0)','#DZIEL/0!'],['COTH(134217728)','#LICZBA!'],['COTH(1,2)','#ARG!']],'COTH');
});
it('P05-019 CSCH computes signed hyperbolic cosecant without cancellation',async()=>{
 await verify([['CSCH(1.5)',1/Math.sinh(1.5)],['CSCH(-1.5)',-1/Math.sinh(1.5)],['CSCH(1e-10)',1e10],['CSCH(710)',2*Math.exp(-710)],['CSCH(0)','#DZIEL/0!'],['CSCH(-134217728)','#LICZBA!'],['CSCH("bad")','#ARG!']],'CSCH');
});
it('P05-020 SECH computes hyperbolic secant even beyond cosh overflow',async()=>{
 await verify([['SECH(0)',1],['SECH(2)',1/Math.cosh(2)],['SECH(-2)',1/Math.cosh(2)],['SECH(710)',2*Math.exp(-710)],['SECH(1000)',0],['SECH(134217728)','#LICZBA!'],['SECH(1/0)','#DZIEL/0!']],'SECH');
});
