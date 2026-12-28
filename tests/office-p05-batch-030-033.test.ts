import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import JSZip from 'jszip';

async function verify(fn:string,cases:[string,number|string][],setup?:(wb:ReturnType<typeof newWorkbook>)=>void,modern=true){
 const wb=newWorkbook();setup?.(wb);const sh=wb.sheets[0];
 cases.forEach(([f],i)=>setCell(sh,i,4,{f}));
 const check=(copy:typeof wb)=>{
  const e=new Evaluator(copy);
  cases.forEach(([formula,want],i)=>{
   const v=e.value(0,i,4);
   if(typeof want==='string')expect(String(v),formula).toBe(want);
   else {expect(typeof v,formula).toBe('number');expect(v as number,formula).toBeCloseTo(want,10);}
  });
 };
 check(wb);
 const x=await exportXlsx(wb),o=await exportOds(wb);
 if(modern){
  expect(await (await JSZip.loadAsync(x)).file('xl/worksheets/sheet1.xml')!.async('string')).toContain('_xlfn.'+fn+'(');
  expect(await (await JSZip.loadAsync(o)).file('content.xml')!.async('string')).toContain('COM.MICROSOFT.'+fn+'(');
 }
 check(await importXlsx(x));check(await importOds(o));
}
it('P05-030 CEILING.MATH rounds signed values with mode and stable decimal multiples',async()=>{
 await verify('CEILING.MATH',[['CEILING.MATH(3.45)',4],['CEILING.MATH(3.45,-3)',6],['CEILING.MATH(-1.234)',-1],['CEILING.MATH(-45.67,-2,0)',-44],['CEILING.MATH(-45.67,2,1)',-46],['CEILING.MATH(0.3,0.1)',0.3],['CEILING.MATH(1E-15,1)',1],['CEILING.MATH(4,0)',0],['CEILING.MATH(1,2,1/0)','#DZIEL/0!'],['CEILING.MATH()','#ARG!']]);
});
it('P05-031 FLOOR.MATH rounds signed values with mode and stable decimal multiples',async()=>{
 await verify('FLOOR.MATH',[['FLOOR.MATH(3.45)',3],['FLOOR.MATH(3.45,-3)',3],['FLOOR.MATH(-1.234)',-2],['FLOOR.MATH(-45.67,-2,0)',-46],['FLOOR.MATH(-45.67,2,1)',-44],['FLOOR.MATH(0.3,0.1)',0.3],['FLOOR.MATH(-1E-15,1)',-1],['FLOOR.MATH(4,0)',0],['FLOOR.MATH(1,2,1/0)','#DZIEL/0!']]);
});
it('P05-032 SERIESSUM evaluates a power series from coefficients and rejects nonnumeric input',async()=>{
 await verify('SERIESSUM',[['SERIESSUM(2,0,2,A1:A3)',57],['SERIESSUM(2,-1,1,A1:A3)',8.5],['SERIESSUM(2,3,1,A1)',8],['SERIESSUM(2,0,1,A1:A4)','#ARG!'],['SERIESSUM(2,0,1,A1:A5)','#DZIEL/0!'],['SERIESSUM(2,0,1)','#ARG!'],['SERIESSUM(1E308,2,1,A1)','#LICZBA!']],wb=>{
  const sh=wb.sheets[0];[1,2,3,'bad'].forEach((v,i)=>setCell(sh,i,0,{v}));setCell(sh,4,0,{f:'1/0'});
 },false);
});
it('P05-033 COVARIANCE.S computes sample covariance, retains paired zero values and ignores nonnumeric pairs',async()=>{
 await verify('COVARIANCE.S',[['COVARIANCE.S(A1:A3,B1:B3)',29/3],['COVARIANCE.S(A4:A6,B4:B6)',2],['COVARIANCE.S(A1:A2,B1:B3)','#N/D!'],['COVARIANCE.S(A1,B1)','#DZIEL/0!'],['COVARIANCE.S(A7:A8,B7:B8)',0],['COVARIANCE.S(A1:A9,B1:B9)','#DZIEL/0!']],wb=>{
  const sh=wb.sheets[0];[2,4,8,0,'ignore',2,3,3].forEach((v,i)=>setCell(sh,i,0,{v}));[5,11,12,0,99,2,1,7,9].forEach((v,i)=>setCell(sh,i,1,{v}));setCell(sh,8,0,{f:'1/0'});
 });
});
