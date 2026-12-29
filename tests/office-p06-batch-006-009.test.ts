import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator,ARRAY_FN} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds,excelToOdf} from '../src/sheets/ods';

async function verify(f:string,want:(number|string)[][]){
 const wb=newWorkbook(),sh=wb.sheets[0];
 [[1,2,3],[4,5,6],[7,8,9]].forEach((row,r)=>row.forEach((v,c)=>setCell(sh,r,c,{v})));
 setCell(sh,5,0,{f});
 expect(ARRAY_FN.test(f)).toBe(true);
 const check=(copy:typeof wb)=>{
  const e=new Evaluator(copy);
  expect(copy.sheets[0].cells['5,0']?.f).toBe(f);
  expect(want.map((row,r)=>row.map((_,c)=>{
    const v=e.value(0,5+r,c);
    return typeof v==='number'?v:String(v);
  }))).toEqual(want);
 };
 check(wb);
 check(await importXlsx(await exportXlsx(wb)));
 check(await importOds(await exportOds(wb)));
}
it('P06-006 CHOOSECOLS supports repeat and reversed columns and preserves round-trip',async()=>{
 await verify('CHOOSECOLS(A1:C3,-1,1,-1)',[[3,1,3],[6,4,6],[9,7,9]]);
 await verify('CHOOSECOLS(A1:C3,0)',[['#ARG!']]);
 expect(excelToOdf('CHOOSECOLS(A1:C3,2)')).toContain('COM.MICROSOFT.CHOOSECOLS');
});
it('P06-007 CHOOSEROWS supports duplicate and reversed rows, validates bounds',async()=>{
 await verify('CHOOSEROWS(A1:C3,-1,1,-1)',[[7,8,9],[1,2,3],[7,8,9]]);
 await verify('CHOOSEROWS(A1:C3,4)',[['#ARG!']]);
});
it('P06-008 HSTACK pads shorter inputs with #N/D and keeps spill values and formulas',async()=>{
 await verify('HSTACK(A1:B3,C1:C2)',[[1,2,3],[4,5,6],[7,8,'#N/D!']]);
 const wb=newWorkbook(),sh=wb.sheets[0];setCell(sh,0,0,{f:'HSTACK(1,2)'});setCell(sh,0,1,{v:99});
 expect(String(new Evaluator(wb).value(0,0,0))).toBe('#ROZLANIE!');expect(sh.cells['0,1'].v).toBe(99);
});
it('P06-009 VSTACK pads narrower inputs with #N/D and keeps spill values and formulas',async()=>{
 await verify('VSTACK(A1:B2,C1:C2)',[[1,2],[4,5],[3,'#N/D!'],[6,'#N/D!']]);
});
