import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import JSZip from 'jszip';

it('P07-011 PERCENTRANK inclusive/exclusive, interpolation, truncation and errors survive XLSX and ODS',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 [13,12,11,8,4,3,2,1,1,1].forEach((v,r)=>setCell(sh,r,0,{v}));
 [1,2,3,6,6,6,7,8,9].forEach((v,r)=>setCell(sh,r,1,{v}));
 const cases:[string,number|string][]=[
 ['PERCENTRANK.INC(A1:A10,2)',0.333],['PERCENTRANK.INC(A1:A10,4)',0.555],
 ['PERCENTRANK.INC(A1:A10,5)',0.583],['PERCENTRANK(A1:A10,13)',1],
 ['PERCENTRANK.EXC(B1:B9,7)',0.7],['PERCENTRANK.EXC(B1:B9,5.43)',0.381],
 ['PERCENTRANK.EXC(B1:B9,5.43,1)',0.3],['PERCENTRANK.INC(A1:A10,1)',0],
 ['PERCENTRANK.EXC(B1:B9,9)',0.9],['PERCENTRANK.INC(A1:A10,14)','#N/D!'],
 ['PERCENTRANK.INC(D1:D2,1)','#LICZBA!'],['PERCENTRANK.EXC(B1:B9,2,0)','#LICZBA!'],
 ['PERCENTRANK.INC(A1:A10,1/0)','#DZIEL/0!']];
 cases.forEach(([f],r)=>setCell(sh,r,2,{f}));
 const check=(copy:typeof wb)=>{const ev=new Evaluator(copy);cases.forEach(([f,want],r)=>{
  expect(copy.sheets[0].cells[r+',2']?.f).toBe(f);
  const v=ev.value(0,r,2);expect(typeof v==='number'?v:String(v),f).toBe(want);
 });};
 check(wb);const x=await exportXlsx(wb);
 expect(await (await JSZip.loadAsync(x)).file('xl/worksheets/sheet1.xml')!.async('string')).toContain('_xlfn.PERCENTRANK.INC(');
 check(await importXlsx(x));check(await importOds(await exportOds(wb)));
});
it('P07-012 MODE.MULT returns all tied modes in a vertical spill, ignores nonnumeric cells and protects occupied cells',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 [1,2,3,4,3,2,1,2,3,5,6,1,'tekst',true].forEach((v,r)=>setCell(sh,r,0,{v}));
 setCell(sh,0,1,{f:'MODE.MULT(A1:A15)'});
 setCell(sh,0,2,{f:'MODE.MULT(1,2,3)'});
 setCell(sh,0,3,{f:'MODE.MULT(A1:A15)'});setCell(sh,1,3,{v:99});
 const check=(copy:typeof wb)=>{const ev=new Evaluator(copy);
  expect(copy.sheets[0].cells['0,1']?.f).toBe('MODE.MULT(A1:A15)');
  expect([0,1,2].map(r=>ev.value(0,r,1))).toEqual([1,2,3]);
  expect(String(ev.value(0,0,2))).toBe('#N/D!');
  expect(String(ev.value(0,0,3))).toBe('#ROZLANIE!');expect(ev.value(0,1,3)).toBe(99);
 };
 check(wb);const x=await exportXlsx(wb);
 const xml=await (await JSZip.loadAsync(x)).file('xl/worksheets/sheet1.xml')!.async('string');
 expect(xml).toContain('_xlfn.MODE.MULT(');
 check(await importXlsx(x));check(await importOds(await exportOds(wb)));
});
