import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import JSZip from 'jszip';

it('P07-013 current statistical function names calculate and survive XLSX/ODS',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 [1,2,2,3,4].forEach((v,r)=>setCell(sh,r,0,{v}));
 [2,4,4,6,8].forEach((v,r)=>setCell(sh,r,1,{v}));
 const cases:[string,number][]=[
 ['RANK.EQ(2,A1:A5)',3],['RANK.EQ(2,A1:A5,1)',2],
 ['MODE.SNGL(A1:A5)',2],['PERCENTILE.INC(A1:A5,0.75)',3],
 ['QUARTILE.INC(A1:A5,1)',2],['COVARIANCE.P(A1:A5,B1:B5)',2.08],
 ['FORECAST.LINEAR(5,B1:B5,A1:A5)',10]];
 cases.forEach(([f],r)=>setCell(sh,r,2,{f}));
 const check=(copy:typeof wb)=>{const ev=new Evaluator(copy);cases.forEach(([f,want],r)=>{
  expect(copy.sheets[0].cells[r+',2']?.f).toBe(f);
  expect(ev.value(0,r,2),f).toBeCloseTo(want,10);
 });};
 check(wb);const workbook=await exportXlsx(wb);
 const xml=await (await JSZip.loadAsync(workbook)).file('xl/worksheets/sheet1.xml')!.async('string');
 for(const name of ['RANK.EQ','MODE.SNGL','PERCENTILE.INC','QUARTILE.INC','COVARIANCE.P','FORECAST.LINEAR']) expect(xml).toContain('_xlfn.'+name+'(');
 check(await importXlsx(workbook));check(await importOds(await exportOds(wb)));
});
