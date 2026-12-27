import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
it('P02-053 a blocked spill is atomic and never replaces an occupied or merged cell',()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 setCell(sh,0,0,{f:'SEQUENCE(3,2)'});setCell(sh,1,1,{v:99});
 let ev=new Evaluator(wb);
 expect(String(ev.value(0,0,0))).toBe('#ROZLANIE!');
 expect(ev.value(0,1,1)).toBe(99);expect(ev.value(0,2,0)).toBeNull();expect(ev.arrayDims(0,0,0)).toBeNull();
 setCell(sh,1,1,undefined);sh.merges=[{r1:1,c1:1,r2:2,c2:1}];
 ev=new Evaluator(wb);expect(String(ev.value(0,0,0))).toBe('#ROZLANIE!');expect(ev.spillOf(0).size).toBe(0);
 sh.merges=[];ev=new Evaluator(wb);expect(ev.value(0,2,1)).toBe(6);
 const edge=newWorkbook();setCell(edge.sheets[0],1048575,0,{f:'SEQUENCE(2,1)'});
 expect(String(new Evaluator(edge).value(0,1048575,0))).toBe('#ROZLANIE!');
});
it('P02-054 provisional empty reads during spill computation do not poison later values',()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 setCell(sh,0,0,{f:'SEQUENCE(2,1,IF(B2=0,1,9))'});setCell(sh,0,1,{f:'SEQUENCE(2,1,7)'});
 const ev=new Evaluator(wb);
 ev.spillOf(0);expect(ev.value(0,1,1)).toBe(8);expect(ev.arrayDims(0,0,1)).toEqual([2,1]);
});
it('P02-055 TRANSPOSE exposes its complete rectangular result',()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];setCell(sh,0,0,{v:1});setCell(sh,0,1,{v:2});setCell(sh,0,3,{f:'TRANSPOSE(A1:B1)'});
 const ev=new Evaluator(wb);expect(ev.value(0,0,3)).toBe(1);expect(ev.value(0,1,3)).toBe(2);expect(ev.arrayDims(0,0,3)).toEqual([2,1]);
});
async function withSheet(xml:(s:string)=>string){
 const wb=newWorkbook();setCell(wb.sheets[0],0,0,{f:'SEQUENCE(2,1)'});setCell(wb.sheets[0],2,1,{v:123});
 const z=await JSZip.loadAsync(await exportXlsx(wb));
 const path='xl/worksheets/sheet1.xml';z.file(path,xml(await z.file(path)!.async('string')));
 return importXlsx(await z.generateAsync({type:'arraybuffer'}));
}
it('P02-056 malformed array metadata or a non-array ref cannot erase unrelated values',async()=>{
 for(const bad of ['<f t="array" ref="B1:B3">','<f t="shared" si="0" ref="A1:B3">']){
  const wb=await withSheet(s=>s.replace(/<f t="array" ref="A1:A2">/,bad));
  expect(wb.sheets[0].cells['2,1']?.v).toBe(123);
 }
});
it('P02-057 sparse cache cleanup does not traverse a full spreadsheet range',async()=>{
 const invalid=await withSheet(s=>s.replace('ref="A1:A2"','ref="A1:XFD1048576"'));
 expect(invalid.sheets[0].cells['2,1']?.v).toBe(123);
 const wb=await withSheet(s=>s.replace('ref="A1:A2"','ref="A1:A100000"'));
 expect(wb.sheets[0].cells['0,0']?.f).toContain('SEQUENCE');
 expect(wb.sheets[0].cells['1,0']?.v).toBeUndefined();
 expect(wb.sheets[0].cells['2,1']?.v).toBe(123);
},10000);
it('P02-058 styled spill children retain numeric caches and styles in XLSX',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];setCell(sh,0,0,{f:'SEQUENCE(2,1)'});setCell(sh,1,0,{s:{b:true}});
 const data=await exportXlsx(wb),z=await JSZip.loadAsync(data);
 const xml=await z.file('xl/worksheets/sheet1.xml')!.async('string');
 expect(xml).toMatch(/<c r="A2" s="\d+"><v>2<\/v><\/c>/);
 const reopened=await importXlsx(data);expect(reopened.sheets[0].cells['1,0']?.s?.b).toBe(true);
 expect(new Evaluator(reopened).value(0,1,0)).toBe(2);
});
