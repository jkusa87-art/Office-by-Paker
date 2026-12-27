import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportOds,importOds} from '../src/sheets/ods';
async function withContent(edit:(s:string)=>string) {
  const wb=newWorkbook();setCell(wb.sheets[0],0,0,{v:1});setCell(wb.sheets[0],0,2,{v:3});
  const z=await JSZip.loadAsync(await exportOds(wb)); const p='content.xml';
  z.file(p,edit(await z.file(p)!.async('string')));
  return z.generateAsync({type:'uint8array'});
}
it('P02-059 ODS styled matrix children keep cache, style and note without becoming input',async()=>{
 const wb=newWorkbook(); const sh=wb.sheets[0];
 setCell(sh,0,0,{f:'SEQUENCE(2,1)'});setCell(sh,1,0,{s:{b:true},note:'keep'});
 const data=await exportOds(wb),z=await JSZip.loadAsync(data);
 const xml=await z.file('content.xml')!.async('string');
 expect(xml).toMatch(/<table:covered-table-cell[^>]*table:style-name="[^"]+"[^>]*office:value="2"/);
 const out=await importOds(data);const child=out.sheets[0].cells['1,0'];
 expect(child?.s?.b).toBe(true);expect(child?.note).toBe('keep');expect(child?.v).toBeUndefined();
 expect(new Evaluator(out).value(0,1,0)).toBe(2);
});
it('P02-060 ODS matrix cache retains boolean type',async()=>{
 const wb=newWorkbook();const sh=wb.sheets[0];
 setCell(sh,0,0,{v:true});setCell(sh,0,1,{v:false});setCell(sh,0,3,{f:'TRANSPOSE(A1:B1)'});
 const z=await JSZip.loadAsync(await exportOds(wb));const xml=await z.file('content.xml')!.async('string');
 expect(xml).toMatch(/<table:covered-table-cell[^>]*office:value-type="boolean" office:boolean-value="false"/);
});
it('P02-061 covered-cell repetitions cannot move the cursor backwards or past the sheet',async()=>{
 const bad=await withContent(s=>s.replace('<table:table-cell/>','<table:covered-table-cell table:number-columns-repeated="-1"/>'));
 const out=await importOds(bad);expect(out.sheets[0].cells['0,2']?.v).toBe(3);
 const oversized=await withContent(s=>s.replace('<table:table-cell/>','<table:covered-table-cell table:number-columns-repeated="16384"/>'));
 await expect(importOds(oversized)).rejects.toThrow('kolumn');
});
it('P02-062 malformed ODS XML fails explicitly rather than opening an empty workbook',async()=>{
 const broken=await withContent(s=>s.slice(0,-20));
 await expect(importOds(broken)).rejects.toThrow('XML');
 const z=await JSZip.loadAsync(await withContent(s=>s));z.file('styles.xml','<unclosed>');
 await expect(importOds(await z.generateAsync({type:'uint8array'}))).rejects.toThrow('XML');
});
it('P02-063 embedded ODS chart cache includes calculated matrix children',async()=>{
 const wb=newWorkbook();const sh=wb.sheets[0];setCell(sh,0,0,{f:'SEQUENCE(3,1)'});
 sh.charts=[{id:'chart1',type:'column',title:'Values',r1:0,c1:0,r2:2,c2:0,x:48,y:24,w:300,h:200}];
 const z=await JSZip.loadAsync(await exportOds(wb));const chart=await z.file('Object 1/content.xml')!.async('string');
 expect(chart).toContain('office:value="2"');expect(chart).toContain('office:value="3"');
});
it('P02-064 invalid or oversized merged areas are rejected before expansion',async()=>{
 const data=await withContent(s=>s.replace(/<table:table-cell(?=[ >])/,'<table:table-cell table:number-columns-spanned="16385"'));
 await expect(importOds(data)).rejects.toThrow('scalonych');
 const wb=newWorkbook();wb.sheets[0].merges=[{r1:0,c1:0,r2:1048575,c2:16383}];
 await expect(exportOds(wb)).rejects.toThrow('scalonych');
 wb.sheets[0].merges=[{r1:0,c1:0,r2:1,c2:1}];
 const out=await importOds(await exportOds(wb));expect(out.sheets[0].merges).toEqual(wb.sheets[0].merges);
});
