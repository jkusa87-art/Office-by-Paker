import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {newWorkbook} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {formatValue} from '../src/sheets/format';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
it('new ENCODEURL and DOLLAR formulas survive native XLSX and ODS export and are recalculable',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 sh.cells['0,0']={f:'ENCODEURL("A & B")'};sh.cells['1,0']={f:'DOLLAR(100,0)'};
 const xlsx=await exportXlsx(wb),xz=await JSZip.loadAsync(xlsx),xml=await xz.file('xl/worksheets/sheet1.xml')!.async('string');
 expect(xml).toContain('_xlfn.ENCODEURL(');expect(xml).toContain('DOLLAR(');
 const ods=await exportOds(wb),oz=await JSZip.loadAsync(ods),content=await oz.file('content.xml')!.async('string');
 expect(content).toContain('COM.MICROSOFT.ENCODEURL(');expect(content).toContain('DOLLAR(');
 for(const back of [await importXlsx(xlsx),await importOds(ods)]){
   const ev=new Evaluator(back);expect(ev.value(0,0,0)).toBe('A%20%26%20B');
   expect(ev.value(0,1,0)).toBe('100\u00a0zł');
 }
});
it('XLSX preserves a four-section custom format verbatim',async()=>{
 const wb=newWorkbook(),fmt='0.00;(0.00);"-";"ID: "@';
 wb.sheets[0].cells['0,0']={v:-12.5,s:{fmt}};
 const back=await importXlsx(await exportXlsx(wb)),cell=back.sheets[0].cells['0,0'];
 expect(cell.s?.fmt).toBe(fmt);expect(formatValue(cell.v??null,cell.s?.fmt)).toBe('(12,50)');
});
