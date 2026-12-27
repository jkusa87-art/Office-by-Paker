import { it, expect } from 'vitest';
import JSZip from 'jszip';
import { importDocx } from '../src/io/docx-import';
import { importXlsx, exportXlsx } from '../src/sheets/xlsx';
import { newWorkbook } from '../src/sheets/model';

const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
async function doc(body:string){
  const zip=new JSZip();
  zip.file('word/document.xml','<w:document xmlns:w="'+W+'" xmlns:x="urn:foreign"><w:body>'+body+'</w:body></w:document>');
  return importDocx(await zip.generateAsync({type:'uint8array'}));
}
const p=(text:string)=>'<w:p><w:r><w:t>'+text+'</w:t></w:r></w:p>';
it('P03-090: foreign block lookalikes cannot create editable DOCX paragraphs',async()=>{
  const actual=await doc(p('Actual'));
  expect((await doc('<x:p><w:r><w:t>Ghost</w:t></w:r></x:p>'+p('Actual'))).html).toBe(actual.html);
});
it('P03-091: foreign inline wrappers cannot inject Word runs into a paragraph',async()=>{
  const actual=await doc(p('Actual'));
  expect((await doc('<w:p><x:hyperlink><w:r><w:t>Ghost</w:t></w:r></x:hyperlink><x:r><w:t>Ghost</w:t></x:r><w:r><w:t>Actual</w:t></w:r></w:p>')).html).toBe(actual.html);
});
it('P03-092: DOCX table grid spans are validated rather than silently shifting following cells',async()=>{
  const table=(span:string)=>'<w:tbl><w:tr><w:tc><w:tcPr><w:gridSpan w:val="'+span+'"/></w:tcPr>'+p('A')+'</w:tc><w:tc>'+p('B')+'</w:tc></w:tr></w:tbl>';
  expect((await doc(table('2'))).html).toContain('colspan="2"');
  for(const raw of ['0','-1','1e2','1.5','2x','']) await expect(doc(table(raw))).rejects.toThrow(/zakres komórki/);
  await expect(doc(table('16384'))).rejects.toThrow(/Zbyt wiele kolumn/);
});
async function edited(source: Uint8Array,path:string,change:(xml:string)=>string){
  const z=await JSZip.loadAsync(source);const before=await z.file(path)!.async('string');
  const after=change(before);expect(after).not.toBe(before);z.file(path,after);return z.generateAsync({type:'uint8array'});
}
const sheet='xl/worksheets/sheet1.xml';
it('P03-093: XLSX rich-text content excludes phonetics and extension descendants',async()=>{
  const wb=newWorkbook();wb.sheets[0].cells['0,0']={v:'Actual'};
  const source=await exportXlsx(wb);
  const modified=await edited(source,'xl/sharedStrings.xml',s=>s.replace('<t xml:space="preserve">Actual</t>','<r><t>Act</t></r><rPh sb="0" eb="3"><t>Ghost</t></rPh><r><t>ual</t></r><extLst><ext uri="test"><t>Ghost</t></ext></extLst>'));
  expect((await importXlsx(modified)).sheets[0].cells['0,0'].v).toBe('Actual');
});
it('P03-094: malformed XLSX row numbers cannot silently drop cell data',async()=>{
  const wb=newWorkbook();wb.sheets[0].cells['0,0']={v:42};const source=await exportXlsx(wb);
  expect((await importXlsx(source)).sheets[0].cells['0,0'].v).toBe(42);
  for(const raw of ['0','-1','1e1','1.5','1048577','']) await expect(importXlsx(await edited(source,sheet,s=>s.replace('<row r="1"','<row r="'+raw+'"')))).rejects.toThrow(/numer wiersza/);
});
it('P03-095: XLSX column styling is read only from direct column lists',async()=>{
  const wb=newWorkbook();wb.sheets[0].colW[0]=100;const source=await exportXlsx(wb);
  const baseline=(await importXlsx(source)).sheets[0];
  const changed=await edited(source,sheet,s=>s.replace('</worksheet>','<extLst><ext uri="test"><cols><col min="1" max="1" width="999" hidden="1"/></cols></ext></extLst></worksheet>'));
  const sh=(await importXlsx(changed)).sheets[0];expect(sh.colW).toEqual(baseline.colW);expect(sh.hiddenCols).toEqual(baseline.hiddenCols);
});
it('P03-096: XLSX freeze panes are selected from the real primary sheet view',async()=>{
  const wb=newWorkbook();wb.sheets[0].freeze={rows:2,cols:1};const source=await exportXlsx(wb);
  const changed=await edited(source,sheet,s=>s.replace('<sheetViews>','<extLst><ext uri="test"><pane state="frozen" xSplit="99" ySplit="99"/></ext></extLst><sheetViews>'));
  expect((await importXlsx(changed)).sheets[0].freeze).toEqual({rows:2,cols:1});
});
