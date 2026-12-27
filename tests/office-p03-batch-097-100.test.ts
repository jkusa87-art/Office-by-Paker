import { it, expect } from 'vitest';
import JSZip from 'jszip';
import { newWorkbook } from '../src/sheets/model';
import { exportXlsx,importXlsx } from '../src/sheets/xlsx';
import { newDeck,makeTable } from '../src/slides/model';
import { exportPptx,importPptx } from '../src/slides/pptx';
import { importDocx } from '../src/io/docx-import';
async function edited(source:Uint8Array,path:string,f:(xml:string)=>string){
  const zip=await JSZip.loadAsync(source);const before=await zip.file(path)!.async('string');
  const after=f(before);expect(after).not.toBe(before);zip.file(path,after);return zip.generateAsync({type:'uint8array'});
}
it('P03-097: invalid XLSX cell addresses cannot silently discard populated cells',async()=>{
  const wb=newWorkbook();wb.sheets[0].cells['0,0']={v:42};const source=await exportXlsx(wb);
  for(const raw of ['A0','XFE1','A1048577','what','']) await expect(importXlsx(await edited(source,'xl/worksheets/sheet1.xml',s=>s.replace('<c r="A1"','<c r="'+raw+'"')))).rejects.toThrow(/adres komórki/);
  expect((await importXlsx(source)).sheets[0].cells['0,0'].v).toBe(42);
});
it('P03-098: foreign PPTX table rows and cells cannot alter actual table dimensions or content',async()=>{
  const deck=newDeck();const t=makeTable(2,2);t.cells=[['A','B'],['C','D']];deck.slides[0].els=[t];
  const source=await exportPptx(deck);
  const changed=await edited(source,'ppt/slides/slide1.xml',s=>s.replace(/(<a:tr h="[^"]+">)/,'$1<x:tc xmlns:x="urn:foreign"/>').replace('</a:tbl>','<x:tr xmlns:x="urn:foreign"><x:tc/></x:tr></a:tbl>'));
  const actual=(await importPptx(changed)).slides[0].els[0];expect(actual.cells).toEqual(t.cells);
});
it('P03-099: XLSX number formats ignore extension metadata that reuses a format id',async()=>{
  const wb=newWorkbook();wb.sheets[0].cells['0,0']={v:42,s:{fmt:'0.0000'}};const source=await exportXlsx(wb);
  const changed=await edited(source,'xl/styles.xml',s=>{
    const id=s.match(/<numFmt numFmtId="(\d+)"/)![1];
    return s.replace('</styleSheet>','<extLst><ext uri="test"><numFmt numFmtId="'+id+'" formatCode="0%"/></ext></extLst></styleSheet>');
  });
  expect((await importXlsx(changed)).sheets[0].cells['0,0'].s?.fmt).toBe('0.0000');
});
it('P03-100: real DOCX run typography is not shadowed by foreign lookalike properties',async()=>{
  const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const zip=new JSZip();zip.file('word/document.xml','<w:document xmlns:w="'+W+'" xmlns:x="urn:foreign"><w:body><w:p><w:r><x:rPr><x:b w:val="0"/></x:rPr><w:rPr><x:b w:val="0"/><w:b/></w:rPr><w:t>Actual</w:t></w:r></w:p></w:body></w:document>');
  expect((await importDocx(await zip.generateAsync({type:'uint8array'}))).html).toContain('<strong>Actual</strong>');
});
