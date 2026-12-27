import { it, expect } from 'vitest';
import JSZip from 'jszip';
import { importPptx, exportPptx } from '../src/slides/pptx';
import { newDeck } from '../src/slides/model';
import { newWorkbook } from '../src/sheets/model';
import { importXlsx, exportXlsx } from '../src/sheets/xlsx';
import { importDocx } from '../src/io/docx-import';

async function edited(source: Uint8Array, changes: Record<string,(xml:string)=>string>) {
  const zip = await JSZip.loadAsync(source);
  for (const [path,change] of Object.entries(changes)) {
    const old = await zip.file(path)!.async('string');
    const next = change(old);
    expect(next).not.toBe(old);
    zip.file(path,next);
  }
  return zip.generateAsync({type:'uint8array'});
}
const slide = 'ppt/slides/slide1.xml', sheet = 'xl/worksheets/sheet1.xml';
it('P03-077: grouped PPTX geometry validates integer coordinates and ignores foreign transforms',async()=>{
  const deck=newDeck();
  deck.slides[0].els=[
    {id:'a',type:'rect',x:10,y:20,w:30,h:40,fill:'#336699',grp:'g'},
    {id:'b',type:'rect',x:50,y:60,w:30,h:40,fill:'#669933',grp:'g'}
  ];
  const source=await exportPptx(deck);
  const a=(await importPptx(source)).slides[0].els;
  expect(a).toHaveLength(2);
  expect(a[0]).toMatchObject({x:10,y:20,w:30,h:40});
  expect(a[0].grp).toBeTruthy();expect(a[0].grp).toBe(a[1].grp);
  for(const attr of ['12x','-1','1.5','99999999999999999999999']){
    const bad=await edited(source,{[slide]:s=>s.replace(/(<a:chExt cx=")\d+(" cy=")/g,(m,l,r)=>m.includes('cx="0"')?m:l+attr+r)});
    await expect(importPptx(bad)).rejects.toThrow(/geometria obiektu/);
  }
  const foreign=await edited(source,{[slide]:s=>s.replace(/(<p:grpSp>.*?<p:grpSpPr>)/s,'$1<x:xfrm xmlns:x="urn:foreign"><x:off x="0" y="0"/><x:ext cx="1" cy="1"/><x:chOff x="0" y="0"/><x:chExt cx="1" cy="1"/></x:xfrm>')});
  expect((await importPptx(foreign)).slides[0].els.map(e=>[e.x,e.y,e.w,e.h])).toEqual(a.map(e=>[e.x,e.y,e.w,e.h]));
});
it('P03-078: only DrawingML runs and text are imported into editable presentation paragraphs',async()=>{
  const source=await exportPptx(newDeck());
  const baseline=(await importPptx(source)).slides[0].els.map(e=>e.paras);
  const variant=await edited(source,{[slide]:s=>s.replace(/(<a:p(?:\s[^>]*)?>)/,'$1<x:r xmlns:x="urn:foreign"><x:t>Phantom</x:t></x:r>').replace(/(<a:r(?:\s[^>]*)?>)/,'$1<x:t xmlns:x="urn:foreign">Phantom</x:t>')});
  expect((await importPptx(variant)).slides[0].els.map(e=>e.paras)).toEqual(baseline);
});
it('P03-079: XLSX sheet relationships cannot alias a single worksheet part',async()=>{
  const wb=newWorkbook();wb.sheets[0].cells['0,0']={v:42};
  const source=await exportXlsx(wb);
  expect((await importXlsx(source)).sheets).toHaveLength(1);
  const changed=await edited(source,{
    'xl/workbook.xml':s=>s.replace('</sheets>','<sheet name="Alias" sheetId="2" r:id="rId900"/></sheets>'),
    'xl/_rels/workbook.xml.rels':s=>s.replace('</Relationships>','<Relationship Id="rId900" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/./sheet1.xml"/></Relationships>')
  });
  await expect(importXlsx(changed)).rejects.toThrow(/powielony plik arkusza/);
});
it('P03-080: XLSX extension merges do not alter real merged ranges',async()=>{
  const wb=newWorkbook();wb.sheets[0].merges=[{r1:0,c1:0,r2:0,c2:1}];
  const source=await exportXlsx(wb);
  const changed=await edited(source,{[sheet]:s=>s.replace('</worksheet>','<extLst><ext uri="test"><mergeCells><mergeCell ref="C3:D4"/></mergeCells></ext></extLst></worksheet>')});
  expect((await importXlsx(changed)).sheets[0].merges).toEqual(wb.sheets[0].merges);
  await expect(importXlsx(await edited(source,{[sheet]:s=>s.replace('</mergeCells>','</mergeCells><mergeCells/>')}))).rejects.toThrow(/powielona lista scaleń/);
});
it('P03-081: foreign XLSX cell payloads do not replace genuine values or formulas',async()=>{
  const wb=newWorkbook();wb.sheets[0].cells['0,0']={f:'1+2'};
  const source=await exportXlsx(wb);
  expect((await importXlsx(source)).sheets[0].cells['0,0']).toMatchObject({f:'1+2',v:3});
  const changed=await edited(source,{[sheet]:s=>s.replace(/(<c r="A1"[^>]*>)/,'$1<x:f xmlns:x="urn:foreign">99</x:f><x:v xmlns:x="urn:foreign">99</x:v>')});
  expect((await importXlsx(changed)).sheets[0].cells['0,0']).toMatchObject({f:'1+2',v:3});
  await expect(importXlsx(await edited(source,{[sheet]:s=>s.replace('<v>3</v>','<v>3</v><v>99</v>')}))).rejects.toThrow(/zawartość komórki/);
});
it('P03-082: shared XLSX formulas preserve references and reject absent or ambiguous anchors',async()=>{
  const wb=newWorkbook();wb.sheets[0].cells['0,0']={v:1};wb.sheets[0].cells['1,0']={v:2};
  const source=await exportXlsx(wb);
  const anchor='<c r="B1"><f t="shared" si="0" ref="B1:B2">A1+1</f><v>2</v></c>';
  const follower='<c r="B2"><f t="shared" si="0"/><v>3</v></c>';
  const shared=await edited(source,{[sheet]:s=>s.replace(/(<row r="1"[^>]*>.*?)(<\/row>)/s,'$1'+anchor+'$2').replace(/(<row r="2"[^>]*>.*?)(<\/row>)/s,'$1'+follower+'$2')});
  const result=(await importXlsx(shared)).sheets[0];
  expect(result.cells['0,1'].f).toBe('A1+1');expect(result.cells['1,1'].f).toBe('A2+1');
  const absent=await edited(shared,{[sheet]:s=>s.replace(anchor,'')});
  await expect(importXlsx(absent)).rejects.toThrow(/brak formuły współdzielonej/);
  const duplicate=await edited(shared,{[sheet]:s=>s.replace(follower,'<c r="B2"><f t="shared" si="0">A2+99</f><v>101</v></c>')});
  await expect(importXlsx(duplicate)).rejects.toThrow(/niejednoznaczna formuła współdzielona/);
});
it('P03-083: DOCX ignores foreign text and line breaks inside a real run',async()=>{
  const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const zip=new JSZip();
  zip.file('word/document.xml','<w:document xmlns:w="'+W+'" xmlns:x="urn:foreign"><w:body><w:p><w:r><w:t>Actual</w:t><x:t>Phantom</x:t><x:br/><w:t> text</w:t></w:r></w:p></w:body></w:document>');
  const result=await importDocx(await zip.generateAsync({type:'uint8array'}));
  expect(result.html).toContain('Actual text');expect(result.html).not.toContain('Phantom');expect(result.html).not.toContain('<br>');
});
