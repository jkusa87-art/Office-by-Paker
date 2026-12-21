import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import JSZip from 'jszip';
import {readFileSync,writeFileSync} from 'node:fs';
import {createExtensions} from '../src/writer/extensions';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';

async function doc(html:string){
  const ed=new Editor({extensions:createExtensions(),content:html});
  try {return await exportDocx(ed.getJSON() as any);} finally {ed.destroy();}
}
const sample='<ol><li><p>Alfa</p></li><li><p>Beta</p></li></ol>';
async function read(data:Uint8Array){
  const div=document.createElement('div');
  div.innerHTML=(await importDocx(data)).html;
  return div;
}
async function fixture(override:string, gap=false,fmt='decimal'){
  const zip=await JSZip.loadAsync(await doc(sample));
  const path='word/document.xml';
  let xml=await zip.file(path)!.async('string');
  const id=xml.match(/<w:numId w:val="(\d+)"/)![1];
  if(gap) xml=xml.replace('</w:p>','</w:p><w:p><w:r><w:t>Przerwa</w:t></w:r></w:p>');
  zip.file(path,xml);
  zip.file('word/numbering.xml','<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="7"><w:lvl w:ilvl="0"><w:start w:val="3"/><w:numFmt w:val="'+fmt+'"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="'+id+'"><w:abstractNumId w:val="7"/>'+override+'</w:num></w:numbering>');
  return read(await zip.generateAsync({type:'uint8array'}));
}
it('uses the abstract start',async()=>{
  expect((await fixture('')).querySelector('ol')!.start).toBe(3);
});
it('prioritizes concrete startOverride over abstract settings',async()=>{
  expect((await fixture('<w:lvlOverride w:ilvl="0"><w:startOverride w:val="8"/></w:lvlOverride>')).querySelector('ol')!.start).toBe(8);
});
it('uses concrete bullet level definitions',async()=>{
  expect((await fixture('<w:lvlOverride w:ilvl="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl></w:lvlOverride>')).querySelectorAll('ul li')).toHaveLength(2);
});
it('continues counters across ordinary paragraphs',async()=>{
  expect((await fixture('',true)).querySelectorAll('ol')[1].start).toBe(4);
});
it('does not turn suppressed labels into bullet points',async()=>{
  expect((await fixture('',false,'none')).querySelector('ul')).toBeNull();
});
it('keeps explicit start and letter format through DOCX export',async()=>{
  const data=await doc(sample.replace('<ol>','<ol start="4" type="a">'));
  if(process.env.OBP_DOCX_SAMPLE)writeFileSync('../list208.docx',data);
  const el=(await read(data)).querySelector('ol')!;
  expect(el.start).toBe(4);
  expect(el.type).toBe('a');
});
it('keeps independent number format and start in nested lists',async()=>{
  const data=await doc('<ol><li><p>A</p><ol type="i" start="3"><li><p>B</p></li></ol></li><li><p>C</p></li></ol>');
  const nested=(await read(data)).querySelector<HTMLOListElement>('ol ol')!;
  expect(nested.type).toBe('i');
  expect(nested.start).toBe(3);
});
it('does not attach a new number to continuation paragraphs',async()=>{
  const zip=await JSZip.loadAsync(await doc('<ol><li><p>A</p><p>B</p></li><li><p>C</p></li></ol>'));
  const xml=await zip.file('word/document.xml')!.async('string');
  expect(xml.match(/<w:numPr>/g)).toHaveLength(2);
});
it('keeps a Writer restart followed by its base numbering in a single list',async()=>{
  const data=process.env.OBP_LO_DOCX?readFileSync('../lo199/list199.docx'):await doc(sample.replace('<ol>','<ol start="4" type="a">'));
  const div=await read(data);
  expect(div.querySelectorAll('ol')).toHaveLength(1);
  expect(div.querySelector('ol')!.start).toBe(4);
  expect(div.querySelector('ol')!.type).toBe('a');
});
it.runIf(process.env.OBP_LO_DOCX)('reads the exported DOCX converted to ODT by Writer',async()=>{
  const {importOdt}=await import('../src/io/odt-import');
  const div=document.createElement('div');
  div.innerHTML=(await importOdt(readFileSync('../lo199/list208.odt'))).html;
  expect(div.querySelector('ol')!.type).toBe('a');
  expect(div.querySelector('ol')!.start).toBe(4);
  expect(div.querySelectorAll('li')).toHaveLength(2);
});
it('resets nested counters after a new parent item',async()=>{
  const nested='<ol><li><p>N</p></li></ol>';
  const div=await read(await doc('<ol><li><p>A</p>'+nested+'</li><li><p>B</p>'+nested+'</li></ol>'));
  expect(Array.from(div.querySelectorAll<HTMLOListElement>('ol ol'),e=>e.start)).toEqual([1,1]);
});
it('restores continued list items without swallowing following body text',async()=>{
  const data=await doc('<ol><li><p>A</p><p><strong>B</strong></p></li><li><p>C</p></li></ol><p>D</p>');
  const div=await read(data);
  expect(div.querySelectorAll('ol')).toHaveLength(1);
  expect(div.querySelector('li > p + p strong')?.textContent).toBe('B');
  expect(div.lastElementChild?.textContent).toBe('D');
});
it('returns from a nested bullet to a continued parent paragraph',async()=>{
  const data=await doc('<ol><li><p>A</p><ul><li><p>B</p><p>C</p></li></ul><p>D</p></li><li><p>E</p></li></ol>');
  if(process.env.OBP_DOCX_SAMPLE)writeFileSync('../list217.docx',data);
  const div=await read(process.env.OBP_LO_CONT?readFileSync('../lo199/list217.docx'):data);
  expect(div.querySelector('ul li p + p')?.textContent).toBe('C');
  expect(div.querySelector('ol > li > ul + p')?.textContent).toBe('D');
  expect(div.querySelector('ol > li + li')?.textContent).toBe('E');
});
