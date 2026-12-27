import { it, expect } from 'vitest';
import JSZip from 'jszip';
import { importDocx } from '../src/io/docx-import';
import { importOdt } from '../src/io/odt-import';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const part = (tag:string, body:string) => '<w:'+tag+' xmlns:w="'+W+'">'+body+'</w:'+tag+'>';
const p = (props:string) => '<w:p><w:pPr>'+props+'</w:pPr><w:r><w:t>Text</w:t></w:r></w:p>';
const doc = (body:string) => part('document','<w:body>'+body+'</w:body>');
const zip = async(files:Record<string,string>) => { const z=new JSZip(); for(const [path,xml] of Object.entries(files)) z.file(path,xml); return z.generateAsync({type:'uint8array'}); };
it('P03-060: DOCX style table ignores nested styles and rejects duplicate style IDs', async()=>{
  const style=(bold:string)=>'<w:style w:type="paragraph" w:styleId="Custom"><w:rPr><w:b w:val="'+bold+'"/></w:rPr></w:style>';
  const load=(s:string)=>zip({'word/document.xml':doc(p('<w:pStyle w:val="Custom"/>')),'word/styles.xml':part('styles',s)}).then(importDocx);
  expect((await load(style('1')+'<w:ext>'+style('0')+'</w:ext>')).html).toContain('<strong>Text</strong>');
  await expect(load(style('1')+style('0'))).rejects.toThrow(/identyfikator stylu/);
});
it('P03-061: DOCX paragraph defaults come from docDefaults, not extension descendants',async()=>{
  const actual='<w:docDefaults><w:pPrDefault><w:pPr><w:keepNext/></w:pPr></w:pPrDefault></w:docDefaults>';
  const fake='<w:ext><w:pPrDefault><w:pPr><w:keepNext w:val="0"/></w:pPr></w:pPrDefault></w:ext>';
  const load=(s:string)=>zip({'word/document.xml':doc(p('')),'word/styles.xml':part('styles',s)}).then(importDocx);
  expect((await load(fake+actual)).html).toContain('data-keep-next');
  await expect(load(actual+actual)).rejects.toThrow(/ustawienia domyślne/);
});
it('P03-062: DOCX numbering uses direct definitions and rejects ambiguous list levels',async()=>{
  const level='<w:lvl w:ilvl="0"><w:start w:val="3"/><w:numFmt w:val="decimal"/></w:lvl>';
  const abstract='<w:abstractNum w:abstractNumId="1">'+level+'</w:abstractNum>';
  const num='<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>';
  const load=(s:string)=>zip({'word/document.xml':doc(p('<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>')),'word/numbering.xml':part('numbering',s)}).then(importDocx);
  expect((await load(abstract+num+'<w:ext>'+abstract+'</w:ext>')).html).toContain('<ol start="3">');
  await expect(load(abstract+num+num)).rejects.toThrow(/numeracja/);
  await expect(load('<w:abstractNum w:abstractNumId="1">'+level+level+'</w:abstractNum>'+num)).rejects.toThrow(/numeracja/);
});
it('P03-063: ODT covered cells cannot overflow the logical column bound',async()=>{
  const wrap=(s:string)=>'<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"><office:body><office:text><table:table><table:table-row>'+s+'</table:table-row></table:table></office:text></office:body></office:document-content>';
  const cell='<table:table-cell><text:p>Text</text:p></table:table-cell>';
  const covered=(n:string)=>'<table:covered-table-cell table:number-columns-repeated="'+n+'"/>';
  const load=(s:string)=>zip({'content.xml':wrap(s)}).then(importOdt);
  expect((await load(covered('1')+cell)).html).toContain('Text');
  await expect(load(covered('16385')+cell)).rejects.toThrow(/tabel/);
  await expect(load(covered('-1')+cell)).rejects.toThrow(/tabel/);
  await expect(load(covered('16384')+cell)).rejects.toThrow(/tabel/);
});
