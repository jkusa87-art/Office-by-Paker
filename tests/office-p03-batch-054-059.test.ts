import { it, expect } from 'vitest';
import JSZip from 'jszip';
import { importDocx } from '../src/io/docx-import';
import { importOdt } from '../src/io/odt-import';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const p = (t: string) => '<w:p><w:r><w:t>'+t+'</w:t></w:r></w:p>';
const doc = (body: string) => '<w:document xmlns:w="'+W+'" xmlns:r="'+R+'"><w:body>'+body+'</w:body></w:document>';
const part = (tag:string, body:string) => '<w:'+tag+' xmlns:w="'+W+'">'+body+'</w:'+tag+'>';
const zip = async (files:Record<string,string>) => {
  const z = new JSZip();
  for (const [path,xml] of Object.entries(files)) z.file(path,xml);
  return z.generateAsync({type:'uint8array'});
};
const ref = (tag:string) => '<w:p><w:r><w:'+tag+' w:id="1"/></w:r></w:p>';
const record = (tag:string,t:string) => '<w:'+tag+' w:id="1">'+p(t)+'</w:'+tag+'>';
it('P03-054: DOCX note and comment tables do not accept duplicate or nested record IDs',async()=>{
  for(const [plural,singular,reference] of [['footnotes','footnote','footnoteReference'],['endnotes','endnote','endnoteReference'],['comments','comment','commentReference']]){
    const path='word/'+plural+'.xml';
    const body=doc(ref(reference));
    await expect(importDocx(await zip({'word/document.xml':body,[path]:part(plural,record(singular,'real')+record(singular,'other'))}))).rejects.toThrow(/identyfikator/);
    await expect(importDocx(await zip({'word/document.xml':body,[path]:part('fake',record(singular,'real'))}))).rejects.toThrow(/część przypisów/);
    const ok=await importDocx(await zip({'word/document.xml':body,[path]:part(plural,record(singular,'real')+'<w:ext>'+record(singular,'other')+'</w:ext>')}));
    if(singular!=='comment') expect(ok.html).toContain('data-footnote="real"');
    expect(ok.html).not.toContain('other');
  }
});
it('P03-055: moved-away note text does not reappear and new text stays visible',async()=>{
  const text='<w:footnote w:id="1"><w:p><w:r><w:t>Start</w:t></w:r><w:moveFrom><w:r><w:t>Hidden</w:t></w:r></w:moveFrom><w:moveTo><w:r><w:t>Moved</w:t></w:r></w:moveTo></w:p></w:footnote>';
  const out=await importDocx(await zip({'word/document.xml':doc(ref('footnoteReference')),'word/footnotes.xml':part('footnotes',text)}));
  expect(out.html).toContain('data-footnote="StartMoved"');
  expect(out.html).not.toContain('Hidden');
});
it('P03-056: duplicate document relationship IDs never silently replace the first target',async()=>{
  const rels='<Relationships xmlns="'+REL+'"><Relationship Id="rId1" Target="header.xml"/><Relationship Id="rId1" Target="other.xml"/></Relationships>';
  await expect(importDocx(await zip({'word/document.xml':doc(p('text')),'word/_rels/document.xml.rels':rels}))).rejects.toThrow(/Niejednoznaczna relacja/);
});
const section=(extra='')=>'<w:sectPr><w:headerReference w:type="default" r:id="rId1"/><w:pgSz w:w="11906" w:h="16838"/>'+extra+'</w:sectPr>';
it('P03-057: previous section properties in revision history do not override the active page layout',async()=>{
  const old='<w:sectPrChange w:id="2"><w:sectPr><w:pgSz w:w="7200" w:h="8640"/></w:sectPr></w:sectPrChange>';
  const result=await importDocx(await zip({'word/document.xml':doc(p('text')+section(old))}));
  expect(result.page?.w).toBeCloseTo(21,1);
  expect(result.page?.h).toBeCloseTo(29.7,1);
});
it('P03-058: DOCX header references resolve internal relative paths and ignore external targets',async()=>{
  const base={'word/document.xml':doc(p('text')+section()),'word/header.xml':part('hdr',p('Correct header')),'word/https://example.invalid/header.xml':part('hdr',p('Fake header'))};
  const rels=(target:string,mode='')=>'<Relationships xmlns="'+REL+'"><Relationship Id="rId1" Target="'+target+'" '+mode+'/></Relationships>';
  const load=(target:string,mode='')=>zip({...base,'word/_rels/document.xml.rels':rels(target,mode)}).then(importDocx);
  expect((await load('./header.xml')).page?.header).toBe('Correct header');
  expect((await load('/word/header.xml')).page?.header).toBe('Correct header');
  expect((await load('header.xml','TargetMode="External"')).page?.header).toBe('');
  expect((await load('https://example.invalid/header.xml')).page?.header).toBe('');
});
it('P03-059: ODT notes use only the correct text:note-body and reject two such bodies',async()=>{
  const wrap=(s:string)=>'<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:x="urn:foreign"><office:body><office:text><text:p>Text<text:note text:note-class="footnote">'+s+'</text:note></text:p></office:text></office:body></office:document-content>';
  const actual='<text:note-body><text:p>Real note</text:p></text:note-body>';
  const load=(s:string)=>zip({'content.xml':wrap(s)}).then(importOdt);
  expect((await load('<x:note-body><text:p>Fake note</text:p></x:note-body>'+actual)).html).toContain('data-footnote="Real note"');
  await expect(load(actual+actual)).rejects.toThrow(/treść przypisu/);
});
