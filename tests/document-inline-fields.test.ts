import { test, expect } from 'vitest';
import JSZip from 'jszip';
import { importDocx } from '../src/io/docx-import';
import { exportDocx } from '../src/io/docx-export';
import { importOdt } from '../src/io/odt-import';

async function docx(body: string) {
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><w:body>${body}</w:body></w:document>`);
  return (await importDocx(await zip.generateAsync({type:'uint8array'}))).html;
}
const run = (text:string) => '<w:r><w:t>'+text+'</w:t></w:r>';
const start = (instr:string) => `<w:fldChar w:fldCharType="begin"/><w:instrText>${instr}</w:instrText><w:fldChar w:fldCharType="separate"/>`;
const end = '<w:fldChar w:fldCharType="end"/>';

test('malformed field preserves visible text, packed and nested fields render once', async () => {
  const html = await docx(`<w:p><w:fldSimple w:instr="REF ">${run('cached')}</w:fldSimple>
    <w:r><w:rPr><w:b/></w:rPr><w:t>A</w:t>${start('REF link')}${start('SEQ item')}<w:t>3</w:t>${end}${end}<w:t>B</w:t></w:r></w:p>`);
  // All three visible fragments inside the packed Word run share w:b.
  // Verify content, nesting and formatting independently of whether adjacent
  // bold wrappers are merged. The malformed field's cache remains unbolded.
  const paragraph = new DOMParser().parseFromString(html, 'text/html').querySelector('p')!;
  expect(paragraph.textContent).toBe('cachedA3B');
  expect(paragraph.firstChild?.nodeType).toBe(3);
  expect(paragraph.firstChild?.textContent).toBe('cached');
  const fields = paragraph.querySelectorAll('[data-xref], [data-seq]');
  expect(fields).toHaveLength(1);
  expect(fields[0].getAttribute('data-xref')).toBe('link');
  expect(fields[0].textContent).toBe('3');
  expect(fields[0].closest('strong')).not.toBeNull();
  expect(Array.from(paragraph.querySelectorAll('strong')).map(el=>el.textContent).join('')).toBe('A3B');
});

test('accept moved text and choose a single compatibility fallback at both levels', async () => {
  const choice = (s:string) => `<mc:AlternateContent><mc:Choice>ignored</mc:Choice><mc:Fallback>${s}</mc:Fallback></mc:AlternateContent>`;
  const html = await docx(choice(`<w:p><w:moveFrom>${run('old')}</w:moveFrom><w:moveTo>${run('new')}</w:moveTo>${choice(run('!'))}</w:p>`));
  expect(html).toContain('>new!</p>');
});

test('DOCX local link stays an anchor on export and reimport', async () => {
  const bytes = await exportDocx({type:'doc',content:[{type:'paragraph',content:[{type:'text',text:'Link',marks:[{type:'link',attrs:{href:'#Intro'}}]}]}]});
  const zip = await JSZip.loadAsync(bytes);
  expect(await zip.file('word/document.xml')!.async('string')).toContain('w:anchor="Intro"');
  expect((await importDocx(bytes)).html).toContain('<a href="#Intro">Link</a>');
});

test('ODT local links, linked frames, inline and standalone text boxes', async () => {
  const zip = new JSZip();
  zip.file('content.xml', `<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
    xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"
    xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">
    <office:body><office:text><text:p><text:a xlink:href="#Intro">Link</text:a><draw:a xlink:href="https://example.org">
    <draw:frame><draw:text-box><text:p>A</text:p><text:p>B</text:p></draw:text-box></draw:frame></draw:a></text:p>
    <draw:frame><draw:text-box><text:h text:outline-level="2">Title</text:h><text:p>Body</text:p></draw:text-box></draw:frame>
    </office:text></office:body></office:document-content>`);
  const {html} = await importOdt(await zip.generateAsync({type:'uint8array'}));
  expect(html).toContain('<a href="#Intro">Link</a>');
  expect(html).toMatch(/<a href="https:\/\/example.org">\s*A<br>B<\/a>/);
  expect(html).toMatch(/<h2[^>]*>Title<\/h2><p[^>]*>Body<\/p>/);
});

test('ordinary DOCX hyperlink uses an inherited style, while an explicit matching blue remains a direct color',async()=>{
  const makeRun=(text:string, color?:string)=>({type:'text',text,marks:[
    {type:'link',attrs:{href:'#Intro'}},
    ...(color ? [{type:'textStyle',attrs:{color}}] : []),
  ]});
  const bytes=await exportDocx({type:'doc',content:[{type:'paragraph',content:[
    makeRun('Default link'),{type:'text',text:' / '},makeRun('Explicit link','#0563c1'),
  ]}]});
  const zip=await JSZip.loadAsync(bytes);
  const ns='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const parse=(xml:string)=>new DOMParser().parseFromString(xml,'application/xml');
  const styles=parse(await zip.file('word/styles.xml')!.async('string'));
  const inherited=Array.from(styles.getElementsByTagNameNS(ns,'style')).find(el=>el.getAttributeNS(ns,'styleId')==='PakerHyperlink')!;
  expect(inherited.getAttributeNS(ns,'type')).toBe('character');
  expect(inherited.getElementsByTagNameNS(ns,'color')[0].getAttributeNS(ns,'val')).toBe('0563C1');
  expect(inherited.getElementsByTagNameNS(ns,'u')[0].getAttributeNS(ns,'val')).toBe('single');
  const doc=parse(await zip.file('word/document.xml')!.async('string'));
  const links=Array.from(doc.getElementsByTagNameNS(ns,'hyperlink'));
  expect(links).toHaveLength(2);
  expect(links[0].getElementsByTagNameNS(ns,'rStyle')[0].getAttributeNS(ns,'val')).toBe('PakerHyperlink');
  expect(links[0].getElementsByTagNameNS(ns,'color')).toHaveLength(0);
  expect(links[1].getElementsByTagNameNS(ns,'color')[0].getAttributeNS(ns,'val')).toBe('0563C1');
  const html=(await importDocx(bytes)).html;
  expect(html).toContain('<a href="#Intro">Default link</a>');
  expect(html).toContain('<a href="#Intro"><span style="color:#0563c1">Explicit link</span></a>');
  // Independently confirm that foreign direct formatting in the very same
  // conventional blue is preserved, rather than stripped as a default.
  const foreign=await docx('<w:p><w:hyperlink w:anchor="Intro"><w:r><w:rPr><w:color w:val="0563C1"/></w:rPr><w:t>Foreign</w:t></w:r></w:hyperlink></w:p>');
  expect(foreign).toContain('<a href="#Intro"><span style="color:#0563c1">Foreign</span></a>');
});
