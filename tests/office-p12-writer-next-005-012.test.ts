import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {importDocx} from '../src/io/docx-import';
import {exportDocx} from '../src/io/docx-export';
import {importOdt} from '../src/io/odt-import';
import {exportOdt} from '../src/io/odt-export';

const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const office='urn:oasis:names:tc:opendocument:xmlns:office:1.0', text='urn:oasis:names:tc:opendocument:xmlns:text:1.0',
 style='urn:oasis:names:tc:opendocument:xmlns:style:1.0', fo='urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0';
const div=(html:string)=>{const el=document.createElement('div');el.innerHTML=html;return el;};
const run=(text:string)=>'<w:r><w:t>'+text+'</w:t></w:r>';
async function docx(body:string){
 const z=new JSZip();z.file('word/document.xml',`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`);
 return div((await importDocx(await z.generateAsync({type:'uint8array'}))).html);
}
async function odt(body:string,styles=''){
 const z=new JSZip();
 z.file('content.xml',`<office:document-content xmlns:office="${office}" xmlns:text="${text}" xmlns:style="${style}" xmlns:fo="${fo}"><office:automatic-styles>${styles}</office:automatic-styles><office:body><office:text>${body}</office:text></office:body></office:document-content>`);
 return div((await importOdt(await z.generateAsync({type:'uint8array'}))).html);
}

it('P12-005 reimports a DOCX horizontal rule as a rule but never replaces a bordered text paragraph',async()=>{
 const bytes=await exportDocx({type:'doc',content:[{type:'paragraph',content:[{type:'text',text:'Above'}]},{type:'horizontalRule'},{type:'paragraph',content:[{type:'text',text:'Below'}]}]});
 const result=div((await importDocx(bytes)).html);
 expect(Array.from(result.children,el=>el.tagName)).toEqual(['P','HR','P']);
 expect(result.textContent).toBe('AboveBelow');
 const border='<w:pPr><w:pBdr><w:bottom w:val="single"/></w:pBdr></w:pPr>';
 const foreign=await docx('<w:p>'+border+run('Keep this')+'</w:p><w:p>'+border+'</w:p><w:p><w:pPr><w:pBdr><w:bottom w:val="nil"/></w:pBdr></w:pPr></w:p>');
 expect(Array.from(foreign.children,el=>el.tagName)).toEqual(['P','HR','P']);
 expect(foreign.querySelector('p')?.textContent).toBe('Keep this');
});
it('P12-006 reimports native ODT horizontal line and recognizes derived styles without sacrificing text',async()=>{
 const bytes=await exportOdt({type:'doc',content:[{type:'paragraph',content:[{type:'text',text:'Above'}]},{type:'horizontalRule'},{type:'paragraph',content:[{type:'text',text:'Below'}]}]});
 expect(Array.from(div((await importOdt(bytes)).html).children,el=>el.tagName)).toEqual(['P','HR','P']);
 const foreign=await odt('<text:p text:style-name="Derived"/><text:p text:style-name="Derived">Keep this</text:p>',
 '<style:style style:name="Horizontal_20_Line" style:family="paragraph"><style:paragraph-properties fo:border-bottom="1pt solid #000000"/></style:style>'+
 '<style:style style:name="Derived" style:family="paragraph" style:parent-style-name="Horizontal_20_Line"/>');
 expect(Array.from(foreign.children,el=>el.tagName)).toEqual(['HR','P']);
 expect(foreign.textContent).toBe('Keep this');
});
it('P12-007 imports the explicit East Asian font hint and native East Asian-only font without changing Latin runs',async()=>{
 const html=await docx('<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="MS Mincho" w:hint="eastAsia"/></w:rPr><w:t>日本</w:t></w:r>'+
 '<w:r><w:rPr><w:rFonts w:eastAsia="SimSun"/></w:rPr><w:t>中文</w:t></w:r>'+
 '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="SimSun"/></w:rPr><w:t>Latin</w:t></w:r></w:p>');
 expect(Array.from(html.querySelectorAll<HTMLElement>('span[style]'),el=>[el.textContent,el.style.fontFamily.replace(/['"]/g,'')])).toEqual([['日本','MS Mincho'],['中文','SimSun'],['Latin','Arial']]);
});
it('P12-008 preserves a real mail-merge field and sequence label containing quotes and a literal backslash',async()=>{
 const name='Cena "netto" \\ PLN',label='Rycina "A"';
 const bytes=await exportDocx({type:'doc',content:[{type:'paragraph',content:[
   {type:'mergeField',attrs:{name}},{type:'seqField',attrs:{label,n:2}}
 ]}]});
 const result=div((await importDocx(bytes)).html);
 expect(result.querySelector('[data-merge]')?.getAttribute('data-merge')).toBe(name);
 expect(result.querySelector('[data-seq]')?.getAttribute('data-seq')).toBe(label);
});
it('P12-009 uses native tab elements inside Word insertion/deletion revisions and retains text',async()=>{
 const bytes=await exportDocx({type:'doc',content:[{type:'paragraph',content:[
   {type:'text',text:'a\tb',marks:[{type:'insertion',attrs:{id:'a',author:'A',date:'2026-01-01T00:00:00Z'}}]},
   {type:'text',text:'c\td',marks:[{type:'deletion',attrs:{id:'b',author:'B',date:'2026-01-01T00:00:00Z'}}]}
 ]}]});
 const z=await JSZip.loadAsync(bytes);
 const x=new DOMParser().parseFromString(await z.file('word/document.xml')!.async('string'),'application/xml');
 for(const tag of ['ins','del'])expect(x.getElementsByTagNameNS(W,tag)[0].getElementsByTagNameNS(W,'tab')).toHaveLength(1);
 const result=div((await importDocx(bytes)).html);
 expect(result.querySelector('[data-ins]')?.textContent).toBe('a\tb');
 expect(result.querySelector('[data-del]')?.textContent).toBe('c\td');
});
it('P12-010 native ODT named reference ranges become editable bookmark and text reference',async()=>{
 const result=await odt('<text:p><text:reference-mark-start text:name="Source"/>First</text:p><text:p>Second<text:reference-mark-end text:name="Source"/> tail</text:p>'+
 '<text:p><text:reference-ref text:ref-name="Source" text:reference-format="text">First Second</text:reference-ref></text:p>');
 expect(Array.from(result.querySelectorAll('[data-bm="Source"]'),el=>el.textContent)).toEqual(['First','Second']);
 expect(result.querySelector('[data-xref="Source"]')?.textContent).toBe('First Second');
 expect(result.querySelectorAll('p')[1].textContent).toBe('Second tail');
});
it('P12-011 non-text ODT references retain the cached page and chapter rather than becoming false text fields',async()=>{
 const result=await odt('<text:p><text:bookmark-start text:name="A"/>Target<text:bookmark-end text:name="A"/></text:p>'+
 '<text:p>Page <text:bookmark-ref text:ref-name="A" text:reference-format="page">12</text:bookmark-ref> chapter <text:reference-ref text:ref-name="A" text:reference-format="chapter">3</text:reference-ref> text <text:bookmark-ref text:ref-name="A" text:reference-format="text">Target</text:bookmark-ref></text:p>');
 expect(result.querySelectorAll('[data-xref]')).toHaveLength(1);
 expect(result.querySelectorAll('p')[1].textContent).toBe('Page 12 chapter 3 text Target');
});
it('P12-012 Word non-text REF variants preserve cached relative position and numbering, while text REF remains editable',async()=>{
 const complex='<w:r><w:fldChar w:fldCharType="begin"/><w:instrText>REF A \\n</w:instrText><w:fldChar w:fldCharType="separate"/><w:t>3</w:t><w:fldChar w:fldCharType="end"/></w:r>';
 const result=await docx('<w:p><w:bookmarkStart w:id="1" w:name="A"/>'+run('Target')+'<w:bookmarkEnd w:id="1"/></w:p>'+
 '<w:p><w:fldSimple w:instr="REF A \\p">'+run('above')+'</w:fldSimple>'+complex+'<w:fldSimple w:instr="REF A \\h">'+run('Target')+'</w:fldSimple></w:p>');
 expect(result.querySelectorAll('[data-xref]')).toHaveLength(1);
 expect(result.querySelectorAll('p')[1].textContent).toBe('above3Target');
 expect(result.querySelector('[data-xref="A"]')?.textContent).toBe('Target');
});
