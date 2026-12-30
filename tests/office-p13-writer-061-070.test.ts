import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {eqPlain} from '../src/writer/equation';
import {importDocx} from '../src/io/docx-import';
import {exportDocx} from '../src/io/docx-export';
import {importOdt} from '../src/io/odt-import';
import {exportOdt} from '../src/io/odt-export';
import {imageSize} from '../src/io/util';

const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main',R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const M='http://www.w3.org/1998/Math/MathML';
const A='http://schemas.openxmlformats.org/drawingml/2006/main',ASVG='http://schemas.microsoft.com/office/drawing/2016/SVG/main';
const div=(html:string)=>{const el=document.createElement('div');el.innerHTML=html;return el;};
const run=(text:string,props='')=>'<w:r>'+props+'<w:t>'+text+'</w:t></w:r>';
async function docx(body:string,parts:Record<string,string|Uint8Array>={}){
 const z=new JSZip();
 z.file('word/document.xml',`<w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:a="${A}" xmlns:asvg="${ASVG}"><w:body>${body}</w:body></w:document>`);
 for(const [k,v] of Object.entries(parts))z.file(k,v);
 return div((await importDocx(await z.generateAsync({type:'uint8array'}))).html);
}
const odtNS='xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"';
async function odt(body:string,styles='',parts:Record<string,string|Uint8Array>={}){
 const z=new JSZip();
 z.file('content.xml',`<office:document-content ${odtNS}><office:automatic-styles>${styles}</office:automatic-styles><office:body><office:text>${body}</office:text></office:body></office:document-content>`);
 for(const [k,v] of Object.entries(parts))z.file(k,v);
 return div((await importOdt(await z.generateAsync({type:'uint8array'}))).html);
}
const body=(...content:any[])=>({type:'doc',content:[{type:'paragraph',content}]});
const PNG='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jf5kAAAAASUVORK5CYII=';
const png=Uint8Array.from(atob(PNG.split(',')[1]),c=>c.charCodeAt(0));
const svg='<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 640 320" width="2.54cm"><rect width="640" height="320"/></svg>';
const SVG='data:image/svg+xml;base64,'+btoa(svg);
it('P13-061 safely quotes foreign bookmark names in native Word REF roundtrip',async()=>{
 const target='Section "A" 1';
 const bytes=await exportDocx(body({type:'xref',attrs:{target,text:'Cached'}}));
 const el=div((await importDocx(bytes)).html);
 expect(el.querySelector('[data-xref]')?.getAttribute('data-xref')).toBe(target);
 expect(el.querySelector('[data-xref]')?.textContent).toBe('Cached');
});
it('P13-062 retains formatting of both simple and complex native Word field results',async()=>{
 const f=(t:string)=>'<w:r><w:fldChar w:fldCharType="'+t+'"/></w:r>';
 const simple='<w:fldSimple w:instr="MERGEFIELD Name">'+run('Cached','<w:rPr><w:b/><w:color w:val="112233"/></w:rPr>')+'</w:fldSimple>';
 const complex=f('begin')+'<w:r><w:instrText> SEQ Figure </w:instrText></w:r>'+f('separate')+run('7','<w:rPr><w:i/><w:sz w:val="32"/></w:rPr>')+f('end');
 const el=await docx('<w:p>'+simple+complex+'</w:p>');
 expect(el.querySelector('strong [data-merge]')?.textContent).toBe('«Name»');
 expect(el.querySelector('[data-merge]')?.closest('span[style]')?.getAttribute('style')).toContain('color:#112233');
 expect(el.querySelector('em [data-seq]')?.textContent).toBe('7');
 expect(el.querySelector('[data-seq]')?.closest('span[style]')?.getAttribute('style')).toContain('font-size:16pt');
});
it('P13-063 restores editable ODT merge, sequence and bookmark reference field formatting',async()=>{
 const st='<style:style style:name="B" style:family="text"><style:text-properties fo:font-weight="bold" fo:color="#112233"/></style:style>';
 const el=await odt('<text:p><text:span text:style-name="B"><text:database-display text:column-name="Name">Name</text:database-display><text:sequence text:name="Figure" style:num-format="1">7</text:sequence><text:bookmark-ref text:ref-name="A" text:reference-format="text">Cached</text:bookmark-ref></text:span></text:p>',st);
 for(const attr of ['data-merge','data-seq','data-xref']){
  const n=el.querySelector('strong ['+attr+']');
  expect(n).toBeTruthy();expect(n?.closest('span[style]')?.getAttribute('style')).toContain('color:#112233');
 }
});
it('P13-064 preserves explicit hyperlinks on all native editable field atoms in DOCX and ODT',async()=>{
 const href='https://example.test/guide',link={type:'link',attrs:{href}};
 const json=body({type:'seqField',attrs:{label:'Figure',n:1},marks:[link]},{type:'mergeField',attrs:{name:'Name'},marks:[link]},{type:'xref',attrs:{target:'A',text:'Value'},marks:[link]});
 for(const [save,open] of [[exportDocx,importDocx],[exportOdt,importOdt]] as const){
  const el=div((await open(await save(json))).html);
  expect(Array.from(el.querySelectorAll('a [data-seq],a [data-merge],a [data-xref]'),n=>n.closest('a')?.getAttribute('href'))).toEqual([href,href,href]);
 }
});
it('P13-065 imports native packaged or inline ODF MathML as editable equations without following remote objects',async()=>{
 const math=`<math:math xmlns:math="${M}"><math:mfrac><math:mi>x</math:mi><math:mn>2</math:mn></math:mfrac></math:math>`;
 const el=await odt('<text:p><draw:frame><draw:object xlink:href="./Object 1"/></draw:frame><draw:frame><draw:object>'+math+'</draw:object></draw:frame><draw:frame><draw:object xlink:href="https://example.test/remote"/></draw:frame></text:p>','',{'Object 1/content.xml':math});
 expect(Array.from(el.querySelectorAll('[data-eq]'),n=>eqPlain(n.getAttribute('data-eq')!))).toEqual(['x/2','x/2']);
});
it('P13-066 exports native packaged ODF MathML formulas, declares them and restores original editable source',async()=>{
 const src='sqrt(x+1)/2',bytes=await exportOdt(body({type:'equation',attrs:{src}}));
 const z=await JSZip.loadAsync(bytes);
 const formula=await z.file('Object 1/content.xml')!.async('string');
 const xml=new DOMParser().parseFromString(formula,'application/xml');
 expect(xml.getElementsByTagNameNS(M,'mfrac')).toHaveLength(1);
 expect(xml.getElementsByTagNameNS(M,'msqrt')).toHaveLength(1);
 expect(await z.file('META-INF/manifest.xml')!.async('string')).toContain('application/vnd.oasis.opendocument.formula');
 expect(div((await importOdt(bytes)).html).querySelector('[data-eq]')?.getAttribute('data-eq')).toBe(src);
});
it('P13-067 prefers native packaged SVG alternatives in Word drawings and retains the raster fallback when missing',async()=>{
 const pic=(id:string)=>'<w:p><w:r><w:drawing><a:blip r:embed="r1"><a:extLst><a:ext><asvg:svgBlip r:embed="'+id+'"/></a:ext></a:extLst></a:blip></w:drawing></w:r></w:p>';
 const el=await docx(pic('r2')+pic('missing'),{
  'word/_rels/document.xml.rels':`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${R}/image" Target="media/raster.png"/><Relationship Id="r2" Type="${R}/image" Target="media/vector.svg"/></Relationships>`,
  'word/media/raster.png':png,'word/media/vector.svg':svg
 });
 expect(Array.from(el.querySelectorAll('img'),n=>n.getAttribute('src'))).toEqual([SVG,PNG]);
});
it('P13-068 preserves SVG intrinsic aspect and physical dimensions in exported ODT instead of a default rectangle',async()=>{
 expect(imageSize(new TextEncoder().encode(svg))).toEqual({w:96,h:48});
 const bytes=await exportOdt(body({type:'image',attrs:{src:SVG}}));
 const img=div((await importOdt(bytes)).html).querySelector('img');
 expect([img?.getAttribute('width'),img?.getAttribute('height')]).toEqual(['96','48']);
 expect(imageSize(new TextEncoder().encode('<!DOCTYPE svg [<!ENTITY x SYSTEM "https://example.test/remote">]><svg xmlns="http://www.w3.org/2000/svg" width="5" height="5"/>'))).toBeNull();
});
it('P13-069 preserves ODT title and alternate description independently, including equal and intentionally empty text',async()=>{
 const bytes=await exportOdt(body(...[{title:'Same',alt:'Same'},{title:'Only title',alt:''},{title:'',alt:'Only alt'}].map(attrs=>({type:'image',attrs:{src:PNG,...attrs}}))));
 const el=div((await importOdt(bytes)).html);
 expect(Array.from(el.querySelectorAll('img'),n=>[n.getAttribute('title'),n.getAttribute('alt')])).toEqual([['Same','Same'],['Only title',''],[null,'Only alt']]);
});
it('P13-070 retains hyperlink membership of explicit hard breaks through DOCX and ODT save and reopen',async()=>{
 const href='https://example.test/guide',json=body({type:'hardBreak',marks:[{type:'link',attrs:{href}}]},{type:'text',text:'After'});
 for(const [save,open] of [[exportDocx,importDocx],[exportOdt,importOdt]] as const){
  const el=div((await open(await save(json))).html);
  expect(el.querySelector('a br')?.closest('a')?.getAttribute('href')).toBe(href);
  expect(el.textContent).toBe('After');
 }
});
