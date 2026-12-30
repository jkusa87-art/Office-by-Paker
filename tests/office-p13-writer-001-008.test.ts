import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {parseEq,eqHtml,eqPlain} from '../src/writer/equation';
import {importDocx} from '../src/io/docx-import';
import {exportDocx} from '../src/io/docx-export';
import {importOdt} from '../src/io/odt-import';

const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const M='http://schemas.openxmlformats.org/officeDocument/2006/math';
const div=(html:string)=>{const el=document.createElement('div');el.innerHTML=html;return el;};
const run=(text:string)=>'<w:r><w:t>'+text+'</w:t></w:r>';
async function docx(body:string){
 const z=new JSZip(); z.file('word/document.xml',`<w:document xmlns:w="${W}" xmlns:m="${M}"><w:body>${body}</w:body></w:document>`);
 return div((await importDocx(await z.generateAsync({type:'uint8array'}))).html);
}
async function nativeDocx(json:any){
 const z=await JSZip.loadAsync(await exportDocx(json));
 return new DOMParser().parseFromString(await z.file('word/document.xml')!.async('string'),'application/xml');
}
const eqDoc=(...src:string[])=>({type:'doc',content:src.map(s=>({type:'paragraph',content:[{type:'equation',attrs:{src:s}}]}))});
const eqText=(el:HTMLElement)=>Array.from(el.querySelectorAll('[data-eq]'),n=>n.getAttribute('data-eq'));
const mrun=(t:string)=>'<m:r><m:t>'+t+'</m:t></m:r>';
const odtNS='xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"';
async function odt(body:string,picture=false){
 const z=new JSZip();
 z.file('content.xml',`<office:document-content ${odtNS}><office:body><office:text>${body}</office:text></office:body></office:document-content>`);
 if(picture)z.file('Pictures/one.png',Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jf5kAAAAASUVORK5CYII='),c=>c.charCodeAt(0)));
 return div((await importOdt(await z.generateAsync({type:'uint8array'}))).html);
}
it('P13-001 includes unary signs and full operands inside superscripts and subscripts',()=>{
 expect(eqHtml(parseEq('x^-23'))).toBe('<i>x</i><sup>-23</sup>');
 expect(eqHtml(parseEq('x_−1'))).toBe('<i>x</i><sub>−1</sub>');
 expect(eqHtml(parseEq('x^+-2'))).toBe('<i>x</i><sup>±2</sup>');
 expect(eqPlain('x^-23')).toBe('x^(-23)');
 expect(eqHtml(parseEq(eqPlain('x^-23')))).toBe(eqHtml(parseEq('x^-23')));
});
it('P13-002 keeps a signed denominator and its exponent within a structural fraction',()=>{
 const html=eqHtml(parseEq('a/-b^2'));
 expect(div(html).querySelector('.eq-d')?.innerHTML).toBe('-<i>b</i><sup>2</sup>');
 expect(eqPlain('a/-b^2')).toBe('a/(-b^2)');
 expect(eqHtml(parseEq(eqPlain('a/-b^2')))).toBe(html);
 expect(div(eqHtml(parseEq('1/−2'))).querySelector('.eq-d')?.textContent).toBe('−2');
});
it('P13-003 imports, edits, renders and exports native Word prescripts as a structured expression',async()=>{
 const el=await docx('<w:p><m:oMath><m:sPre><m:sub>'+mrun('6')+'</m:sub><m:sup>'+mrun('14')+'</m:sup><m:e>'+mrun('C')+'</m:e></m:sPre></m:oMath></w:p>');
 expect(eqText(el)).toEqual(['pre(6;14;C)']);
 const src=eqText(el)[0]!;
 expect(eqPlain(src)).toBe(src);
 const rendered=div(eqHtml(parseEq(src)));
 expect(Array.from(rendered.querySelectorAll('.eq-prescripts > span'),x=>x.textContent)).toEqual(['14','6']);
 expect(rendered.querySelector('i')?.textContent).toBe('C');
 const native=await nativeDocx(eqDoc(src));
 const pre=native.getElementsByTagNameNS(M,'sPre')[0];
 expect(pre?.getElementsByTagNameNS(M,'sub')[0]?.textContent).toBe('6');
 expect(pre?.getElementsByTagNameNS(M,'sup')[0]?.textContent).toBe('14');
 expect(pre?.getElementsByTagNameNS(M,'e')[0]?.textContent).toBe('C');
});
it('P13-004 exports simultaneous post-subscript and superscript as native OMML sSubSup, not nested scripts',async()=>{
 const native=await nativeDocx(eqDoc('x_i^2','y^3_j'));
 const combined=Array.from(native.getElementsByTagNameNS(M,'sSubSup'));
 expect(combined).toHaveLength(2);
 expect(combined.map(n=>['e','sub','sup'].map(k=>n.getElementsByTagNameNS(M,k)[0]?.textContent))).toEqual([['x','i','2'],['y','j','3']]);
 expect(native.getElementsByTagNameNS(M,'sSup')).toHaveLength(0);
 expect(native.getElementsByTagNameNS(M,'sSub')).toHaveLength(0);
});
it('P13-005 preserves non-rounded native DOCX automatic line spacing through import and export',async()=>{
 const el=await docx('<w:p><w:pPr><w:spacing w:line="277" w:lineRule="auto"/></w:pPr>'+run('X')+'</w:p>');
 const line=el.querySelector('p')?.getAttribute('data-lh')!;
 expect(Number(line)*240).toBeCloseTo(277,8);
 const native=await nativeDocx({type:'doc',content:[{type:'paragraph',attrs:{lineHeight:line},content:[{type:'text',text:'X'}]}]});
 expect(native.getElementsByTagNameNS(W,'spacing')[0]?.getAttributeNS(W,'line')).toBe('277');
});
it('P13-006 preserves headings and document order in ODT note bodies and annotations',async()=>{
 const el=await odt('<text:p>Text<text:note text:note-class="footnote"><text:note-body><text:h text:outline-level="1">Heading</text:h><text:p>Body</text:p></text:note-body></text:note>'+
 '<office:annotation><text:p>Before</text:p><text:h text:outline-level="1">Heading</text:h><text:p>After</text:p></office:annotation>Attached</text:p>');
 expect(el.querySelector('[data-footnote]')?.getAttribute('data-footnote')).toBe('Heading\nBody');
 expect(el.querySelector('[data-comment]')?.getAttribute('data-comment')).toBe('Before\nHeading\nAfter');
});
it('P13-007 retains native page-anchored linked ODT images appearing directly in office:text',async()=>{
 const el=await odt('<draw:a xlink:href="https://example.test/guide"><draw:frame text:anchor-type="page" svg:width="2.54cm" svg:height="2.54cm"><draw:image xlink:href="Pictures/one.png"/></draw:frame></draw:a>',true);
 const img=el.querySelector('p a img');
 expect(img?.getAttribute('src')).toMatch(/^data:image\/png;base64,/);
 expect(img?.getAttribute('width')).toBe('96');
 expect(img?.closest('a')?.getAttribute('href')).toBe('https://example.test/guide');
});
it('P13-008 recovers a visible break rather than concatenating Word text separated by a native column break',async()=>{
 const el=await docx('<w:p>'+run('Before')+'<w:r><w:br w:type="column"/></w:r>'+run('After')+'</w:p>');
 expect(el.querySelector('p')?.innerHTML).toBe('Before<br>After');
});
