import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {parseEq,eqHtml,eqPlain} from '../src/writer/equation';
import {importDocx} from '../src/io/docx-import';
import {exportDocx} from '../src/io/docx-export';
import {importOdt} from '../src/io/odt-import';
import {exportOdt} from '../src/io/odt-export';

const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const M='http://schemas.openxmlformats.org/officeDocument/2006/math';
const div=(html:string)=>{const el=document.createElement('div');el.innerHTML=html;return el;};
const run=(text:string)=>'<w:r><w:t>'+text+'</w:t></w:r>';
async function docx(body:string,styles='',parts:Record<string,string>={}){
 const z=new JSZip(); z.file('word/document.xml',`<w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:m="${M}"><w:body>${body}</w:body></w:document>`);
 if(styles)z.file('word/styles.xml',`<w:styles xmlns:w="${W}">${styles}</w:styles>`);
 for(const [k,v] of Object.entries(parts))z.file(k,v);
 return importDocx(await z.generateAsync({type:'uint8array'}));
}
async function nativeDocx(json:any){
 const z=await JSZip.loadAsync(await exportDocx(json));
 return new DOMParser().parseFromString(await z.file('word/document.xml')!.async('string'),'application/xml');
}
const eqDoc=(...src:string[])=>({type:'doc',content:src.map(s=>({type:'paragraph',content:[{type:'equation',attrs:{src:s}}]}))});
const eqText=(el:HTMLElement)=>Array.from(el.querySelectorAll('[data-eq]'),n=>n.getAttribute('data-eq'));
const mrun=(t:string)=>'<m:r><m:t>'+t+'</m:t></m:r>';
const odtNS='xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"';
async function odt(body:string,styles='',shared=''){
 const z=new JSZip();
 z.file('content.xml',`<office:document-content ${odtNS}><office:automatic-styles>${styles}</office:automatic-styles><office:body><office:text>${body}</office:text></office:body></office:document-content>`);
 if(shared)z.file('styles.xml',`<office:document-styles ${odtNS}><office:styles>${shared}</office:styles></office:document-styles>`);
 return div((await importOdt(await z.generateAsync({type:'uint8array'}))).html);
}
it('P13-041 consistently uses the latest ODT default paragraph declaration, retaining unrelated inherited properties',async()=>{
 const shared='<style:default-style style:family="paragraph"><style:paragraph-properties fo:margin-top="8pt" fo:margin-bottom="11pt" fo:text-align="left"/></style:default-style>';
 const local='<style:default-style style:family="paragraph"><style:paragraph-properties fo:margin-top="13pt" fo:text-align="center"/></style:default-style>';
 const el=await odt('<text:p>Text</text:p>',local,shared);
 const p=el.querySelector('p')!;
 expect([p.getAttribute('data-sb'),p.getAttribute('data-sa'),p.style.textAlign]).toEqual(['13','11','center']);
});
it('P13-042 preserves fractional absolute and minimum ODT line spacing through native roundtrip',async()=>{
 const styles='<style:style style:name="A" style:family="paragraph"><style:paragraph-properties fo:line-height="14.125pt"/></style:style>'+
 '<style:style style:name="B" style:family="paragraph"><style:paragraph-properties style:line-height-at-least="18.375pt"/></style:style>';
 const el=await odt('<text:p text:style-name="A">A</text:p><text:p text:style-name="B">B</text:p>',styles);
 const lines=Array.from(el.querySelectorAll('p'),n=>n.getAttribute('data-lh'));
 expect(lines).toEqual(['14.125pt','min18.375pt']);
 const bytes=await exportOdt({type:'doc',content:lines.map(lineHeight=>({type:'paragraph',attrs:{lineHeight},content:[{type:'text',text:'X'}]}))});
 expect(Array.from(div((await importOdt(bytes)).html).querySelectorAll('p'),n=>n.getAttribute('data-lh'))).toEqual(lines);
 const z=await JSZip.loadAsync(bytes),xml=await z.file('content.xml')!.async('string');
 expect(xml).toContain('fo:line-height="14.125pt"');expect(xml).toContain('style:line-height-at-least="18.375pt"');
});
it('P13-043 resolves native DOCX hundredths-of-line spacing with an exact inherited line height and direct override',async()=>{
 const styles='<w:style w:type="paragraph" w:styleId="Base"><w:pPr><w:spacing w:lineRule="exact" w:line="300" w:beforeLines="150" w:afterLines="100"/></w:pPr></w:style>';
 const p=(s:string)=>'<w:p><w:pPr><w:pStyle w:val="Base"/>'+s+'</w:pPr>'+run('X')+'</w:p>';
 const el=div((await docx(p('')+p('<w:spacing w:before="100" w:afterLines="50"/>'),styles)).html);
 expect(Array.from(el.querySelectorAll('p'),n=>[n.getAttribute('data-sb'),n.getAttribute('data-sa')])).toEqual([['22.5','15'],['5','7.5']]);
});
it('P13-044 exports conventional lower and upper mathematical limits as native OMML rather than ordinary scripts',async()=>{
 const native=await nativeDocx(eqDoc('lim_(x→0)','lim^(n→inf)','x_2'));
 const low=native.getElementsByTagNameNS(M,'limLow')[0],upper=native.getElementsByTagNameNS(M,'limUpp')[0];
 expect(low?.getElementsByTagNameNS(M,'e')[0]?.textContent).toBe('lim');
 expect(low?.getElementsByTagNameNS(M,'lim')[0]?.textContent).toBe('x→0');
 expect(upper?.getElementsByTagNameNS(M,'lim')[0]?.textContent).toBe('n→∞');
 expect(native.getElementsByTagNameNS(M,'sSub')).toHaveLength(1);
});
it('P13-045 native OMML accents preserve editable base, accent code and native exported accent',async()=>{
 const el=div((await docx('<w:p><m:oMath><m:acc><m:accPr><m:chr m:val="&#x20D7;"/></m:accPr><m:e>'+mrun('v')+'</m:e></m:acc></m:oMath></w:p>')).html);
 const src=eqText(el)[0]!;expect(src).toBe('acc(20D7;v)');
 expect(eqPlain(src)).toBe(src);expect(div(eqHtml(parseEq(src))).querySelector('.eq-accent')?.textContent).toBe('→v');
 const native=await nativeDocx(eqDoc(src));
 const accent=native.getElementsByTagNameNS(M,'acc')[0];
 expect(accent?.getElementsByTagNameNS(M,'chr')[0]?.getAttributeNS(M,'val')).toBe('\u20d7');
 expect(accent?.getElementsByTagNameNS(M,'e')[0]?.textContent).toBe('v');
});
it('P13-046 native OMML overbars and underbars preserve their distinct position and mathematical body',async()=>{
 const f=(pos:string,t:string)=>'<w:p><m:oMath><m:bar><m:barPr><m:pos m:val="'+pos+'"/></m:barPr><m:e>'+mrun(t)+'</m:e></m:bar></m:oMath></w:p>';
 const el=div((await docx(f('top','x')+f('bot','y'))).html);
 expect(eqText(el)).toEqual(['bar(x)','underbar(y)']);
 expect(div(eqHtml(parseEq('bar(x)'))).querySelector<HTMLElement>('.eq-bar')?.style.textDecoration).toBe('overline');
 expect(div(eqHtml(parseEq('underbar(y)'))).querySelector<HTMLElement>('.eq-bar')?.style.textDecoration).toBe('underline');
 const native=await nativeDocx(eqDoc('bar(x)','underbar(y)'));
 expect(Array.from(native.getElementsByTagNameNS(M,'pos'),n=>n.getAttributeNS(M,'val'))).toEqual(['top','bot']);
 expect(Array.from(native.getElementsByTagNameNS(M,'bar'),n=>n.getElementsByTagNameNS(M,'e')[0]?.textContent)).toEqual(['x','y']);
});
it('P13-047 preserves valid native Word symbol characters in plain-text notes, comments and headers',async()=>{
 const symbols='<w:r><w:sym w:font="Arial" w:char="03A9"/><w:sym w:font="Arial" w:char="D800"/></w:r>';
 const sec='<w:sectPr><w:headerReference w:type="default" r:id="header"/><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>';
 const parts={
  'word/footnotes.xml':`<w:footnotes xmlns:w="${W}"><w:footnote w:id="1"><w:p>${symbols}</w:p></w:footnote></w:footnotes>`,
  'word/comments.xml':`<w:comments xmlns:w="${W}"><w:comment w:id="2"><w:p>${symbols}</w:p></w:comment></w:comments>`,
  'word/header.xml':`<w:hdr xmlns:w="${W}"><w:p>${symbols}</w:p></w:hdr>`,
  'word/_rels/document.xml.rels':'<Relationships><Relationship Id="header" Target="header.xml"/></Relationships>'
 };
 const result=await docx('<w:p><w:commentRangeStart w:id="2"/>'+run('X')+'<w:commentRangeEnd w:id="2"/><w:r><w:footnoteReference w:id="1"/></w:r></w:p>'+sec,'',parts);
 const el=div(result.html);
 expect(el.querySelector('[data-footnote]')?.getAttribute('data-footnote')).toBe('Ω');
 expect(el.querySelector('[data-comment]')?.getAttribute('data-comment')).toBe('Ω');
 expect(result.page?.header).toBe('Ω');
});
it('P13-048 linked equations keep a native clickable hyperlink in DOCX and retain the hyperlink around ODT linear math fallback',async()=>{
 const href='https://example.test/guide',json={type:'doc',content:[{type:'paragraph',content:[{type:'equation',attrs:{src:'x^2'},marks:[{type:'link',attrs:{href}}]}]}]};
 const native=await nativeDocx(json);
 expect(native.getElementsByTagNameNS(W,'hyperlink')[0]?.getElementsByTagNameNS(M,'oMath')).toHaveLength(1);
 const el=div((await importOdt(await exportOdt(json))).html);
 expect(el.querySelector('a')?.getAttribute('href')).toBe(href);
 expect(el.querySelector('a')?.textContent).toBe('x^2');
});
