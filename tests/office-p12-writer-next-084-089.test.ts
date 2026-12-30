import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {importDocx} from '../src/io/docx-import';
import {importOdt} from '../src/io/odt-import';

const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WP='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A='http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC='http://schemas.openxmlformats.org/drawingml/2006/picture';
const div=(html:string)=>{const el=document.createElement('div');el.innerHTML=html;return el;};
const run=(text:string)=>'<w:r><w:t>'+text+'</w:t></w:r>';
const p=(pr:string,text='X')=>'<w:p><w:pPr>'+pr+'</w:pPr>'+run(text)+'</w:p>';
async function docx(body:string,styles='',parts:Record<string,string|Uint8Array>={}){
 const z=new JSZip(); z.file('word/document.xml',`<w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:pic="${PIC}"><w:body>${body}</w:body></w:document>`);
 if(styles)z.file('word/styles.xml',`<w:styles xmlns:w="${W}">${styles}</w:styles>`);
 for(const [name,value] of Object.entries(parts))z.file(name,value);
 return div((await importDocx(await z.generateAsync({type:'uint8array'}))).html);
}
const paraStyles='<w:style w:type="paragraph" w:styleId="Base"><w:pPr><w:bidi/><w:jc w:val="start"/><w:ind w:start="1440" w:end="720"/></w:pPr></w:style>'+
 '<w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Base"/></w:style>';
const child='<w:pStyle w:val="Child"/>';
it('P12-084 maps inherited logical DOCX alignment and explicit LTR reset to the correct physical side',async()=>{
 const el=await docx(p(child)+p(child+'<w:jc w:val="end"/>')+p(child+'<w:bidi w:val="0"/>')+p(child+'<w:jc w:val="left"/>'),paraStyles);
 expect(Array.from(el.querySelectorAll('p'),n=>n.style.textAlign)).toEqual(['right','left','left','left']);
});
it('P12-085 resolves inherited DOCX logical indentation per effective direction and direct physical override',async()=>{
 const el=await docx(p(child)+p(child+'<w:ind w:right="360"/>')+
 p(child+'<w:bidi w:val="0"/>')+p(child+'<w:ind w:start="720" w:right="1440"/>'),paraStyles);
 const margins=Array.from(el.querySelectorAll('p'),n=>[Number(n.getAttribute('data-il')),Number(n.getAttribute('data-ir'))]);
 expect(margins).toEqual([[1.27,2.54],[1.27,0.64],[2.54,1.27],[1.27,1.27]]);
});
it('P12-086 maps inherited ODT logical alignment using writing mode, preserving explicit LTR reset',async()=>{
 const z=new JSZip();
 z.file('content.xml',`<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">
 <office:automatic-styles><style:style style:name="B" style:family="paragraph"><style:paragraph-properties fo:text-align="start" style:writing-mode="rl-tb"/></style:style>
 <style:style style:name="C" style:family="paragraph" style:parent-style-name="B"/>
 <style:style style:name="D" style:family="paragraph" style:parent-style-name="C"><style:paragraph-properties fo:text-align="end"/></style:style>
 <style:style style:name="L" style:family="paragraph" style:parent-style-name="C"><style:paragraph-properties style:writing-mode="lr-tb"/></style:style></office:automatic-styles>
 <office:body><office:text>${['B','C','D','L'].map(s=>`<text:p text:style-name="${s}">X</text:p>`).join('')}</office:text></office:body></office:document-content>`);
 const el=div((await importOdt(await z.generateAsync({type:'uint8array'}))).html);
 expect(Array.from(el.querySelectorAll('p'),n=>n.style.textAlign)).toEqual(['right','right','left','left']);
});
it('P12-087 imports native simple and complex Word HYPERLINK fields as formatted links without linking unsafe schemes',async()=>{
 const f=(t:string)=>'<w:r><w:fldChar w:fldCharType="'+t+'"/></w:r>';
 const simple='<w:fldSimple w:instr="HYPERLINK &quot;https://example.test/guide&quot; \\l &quot;rozdział 1&quot;"><w:r><w:rPr><w:b/></w:rPr><w:t>Link</w:t></w:r></w:fldSimple>';
 const complex=f('begin')+'<w:r><w:instrText> HYPERLINK \\l &quot;lokalny&quot; </w:instrText></w:r>'+f('separate')+run('Inside')+f('end');
 const unsafe='<w:fldSimple w:instr="HYPERLINK &quot; javascript:alert(1)&quot;">'+run('Unsafe')+'</w:fldSimple>';
 const el=await docx('<w:p>'+simple+complex+unsafe+'</w:p>');
 expect(Array.from(el.querySelectorAll('a'),n=>n.getAttribute('href'))).toEqual(['https://example.test/guide#rozdzia%C5%82%201','#lokalny']);
 expect(el.querySelector('a strong')?.textContent).toBe('Link');
 expect(el.textContent).toBe('LinkInsideUnsafe');
});
const parts={'word/_rels/document.xml.rels':`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${R}/image" Target="media/image.png"/></Relationships>`,
 'word/media/image.png':Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jf5kAAAAASUVORK5CYII='),c=>c.charCodeAt(0))};
const picture=(dp:string,extent:string,meta:string,shape:string)=>`<w:p><w:r><w:drawing><wp:inline>${extent}${dp}<a:graphic><a:graphicData><pic:pic><pic:nvPicPr>${meta}</pic:nvPicPr><pic:blipFill><a:blip r:embed="r1"/></pic:blipFill><pic:spPr><a:xfrm>${shape}</a:xfrm></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
it('P12-088 preserves native picture-level alt text and title when drawing-level metadata is absent, respecting overrides',async()=>{
 const meta='<pic:cNvPr descr="Picture alt" title="Picture title"/>';
 const el=await docx(picture('<wp:docPr/>','',meta,'')+picture('<wp:docPr descr="Drawing alt" title="Drawing title"/>','',meta,''),'',parts);
 expect(Array.from(el.querySelectorAll('img'),n=>[n.getAttribute('alt'),n.getAttribute('title')])).toEqual([['Picture alt','Picture title'],['Drawing alt','Drawing title']]);
});
it('P12-089 recovers native picture transform extents when wp:extent is missing or invalid, without overriding valid dimensions',async()=>{
 const shape='<a:ext cx="952500" cy="476250"/>';
 const el=await docx(picture('','','',shape)+picture('','<wp:extent cx="1905000" cy="0"/>','',shape),'',parts);
 expect(Array.from(el.querySelectorAll('img'),n=>[n.getAttribute('width'),n.getAttribute('height')])).toEqual([['100','50'],['200','50']]);
});
