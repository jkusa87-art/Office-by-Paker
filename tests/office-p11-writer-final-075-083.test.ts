import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {importDocx} from '../src/io/docx-import';
import {exportDocx} from '../src/io/docx-export';
import {importOdt} from '../src/io/odt-import';
import {exportOdt} from '../src/io/odt-export';

const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MC='http://schemas.openxmlformats.org/markup-compatibility/2006';
const run=(text:string)=>'<w:r><w:t>'+text+'</w:t></w:r>';
const p=(text:string,props='')=>'<w:p>'+props+run(text)+'</w:p>';
const div=(html:string)=>{const el=document.createElement('div');el.innerHTML=html;return el;};
async function docx(body:string,styles='',parts:Record<string,string>={}){
 const zip=new JSZip();
 zip.file('word/document.xml',`<w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:mc="${MC}"><w:body>${body}</w:body></w:document>`);
 if(styles)zip.file('word/styles.xml',`<w:styles xmlns:w="${W}">${styles}</w:styles>`);
 for(const [path,xml] of Object.entries(parts))zip.file(path,xml);
 return importDocx(await zip.generateAsync({type:'uint8array'}));
}
const office='urn:oasis:names:tc:opendocument:xmlns:office:1.0', text='urn:oasis:names:tc:opendocument:xmlns:text:1.0',
 style='urn:oasis:names:tc:opendocument:xmlns:style:1.0', fo='urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0';
async function odt(body:string,styles:string){
 const zip=new JSZip();
 zip.file('content.xml',`<office:document-content xmlns:office="${office}" xmlns:text="${text}" xmlns:style="${style}" xmlns:fo="${fo}"><office:automatic-styles>${styles}</office:automatic-styles><office:body><office:text>${body}</office:text></office:body></office:document-content>`);
 return div((await importOdt(await zip.generateAsync({type:'uint8array'}))).html);
}

it('P11-075 honors DOCX paragraph default alignment and explicit style/direct overrides',async()=>{
 const styles='<w:docDefaults><w:pPrDefault><w:pPr><w:jc w:val="both"/></w:pPr></w:pPrDefault></w:docDefaults>'+
 '<w:style w:type="paragraph" w:styleId="Base" w:default="1"><w:name w:val="Normal"/><w:pPr><w:jc w:val="center"/></w:pPr></w:style>'+
 '<w:style w:type="paragraph" w:styleId="Independent"><w:name w:val="Independent"/></w:style>';
 const result=div((await docx(p('Default')+p('Independent','<w:pPr><w:pStyle w:val="Independent"/></w:pPr>')+
   p('Explicit','<w:pPr><w:jc w:val="right"/></w:pPr>'),styles)).html);
 expect(Array.from(result.querySelectorAll('p'),node=>node.style.textAlign)).toEqual(['center','justify','right']);
});
it('P11-076 retains foreign DOCX default run typography and local overriding formatting',async()=>{
 const styles='<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Georgia"/><w:sz w:val="32"/><w:b/></w:rPr></w:rPrDefault></w:docDefaults>'+
 '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:i/></w:rPr></w:style>';
 const result=div((await docx('<w:p>'+run('Inherited')+
 '<w:r><w:rPr><w:b w:val="0"/><w:i w:val="0"/><w:rFonts w:ascii="Arial"/><w:sz w:val="18"/></w:rPr><w:t>Override</w:t></w:r></w:p>',styles)).html);
 const spans=Array.from(result.querySelectorAll<HTMLElement>('span[style]'));
 expect(spans.map(el=>[el.textContent,el.style.fontFamily.replace(/['"]/g,''),el.style.fontSize])).toEqual([['Inherited','Georgia','16pt'],['Override','Arial','9pt']]);
 expect(spans[0].querySelector('em strong')?.textContent).toBe('Inherited');
 expect(spans[1].querySelector('strong,em')).toBeNull();
});
it('P11-077 preserves punctuation in the actual native DOCX custom style name',async()=>{
 const styles='<w:style w:type="paragraph" w:styleId="Custom"><w:name w:val="A &amp; B &quot;x&quot; &lt;1&gt;"/></w:style>';
 const result=div((await docx(p('Sample','<w:pPr><w:pStyle w:val="Custom"/></w:pPr>'),styles)).html);
 expect(result.querySelector('p')?.getAttribute('data-sname')).toBe('A & B "x" <1>');
});
it('P11-078 percent-escaped internal links export the native Unicode bookmark target',async()=>{
 const name='Zażółć';
 const href='#'+encodeURIComponent(name);
 const bytes=await exportDocx({type:'doc',content:[{type:'paragraph',content:[
   {type:'text',text:'Target',marks:[{type:'bookmark',attrs:{name}}]},
   {type:'text',text:'Link',marks:[{type:'link',attrs:{href}}]}
 ]}]});
 const zip=await JSZip.loadAsync(bytes);
 const xml=new DOMParser().parseFromString(await zip.file('word/document.xml')!.async('string'),'application/xml');
 expect(xml.getElementsByTagNameNS(W,'hyperlink')[0].getAttributeNS(W,'anchor')).toBe(name);
 expect(xml.getElementsByTagNameNS(W,'bookmarkStart')[0].getAttributeNS(W,'name')).toBe(name);
 expect(div((await importDocx(bytes)).html).querySelector('a')?.getAttribute('href')).toBe('#'+name);
});
it('P11-079 uses compatibility fallback in a run rather than an unsupported choice',async()=>{
 const result=div((await docx('<w:p><w:r><mc:AlternateContent><mc:Choice Requires="unknown"><w:unsupported/></mc:Choice><mc:Fallback><w:t>Fallback</w:t></mc:Fallback></mc:AlternateContent></w:r></w:p>')).html);
 expect(result.textContent).toBe('Fallback');
});
it('P11-080 retains heading formatting in an ODT list item',async()=>{
 const result=await odt('<text:list><text:list-item><text:h text:style-name="ListHeading" text:outline-level="2">Heading</text:h></text:list-item></text:list>',
 '<style:style style:name="ListHeading" style:family="paragraph"><style:paragraph-properties fo:text-align="center" fo:margin-top="8pt"/></style:style>');
 const heading=result.querySelector('li > p')!;
 expect(heading.textContent).toBe('Heading');
 expect((heading as HTMLElement).style.textAlign).toBe('center');
 expect(heading.getAttribute('data-sb')).toBe('8');
 expect(heading.querySelector('strong')?.textContent).toBe('Heading');
});
it('P11-081 ODT automatic font color explicitly resets an inherited text color',async()=>{
 const result=await odt('<text:p text:style-name="Colored">Outer <text:span text:style-name="Auto">Auto</text:span> Outer</text:p>',
 '<style:style style:name="Colored" style:family="paragraph"><style:text-properties fo:color="#112233"/></style:style>'+
 '<style:style style:name="Auto" style:family="text"><style:text-properties style:use-window-font-color="true"/></style:style>');
 const para=result.querySelector('p')!;
 expect(para.textContent).toBe('Outer Auto Outer');
 expect(Array.from(para.querySelectorAll('span[style]'),node=>node.textContent)).toEqual(['Outer ',' Outer']);
});
it('P11-082 preserves native soft hyphens in DOCX page headers and footers',async()=>{
 const sec='<w:sectPr><w:headerReference w:type="default" r:id="header"/><w:footerReference w:type="default" r:id="footer"/><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>';
 const part=(tag:string)=>`<w:${tag} xmlns:w="${W}"><w:p>${run('a')}<w:r><w:softHyphen/></w:r>${run('b')}</w:p></w:${tag}>`;
 const result=await docx(p('Body')+sec,'',{
   'word/_rels/document.xml.rels':'<Relationships><Relationship Id="header" Target="header.xml"/><Relationship Id="footer" Target="footer.xml"/></Relationships>',
   'word/header.xml':part('hdr'),'word/footer.xml':part('ftr')
 });
 expect(result.page?.header).toBe('a\u00adb');expect(result.page?.footer).toBe('a\u00adb');
});
it('P11-083 preserves fractional ODT line spacing through import and native export',async()=>{
 const result=await odt('<text:p text:style-name="Fractional">Text</text:p>',
 '<style:style style:name="Fractional" style:family="paragraph"><style:paragraph-properties fo:line-height="132.5%"/></style:style>');
 expect(result.querySelector('p')?.getAttribute('data-lh')).toBe('1.325');
 const bytes=await exportOdt({type:'doc',content:[{type:'paragraph',attrs:{lineHeight:'1.325'},content:[{type:'text',text:'Text'}]}]});
 const zip=await JSZip.loadAsync(bytes);
 expect(await zip.file('content.xml')!.async('string')).toContain('fo:line-height="132.5%"');
 expect(div((await importOdt(bytes)).html).querySelector('p')?.getAttribute('data-lh')).toBe('1.325');
});
