import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {importOdt} from '../src/io/odt-import';
const ns=`xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"`;
async function read(styles:string,body:string,shared:string='',image=false){
 const zip=new JSZip();zip.file('content.xml',`<office:document-content ${ns}><office:automatic-styles>${styles}</office:automatic-styles><office:body><office:text>${body}</office:text></office:body></office:document-content>`);
 zip.file('styles.xml',`<office:document-styles ${ns}><office:styles>${shared}</office:styles></office:document-styles>`);
 if(image)zip.file('Pictures/p.png','iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLttAAAAABJRU5ErkJggg==',{base64:true});
 const root=document.createElement('div');root.innerHTML=(await importOdt(await zip.generateAsync({type:'uint8array'}))).html;return root;
}
it('ODT applies document default paragraph run formatting and alignment with explicit overrides',async()=>{
 const root=await read(`<style:style style:name="Override" style:family="paragraph"><style:paragraph-properties fo:text-align="left"/><style:text-properties fo:font-weight="normal" fo:color="#112233"/></style:style>`,
 '<text:p>Default</text:p><text:p text:style-name="Override">Override</text:p>',
 `<style:default-style style:family="paragraph"><style:paragraph-properties fo:text-align="center"/><style:text-properties fo:font-family="Georgia" fo:font-size="16pt" fo:font-weight="bold" fo:color="#aabbcc"/></style:default-style>`);
 const paras=root.querySelectorAll('p');expect(paras[0].style.textAlign).toBe('center');expect(paras[0].querySelector('strong')?.textContent).toBe('Default');
 expect(paras[0].querySelector('span')?.getAttribute('style')).toContain('font-size:16pt');
 expect(paras[0].querySelector('span')?.getAttribute('style')).toContain('font-family:');expect(paras[0].querySelector('span')?.getAttribute('style')).toContain('Georgia');
 expect(paras[1].style.textAlign).toBe('left');expect(paras[1].querySelector('strong')).toBeNull();expect(paras[1].querySelector('span')?.getAttribute('style')).toContain('color:#112233');
});
it('ODT inherits table cell fill and missing-border style while allowing explicit resets',async()=>{
 const root=await read(`<style:style style:name="Child" style:family="table-cell" style:parent-style-name="Parent"/><style:style style:name="Reset" style:family="table-cell" style:parent-style-name="Parent"><style:table-cell-properties fo:background-color="transparent" fo:border="0.5pt solid #000000"/></style:style>`,
 `<table:table><table:table-row><table:table-cell table:style-name="Child"><text:p>A</text:p></table:table-cell><table:table-cell table:style-name="Reset"><text:p>B</text:p></table:table-cell></table:table-row></table:table>`,
 `<style:style style:name="Parent" style:family="table-cell"><style:table-cell-properties fo:background-color="#aabbcc" fo:border="none"/></style:style>`);
 const cells=root.querySelectorAll('td');expect(cells[0].dataset.bg).toBe('#aabbcc');expect(cells[0].dataset.bd).toBe('none');
 expect(cells[1].dataset.bg).toBeUndefined();expect(cells[1].dataset.bd).toBeUndefined();
});
it('ODT resolves shared parent graphic style, respects explicit wrap none and graphic family',async()=>{
 const images=(name:string)=>`<draw:frame draw:style-name="${name}" text:anchor-type="paragraph" svg:width="1cm" svg:height="1cm"><draw:image xlink:href="Pictures/p.png"/></draw:frame>`;
 const root=await read(`<style:style style:name="Child" style:family="paragraph"/><style:style style:name="Child" style:family="graphic" style:parent-style-name="Parent"/><style:style style:name="Reset" style:family="graphic" style:parent-style-name="Parent"><style:graphic-properties style:wrap="none"/></style:style>`,
 `<text:p>${images('Child')}${images('Reset')}</text:p>`,`<style:style style:name="Parent" style:family="graphic"><style:graphic-properties style:wrap="parallel" style:horizontal-pos="right"/></style:style>`,true);
 const imgs=root.querySelectorAll('img');expect(imgs).toHaveLength(2);expect(imgs[0].dataset.wrap).toBe('right');expect(imgs[1].dataset.wrap).toBeUndefined();
});
