import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {importOdt} from '../src/io/odt-import';
it('ODT relative character styles are based on surrounding text size and resolve parent chains',async()=>{
 const ns='xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"';
 const zip=new JSZip();zip.file('content.xml',`<office:document-content ${ns}><office:automatic-styles><style:style style:name="Big" style:family="paragraph"><style:text-properties fo:font-size="20pt"/></style:style><style:style style:name="Half" style:family="text"><style:text-properties fo:font-size="50%"/></style:style><style:style style:name="Quarter" style:family="text" style:parent-style-name="Half"><style:text-properties fo:font-size="50%"/></style:style><style:style style:name="Invalid" style:family="text"><style:text-properties fo:font-size="0%"/></style:style></office:automatic-styles><office:body><office:text><text:p text:style-name="Big">Base<text:span text:style-name="Half">Half<text:span text:style-name="Half">Nested</text:span></text:span><text:span text:style-name="Quarter">Quarter</text:span><text:span text:style-name="Invalid">Untouched</text:span></text:p></office:text></office:body></office:document-content>`);
 const root=document.createElement('div');root.innerHTML=(await importOdt(await zip.generateAsync({type:'uint8array'}))).html;
 const byText=new Map(Array.from(root.querySelectorAll<HTMLSpanElement>('span'),el=>[el.textContent,el.style.fontSize]));
 expect(Object.fromEntries(byText)).toMatchObject({Base:'20pt',Half:'10pt',Nested:'5pt',Quarter:'5pt',Untouched:'20pt'});
});
