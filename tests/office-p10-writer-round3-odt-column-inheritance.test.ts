import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {importOdt} from '../src/io/odt-import';
it('ODT table columns resolve inherited shared widths and explicit overrides even when style names collide between families',async()=>{
 const ns='xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"';
 const zip=new JSZip();zip.file('styles.xml',`<office:document-styles ${ns}><office:styles><style:style style:name="Parent" style:family="table-column"><style:table-column-properties style:column-width="2.54cm"/></style:style></office:styles></office:document-styles>`);
 zip.file('content.xml',`<office:document-content ${ns}><office:automatic-styles><style:style style:name="Child" style:family="table-column" style:parent-style-name="Parent"/><style:style style:name="Child" style:family="paragraph"/><style:style style:name="Narrow" style:family="table-column" style:parent-style-name="Parent"><style:table-column-properties style:column-width="1.27cm"/></style:style></office:automatic-styles><office:body><office:text><table:table><table:table-column table:style-name="Child"/><table:table-column table:style-name="Narrow"/><table:table-row><table:table-cell><text:p>A</text:p></table:table-cell><table:table-cell><text:p>B</text:p></table:table-cell></table:table-row></table:table></office:text></office:body></office:document-content>`);
 const root=document.createElement('div');root.innerHTML=(await importOdt(await zip.generateAsync({type:'uint8array'}))).html;
 expect(Array.from(root.querySelectorAll('td')).map(c=>c.getAttribute('colwidth'))).toEqual(['96','48']);
});
