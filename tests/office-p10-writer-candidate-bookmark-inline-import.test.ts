import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {importOdt} from '../src/io/odt-import';
import {importDocx} from '../src/io/docx-import';
it('imports bookmarks covering only inline image, line break, and footnote in ODT, or OMML equation in DOCX',async()=>{
 const zip=new JSZip();zip.file('content.xml',`<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"><office:body><office:text><text:p><text:bookmark-start text:name="picture"/><draw:frame><draw:image xlink:href="Pictures/p.png"/></draw:frame><text:bookmark-end text:name="picture"/><text:bookmark-start text:name="line"/><text:line-break/><text:bookmark-end text:name="line"/><text:bookmark-start text:name="note"/><text:note text:note-class="footnote"><text:note-body><text:p>Note</text:p></text:note-body></text:note><text:bookmark-end text:name="note"/></text:p></office:text></office:body></office:document-content>`);
 zip.file('Pictures/p.png','iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLttAAAAABJRU5ErkJggg==',{base64:true});
 const root=document.createElement('div');root.innerHTML=(await importOdt(await zip.generateAsync({type:'uint8array'}))).html;
 expect(root.querySelector('[data-bm="picture"] img')).not.toBeNull();expect(root.querySelector('[data-bm="line"] br')).not.toBeNull();expect(root.querySelector('[data-bm="note"] [data-footnote]')).not.toBeNull();
 const word=new JSZip();word.file('word/document.xml',`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body><w:p><w:bookmarkStart w:id="1" w:name="math"/><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath><w:bookmarkEnd w:id="1"/></w:p></w:body></w:document>`);
 root.innerHTML=(await importDocx(await word.generateAsync({type:'uint8array'}))).html;
 expect(root.querySelector('[data-bm="math"] [data-eq="x"]')).not.toBeNull();
});
