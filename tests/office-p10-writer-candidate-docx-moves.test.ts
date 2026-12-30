import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {resolveChanges} from '../src/writer/track';
import {importDocx} from '../src/io/docx-import';
it('imports tracked moves with source and destination, then accepts or rejects the revisions',async()=>{
 const zip=new JSZip();zip.file('word/document.xml',`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:moveFrom w:id="7" w:author="Ewa"><w:r><w:delText>Moved</w:delText></w:r></w:moveFrom><w:r><w:t>Here</w:t></w:r><w:moveTo w:id="8" w:author="Ewa"><w:r><w:t>Moved</w:t></w:r></w:moveTo></w:p></w:body></w:document>`);
 const {html}=await importDocx(await zip.generateAsync({type:'uint8array'}));
 expect(html).toContain('data-del data-id="move7"');expect(html).toContain('data-ins data-id="move8"');
 for(const accept of [true,false]){
  const ed=new Editor({extensions:createExtensions(),content:html});
  try{resolveChanges(ed,null,accept);expect(ed.getText()).toBe(accept?'HereMoved':'MovedHere');}finally{ed.destroy();}
 }
});
