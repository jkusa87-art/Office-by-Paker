import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {importDocx} from '../src/io/docx-import';
const PNG='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
it('imports legacy VML pictures from local DOCX relationships with their dimensions and alt, without external fetch',async()=>{
 const zip=new JSZip();zip.file('word/document.xml',`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:o="urn:schemas-microsoft-com:office:office"><w:body><w:p><w:r><w:pict><v:shape style="width:108pt;height:1in" alt="Legacy picture"><v:imagedata r:id="img" o:title="Title"/></v:shape></w:pict></w:r><w:r><w:pict><v:shape><v:imagedata r:id="remote"/></v:shape></w:pict></w:r></w:p></w:body></w:document>`);
 zip.file('word/_rels/document.xml.rels',`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="img" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/><Relationship Id="remote" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="https://example.com/image.png" TargetMode="External"/></Relationships>`);
 zip.file('word/media/p.png',PNG,{base64:true});
 const root=document.createElement('div');root.innerHTML=(await importDocx(await zip.generateAsync({type:'uint8array'}))).html;
 const images=root.querySelectorAll('img');expect(images).toHaveLength(1);
 expect(images[0].getAttribute('src')).toBe('data:image/png;base64,'+PNG);expect(images[0].getAttribute('width')).toBe('144');expect(images[0].getAttribute('height')).toBe('96');expect(images[0].alt).toBe('Legacy picture');expect(images[0].title).toBe('Title');
});
