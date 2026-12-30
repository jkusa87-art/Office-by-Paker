import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {importOdt} from '../src/io/odt-import';
const PNG='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
it('ODT reads an embedded binary raster without a package path or external request; rejects invalid or unknown data',async()=>{
 const ns='xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"';
 const zip=new JSZip();zip.file('content.xml',`<office:document-content ${ns}><office:body><office:text><text:p><draw:frame svg:width="2.54cm" svg:height="1.27cm"><draw:image><office:binary-data>${PNG.slice(0,40)}\n ${PNG.slice(40)}</office:binary-data></draw:image><svg:desc>Embedded</svg:desc></draw:frame><draw:frame><draw:image><office:binary-data>YWJj</office:binary-data></draw:image></draw:frame><draw:frame><draw:image xlink:href="https://example.com/p.png"><office:binary-data>!!!!</office:binary-data></draw:image></draw:frame></text:p></office:text></office:body></office:document-content>`);
 const root=document.createElement('div');root.innerHTML=(await importOdt(await zip.generateAsync({type:'uint8array'}))).html;
 const images=root.querySelectorAll('img');expect(images).toHaveLength(1);expect(images[0].getAttribute('src')).toBe('data:image/png;base64,'+PNG);expect(images[0].alt).toBe('Embedded');expect(images[0].getAttribute('width')).toBe('96');expect(images[0].getAttribute('height')).toBe('48');
});
