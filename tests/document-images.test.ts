import { test, expect } from 'vitest';
import PakerZip from '../src/io/paker-zip.mjs';
import { importDocx } from '../src/io/docx-import';
import { importOdt } from '../src/io/odt-import';
import { exportOdt } from '../src/io/odt-export';
import { packageImage } from '../src/io/package-image';

const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII=';
const src = 'data:image/png;base64,' + png;

test('image paths remain inside the archive and literal names take priority', async () => {
  const zip = new PakerZip();
  zip.file('a b.png', 'other');
  zip.file('a%20b.png', png, {base64:true});
  expect(await packageImage(zip, '/a%20b.png')).toBe(src);
  for (const bad of ['../a%20b.png','//a%20b.png','https://server/a%20b.png','%2e%2e/a%20b.png']) {
    expect(await packageImage(zip, bad)).toBeNull();
  }
});

test('DOCX inline breaks, positional tabs, hyphens and encoded image relationship', async () => {
  const zip = new PakerZip();
  zip.file('word/document.xml', `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
    xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><w:body><w:p><w:r>
    <w:t>X</w:t><w:cr/><w:t>A</w:t><w:noBreakHyphen/><w:t>B</w:t><w:softHyphen/><w:t>C</w:t><w:ptab/><w:t>D</w:t>
    <w:drawing><wp:inline><wp:extent cx="952500"/><wp:docPr title="A &amp; B"/><a:blip r:embed="i"/></wp:inline></w:drawing>
    </w:r></w:p></w:body></w:document>`);
  zip.file('word/_rels/document.xml.rels','<Relationships><Relationship Id="i" Target="../media/a%20b.png"/></Relationships>');
  zip.file('media/a b.png', png, {base64:true});
  const {html} = await importDocx(await zip.generateAsync({type:'uint8array'}));
  expect(html).toContain('X<br>A‑B\u00adC\tD');
  expect(html).toContain(`<img src="${src}" alt="A &amp; B" title="A &amp; B" width="100">`);
});

test('ODT image title and description survive export, alternate preview and single dimension', async () => {
  const data = await exportOdt({ type:'doc', content:[{type:'paragraph', content:[
    {type:'image', attrs:{src, title:'Rysunek 1', alt:'Mapa & opis'}}
  ]}]});
  const zip = await PakerZip.loadAsync(data);
  const xml = await zip.file('content.xml')!.async('string');
  const expected = `<img src="${src}" alt="Mapa &amp; opis" title="Rysunek 1"`;
  expect((await importOdt(data)).html).toContain(expected);
  zip.file('content.xml', xml.replace(/svg:width="[^"]+"/, '').replace(/svg:height="[^"]+"/,'svg:height="1in"')
    .replace('<draw:image ', '<draw:image xlink:href="Pictures/missing.emf"/><draw:image ')
    .replace('xlink:href="Pictures/img1.png"', 'xlink:href="./Pictures/My%20image.png"'));
  zip.file('Pictures/My image.png', png, {base64:true});
  expect((await importOdt(await zip.generateAsync({type:'uint8array'}))).html).toContain(expected + ' height="96">');
});
