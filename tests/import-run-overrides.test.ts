import { test, expect } from 'vitest';
import JSZip from 'jszip';
import { importDocx } from '../src/io/docx-import';
import { importOdt } from '../src/io/odt-import';

test('ODT nested text styles override inherited formatting locally', async () => {
  const zip = new JSZip();
  zip.file('content.xml', `<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
    xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
    xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">
    <office:automatic-styles>
      <style:style style:name="A" style:family="text"><style:text-properties fo:font-weight="bold" fo:font-style="italic"
        style:text-underline-style="solid" style:text-line-through-style="solid" style:text-position="super 58%" fo:background-color="#ffff00"/></style:style>
      <style:style style:name="B" style:family="text"><style:text-properties fo:font-weight="normal" fo:font-style="normal"
        style:text-underline-style="none" style:text-line-through-style="none" style:text-position="0% 100%" fo:background-color="transparent"/></style:style>
      <style:style style:name="C" style:family="text" style:parent-style-name="B"><style:text-properties fo:font-style="oblique" style:text-position="sub 58%"/></style:style>
    </office:automatic-styles>
    <office:body><office:text><text:p><text:span text:style-name="A">X<text:span text:style-name="B">plain</text:span><text:span text:style-name="C">Y</text:span>Z</text:span></text:p></office:text></office:body>
  </office:document-content>`);
  const { html } = await importOdt(await zip.generateAsync({type:'uint8array'}));
  expect(html).toContain('</mark>plain<sub><em>Y</em></sub><mark');
  for (const letter of ['X','Z']) expect(html).toContain(`<sup><s><u><em><strong>${letter}</strong></em></u></s></sup>`);
});

test('DOCX character style can be overridden by direct run properties', async () => {
  const zip = new JSZip();
  const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  zip.file('word/styles.xml', `<w:styles xmlns:w="${ns}"><w:style w:type="character" w:styleId="A"><w:rPr>
    <w:color w:val="ff0000"/><w:highlight w:val="yellow"/><w:vertAlign w:val="superscript"/>
    </w:rPr></w:style></w:styles>`);
  const run = (props:string, text:string) => `<w:r><w:rPr><w:rStyle w:val="A"/>${props}</w:rPr><w:t>${text}</w:t></w:r>`;
  const clear = '<w:color w:val="auto"/><w:highlight w:val="none"/>';
  zip.file('word/document.xml', `<w:document xmlns:w="${ns}"><w:body><w:p>${run('', 'A')}
    ${run(clear+'<w:vertAlign w:val="baseline"/>','plain')}
    ${run(clear+'<w:vertAlign w:val="subscript"/>','B')}
    ${run(clear+'<w:position w:val="0"/><w:dstrike/>','C')}
    ${run('<w:color w:val="auto"/><w:shd w:val="nil"/><w:position w:val="-4"/>','D')}
    </w:p></w:body></w:document>`);
  const { html } = await importDocx(await zip.generateAsync({type:'uint8array'}));
  expect(html).toContain('color:#ff0000');
  // Direct double-strike now has its own native/editor representation (P16-003).
  expect(html).toContain('<sup>A</sup></span></mark>plain<sub>B</sub><s data-paker-double-strike="1" style="text-decoration-style:double">C</s><sub>D</sub>');
});
