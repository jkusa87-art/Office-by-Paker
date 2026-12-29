import { expect, it } from 'vitest';
import JSZip from 'jszip';
import { importOdt } from '../src/io/odt-import';

const ns = [
  'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"',
  'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"',
  'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"',
  'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"',
  'xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"'
].join(' ');
const font = (name:string, family:string) => `<style:font-face style:name="${name}" svg:font-family="'${family}'"/>`;
const textStyle = (name:string, face:string, direct='') => `<style:style style:name="${name}" style:family="text"><style:text-properties style:font-name="${face}" ${direct}/></style:style>`;

it('resolves ODT font-face aliases in shared and automatic styles, keeping explicit families and undeclared names', async () => {
  const zip = new JSZip();
  zip.file('styles.xml', `<office:document-styles ${ns}>
    <office:font-face-decls>${font('Alias','Liberation Serif')}${font('Inherited','Liberation Mono')}</office:font-face-decls>
    <office:styles>${textStyle('Named','Alias')}</office:styles>
  </office:document-styles>`);
  zip.file('content.xml', `<office:document-content ${ns}>
    <office:font-face-decls>${font('Alias','DejaVu Sans')}</office:font-face-decls>
    <office:automatic-styles>${textStyle('Auto','Alias')}${textStyle('FromShared','Inherited')}${textStyle('Direct','Alias','fo:font-family="Calibri"')}${textStyle('Undeclared','Arial')}</office:automatic-styles>
    <office:body><office:text><text:p><text:span text:style-name="Named">One</text:span> <text:span text:style-name="Auto">Two</text:span> <text:span text:style-name="FromShared">Three</text:span> <text:span text:style-name="Direct">Four</text:span> <text:span text:style-name="Undeclared">Five</text:span></text:p></office:text></office:body>
  </office:document-content>`);
  const result = await importOdt(await zip.generateAsync({type:'uint8array'}));
  const html = new DOMParser().parseFromString(result.html,'text/html');
  const actual = Object.fromEntries(Array.from(html.querySelectorAll<HTMLSpanElement>('span[style]')).map(span=>[span.textContent, span.style.fontFamily.replace(/['"]/g,'')]));
  expect(actual).toEqual({One:'Liberation Serif',Two:'DejaVu Sans',Three:'Liberation Mono',Four:'Calibri',Five:'Arial'});
});

