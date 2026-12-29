import { expect, it } from 'vitest';
import JSZip from 'jszip';
import { importOdt } from '../src/io/odt-import';

const ns = [
  'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"',
  'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"',
  'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"',
  'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"',
  'xmlns:xlink="http://www.w3.org/1999/xlink"'
].join(' ');
const style=(name:string, attrs:string) => `<style:style style:name="${name}" style:family="text"><style:text-properties ${attrs}/></style:style>`;
async function odt(styles:string, body:string) {
  const zip=new JSZip();
  zip.file('content.xml',`<office:document-content ${ns}><office:automatic-styles>${styles}</office:automatic-styles><office:body><office:text>${body}</office:text></office:body></office:document-content>`);
  return new DOMParser().parseFromString((await importOdt(await zip.generateAsync({type:'uint8array'}))).html,'text/html');
}
it('imports actual absolute ODT font sizes in mm, cm, in and pc units',async()=>{
  const sizes=[['Mm','5mm'],['Cm','1cm'],['In','0.5in'],['Pc','1pc'],['Pt','13pt'],['Px','16px']];
  const doc=await odt(sizes.map(([name,size])=>style(name,`fo:font-size="${size}"`)).join(''),
    '<text:p>'+sizes.map(([name])=>`<text:span text:style-name="${name}">${name}</text:span>`).join('')+'</text:p>');
  const actual=Array.from(doc.querySelectorAll<HTMLSpanElement>('span[style]')).map(span=>span.style.fontSize);
  expect(actual).toHaveLength(sizes.length);
  // Compare the actual CSSOM serialization with an independently calculated value.
  // Browsers round length strings (e.g. 14.173228...pt to 14.1732pt).
  const normalized=document.createElement('span');
  for(const [i,pt] of [5*72/25.4,72/2.54,36,12,13].entries()) {
    normalized.style.fontSize=`${pt}pt`;
    expect(actual[i]).toBe(normalized.style.fontSize);
  }
  expect(actual[5]).toBe('16px');
});
it('preserves ODT hyperlink character styles and nested span overrides',async()=>{
  const doc=await odt(style('LinkStyle','fo:color="#ff0000" fo:font-style="italic"')+style('Nested','fo:color="#0000ff"'),
    '<text:p><text:a xlink:href="https://example.com" text:style-name="LinkStyle">Red<text:span text:style-name="Nested">Blue</text:span></text:a></text:p>');
  const link=doc.querySelector<HTMLAnchorElement>('a')!;
  expect(link.getAttribute('href')).toBe('https://example.com');
  expect(link.querySelectorAll('em')).toHaveLength(2);
  const spans=Array.from(link.querySelectorAll<HTMLSpanElement>('span[style]'));
  expect(spans.map(span=>[span.textContent,span.style.color])).toEqual([['Red','rgb(255, 0, 0)'],['Blue','rgb(0, 0, 255)']]);
});

