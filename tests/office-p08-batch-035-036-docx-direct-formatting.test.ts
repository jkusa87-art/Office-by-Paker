import { expect, it } from 'vitest';
import JSZip from 'jszip';
import { importDocx } from '../src/io/docx-import';

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
async function docx(body:string, styles:string='') {
  const zip = new JSZip();
  zip.file('word/document.xml', `<w:document xmlns:w="${w}"><w:body>${body}</w:body></w:document>`);
  if(styles) zip.file('word/styles.xml',`<w:styles xmlns:w="${w}">${styles}</w:styles>`);
  const result = await importDocx(await zip.generateAsync({type:'uint8array'}));
  return new DOMParser().parseFromString(result.html,'text/html');
}
it('retains explicit heading run fonts and sizes while normalizing inherited heading style', async () => {
  const html = await docx('<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'+
    '<w:r><w:t>Heading</w:t></w:r>'+
    '<w:r><w:rPr><w:rFonts w:ascii="Calibri"/><w:sz w:val="22"/></w:rPr><w:t>Small</w:t></w:r>'+
    '<w:r><w:rPr><w:rStyle w:val="Custom"/></w:rPr><w:t>Styled</w:t></w:r></w:p>',
    '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>'+
    '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="Heading 1"/><w:rPr><w:b/><w:rFonts w:ascii="Arial"/><w:sz w:val="44"/></w:rPr></w:style>'+
    '<w:style w:type="character" w:styleId="Custom"><w:name w:val="Custom"/><w:rPr><w:rFonts w:ascii="Courier New"/><w:sz w:val="32"/></w:rPr></w:style>');
  const heading = html.querySelector('h1')!;
  expect(heading.textContent).toBe('HeadingSmallStyled');
  expect(heading.firstChild?.nodeType).toBe(3);
  const runs = Array.from(heading.querySelectorAll<HTMLSpanElement>('span[style]'));
  expect(runs.map(r=>[r.textContent,r.style.fontFamily.replace(/['"]/g,''),r.style.fontSize])).toEqual([
    ['Small','Calibri','11pt'], ['Styled','Courier New','16pt']
  ]);
});
it('preserves direct hyperlink font color but retains default presentation for ordinary links', async () => {
  const html=await docx('<w:p><w:bookmarkStart w:id="1" w:name="target"/><w:r><w:t>Target</w:t></w:r><w:bookmarkEnd w:id="1"/>'+
    '<w:hyperlink w:anchor="target"><w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:t>Red link</w:t></w:r></w:hyperlink>'+
    '<w:hyperlink w:anchor="target"><w:r><w:t>Ordinary link</w:t></w:r></w:hyperlink></w:p>');
  const links=html.querySelectorAll('a[href="#target"]');
  expect(links).toHaveLength(2);
  expect(links[0].querySelector('span')?.style.color).toBe('rgb(255, 0, 0)');
  expect(links[1].querySelector('span[style]')).toBeNull();
});

