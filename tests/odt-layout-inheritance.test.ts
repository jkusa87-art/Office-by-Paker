import { test, expect } from 'vitest';
import JSZip from 'jszip';
import { importOdt } from '../src/io/odt-import';

const ns = `xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
 xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
 xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"`;
async function read(styles: string, body: string, shared: string) {
  const zip = new JSZip();
  zip.file('content.xml', `<office:document-content ${ns}><office:automatic-styles>${styles}</office:automatic-styles>
    <office:body><office:text>${body}</office:text></office:body></office:document-content>`);
  zip.file('styles.xml', `<office:document-styles ${ns}>${shared}</office:document-styles>`);
  return importOdt(await zip.generateAsync({type:'uint8array'}));
}

test('inherit ODT page breaks independently and isolate same-name styles', async () => {
  const {html} = await read(`
    <style:style style:name="X" style:family="paragraph" style:parent-style-name="Base"><style:paragraph-properties fo:text-align="center"/></style:style>
    <style:style style:name="X" style:family="text"><style:text-properties fo:font-style="italic"/></style:style>
    <style:style style:name="X" style:family="table-cell"/>
    <style:style style:name="Y" style:family="paragraph" style:parent-style-name="X"><style:paragraph-properties fo:break-before="auto"/></style:style>`,
    `<text:p text:style-name="X">A<text:span text:style-name="X">B</text:span></text:p><text:h text:style-name="Y" text:outline-level="2">C</text:h>`,
    `<office:styles><style:style style:name="Base" style:family="paragraph"><style:paragraph-properties fo:break-before="page" fo:break-after="odd-page"/></style:style></office:styles>
    <office:automatic-styles><style:style style:name="X" style:family="paragraph"><style:paragraph-properties fo:text-align="right"/></style:style></office:automatic-styles>`);
  expect(html).toMatch(/^<div data-page-break><\/div><p[^>]*text-align:center[^>]*>A<em>B<\/em><\/p><div data-page-break><\/div><h2[^>]*>C<\/h2><div data-page-break><\/div>$/);
});

test('ODT page dimensions, margin overrides, columns, fields and header whitespace', async () => {
  const {page} = await read('', '<text:p>Test</text:p>', `
    <office:automatic-styles><style:page-layout style:name="L"><style:page-layout-properties fo:page-width="48pc" fo:page-height="1056px" fo:margin="1in" fo:margin-left="12mm">
      <style:columns fo:column-count="2" fo:column-gap="3pc"/></style:page-layout-properties></style:page-layout></office:automatic-styles>
    <office:master-styles><style:master-page style:name="Standard" style:page-layout-name="L">
      <style:header><text:p>Raport<text:s/>2026</text:p><text:p>Dział<text:line-break/>A<text:tab/>B</text:p></style:header>
      <style:footer><text:p>Tom 11 · <text:page-number>42</text:page-number></text:p></style:footer>
      <style:footer-left><text:p><text:page-number>2</text:page-number> Wersja 1</text:p></style:footer-left>
    </style:master-page></office:master-styles>`);
  expect(page).toMatchObject({header:'Raport 2026\nDział\nA\tB',footer:'Tom 11',footerEven:'{#} Wersja 1',num:'footer-center',cols:2});
  expect(page?.w).toBeCloseTo(20.32);
  expect(page?.h).toBeCloseTo(27.94);
  expect(page?.mt).toBeCloseTo(2.54);
  expect(page?.ml).toBeCloseTo(1.2);
  expect(page?.colGap).toBeCloseTo(1.27);
});

const pageStyles = (parts:string,header:string,extra='') => extra +
  '<style:page-layout style:name="layout"><style:page-layout-properties fo:page-width="29.7cm" fo:page-height="21cm" fo:margin="1.251cm"/>'+parts+'</style:page-layout>'+
  '<style:master-page style:name="Standard" style:page-layout-name="layout">'+header+'</style:master-page>';

test('adds LibreOffice header and footer reserved heights to text margins', async()=>{
  const {page}=await read('', '<text:p>A</text:p>',pageStyles(
    '<style:header-style><style:header-footer-properties fo:min-height="1.289cm"/></style:header-style>'+
    '<style:footer-style><style:header-footer-properties svg:height="12mm" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"/></style:footer-style>',
    '<style:header><text:p>H</text:p></style:header><style:footer><text:p>F</text:p></style:footer>'));
  expect(page?.mt).toBeCloseTo(2.54);
  expect(page?.mb).toBeCloseTo(2.451);
});
test('ignores disabled master page content and disabled first and even overrides',async()=>{
  const {page}=await read('', '<text:p>A</text:p>',pageStyles('',
    '<style:header style:display="false"><text:p>Obsolete</text:p></style:header>'+
    '<style:footer-left style:display="false"/><style:header-first style:display="false"/>'));
  expect(page).toMatchObject({header:'',diffFirst:false,diffEven:false});
});
test('reads shared section columns despite colliding paragraph names and converts picas',async()=>{
  const {html}=await read('<style:style style:name="S" style:family="paragraph"/>',
    '<text:section text:style-name="S"><text:p>A</text:p></text:section>',
    '<style:style style:name="S" style:family="section"><style:section-properties><style:columns fo:column-count="2" fo:column-gap="3pc"/></style:section-properties></style:style>');
  expect(html).toContain('data-count="2" data-gap="1.27"');
});
test('validates column counts and invalid gaps on section import',async()=>{
  const {html}=await read('<style:style style:name="S" style:family="section"><style:section-properties><style:columns fo:column-count="2" fo:column-gap="invalid"/></style:section-properties></style:style>',
    '<text:section text:style-name="S"><text:p>A</text:p></text:section>','');
  expect(html).toContain('data-gap="1.25"');
});

test('uses the inherited master of the opening heading rather than the first listed page',async()=>{
  const {page}=await read('<style:style style:name="Lead" style:family="paragraph" style:parent-style-name="Base"/>',
    '<text:h text:style-name="Lead">A</text:h>',pageStyles('','',
    '<style:style style:name="Base" style:family="paragraph" style:master-page-name="Wide"/>')+
    '<style:master-page style:name="Wide" style:page-layout-name="layout"><style:header><text:p>Active</text:p></style:header></style:master-page>');
  expect(page?.header).toBe('Active');
});
test('keeps comments out of printed header text', async()=>{
  const {page}=await read('','<text:p>A</text:p>',pageStyles('',
    '<style:header><text:p>A<office:annotation><text:p>Internal</text:p></office:annotation>B</text:p></style:header>'));
  expect(page?.header).toBe('AB');
});
test('uses paragraph alignment for page numbers without a tab',async()=>{
  const {page}=await read('','<text:p>A</text:p>',pageStyles('',
    '<style:footer><text:p text:style-name="Right"><text:page-number>3</text:page-number></text:p></style:footer>',
    '<style:style style:name="Right" style:family="paragraph"><style:paragraph-properties fo:text-align="end"/></style:style>'));
  expect(page?.num).toBe('footer-right');
});
test('ignores unrelated tabs and removes separators split across spans',async()=>{
  const {page}=await read('','<text:p>A</text:p>',pageStyles('',
    '<style:footer><text:p>A<text:tab/>B</text:p><text:p><text:span>Tom 2 · </text:span><text:span><text:page-number>3</text:page-number></text:span></text:p></style:footer>'));
  expect(page).toMatchObject({footer:'A\tB\nTom 2 · {#}',num:'none'});
});
