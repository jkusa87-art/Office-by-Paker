import { test, expect } from 'vitest';
import JSZip from 'jszip';
import { importOdp } from '../src/slides/odp';

const ns = `xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
 xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
 xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
 xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"`;
const size = 'svg:width="10pc" svg:height="5pc"';
async function fixture(body: string, styles = '') {
  const zip = new JSZip();
  zip.file('styles.xml', `<office:document-styles ${ns}>
    <office:font-face-decls><style:font-face style:name="Alias" svg:font-family="'Liberation Sans'"/></office:font-face-decls>
    <office:automatic-styles>
      <style:page-layout style:name="notes"><style:page-layout-properties fo:page-width="10in" fo:page-height="12in"/></style:page-layout>
      <style:page-layout style:name="screen"><style:page-layout-properties fo:page-width="12in" fo:page-height="9in"/></style:page-layout>
    </office:automatic-styles>
    <office:master-styles><style:master-page style:name="M" style:page-layout-name="screen"/></office:master-styles>
  </office:document-styles>`);
  zip.file('content.xml', `<office:document-content ${ns}><office:automatic-styles>${styles}</office:automatic-styles>
    <office:body><office:presentation><draw:page draw:master-page-name="M" draw:style-name="page">${body}</draw:page></office:presentation></office:body>
    </office:document-content>`);
  return importOdp(await zip.generateAsync({type:'uint8array'}));
}
test('ODP uses the active master size, isolates style families and respects explicit overrides', async () => {
  const deck = await fixture(`<draw:frame ${size} presentation:style-name="X" draw:style-name="X"><draw:text-box>
    <text:section><text:list><text:list-header><text:p text:style-name="X">Header</text:p></text:list-header>
    <text:list-item><text:p text:style-name="X">Text<text:span text:style-name="X">Plain</text:span></text:p></text:list-item>
    </text:list></text:section></draw:text-box></draw:frame>`, `
    <style:style style:name="X" style:family="paragraph"><style:paragraph-properties fo:text-align="center"/>
      <style:text-properties fo:font-weight="700" fo:font-style="oblique" style:text-underline-style="solid" style:font-name="Alias"/></style:style>
    <style:style style:name="X" style:family="text"><style:text-properties fo:font-weight="normal" fo:font-style="normal" style:text-underline-style="none"/></style:style>
    <style:style style:name="X" style:family="presentation"><style:graphic-properties draw:fill="solid" draw:fill-color="#ff0000"/></style:style>
    <style:style style:name="X" style:family="graphic"><style:graphic-properties draw:stroke="solid" svg:stroke-color="#112233"/></style:style>
    <style:style style:name="hidden" style:family="drawing-page"><style:drawing-page-properties presentation:background-objects-visible="false"/></style:style>
    <style:style style:name="page" style:family="drawing-page" style:parent-style-name="hidden"><style:drawing-page-properties presentation:background-objects-visible="true"/></style:style>`);
  expect(deck).toMatchObject({w:864,h:648});
  expect(deck.slides[0].hideMaster).toBeFalsy();
  const box = deck.slides[0].els[0];
  expect(box).toMatchObject({w:120,h:60,fill:'#ff0000',line:'#112233'});
  expect(box.paras?.[0].bullet).toBeFalsy();
  expect(box.paras?.[1]).toMatchObject({align:'center',bullet:true,runs:[
    {t:'Text',b:true,i:true,u:true,font:'Liberation Sans'}, {t:'Plain',b:false,i:false,u:false},
  ]});
});

test('ODP recognizes basic shape variants and empty outlined frames', async () => {
  const deck = await fixture(`<draw:circle ${size}/><draw:rect draw:corner-radius="2pt" ${size}/>
    <draw:connector draw:style-name="plain" svg:x1="10pt" svg:y1="12pt" svg:x2="3pt" svg:y2="22pt"/>
    <draw:frame ${size} draw:style-name="plain"><draw:text-box><text:p/></draw:text-box></draw:frame>`,
    `<style:style style:name="arrow" style:family="graphic"><style:graphic-properties draw:stroke="solid" draw:marker-end="Arrow"/></style:style>
     <style:style style:name="plain" style:family="graphic" style:parent-style-name="arrow"><style:graphic-properties draw:marker-end="none"/></style:style>`);
  expect(deck.slides[0].els).toMatchObject([{type:'ellipse'},{type:'roundRect'},{type:'line',w:7,h:10,fh:true},{type:'text',line:'#000000'}]);
});
