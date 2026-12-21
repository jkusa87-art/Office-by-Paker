import { test, expect } from 'vitest';
import JSZip from 'jszip';
import { importOds, exportOds } from '../src/sheets/ods';

const ns = `xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
 xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
 xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
 xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"`;
const style = (name:string, parent:string, body:string, family='cell') =>
  `<style:style style:name="${name}" style:family="table-${family}" style:parent-style-name="${parent}">${body}</style:style>`;
const cell = (name:string) => `<table:table-cell table:style-name="${name}" office:value-type="float" office:value="2"/>`;
async function read(styles:string, table:string, shared='') {
  const zip = new JSZip();
  zip.file('styles.xml', `<office:document-styles ${ns}><office:styles>${shared}</office:styles></office:document-styles>`);
  zip.file('content.xml', `<office:document-content ${ns}><office:automatic-styles>${styles}</office:automatic-styles>
    <office:body><office:spreadsheet><table:table table:name="Test">${table}</table:table></office:spreadsheet></office:body>
    </office:document-content>`);
  return importOds(await zip.generateAsync({type:'uint8array'}));
}

test('ODS resolves forward references and cross-file cell styles without leaking overrides', async () => {
  const wb = await read(
    style('child','mid',`<style:text-properties fo:font-weight="normal" fo:font-style="normal" style:text-underline-style="none"/>
      <style:table-cell-properties fo:background-color="transparent" fo:wrap-option="no-wrap" fo:border-left="none"/>`) +
    style('mid','base','<style:paragraph-properties fo:text-align="center"/>') +
    style('clear','mid','<style:table-cell-properties fo:border="none"/>'),
    `<table:table-row>${cell('child')}${cell('mid')}${cell('clear')}</table:table-row>`,
    style('base','',`<style:text-properties fo:font-weight="bold" fo:font-style="oblique" style:text-underline-style="solid" fo:color="#008800"/>
      <style:table-cell-properties fo:background-color="#ffaa00" fo:wrap-option="wrap" fo:border="2pt solid #0000ff"/>`));
  const cells = wb.sheets[0].cells;
  expect(cells['0,0'].s).toMatchObject({align:'center',color:'#008800',bd:'tbr',b:false,i:false,u:false,wrap:false});
  expect(cells['0,0'].s?.bg).toBeUndefined();
  expect(cells['0,1'].s).toMatchObject({b:true,i:true,u:true,wrap:true,bd:'tblr',bg:'#ffaa00',bw:'medium',bc:'#0000ff'});
  expect(cells['0,2'].s?.bd).toBeUndefined();
  expect(cells['0,2'].s?.bc).toBeUndefined();
  const back = (await importOds(await exportOds(wb))).sheets[0];
  expect(back.cells['0,0'].s).toMatchObject({bd:'tbr',align:'center',color:'#008800'});
  expect(back.cells['0,0'].s?.b).toBeFalsy();
});

test('collapsed nested groups inherit dimensions independently by style family', async () => {
  const wb = await read(
    style('child','base','','row') + style('child','base','','column') +
    style('base','','<style:table-row-properties style:row-height="2pc"/>','row') +
    style('base','','<style:table-column-properties style:column-width="99px"/>','column') +
    style('loop','loop','<style:text-properties fo:font-weight="bold"/>'),
    `<table:table-column-group table:display="0"><table:table-columns>
      <table:table-column table:style-name="child" table:number-columns-repeated="2"/>
    </table:table-columns></table:table-column-group><table:table-column/>
    <table:table-row-group table:display="false"><table:table-rows>
      <table:table-row table:style-name="child" table:number-rows-repeated="2">${cell('loop')}</table:table-row>
    </table:table-rows></table:table-row-group><table:table-row>${cell('loop')}</table:table-row>`);
  const sh = wb.sheets[0];
  expect(sh.hidden).toEqual({0:true,1:true});
  expect(sh.hiddenCols).toEqual({0:true,1:true});
  expect(sh.rowH?.[1]).toBe(32);
  expect(sh.colW[1]).toBe(99);
  expect(sh.cells['2,0'].s?.b).toBe(true);
});
