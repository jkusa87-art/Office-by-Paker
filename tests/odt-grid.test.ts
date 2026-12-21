import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {importOdt} from '../src/io/odt-import';
import {exportOdt} from '../src/io/odt-export';

async function table(xml:string) {
  const zip = await JSZip.loadAsync(await exportOdt({type:'doc',content:[]} as never,'test'));
  const content = (await zip.file('content.xml')!.async('string'))
    .replace('</office:automatic-styles>', '<style:style style:name="Wide" style:family="table-column"><style:table-column-properties style:column-width="2.54cm"/></style:style><style:style style:name="Tint" style:family="table-cell"><style:table-cell-properties fo:background-color="#11aa22"/></style:style><style:style style:name="Plain" style:family="table-cell"><style:table-cell-properties fo:border="none"/></style:style></office:automatic-styles>')
    .replace('</office:text>', '<table:table table:name="Test">'+xml+'</table:table></office:text>');
  zip.file('content.xml', content);
  const el=document.createElement('div');
  el.innerHTML=(await importOdt(await zip.generateAsync({type:'uint8array'}))).html;
  return el.querySelector('table')!;
}
it('keeps grouped widths and applies cell, row and column defaults in order',async()=>{
  const t=await table(`<table:table-column-group><table:table-columns>
    <table:table-column table:style-name="Wide" table:default-cell-style-name="Tint"/>
    <table:table-column table:default-cell-style-name="Plain"/></table:table-columns></table:table-column-group>
    <table:table-row><table:table-cell table:number-columns-repeated="2" office:string-value="&lt;ABC&gt;"/></table:table-row>
    <table:table-row table:default-cell-style-name="Plain"><table:table-cell office:value="42"/><table:table-cell table:style-name="Tint" office:value="1"><text:p>1 zł</text:p></table:table-cell></table:table-row>`);
  expect(t.rows[0].cells[0].getAttribute('colwidth')).toBe('96');
  expect(t.rows[0].cells[0].dataset.bg).toBe('#11aa22');
  expect(t.rows[0].cells[1].dataset.bd).toBe('none');
  expect(t.rows[0].cells[0].textContent).toBe('<ABC>');
  expect(t.rows[1].cells[0].dataset.bd).toBe('none');
  expect(t.rows[1].cells[0].textContent).toBe('42');
  expect(t.rows[1].cells[1].dataset.bg).toBe('#11aa22');
  expect(t.rows[1].cells[1].textContent).toBe('1 zł');
});
it('keeps repeated rows and columns and rejects excessive expansion',async()=>{
  const t=await table('<table:table-row table:number-rows-repeated="55"><table:table-cell table:number-columns-repeated="32"><text:p>A</text:p></table:table-cell></table:table-row>');
  expect(t.rows[54].cells[31].textContent).toBe('A');
  await expect(table('<table:table-row table:number-rows-repeated="99999"><table:table-cell table:number-columns-repeated="9999"/></table:table-row>')).rejects.toThrow('Zbyt duża');
});
