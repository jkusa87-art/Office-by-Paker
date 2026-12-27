import { it, expect } from 'vitest';
import JSZip from 'jszip';
import { importOds } from '../src/sheets/ods';

const ns='xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:x="urn:foreign"';
async function load(body:string, styles=''){
  const zip=new JSZip();
  zip.file('content.xml','<office:document-content '+ns+'><office:automatic-styles>'+styles+'</office:automatic-styles><office:body><office:spreadsheet><table:table table:name="Sheet1">'+body+'</table:table></office:spreadsheet></office:body></office:document-content>');
  return (await importOds(await zip.generateAsync({type:'uint8array'}))).sheets[0];
}
const cell=(text:string, attrs='')=>'<table:table-cell office:value-type="string" '+attrs+'><text:p>'+text+'</text:p></table:table-cell>';
const row=(body:string, attrs='')=>'<table:table-row '+attrs+'>'+body+'</table:table-row>';

it('P03-084: ODS repetition rejects invalid counts before they change positions',async()=>{
  expect((await load(row(cell('A','table:number-columns-repeated="2"'),'table:number-rows-repeated="2"'))).cells['1,1'].v).toBe('A');
  for(const raw of ['0','-1','1.5','2x','1e2','']){
    await expect(load(row(cell('A','table:number-columns-repeated="'+raw+'"')))).rejects.toThrow(/liczba powtórzeń/);
    await expect(load(row(cell('A'),'table:number-rows-repeated="'+raw+'"'))).rejects.toThrow(/liczba powtórzeń/);
  }
  await expect(load('<table:table-column table:number-columns-repeated="1e2"/>'+row(cell('A')))).rejects.toThrow(/liczba powtórzeń/);
  // Preserve P02-061: a malformed covered placeholder consumes exactly one
  // column, while an otherwise valid count past the sheet still fails.
  for(const raw of ['0','-1','1.5','2x','1e2','']){
    const recovered=await load(row(cell('A')+'<table:covered-table-cell table:number-columns-repeated="'+raw+'"/>'+cell('C')));
    expect(recovered.cells['0,2'].v).toBe('C');
  }
  await expect(load(row(cell('A')+'<table:covered-table-cell table:number-columns-repeated="16384"/>'+cell('C')))).rejects.toThrow(/kolumn/);
});
it('P03-085: foreign row, column and cell structures cannot shift genuine ODS data',async()=>{
  const foreign='<x:table-row><table:table-cell><text:p>Ghost</text:p></table:table-cell></x:table-row>';
  const sheet=await load('<x:table-column table:default-cell-style-name="Ghost"/>'+foreign+row('<x:covered-table-cell/><x:table-cell/><x:table-column-group/>'+cell('Actual')));
  expect(Object.keys(sheet.cells)).toEqual(['0,0']);expect(sheet.cells['0,0'].v).toBe('Actual');
});
it('P03-086: only actual ODS text paragraphs and inline text contribute to cell text',async()=>{
  const sheet=await load(row('<table:table-cell office:value-type="string"><x:p>Ghost</x:p><text:p>A<x:span>Ghost</x:span><x:line-break/><text:s text:c="2"/><text:span>B</text:span><text:tab/>C</text:p></table:table-cell>'));
  expect(sheet.cells['0,0'].v).toBe('A  B\tC');
});
it('P03-087: foreign annotation cannot shadow a real ODS cell note',async()=>{
  const note='<x:annotation><text:p>Ghost</text:p></x:annotation><office:annotation><text:p>Actual note</text:p></office:annotation>';
  const sheet=await load(row('<table:table-cell office:value-type="string"><text:p>A</text:p>'+note+'</table:table-cell><table:covered-table-cell>'+note+'</table:covered-table-cell>'));
  expect(sheet.cells['0,0']).toMatchObject({v:'A',note:'Actual note'});
  expect(sheet.cells['0,1'].note).toBe('Actual note');
});
it('P03-088: ODS row sizes, column sizes and cell formatting use real style properties',async()=>{
  const styles='<style:style style:name="r" style:family="table-row"><x:table-row-properties style:row-height="999px"/><style:table-row-properties style:row-height="30px"/></style:style>'+
    '<style:style style:name="c" style:family="table-column"><x:table-column-properties style:column-width="999px"/><style:table-column-properties style:column-width="100px"/></style:style>'+
    '<style:style style:name="ce" style:family="table-cell"><style:text-properties fo:font-weight="bold"/><x:text-properties fo:font-weight="normal"/></style:style>';
  const sheet=await load('<table:table-column table:style-name="c"/>'+row(cell('A','table:style-name="ce"'),'table:style-name="r"'),styles);
  expect(sheet.colW[0]).toBe(100);expect(sheet.rowH?.[0]).toBe(30);expect(sheet.cells['0,0'].s?.b).toBe(true);
});
it('P03-089: ODS merge spans require integer lexical values',async()=>{
  const valid=await load(row(cell('A','table:number-columns-spanned="2"')+'<table:covered-table-cell/>'));
  expect(valid.merges).toEqual([{r1:0,c1:0,r2:0,c2:1}]);
  for(const raw of ['1e1','2.0','0x2','0','-2','']){
    await expect(load(row(cell('A','table:number-columns-spanned="'+raw+'"')))).rejects.toThrow(/zakres scalonych/);
  }
});
