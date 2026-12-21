import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {newWorkbook} from '../src/sheets/model';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {dateToSerial} from '../src/sheets/format';

async function fixture(rows:string,cols='',mac=false){
  const wb=newWorkbook();
  wb.sheets[0].cells={'0,0':{v:'Pierwszy',s:{fmt:'dd.mm.yyyy'}},'0,1':{v:'Drugi',s:{b:true}}};
  const zip=await JSZip.loadAsync(await exportXlsx(wb));
  const path='xl/worksheets/sheet1.xml';
  const xml=await zip.file(path)!.async('string');
  zip.file(path,xml.replace(/<cols>.*?<\/cols>/,'').replace(/<sheetData>.*?<\/sheetData>/,cols+'<sheetData>'+rows+'</sheetData>'));
  if(mac) zip.file('xl/workbook.xml',(await zip.file('xl/workbook.xml')!.async('string')).replace('<sheets>','<workbookPr date1904="true"/><sheets>'));
  return (await importXlsx(await zip.generateAsync({type:'uint8array'}))).sheets[0];
}
it('resolves implicit coordinates, formats and missing shared strings',async()=>{
  const sh=await fixture('<row r="2" s="2"><c r="B2" t="b"><v>true</v></c><c t="s"/></row><row><c><v>42</v></c></row>',
    '<cols><col min="1" max="1" style="2"/><col min="221" max="221" width="15" hidden="1"/></cols>');
  expect(sh.cells['1,1']).toMatchObject({v:true,s:{b:true}});
  expect(sh.cells['1,2']?.v).toBeUndefined();
  expect(sh.cells['2,0']).toMatchObject({v:42,s:{b:true}});
  expect(sh.hiddenCols?.[220]).toBe(true);
  expect(sh.colW[220]).toBe(110);
});
it('imports ISO and 1904 calendar values without shifting regular numbers',async()=>{
  const sh=await fixture('<row><c s="1"><v>1.5</v></c><c><v>1.5</v></c><c t="d"><v>2026-02-01T12:30:00</v></c></row>','',true);
  expect(sh.cells['0,0'].v).toBe(1463.5);
  expect(sh.cells['0,1'].v).toBe(1.5);
  expect(sh.cells['0,2'].v).toBe(dateToSerial(new Date('2026-02-01T12:30:00Z')));
});
it('does not insert pronunciation into values or strip function prefixes inside literals',async()=>{
  const sh=await fixture('<row><c t="inlineStr"><is><r><t>Łódź</t></r><rPh><t>Other</t></rPh></is></c><c><f>_xlfn.CONCAT("_xlfn.A","_xlpm.B")</f></c></row>');
  expect(sh.cells['0,0'].v).toBe('Łódź');
  expect(sh.cells['0,1'].f).toBe('CONCAT("_xlfn.A","_xlpm.B")');
});
it('resolves a shared formula with a later definition',async()=>{
  const sh=await fixture('<row><c><f t="shared" si="1"/></c><c><f t="shared" si="1">D1+$C$1</f></c></row>');
  expect(sh.cells['0,0'].f).toBe('C1+$C$1');
});
it('round trips escaped text, control codes and note whitespace',async()=>{
  const wb=newWorkbook();
  const cell={v:'_x0041_ i A\rB\u0007',note:'  Wiersz\nDrugi _x0042_  '};
  wb.sheets[0].cells['0,0']=cell;
  const bytes=await exportXlsx(wb);
  expect((await importXlsx(bytes)).sheets[0].cells['0,0']).toMatchObject(cell);
});

it('retains visible named ranges, encoded sheet paths and disabled font flags',async()=>{
  const wb=newWorkbook(); wb.names=[{name:'Dane',ref:'A1'}];
  wb.sheets[0].cells['0,0']={v:'Tekst',s:{b:true,i:true}};
  const zip=await JSZip.loadAsync(await exportXlsx(wb));
  for (const [file,src,dest] of [
    ['xl/workbook.xml','<definedName ','<definedName hidden="0" '],
    ['xl/_rels/workbook.xml.rels','worksheets/sheet1.xml','worksheets/dane%201.xml'],
    ['xl/styles.xml','<b/>','<b val="false"/>'],
    ['xl/styles.xml','<i/>','<i val="false"/>'],
  ]) zip.file(file,(await zip.file(file)!.async('string')).replace(src,dest));
  zip.file('xl/worksheets/dane 1.xml',await zip.file('xl/worksheets/sheet1.xml')!.async('string'));
  zip.remove('xl/worksheets/sheet1.xml');
  const back=await importXlsx(await zip.generateAsync({type:'uint8array'}));
  expect(back.names?.[0].name).toBe('Dane');
  const c=back.sheets[0].cells['0,0'];
  expect(c.v).toBe('Tekst');expect(c.s?.b).toBeFalsy();expect(c.s?.i).toBeFalsy();
});
it('keeps comments attached to spilled values',async()=>{
  const wb=newWorkbook();
  wb.sheets[0].cells={'0,0':{f:'SEQUENCE(2,1)'},'1,0':{note:'Uwagi'}};
  const back=await importXlsx(await exportXlsx(wb));
  expect(back.sheets[0].cells['1,0']?.note).toBe('Uwagi');
});
