import { expect, it } from 'vitest';
import JSZip from 'jszip';
import { newWorkbook, newSheet, setCell, getCell } from '../src/sheets/model';
import { exportOds, importOds } from '../src/sheets/ods';
import { formatValue } from '../src/sheets/format';

it('preserves the position of ODS percentage markers and unscaled literal percent text', async () => {
  const wb=newWorkbook(), sh=wb.sheets[0];
  const fmts=['%0.0','0.0%','"%"0.0','0.0"%"','"tax "0.0%" net"'];
  const expected=['%12,5','12,5%','%0,1','0,1%','tax 12,5% net'];
  fmts.forEach((fmt,i)=>setCell(sh,0,i,{v:0.125,s:{fmt}}));
  const result=await importOds(await exportOds(wb));
  expected.forEach((text,i)=>{
    const cell=getCell(result.sheets[0],0,i)!;
    expect(cell.v).toBe(0.125);
    expect(formatValue(cell.v!,cell.s?.fmt)).toBe(text);
  });
});

it('preserves literal quote characters in numeric ODS formats', async () => {
  const wb=newWorkbook(), sh=wb.sheets[0];
  const fmts=['0.0\\"','\\"0.0','0.0" mm"\\"'];
  const expected=['2,5"','"2,5','2,5 mm"'];
  fmts.forEach((fmt,i)=>setCell(sh,0,i,{v:2.5,s:{fmt}}));
  const result=await importOds(await exportOds(wb));
  expected.forEach((text,i)=>{
    const cell=getCell(result.sheets[0],0,i)!;
    expect(formatValue(cell.v!,cell.s?.fmt)).toBe(text);
  });
});

it('does not promote ODS sheet-scoped ranges or broken names into workbook globals', async () => {
  const wb=newWorkbook(); wb.sheets.push(newSheet('Arkusz2'));
  wb.names=[{name:'GlobalRange',ref:'Arkusz1!A1'}];
  setCell(wb.sheets[0],0,0,{v:42}); setCell(wb.sheets[1],0,0,{v:8});
  const zip=await JSZip.loadAsync(await exportOds(wb));
  let xml=await zip.file('content.xml')!.async('string');
  const local='<table:named-expressions><table:named-range table:name="LocalOnly" table:base-cell-address="$Arkusz2.$A$1" table:cell-range-address="$Arkusz2.$A$1"/><table:named-expression table:name="BrokenLocal" table:base-cell-address="$Arkusz2.$A$1" table:expression="of:=#REF!"/></table:named-expressions>';
  const i=xml.lastIndexOf('</table:table>');
  expect(i).toBeGreaterThan(0);
  xml=xml.slice(0,i)+local+xml.slice(i);
  zip.file('content.xml',xml);
  const reopened=await importOds(await zip.generateAsync({type:'uint8array'}));
  expect(reopened.names).toEqual([{name:'GlobalRange',ref:"'Arkusz1'!A1"}]);
  expect(reopened.sheets).toHaveLength(2);
});
