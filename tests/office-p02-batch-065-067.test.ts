import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {newWorkbook,setCell} from '../src/sheets/model';
import {exportOds,importOds} from '../src/sheets/ods';
import {formatValue} from '../src/sheets/format';
async function roundtrip(fmt:string,value:number){
 const wb=newWorkbook();setCell(wb.sheets[0],0,0,{v:value,s:{fmt}});
 const data=await exportOds(wb),z=await JSZip.loadAsync(data);
 const xml=(await z.file('content.xml')!.async('string'))+(await z.file('styles.xml')?.async('string')??'');
 const cell=(await importOds(data)).sheets[0].cells['0,0'];
 return {xml,cell};
}
it('P02-065 scientific format survives ODS round-trip with exponent width and sign',async()=>{
 for(const fmt of ['0.00E+00','0.000E-000']){
  const {xml,cell}=await roundtrip(fmt,1234);
  expect(xml).toContain('<number:scientific-number');
  expect(cell?.s?.fmt).toBe(fmt);expect(cell?.v).toBe(1234);
  expect(formatValue(cell.v!,cell.s?.fmt)).toBe(formatValue(1234,fmt));
 }
});
it('P02-066 optional decimal places survive ODS round-trip',async()=>{
 const {xml,cell}=await roundtrip('0.0##',1.5);
 expect(xml).toContain('number:min-decimal-places="1"');expect(cell?.s?.fmt).toBe('0.0##');
 expect(formatValue(cell.v!,cell.s?.fmt)).toBe('1,5');
});
it('P02-067 leading integer zeros survive ODS round-trip',async()=>{
 const {xml,cell}=await roundtrip('0000',12);
 expect(xml).toContain('number:min-integer-digits="4"');expect(cell?.s?.fmt).toBe('0000');
 expect(formatValue(cell.v!,cell.s?.fmt)).toBe('0012');
});
