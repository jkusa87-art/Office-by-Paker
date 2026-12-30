// @vitest-environment jsdom
import JSZip from 'jszip';
import {it,expect} from 'vitest';
import {newWorkbook} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {formatValue} from '../src/sheets/format';
import {isEditableNumberFormat} from '../src/sheets/numberFormats';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {buildPivot} from '../src/sheets/pivot';
import {planSingleCellWrite} from '../src/sheets/fill';

it('standalone errors retain their spreadsheet type through XLSX and ODS rather than disappearing or becoming text',async()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  sh.cells['0,0']={v:'#N/D!',error:true,s:{b:true},note:'source error'};
  sh.cells['1,0']={v:'#N/D!'};
  sh.cells['0,1']={f:'IFNA(A1,42)'};
  sh.cells['1,1']={f:'ISERROR(A2)'};
  for(const reopened of [await importXlsx(await exportXlsx(wb)),await importOds(await exportOds(wb))]){
    const cell=reopened.sheets[0].cells['0,0'];
    expect(cell.error).toBe(true);
    expect(cell.note).toBe('source error');
    const ev=new Evaluator(reopened);
    expect(String(ev.value(0,0,0))).toBe('#N/D!');
    expect(ev.value(0,0,1)).toBe(42);
    expect(ev.value(0,1,1)).toBe(false);
  }
  sh.dv=[{r1:2,c1:0,r2:2,c2:0,kind:'list',items:['#N/D!']}];
  expect(planSingleCellWrite(wb,0,2,0,{v:'#N/D!',error:true}).ok).toBe(false);
});
it('XLSX scalar decoding preserves malformed typed values as text rather than converting to false or hexadecimal',async()=>{
  const zip=await JSZip.loadAsync(await exportXlsx(newWorkbook()));
  const path='xl/worksheets/sheet1.xml';
  const original=await zip.file(path)!.async('string');
  const xml='<sheetData><row r="1">'+[
    '<c r="A1" t="b"><v>unexpected</v></c>',
    '<c r="B1" t="b"><v>1</v></c>',
    '<c r="C1" t="n"><v>0x10</v></c>',
    '<c r="D1" t="n"><v>-1.25E2</v></c>',
    '<c r="E1" t="b"/>'
  ].join('')+'</row></sheetData>';
  zip.file(path,original.replace(/<sheetData>.*?<\/sheetData>/s,xml));
  const sh=(await importXlsx(await zip.generateAsync({type:'uint8array'}))).sheets[0];
  expect(sh.cells['0,0'].v).toBe('unexpected');
  expect(sh.cells['0,1'].v).toBe(true);
  expect(sh.cells['0,2'].v).toBe('0x10');
  expect(sh.cells['0,3'].v).toBe(-125);
  expect(sh.cells['0,4']?.v).toBeUndefined();
});
it('custom text templates with literal prefix and suffix are editable and mapped to native ODS text styles',async()=>{
  const fmt='"ID: "@ "!"';
  expect(isEditableNumberFormat(fmt)).toBe(true);
  expect(isEditableNumberFormat('0@')).toBe(false);
  expect(formatValue('abc',fmt)).toBe('ID: abc !');
  const wb=newWorkbook();wb.sheets[0].cells['0,0']={v:'abc',s:{fmt}};
  const file=await exportOds(wb),zip=await JSZip.loadAsync(file);
  const xml=await zip.file('content.xml')!.async('string');
  expect(xml).toContain('<number:text-content/>');
  expect(xml).toContain('<number:text>ID: </number:text>');
  const cell=(await importOds(file)).sheets[0].cells['0,0'];
  expect(formatValue(cell.v!,cell.s?.fmt)).toBe('ID: abc !');
});
it('ODS saves and reopens simple native negative and zero format maps',async()=>{
  const fmt='0.00;(0.00);"zero"';
  const wb=newWorkbook(),sh=wb.sheets[0];
  [12.5,-12.5,0].forEach((v,r)=>sh.cells[r+',0']={v,s:{fmt}});
  const file=await exportOds(wb),zip=await JSZip.loadAsync(file);
  const xml=await zip.file('content.xml')!.async('string');
  expect(xml).toContain('style:condition="value()&lt;0"');
  expect(xml).toContain('style:condition="value()=0"');
  const cells=(await importOds(file)).sheets[0].cells;
  expect([0,1,2].map(r=>formatValue(cells[r+',0'].v!,cells[r+',0'].s?.fmt))).toEqual(['12,50','(12,50)','zero']);
});
it('pivot sums keep finite cancellation and ordinary exact integer totals, averages avoid overflow',()=>{
  const source=(values:number[])=>[['Group','Amount'],...values.map(v=>['A',v])];
  const spec={rowField:0,colField:null,valField:1,fn:'sum' as const};
  expect(buildPivot(source([1e16,1,-1e16]),spec)[1][1]).toBe(1);
  expect(buildPivot(source([1e308,1e308,-1e308]),spec)[2][1]).toBe(1e308);
  expect(buildPivot(source([1e308,1e308]),{...spec,fn:'avg'})[1][1]).toBe(1e308);
  expect(buildPivot(source([3,5,7]),spec)[2][1]).toBe(15);
  expect(()=>buildPivot(source([1e308,1e308]),spec)).toThrow();
});
it('SUMPRODUCT retains small terms and avoids spurious intermediate tuple or aggregate overflow',()=>{
  const calc=(f:string)=>{
    const wb=newWorkbook();wb.sheets[0].cells['0,0']={f};
    return new Evaluator(wb).value(0,0,0);
  };
  expect(calc('SUMPRODUCT({1E16,1,-1E16},{1,1,1})')).toBe(1);
  expect(calc('SUMPRODUCT({1E308,1E308,-1E308},{1,1,1})')).toBe(1e308);
  expect(Number(calc('SUMPRODUCT({1E200},{1E200},{1E-200})'))/1e200).toBeCloseTo(1,12);
  expect(String(calc('SUMPRODUCT({1,#N/A},{1,1})'))).toBe('#N/D!');
});
