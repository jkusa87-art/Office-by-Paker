import JSZip from 'jszip';
import {expect,it} from 'vitest';
import {newWorkbook,setCell,getCell} from '../src/sheets/model';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {dateToSerial} from '../src/sheets/format';

async function mutateWorksheet(wb:ReturnType<typeof newWorkbook>,edit:(xml:string)=>string) {
  const zip=await JSZip.loadAsync(await exportXlsx(wb));
  const path='xl/worksheets/sheet1.xml';
  zip.file(path,edit(await zip.file(path)!.async('string')));
  return importXlsx(await zip.generateAsync({type:'uint8array'}));
}
it('ignores malformed XLSX dimensions and column ranges without losing valid dimensions or cells',async()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  [1,2,3].forEach((v,r)=>setCell(sh,r,0,{v}));
  const round=await mutateWorksheet(wb,xml=>xml
    .replace('<sheetData>','<cols><col min="1" max="1" width="Infinity"/><col min="2" max="2" width="12.5"/><col min="3.5" max="4" width="20" hidden="1"/><col min="5" max="4" width="20"/><col min="6" max="6" width="8garbage"/><col min="7" max="7" width="1e40"/></cols><sheetData>')
    .replace('<row r="1"','<row r="1" ht="12oops" customHeight="1"')
    .replace('<row r="2"','<row r="2" ht="Infinity" customHeight="1"')
    .replace('<row r="3"','<row r="3" ht="18" customHeight="1"'));
  const out=round.sheets[0];
  expect(out.colW).toEqual({1:93});
  expect(out.rowH).toEqual({2:24});
  expect(out.hiddenCols).toBeUndefined();
  expect([0,1,2].map(r=>getCell(out,r,0)?.v)).toEqual([1,2,3]);
});

it('does not normalize invalid ISO dates to another calendar day in XLSX typed date cells',async()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  const values=['2024-02-29','2024-02-30','2024-02-29T13:30:45+02:00','2024-04-31T12:00:00Z','2024-02-29T09:10:11'];
  values.forEach((_,i)=>setCell(sh,0,i,{v:i+1}));
  const round=await mutateWorksheet(wb,xml=>values.reduce((s,val,i)=>{
    const address=String.fromCharCode(65+i)+'1';
    return s.replace(new RegExp('<c r="'+address+'"><v>[^<]+</v></c>'),'<c r="'+address+'" t="d"><v>'+val+'</v></c>');
  },xml));
  const cell=(i:number)=>getCell(round.sheets[0],0,i)!;
  expect(cell(0).v).toBe(dateToSerial(new Date('2024-02-29T00:00:00Z')));
  expect(cell(0).s?.fmt).toBe('dd.mm.yyyy');
  expect(cell(1).v).toBe('2024-02-30');
  expect(cell(2).v).toBe(dateToSerial(new Date('2024-02-29T11:30:45Z')));
  expect(cell(2).s?.fmt).toBe('dd.mm.yyyy hh:mm:ss');
  expect(cell(3).v).toBe('2024-04-31T12:00:00Z');
  expect(cell(4).v).toBe(dateToSerial(new Date('2024-02-29T09:10:11Z')));
});

it('uses column styles instead of disabled row formatting while honoring enabled row styles',async()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,0,0,{v:1});setCell(sh,0,1,{v:2});
  setCell(sh,1,0,{v:3,s:{b:true}});setCell(sh,1,1,{v:4,s:{i:true}});
  setCell(sh,2,0,{v:5});
  const round=await mutateWorksheet(wb,xml=>{
    const colStyle=/<c r="A2" s="(\d+)"/.exec(xml)![1];
    const rowStyle=/<c r="B2" s="(\d+)"/.exec(xml)![1];
    return xml.replace('<sheetData>','<cols><col min="1" max="1" width="10" style="'+colStyle+'"/></cols><sheetData>')
      .replace('<row r="1"','<row r="1" s="'+rowStyle+'" customFormat="0"')
      .replace('<row r="3"','<row r="3" s="'+rowStyle+'" customFormat="1"');
  });
  const out=round.sheets[0];
  expect(getCell(out,0,0)?.s?.b).toBe(true);
  expect(getCell(out,0,0)?.s?.i).not.toBe(true);
  expect(getCell(out,0,1)?.s?.i).not.toBe(true);
  expect(getCell(out,2,0)?.s?.i).toBe(true);
  expect(getCell(out,2,0)?.s?.b).not.toBe(true);
  expect(getCell(out,1,0)?.s?.b).toBe(true);
  expect(getCell(out,1,1)?.s?.i).toBe(true);
});
