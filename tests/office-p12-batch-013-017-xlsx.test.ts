import JSZip from 'jszip';
import {expect,it} from 'vitest';
import {newWorkbook,newSheet,setCell,parseInput} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';

it('P12-013: an XLSX chart caches all computed spill values, not only its stored anchor cell',async()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,0,0,{f:'SEQUENCE(3,1,2,3)'});
  sh.charts=[{id:'spill',type:'line',title:'computed',r1:0,c1:0,r2:2,c2:0,x:150,y:50,w:440,h:260}];
  const bytes=await exportXlsx(wb),zip=await JSZip.loadAsync(bytes);
  const xml=await zip.file('xl/charts/chart1.xml')!.async('string');
  const cache=/<c:numCache>(.*?)<\/c:numCache>/.exec(xml)![1];
  expect(cache).toContain('<c:ptCount val="3"/>');
  [2,5,8].forEach((v,i)=>expect(cache).toContain(`<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`));
  const b=await importXlsx(bytes);expect(b.sheets[0].charts?.[0]).toMatchObject({type:'line',r1:0,c1:0,r2:2,c2:0});
  expect(new Evaluator(b).value(0,2,0)).toBe(8);
});

it('P12-014: native built-in XLSX number format 49 round-trips text format and preserves leading zeros in edits',async()=>{
  const wb=newWorkbook();setCell(wb.sheets[0],0,0,{v:'00123',s:{fmt:'@'}});
  const bytes=await exportXlsx(wb),zip=await JSZip.loadAsync(bytes);
  expect(await zip.file('xl/styles.xml')!.async('string')).toContain('numFmtId="49"');
  const out=(await importXlsx(bytes)).sheets[0].cells['0,0'];
  expect(out).toMatchObject({v:'00123',s:{fmt:'@'}});
  expect(parseInput('00789',out)?.v).toBe('00789');
  expect(parseInput('=1+2',out)?.v).toBe('=1+2');
});

it('P12-015: XLSX 1904 calendar adjustment includes month-only displays, never time-only or elapsed minutes',async()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,0,0,{v:31,s:{fmt:'mmm'}});
  setCell(sh,0,1,{v:0.5,s:{fmt:'mm:ss'}});
  setCell(sh,0,2,{v:2,s:{fmt:'[m]'}});
  setCell(sh,0,3,{v:31,s:{fmt:'dd.mm.yyyy'}});
  const zip=await JSZip.loadAsync(await exportXlsx(wb)),path='xl/workbook.xml';
  zip.file(path,(await zip.file(path)!.async('string')).replace('<bookViews>','<workbookPr date1904="1"/><bookViews>'));
  const out=(await importXlsx(await zip.generateAsync({type:'uint8array'}))).sheets[0];
  expect(out.cells['0,0'].v).toBe(1493);
  expect(out.cells['0,1'].v).toBe(0.5);
  expect(out.cells['0,2'].v).toBe(2);
  expect(out.cells['0,3'].v).toBe(1493);
});

it('P12-016: XLSX future-function prefixes are removed without renaming quoted sheet references or literal strings',async()=>{
  const wb=newWorkbook(),other=newSheet("Dane _xlfn._xlpm.O'Brien");wb.sheets.push(other);
  setCell(other,0,0,{v:7});
  const f="'Dane _xlfn._xlpm.O''Brien'!A1&UNICHAR(65)&\"_xlfn.LITERAL\"";
  setCell(wb.sheets[0],0,0,{f});
  const out=await importXlsx(await exportXlsx(wb));
  expect(out.sheets[0].cells['0,0'].f).toBe(f);
  expect(new Evaluator(out).value(0,0,0)).toBe('7A_xlfn.LITERAL');
});

it('P12-017: infer absent XLSX row coordinates from explicit cell references while retaining hidden rows and dimensions',async()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,4,0,{v:10});setCell(sh,4,1,{v:11});sh.rowH={4:40};sh.hidden={4:true};
  const zip=await JSZip.loadAsync(await exportXlsx(wb)),path='xl/worksheets/sheet1.xml';
  const original=await zip.file(path)!.async('string');
  zip.file(path,original.replace('<row r="5"','<row').replace('<c r="B5"','<c'));
  const out=(await importXlsx(await zip.generateAsync({type:'uint8array'}))).sheets[0];
  expect(out.rowH).toEqual({4:40});expect(out.hidden).toEqual({4:true});
  expect(out.cells['4,0'].v).toBe(10);expect(out.cells['4,1'].v).toBe(11);
  expect(out.cells['0,1']).toBeUndefined();
  zip.file(path,original.replace('<row r="5"','<row r="4"'));
  await expect(importXlsx(await zip.generateAsync({type:'uint8array'}))).rejects.toThrow();
});
