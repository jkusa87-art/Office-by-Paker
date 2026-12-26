import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {newWorkbook} from '../src/sheets/model';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {chartSvg} from '../src/sheets/chart';
import {exportCsv,parseCsv,parseSeparated} from '../src/sheets/csv';
import {formatValue} from '../src/sheets/format';

it('039 XLSX chart formulas escape special characters in sheet names',async()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  sh.name="A&B <C>";
  sh.cells={'0,0':{v:'Name'},'0,1':{v:'Value'},'1,0':{v:'A'},'1,1':{v:2}};
  sh.charts=[{id:'one',type:'column',title:'Data',r1:0,c1:0,r2:1,c2:1,x:300,y:40,w:400,h:250}];
  const bytes=await exportXlsx(wb);
  const zip=await JSZip.loadAsync(bytes);
  const chart=zip.file(/^xl\/charts\/chart\d+\.xml$/)[0];
  expect(chart).toBeTruthy();
  const xml=await chart.async('string');
  const doc=new DOMParser().parseFromString(xml,'application/xml');
  expect(doc.getElementsByTagName('parsererror').length).toBe(0);
  expect(doc.getElementsByTagName('c:f')[0].textContent).toContain("'A&B <C>'!");
  expect((await importXlsx(bytes)).sheets[0].charts?.[0]).toMatchObject({title:'Data',r2:1,c2:1});
});
it('040 scatter charts with opposite extreme X values retain finite distinct positions',()=>{
  const svg=chartSvg({type:'scatter',title:''},{cats:['-1e308','1e308'],series:[{name:'Y',vals:[1,2]}]},400,300);
  expect(svg).not.toMatch(/NaN|Infinity/);
  const x=[...svg.matchAll(/<circle cx="([^"]+)"/g)].map(m=>Number(m[1]));
  expect(x).toHaveLength(2); expect(x[1]).toBeGreaterThan(x[0]);
  const equal=chartSvg({type:'scatter',title:''},{cats:['1e308','1e308'],series:[{name:'Y',vals:[1,2]}]},400,300);
  expect(equal).not.toMatch(/NaN|Infinity/);
  expect([...equal.matchAll(/<circle cx="([^"]+)"/g)].map(m=>m[1])).toEqual(['217.0','217.0']);
});
it('041 CSV and TSV export all displayed array results, not just the anchor',()=>{
  const wb=newWorkbook();wb.sheets[0].cells={'0,0':{f:'SEQUENCE(2,2)'}};
  expect(parseCsv(exportCsv(wb))).toEqual([['1','2'],['3','4']]);
  expect(parseSeparated(exportCsv(wb,0,'\t').replace(/^\uFEFF/,''),'\t')).toEqual([['1','2'],['3','4']]);
});
it('042 refuses an excessive dense CSV export without truncating the workbook',()=>{
  const wb=newWorkbook();wb.sheets[0].cells={'99999,199':{v:'keep'}};
  expect(()=>exportCsv(wb)).toThrow(/CSV\/TSV/);
  expect(wb.sheets[0].cells['99999,199'].v).toBe('keep');
});
it('043 quoted and escaped numeric-format literals are not treated as digits or percentages',()=>{
  expect(formatValue(12,'\"ID0 \"0')).toBe('ID0 12');
  expect(formatValue(12,'0\" #0\"')).toBe('12 #0');
  expect(formatValue(12,'0\"%\"')).toBe('12%');
  expect(formatValue(12,'0\\%')).toBe('12%');
  expect(formatValue(0.25,'0%')).toBe('25%');
});
