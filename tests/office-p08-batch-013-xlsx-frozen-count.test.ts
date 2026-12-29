import {it,expect} from 'vitest';
import {newWorkbook,MAX_ROWS,MAX_COLS} from '../src/sheets/model';
import {importXlsx,exportXlsx} from '../src/sheets/xlsx';
import JSZip from 'jszip';
it('P08-013 rejects malformed frozen-pane axes while preserving the other valid axis and data',async()=>{
 const wb=newWorkbook();const sheet=wb.sheets[0];sheet.freeze={rows:3,cols:2};sheet.cells['0,0']={v:'keep'};
 const base=await exportXlsx(wb),p='xl/worksheets/sheet1.xml';
 for(const [x,y,expected] of [
  ['-2','3',{rows:3,cols:0}],['2.0','3E0',{rows:3,cols:2}],['1.5','2x',undefined],
  [String(MAX_COLS),String(MAX_ROWS),undefined],['0x4','1e30',undefined]
 ] as const){
  const zip=await JSZip.loadAsync(base);
  const xml=await zip.file(p)!.async('string');
  expect(xml).toContain('xSplit="2"');expect(xml).toContain('ySplit="3"');
  zip.file(p,xml.replace('xSplit="2"','xSplit="'+x+'"').replace('ySplit="3"','ySplit="'+y+'"'));
  const back=await importXlsx(await zip.generateAsync({type:'uint8array'}));
  expect(back.sheets[0].freeze).toEqual(expected);expect(back.sheets[0].cells['0,0'].v).toBe('keep');
 }
});
it('does not serialize invalid imported or draft freeze counts',async()=>{
 const wb=newWorkbook();wb.sheets[0].freeze={rows:MAX_ROWS,cols:-1};
 const bytes=await exportXlsx(wb),xml=await (await JSZip.loadAsync(bytes)).file('xl/worksheets/sheet1.xml')!.async('string');
 expect(xml).not.toContain('<pane');expect((await importXlsx(bytes)).sheets[0].freeze).toBeUndefined();
});
