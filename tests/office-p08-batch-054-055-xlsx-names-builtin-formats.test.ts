import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { newWorkbook, setCell, getCell } from '../src/sheets/model';
import { Evaluator } from '../src/sheets/formula';
import { formatValue } from '../src/sheets/format';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';

it('keeps global user-defined names beginning with an underscore across XLSX save/open', async () => {
  const wb = newWorkbook();
  wb.names = [{name:'_Revenue',ref:'Arkusz1!$A$1'}];
  setCell(wb.sheets[0],0,0,{v:31});
  setCell(wb.sheets[0],0,1,{f:'_Revenue+1'});
  const round = await importXlsx(await exportXlsx(wb));
  expect(round.names).toEqual(wb.names);
  expect(new Evaluator(round).value(0,0,1)).toBe(32);
});

it('imports XLSX built-in scientific and AM/PM time formats without custom numFmts', async () => {
  const wb = newWorkbook();
  const formats = ['0.00E+00','h:mm AM/PM','h:mm:ss AM/PM'];
  const values = [1234,13/24,13/24+3/86400];
  formats.forEach((fmt,i)=>setCell(wb.sheets[0],0,i,{v:values[i],s:{fmt}}));
  const zip = await JSZip.loadAsync(await exportXlsx(wb));
  let styles = await zip.file('xl/styles.xml')!.async('string');
  const ids = [...styles.matchAll(/<numFmt numFmtId="(\d+)"/g)].map(m=>Number(m[1]));
  expect(ids).toHaveLength(3);
  styles=styles.replace(/<numFmts[^>]*>.*?<\/numFmts>/s,'');
  ids.forEach((id,i)=>styles=styles.replace(new RegExp('numFmtId="'+id+'"','g'),'numFmtId="'+[11,18,19][i]+'"'));
  zip.file('xl/styles.xml',styles);
  const reopened=await importXlsx(await zip.generateAsync({type:'uint8array'}));
  formats.forEach((fmt,i)=>expect(getCell(reopened.sheets[0],0,i)?.s?.fmt).toBe(fmt));
  expect(formatValue(values[0],getCell(reopened.sheets[0],0,0)?.s?.fmt)).toBe('1,23E+03');
  expect(formatValue(values[1],getCell(reopened.sheets[0],0,1)?.s?.fmt)).toBe('1:00 PM');
  expect(formatValue(values[2],getCell(reopened.sheets[0],0,2)?.s?.fmt)).toBe('1:00:03 PM');
});
