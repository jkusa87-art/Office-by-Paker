// @vitest-environment jsdom
import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {newSheet} from '../src/sheets/model';
import {formatValue,parseFmt} from '../src/sheets/format';
import {isEditableNumberFormat} from '../src/sheets/numberFormats';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';

it('P11-051: display in thousands or millions without changing the underlying numeric values, including native XLSX/ODS roundtrip',async()=>{
 const fmt='0.0,,"M"';
 expect(isEditableNumberFormat(fmt)).toBe(true);
 expect(formatValue(12200000,fmt)).toBe('12,2M');
 expect(formatValue(12200000,'#,##0.0,')).toBe('12\u00a0200,0');
 expect(formatValue(1234,'0\\,')).toBe('1234,');
 expect(formatValue(1234,'0,')).toBe('1');
 expect(parseFmt('0,').thousands).toBe(false);
 const sheet=newSheet('Data');sheet.cells['0,0']={v:12200000,s:{fmt}};
 const ods=await exportOds({sheets:[sheet]});
 const xml=await (await JSZip.loadAsync(ods)).file('content.xml')!.async('string');
 expect(xml).toContain('number:display-factor="1e6"');
 for(const wb of [await importOds(ods),await importXlsx(await exportXlsx({sheets:[sheet]}))]){
  const cell=wb.sheets[0].cells['0,0'];
  expect(cell.v).toBe(12200000);
  expect(formatValue(cell.v!,cell.s?.fmt)).toBe('12,2M');
 }
});
