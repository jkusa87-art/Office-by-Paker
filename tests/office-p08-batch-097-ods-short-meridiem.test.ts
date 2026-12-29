import JSZip from 'jszip';
import {expect,it} from 'vitest';
import {newWorkbook,setCell,getCell} from '../src/sheets/model';
import {exportOds,importOds} from '../src/sheets/ods';
import {formatValue} from '../src/sheets/format';

it('exports abbreviated A/P time styles as native ODF AM/PM rather than a misleading 24-hour clock',async()=>{
  const wb=newWorkbook(), sh=wb.sheets[0];
  setCell(sh,0,0,{v:13/24,s:{fmt:'h:mm A/P'}});
  setCell(sh,0,1,{v:0,s:{fmt:'h:mm a/p'}});
  setCell(sh,0,2,{v:13/24,s:{fmt:'h:mm "A/P"'}});
  const bytes=await exportOds(wb);
  const zip=await JSZip.loadAsync(bytes);
  const xml=await zip.file('content.xml')!.async('string');
  expect(xml.match(/<number:am-pm\/>/g)).toHaveLength(2);
  const round=await importOds(bytes);
  const cell=(i:number)=>getCell(round.sheets[0],0,i)!;
  expect(formatValue(cell(0).v!,cell(0).s?.fmt)).toBe('1:00 PM');
  expect(formatValue(cell(1).v!,cell(1).s?.fmt)).toBe('12:00 AM');
  expect(formatValue(cell(2).v!,cell(2).s?.fmt)).toBe('13:00 A/P');
});
