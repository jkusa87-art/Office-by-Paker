import JSZip from 'jszip';
import {expect,it} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {formatValue} from '../src/sheets/format';
import {exportOds,importOds} from '../src/sheets/ods';

it('P13-049: native ODS fraction styles preserve mixed/improper form, denominator bounds and fixed denominators',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 const cases:[number,string,string][]=[[1.5,'# ?/?','1 1/2'],[1/7,'# ??/??','1/7'],[1.5,'?/?','3/2'],[1.26,'# ?/16','1 4/16']];
 cases.forEach(([v,fmt],i)=>setCell(sh,0,i,{v,s:{fmt}}));
 const bytes=await exportOds(wb),zip=await JSZip.loadAsync(bytes),xml=await zip.file('content.xml')!.async('string');
 expect(xml).toContain('<number:fraction');
 expect(xml).toContain('number:max-denominator-value="99"');
 expect(xml).toContain('number:denominator-value="16"');
 const out=(await importOds(bytes)).sheets[0];
 cases.forEach(([v,fmt,display],i)=>{
  const cell=out.cells['0,'+i];expect(cell.v).toBe(v);expect(cell.s?.fmt).toBe(fmt);expect(formatValue(cell.v!,cell.s?.fmt)).toBe(display);
 });
});
