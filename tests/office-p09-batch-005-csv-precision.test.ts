import { expect,it } from 'vitest';
import { newWorkbook,setCell,getCell } from '../src/sheets/model';
import { exportCsv,importCsv } from '../src/sheets/csv';

it('round trips general-format numbers in CSV without rounding them to display precision',()=>{
  const wb=newWorkbook(), sh=wb.sheets[0];
  const values=[1234567890123,1e-10,0.123456789012345,1234567890123456,-1234567890123456,Number.MAX_VALUE];
  values.forEach((v,c)=>setCell(sh,0,c,{v,s:c===1?{fmt:'General'}:undefined}));
  setCell(sh,1,0,{f:'1/7'});setCell(sh,1,1,{v:0.125,s:{fmt:'0.0%'}});
  setCell(sh,1,2,{v:'1234567890123456'});
  for(const delim of [';',',','\t']){
    const csv=exportCsv(wb,0,delim);
    const out=importCsv(csv,'Dane',delim==='\t');
    values.forEach((v,c)=>expect(getCell(out,0,c)?.v).toBe(v));
    expect(getCell(out,1,0)?.v).toBe(1/7);
    expect(getCell(out,1,1)?.v).toBe(0.125);
    expect(getCell(out,1,2)?.v).toBe('1234567890123456');
  }
});
