import {expect,it} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';

it('P16-011–020 preserves regression array dimensions and engineering formula results in XLSX and ODS',async()=>{
  const wb=newWorkbook(), sh=wb.sheets[0];
  const formulas=[
    'LINEST({5;12;8;15;12},{1,2;3,1;2,4;4,2;5,4},TRUE,TRUE)',
    'LOGEST({2;4;8},{1;2;3},FALSE)',
    'TREND({6;14;5;15;14},{1,2;3,1;2,4;4,2;5,4},{6,2;7,5})',
    'GROWTH({1.5;12;0.75;12;6},{1,2;3,1;2,4;4,2;5,4},{6,2;7,5})',
    'BESSELJ(1.9,2)','BESSELI(1.5,1)','BESSELK(1.5,1)','BESSELY(2.5,1)',
    'CONVERT(1,"km^2","m2")','EUROCONVERT(1,"FRF","DEM",TRUE,3)'
  ];
  formulas.forEach((f,i)=>setCell(sh,i*6,0,{f}));
  const values=(book:typeof wb)=>{
    const ev=new Evaluator(book);const addresses=Array.from(ev.spillOf(0).keys());
    addresses.push(...formulas.map((_,i)=>i*6+',0'));
    return new Map(addresses.map(address=>{
      const [r,c]=address.split(',').map(Number);
      return [address,ev.value(0,r,c)];
    }));
  };
  const expected=values(wb);
  for(const copy of [await importXlsx(await exportXlsx(wb)),await importOds(await exportOds(wb))]){
    const got=values(copy);
    expect(got.size).toBe(expected.size);
    for(const [address,value] of expected){
      const other=got.get(address);
      if(typeof value==='number')expect(other).toBeCloseTo(value,10);
      else expect(String(other)).toBe(String(value));
    }
    formulas.forEach((f,i)=>expect(copy.sheets[0].cells[i*6+',0'].f).toBe(f));
  }
});
