import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';

it('P16-061–070 preserves new and improved lookup, currency, bond and aggregate formulas in XLSX and ODS',async()=>{
  const wb=newWorkbook();const sh=wb.sheets[0];setCell(sh,0,0,{v:'tekst'});
  const formulas=[
    'LOOKUP(4,{1,3,5},{"a","b","c"})','PERCENTOF({1,1},{5,5})','CELL("type",A1)',
    'ACCRINT(39508,39691,39569,0.1,1000,2,0)',
    'ODDLPRICE(DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15),0.0375,0.0405,100,2,0)',
    'ODDLYIELD(DATE(2008,4,20),DATE(2008,6,15),DATE(2007,12,24),0.0375,99.875,100,2,0)',
    'BAHTTEXT(21.25)','SUMIF({1,1},1,{1e308,-1e308})','AVERAGEIFS({1e308,1e308},{1,1},1)',
    'COVAR({1e308,-1e308},{1e-308,-1e-308})'
  ];
  formulas.forEach((f,i)=>setCell(sh,i,1,{f}));
  const ev=new Evaluator(wb),expected=formulas.map((_,i)=>ev.value(0,i,1));
  const x=await exportXlsx(wb),o=await exportOds(wb);
  expect(await (await JSZip.loadAsync(x)).file('xl/worksheets/sheet1.xml')!.async('string')).toContain('_xlfn.PERCENTOF(');
  expect(await (await JSZip.loadAsync(o)).file('content.xml')!.async('string')).toContain('COM.MICROSOFT.PERCENTOF(');
  for(const copy of [await importXlsx(x),await importOds(o)]){
    const imported=new Evaluator(copy);
    formulas.forEach((f,i)=>{
      expect(copy.sheets[0].cells[i+',1'].f).toBe(f);
      expect(String(imported.value(0,i,1))).toBe(String(expected[i]));
    });
  }
});
