import JSZip from 'jszip';
import {expect,it} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
it('P15-021–030 maintains canonical bond functions and computed numeric values in XLSX and ODS',async()=>{
  const wb=newWorkbook(),formulas=[
    'COUPDAYBS(DATE(2011,1,25),DATE(2011,11,15),2,1)',
    'COUPDAYS(DATE(2011,1,25),DATE(2011,11,15),2,1)',
    'COUPDAYSNC(DATE(2011,1,25),DATE(2011,11,15),2,1)',
    'COUPNCD(DATE(2011,1,25),DATE(2011,11,15),2,1)',
    'COUPPCD(DATE(2011,1,25),DATE(2011,11,15),2,1)',
    'COUPNUM(DATE(2011,1,25),DATE(2011,11,15),2,1)',
    'PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,0.065,100,2,0)',
    'YIELD(DATE(2008,2,15),DATE(2016,11,15),0.0575,95.04287,100,2,0)',
    'DURATION(DATE(2018,7,1),DATE(2048,1,1),0.08,0.09,2,1)',
    'MDURATION(DATE(2008,1,1),DATE(2016,1,1),0.08,0.09,2,1)'
  ];
  formulas.forEach((f,i)=>setCell(wb.sheets[0],i,0,{f}));
  const ev=new Evaluator(wb),values=formulas.map((_,i)=>ev.value(0,i,0) as number);
  const x=await exportXlsx(wb),o=await exportOds(wb);
  const xxml=await (await JSZip.loadAsync(x)).file('xl/worksheets/sheet1.xml')!.async('string');
  const oxml=await (await JSZip.loadAsync(o)).file('content.xml')!.async('string');
  for(const f of formulas){const name=f.split('(')[0];expect(xxml).toContain('<f>'+name+'(');expect(oxml).toContain('of:='+name+'(');}
  for(const restored of [await importXlsx(x),await importOds(o)]){
    const evalRestored=new Evaluator(restored);
    formulas.forEach((f,i)=>{
      expect(restored.sheets[0].cells[i+',0'].f).toBe(f);
      expect(evalRestored.value(0,i,0)).toBeCloseTo(values[i],10);
    });
  }
});
