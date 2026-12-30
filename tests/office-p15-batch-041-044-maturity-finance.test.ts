import {expect,it} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
function value(f:string){const wb=newWorkbook();setCell(wb.sheets[0],0,0,{f});return new Evaluator(wb).value(0,0,0);}
it('P15-041 TBILLEQ uses actual days, positive discount and at most one calendar year',()=>{
 expect(value('TBILLEQ(DATE(2008,3,31),DATE(2008,6,1),0.0914)')).toBeCloseTo(0.09415,5);
 expect(String(value('TBILLEQ(DATE(2025,1,1),DATE(2026,1,2),0.1)'))).toBe('#LICZBA!');
 expect(String(value('TBILLEQ(100,120,0)'))).toBe('#LICZBA!');
 expect(String(value('TBILLEQ(100,120,18)'))).toBe('#LICZBA!');
});
it('P15-042 PRICEMAT discounts the single maturity cash flow and subtracts accrued interest',()=>{
 expect(value('PRICEMAT(DATE(2008,2,15),DATE(2008,4,13),DATE(2007,11,11),0.061,0.061,0)')).toBeCloseTo(99.98,2);
 expect(value('PRICEMAT(44000,44180,43820,0.1,0,2)')).toBeCloseTo(105,10);
 expect(String(value('PRICEMAT(44000,44180,44001,0.1,0.05,2)'))).toBe('#LICZBA!');
});
it('P15-043 YIELDMAT inverts clean price and handles explicit basis and invalid inputs',()=>{
 expect(value('YIELDMAT(DATE(2008,3,15),DATE(2008,11,3),DATE(2007,11,8),0.0625,100.0123,0)')).toBeCloseTo(0.060954,5);
 for(let basis=0;basis<=4;basis++){
  const p=value('PRICEMAT(44000,44180,43820,0.08,0.05,'+basis+')') as number;
  expect(value('YIELDMAT(44000,44180,43820,0.08,'+p+','+basis+')')).toBeCloseTo(0.05,10);
 }
 expect(String(value('YIELDMAT(44000,44180,43820,0.08,0,2)'))).toBe('#LICZBA!');
});
it('P15-044 AMORLINC prorates the first period and stops at salvage',()=>{
 expect(value('AMORLINC(2400,39679,39813,300,1,0.15,1)')).toBeCloseTo(360,10);
 expect(value('AMORLINC(1000,DATE(2021,1,1),DATE(2022,1,1),100,4,0.2,3)')).toBeCloseTo(100,10);
 expect(value('AMORLINC(1000,DATE(2021,1,1),DATE(2022,1,1),100,5,0.2,3)')).toBe(0);
 expect(value('AMORLINC(1000,44000,44180,100,0,0.2,3)')).toBeCloseTo(200*180/365,10);
 expect(String(value('AMORLINC(1000,44000,44180,100,0,0.2,2)'))).toBe('#LICZBA!');
});
it('P15-041–044 keep formulas and numeric values in XLSX and ODS',async()=>{
 const wb=newWorkbook(),fs=['TBILLEQ(44000,44180,0.08)','PRICEMAT(44000,44180,43820,0.08,0.05,2)','YIELDMAT(44000,44180,43820,0.08,100,2)','AMORLINC(1000,44000,44180,100,1,0.2,3)'];
 fs.forEach((f,i)=>setCell(wb.sheets[0],i,0,{f}));
 const ev=new Evaluator(wb);
 for(const restored of [await importXlsx(await exportXlsx(wb)),await importOds(await exportOds(wb))]){
  const other=new Evaluator(restored);
  fs.forEach((f,i)=>{expect(restored.sheets[0].cells[i+',0'].f).toBe(f);expect(other.value(0,i,0)).toBeCloseTo(ev.value(0,i,0) as number,10);});
 }
});
