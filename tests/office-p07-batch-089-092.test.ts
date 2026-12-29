import {it,expect} from 'vitest';
import {newWorkbook,newSheet,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
async function both(wb:ReturnType<typeof newWorkbook>,check:(copy:typeof wb)=>void){
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P07-089: INDIRECT retains reference identity for metadata functions without reading erroneous cell values',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];setCell(sh,1,0,{f:'1/0'});
 const cases:[string,number|string|boolean][]=[['ROW(INDIRECT("A2"))',2],['ISREF(INDIRECT("A2"))',true],['ISFORMULA(INDIRECT("A2"))',true],['FORMULATEXT(INDIRECT("A2"))','=1/0'],['ISREF(INDIRECT("[external.xlsx]S!A1"))',false]];
 cases.forEach(([f],r)=>setCell(sh,r,3,{f}));
 await both(wb,copy=>{const e=new Evaluator(copy);cases.forEach(([,want],r)=>expect(e.value(0,r,3)).toBe(want));});
});
it('P07-090: OFFSET preserves reference identity and composes bounded dynamic references',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];setCell(sh,1,1,{v:17});setCell(sh,2,1,{v:19});
 const cases:[string,number|string|boolean][]=[['ROW(OFFSET(A1,1,1))',2],['COLUMN(OFFSET(A1,1,1))',2],['ISREF(OFFSET(A1,1,1))',true],['OFFSET(INDIRECT("A1"),1,1)',17],['OFFSET(OFFSET(A1,1,1),1,0)',19],['ISREF(OFFSET(A1,-1,0))',false]];
 cases.forEach(([f],r)=>setCell(sh,r,3,{f}));
 await both(wb,copy=>{const e=new Evaluator(copy);cases.forEach(([,want],r)=>expect(e.value(0,r,3)).toBe(want));});
});
it('P07-091: AREAS counts explicit rectangular references and parenthesized unions',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];wb.names=[{name:'NamedArea',ref:'A1:B2'}];
 setCell(sh,0,3,{f:'AREAS(A1:B2)'});setCell(sh,1,3,{f:'AREAS(NamedArea)'});setCell(sh,2,3,{f:'AREAS((A1:B2,C3,A5))'});setCell(sh,3,3,{f:'AREAS(5)'});
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);expect(e.value(0,0,3)).toBe(1);expect(e.value(0,1,3)).toBe(1);expect(e.value(0,2,3)).toBe(3);expect(String(e.value(0,3,3))).toBe('#ADR!');};
 check(wb);check(await importXlsx(await exportXlsx(wb)));
 // ODS's union operator differs; rectangular references must still survive.
 const ods=await importOds(await exportOds(wb));expect(new Evaluator(ods).value(0,0,3)).toBe(1);
});
it('P07-092: YEARFRAC evaluates five day-count bases, reverses dates and rejects invalid basis',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 const cases:[string,number|string][]=[['YEARFRAC(DATE(2024,1,1),DATE(2024,7,1),0)',0.5],['YEARFRAC(DATE(2024,1,1),DATE(2024,7,1),1)',182/366],['YEARFRAC(DATE(2024,1,1),DATE(2024,7,1),2)',182/360],['YEARFRAC(DATE(2024,7,1),DATE(2024,1,1),3)',182/365],['YEARFRAC(DATE(2024,1,31),DATE(2024,3,31),4)',60/360],['YEARFRAC(45000,45010,5)','#LICZBA!']];
 cases.forEach(([f],r)=>setCell(sh,r,3,{f}));
 await both(wb,copy=>{const e=new Evaluator(copy);cases.forEach(([,want],r)=>{const v=e.value(0,r,3);if(typeof want==='number')expect(v).toBeCloseTo(want,10);else expect(String(v)).toBe(want);});});
});
