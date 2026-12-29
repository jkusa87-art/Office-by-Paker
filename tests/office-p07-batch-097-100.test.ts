import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator,normalizeFormula} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
type Case=[string,number|string|boolean];
async function cases(wb:ReturnType<typeof newWorkbook>,list:Case[]){
 list.forEach(([f],r)=>setCell(wb.sheets[0],r,5,{f}));
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);list.forEach(([,want],r)=>{const value=e.value(0,r,5);if(typeof want==='string'&&want.startsWith('#'))expect(String(value)).toBe(want);else expect(value).toBe(want);});};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P07-097: scalar references returned by INDIRECT and OFFSET retain numeric aggregation semantics',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];setCell(sh,0,0,{v:'42'});setCell(sh,1,0,{v:true});setCell(sh,2,0,{v:7});
 await cases(wb,[['SUM(INDIRECT("A1"),7)',7],['SUM(OFFSET(A1,1,0),7)',7],['COUNT(INDIRECT("A1"),OFFSET(A1,1,0),INDIRECT("A3"))',1],['AVERAGE(INDIRECT("A1:A3"))',7],['SUM("42",7)',49]]);
});
it('P07-098: conditional aggregation expands the top-left target of a dynamically resolved reference',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];[1,2,-1].forEach((v,r)=>setCell(sh,r,0,{v}));[10,20,30].forEach((v,r)=>setCell(sh,r,1,{v}));
 await cases(wb,[['SUMIF(INDIRECT("A1:A3"),">0",INDIRECT("B1"))',30],['AVERAGEIF(OFFSET(A1,0,0,3,1),">0",OFFSET(B1,0,0))',15],['COUNTIF(INDIRECT("A1:A3"),">0")',2]]);
});
it('P07-099: logical aggregate references ignore text and blanks but propagate errors',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];setCell(sh,0,0,{v:'TRUE'});setCell(sh,1,0,{v:false});setCell(sh,2,0,{v:true});setCell(sh,4,0,{f:'1/0'});
 await cases(wb,[['OR(A1:A2)',false],['AND(A1,A3)',true],['XOR(A1:A3)',true],['AND(A1)', '#ARG!'],['OR(INDIRECT("A1"),FALSE)',false],['XOR(A1:A5)','#DZIEL/0!']]);
});
it('P07-100: VALUETOTEXT converts scalar text, numbers, booleans and errors with strict quoting',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];setCell(sh,0,0,{v:'a"b'});setCell(sh,1,0,{f:'1/0'});
 expect(normalizeFormula('WARTOŚĆ.NA.TEKST(A1;1)')).toBe('VALUETOTEXT(A1,1)');
 await cases(wb,[['VALUETOTEXT(A1)','a"b'],['VALUETOTEXT(A1,1)','"a""b"'],['VALUETOTEXT(12.5,1)','12.5'],['VALUETOTEXT(TRUE,1)','TRUE'],['VALUETOTEXT(A2,1)','#DZIEL/0!'],['VALUETOTEXT(A1,2)','#ARG!']]);
 expect(typeof new Evaluator(wb).value(0,4,5)).toBe('string');
});
