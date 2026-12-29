import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
async function formulas(cases:[string,number|string][]) {
 const wb=newWorkbook();const sh=wb.sheets[0];
 cases.forEach(([f],i)=>setCell(sh,i,2,{f}));
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);cases.forEach(([,want],i)=>{const v=e.value(0,i,2);expect(typeof want==='string'?String(v):v).toBe(want);});};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P05-006 TYPE classifies results including arrays and errors',async()=>{
 await formulas([['TYPE(12)',1],['TYPE("12")',2],['TYPE(TRUE())',4],['TYPE(1/0)',16],['TYPE(SEQUENCE(2,2))',64],['TYPE(A1)',1]]);
});
it('P05-007 ERROR.TYPE maps supported spreadsheet error codes and rejects non-errors',async()=>{
 await formulas([['ERROR.TYPE(1/0)',2],['ERROR.TYPE(SQRT(-1))',6],['ERROR.TYPE(NA())',7],['ERROR.TYPE(Missing!A1)',4],['ERROR.TYPE(LEFT("abc",-1))',3],['ERROR.TYPE(123)','#N/D!']]);
});
it('P05-008 COMBIN calculates combinations without factorial overflow',async()=>{
 await formulas([['COMBIN(8,2)',28],['COMBIN(1000,1)',1000],['COMBIN(5.9,2.1)',10],['COMBIN(5,0)',1],['COMBIN(5,6)','#LICZBA!'],['COMBIN(1000000000,500000000)','#LICZBA!'],['COMBIN(1/0,2)','#DZIEL/0!']]);
});
it('P05-009 FACTDOUBLE calculates even and odd double factorials with bounded overflow',async()=>{
 await formulas([['FACTDOUBLE(6)',48],['FACTDOUBLE(7.9)',105],['FACTDOUBLE(0)',1],['FACTDOUBLE(-1)','#LICZBA!'],['FACTDOUBLE(1000000000)','#LICZBA!'],['FACTDOUBLE(1/0)','#DZIEL/0!']]);
});
