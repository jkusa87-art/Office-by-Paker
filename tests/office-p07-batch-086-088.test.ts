import {it,expect} from 'vitest';
import {newWorkbook,newSheet,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
it('P07-086: ROW/COLUMN without arguments use the formula origin, including nested and spill evaluation',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];setCell(sh,2,1,{f:'ROW()+COLUMN()'});setCell(sh,4,3,{f:'B3+ROW()+COLUMN()'});
 setCell(sh,6,5,{f:'SEQUENCE(2,1,ROW()+COLUMN())'});
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);expect(e.value(0,4,3)).toBe(14);expect(e.value(0,2,1)).toBe(5);expect(e.value(0,6,5)).toBe(13);expect(e.value(0,7,5)).toBe(14);};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
});
it('P07-087: INDIRECT resolves internal A1 and R1C1 references, names and ranges, never external paths or arbitrary expressions',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0],other=newSheet('Data set');wb.sheets.push(other);
 setCell(sh,0,0,{v:3});setCell(sh,1,0,{v:5});setCell(other,0,0,{v:7});
 wb.names=[{name:'DataCell',ref:"'Data set'!A1"}];
 const cases:[string,number|string][]=[['INDIRECT("A1")',3],['SUM(INDIRECT("A1:A2"))',8],['INDIRECT("DataCell")',7],['INDIRECT("\'Data set\'!A1")',7],['INDIRECT("R1C1",FALSE)',3],['INDIRECT("R1C[-2]",FALSE)',3],['INDIRECT("A1+1")','#ADR!'],['INDIRECT("[foreign.xlsx]Sheet1!A1")','#ADR!']];
 cases.forEach(([f],r)=>setCell(sh,r,2,{f}));setCell(sh,0,4,{f:'INDIRECT("A1:A2")'});
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);cases.forEach(([,want],r)=>{const v=e.value(0,r,2);expect(typeof want==='number'?v:String(v)).toBe(want);});expect([0,1].map(r=>e.value(0,r,4))).toEqual([3,5]);};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
});
it('P07-088: OFFSET resolves bounded internal references and retains original dimensions when omitted',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];[[1,2],[3,4],[5,6]].forEach((row,r)=>row.forEach((v,c)=>setCell(sh,r,c,{v})));
 const cases:[string,number|string][]=[['OFFSET(A1,1,1)',4],['SUM(OFFSET(A1:A2,1,1))',10],['SUM(OFFSET(A1:A2,1,1,,1))',10],['OFFSET(A1,-1,0)','#ADR!'],['OFFSET(A1,0,0,0,1)','#ADR!'],['OFFSET(A1,0,0,1048576,16384)','#ADR!']];
 cases.forEach(([f],r)=>setCell(sh,r,3,{f}));setCell(sh,0,5,{f:'OFFSET(A1,1,0,2,2)'});
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);cases.forEach(([,want],r)=>{const v=e.value(0,r,3);expect(typeof want==='number'?v:String(v)).toBe(want);});expect([e.value(0,0,5),e.value(0,0,6),e.value(0,1,5),e.value(0,1,6)]).toEqual([3,4,5,6]);};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
});
