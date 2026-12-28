import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import JSZip from 'jszip';

async function verify(fn:string,cases:[string,number|string][]) {
 const wb=newWorkbook(),sh=wb.sheets[0];
 cases.forEach(([f],i)=>setCell(sh,i,2,{f}));
 const check=(copy:typeof wb)=>{
  const e=new Evaluator(copy);
  cases.forEach(([,want],i)=>{
   const v=e.value(0,i,2);
   if(typeof want==='string')expect(String(v)).toBe(want);
   else expect(v).toBe(want);
  });
 };
 check(wb);
 const bytes=await exportXlsx(wb);
 const zip=await JSZip.loadAsync(bytes);
 expect(await zip.file('xl/worksheets/sheet1.xml')!.async('string')).toContain('_xlfn.'+fn+'(');
 check(await importXlsx(bytes));check(await importOds(await exportOds(wb)));
}
it('P05-025 BITAND intersects all 48 bits and rejects invalid operands',async()=>{
 await verify('BITAND',[['BITAND(5,3)',1],['BITAND(1099511627777,1099511627778)',1099511627776],['BITAND(281474976710655,281474976710655)',281474976710655],['BITAND(-1,1)','#LICZBA!'],['BITAND(281474976710656,1)','#LICZBA!'],['BITAND(1/0,1)','#DZIEL/0!'],['BITAND(1)','#ARG!']]);
});
it('P05-026 BITOR unions all 48 bits without signed 32-bit truncation',async()=>{
 await verify('BITOR',[['BITOR(23,10)',31],['BITOR(140737488355328,1)',140737488355329],['BITOR(0,0)',0],['BITOR(1,-1)','#LICZBA!'],['BITOR(1,281474976710656)','#LICZBA!'],['BITOR("bad",1)','#ARG!']]);
});
it('P05-027 BITXOR preserves high bits and clears equal bits',async()=>{
 await verify('BITXOR',[['BITXOR(5,3)',6],['BITXOR(140737488355329,1)',140737488355328],['BITXOR(281474976710655,281474976710655)',0],['BITXOR(281474976710656,1)','#LICZBA!'],['BITXOR(1,1/0)','#DZIEL/0!']]);
});
it('P05-028 BITLSHIFT supports negative shifts, high bits and bounded results',async()=>{
 await verify('BITLSHIFT',[['BITLSHIFT(4,2)',16],['BITLSHIFT(13,-2)',3],['BITLSHIFT(1,47)',140737488355328],['BITLSHIFT(1,48)','#LICZBA!'],['BITLSHIFT(0,53)',0],['BITLSHIFT(0,54)','#LICZBA!'],['BITLSHIFT(1,1.5)','#LICZBA!']]);
});
it('P05-029 BITRSHIFT supports negative shifts and discards low bits exactly',async()=>{
 await verify('BITRSHIFT',[['BITRSHIFT(13,2)',3],['BITRSHIFT(4,-2)',16],['BITRSHIFT(281474976710655,47)',1],['BITRSHIFT(1,53)',0],['BITRSHIFT(1,-48)','#LICZBA!'],['BITRSHIFT(1,-54)','#LICZBA!'],['BITRSHIFT(-1,2)','#LICZBA!']]);
});
