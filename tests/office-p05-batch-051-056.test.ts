import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
async function verify(cases:[string,number|string][]){
 const wb=newWorkbook();cases.forEach(([f],i)=>setCell(wb.sheets[0],i,0,{f}));
 const check=(copy:typeof wb)=>{
  const ev=new Evaluator(copy);
  for (const [i,[f,want]] of cases.entries()){
   expect(copy.sheets[0].cells[i+',0']?.f,f).toBe(f);
   const v=ev.value(0,i,0);
   if(typeof want==='string'&&want.startsWith('#'))expect(String(v),f).toBe(want);
   else expect(v,f).toBe(want);
  }
 };
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P05-051 DEC2BIN pads positive values and uses signed 10-bit representation',async()=>{
 await verify([['DEC2BIN(9,4)','1001'],['DEC2BIN(1,4)','0001'],['DEC2BIN(-100)','1110011100'],['DEC2BIN(-512)','1000000000'],['DEC2BIN(512)','#LICZBA!'],['DEC2BIN(9,3)','#LICZBA!'],['DEC2BIN(1/0)','#DZIEL/0!']]);
});
it('P05-052 BIN2DEC validates binary digits and interprets full-width sign',async()=>{
 await verify([['BIN2DEC(1100100)',100],['BIN2DEC("00001")',1],['BIN2DEC("1111111111")',-1],['BIN2DEC("1000000000")',-512],['BIN2DEC("102")','#LICZBA!'],['BIN2DEC("00000000001")','#LICZBA!']]);
});
it('P05-053 DEC2HEX handles full 40-bit signed range without JS bitwise truncation',async()=>{
 await verify([['DEC2HEX(100,4)','0064'],['DEC2HEX(-54)','FFFFFFFFCA'],['DEC2HEX(549755813887)','7FFFFFFFFF'],['DEC2HEX(-549755813888)','8000000000'],['DEC2HEX(549755813888)','#LICZBA!'],['DEC2HEX(100,1)','#LICZBA!']]);
});
it('P05-054 HEX2DEC decodes full-width signed hex and rejects malformed digits',async()=>{
 await verify([['HEX2DEC("a5")',165],['HEX2DEC("FFFFFFFF5B")',-165],['HEX2DEC("8000000000")',-549755813888],['HEX2DEC("7FFFFFFFFF")',549755813887],['HEX2DEC("0xFF")','#LICZBA!'],['HEX2DEC("XYZ")','#LICZBA!']]);
});
it('P05-055 DEC2OCT preserves leading zeros and 30-bit signed range',async()=>{
 await verify([['DEC2OCT(58,3)','072'],['DEC2OCT(-100)','7777777634'],['DEC2OCT(-536870912)','4000000000'],['DEC2OCT(536870911)','3777777777'],['DEC2OCT(536870912)','#LICZBA!']]);
});
it('P05-056 OCT2DEC decodes signed octal and rejects invalid characters',async()=>{
 await verify([['OCT2DEC(54)',44],['OCT2DEC("7777777533")',-165],['OCT2DEC("4000000000")',-536870912],['OCT2DEC("8")','#LICZBA!'],['OCT2DEC("00000000001")','#LICZBA!']]);
});
