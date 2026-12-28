import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
async function verify(cases:[string,string][]){
 const wb=newWorkbook();cases.forEach(([f],i)=>setCell(wb.sheets[0],i,0,{f}));
 const check=(copy:typeof wb)=>{
  const e=new Evaluator(copy);
  for(const [i,[f,want]] of cases.entries()){
   expect(copy.sheets[0].cells[i+',0']?.f,f).toBe(f);
   const v=e.value(0,i,0);
   if(want.startsWith('#'))expect(String(v),f).toBe(want);else expect(v,f).toBe(want);
  }
 };
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P05-057 BIN2HEX converts signed binary with padding',async()=>{await verify([['BIN2HEX(11111011,4)','00FB'],['BIN2HEX(1111111111)','FFFFFFFFFF'],['BIN2HEX("102")','#LICZBA!'],['BIN2HEX(1111,0)','#LICZBA!'],['BIN2HEX(1/0)','#DZIEL/0!']]);});
it('P05-058 BIN2OCT converts binary to signed octal',async()=>{await verify([['BIN2OCT(1001,3)','011'],['BIN2OCT(1100100)','144'],['BIN2OCT(1111111111)','7777777777'],['BIN2OCT("00000000001")','#LICZBA!']]);});
it('P05-059 HEX2BIN rejects values outside signed binary range',async()=>{await verify([['HEX2BIN("F",8)','00001111'],['HEX2BIN("FFFFFFFE00")','1000000000'],['HEX2BIN("1FF")','111111111'],['HEX2BIN("200")','#LICZBA!'],['HEX2BIN("FFFFFFFDFF")','#LICZBA!']]);});
it('P05-060 HEX2OCT checks signed 30-bit destination range',async()=>{await verify([['HEX2OCT("F",3)','017'],['HEX2OCT("FFFFFFFF00")','7777777400'],['HEX2OCT("1FFFFFFF")','3777777777'],['HEX2OCT("20000000")','#LICZBA!'],['HEX2OCT("FFDFFFFFFF")','#LICZBA!']]);});
it('P05-061 OCT2BIN checks signed 10-bit destination range',async()=>{await verify([['OCT2BIN(3,3)','011'],['OCT2BIN(7777777000)','1000000000'],['OCT2BIN(777)','111111111'],['OCT2BIN(1000)','#LICZBA!'],['OCT2BIN("7777776777")','#LICZBA!']]);});
it('P05-062 OCT2HEX preserves signed representation beyond 32 bits',async()=>{await verify([['OCT2HEX(100,4)','0040'],['OCT2HEX(7777777533)','FFFFFFFF5B'],['OCT2HEX("4000000000")','FFE0000000'],['OCT2HEX("8")','#LICZBA!'],['OCT2HEX(100,1)','#LICZBA!']]);});
