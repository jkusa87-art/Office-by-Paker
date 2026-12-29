import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';

async function verify(cases:[string,number|string][]){
 const wb=newWorkbook(),sh=wb.sheets[0];
 [4,true,false,'text','5',-2].forEach((v,r)=>setCell(sh,r,1,{v}));
 setCell(sh,7,1,{f:'1/0'});
 cases.forEach(([f],r)=>setCell(sh,r,0,{f}));
 for(const copy of [wb,await importXlsx(await exportXlsx(wb)),await importOds(await exportOds(wb))]){
  const e=new Evaluator(copy);
  cases.forEach(([f,want],r)=>{
   expect(copy.sheets[0].cells[r+',0'].f).toBe(f);
   const v=e.value(0,r,0);
   if(typeof want==='string')expect(String(v)).toBe(want);
   else expect(v).toBeCloseTo(want,10);
  });
 }
}
it('P06-078 AVERAGEA includes logicals and cell text but excludes blanks',async()=>{
 await verify([['AVERAGEA(B1:B7)',0.5],['AVERAGEA(B2,B5,2,"3")',1.5],['AVERAGEA(B7)','#DZIEL/0!'],['AVERAGEA(B8)','#DZIEL/0!'],['AVERAGEA("bad")','#ARG!']]);
});
it('P06-079 MINA treats logical and referenced text as numbers',async()=>{
 await verify([['MINA(B1:B5)',0],['MINA(B1:B7)',-2],['MINA(B7)',0],['MINA(4,"2",TRUE)',1],['MINA(B8)','#DZIEL/0!']]);
});
it('P06-080 MAXA includes TRUE and excludes empty cells from negative data',async()=>{
 await verify([['MAXA(B2:B5)',1],['MAXA(B6:B7)',-2],['MAXA(B7)',0],['MAXA(-4,"2",FALSE)',2],['MAXA(B8)','#DZIEL/0!']]);
});
it('P06-081 STDEVA computes sample deviation for mixed cell values',async()=>{
 await verify([['STDEVA(B1:B5)',Math.sqrt(3)],['STDEVA(B2:B4)',Math.sqrt(1/3)],['STDEVA(B2)','#DZIEL/0!'],['STDEVA(B8)','#DZIEL/0!']]);
});
it('P06-082 STDEVPA computes population deviation including text zeros',async()=>{
 await verify([['STDEVPA(B1:B5)',Math.sqrt(2.4)],['STDEVPA(B2:B4)',Math.sqrt(2/9)],['STDEVPA(B2)',0],['STDEVPA(B7)','#DZIEL/0!']]);
});
it('P06-083 VARA computes sample variance including logicals and text',async()=>{
 await verify([['VARA(B1:B5)',3],['VARA(B2:B4)',1/3],['VARA(B2)','#DZIEL/0!'],['VARA(B8)','#DZIEL/0!']]);
});
it('P06-084 VARPA computes population variance including logicals and text',async()=>{
 await verify([['VARPA(B1:B5)',2.4],['VARPA(B2:B4)',2/9],['VARPA(B2)',0],['VARPA(B7)','#DZIEL/0!']]);
});
