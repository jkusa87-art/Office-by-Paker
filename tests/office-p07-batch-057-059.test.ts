import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
async function verify(cases:[string,number|string][],setup?:(wb:ReturnType<typeof newWorkbook>)=>void){
 const wb=newWorkbook();setup?.(wb);cases.forEach(([f],r)=>setCell(wb.sheets[0],r,4,{f}));
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);cases.forEach(([f,want],r)=>{
  expect(copy.sheets[0].cells[r+',4']?.f).toBe(f);
  const v=e.value(0,r,4);if(typeof want==='number'){
   if(want===0)expect(v,f).toBe(0);
   else {expect(typeof v,f).toBe('number');expect((v as number)/want,f).toBeCloseTo(1,8);}
  }else expect(String(v),f).toBe(want);
 });};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
import {Editor} from '@tiptap/core';
import {CellSelection} from '@tiptap/pm/tables';
import {createExtensions} from '../src/writer/extensions';
import {currentPara} from '../src/writer/paragraph';
it('P07-057 F.TEST compares variances, ignores nonnumeric references, preserves both formats',async()=>{
 await verify([['F.TEST(A1:A5,B1:B5)',0.6483178467861745],['FTEST(B1:B5,A1:A5)',0.6483178467861745],
 ['F.TEST(A1:A6,B1:B6)',0.6483178467861745],['F.TEST(A1:A1,B1:B5)','#DZIEL/0!'],
 ['F.TEST(C1:C3,B1:B5)','#DZIEL/0!']],wb=>{
 const sh=wb.sheets[0];[6,7,9,15,21].forEach((v,r)=>setCell(sh,r,0,{v}));
 [20,28,31,38,40].forEach((v,r)=>setCell(sh,r,1,{v}));
 setCell(sh,5,0,{v:'tekst'});setCell(sh,5,1,{v:true});
 for(let r=0;r<3;r++)setCell(sh,r,2,{v:0});
 });
});
it('P07-058 T.TEST paired, pooled and Welch probabilities, alignment and round-trip',async()=>{
 await verify([['T.TEST(A1:A9,B1:B9,2,1)',0.19601578492528204],['TTEST(A1:A9,B1:B9,1,1)',0.09800789246264102],
 ['T.TEST(A1:A9,B1:B9,2,2)',0.19199588676039622],['T.TEST(A1:A9,B1:B9,2,3)',0.20229392336867796],
 ['T.TEST(A1:A8,B1:B9,2,1)','#N/D!'],['T.TEST(A1:A9,B1:B9,3,1)','#LICZBA!'],
 ['T.TEST(A1:A9,A1:A9,2,1)','#DZIEL/0!']],wb=>{
 const sh=wb.sheets[0];[3,4,5,8,9,1,2,4,5].forEach((v,r)=>setCell(sh,r,0,{v}));
 [6,19,3,2,14,4,5,17,1].forEach((v,r)=>setCell(sh,r,1,{v}));
 });
});
it('P07-059 paragraph inspector reads the first actually selected table cell, regardless of drag direction',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<table><tr><td><p data-sa="11">A</p></td><td><p data-sa="22">B</p></td><td><p data-sa="33">C</p></td></tr><tr><td><p data-sa="44">D</p></td><td><p data-sa="55">E</p></td><td><p data-sa="66">F</p></td></tr></table>'});
 try{
 const pos:Record<string,number>={};ed.state.doc.descendants((n,p)=>{if(n.type.name==='tableCell')pos[n.textContent]=p;});
 for(const [a,b] of [['B','F'],['F','B']]){
 ed.view.dispatch(ed.state.tr.setSelection(CellSelection.create(ed.state.doc,pos[a],pos[b])));
 expect(currentPara(ed).spaceAfter).toBe(22);
 }
 }finally{ed.destroy();}
});
