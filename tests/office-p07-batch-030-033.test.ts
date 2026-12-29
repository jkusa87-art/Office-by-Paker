import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {newDeck,blankSlide,makeTable,tableEdit} from '../src/slides/model';
import {exportPptx,importPptx} from '../src/slides/pptx';
import {exportOdp,importOdp} from '../src/slides/odp';

async function verify(cases:[string,number|string][]){
 const wb=newWorkbook();cases.forEach(([f],r)=>setCell(wb.sheets[0],r,0,{f}));
 const check=(copy:typeof wb)=>{
  const e=new Evaluator(copy);cases.forEach(([f,want],r)=>{
   expect(copy.sheets[0].cells[r+',0']?.f).toBe(f);
   const v=e.value(0,r,0);
   if(typeof want==='number')expect(v,f).toBeCloseTo(want,9);else expect(String(v),f).toBe(want);
  });
 };
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P07-030 BINOM.DIST computes mass and cumulative probability with bounded stable recurrence',async()=>{
 await verify([['BINOM.DIST(6,10,0.5,FALSE)',0.205078125],['BINOMDIST(2,3,0.5,TRUE)',0.875],
 ['BINOM.DIST(500,1000,0.5,FALSE)',0.0252250181783608],['BINOM.DIST(2.9,3.8,0.5,FALSE)',0.375],
 ['BINOM.DIST(0,0,1,TRUE)',1],['BINOM.DIST(1,3,0,FALSE)',0],['BINOM.DIST(1,3,1,TRUE)',0],
 ['BINOM.DIST(4,3,0.5,FALSE)','#LICZBA!'],['BINOM.DIST(1,3,1.1,FALSE)','#LICZBA!'],
 ['BINOM.DIST(1,100001,0.5,TRUE)','#LICZBA!']]);
});
it('P07-031 POISSON.DIST supports point and cumulative probability without initial underflow',async()=>{
 await verify([['POISSON.DIST(2,5,FALSE)',12.5*Math.exp(-5)],['POISSON(2,5,TRUE)',18.5*Math.exp(-5)],
 ['POISSON.DIST(1000,1000,FALSE)',0.0126146113487215],['POISSON.DIST(0,0,TRUE)',1],
 ['POISSON.DIST(2.9,5,FALSE)',12.5*Math.exp(-5)],['POISSON.DIST(1,0,FALSE)',0],
 ['POISSON.DIST(-1,5,TRUE)','#LICZBA!'],['POISSON.DIST(1,-5,FALSE)','#LICZBA!'],
 ['POISSON.DIST(100001,5,TRUE)','#LICZBA!']]);
});
it('P07-032 DAYS accepts explicit ISO and Polish date strings and preserves numeric fractions',async()=>{
 await verify([['DAYS("2024-03-01","29.02.2024")',1],['DAYS("29.02.2024 12:45","2024-03-01")',-1],
 ['DAYS(100.75,100.25)',0.5],['DAYS("2023-02-29",100)','#ARG!'],['DAYS(-1,100)','#LICZBA!'],
 ['DAYS(2958466,100)','#LICZBA!']]);
});
it('P07-033 table structural edits reject invalid or overflowing geometry atomically',async()=>{
 for(const bad of [NaN,Infinity,-1,0]){
  const t=makeTable(2,2);t.cells=[['A'],['B','C']];t.h=bad;
  const before=JSON.stringify(t);expect(tableEdit(t,'addRow')).toBe(false);expect(JSON.stringify(t)).toBe(before);
 }
 const huge=makeTable(2,2);huge.h=Number.MAX_VALUE;const before=JSON.stringify(huge);
 expect(tableEdit(huge,'addRow')).toBe(false);expect(JSON.stringify(huge)).toBe(before);
 const d=newDeck(),t=makeTable(2,2);d.slides=[blankSlide()];d.slides[0].els=[t];
 t.cells=[['A','B'],['C','D']];tableEdit(t,'addRow',1);
 expect(t.cells).toEqual([['A','B'],['',''],['C','D']]);
 for(const [save,open] of [[exportPptx,importPptx],[exportOdp,importOdp]] as const)
  expect((await open(await save(d))).slides[0].els[0].cells).toEqual(t.cells);
});
