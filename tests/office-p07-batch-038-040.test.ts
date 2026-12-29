import {it,expect,vi} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {Editor} from '@tiptap/core';
import {CellSelection} from '@tiptap/pm/tables';
import {createExtensions} from '../src/writer/extensions';
import {mountFormatPainter} from '../src/writer/everyday';

async function verify(cases:[string,number|string][]){
 const wb=newWorkbook();cases.forEach(([f],r)=>setCell(wb.sheets[0],r,0,{f}));
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);cases.forEach(([f,want],r)=>{
  expect(copy.sheets[0].cells[r+',0']?.f).toBe(f);
  const v=e.value(0,r,0);if(typeof want==='number')expect(v,f).toBeCloseTo(want,9);else expect(String(v),f).toBe(want);
 });};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P07-038 inverse binomial returns the smallest qualifying integer and supports both file formats',async()=>{
 await verify([['BINOM.INV(3,0.5,0.5)',1],['BINOM.INV(3,0.5,0.5000000001)',2],
 ['CRITBINOM(10,0.5,0.5)',5],['BINOM.INV(1000,0.5,0.5)',500],
 ['BINOM.INV(3,1,0.5)','#LICZBA!'],['BINOM.INV(3,0,0.5)','#LICZBA!'],['BINOM.INV(3,0.5,1)','#LICZBA!'],
 ['BINOM.INV(3,0.5,0)','#LICZBA!'],['BINOM.INV(6,0.5,0.75)',4],['BINOM.INV(3,0.5,1.1)','#LICZBA!'],['BINOM.INV(100001,0.5,0.5)','#LICZBA!']]);
});
it('P07-039 Gamma evaluates positive and negative noninteger arguments with log-space reflection and format round-trip',async()=>{
 await verify([['GAMMA(5)',24],['GAMMA(0.5)',Math.sqrt(Math.PI)],['GAMMA(-0.5)',-2*Math.sqrt(Math.PI)],
 ['GAMMA(-1.5)',4*Math.sqrt(Math.PI)/3],['GAMMA(0)','#LICZBA!'],['GAMMA(-2)','#LICZBA!'],
 ['GAMMA(172)','#LICZBA!'],['GAMMALN.PRECISE(5)',Math.log(24)]]);
});
it('P07-040 format painter copies formatting to each selected table cell, not adjacent cells, and supports undo',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p><strong>Source</strong></p><table><tr><td>A</td><td>B</td><td>C</td></tr><tr><td>D</td><td>E</td><td>F</td></tr></table>'});
 const btn=document.createElement('button');const painted=()=>{
  const result:string[]=[];ed.state.doc.descendants(n=>{if(n.type.name==='tableCell'&&n.firstChild?.firstChild?.marks.some(m=>m.type.name==='bold'))result.push(n.textContent);});return result;
 };
 try{
  vi.useFakeTimers();ed.commands.setTextSelection(3);
  const painter=mountFormatPainter(ed,btn,()=>{});painter.toggle();
  const pos:Record<string,number>={};ed.state.doc.descendants((n,p)=>{if(n.type.name==='tableCell')pos[n.textContent]=p;});
  ed.view.dispatch(ed.state.tr.setSelection(CellSelection.create(ed.state.doc,pos.A,pos.E)));
  ed.view.dom.dispatchEvent(new MouseEvent('mouseup',{bubbles:true}));vi.runOnlyPendingTimers();
  expect(painted()).toEqual(['A','B','D','E']);
  expect(painter.active()).toBe(false);expect(ed.commands.undo()).toBe(true);expect(painted()).toEqual([]);
  expect(ed.commands.redo()).toBe(true);expect(painted()).toEqual(['A','B','D','E']);
 }finally{ed.destroy();vi.useRealTimers();}
});
