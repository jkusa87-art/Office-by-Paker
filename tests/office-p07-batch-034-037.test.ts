import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {Editor} from '@tiptap/core';
import {CellSelection} from '@tiptap/pm/tables';
import {createExtensions} from '../src/writer/extensions';
import {changeCase} from '../src/writer/everyday';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
import {distributeSlideElements,type El} from '../src/slides/model';

async function verify(cases:[string,number|string][]){
 const wb=newWorkbook();cases.forEach(([f],r)=>setCell(wb.sheets[0],r,0,{f}));
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);cases.forEach(([f,want],r)=>{
  expect(copy.sheets[0].cells[r+',0']?.f).toBe(f);
  const v=e.value(0,r,0);if(typeof want==='number')expect(v,f).toBeCloseTo(want,9);else expect(String(v),f).toBe(want);
 });};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P07-034 hypergeometric probability samples without replacement, including feasible bounds and round-trip',async()=>{
 await verify([['HYPGEOM.DIST(1,4,8,20,FALSE)',1760/4845],['HYPGEOM.DIST(1,4,8,20,TRUE)',2255/4845],
 ['HYPGEOMDIST(1,4,8,20)',1760/4845],['HYPGEOM.DIST(2,4,4,6,FALSE)',6/15],
 ['HYPGEOM.DIST(4,4,4,4,TRUE)',1],['HYPGEOM.DIST(1,4,4,6,TRUE)','#LICZBA!'],
 ['HYPGEOM.DIST(0,0,0,1,FALSE)','#LICZBA!'],['HYPGEOM.DIST(0,1,0,2,FALSE)','#LICZBA!'],['HYPGEOM.DIST(0,1,1,2,FALSE)',0.5],['HYPGEOM.DIST(0,1,1,0,FALSE)','#LICZBA!']]);
});
it('P07-035 negative binomial probability supports mass and cumulative modes and round-trip',async()=>{
 await verify([['NEGBINOM.DIST(2,3,0.5,FALSE)',0.1875],['NEGBINOM.DIST(2,3,0.5,TRUE)',0.5],
 ['NEGBINOMDIST(2,3,0.5)',0.1875],['NEGBINOM.DIST(0,1,1,FALSE)',1],
 ['NEGBINOM.DIST(2,1,1,TRUE)',1],['NEGBINOM.DIST(2,1,0,FALSE)',0],
 ['NEGBINOM.DIST(2,0,0.5,FALSE)','#LICZBA!'],['NEGBINOM.DIST(-1,3,0.5,FALSE)','#LICZBA!']]);
});
it('P07-036 case conversion applies to every selected table cell, with undo and both document formats',async()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<table><tr><td>ala</td><td>kot</td><td>c</td></tr><tr><td>straße</td><td>pies</td><td>f</td></tr></table>'});
 const cells=(e:Editor)=>{const result:string[]=[];e.state.doc.descendants(n=>{if(n.type.name==='tableCell')result.push(n.textContent);});return result;};
 try{
  const pos:Record<string,number>={};ed.state.doc.descendants((n,p)=>{if(n.type.name==='tableCell')pos[n.textContent]=p;});
  ed.view.dispatch(ed.state.tr.setSelection(CellSelection.create(ed.state.doc,pos.ala,pos.pies)));
  const before=cells(ed);expect(changeCase(ed,'upper')).toBe(true);
  const after=['ALA','KOT','c','STRASSE','PIES','f'];expect(cells(ed)).toEqual(after);
  expect(ed.commands.undo()).toBe(true);expect(cells(ed)).toEqual(before);
  expect(ed.commands.redo()).toBe(true);expect(cells(ed)).toEqual(after);
  for(const [save,open] of [[exportDocx,importDocx],[exportOdt,importOdt]] as const){
   const copy=new Editor({extensions:createExtensions(),content:(await open(await save(ed.getJSON(),'Test'))).html});
   try{expect(cells(copy)).toEqual(after);}finally{copy.destroy();}
  }
 }finally{ed.destroy();}
});
it('P07-037 distribution rejects malformed geometry hidden inside a group without moving other shapes',()=>{
 const shape=(id:string,x:number,w:number):El=>({id,type:'rect',x,y:50,w,h:20});
 const a=shape('a',0,10),b=shape('b',30,20),bad=shape('bad',40,-1),c=shape('c',100,10);
 distributeSlideElements([[a],[b,bad],[c]],'h');expect([a.x,b.x,bad.x,c.x]).toEqual([0,30,40,100]);
 bad.w=5;distributeSlideElements([[a],[b,bad],[c]],'h');expect([a.x,b.x,bad.x,c.x]).toEqual([0,45,55,100]);
});
