import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {addBookmark,removeBookmark,insertCaption,insertRef,listBookmarks} from '../src/writer/fields';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {newDeck,blankSlide,alignSlideElements,type El} from '../src/slides/model';
import {exportPptx,importPptx} from '../src/slides/pptx';
import {exportOdp,importOdp} from '../src/slides/odp';

it('P07-020 fixed declining balance DB, partial first/last period, validation and round-trip',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 const cases:[string,number|string][]=[
 ['DB(1000000,100000,6,1,7)',186083.33],
 ['DB(1000000,100000,6,2,7)',259639.42],
 ['DB(1000000,100000,6,7,7)',15845.10],
 ['DB(1000,100,2,1)',684],
 ['DB(0,0,2,1)',0],
 ['DB(1000,100,2,3)','#LICZBA!'],
 ['DB(1000,100,2,1,13)','#LICZBA!'],
 ['DB(1000,100,2,1,0)','#LICZBA!'],
 ['DB(1000,100,0,1)','#LICZBA!']];
 cases.forEach(([f],r)=>setCell(sh,r,0,{f}));
 const check=(copy:typeof wb)=>{const ev=new Evaluator(copy);cases.forEach(([f,want],r)=>{
  expect(copy.sheets[0].cells[r+',0']?.f).toBe(f);
  const got=ev.value(0,r,0);if(typeof want==='number')expect(got,f).toBeCloseTo(want,2);else expect(String(got),f).toBe(want);
 });};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
});

it('P07-021 read-only Writer protects bookmark deletion and caption insertion',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p>First</p><p>Second</p>'});
 try{
  expect(addBookmark(ed,'Target',1,6)).toBe(true);
  const original=ed.getJSON();ed.setEditable(false);
  removeBookmark(ed,'Target');insertCaption(ed,'Rysunek');
  expect(ed.getJSON()).toEqual(original);
  ed.setEditable(true);removeBookmark(ed,'Target');expect(listBookmarks(ed.state.doc)).toHaveLength(0);
  expect(ed.commands.undo()).toBe(true);expect(ed.getJSON()).toEqual(original);
 }finally{ed.destroy();}
 expect(()=>removeBookmark(ed,'Target')).not.toThrow();
 expect(()=>insertCaption(ed,'Rysunek')).not.toThrow();
});

it('P07-022 cross-reference refuses deleted targets and non-markable or stale ranges',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p>First</p><pre><code>code</code></pre><p>Second</p>'});
 try{
  const original=ed.getJSON();
  let code=0;ed.state.doc.descendants((node,pos)=>{if(node.type.name==='codeBlock')code=pos+1;});
  expect(code).toBeGreaterThan(0);
  insertRef(ed,{kind:'bookmark',name:'Deleted',title:'Deleted',from:1,to:6});
  insertRef(ed,{kind:'heading',title:'Bad range',from:1,to:999999});
  insertRef(ed,{kind:'heading',title:'code',from:code,to:code+4});
  expect(ed.getJSON()).toEqual(original);
  expect(addBookmark(ed,'Target',1,6)).toBe(true);
  ed.commands.setTextSelection(ed.state.doc.content.size-1);
  insertRef(ed,{kind:'bookmark',name:'Target',title:'First',from:1,to:6});
  let refs=0;ed.state.doc.descendants(n=>{if(n.type.name==='xref'){expect(n.attrs.target).toBe('Target');refs++;}});
  expect(refs).toBe(1);
 }finally{ed.destroy();}
});

it('P07-023 alignment refuses nonfinite geometry atomically and preserves valid group offsets',async()=>{
 const shape=(id:string,x:number,w:number):El=>({id,type:'rect',x,y:50,w,h:20,fill:'#336699'});
 const a=shape('a',10,20), b=shape('b',50,20), bad=shape('bad',Infinity,20);
 alignSlideElements([a,b,bad],'r',960,540);
 expect(a.x).toBe(10);expect(b.x).toBe(50);expect(bad.x).toBe(Infinity);
 alignSlideElements([a],'c',Infinity,540);expect(a.x).toBe(10);
 const g1=shape('g1',10,20),g2=shape('g2',40,20);g1.grp=g2.grp='group';
 alignSlideElements([g1,g2,b],'r',960,540);
 expect(g1.x).toBe(20);expect(g2.x).toBe(50);expect(b.x).toBe(50);
 const deck=newDeck();deck.slides=[blankSlide()];deck.slides[0].els=[g1,g2,b];
 for(const [save,open] of [[exportPptx,importPptx],[exportOdp,importOdp]] as const){
  const copy=await open(await save(deck));
  const xs=copy.slides[0].els.map(e=>e.x).sort((a,b)=>a-b);
  expect(xs).toHaveLength(3);xs.forEach((v,i)=>expect(Math.abs(v-[20,50,50][i])).toBeLessThan(0.015));
 }
});
