import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {insertTitlePage} from '../src/writer/titlepage';
import {mountFindBar} from '../src/findbar';
import {writerFindAdapter} from '../src/writer/find';
import {newDeck,blankSlide,distributeSlideElements,type El} from '../src/slides/model';
import {exportPptx,importPptx} from '../src/slides/pptx';
import {exportOdp,importOdp} from '../src/slides/odp';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';

it('P07-014 XNPV discounts irregular cash flows and rejects malformed schedules',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 [-10000,2750,4250,3250,2750].forEach((v,r)=>setCell(sh,r,0,{v}));
 ['DATE(2008,1,1)','DATE(2008,3,1)','DATE(2008,10,30)','DATE(2009,2,15)','DATE(2009,4,1)'].forEach((f,r)=>setCell(sh,r,1,{f}));
 const cases:[string,number|string][]=[
 ['XNPV(0.09,A1:A5,B1:B5)',2086.65],
 ['XNPV(0,A1:A5,B1:B5)',3000],
 ['XNPV(0.09,A1:A4,B1:B5)','#LICZBA!'],
 ['XNPV(-1,A1:A5,B1:B5)','#LICZBA!'],
 ['XNPV(0.09,A2:A5,B2:B5)','#LICZBA!'],
 ['XNPV(0.09,A1:A5,C1:C5)','#ARG!']];
 cases.forEach(([f],r)=>setCell(sh,r,3,{f}));
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);cases.forEach(([f,want],r)=>{
  expect(copy.sheets[0].cells[r+',3']?.f).toBe(f);
  const v=e.value(0,r,3);if(typeof want==='number')expect(v,f).toBeCloseTo(want,2);else expect(String(v),f).toBe(want);
 });};
 // Explicitly test an earlier date after the starting cash flow, and date truncation.
 setCell(sh,0,4,{f:'DATE(2009,1,1)'});
 setCell(sh,1,4,{f:'DATE(2008,1,1)'});
 setCell(sh,7,3,{f:'XNPV(0.09,A1:A2,E1:E2)'});
 expect(String(new Evaluator(wb).value(0,7,3))).toBe('#LICZBA!');
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
});

it('P07-015 title page cannot mutate a read-only or destroyed Writer',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p>Keep this</p>',editable:false});
 const original=ed.getJSON(),data={title:'New cover',subtitle:'',author:'',org:'',date:''};
 try{
  expect(insertTitlePage(ed,'center',data)).toBe(false);expect(ed.getJSON()).toEqual(original);
  ed.setEditable(true);expect(insertTitlePage(ed,'center',data)).toBe(true);
  expect(ed.getText()).toContain('New cover');expect(ed.commands.undo()).toBe(true);expect(ed.getJSON()).toEqual(original);
 }finally{ed.destroy();}
 expect(insertTitlePage(ed,'center',data)).toBe(false);
});

it('P07-016 overlapping slide distribution preserves true outer bounds and group offsets in both formats',async()=>{
 const shape=(id:string,x:number,w:number):El=>({id,type:'rect',x,y:50,w,h:20,fill:'#336699'});
 const a=shape('a',0,20),b=shape('b',20,80),c=shape('c',60,10);
 distributeSlideElements([[a],[b],[c]],'h');
 expect(a.x).toBe(0);expect(b.x).toBe(15);expect(c.x).toBe(90);
 expect(Math.max(a.x+a.w,b.x+b.w,c.x+c.w)).toBe(100);
 expect(b.x-(a.x+a.w)).toBe(c.x-(b.x+b.w));
 const g1=shape('g1',20,30),g2=shape('g2',50,50);
 distributeSlideElements([[shape('first',0,20)],[g1,g2],[shape('last',60,10)]],'h');
 expect(g1.x).toBe(15);expect(g2.x-g1.x).toBe(30);
 const deck=newDeck();deck.slides=[blankSlide()];deck.slides[0].els=[a,b,c];
 for(const [save,open] of [[exportPptx,importPptx],[exportOdp,importOdp]] as const){
  const copy=await open(await save(deck));
  // ODP stores coordinates to 0.001 cm (~0.02835 pt); assert within half
  // a storage unit, while retaining the exact geometry checks above.
  copy.slides[0].els.forEach((e,i)=>expect(Math.abs(e.x-[0,15,90][i])).toBeLessThan(0.015));
 }
});

it('P07-017 find options expose their actual toggle state to assistive technology',()=>{
 const root=document.body.appendChild(document.createElement('div'));
 const ed=new Editor({extensions:createExtensions(),content:'<p>Cat cat catalog</p>'});
 const bar=mountFindBar(root,writerFindAdapter(ed));
 try{
  bar.open();const input=root.querySelector<HTMLInputElement>('.fb-q')!;
  input.value='cat';input.dispatchEvent(new Event('input'));
  for(const name of ['case','whole','regex']){
   const b=root.querySelector<HTMLButtonElement>('[data-a='+name+']')!;
   expect(b.getAttribute('aria-pressed')).toBe('false');
   b.click();expect(b.getAttribute('aria-pressed')).toBe('true');expect(b.classList.contains('on')).toBe(true);
   b.click();expect(b.getAttribute('aria-pressed')).toBe('false');expect(b.classList.contains('on')).toBe(false);
  }
  expect(root.querySelector('.fb-count')?.textContent).toMatch(/^[1-3]\/3$/);
 }finally{bar.close();root.remove();ed.destroy();}
});
