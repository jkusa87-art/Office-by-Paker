import {it,expect,vi} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {mountFormatPainter,mountRuler} from '../src/writer/everyday';
import {buildPivot} from '../src/sheets/pivot';

const make=(content:string)=>new Editor({extensions:createExtensions(),content});
it('P04-084 deferred format painter does not format a replacement document',()=>{
 vi.useFakeTimers();
 const ed=make('<p><strong>source</strong> target</p>');
 const button=document.createElement('button');
 try{
  ed.commands.setTextSelection(3);
  const painter=mountFormatPainter(ed,button,()=>{});
  painter.toggle();
  ed.commands.setTextSelection({from:9,to:14});
  ed.view.dom.dispatchEvent(new MouseEvent('mouseup',{bubbles:true}));
  ed.commands.setContent('<p>new document</p>');
  ed.commands.setTextSelection({from:1,to:4});
  vi.runOnlyPendingTimers();
  expect(ed.getHTML()).not.toContain('<strong>');
  expect(ed.state.doc.textContent).toBe('new document');
 }finally{ed.destroy();vi.useRealTimers();}
});
it('P04-085 invalid ruler units do not produce unbounded ticks or NaN layout',()=>{
 const ed=make('<p>Text</p>'),host=document.body.appendChild(document.createElement('div'));
 let p={width:800,ml:40,mr:40,mt:30,cm:0};
 try{
  const ruler=mountRuler(ed,host,()=>p);
  ruler.set(true);
  expect(ruler.shown).toBe(false);
  expect(host.querySelectorAll('.r-ticks i')).toHaveLength(0);
  p={...p,cm:0.00001};ruler.set(true);expect(ruler.shown).toBe(false);
  p={...p,cm:40};ruler.set(true);
  expect(ruler.shown).toBe(true);
  expect(host.querySelectorAll('.r-ticks i').length).toBeGreaterThan(10);
 }finally{ed.destroy();host.remove();}
});
function pointer(type:string,id:number,x:number){
 const e=new MouseEvent(type,{bubbles:true,clientX:x,button:0});
 Object.defineProperty(e,'pointerId',{value:id});return e;
}
it('P04-086 ruler ignores unrelated pointers and cancels a drag after selection changes',()=>{
 const ed=make('<p>First</p><p>Second</p>'),host=document.body.appendChild(document.createElement('div'));
 // jsdom has no layout engine: supply geometry only, not editor behavior.
 const rect={width:800,height:16,left:0,right:800,top:0,bottom:16,x:0,y:0,toJSON:()=>({})} as DOMRect;
 const oldRects=Object.getOwnPropertyDescriptor(Range.prototype,'getClientRects'),oldRect=Object.getOwnPropertyDescriptor(Range.prototype,'getBoundingClientRect');
 Object.defineProperty(Range.prototype,'getClientRects',{configurable:true,value:()=>[rect]});
 Object.defineProperty(Range.prototype,'getBoundingClientRect',{configurable:true,value:()=>rect});
 try{
  const ruler=mountRuler(ed,host,()=>({width:800,ml:40,mr:40,mt:30,cm:40}));
  ruler.set(true);
  const el=host.querySelector<HTMLElement>('.ruler')!;
  const handle=host.querySelector<HTMLElement>('.r-left')!;
  Object.defineProperty(el,'offsetParent',{value:host});
  vi.spyOn(el,'getBoundingClientRect').mockReturnValue(rect);
  ruler.layout();
  ed.commands.setTextSelection(2);
  handle.dispatchEvent(pointer('pointerdown',1,40));
  el.dispatchEvent(pointer('pointermove',2,120));
  el.dispatchEvent(pointer('pointerup',2,120));
  expect(ed.state.doc.firstChild?.attrs.indentLeft).toBeNull();
  expect(handle.style.left).toBe('40px');
  el.dispatchEvent(pointer('pointermove',1,120));
  expect(handle.style.left).toBe('120px');
  expect(ed.state.doc.firstChild?.attrs.indentLeft).toBeNull(); // P19-024: preview only until pointerup.
  el.dispatchEvent(pointer('pointerup',1,120));
  expect(ed.state.doc.firstChild?.attrs.indentLeft).toBe(2);
  handle.dispatchEvent(pointer('pointerdown',1,120));
  el.dispatchEvent(pointer('pointermove',1,160));
  ed.commands.setTextSelection(9);
  el.dispatchEvent(pointer('pointermove',1,200));
  el.dispatchEvent(pointer('pointerup',1,200));
  expect(ed.state.doc.lastChild?.attrs.indentLeft).toBeNull();
  expect(ed.state.doc.firstChild?.attrs.indentLeft).toBe(2);
 }finally{
  ed.destroy();host.remove();vi.restoreAllMocks();
  if(oldRects)Object.defineProperty(Range.prototype,'getClientRects',oldRects);else Reflect.deleteProperty(Range.prototype,'getClientRects');
  if(oldRect)Object.defineProperty(Range.prototype,'getBoundingClientRect',oldRect);else Reflect.deleteProperty(Range.prototype,'getBoundingClientRect');
 }
});
it('P04-087 pivot keeps numeric and text categories separate on both axes with distinct labels',()=>{
 const rows=[['row','col','amount'],[1,true,10],['1','true',20],['1 [liczba]','true',30]];
 const out=buildPivot(rows,{rowField:0,colField:1,valField:2,fn:'sum'});
 expect(out).toHaveLength(5);
 expect(out[0]).toHaveLength(4);
 expect(new Set(out.slice(1,-1).map(r=>r[0])).size).toBe(3);
 expect(new Set(out[0].slice(1,-1)).size).toBe(2);
 expect(out.slice(1,-1).map(r=>r[3]).sort()).toEqual([10,20,30]);
 expect(out.at(-1)?.at(-1)).toBe(60);
});
