import {it,expect,vi,afterEach} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator,normalizeFormula} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import type {Editor} from '@tiptap/core';
import {mountWriter} from '../src/writer/writer';
import {mountSlides} from '../src/slides/slideapp';
import type {Deck} from '../src/slides/model';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.restoreAllMocks();vi.unstubAllGlobals();});
it('P06-033 XMATCH handles exact, reverse, nearest, wildcard and sorted binary search in both formats',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 [2,4,4,9].forEach((v,r)=>setCell(sh,r,0,{v}));
 ['ab','a*b','ac','a*b'].forEach((v,r)=>setCell(sh,r,1,{v}));
 [9,4,2].forEach((v,r)=>setCell(sh,r,2,{v}));
 const formulas=['XMATCH(4,A1:A4)','XMATCH(4,A1:A4,0,-1)','XMATCH(6,A1:A4,-1)','XMATCH(6,A1:A4,1)','XMATCH("a~*b",B1:B4,2,-1)','XMATCH(6,A1:A4,1,2)','XMATCH(6,C1:C3,-1,-2)','XMATCH(6,A1:B4)','XMATCH(6,A1:A4,9)'];
 formulas.forEach((f,c)=>setCell(sh,5,c,{f}));
 const check=(copy:typeof wb)=>{
  const e=new Evaluator(copy);expect(formulas.map((_,c)=>{const v=e.value(0,5,c);return typeof v==='number'?v:String(v)})).toEqual([2,3,2,4,4,4,2,'#N/D!','#ARG!']);
  expect(formulas.map((_,c)=>copy.sheets[0].cells['5,'+c].f)).toEqual(formulas);
 };
 expect(normalizeFormula('X.DOPASUJ(4;A1:A4)')).toBe('XMATCH(4,A1:A4)');
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
});
function setup(){
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 vi.stubGlobal('ResizeObserver',class {observe(){} disconnect(){}});
 for(const proto of [Text.prototype,Range.prototype] as any[]){
  proto.getClientRects=()=>[new DOMRect()];proto.getBoundingClientRect=()=>new DOMRect();
 }
 return document.body.appendChild(document.createElement('main'));
}
async function writer(){
 const root=setup();await mountWriter(root,null);
 const ed=(root.querySelector('.doc') as HTMLElement & {editor:Editor}).editor;
 ed.commands.setContent('<p>Before</p>');
 return {root,ed};
}
async function submit(root:HTMLElement,value:string,index=0){
 const form=root.querySelector<HTMLFormElement>('.modal-bg form')!;
 (form.elements.namedItem('f'+index) as HTMLInputElement).value=value;
 form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
 await Promise.resolve();
}
it('P06-034 paragraph dialog cannot apply old formatting to a replacement document',async()=>{
 const {root,ed}=await writer();
 const click=()=>root.querySelector<HTMLButtonElement>('#para')!.click();
 click();ed.commands.setContent('<p>New document</p>');await submit(root,'27');
 expect(ed.state.doc.firstChild?.attrs.spaceBefore).toBeNull();
 click();await submit(root,'27');expect(ed.state.doc.firstChild?.attrs.spaceBefore).toBe(27);
});
it('P06-035 saving a custom style refuses stale selection and a concurrent same-name style',async()=>{
 const {root,ed}=await writer();
 const open=()=>{
  Array.from(root.querySelectorAll<HTMLButtonElement>('.menubar button')).find(b=>b.textContent==='Style')!.click();
  Array.from(document.querySelectorAll<HTMLButtonElement>('.menupop button')).find(b=>b.textContent?.includes('Zapisz styl z zaznaczenia'))!.click();
 };
 open();ed.commands.setContent('<p>New document</p>');await submit(root,'Stale');
 expect(localStorage.getItem('obp-my-styles')).toBeNull();
 open();await submit(root,'Fresh');expect(JSON.parse(localStorage.getItem('obp-my-styles')!)[0].name).toBe('Fresh');
 open();localStorage.setItem('obp-my-styles',JSON.stringify([{name:'Fresh',attrs:{spaceBefore:48}}]));await submit(root,'Fresh');
 expect(JSON.parse(localStorage.getItem('obp-my-styles')!)[0].attrs.spaceBefore).toBe(48);
});
it('P06-036 a chart raster completed after the slide dimensions change is not inserted',async()=>{
 const root=setup();await mountSlides(root,null);
 const deck=(window as any).__slides.deck as Deck;
 let image: {onerror?:()=>void}|undefined;
 vi.stubGlobal('Image',class {onerror?:()=>void;onload?:()=>void;constructor(){image=this;}});
 root.querySelector<HTMLButtonElement>('#add-chart')!.click();
 const form=root.querySelector<HTMLFormElement>('.modal-bg form')!;
 form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
 await vi.waitFor(()=>expect(image?.onerror).toBeDefined());
 deck.w=400;deck.h=300;image!.onerror!();
 await Promise.resolve();await Promise.resolve();
 expect(deck.slides[0].els.some(e=>e.type==='chart')).toBe(false);
});
