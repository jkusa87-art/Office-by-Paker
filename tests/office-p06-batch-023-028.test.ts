import {it,expect,vi,afterEach} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator,ARRAY_FN} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import type {Editor} from '@tiptap/core';
import {mountWriter} from '../src/writer/writer';
import {slideLayoutUnits,distributeSlideElements,type El} from '../src/slides/model';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.restoreAllMocks();vi.unstubAllGlobals();});
async function writer(){
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 vi.stubGlobal('ResizeObserver',class {observe(){} disconnect(){}});
 for(const proto of [Text.prototype,Range.prototype] as any[]){
  proto.getClientRects=()=>[new DOMRect()];proto.getBoundingClientRect=()=>new DOMRect();
 }
 const root=document.body.appendChild(document.createElement('main'));await mountWriter(root,null);
 const ed=(root.querySelector('.doc') as HTMLElement & {editor:Editor}).editor;
 ed.commands.setContent('<p>Before</p>');
 return {root,ed};
}
async function submit(root:HTMLElement,value:string){
 const form=root.querySelector<HTMLFormElement>('.modal-bg form')!;
 (form.elements.namedItem('f0') as HTMLInputElement).value=value;
 form.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
 await Promise.resolve();
}
function nodes(ed:Editor,type:string){
 const out:any[]=[];ed.state.doc.descendants(n=>{if(n.type.name===type)out.push(n.attrs)});return out;
}
it('P06-023 stale footnote and endnote dialogs cannot insert into a newer document',async()=>{
 const {root,ed}=await writer();
 for(const id of ['fn','en']){
  root.querySelector<HTMLButtonElement>('#'+id)!.click();
  ed.commands.setContent('<p>New '+id+'</p>');
  await submit(root,'old note');expect(nodes(ed,'footnote')).toEqual([]);
  root.querySelector<HTMLButtonElement>('#'+id)!.click();await submit(root,'fresh note');
  expect(nodes(ed,'footnote')).toHaveLength(1);
  ed.commands.setContent('<p>Before</p>');
 }
});
it('P06-024 stale mail merge field dialog never inserts into a newer document',async()=>{
 const {root,ed}=await writer();
 root.querySelector<HTMLButtonElement>('#mm-field')!.click();
 ed.commands.setContent('<p>New document</p>');
 await submit(root,'Old field');expect(nodes(ed,'mergeField')).toEqual([]);
 root.querySelector<HTMLButtonElement>('#mm-field')!.click();
 await submit(root,'Customer');expect(nodes(ed,'mergeField')).toMatchObject([{name:'Customer'}]);
});
it('P06-025 stale comment edit cannot overwrite a newer comment with the same id',async()=>{
 const {root,ed}=await writer();
 const set=(t:string)=>ed.commands.setContent('<p><span data-comment-id="c1" data-comment="'+t+'" data-author="A">Text</span></p>');
 const comments=()=>{const out:string[]=[];ed.state.doc.descendants(n=>{for(const m of n.marks)if(m.type.name==='comment')out.push(m.attrs.text)});return out;};
 set('Old');
 root.querySelector<HTMLButtonElement>('#cmtpanel')!.click();
 root.querySelector<HTMLButtonElement>('#cmtlist [data-a="edit"]')!.click();
 set('Newer');await submit(root,'Stale');expect(comments()).toEqual(['Newer']);
 root.querySelector<HTMLButtonElement>('#cmtlist [data-a="edit"]')!.click();
 await submit(root,'Fresh');expect(comments()).toEqual(['Fresh']);
});
async function verify(f:string,want:(number|string)[][],setup?:(wb:ReturnType<typeof newWorkbook>)=>void){
 const wb=newWorkbook();setup?.(wb);setCell(wb.sheets[0],5,0,{f});
 expect(ARRAY_FN.test(f)).toBe(true);
 const check=(copy:typeof wb)=>{
  const e=new Evaluator(copy);expect(copy.sheets[0].cells['5,0']?.f).toBe(f);
  expect(want.map((row,r)=>row.map((_,c)=>{const v=e.value(0,5+r,c);return typeof v==='number'?v:String(v)}))).toEqual(want);
 };
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P06-026 MUNIT creates a bounded identity matrix and survives both spreadsheet formats',async()=>{
 await verify('MUNIT(3)',[[1,0,0],[0,1,0],[0,0,1]]);
 await verify('MUNIT(0)',[['#ARG!']]);await verify('MUNIT(2000)',[['#LICZBA!']]);
});
it('P06-027 MMULT multiplies rectangular matrices and rejects nonnumeric input',async()=>{
 const setup=(wb:ReturnType<typeof newWorkbook>)=>{
  [[1,2],[3,4]].forEach((row,r)=>row.forEach((v,c)=>setCell(wb.sheets[0],r,c,{v})));
  [[5,6,7],[8,9,10]].forEach((row,r)=>row.forEach((v,c)=>setCell(wb.sheets[0],r,c+3,{v})));
 };
 await verify('MMULT(A1:B2,D1:F2)',[[21,24,27],[47,54,61]],setup);
 await verify('MMULT(A1:B2,D1:F1)',[['#ARG!']],setup);
 await verify('MMULT(A1:B2,D1:F2)',[['#ARG!']],wb=>{setup(wb);setCell(wb.sheets[0],0,0,{v:'x'})});
});
it('P06-028 distribution preserves fractional outer anchors and equal gaps',()=>{
 const make=(id:string,x:number):El=>({id,type:'rect',x,y:0,w:10,h:10});
 const a=make('a',0.25),b=make('b',14),c=make('c',40.75);
 distributeSlideElements(slideLayoutUnits([a,b,c]),'h');
 expect(a.x).toBe(0.25);expect(c.x).toBe(40.75);expect(b.x).toBeCloseTo(20.5,10);
 distributeSlideElements(slideLayoutUnits([a,b,c]),'h');expect(b.x).toBeCloseTo(20.5,10);
});