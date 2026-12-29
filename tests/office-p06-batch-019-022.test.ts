import {it,expect,vi,afterEach} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator,ARRAY_FN} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import type {Editor} from '@tiptap/core';
import {mountWriter} from '../src/writer/writer';
import {mountSlides} from '../src/slides/slideapp';
import {newDeck,blankSlide,type Deck} from '../src/slides/model';
import {exportPptx,importPptx} from '../src/slides/pptx';
import {exportOdp,importOdp} from '../src/slides/odp';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.restoreAllMocks();vi.unstubAllGlobals();});
async function verify(f:string,want:(number|string)[][]){
 const wb=newWorkbook(),sh=wb.sheets[0];
 setCell(sh,0,0,{v:1});setCell(sh,0,1,{f:'1/0'});setCell(sh,1,1,{v:4});
 setCell(sh,5,0,{f});
 expect(ARRAY_FN.test(f)).toBe(true);
 const check=(copy:typeof wb)=>{
  const e=new Evaluator(copy);
  expect(copy.sheets[0].cells['5,0']?.f).toBe(f);
  expect(want.map((row,r)=>row.map((_,c)=>{
    const v=e.value(0,5+r,c);
    return typeof v==='number'?v:String(v);
  }))).toEqual(want);
 };
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P06-019 TOCOL supports scan order, blanks and error filtering',async()=>{
 await verify('TOCOL(A1:B2)',[[1],['#DZIEL/0!'],[0],[4]]);
 await verify('TOCOL(A1:B2,3)',[[1],[4]]);
 await verify('TOCOL(A1:B2,2,TRUE)',[[1],[0],[4]]);
 await verify('TOCOL(A1:B2,4)',[['#ARG!']]);
});
it('P06-020 TOROW supports scan order and optional filtering in a row',async()=>{
 await verify('TOROW(A1:B2,,TRUE)',[[1,0,'#DZIEL/0!',4]]);
 await verify('TOROW(A1:B2,1)',[[1,'#DZIEL/0!',4]]);
 await verify('TOROW(A1:B2,3)',[[1,4]]);
});
function setupDom(){
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 vi.stubGlobal('ResizeObserver',class {observe(){} disconnect(){}});
 for(const proto of [Text.prototype,Range.prototype] as any[]){
  proto.getClientRects=()=>[new DOMRect()];proto.getBoundingClientRect=()=>new DOMRect();
 }
 return document.body.appendChild(document.createElement('main'));
}
it('P06-021 stale caption modal never inserts into an edited document; a fresh selection works',async()=>{
 const root=setupDom();await mountWriter(root,null);
 const ed=(root.querySelector('.doc') as HTMLElement & {editor:Editor}).editor;
 ed.commands.setContent('<p>Before</p>');
 root.querySelector<HTMLButtonElement>('#cap')!.click();
 ed.commands.setContent('<p>After</p>');
 root.querySelector<HTMLButtonElement>('.modal-bg [data-v="Rysunek"]')!.click();
 expect(ed.state.doc.textContent).toBe('After');
 root.querySelector<HTMLButtonElement>('#cap')!.click();
 root.querySelector<HTMLButtonElement>('.modal-bg [data-v="Rysunek"]')!.click();
 expect(ed.getText()).toContain('Rysunek 1');
});
it('P06-022 text inserted on a small slide scales typography together with geometry and survives both file formats',async()=>{
 const root=setupDom(),deck=newDeck();deck.w=180;deck.h=90;deck.slides=[blankSlide()];
 localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck}));
 await mountSlides(root,null);
 const current=(window as unknown as {__slides:{deck:Deck}}).__slides.deck;
 root.querySelector<HTMLButtonElement>('#add-text')!.click();
 const el=current.slides[0].els[0];
 expect(el.w).toBe(180);expect(el.h).toBe(40);
 expect(el.paras?.[0].runs[0].size).toBe(14);
 for(const [save,open] of [[exportPptx,importPptx],[exportOdp,importOdp]] as const){
  const copy=await open(await save(current));
  expect(copy.slides[0].els[0].paras?.[0].runs[0].size).toBeCloseTo(14,1);
 }
});
