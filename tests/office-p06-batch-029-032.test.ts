import {it,expect,vi,afterEach} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator,ARRAY_FN} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import type {Editor} from '@tiptap/core';
import {mountWriter} from '../src/writer/writer';
import {listBookmarks} from '../src/writer/fields';
import {mountSlides} from '../src/slides/slideapp';
import {newDeck,type Deck} from '../src/slides/model';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.restoreAllMocks();vi.unstubAllGlobals();});
async function matrices(f:string,want:(number|string)[][],data:number[][]){
 const wb=newWorkbook(),sh=wb.sheets[0];
 data.forEach((row,r)=>row.forEach((v,c)=>setCell(sh,r,c,{v})));
 setCell(sh,5,0,{f});
 const check=(copy:typeof wb)=>{
  const e=new Evaluator(copy);expect(copy.sheets[0].cells['5,0']?.f).toBe(f);
  want.forEach((row,r)=>row.forEach((v,c)=>{
   const actual=e.value(0,5+r,c);
   if(typeof v==='number')expect(actual).toBeCloseTo(v,10);
   else expect(String(actual)).toBe(v);
  }));
 };
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P06-029 MDETERM evaluates a determinant with row pivoting, singular and nonsquare cases',async()=>{
 await matrices('MDETERM(A1:B2)',[[-2]],[[0,1],[2,3]]);
 await matrices('MDETERM(A1:B2)',[[0]],[[1,2],[2,4]]);
 await matrices('MDETERM(A1:B1)',[['#ARG!']],[[1,2]]);
});
it('P06-030 MINVERSE spills inverse matrices and rejects singular inputs',async()=>{
 expect(ARRAY_FN.test('MINVERSE(A1:B2)')).toBe(true);
 await matrices('MINVERSE(A1:B2)',[[1.5,-0.5],[-2,1]],[[2,1],[4,3]]);
 await matrices('MINVERSE(A1:B2)',[['#LICZBA!']],[[1,2],[2,4]]);
 await matrices('MINVERSE(A1:B1)',[['#ARG!']],[[1,2]]);
});
function setup(){
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 vi.stubGlobal('ResizeObserver',class {observe(){} disconnect(){}});
 for(const proto of [Text.prototype,Range.prototype] as any[]){
  proto.getClientRects=()=>[new DOMRect()];proto.getBoundingClientRect=()=>new DOMRect();
 }
 return document.body.appendChild(document.createElement('main'));
}
it('P06-031 stale bookmark deletion cannot remove a new bookmark with the same name',async()=>{
 const root=setup();await mountWriter(root,null);
 const ed=(root.querySelector('.doc') as HTMLElement & {editor:Editor}).editor;
 const set=(t:string)=>ed.commands.setContent('<p><span data-bm="Name">'+t+'</span></p>');
 const click=()=>root.querySelector<HTMLButtonElement>('#bm')!.click();
 const del=()=>root.querySelector<HTMLButtonElement>('.modal-bg [data-v="del:Name"]')!.click();
 set('Old');click();set('New');del();expect(listBookmarks(ed.state.doc).map(b=>b.text)).toEqual(['New']);
 click();del();expect(listBookmarks(ed.state.doc)).toEqual([]);
});
it('P06-032 duplicate near slide edge keeps group on canvas and preserves undo/redo',async()=>{
 const root=setup(),d=newDeck();
 d.slides[0].els=[{id:'a',type:'rect',x:850,y:480,w:40,h:30,grp:'g'},{id:'b',type:'rect',x:900,y:500,w:50,h:30,grp:'g'}];
 localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck:d,cur:0}));
 await mountSlides(root,null);
 const deck=(window as any).__slides.deck as Deck;
 const click=(id:string)=>root.querySelector<HTMLButtonElement>('#'+id)!.click();
 document.dispatchEvent(new KeyboardEvent('keydown',{key:'a',ctrlKey:true,cancelable:true,bubbles:true}));
 click('el-dup');
 const [a,b]=deck.slides[0].els.slice(2);
 expect([a.x,a.y,b.x,b.y]).toEqual([860,490,910,510]);
 expect(b.x+b.w).toBe(960);expect(b.y+b.h).toBe(540);
 click('undo');expect(deck.slides[0].els).toHaveLength(2);
 click('redo');expect(deck.slides[0].els).toHaveLength(4);
 expect(deck.slides[0].els[3].x).toBe(910);
});