import {afterEach,expect,it,vi} from 'vitest';
import {blankSlide,newDeck,tableReorder,tableTrackChange,type Deck,type El} from '../src/slides/model';
import {mountSlides} from '../src/slides/slideapp';
import {exportPptx,importPptx} from '../src/slides/pptx';
import {exportOdp,importOdp} from '../src/slides/odp';
const fixture=():Deck=>({...newDeck(),slides:[{...blankSlide(),els:[{id:'tab',type:'table',x:10,y:15,w:200,h:100,hdr:true,cells:[['A','B'],['1','2'],['3','4']],rowH:[0.2,0.3,0.5],colW:[0.25,0.75]} as El]}]});
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
async function launch(){
 localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck:fixture(),cur:0}));
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const root=document.body.appendChild(document.createElement('main'));await mountSlides(root,null);
 const live=()=>((window as any).__slides.deck as Deck),el=()=>live().slides[0].els[0];
 async function move(label:string,from:string,to:string){
  root.querySelector<HTMLElement>('#stage .sel-el:not(.mst)')!.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:10,clientY:10}));
  const btn=Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')).find(e=>e.textContent?.includes(label));expect(btn).toBeTruthy();btn!.click();
  const f=root.querySelector<HTMLFormElement>('form.modal')!;expect(f).toBeTruthy();
  (f.elements.namedItem('f0') as HTMLInputElement).value=from;const second=f.elements.namedItem('f1') as HTMLInputElement|null;if(second)second.value=to;
  f.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));await Promise.resolve();await Promise.resolve();
 }
 return {live,el,move,undo:()=>root.querySelector<HTMLButtonElement>('#undo')!.click(),redo:()=>root.querySelector<HTMLButtonElement>('#redo')!.click()};
}
async function cross(deck:Deck){return [await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))];}
it('P15-049 reorders body table rows with heights, native roundtrip and undo/redo while keeping the header',async()=>{
 const app=await launch(),initial=structuredClone(app.el().cells);
 expect(tableReorder(app.el(),'row',0,2)).toBeUndefined();
 expect(tableReorder(app.el(),'row',1,99)).toBeUndefined();
 await app.move('Przenieś wiersz tabeli','3','2');
 expect(app.el().cells).toEqual([['A','B'],['3','4'],['1','2']]);
 expect(app.el().rowH![1]).toBeCloseTo(0.5);
 for(const d of await cross(app.live())){const t=d.slides[0].els[0];expect(t.cells).toEqual(app.el().cells);expect(t.rowH![1]).toBeCloseTo(0.5,2);}
 app.undo();expect(app.el().cells).toEqual(initial);app.redo();expect(app.el().cells![1]).toEqual(['3','4']);
});
it('P15-050 reorders complete table columns with widths, native roundtrip and undo/redo',async()=>{
 const app=await launch(),initial=structuredClone(app.el().cells);
 expect(tableReorder(app.el(),'col',-1,1)).toBeUndefined();
 await app.move('Przenieś kolumnę tabeli','1','2');
 expect(app.el().cells).toEqual([['B','A'],['2','1'],['4','3']]);expect(app.el().colW![0]).toBeCloseTo(0.75);
 for(const d of await cross(app.live())){const t=d.slides[0].els[0];expect(t.cells).toEqual(app.el().cells);expect(t.colW![0]).toBeCloseTo(0.75,2);}
 app.undo();expect(app.el().cells).toEqual(initial);app.redo();expect(app.el().cells![0]).toEqual(['B','A']);
});

it('P15-051 sets one row height while preserving other absolute heights, native formats and undo',async()=>{
 const app=await launch(),original=structuredClone(app.el());
 expect(tableTrackChange(app.el(),'row',1,{size:0})).toBeUndefined();
 expect(tableTrackChange(app.el(),'row',99,{size:10})).toBeUndefined();
 await app.move('Wysokość wiersza tabeli','2','45');
 expect(app.el().h).toBeCloseTo(115);expect(app.el().rowH![1]*app.el().h).toBeCloseTo(45);
 expect(app.el().rowH![0]*app.el().h).toBeCloseTo(20);expect(app.el().rowH![2]*app.el().h).toBeCloseTo(50);
 expect(app.el().cells).toEqual(original.cells);
 for(const d of await cross(app.live())){const e=d.slides[0].els[0];expect(e.rowH![1]*e.h).toBeCloseTo(45,0);}
 app.undo();expect(app.el().h).toBeCloseTo(100);app.redo();expect(app.el().h).toBeCloseTo(115);
});
it('P15-052 sets one column width without shrinking another, native formats and undo',async()=>{
 const app=await launch();expect(tableTrackChange(app.el(),'col',0,{size:Infinity})).toBeUndefined();
 await app.move('Szerokość kolumny tabeli','1','80');
 expect(app.el().w).toBeCloseTo(230);expect(app.el().colW![0]*app.el().w).toBeCloseTo(80);expect(app.el().colW![1]*app.el().w).toBeCloseTo(150);
 for(const d of await cross(app.live())){const e=d.slides[0].els[0];expect(e.colW![0]*e.w).toBeCloseTo(80,0);}
 app.undo();expect(app.el().w).toBeCloseTo(200);app.redo();expect(app.el().w).toBeCloseTo(230);
});
it('P15-053 duplicates a body row including its height, with a single undo and no duplicated header',async()=>{
 const app=await launch(),original=structuredClone(app.el());
 expect(tableTrackChange(app.el(),'row',0,{duplicate:true})).toBeUndefined();
 await app.move('Powiel wiersz tabeli','2','');
 expect(app.el().cells).toEqual([['A','B'],['1','2'],['1','2'],['3','4']]);expect(app.el().h).toBeCloseTo(130);
 expect(app.el().cells![1]).not.toBe(app.el().cells![2]);expect(app.el().rowH![2]*app.el().h).toBeCloseTo(30);
 for(const d of await cross(app.live())){const e=d.slides[0].els[0];expect(e.cells).toEqual(app.el().cells);expect(e.rowH![2]*e.h).toBeCloseTo(30,0);}
 app.undo();expect(app.el().cells).toEqual(original.cells);app.redo();expect(app.el().cells!.length).toBe(4);
});
it('P15-054 duplicates a column including header text and physical width, native formats and undo',async()=>{
 const app=await launch(),original=structuredClone(app.el());
 await app.move('Powiel kolumnę tabeli','1','');
 expect(app.el().cells).toEqual([['A','A','B'],['1','1','2'],['3','3','4']]);expect(app.el().w).toBeCloseTo(250);expect(app.el().colW![1]*app.el().w).toBeCloseTo(50);
 for(const d of await cross(app.live())){const e=d.slides[0].els[0];expect(e.cells).toEqual(app.el().cells);expect(e.colW![1]*e.w).toBeCloseTo(50,0);}
 app.undo();expect(app.el().cells).toEqual(original.cells);app.redo();expect(app.el().cells![0].length).toBe(3);
});
