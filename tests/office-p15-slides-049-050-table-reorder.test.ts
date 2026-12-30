import {afterEach,expect,it,vi} from 'vitest';
import {blankSlide,newDeck,tableReorder,type Deck,type El} from '../src/slides/model';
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
  (f.elements.namedItem('f0') as HTMLInputElement).value=from;(f.elements.namedItem('f1') as HTMLInputElement).value=to;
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
