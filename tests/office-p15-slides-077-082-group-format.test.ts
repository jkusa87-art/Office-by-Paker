import {afterEach,it,expect,vi} from 'vitest';
import {blankSlide,newDeck,type Deck,type El} from '../src/slides/model';
import {mountSlides} from '../src/slides/slideapp';
import {exportPptx,importPptx} from '../src/slides/pptx';
import {exportOdp,importOdp} from '../src/slides/odp';
const png='iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a0uUAAAAASUVORK5CYII=';
const shape=(id:string,props:Partial<El>={}):El=>({id,type:'rect',x:id==='a'?10:200,y:15,w:100,h:50,paras:[{runs:[{t:id}]}],fill:'#446688',line:'#112233',lineW:2,...props});
const deckOf=(els:El[]):Deck=>({...newDeck(),media:{img:'data:image/png;base64,'+png},slides:[{...blankSlide(),els}]});
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
async function launch(deck:Deck){
 localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const root=document.body.appendChild(document.createElement('main'));await mountSlides(root,null);
 const elements=()=>((window as any).__slides.deck.slides[0].els as El[]);
 const key=(key:string)=>document.dispatchEvent(new KeyboardEvent('keydown',{key,ctrlKey:true,cancelable:true,bubbles:true}));
 const selectAll=()=>key('a');
 const menu=(label:string)=>{
  root.querySelector<HTMLElement>('#stage .sel-el:not(.mst)')!.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true,button:2,clientX:10,clientY:10}));
  const b=Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')).find(e=>e.textContent?.includes(label));expect(b).toBeTruthy();b!.click();
 };
 const submit=async(v:string)=>{
  const f=root.querySelector<HTMLFormElement>('form.modal')!;expect(f).toBeTruthy();
  (f.elements.namedItem('f0') as HTMLInputElement).value=v;
  f.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));await Promise.resolve();await Promise.resolve();
 };
 return {root,elements,selectAll,menu,submit,undo:()=>key('z'),redo:()=>key('y')};
}
async function reopens(deck:Deck,els:El[],key:keyof El,value:unknown){
 deck.slides[0].els=els;
 for(const d of [await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))])expect(d.slides[0].els.map(e=>e[key])).toEqual([value,value]);
}

it('P15-077 sets line caps together and preserves line geometry and mixed values',async()=>{
 const deck=deckOf([shape('a',{type:'line',lineCap:'flat',paras:undefined,fill:undefined}),shape('b',{type:'arrow',lineCap:'square',paras:undefined,fill:undefined})]);
 const app=await launch(deck);app.selectAll();app.menu('Zakończenia linii');await app.submit('Bez zmian');
 expect(app.elements().map(e=>e.lineCap)).toEqual(['flat','square']);
 app.menu('Zakończenia linii');await app.submit('Okrągłe');expect(app.elements().map(e=>e.lineCap)).toEqual(['round','round']);
 expect(app.elements().map(e=>e.x)).toEqual([10,200]);await reopens(deck,app.elements(),'lineCap','round');
 app.undo();expect(app.elements().map(e=>e.lineCap)).toEqual(['flat','square']);
});
it('P15-078 sets polygon joins together without modifying line patterns',async()=>{
 const deck=deckOf([shape('a',{type:'triangle',lineJoin:'miter',dash:'dot'}),shape('b',{type:'diamond',lineJoin:'bevel',dash:'dash'})]);
 const app=await launch(deck);app.selectAll();app.menu('Połączenia narożników');await app.submit('Zaokrąglone');
 expect(app.elements().map(e=>e.lineJoin)).toEqual(['round','round']);expect(app.elements().map(e=>e.dash)).toEqual(['dot','dash']);
 await reopens(deck,app.elements(),'lineJoin','round');app.undo();expect(app.elements().map(e=>e.lineJoin)).toEqual(['miter','bevel']);
});
it('P15-079 assigns an absolute rotation to each selected object independently',async()=>{
 const deck=deckOf([shape('a',{rotation:10}),shape('b',{rotation:30})]);const app=await launch(deck);
 app.selectAll();app.menu('Obrót obiektu');await app.submit('');expect(app.elements().map(e=>e.rotation)).toEqual([10,30]);
 app.menu('Obrót obiektu');await app.submit('45');expect(app.elements().map(e=>e.rotation)).toEqual([45,45]);
 expect(app.elements().map(e=>[e.x,e.y,e.w,e.h])).toEqual([[10,15,100,50],[200,15,100,50]]);
 await reopens(deck,app.elements(),'rotation',45);app.undo();expect(app.elements().map(e=>e.rotation)).toEqual([10,30]);
});
it('P15-080 aligns text vertically in multiple shapes while retaining the text',async()=>{
 const deck=deckOf([shape('a',{anchor:'top'}),shape('b',{anchor:'bottom'})]);const app=await launch(deck);
 app.selectAll();app.menu('Wyrównanie pionowe tekstu');await app.submit('Środek');
 expect(app.elements().map(e=>e.anchor)).toEqual(['middle','middle']);expect(app.elements().map(e=>e.paras?.[0].runs[0].t)).toEqual(['a','b']);
 await reopens(deck,app.elements(),'anchor','middle');app.undo();expect(app.elements().map(e=>e.anchor)).toEqual(['top','bottom']);
});
it('P15-081 sets exact text size in multiple objects with independent run styles and one undo',async()=>{
 const deck=deckOf([shape('a',{paras:[{runs:[{t:'A',size:10,b:true}]}]}),shape('b',{paras:[{runs:[{t:'B',size:20,i:true}]}]})]);const app=await launch(deck);
 app.selectAll();app.menu('Dokładny rozmiar czcionki');await app.submit('');expect(app.elements().map(e=>e.paras?.[0].runs[0].size)).toEqual([10,20]);
 app.menu('Dokładny rozmiar czcionki');await app.submit('24');const runs=()=>app.elements().map(e=>e.paras?.[0].runs[0]);
 expect(runs().map(r=>r?.size)).toEqual([24,24]);expect(runs()[0]?.b).toBe(true);expect(runs()[1]?.i).toBe(true);
 deck.slides[0].els=app.elements();for(const d of [await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))])expect(d.slides[0].els.map(e=>e.paras?.[0].runs[0].size)).toEqual([24,24]);
 app.undo();expect(runs().map(r=>r?.size)).toEqual([10,20]);
});
it('P15-082 sets exact outline width on multiple shapes, retaining colors and independent fill',async()=>{
 const deck=deckOf([shape('a',{lineW:2}),shape('b',{lineW:5,line:'#123456'})]);const app=await launch(deck);
 app.selectAll();app.menu('Dokładna grubość obrysu');await app.submit('');expect(app.elements().map(e=>e.lineW)).toEqual([2,5]);
 app.menu('Dokładna grubość obrysu');await app.submit('6');expect(app.elements().map(e=>e.lineW)).toEqual([6,6]);
 expect(app.elements().map(e=>e.line)).toEqual(['#112233','#123456']);
 deck.slides[0].els=app.elements();
 const ppt=await importPptx(await exportPptx(deck)),odp=await importOdp(await exportOdp(deck));
 expect(ppt.slides[0].els.map(e=>e.lineW)).toEqual([6,6]);
 // ODP serializes widths to 0.001 cm; the maximum nearest-unit error is 0.01418 pt.
 for(const e of odp.slides[0].els)expect(Math.abs(e.lineW!-6)).toBeLessThanOrEqual(.01418);
 for(const d of [ppt,odp]){expect(d.slides[0].els.map(e=>e.line)).toEqual(['#112233','#123456']);expect(d.slides[0].els.map(e=>e.fill)).toEqual(['#446688','#446688']);}
 app.undo();expect(app.elements().map(e=>e.lineW)).toEqual([2,5]);
});
