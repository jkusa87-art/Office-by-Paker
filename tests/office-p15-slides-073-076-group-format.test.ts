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
it('P15-073 applies image opacity to the complete selection with one undo',async()=>{
 const deck=deckOf([shape('a',{type:'image',img:'img',paras:undefined,opacity:.2}),shape('b',{type:'image',img:'img',paras:undefined,opacity:.8})]);
 const app=await launch(deck);app.selectAll();app.menu('Krycie obrazu');await app.submit('');
 expect(app.elements().map(e=>e.opacity)).toEqual([.2,.8]);
 app.menu('Krycie obrazu');await app.submit('50');expect(app.elements().map(e=>e.opacity)).toEqual([.5,.5]);
 await reopens(deck,app.elements(),'opacity',.5);
 app.undo();expect(app.elements().map(e=>e.opacity)).toEqual([.2,.8]);app.redo();expect(app.elements().map(e=>e.opacity)).toEqual([.5,.5]);
});
it('P15-074 applies fill opacity to multiple filled shapes independently of outlines and text',async()=>{
 const deck=deckOf([shape('a',{type:'triangle',lineOpacity:.6}),shape('b',{type:'diamond',fillOpacity:.9})]);const app=await launch(deck);
 app.selectAll();app.menu('Krycie wypełnienia');await app.submit('25');
 expect(app.elements().map(e=>e.fillOpacity)).toEqual([.25,.25]);expect(app.elements().map(e=>e.lineOpacity)).toEqual([.6,undefined]);
 await reopens(deck,app.elements(),'fillOpacity',.25);app.undo();expect(app.elements().map(e=>e.fillOpacity)).toEqual([undefined,.9]);
});
it('P15-075 applies outline opacity across a line and a shape without changing fill',async()=>{
 const deck=deckOf([shape('a',{type:'line',paras:undefined,fill:undefined,lineOpacity:.8}),shape('b',{type:'rect',fillOpacity:.4})]);const app=await launch(deck);
 app.selectAll();app.menu('Krycie obrysu');await app.submit('35');
 expect(app.elements().map(e=>e.lineOpacity)).toEqual([.35,.35]);expect(app.elements()[1].fillOpacity).toBe(.4);
 await reopens(deck,app.elements(),'lineOpacity',.35);app.undo();expect(app.elements().map(e=>e.lineOpacity)).toEqual([.8,undefined]);
});
it('P15-076 edits multiple outline patterns with explicit no-change for mixed selection and one undo',async()=>{
 const deck=deckOf([shape('a',{type:'triangle',dash:'dash',lineW:4}),shape('b',{type:'diamond',dash:'dot',line:'#abcdef'})]);const app=await launch(deck);
 app.selectAll();app.menu('Rodzaj obrysu');await app.submit('Bez zmian');expect(app.elements().map(e=>e.dash)).toEqual(['dash','dot']);
 app.menu('Rodzaj obrysu');await app.submit('Kropkowany');
 expect(app.elements().map(e=>e.dash)).toEqual(['dot','dot']);expect(app.elements()[0].lineW).toBe(4);expect(app.elements()[1].line).toBe('#abcdef');
 await reopens(deck,app.elements(),'dash','dot');app.undo();expect(app.elements().map(e=>e.dash)).toEqual(['dash','dot']);
});
