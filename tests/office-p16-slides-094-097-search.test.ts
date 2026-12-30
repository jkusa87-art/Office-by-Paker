import { afterEach, describe, expect, it, vi } from 'vitest';
import { blankSlide,newDeck,type Deck,type El,type Slide } from '../src/slides/model';
import { mountSlides,findSlideMatches } from '../src/slides/slideapp';
const text=(id:string,...runs:string[]):El=>({id,type:'text',x:10,y:15,w:100,h:50,paras:[{runs:runs.map((t,i)=>({t,b:i%2===0}))}]});
const table=(id:string,cells:string[][]):El=>({id,type:'table',x:10,y:100,w:400,h:100,cells});
const make=():Deck=>({...newDeck(),slides:[
 {...blankSlide(),name:'Początek',els:[text('a','Inny slajd')]},
 {...blankSlide(),name:'Raport Paker',hidden:true,section:{id:'s',name:'Sekcja'},notes:'Notatki: ŁÓDŹ PAKER i reszta.',els:[text('b','Łódź Pa','ker [1]'),table('t',[['Łódź','Pa'],['Paker','ŁÓDŹ PAKER']])]},
 {...blankSlide(),name:'Paker',els:[text('c','Paker')]}
]});
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.restoreAllMocks();vi.unstubAllGlobals();});
async function launch(deck=make()){
 localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck,cur:0}));
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const root=document.body.appendChild(document.createElement('main'));await mountSlides(root,null);
 const live=()=>((window as any).__slides);
 const tick=async()=>{await Promise.resolve();await Promise.resolve();await Promise.resolve();};
 const submit=async(values:string[])=>{
   const f=root.querySelector<HTMLFormElement>('form.modal')!;expect(f).toBeTruthy();
   values.forEach((v,i)=>{(f.elements.namedItem('f'+i) as HTMLInputElement|HTMLSelectElement).value=v;});
   f.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));await tick();
 };
 const query=async(q:string,scope:string)=>{
   document.dispatchEvent(new KeyboardEvent('keydown',{key:'f',ctrlKey:true,bubbles:true,cancelable:true}));
   await submit([q,scope,'Nie rozróżniaj']);
   const select=root.querySelector<HTMLSelectElement>('form.modal select')!;
   expect(select).toBeTruthy();return [...select.options].map(o=>o.value);
 };
 const choose=async(option:string)=>submit([option]);
 return {root,live,query,choose,tick};
}
describe('P16-094–097 search across presentation editor',()=>{
 it('P16-094 searches literal phrases across formatting runs, opens the correct object and preserves the document',async()=>{
   const d=make(),result=findSlideMatches(d,'łÓDŹ paker [1]','text');
   expect(result.hits).toHaveLength(1);expect(result.hits[0].element?.id).toBe('b');
   expect(findSlideMatches(d,'ŁÓDŹ PAKER [1]','text',true).hits).toHaveLength(0);
   expect(findSlideMatches(d,'[1]','text').hits).toHaveLength(1);
   const a=await launch(d),before=JSON.stringify(a.live().deck),options=await a.query('łódź paker [1]','Tekst obiektów');
   expect(options).toHaveLength(1);await a.choose(options[0]);expect(a.live().cur).toBe(1);
   expect(a.root.querySelector('#stage [data-id=b]')?.getAttribute('data-slide-search-hit')).toBe('true');
   expect(document.activeElement).toBe(a.root.querySelector('#stage'));expect(JSON.stringify(a.live().deck)).toBe(before);
 });
 it('P16-095 finds an exact cell rather than joining neighboring cells and highlights its coordinates',async()=>{
   const d=make(),result=findSlideMatches(d,'Łódź Paker','table');
   expect(result.hits).toHaveLength(1);expect(result.hits[0]).toMatchObject({kind:'table',row:1,col:1});
   expect(findSlideMatches(d,'Łódź Pa','table').hits).toHaveLength(1); // only the single complete cell
   const a=await launch(d),options=await a.query('Łódź Paker','Komórki tabel');
   expect(options[0]).toContain('wiersz 2, kolumna 2');await a.choose(options[0]);
   expect(a.live().cur).toBe(1);
   expect(a.root.querySelector('td[data-r="1"][data-c="1"][data-slide-search-hit]')?.textContent).toBe('ŁÓDŹ PAKER');
 });
 it('P16-096 finds speaker notes and selects exactly the matching text in the notes editor',async()=>{
   const a=await launch(),options=await a.query('łódź paker','Notatki prelegenta');
   expect(options).toHaveLength(1);await a.choose(options[0]);expect(a.live().cur).toBe(1);
   const notes=a.root.querySelector<HTMLTextAreaElement>('#notes')!;
   expect(notes.value.slice(notes.selectionStart,notes.selectionEnd)).toBe('ŁÓDŹ PAKER');expect(document.activeElement).toBe(notes);
 });
 it('P16-097 locates slide names including hidden slides, reveals the collapsed section, and bounds result count',async()=>{
   const d=make();expect(findSlideMatches(d,'Paker','name').hits).toHaveLength(2);
   expect(findSlideMatches(d,'Paker','name',false,1)).toMatchObject({truncated:true,hits:[{slide:d.slides[1]}]});
   const a=await launch(d);
   const fold=a.root.querySelector<HTMLButtonElement>('[data-sec="s"] [data-a="fold"]')!;
   expect(fold).toBeTruthy();fold.click();expect(a.root.querySelector('.thumb[data-i="1"]')).toBeNull();
   const options=await a.query('Paker','Nazwy slajdów');expect(options).toHaveLength(2);
   await a.choose(options[0]);expect(a.live().cur).toBe(1);expect(a.live().deck.slides[1].hidden).toBe(true);
   expect(a.root.querySelector('.thumb.cur[data-i="1"]')).toBeTruthy();
 });
});
