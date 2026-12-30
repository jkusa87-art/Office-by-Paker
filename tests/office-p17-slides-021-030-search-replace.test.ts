import { afterEach, describe, expect, it, vi } from 'vitest';
import { blankSlide,newDeck,NUM_FIELD,type Deck,type El,type Run } from '../src/slides/model';
import { findSlideMatches,replaceSlideMatches,REPLACE_SLIDE_LIMIT } from '../src/slides/search';
import { mountSlides } from '../src/slides/slideapp';
const text=(id:string,runs:Run[]):El=>({id,type:'text',x:10,y:15,w:160,h:70,paras:[{runs,align:'center',bullet:true}]});
const table=(id:string,cells:string[][]):El=>({id,type:'table',x:10,y:100,w:400,h:100,cells,colW:[.4,.6]});
const chart:El={id:'chart',type:'chart',x:30,y:30,w:220,h:150,ch:{type:'column',title:'Plan kwartalny',cats:['Plan A','Koszt'],series:[{name:'Plan B',vals:[10,20]}]}};
function make():Deck{
 const d=newDeck();
 d.slides=[
  {...blankSlide(),name:'Plan pierwszy',notes:'plan koszt plan',els:[text('rich',[{t:'plan ',b:true,color:'#123456',href:'https://example.com'},{t:'pl',i:true,href:'https://example.com'},{t:'an koniec',u:true,href:'https://example.com'}]),table('tab',[['plan plan','obok'],['inny','PLAN']])]},
  {...blankSlide(),name:'plan',notes:'Plan ukryty',hidden:true,els:[text('other',[{t:'plan',size:28}]),{...chart,ch:{...chart.ch!,cats:[...chart.ch!.cats],series:chart.ch!.series.map(x=>({...x,vals:[...x.vals]}))}}, {...text('meta',[{t:'Zwykły tekst'}]),name:'Plan obiektu',alt:'Opis PLAN'}]}];
 d.master={...blankSlide(),els:[text('master',[{t:'Plan wzorcowy'}]),table('master-table',[['plan','inne']])]};
 return d;
}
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
 const key=(key:string)=>document.dispatchEvent(new KeyboardEvent('keydown',{key,ctrlKey:true,bubbles:true,cancelable:true}));
 const resultOptions=()=>[...root.querySelector<HTMLSelectElement>('form.modal select')!.options].map(o=>o.value);
 const open=async(q:string,scope:string,replace?:string,all=false,whole=false)=>{
   key(replace===undefined?'f':'h');
   const values=[q,scope,'Nie rozróżniaj',whole?'Całe słowa':'Dowolny fragment'];
   if(replace!==undefined)values.push(replace,all?'Zamień wszystkie wystąpienia':'Zamień jedno wystąpienie');
   await submit(values);
 };
 return {root,live,submit,key,resultOptions,open};
}
const paragraph=(d:Deck,slide=0,el=0)=>d.slides[slide].els[el].paras![0];
const paragraphText=(d:Deck,slide=0,el=0)=>paragraph(d,slide,el).runs.map(r=>r.t).join('');
describe('P17-021–030: search every occurrence and non-destructive replacement',()=>{
 it('P17-021 returns every occurrence with exact positions, including one crossing formatting runs, and highlights the selected one',async()=>{
   const d=make(),hits=findSlideMatches(d,'plan','text').hits;
   expect(hits.map(h=>h.offset)).toEqual([0,5,0]);
   const a=await launch(d);await a.open('plan','Tekst obiektów');
   const options=a.resultOptions();expect(options).toHaveLength(3);await a.submit([options[1]]);
   const marks=[...a.root.querySelectorAll<HTMLElement>('#stage [data-id=rich] [data-slide-search-text]')];
   expect(marks.map(m=>m.textContent)).toEqual(['pl','an']);
   expect(a.root.querySelector('#stage [data-id=rich][data-slide-search-hit]')).toBeTruthy();
   expect(JSON.stringify(a.live().deck)).toBe(JSON.stringify(d));
 });
 it('P17-022 whole-word search handles Unicode letters/marks/connectors while literal substring mode remains available',()=>{
   const d=make();d.slides[0].els[0].paras=[{runs:[{t:'łódź ŁÓDŹ-łódź łódźka X_łódź ŁÓDŹ\u0301 (łódź) [1]'}]}];
   const loose=findSlideMatches(d,'łódź','text'),whole=findSlideMatches(d,'łódź','text',false,200,true);
   expect(loose.hits).toHaveLength(7);expect(whole.hits).toHaveLength(4);
   expect(findSlideMatches(d,'[1]','text',false,200,true).hits).toHaveLength(1);
 });
 it('P17-023 locates master fields and table cells and enters actual master mode without cloning or deleting the master',async()=>{
   const d=make();expect(findSlideMatches(d,'plan','master').hits.map(h=>h.kind)).toEqual(['text','table']);
   const a=await launch(d),before=JSON.stringify(a.live().deck);
   await a.open('plan','Slajd wzorcowy');const options=a.resultOptions();expect(options[0]).toContain('Slajd wzorcowy');
   await a.submit([options[0]]);
   expect(a.root.querySelector<HTMLElement>('#masterbar')?.hidden).toBe(false);
   expect(a.root.querySelector('#stage [data-id=master][data-slide-search-hit]')).toBeTruthy();
   expect(JSON.stringify(a.live().deck)).toBe(before);
 });
 it('P17-024 searches object names and alternative descriptions separately from visible text',()=>{
   const hits=findSlideMatches(make(),'plan','metadata').hits;
   expect(hits.map(h=>[h.element?.id,h.field])).toEqual([['meta','objectName'],['meta','alt']]);
   expect(findSlideMatches(make(),'Opis','text').hits).toHaveLength(0);
   expect(findSlideMatches(make(),'plan','metadata',false,200,false,true).hits).toHaveLength(0);
 });
 it('P17-025 finds actual chart titles, categories and series without scanning chart numeric data or guessing its label',()=>{
   const hits=findSlideMatches(make(),'plan','chart').hits;
   expect(hits.map(h=>[h.element?.id,h.field,h.fieldIndex])).toEqual([['chart','title',undefined],['chart','category',0],['chart','series',0]]);
   expect(findSlideMatches(make(),'10','chart').hits).toHaveLength(0);
 });
 it('P17-026 replaces selected rich-text match across runs while keeping original formatting and compatible link, and supports undo',async()=>{
   const a=await launch();const original=JSON.stringify(a.live().deck);
   await a.open('plan','Tekst obiektów','XYZ');
   const options=a.resultOptions();await a.submit([options[1]]);
   const d=a.live().deck as Deck;expect(paragraphText(d)).toBe('plan XYZ koniec');
   expect(paragraph(d).align).toBe('center');expect(paragraph(d).bullet).toBe(true);
   const runs=paragraph(d).runs;expect(runs[0]).toMatchObject({t:'plan ',b:true,color:'#123456',href:'https://example.com'});
   expect(runs.find(r=>r.t==='XYZ')).toMatchObject({i:true,href:'https://example.com'});
   expect(runs.at(-1)).toMatchObject({t:' koniec',u:true,href:'https://example.com'});
   a.key('z');expect(JSON.stringify(a.live().deck)).toBe(original);
   const mixed=make();mixed.slides[0].els[0].paras![0].runs[2].href='https://other.example/';
   const hit=findSlideMatches(mixed,'plan','text').hits[1];expect(replaceSlideMatches(mixed,[hit],'mix')).toBe(1);
   expect(paragraph(mixed).runs.find(r=>r.t==='mix')?.href).toBeUndefined();
 });
 it('P17-027 bulk rich replacement is one undo transaction, protects number fields, and never applies a stale or truncated partial set',async()=>{
   const a=await launch();const initial=JSON.stringify(a.live().deck);
   await a.open('plan','Tekst obiektów','wynik',true);await a.submit([]);
   expect(paragraphText(a.live().deck)).toBe('wynik wynik koniec');expect(paragraphText(a.live().deck,1)).toBe('wynik');
   expect(a.live().deck.master.els[0].paras[0].runs[0].t).toBe('Plan wzorcowy');
   a.key('z');expect(JSON.stringify(a.live().deck)).toBe(initial);
   const d=make(),hits=findSlideMatches(d,'plan','text').hits,backup=JSON.stringify(d);
   expect(replaceSlideMatches(d,[hits[0],{...hits[1],offset:3}], 'Z')).toBeNull();expect(JSON.stringify(d)).toBe(backup);
   d.slides[0].els[0].paras=[{runs:[{t:NUM_FIELD+' plan'}]}];
   expect(findSlideMatches(d,'#','text').hits).toHaveLength(0);
   expect(replaceSlideMatches(d,findSlideMatches(d,'plan','text').hits,NUM_FIELD)).toBeNull();
   d.slides[0].els[0].paras=[{runs:[{t:'x '.repeat(REPLACE_SLIDE_LIMIT+1)}]}];
   expect(findSlideMatches(d,'x','text',false,REPLACE_SLIDE_LIMIT).truncated).toBe(true);
 });
 it('P17-028 replaces multiple occurrences in exact table cells without touching neighboring text or column widths',()=>{
   const d=make(),els=d.slides[0].els,cols=els[1].colW;
   const hits=findSlideMatches(d,'plan','table').hits;expect(hits).toHaveLength(3);
   expect(replaceSlideMatches(d,hits,'bilans')).toBe(3);
   expect(els[1].cells).toEqual([['bilans bilans','obok'],['inny','bilans']]);expect(els[1].colW).toEqual(cols);
   expect(paragraphText(d)).toBe('plan plan koniec');
 });
 it('P17-029 replaces separate speaker-note matches, including hidden slides, with plain text and no other document edits',()=>{
   const d=make(),hits=findSlideMatches(d,'plan','notes').hits;expect(hits).toHaveLength(3);
   expect(replaceSlideMatches(d,hits,'')).toBe(3);
   expect(d.slides.map(s=>s.notes)).toEqual([' koszt ',' ukryty']);expect(d.slides[1].hidden).toBe(true);
   expect(d.slides[0].name).toBe('Plan pierwszy');
 });
 it('P17-030 replaces names of exact visible and hidden slides, removes an entirely empty name, and keeps chart metadata read-only',()=>{
   const d=make(),hits=findSlideMatches(d,'plan','name').hits;expect(hits).toHaveLength(2);
   expect(replaceSlideMatches(d,hits,'')).toBe(2);expect(d.slides[0].name).toBe(' pierwszy');expect(d.slides[1].name).toBeUndefined();
   expect(d.slides[1].hidden).toBe(true);
   const before=JSON.stringify(d);expect(replaceSlideMatches(d,findSlideMatches(d,'Plan','chart').hits,'Z')).toBeNull();
   expect(JSON.stringify(d)).toBe(before);
 });
});
