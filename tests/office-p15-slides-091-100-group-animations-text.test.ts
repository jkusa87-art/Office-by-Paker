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
 const submit=async(v:string|string[])=>{
  const f=root.querySelector<HTMLFormElement>('form.modal')!;expect(f).toBeTruthy();
  (Array.isArray(v)?v:[v]).forEach((value,i)=>(f.elements.namedItem('f'+i) as HTMLInputElement).value=value);
  f.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));await Promise.resolve();await Promise.resolve();
 };
 return {root,elements,selectAll,menu,submit,undo:()=>key('z'),redo:()=>key('y')};
}
async function reopens(deck:Deck,els:El[],key:keyof El,value:unknown){
 deck.slides[0].els=els;
 for(const d of [await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))])expect(d.slides[0].els.map(e=>e[key])).toEqual([value,value]);
}



it('P15-091 sets duration of several timed effects without changing animation order',async()=>{
 const deck=deckOf([shape('a',{anim:'fade',animDuration:700,animOrder:1}),shape('b',{anim:'wipe',animDuration:900,animOrder:2})]);const app=await launch(deck);
 app.selectAll();app.menu('Czas trwania animacji');await app.submit('');expect(app.elements().map(e=>e.animDuration)).toEqual([700,900]);
 app.menu('Czas trwania animacji');await app.submit('1.5');expect(app.elements().map(e=>e.animDuration)).toEqual([1500,1500]);expect(app.elements().map(e=>e.anim)).toEqual(['fade','wipe']);
 await reopens(deck,app.elements(),'animDuration',1500);app.undo();expect(app.elements().map(e=>e.animDuration)).toEqual([700,900]);
});
it('P15-092 sets common wipe direction without changing duration',async()=>{
 const deck=deckOf([shape('a',{anim:'wipe',animDirection:'top',animDuration:700}),shape('b',{anim:'wipe',animDirection:'bottom',animDuration:900})]);const app=await launch(deck);
 app.selectAll();app.menu('Kierunek animacji');await app.submit('Od prawej');expect(app.elements().map(e=>e.animDirection)).toEqual(['right','right']);expect(app.elements().map(e=>e.animDuration)).toEqual([700,900]);
 await reopens(deck,app.elements(),'animDirection','right');app.undo();expect(app.elements().map(e=>e.animDirection)).toEqual(['top','bottom']);
});
function parasDeck(key:string,a:unknown,b:unknown,base:Record<string,unknown>={}){
 return deckOf([shape('a',{paras:[{runs:[{t:'A'}],...base,[key]:a},{runs:[{t:'plain A'}]}]}),shape('b',{paras:[{runs:[{t:'B'}],...base,[key]:b},{runs:[{t:'plain B'}]}]})]);
}
function runsDeck(key:string,a:unknown,b:unknown,base:Record<string,unknown>={}){
 return deckOf([shape('a',{paras:[{runs:[{t:'A',b:true,...base,[key]:a}]}]}),shape('b',{paras:[{runs:[{t:'B',i:true,...base,[key]:b}]}]})]);
}
const firstPara=(e:El)=>e.paras?.[0] as unknown as Record<string,unknown>;
const firstRun=(e:El)=>e.paras?.[0].runs[0] as unknown as Record<string,unknown>;
async function verifyNative(deck:Deck,els:El[],read:(e:El)=>Record<string,unknown>,key:string,v:unknown){
 deck.slides[0].els=els;for(const d of [await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))]) {
  const values=d.slides[0].els.map(e=>read(e)?.[key]);
  if(typeof v==='number')for(const val of values)expect(val).toBeCloseTo(v,1);else expect(values).toEqual([v,v]);
 }
}
it('P15-093 sets bullet nesting of multiple objects, preserving nonbullet paragraphs',async()=>{
 const deck=parasDeck('bulletLevel',1,2,{bullet:true});const app=await launch(deck);app.selectAll();app.menu('Poziom punktorów');await app.submit('4');
 expect(app.elements().map(e=>firstPara(e).bulletLevel)).toEqual([3,3]);expect(app.elements().map(e=>e.paras?.[1].bullet)).toEqual([undefined,undefined]);
 await verifyNative(deck,app.elements(),firstPara,'bulletLevel',3);app.undo();expect(app.elements().map(e=>firstPara(e).bulletLevel)).toEqual([1,2]);
});
it('P15-094 sets bullet glyph of several objects, without modifying ordinary paragraphs',async()=>{
 const deck=parasDeck('bulletChar','→','✓',{bullet:true});const app=await launch(deck);app.selectAll();app.menu('Znak punktora');await app.submit('★');
 expect(app.elements().map(e=>firstPara(e).bulletChar)).toEqual(['★','★']);expect(app.elements().map(e=>e.paras?.[1].bullet)).toEqual([undefined,undefined]);
 await verifyNative(deck,app.elements(),firstPara,'bulletChar','★');app.undo();expect(app.elements().map(e=>firstPara(e).bulletChar)).toEqual(['→','✓']);
});
it('P15-095 numbers several text objects with each list starting independently',async()=>{
 const deck=parasDeck('numberStart',3,5,{bullet:true,numberFormat:'arabicPeriod'});const app=await launch(deck);app.selectAll();app.menu('Numerowanie akapitów');await app.submit(['A. B. C.','']);
 expect(app.elements().map(e=>firstPara(e).numberFormat)).toEqual(['alphaUcPeriod','alphaUcPeriod']);expect(app.elements().map(e=>firstPara(e).numberStart)).toEqual([3,5]);
 await verifyNative(deck,app.elements(),firstPara,'numberFormat','alphaUcPeriod');app.undo();expect(app.elements().map(e=>firstPara(e).numberFormat)).toEqual(['arabicPeriod','arabicPeriod']);
});
it('P15-096 applies shared paragraph indentation without changing mixed other sides',async()=>{
 const deck=parasDeck('indentRight',2,5);const app=await launch(deck);app.selectAll();app.menu('Wcięcia akapitów');await app.submit(['12','','']);
 expect(app.elements().map(e=>firstPara(e).indentLeft)).toEqual([12,12]);expect(app.elements().map(e=>firstPara(e).indentRight)).toEqual([2,5]);
 await verifyNative(deck,app.elements(),firstPara,'indentLeft',12);app.undo();expect(app.elements().map(e=>firstPara(e).indentLeft)).toEqual([undefined,undefined]);
});
it('P15-097 applies capital style across multiple objects preserving underlying text',async()=>{
 const deck=runsDeck('caps','all',undefined);const app=await launch(deck);app.selectAll();app.menu('Wielkość liter');await app.submit('Kapitaliki');
 expect(app.elements().map(e=>firstRun(e).caps)).toEqual(['small','small']);expect(app.elements().map(e=>firstRun(e).t)).toEqual(['A','B']);
 await verifyNative(deck,app.elements(),firstRun,'caps','small');app.undo();expect(app.elements().map(e=>firstRun(e).caps)).toEqual(['all',undefined]);
});
it('P15-098 applies text highlighting to several selected objects retaining other marks',async()=>{
 const deck=runsDeck('highlight','#123456',undefined);const app=await launch(deck);app.selectAll();app.menu('Wyróżnienie tekstu');await app.submit('#ffff00');
 expect(app.elements().map(e=>firstRun(e).highlight)).toEqual(['#ffff00','#ffff00']);expect(firstRun(app.elements()[0]).b).toBe(true);
 await verifyNative(deck,app.elements(),firstRun,'highlight','#ffff00');app.undo();expect(app.elements().map(e=>firstRun(e).highlight)).toEqual(['#123456',undefined]);
});
it('P15-099 applies shared underline style to selected objects with one undo',async()=>{
 const deck=runsDeck('underlineStyle','wave',undefined,{u:true});const app=await launch(deck);app.selectAll();app.menu('Rodzaj podkreślenia');await app.submit('Podwójne');
 expect(app.elements().map(e=>firstRun(e).underlineStyle)).toEqual(['double','double']);expect(app.elements().map(e=>firstRun(e).u)).toEqual([true,true]);
 await verifyNative(deck,app.elements(),firstRun,'underlineStyle','double');app.undo();expect(app.elements().map(e=>firstRun(e).underlineStyle)).toEqual(['wave',undefined]);
});
it('P15-100 applies shared double strike to selected objects preserving the text',async()=>{
 const deck=runsDeck('strike',true,undefined);const app=await launch(deck);app.selectAll();app.menu('Rodzaj przekreślenia');await app.submit('Podwójne');
 expect(app.elements().map(e=>firstRun(e).strikeStyle)).toEqual(['double','double']);expect(app.elements().map(e=>firstRun(e).t)).toEqual(['A','B']);
 await verifyNative(deck,app.elements(),firstRun,'strikeStyle','double');app.undo();expect(app.elements().map(e=>firstRun(e).strike)).toEqual([true,undefined]);
});
