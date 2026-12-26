import {afterEach,expect,it,vi} from 'vitest';
import JSZip from 'jszip';
import {readAreas} from '../src/sheets/printAreas';
import {newSheet} from '../src/sheets/model';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {printTable} from '../src/sheets/printTable';
import {mountSlides} from '../src/slides/slideapp';
import {newDeck,blankSlide,makeTable,type Deck} from '../src/slides/model';
import * as ui from '../src/ui';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.restoreAllMocks();vi.unstubAllGlobals();});
it('P02-025 validates print area sheet identity, including quoted names and optional spaces',async()=>{
 const range={r1:0,c1:0,r2:1,c2:1};
 expect(readAreas("'Jan O''Neil'!$A$1 : $B$2","Jan O'Neil")).toEqual([range]);
 expect(readAreas("Private!A1:B2","Public")).toEqual([]);
 expect(readAreas("Public!A1:Private!B2","Public")).toEqual([]);
 expect(readAreas("Public!A1:B2,","Public")).toEqual([]);
 const sh=newSheet('Public');sh.printAreas=[range];
 for(const [save,open,path] of [[exportXlsx,importXlsx,'xl/workbook.xml'],[exportOds,importOds,'content.xml']] as const){
  const zip=await JSZip.loadAsync(await save({sheets:[sh]}));
  const xml=await zip.file(path)!.async('string');
  const altered=xml.replace(/(?:&apos;|')Public(?:&apos;|')(?=[.!])/g,"'Private'");
  expect(altered).not.toBe(xml);
  zip.file(path,altered);
  expect((await open(await zip.generateAsync({type:'uint8array'}))).sheets[0].printAreas).toEqual([]);
 }
});
it('P02-026 computes print color scales from sparse populated cells and spill results',()=>{
 const sh=newSheet('Sparse scale');
 sh.cells={'0,0':{v:5},'99999,199':{v:15}};
 sh.printAreas=[{r1:0,c1:0,r2:0,c2:1}];
 sh.scales=[{r1:0,c1:0,r2:99999,c2:199,colors:['#ffffff','#000000']}];
 let accesses=0;
 sh.cells=new Proxy(sh.cells,{get(target,key,receiver){accesses++;return Reflect.get(target,key,receiver);}});
 const read=vi.fn((r:number,c:number)=>sh.cells[r+','+c]?.v??null);
 const html=printTable(sh,read,new Map([['0,1',15]]));
 expect(html).toContain('background:#ffffff');expect(html).toContain('background:#000000');
 expect(read.mock.calls.length).toBeLessThan(10);expect(accesses).toBeLessThan(50);
});
it('P02-027 keeps merged content and style when its anchor row or column is hidden, but not outside print range',()=>{
 const sh=newSheet('Merge');
 sh.cells={'0,0':{v:'Merged value',s:{b:true}}};
 sh.merges=[{r1:0,c1:0,r2:2,c2:2}];sh.hidden={0:true};sh.hiddenCols={0:true};
 const value=(r:number,c:number)=>sh.cells[r+','+c]?.v??null;
 const html=printTable(sh,value);
 expect(html).toContain('Merged value');expect(html).toContain('font-weight:700');
 expect(html).toContain('colspan="2" rowspan="2"');
 sh.printAreas=[{r1:1,c1:1,r2:2,c2:2}];
 expect(printTable(sh,value)).not.toContain('Merged value');
});
async function setup(deck=newDeck()){
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck}));
 const root=document.body.appendChild(document.createElement('main'));await mountSlides(root,null);
 const current=()=>((window as unknown as {__slides:{deck:Deck;play:(from?:number,presenter?:boolean)=>void}}).__slides);
 return {root,current};
}
function menu(root:HTMLElement, title:string, label:string){
 [...root.querySelectorAll<HTMLButtonElement>('.menubar button')].find(b=>b.textContent===title)!.click();
 [...document.querySelectorAll<HTMLButtonElement>('.menupop button')].find(b=>b.querySelector('span')?.textContent===label)!.click();
}
const tick=()=>new Promise<void>(r=>setTimeout(r,0));
it('P02-028 section dialog cannot apply to a different slide or overwrite a renamed section',async()=>{
 const deck=newDeck();deck.slides.push(blankSlide());
 deck.slides[0].section={id:'one',name:'Old'};
 const {root,current}=await setup(deck);
 let finish!:(value:string[])=>void;
 vi.spyOn(ui,'dialog').mockImplementation(()=>new Promise<string[]>(resolve=>{finish=resolve;}));
 menu(root,'Slajd','Nowa sekcja od tego slajdu…');
 root.querySelector<HTMLElement>('.thumb[data-i="1"]')!.click();
 finish(['Late']);await tick();
 expect(current().deck.slides[1].section).toBeUndefined();
 root.querySelector<HTMLElement>('.thumb[data-i="0"]')!.click();
 root.querySelector<HTMLElement>('.sec-head span')!.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
 current().deck.slides[0].section={id:'one',name:'Newer'};
 finish(['Stale']);await tick();
 expect(current().deck.slides[0].section?.name).toBe('Newer');
});
it('P02-029 a delayed alternate-text dialog does not overwrite a newer description',async()=>{
 const deck=newDeck();deck.slides[0].els=[{id:'im',type:'image',x:10,y:10,w:30,h:30,alt:'Old'}];
 const {root,current}=await setup(deck);
 let finish!:(value:string[])=>void;
 vi.spyOn(ui,'dialog').mockImplementation(()=>new Promise<string[]>(resolve=>{finish=resolve;}));
 root.querySelector('#stage .sel-el')!.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true}));
 [...document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')].find(b=>b.textContent?.includes('Tekst alternatywny'))!.click();
 current().deck.slides[0].els[0].alt='Newer';
 finish(['Stale']);await tick();
 expect(current().deck.slides[0].els[0].alt).toBe('Newer');
});
it('P02-030 starts only one slideshow and handles an out-of-range start index',async()=>{
 const {current}=await setup();
 current().play(9999);current().play(0,true);
 expect(document.querySelectorAll('.show')).toHaveLength(1);
 document.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));
 expect(document.querySelectorAll('.show')).toHaveLength(0);
});
it('P02-031 a deferred selection callback does not select an unfocused table cell',async()=>{
 const deck=newDeck();deck.slides[0].els=[makeTable(2,2)];
 const {root}=await setup(deck);
 root.querySelector('#stage .sel-el')!.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
 await tick();await tick();
 const cells=root.querySelectorAll<HTMLElement>('#stage td');
 const select=vi.spyOn(Range.prototype,'selectNodeContents');
 cells[1].focus();cells[2].focus();
 await tick();
 expect(document.activeElement).toBe(cells[2]);
 expect(select.mock.calls.map(c=>c[0])).not.toContain(cells[1]);
 expect(select.mock.calls.map(c=>c[0])).toContain(cells[2]);
});
