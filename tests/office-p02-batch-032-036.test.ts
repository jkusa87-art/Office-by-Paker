import {afterEach,expect,it,vi} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {calcTable,parseClipboardText} from '../src/writer/clipboard';
import {newDeck,makeTable,type Deck} from '../src/slides/model';
import {mountSlides,parseChartData,tableDom} from '../src/slides/slideapp';
import {exportPptx,importPptx} from '../src/slides/pptx';
import {exportOdp,importOdp} from '../src/slides/odp';
import * as ui from '../src/ui';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.restoreAllMocks();vi.unstubAllGlobals();});
it('P02-032 malformed tabular clipboard data can still be pasted as literal Writer text',()=>{
 const raw='Header\tValue\n"unclosed\tcell';
 expect(calcTable(raw)).toBeUndefined();
 const ed=new Editor({extensions:createExtensions(),content:'<p></p>'});
 try{
  const slice=parseClipboardText(raw,ed.state.selection.$from,false);
  expect(slice.content.textBetween(0,slice.content.size,'\n')).toBe(raw);
 }finally{ed.destroy();}
});
async function setup(deck=newDeck()){
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck}));
 const root=document.body.appendChild(document.createElement('main'));await mountSlides(root,null);
 const current=()=>((window as unknown as {__slides:{deck:Deck}}).__slides.deck);
 return {root,current};
}
it('P02-033 changes table text size, preserves cell edits, undo and both file formats',async()=>{
 const deck=newDeck(),table=makeTable(2,2);
 table.fs=19;deck.slides[0].els=[table];
 const {root,current}=await setup(deck);
 root.querySelector('#stage .sel-el')!.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
 const size=root.querySelector<HTMLSelectElement>('#size')!;
 expect(size.value).toBe('19');
 root.querySelector('#stage td')!.textContent='New content';
 size.value='24';size.dispatchEvent(new Event('change'));
 const el=()=>current().slides[0].els[0];
 expect(el().fs).toBe(24);expect(el().cells?.[0][0]).toBe('New content');
 expect(root.querySelector<HTMLElement>('#stage td')!.style.fontSize).toBe('24px');
 for(const d of [await importPptx(await exportPptx(current())),await importOdp(await exportOdp(current()))])
   expect(d.slides[0].els[0].fs).toBe(24);
 root.querySelector<HTMLButtonElement>('#undo')!.click();
 expect(el().fs).toBe(19);expect(el().cells?.[0][0]).toBe('New content');
});
it('P02-034 edits a table description and exposes it to screen readers after both round trips',async()=>{
 const deck=newDeck();deck.slides[0].els=[makeTable(2,2)];
 const {root,current}=await setup(deck);
 vi.spyOn(ui,'dialog').mockResolvedValue(['Quarterly & annual <data>']);
 root.querySelector('#stage .sel-el')!.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true}));
 [...document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')].find(b=>b.textContent?.includes('Tekst alternatywny'))!.click();
 await vi.waitFor(()=>expect(current().slides[0].els[0].alt).toBe('Quarterly & annual <data>'));
 for(const d of [current(),await importPptx(await exportPptx(current())),await importOdp(await exportOdp(current()))]){
  const el=d.slides[0].els[0];
  expect(el.alt).toBe('Quarterly & annual <data>');
  expect(tableDom(el,false).getAttribute('aria-label')).toBe(el.alt);
 }
});
it('P02-035 rejects malformed chart numbers and oversized data instead of silently coercing',()=>{
 expect(parseChartData('Kategoria;Seria\nA;1,5\nB;-2e2\nC;').series[0].vals).toEqual([1.5,-200,0]);
 for(const value of ['2abc','NaN','Infinity','1e999','0x10','1 234'])expect(()=>parseChartData('Kategoria;Seria\nA;'+value)).toThrow(/liczba/);
 const tooMany=['Kategoria',...Array.from({length:257},(_,i)=>'S'+i)].join(';')+'\nA;1';
 expect(()=>parseChartData(tooMany)).toThrow(/wiele/);
});
it('P02-036 delayed chart dialog leaves a newer chart intact',async()=>{
 const deck=newDeck();deck.slides[0].els=[{id:'chart',type:'chart',x:10,y:10,w:400,h:300,ch:{type:'column',title:'Old',cats:['A'],series:[{name:'Series',vals:[1]}]}}];
 const {root,current}=await setup(deck);
 let finish!:(v:string[])=>void;
 vi.spyOn(ui,'dialog').mockImplementation(()=>new Promise<string[]>(resolve=>{finish=resolve;}));
 root.querySelector('#stage .sel-el')!.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
 current().slides[0].els[0].ch!.title='Newer';
 finish(['Kolumnowy','Stale','Kategoria;Seria\nA;2']);
 await new Promise<void>(r=>setTimeout(r,0));
 expect(current().slides[0].els[0].ch?.title).toBe('Newer');
});
