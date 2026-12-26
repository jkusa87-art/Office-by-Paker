import {afterEach,beforeEach,expect,it,vi} from 'vitest';
import {mountSlides} from '../src/slides/slideapp';
import {mountWriter} from '../src/writer/writer';
import {newDeck,makeTable,blankSlide} from '../src/slides/model';
import type {Editor} from '@tiptap/core';
const root=()=>document.body.appendChild(document.createElement('main'));
const click=(main:HTMLElement,id:string)=>main.querySelector<HTMLButtonElement>('#'+id)!.click();
beforeEach(()=>{
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 vi.stubGlobal('ResizeObserver',class {observe(){} disconnect(){}});
 vi.stubGlobal('confirm',()=>true);
});
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.restoreAllMocks();vi.unstubAllGlobals();});
async function writer(){
 const main=root();await mountWriter(main,null);
 return {main,editor:(main.querySelector('.ProseMirror') as HTMLElement & {editor:Editor}).editor};
}
it('095 editing a presentation table exposes only its cell editors',async()=>{
 const deck=newDeck();deck.slides[0].els=[makeTable(2,2)];
 localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck}));
 const main=root();await mountSlides(main,null);
 main.querySelector('#stage .sel-el')!.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
 expect(main.querySelectorAll('#stage td[contenteditable]')).toHaveLength(4);
 expect(main.querySelector('#stage .txt.editing')).toBeNull();
 await vi.waitFor(()=>expect(document.activeElement?.tagName).toBe('TD'));
 const td=main.querySelector<HTMLElement>('#stage td')!;
 td.textContent='Updated';td.dispatchEvent(new Event('input',{bubbles:true}));
 window.dispatchEvent(new Event('pagehide'));
 expect(JSON.parse(localStorage.getItem('obp.slides.draft.v1')!).deck.slides[0].els[0].cells[0][0]).toBe('Updated');
});
it('096 a new presentation discards the obsolete object editor and pending text',async()=>{
 const main=root();await mountSlides(main,null);
 main.querySelector('#stage .sel-el')!.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
 const ed=main.querySelector<HTMLElement>('#stage .txt.editing')!;
 ed.textContent='Discard me';ed.dispatchEvent(new Event('input',{bubbles:true}));
 click(main,'new');
 main.querySelector<HTMLFormElement>('.modal-bg form')!.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
 await vi.waitFor(()=>expect(main.querySelector('#stage .txt.editing')).toBeNull());
 expect(main.querySelector('#stage')?.textContent).not.toContain('Discard me');
 expect(JSON.parse(localStorage.getItem('obp.slides.draft.v1')!).deck.slides).toHaveLength(1);
});
it('097 master mode ignores ordinary slide navigation and insertion shortcuts',async()=>{
 const deck=newDeck();deck.slides.push(blankSlide());
 localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck}));
 const main=root();await mountSlides(main,null);click(main,'master');
 document.dispatchEvent(new KeyboardEvent('keydown',{key:'PageDown',bubbles:true,cancelable:true}));
 document.dispatchEvent(new KeyboardEvent('keydown',{key:'m',ctrlKey:true,bubbles:true,cancelable:true}));
 const layout=main.querySelector<HTMLSelectElement>('#layout')!;layout.value='blank';layout.dispatchEvent(new Event('change'));
 const state=(window as any).__slides;
 expect(state.deck.slides).toHaveLength(2);expect(state.cur).toBe(0);
 expect(main.querySelector<HTMLElement>('#masterbar')!.hidden).toBe(false);
});
it('098 Writer uses point units and can explicitly apply 11 pt to headings',async()=>{
 const {main,editor}=await writer();
 editor.commands.setContent('<h1><span style="font-size:16px">Test</span></h1>');
 editor.commands.setTextSelection({from:1,to:5});
 const size=main.querySelector<HTMLSelectElement>('#size')!;
 expect(size.value).toBe('12');
 size.value='11';size.dispatchEvent(new Event('change'));
 expect(editor.getAttributes('textStyle').fontSize).toBe('11pt');
});
it('099 Writer status and word count dialog agree for punctuation and paragraphs',async()=>{
 const {main,editor}=await writer();
 editor.commands.setContent('<p>Raz,dwa — trzy.</p><p>Cztery-pięć!</p>');
 const status=main.querySelector<HTMLElement>('#stats')!;
 expect(status.textContent).toContain('Słowa: 4');
 status.click();
 const counts=main.querySelector<HTMLTableElement>('.counts')!;
 expect(counts.rows[0].cells[1].textContent).toBe('4');
 expect(status.textContent).toContain('Znaki: '+counts.rows[1].cells[1].textContent);
});
it('100 clear formatting does not delete comments, bookmarks or tracked change marks',async()=>{
 const {main,editor}=await writer();
 editor.commands.setContent({type:'doc',content:[{type:'paragraph',content:[{
   type:'text',text:'Keep',marks:[{type:'bold'},{type:'comment',attrs:{id:'c1',text:'Note',author:'A',date:''}},{type:'bookmark',attrs:{name:'Bookmark'}},{type:'insertion',attrs:{id:'i1',author:'A',date:''}}]
 }]}]});
 editor.commands.setTextSelection({from:1,to:5});click(main,'clear');
 const marks=editor.state.doc.firstChild?.firstChild?.marks.map(m=>m.type.name)??[];
 expect(marks).not.toContain('bold');expect(marks).toEqual(expect.arrayContaining(['comment','bookmark','insertion']));
 expect(editor.getText()).toBe('Keep');
});
