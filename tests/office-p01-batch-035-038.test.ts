import {afterEach,expect,it,vi} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {changeCase} from '../src/writer/everyday';
import {mountSlides} from '../src/slides/slideapp';
import {newDeck,blankSlide,type Deck} from '../src/slides/model';
import * as ui from '../src/ui';

const editor=(content:string)=>new Editor({extensions:createExtensions(),content,parseOptions:{preserveWhitespace:'full'}});
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.restoreAllMocks();vi.unstubAllGlobals();});
it('P01-035: case change at the cursor uses the real position after an inline field',()=>{
 const ed=editor('<p>przed <span data-seq="Rysunek">1</span> następne</p>');
 let pos=0;
 ed.state.doc.descendants((node,p)=>{if(node.isText&&node.text?.includes('następne'))pos=p+node.text.indexOf('następne')+2;});
 expect(pos).toBeGreaterThan(0);
 ed.commands.setTextSelection(pos);
 changeCase(ed,'upper');
 const json=ed.getJSON().content![0].content!;
 expect(json.some(n=>n.type==='seqField')).toBe(true);
 expect(json.filter(n=>n.type==='text').map(n=>'text' in n ? n.text : '').join('')).toBe('przed  NASTĘPNE');
});
it('P01-036: title/sentence case restarts after paragraph boundaries without losing marks',()=>{
 const ed=editor('<p>ala <strong>ma</strong> kota</p><p>drugi akapit</p>');
 ed.commands.selectAll();changeCase(ed,'title');
 expect(ed.state.doc.child(0).textContent).toBe('Ala Ma Kota');
 expect(ed.state.doc.child(1).textContent).toBe('Drugi Akapit');
 expect(ed.getHTML()).toContain('<strong>Ma</strong>');
 ed.commands.selectAll();changeCase(ed,'sentence');
 expect(ed.state.doc.child(0).textContent).toBe('Ala ma kota');
 expect(ed.state.doc.child(1).textContent).toBe('Drugi akapit');
});
async function slides(){
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const root=document.body.appendChild(document.createElement('main')),d=newDeck();
 d.slides=[{...blankSlide(),notes:'A'},{...blankSlide(),notes:'B'},{...blankSlide(),notes:'C'}];
 localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck:d,cur:0}));
 await mountSlides(root,null);
 const deck=(window as any).__slides.deck as Deck;
 const thumb=(i:number)=>root.querySelector<HTMLElement>('.thumb[data-i="'+i+'"]')!;
 return {root,deck,thumb};
}
it('P01-037: invalid or external drop cannot reorder/delete slides; internal drag retains data',async()=>{
 const {deck,thumb}=await slides();
 const drop=(i:number,raw:string)=>thumb(i).dispatchEvent(Object.assign(new Event('drop',{bubbles:true,cancelable:true}),{dataTransfer:{getData:()=>raw}}));
 drop(1,'999');drop(1,'0junk');drop(1,'0');
 expect(deck.slides.map(s=>s.notes)).toEqual(['A','B','C']);
 thumb(0).dispatchEvent(Object.assign(new Event('dragstart',{bubbles:true}),{dataTransfer:{setData(){}}}));
 drop(2,'0');expect(deck.slides.map(s=>s.notes)).toEqual(['B','C','A']);
 drop(0,'2');expect(deck.slides.map(s=>s.notes)).toEqual(['B','C','A']);
});
it('P01-038: delayed table dialog never inserts into another slide',async()=>{
 const {root,deck,thumb}=await slides();
 let finish!:(v:string[])=>void;
 vi.spyOn(ui,'dialog').mockImplementation(()=>new Promise(r=>{finish=r;}));
 root.querySelector<HTMLButtonElement>('#add-table')!.click();
 thumb(1).click();finish(['3','2']);await Promise.resolve();await Promise.resolve();
 expect(deck.slides.every(s=>s.els.length===0)).toBe(true);
});
