import {it,expect,vi,afterEach} from 'vitest';
import type {Editor} from '@tiptap/core';
import {mountWriter} from '../src/writer/writer';
import {mountSlides} from '../src/slides/slideapp';
import {newDeck,type Deck} from '../src/slides/model';
import {exportPptx,importPptx} from '../src/slides/pptx';
import {exportOdp,importOdp} from '../src/slides/odp';
import * as ui from '../src/ui';
const PX='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.restoreAllMocks();vi.unstubAllGlobals();});
function setup(){
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 vi.stubGlobal('ResizeObserver',class {observe(){} disconnect(){}});
 for(const proto of [Text.prototype,Range.prototype] as any[]){
  proto.getClientRects=()=>[new DOMRect()];proto.getBoundingClientRect=()=>new DOMRect();
 }
 return document.body.appendChild(document.createElement('main'));
}
async function writer(){
 const root=setup();await mountWriter(root,null);
 const ed=(root.querySelector('.doc') as HTMLElement & {editor:Editor}).editor;
 ed.commands.setContent('<p>Before</p><p>Second</p>');
 return {root,ed};
}
it('P06-041 delayed section columns do not reformat the replacement document',async()=>{
 const {root,ed}=await writer();
 const open=()=>root.querySelector<HTMLButtonElement>('#secCols')!.click();
 const choose=()=>root.querySelector<HTMLButtonElement>('.modal-bg [data-v="2"]')!.click();
 ed.commands.selectAll();open();ed.commands.setContent('<p>New</p><p>Other</p>');ed.commands.selectAll();
 const before=JSON.stringify(ed.getJSON());choose();expect(JSON.stringify(ed.getJSON())).toBe(before);
 open();choose();expect(JSON.stringify(ed.getJSON())).not.toBe(before);
});
it('P06-042 delayed emoji and character pickers do not insert in a replacement document',async()=>{
 const {root,ed}=await writer();
 const open=(name:string)=>{
  Array.from(root.querySelectorAll<HTMLButtonElement>('.menubar button')).find(b=>b.textContent==='Wstaw')!.click();
  Array.from(document.querySelectorAll<HTMLButtonElement>('.menupop button')).find(b=>b.textContent?.includes(name))!.click();
 };
 for(const name of ['Emoji…','Znak specjalny…']){
  open(name);ed.commands.setContent('<p>New</p>');const old=ed.getText();
  root.querySelector<HTMLButtonElement>('.modal-bg .chargrid button')!.click();expect(ed.getText()).toBe(old);
  open(name);root.querySelector<HTMLButtonElement>('.modal-bg .chargrid button')!.click();expect(ed.getText()).not.toBe(old);
 }
});
it('P06-043 image read errors leave the writer intact and a fresh image can still be inserted',async()=>{
 const {root,ed}=await writer();
 const spy=vi.spyOn(ui,'readAsDataUrl').mockRejectedValueOnce(new Error('read failed')).mockResolvedValueOnce(PX);
 const input=root.querySelector<HTMLInputElement>('#imginput')!;
 Object.defineProperty(input,'files',{configurable:true,value:[new File(['x'],'test.png',{type:'image/png'})]});
 const fire=()=>input.dispatchEvent(new Event('change',{bubbles:true}));
 const before=JSON.stringify(ed.getJSON());fire();await Promise.resolve();await Promise.resolve();
 expect(spy).toHaveBeenCalledOnce();expect(JSON.stringify(ed.getJSON())).toBe(before);
 fire();await vi.waitFor(()=>expect(ed.getHTML()).toContain('<img'));
});
it('P06-044 picture outline from the toolbar remains visible and survives PPTX and ODP',async()=>{
 const root=setup(),d=newDeck();d.media.pic=PX;
 d.slides[0].els=[{id:'p',type:'image',x:10,y:20,w:80,h:50,img:'pic'}];
 localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck:d,cur:0}));
 await mountSlides(root,null);
 const deck=(window as any).__slides.deck as Deck;
 document.dispatchEvent(new KeyboardEvent('keydown',{key:'a',ctrlKey:true,cancelable:true,bubbles:true}));
 const input=root.querySelector<HTMLInputElement>('#line')!;input.value='#123456';input.dispatchEvent(new Event('input',{bubbles:true}));
 expect(deck.slides[0].els[0].line).toBe('#123456');
 expect(root.querySelector<HTMLElement>('#stage .sel-el.image')!.style.borderWidth).toBe('2px');
 const saved=[await importPptx(await exportPptx(deck)),await importOdp(await exportOdp(deck))];
 for(const copy of saved){const e=copy.slides[0].els[0];expect(e.line).toBe('#123456');expect(e.lineW).toBeCloseTo(2,1);expect(e.img&&copy.media[e.img]).toBeTruthy();}
});
