import * as ui from '../src/ui';
import {afterEach,expect,it,vi} from 'vitest';
import {mountSlides} from '../src/slides/slideapp';
import {newDeck,type Deck,type El} from '../src/slides/model';

afterEach(()=>{
  window.dispatchEvent(new Event('paker:leave'));
  document.body.replaceChildren(); localStorage.clear(); vi.restoreAllMocks(); vi.unstubAllGlobals();
});
const image='data:image/png;base64,AAAA';
async function setup(count=2){
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  const root=document.body.appendChild(document.createElement('main'));
  const d=newDeck();
  d.slides[0].els=Array.from({length:count},(_,i):El=>({
    id:'s'+i,type:i?'rect':'image',x:10*i,y:50,w:100,h:50,
    img:i?undefined:'m1',grp:i<2?'group':undefined
  }));
  d.media.m1=image;
  localStorage.setItem('obp.slides.draft.v1',JSON.stringify({deck:d,cur:0}));
  await mountSlides(root,null);
  const deck=(window as any).__slides.deck as Deck;
  function key(key:string,ctrlKey=true){
    const e=new KeyboardEvent('keydown',{key,ctrlKey,cancelable:true,bubbles:true});
    document.dispatchEvent(e);return e;
  }
  const click=(id:string)=>root.querySelector<HTMLButtonElement>('#'+id)!.click();
  function menu(id:string,command:string){
    root.querySelector<HTMLElement>('#stage [data-id="'+id+'"]')!.dispatchEvent(new MouseEvent('contextmenu',{bubbles:true,cancelable:true}));
    Array.from(document.querySelectorAll<HTMLButtonElement>('.ctxmenu button')).find(b=>b.textContent===command)!.click();
  }
  return {root,deck,key,click,menu,els:()=>deck.slides[0].els};
}
it('copies a selection in stacking order and selects only pasted objects',async()=>{
  const {key,els}=await setup();
  key('a'); key('c');key('v');
  expect(els().map(el=>el.x)).toEqual([0,10,20,30]);
  expect(new Set(els().map(el=>el.id)).size).toBe(4);
  expect(els()[2].grp).toBeTruthy();
  expect(els()[2].grp).toBe(els()[3].grp);
  expect(els()[2].grp).not.toBe('group');
  key('Delete',false);
  expect(els().map(el=>el.id)).toEqual(['s0','s1']);
});
it('supports keyboard cut and restores media on paste',async()=>{
  const {key,els,deck}=await setup();
  key('a');key('x');
  expect(els()).toHaveLength(0);
  key('v');
  expect(els()).toHaveLength(2);
  expect(deck.media[els()[0].img!]).toBe(image);
});
it('cuts all selected elements from the context menu',async()=>{
  const {key,els,menu}=await setup();
  key('a');menu('s0','Wytnij');key('v');
  expect(els()).toHaveLength(2);
});
it('right click on a group acts on all members',async()=>{
  const {menu,els}=await setup(3);
  menu('s1','Usuń');
  expect(els().map(e=>e.id)).toEqual(['s2']);
});
it('moves the entire group one layer forward without reversing it',async()=>{
  const {menu,els}=await setup(3);
  menu('s0','O jeden do przodu');
  expect(els().map(e=>e.id)).toEqual(['s2','s0','s1']);
});
it('ungroup retains the selection',async()=>{
  const {click,key,els}=await setup();
  key('a');click('ungrp');key('ArrowRight',false);
  expect(els().map(el=>el.x)).toEqual([1,11]);
});
it('removes orphaned media while preserving undo and redo',async()=>{
  const {key,deck}=await setup();
  key('a');key('Delete',false);
  expect(deck.media).toEqual({});
  key('z');expect(deck.media.m1).toBe(image);
  key('y');expect(deck.media).toEqual({});
});
it('undo returns to master editing when the change was made there',async()=>{
  const {click,root}=await setup();
  click('master');click('add-rect');click('master-close');click('undo');
  expect(root.querySelector<HTMLElement>('#masterbar')!.hidden).toBe(false);
});
it('does not let native paste also run when the internal clipboard was used',async()=>{
  const {key}=await setup();
  key('a');key('c');
  expect(key('v').defaultPrevented).toBe(true);
});

it('shift-click toggles the whole group instead of separating a member',async()=>{
  const {root,els,key}=await setup(3);
  const toggle=(id:string)=>root.querySelector<HTMLElement>('#stage [data-id="'+id+'"]')!.dispatchEvent(
    new MouseEvent('pointerdown',{bubbles:true,shiftKey:true}));
  toggle('s2'); toggle('s0'); key('ArrowRight',false);
  expect(els().map(el=>el.x)).toEqual([1,11,21]);
});
it('chart edit can be undone and does not overwrite the preview of a duplicate',async()=>{
  const {deck,root,key,els,click}=await setup();
  const el=els()[0];
  el.type='chart';el.ch={type:'column',title:'Old',cats:['A'],series:[{name:'T',vals:[1]}]};
  delete el.grp;
  key('a');click('el-dup');
  vi.spyOn(ui,'dialog').mockResolvedValue(['Kolumnowy','New',';T\nA;2']);
  vi.stubGlobal('Image',class {onload!:()=>void; set src(_v:string){queueMicrotask(()=>this.onload());}});
  vi.spyOn(HTMLCanvasElement.prototype,'getContext').mockReturnValue({drawImage(){}} as any);
  vi.spyOn(HTMLCanvasElement.prototype,'toDataURL').mockReturnValue('data:image/png;base64,BBBB');
  root.querySelector<HTMLElement>('#stage [data-id="s0"]')!.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
  await vi.waitFor(()=>expect(els()[0].ch!.title).toBe('New'));
  expect(deck.media[els()[2].img!]).toBe(image);
  click('undo');
  expect(els()).toHaveLength(4);
  expect(els()[0].ch!.title).toBe('Old');
  expect(deck.media[els()[0].img!]).toBe(image);
});
