import * as ui from '../src/ui';
import {afterEach,expect,it,vi} from 'vitest';
import {mountSlides} from '../src/slides/slideapp';
import {newDeck,type Deck,type El} from '../src/slides/model';

afterEach(()=>{
  window.dispatchEvent(new Event('paker:leave'));
  document.body.replaceChildren(); localStorage.clear(); vi.restoreAllMocks(); vi.unstubAllGlobals();
});
const image='data:image/png;base64,AAAA';
async function setup(count=2, second=false){
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  const root=document.body.appendChild(document.createElement('main'));
  const d=newDeck();
  d.slides[0].els=Array.from({length:count},(_,i):El=>({
    id:'s'+i,type:i?'rect':'image',x:10*i,y:50,w:100,h:50,
    img:i?undefined:'m1',grp:i<2?'group':undefined
  }));
  if(second)d.slides.push({...d.slides[0],els:d.slides[0].els.map(e=>({...e,x:e.x+100}))});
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

function transfer() {
  const values = new Map<string,string>();
  return {files:[], setData:(t:string,s:string)=>values.set(t,s), getData:(t:string)=>values.get(t) ?? ''};
}
function clipboard(type:string,data:ReturnType<typeof transfer>,target:EventTarget=document) {
  const event=Object.assign(new Event(type,{bubbles:true,cancelable:true}),{clipboardData:data});
  target.dispatchEvent(event);
  return event;
}
it('lets the system deliver a newer paste even with a local selection',async()=>{
  const {key}=await setup();
  key('a');key('c');
  vi.stubGlobal('ClipboardEvent',class {});
  expect(key('v').defaultPrevented).toBe(false);
});
it('copies a table as quoted TSV for Calc',async()=>{
  const {key,els}=await setup(1);
  Object.assign(els()[0],{type:'table',cells:[['A','B'],['x\ny','"z"']]});
  key('a');
  const data=transfer();
  clipboard('copy',data);
  expect(data.getData('text/plain')).toBe('A\tB\n"x\ny"\t"""z"""');
});
it('exports slide text including paragraph breaks and the current page number',async()=>{
  const {key,els}=await setup(1);
  Object.assign(els()[0],{type:'text',paras:[{runs:[{t:'A'},{t:'B'}]},{runs:[{t:'Slajd ‹#›'}]}]});
  key('a');
  const data=transfer();
  clipboard('copy',data);
  expect(data.getData('text/plain')).toBe('AB\nSlajd 1');
});
it('pastes plain text as an editable object, leaving markup literal',async()=>{
  const {els,key}=await setup();
  key('a'); key('c');
  const data=transfer();
  data.setData('text/plain','<b>Tekst</b>\r\n\r\nKoniec');
  clipboard('paste',data);
  expect(els()[2]?.paras?.map(p=>p.runs[0].t)).toEqual(['<b>Tekst</b>','','Koniec']);
});
it('pastes a spreadsheet block as an editable slide table',async()=>{
  const {els}=await setup();
  const data=transfer();
  data.setData('text/plain','A\tB\r\n"x\ny"\t0012\r\n');
  clipboard('paste',data);
  expect(els()[2]?.cells).toEqual([['A','B'],['x\ny','0012']]);
});
it('moves a selection with its image into a remounted presentation without replacing existing media',async()=>{
  const first=await setup();
  first.key('a');
  const data=transfer();
  clipboard('cut',data);
  expect(first.els()).toHaveLength(0);
  window.dispatchEvent(new Event('paker:leave')); first.root.remove();
  const second=await setup();
  second.deck.media.m1='data:image/png;base64,BBBB';
  clipboard('paste',data);
  expect(second.els()).toHaveLength(4);
  expect(second.deck.media.m1).toContain('BBBB');
  expect(second.deck.media[second.els()[2].img!]).toBe(image);
});
it('does not cut when the clipboard is unavailable',async()=>{
  const {key,els}=await setup();key('a');
  const data=transfer();
  data.setData=()=>{throw Error('denied')};
  clipboard('cut',data);
  expect(els()).toHaveLength(2);
});
it('leaves text field copy operations native',async()=>{
  const {root,key,els}=await setup();key('a');
  expect(clipboard('cut',transfer(),root.querySelector('#notes')!).defaultPrevented).toBe(false);
  expect(els()).toHaveLength(2);
});
it('menu cut updates the system clipboard and removes objects only once',async()=>{
  const {menu,els}=await setup(3);
  const data=transfer();
  Object.defineProperty(document,'execCommand',{configurable:true,value:()=>clipboard('copy',data).defaultPrevented});
  try {
    menu('s0','Wytnij');
    expect(els()).toHaveLength(1);
    expect(data.getData('application/x-paker-slide-selection')).toBeTruthy();
    clipboard('paste',data);
    expect(els()).toHaveLength(3);
  } finally {Reflect.deleteProperty(document,'execCommand');}
});
it('does not insert an external object payload with an unrecognized reference',async()=>{
  const {key,els}=await setup();
  key('a');
  const data=transfer();
  clipboard('copy',data);
  data.setData('application/x-paker-slide-selection','unknown');
  data.setData('text/plain','Zewnętrzny');
  clipboard('paste',data);
  expect(els()).toHaveLength(3);
  expect(els()[2].type).toBe('text');
});

it('does not duplicate or copy stale selected object IDs after switching slides',async()=>{
  const {key,deck}=await setup(2,true);
  key('a');
  key('PageDown',false);
  key('d');
  expect(deck.slides[1].els.map(e=>e.x)).toEqual([100,110]);
  const data=transfer();
  clipboard('copy',data);
  expect(data.getData('application/x-paker-slide-selection')).toBe('');
  key('a');key('d');
  expect(deck.slides[1].els.map(e=>e.x)).toEqual([100,110,120,130]);
  expect(deck.slides[0].els.map(e=>e.x)).toEqual([0,10]);
});
it('clears selection on thumbnail navigation even when object IDs repeat',async()=>{
  const {key,deck,root}=await setup(2,true);
  key('a');
  root.querySelector<HTMLElement>('.thumb[data-i="1"]')!.click();
  key('d');
  expect(deck.slides[1].els).toHaveLength(2);
  key('PageUp',false);key('d');
  expect(deck.slides[0].els).toHaveLength(2);
});
