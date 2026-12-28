import {afterEach,expect,it,vi} from 'vitest';
import {mountSlides} from '../src/slides/slideapp';
import {type Deck,addSection,contentSlide} from '../src/slides/model';
import {openSlideWizard} from '../src/slides/wizard';
import {openTableWizard} from '../src/sheets/wizard';
import * as ai from '../src/ai/core';

const leave=()=>window.dispatchEvent(new Event('paker:leave'));
afterEach(()=>{leave();document.body.replaceChildren();localStorage.clear();vi.restoreAllMocks();vi.unstubAllGlobals();});
async function setup(){
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  const root=document.body.appendChild(document.createElement('main'));
  await mountSlides(root,null);
  const deck=()=> (window as any).__slides.deck as Deck;
  const click=(q:string)=>root.querySelector<HTMLButtonElement>(q)!.click();
  function open(){
    click('#slwiz');
    root.querySelector<HTMLInputElement>('#p-topic')!.value='Nowy plan';
    root.querySelector<HTMLInputElement>('#p-n')!.value='1';
  }
  return {root,deck,click,open};
}

it('P04-051 preserves notes and shapes on a single existing slide; undo restores the original',async()=>{
  const {root,deck,click,open}=await setup();
  const notes=root.querySelector<HTMLTextAreaElement>('#notes')!;
  notes.focus();notes.value='Ważne notatki';notes.dispatchEvent(new Event('input',{bubbles:true}));notes.blur();
  click('#add-rect');
  const original=JSON.stringify(deck().slides[0]);
  expect(deck().slides[0].els.some(e=>e.type==='rect')).toBe(true);
  open();click('[data-x=draft]');
  expect(deck().slides).toHaveLength(3);
  expect(JSON.stringify(deck().slides[0])).toBe(original);
  click('#undo');expect(deck().slides).toHaveLength(1);
  expect(JSON.stringify(deck().slides[0])).toBe(original);
  click('#redo');expect(deck().slides).toHaveLength(3);
});
it('P04-051 still replaces the untouched new starter slide',async()=>{
  const {deck,click,open}=await setup();
  open();click('[data-x=draft]');
  expect(deck().slides).toHaveLength(2);
  expect(deck().slides[0].els[0].paras?.[0].runs[0].t).toBe('Nowy plan');
});
it.each([false,true])('P04-052 navigation cancels pending wizard generation (table=%s)',async table=>{
  vi.spyOn(ai,'loadAiSettings').mockReturnValue({...ai.defaultSettings(),consent:true,key:'test',provider:'openai'});
  let resolve!: (v:string)=>void;
  const ask=vi.spyOn(ai,'ask').mockImplementation(()=>new Promise<string>(r=>{resolve=r;}));
  const root=document.body.appendChild(document.createElement('main')), apply=vi.fn();
  if(table)openTableWizard(root,apply);else openSlideWizard(root,[],apply);
  root.querySelector<HTMLInputElement>(table?'#t-pre':'#p-topic')!.value=table?'ai':'Plan';
  root.querySelector<HTMLButtonElement>(table?'[data-x=go]':'[data-x=ai]')!.click();
  expect(ask).toHaveBeenCalledOnce();
  leave();
  expect(ask.mock.calls[0][3]?.aborted).toBe(true);
  expect(root.querySelector('.wiz')).toBeNull();
  resolve(table?JSON.stringify({columns:[{name:'Kwota'}],rows:[[1]]}):JSON.stringify({slides:[{title:'Plan',bullets:['Treść']}]}));
  await new Promise(r=>setTimeout(r,0));
  expect(apply).not.toHaveBeenCalled();
});
it('P04-053 keeps generated slides in the active section',async()=>{
  const {deck,click,open}=await setup();
  deck().slides.push(contentSlide());
  const section=addSection(deck(),0,'Plan');
  open();click('[data-x=draft]');
  expect(deck().slides).toHaveLength(4);
  expect(deck().slides.map(s=>s.section?.id)).toEqual(Array(4).fill(section.id));
});
it('P04-054 refuses to apply a wizard opened for a replaced deck',async()=>{
  const {root,deck,click,open}=await setup();
  open();
  click('#new');
  const dialogs=root.querySelectorAll<HTMLFormElement>('.modal-bg form');
  dialogs[dialogs.length-1].dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
  await vi.waitFor(()=>expect(root.querySelectorAll('.modal-bg form')).toHaveLength(1));
  const fresh=deck();
  click('[data-x=draft]');
  expect(deck()).toBe(fresh);
  expect(deck().slides).toHaveLength(1);
});
