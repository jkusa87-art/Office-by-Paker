import {afterEach,it,expect,vi} from 'vitest';
import type {Editor} from '@tiptap/core';
import {mountWriter} from '../src/writer/writer';
import {mountSheets} from '../src/sheets/sheetapp';
import {mountSlides} from '../src/slides/slideapp';
import type {Deck} from '../src/slides/model';
import {newWorkbook} from '../src/sheets/model';

afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();localStorage.clear();vi.unstubAllGlobals();});
for (const proto of [Text.prototype,Range.prototype] as any[]) {
  proto.getClientRects=()=>[new DOMRect()];proto.getBoundingClientRect=()=>new DOMRect();
}
async function setup(mount:typeof mountWriter|typeof mountSheets|typeof mountSlides){
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  vi.stubGlobal('ResizeObserver',class {observe(){} disconnect(){}});
  const root=document.body.appendChild(document.createElement('main'));await mount(root,null);
  const click=(q:string)=>root.querySelector<HTMLButtonElement>(q)!.click();
  const submit=async(...values:string[])=>{
    const f=root.querySelector<HTMLFormElement>('form.modal')!;
    values.forEach((v,i)=>{(f.elements.namedItem('f'+i) as HTMLInputElement).value=v;});
    f.dispatchEvent(new Event('submit',{bubbles:true,cancelable:true}));
    await Promise.resolve();
  };
  return {root,click,submit};
}
it('P04-063 confirming a stale new-presentation dialog preserves changes made since opening it',async()=>{
  const {root,click,submit}=await setup(mountSlides);
  const deck=()=> (window as any).__slides.deck as Deck;
  const old=deck();
  click('#new');click('#add-rect');await submit();
  expect(deck()).toBe(old);expect(deck().slides[0].els.some(e=>e.type==='rect')).toBe(true);
  expect(root.textContent).toContain('utworzenie nowej anulowane');
  click('#new');await submit();expect(deck()).not.toBe(old);
});
const draft='obp.sheets.draft.v1';
const readBook=()=>{window.dispatchEvent(new Event('pagehide'));return JSON.parse(localStorage.getItem(draft)!).wb as ReturnType<typeof newWorkbook>;};
it('P04-064 starting a new workbook cannot silently drop uncommitted formula-bar input',async()=>{
  const confirm=vi.fn(()=>false);vi.stubGlobal('confirm',confirm);
  const {root,click}=await setup(mountSheets);
  const fx=root.querySelector<HTMLInputElement>('#fx')!;
  fx.focus();fx.value='123';fx.dispatchEvent(new Event('input'));
  click('#new');expect(confirm).toHaveBeenCalledOnce();
  expect(readBook().sheets[0].cells['0,0']?.v).toBe(123);
});
it('P04-065 custom-style picker preserves the identity of the displayed style after another tab reorders the list',async()=>{
  const key='obp-my-styles',a={name:'A',attrs:{},b:true},b={name:'B',attrs:{},i:true};
  localStorage.setItem(key,JSON.stringify([a,b]));
  const {root}=await setup(mountWriter);
  const ed=(root.querySelector('.doc') as HTMLElement & {editor:Editor}).editor;
  ed.commands.setContent('<p>tekst</p>');ed.commands.setTextSelection({from:1,to:6});
  const sel=root.querySelector<HTMLSelectElement>('#mystyle')!;
  localStorage.setItem(key,JSON.stringify([b,a]));
  sel.value='0';sel.dispatchEvent(new Event('change'));
  expect(ed.getHTML()).toContain('<strong>tekst</strong>');expect(ed.getHTML()).not.toContain('<em>');
});
it('P04-066 renaming a sheet truncates at a Unicode boundary, not half of an astral character',async()=>{
  const {root,submit}=await setup(mountSheets);
  root.querySelector('.tab[data-i="0"]')!.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
  const prefix='A'.repeat(30);await submit(prefix+'😀');
  expect(readBook().sheets[0].name).toBe(prefix);
});
