import {afterEach,beforeEach,expect,it,vi} from 'vitest';
import {fileImportGate} from '../src/io/importGate';
import {readMaybeEncrypted} from '../src/io/unlock';
import {mountWriter} from '../src/writer/writer';
import {mountSheets} from '../src/sheets/sheetapp';
import {mountSlides} from '../src/slides/slideapp';
import type {Editor} from '@tiptap/core';

// jsdom does not implement Range layout. Provide geometry, not a bypass of editor commands.
if (!Range.prototype.getClientRects) Object.defineProperty(Range.prototype,'getClientRects',{configurable:true,value:()=>[]});
if (!Range.prototype.getBoundingClientRect) Object.defineProperty(Range.prototype,'getBoundingClientRect',{configurable:true,value:()=>new DOMRect()});
const leave=()=>window.dispatchEvent(new Event('paker:leave'));
const root=()=>document.body.appendChild(document.createElement('main'));
const pick=(main:HTMLElement,files:File[],id='fileinput')=>{
  const input=main.querySelector<HTMLInputElement>('#'+id)!;
  Object.defineProperty(input,'files',{configurable:true,value:files});
  input.dispatchEvent(new Event('change'));
};
const changeTitle=(main:HTMLElement,value:string)=>{
  const title=main.querySelector<HTMLInputElement>('#title')!;
  title.value=value; title.dispatchEvent(new Event('input'));
};
function delayedText(name:string){
  let resolve!: (value:string)=>void;
  const file=new File([''],name);
  const started=vi.fn(()=>new Promise<string>(r=>{resolve=r;}));
  Object.defineProperty(file,'text',{value:started});
  return {file,started,finish:(value:string)=>resolve(value)};
}
beforeEach(()=>{
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
  vi.stubGlobal('ResizeObserver',class {observe(){} disconnect(){}});
  vi.stubGlobal('confirm',()=>true);
});
afterEach(()=>{leave();document.body.replaceChildren();localStorage.clear();vi.restoreAllMocks();vi.unstubAllGlobals();});

it('065 delayed Writer imports retain document edits and newest open request',async()=>{
  const main=root();await mountWriter(main,null);
  const ed=(main.querySelector('.ProseMirror') as HTMLElement & {editor:Editor}).editor;
  const first=delayedText('first.txt');pick(main,[first.file]);
  await vi.waitFor(()=>expect(first.started).toHaveBeenCalledOnce());
  ed.commands.setContent('<p>keep my edits</p>');
  first.finish('old imported text');
  await vi.waitFor(()=>expect(main.textContent).toContain('Przerwano otwieranie'));
  expect(ed.getText()).toBe('keep my edits');
  const stale=delayedText('stale.txt'), fresh=delayedText('fresh.txt');
  pick(main,[stale.file]);await vi.waitFor(()=>expect(stale.started).toHaveBeenCalledOnce());
  pick(main,[fresh.file]);await vi.waitFor(()=>expect(fresh.started).toHaveBeenCalledOnce());
  fresh.finish('newest');await vi.waitFor(()=>expect(ed.getText()).toBe('newest'));
  stale.finish('wrong');await new Promise(r=>setTimeout(r,0));
  expect(ed.getText()).toBe('newest');
});
it('066 delayed spreadsheet import will not replace pending cell input',async()=>{
  const main=root();await mountSheets(main,null);
  const csv=delayedText('old.csv');pick(main,[csv.file]);
  await vi.waitFor(()=>expect(csv.started).toHaveBeenCalledOnce());
  const fx=main.querySelector<HTMLInputElement>('#fx')!;
  fx.focus();fx.value='=SUM(A1:';fx.dispatchEvent(new Event('input'));
  csv.finish('old');
  await vi.waitFor(()=>expect(main.textContent).toContain('Przerwano otwieranie'));
  expect(main.querySelector<HTMLInputElement>('#editor')!.value).toBe('=SUM(A1:');
});
it('067 delayed presentation import preserves speaker notes',async()=>{
  const main=root();await mountSlides(main,null);
  const slideFile=new File([''],'old.pptx');
  let finish!:(b:ArrayBuffer)=>void;
  const started=vi.fn(()=>new Promise<ArrayBuffer>(r=>{finish=r;}));
  Object.defineProperty(slideFile,'arrayBuffer',{value:started});
  pick(main,[slideFile]);await vi.waitFor(()=>expect(started).toHaveBeenCalledOnce());
  const notes=main.querySelector<HTMLTextAreaElement>('#notes')!;
  notes.focus();notes.value='Important notes';notes.dispatchEvent(new Event('input',{bubbles:true}));
  finish(new ArrayBuffer(16));
  await vi.waitFor(()=>expect(main.textContent).toContain('Przerwano otwieranie'));
  expect(notes.value).toBe('Important notes');
});
it('068 delayed merge of source workbooks cannot write into a newly changed workbook',async()=>{
  const main=root();await mountSheets(main,null);
  const a=delayedText('a.csv'),b=delayedText('b.csv');pick(main,[a.file,b.file],'mergeinput');
  await vi.waitFor(()=>expect(a.started).toHaveBeenCalledOnce());
  changeTitle(main,'Keep workbook');
  a.finish('A;B\n1;2');
  await vi.waitFor(()=>expect(main.textContent).toContain('Przerwano otwieranie'));
  expect(b.started).not.toHaveBeenCalled();
  expect(main.querySelector<HTMLInputElement>('#title')!.value).toBe('Keep workbook');
});
it('069 canceled decrypt/read requests stop before creating obsolete password dialogs',async()=>{
 const main=root(),file=new File([''],'old.docx');
 let finish!:(b:ArrayBuffer)=>void;
 Object.defineProperty(file,'arrayBuffer',{value:()=>new Promise<ArrayBuffer>(r=>{finish=r;})});
 let alive=true;
 const pending=readMaybeEncrypted(main,file,()=>alive);
 alive=false;
 finish(Uint8Array.from([0xd0,0xcf,0x11,0xe0,0xa1,0xb1,0x1a,0xe1]).buffer);
 expect(await pending).toBeNull();
 expect(main.querySelector('.modal-bg')).toBeNull();
});
it('an import gate invalidates old, changed, reset and closed requests permanently',()=>{
 let data='old',alive=true;
 const changed=vi.fn(),gate=fileImportGate(()=>data,()=>alive,changed);
 const a=gate.begin(), b=gate.begin();expect(a()).toBe(false);expect(b()).toBe(true);
 data='edited';expect(b()).toBe(false);expect(changed).toHaveBeenCalledOnce();
 data='old';expect(b()).toBe(false);
 const c=gate.begin();gate.invalidate();expect(c()).toBe(false);
 const d=gate.begin();alive=false;expect(d()).toBe(false);
 alive=true;gate.close();expect(d()).toBe(false);expect(gate.begin()()).toBe(false);
});
