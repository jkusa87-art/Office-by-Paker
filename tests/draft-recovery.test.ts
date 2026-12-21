import { afterEach, beforeEach, it, expect, vi } from 'vitest';
import { draftQueue } from '../src/navigation';
import { mountSheets } from '../src/sheets/sheetapp';
import { newSheet } from '../src/sheets/model';
import { mountSlides } from '../src/slides/slideapp';
import { makeTable, newDeck } from '../src/slides/model';
import { mountWriter } from '../src/writer/writer';

const leave = () => window.dispatchEvent(new Event('paker:leave'));
const hide = () => window.dispatchEvent(new Event('pagehide'));
const root = () => document.body.appendChild(document.createElement('main'));
const read = (key:string) => JSON.parse(localStorage.getItem(key)!);
beforeEach(() => {
  vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
});
afterEach(() => {
  leave(); document.body.replaceChildren(); localStorage.clear();
  vi.useRealTimers(); vi.unstubAllGlobals();
});

it('bounds retries and restarts warnings after cancellation', () => {
  vi.useFakeTimers();
  const write = vi.fn(()=>{ throw Error('full'); }), warn = vi.fn();
  const queue = draftQueue(write, 1000, warn);
  queue.schedule(); document.dispatchEvent(new Event('freeze'));
  expect(write).toHaveBeenCalledOnce();
  vi.advanceTimersByTime(60000);
  expect(write).toHaveBeenCalledTimes(4);
  expect(warn).toHaveBeenCalledOnce();
  window.dispatchEvent(new Event('pageshow'));
  expect(write).toHaveBeenCalledTimes(5);
  queue.cancel(); queue.schedule(); window.dispatchEvent(new Event('beforeunload'));
  expect(warn).toHaveBeenCalledTimes(2);
  leave(); vi.advanceTimersByTime(60000);
  expect(write).toHaveBeenCalledTimes(6);
});

it('recovers uncommitted formula on the correct sheet and clears it on Escape', async () => {
  const key = 'obp.sheets.draft.v1';
  const wb = {sheets:[newSheet('First'),newSheet('Second')]};
  wb.sheets[1].cells['2,1'] = {v:7};
  localStorage.setItem(key,JSON.stringify({wb,si:1,sel:{ar:2,ac:1,fr:2,fc:1}}));
  const first = root();
  await mountSheets(first,null);
  const fx = first.querySelector<HTMLInputElement>('#fx')!;
  expect(fx.value).toBe('7');
  fx.focus(); fx.value = '=SUM(A1:'; fx.dispatchEvent(new Event('input'));
  hide();
  expect(read(key).pending).toEqual({r:2,c:1,text:'=SUM(A1:'});
  leave(); first.remove();
  const second = root();
  await mountSheets(second,null);
  const editor = second.querySelector<HTMLInputElement>('#editor')!;
  expect(editor.value).toBe('=SUM(A1:');
  editor.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape'})); hide();
  expect(read(key).pending).toBeUndefined();
  expect(read(key).wb.sheets[1].cells['2,1'].v).toBe(7);
});

it.each(['table','text'])('captures active slide %s editing without leaving edit mode', async type => {
  const deck = newDeck(), key = 'obp.slides.draft.v1';
  deck.slides.push({els:[type === 'table' ? makeTable(2,2) : {type:'text',id:'box',x:0,y:0,w:200,h:100,paras:[{runs:[{t:'old'}]}]}]});
  const cur = deck.slides.length - 1;
  localStorage.setItem(key, JSON.stringify({deck,cur}));
  const main = root(); await mountSlides(main,null);
  main.querySelector<HTMLElement>('#stage .sel-el')!.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
  const node = main.querySelector<HTMLElement>(type === 'table' ? '#stage td' : '#stage .txt.editing')!;
  node.textContent = 'New';
  node.dispatchEvent(new Event('input',{bubbles:true})); hide();
  const saved = read(key);
  expect(saved.cur).toBe(cur);
  const el = saved.deck.slides[cur].els[0];
  expect(type === 'table' ? el.cells[0][0] : el.paras[0].runs[0].t).toBe('New');
  expect(node.isConnected).toBe(true);
});

it.each([undefined,{type:'cell',anchor:999,head:998}])('restores legacy text ranges when selection is missing or invalid (%j)', async selection => {
  vi.stubGlobal('ResizeObserver', class { observe() {} disconnect() {} });
  const key = 'obp.writer.draft.v1';
  const json = {type:'doc',content:[{type:'paragraph',content:[{type:'text',text:'abcd'}]}]};
  localStorage.setItem(key,JSON.stringify({json,from:2,to:4,fmt:'bad',selection}));
  const main = root(); await mountWriter(main,null);
  main.querySelector('#title')!.dispatchEvent(new Event('input')); hide();
  expect(read(key)).toMatchObject({from:2,to:4,fmt:'docx'});
});

it.each(['backward','all','cell','node'])('restores a Writer %s selection across remount',async kind=>{
  vi.stubGlobal('ResizeObserver', class { observe() {} disconnect() {} });
  const mount = async () => {
    const main=root(); await mountWriter(main,null);
    const editor=(main.querySelector('.ProseMirror') as HTMLElement & {editor:import('@tiptap/core').Editor}).editor;
    return {main,editor};
  };
  const {main,editor}=await mount();
  editor.commands.setContent('<p>abcd</p>');
  if(kind==='backward') editor.commands.setTextSelection({from:4,to:2});
  if(kind==='all') editor.commands.selectAll();
  if(kind==='node') {
    editor.commands.setContent('<p>Text</p><hr><p>End</p>');
    editor.commands.setNodeSelection(6);
  }
  if(kind==='cell') {
    editor.commands.setContent('<table><tr><td>A</td><td>B</td></tr></table>');
    editor.commands.setCellSelection({anchorCell:2,headCell:7});
  }
  const expected=editor.state.selection.toJSON();
  if(kind==='backward') expect(expected.anchor).toBe(4);
  else expect(expected.type).toBe(kind);
  hide(); leave(); main.remove();
  expect((await mount()).editor.state.selection.toJSON()).toEqual(expected);
});
it('saves cursor movement after the last draft flush', async()=>{
  vi.stubGlobal('ResizeObserver', class { observe() {} disconnect() {} });
  const main=root(); await mountWriter(main,null);
  const editor=(main.querySelector('.ProseMirror') as HTMLElement & {editor:import('@tiptap/core').Editor}).editor;
  editor.commands.setContent('<p>abcd</p>');
  editor.commands.setTextSelection(1); hide();
  editor.commands.setTextSelection(3); hide();
  expect(read('obp.writer.draft.v1').from).toBe(3);
});

const sheetKey='obp.sheets.draft.v1';
async function sheetViews(){
  const wb={sheets:[newSheet('One'),newSheet('Two')]};
  localStorage.setItem(sheetKey,JSON.stringify({wb,si:0,sel:{ar:2,ac:1,fr:4,fc:3}}));
  const main=root(); await mountSheets(main,null);
  return main;
}
const tab=(main:HTMLElement,i:number)=>main.querySelector<HTMLButtonElement>('#tabs [data-i="'+i+'"]')!.click();
const address=(main:HTMLElement)=>main.querySelector<HTMLInputElement>('#cellname')!.value;
it('keeps the active range when clicking the current tab',async()=>{
  const main=await sheetViews(); tab(main,0);
  expect(address(main)).toBe('B3:D5');
});
it('recalls independent sheet ranges after switching tabs and reopening',async()=>{
  const main=await sheetViews(); tab(main,1); hide();
  expect(read(sheetKey).si).toBe(1);
  leave(); main.remove();
  const next=root(); await mountSheets(next,null);
  expect(address(next)).toBe('A1');
  tab(next,0); expect(address(next)).toBe('B3:D5');
});
it('updates a recovered draft after changing just the range',async()=>{
  const main=await sheetViews();
  main.querySelector('#gridwrap')!.dispatchEvent(new KeyboardEvent('keydown',{key:'ArrowRight',shiftKey:true,bubbles:true}));
  hide(); expect(read(sheetKey).sel.fc).toBe(4);
});
it('restores horizontal and vertical view independently for each sheet',async()=>{
  const main=await sheetViews(), wrap=main.querySelector<HTMLElement>('#gridwrap')!;
  wrap.scrollLeft=150; wrap.scrollTop=180;
  tab(main,1); expect(wrap.scrollLeft).toBe(0);
  tab(main,0); expect([wrap.scrollLeft,wrap.scrollTop]).toEqual([150,180]);
});
it('returns to the previous sheet range when deleting a new tab',async()=>{
  vi.stubGlobal('confirm',()=>true);
  const main=await sheetViews();
  tab(main,1); main.querySelector<HTMLButtonElement>('#delsheet')!.click();
  expect(address(main)).toBe('B3:D5');
});
it('restores a scrolled viewport after reopening without additional edits',async()=>{
  const main=await sheetViews(), wrap=main.querySelector<HTMLElement>('#gridwrap')!;
  wrap.scrollLeft=135; wrap.scrollTop=245;
  wrap.dispatchEvent(new Event('scroll')); hide(); leave(); main.remove();
  const next=root(); await mountSheets(next,null);
  const reopened=next.querySelector<HTMLElement>('#gridwrap')!;
  expect([reopened.scrollLeft,reopened.scrollTop]).toEqual([135,245]);
});
it('does not make a draft just by navigating a fresh blank workbook',async()=>{
  const main=root(); await mountSheets(main,null);
  main.querySelector('#gridwrap')!.dispatchEvent(new KeyboardEvent('keydown',{key:'ArrowRight',bubbles:true}));
  hide(); expect(localStorage.getItem(sheetKey)).toBeNull();
});
it.each(['addsheet','delsheet'])('does not transfer pending formula to another sheet on %s',async id=>{
  vi.stubGlobal('confirm',()=>true);
  const main=await sheetViews();
  const fx=main.querySelector<HTMLInputElement>('#fx')!;
  fx.focus(); fx.value='=1+2'; fx.dispatchEvent(new Event('input'));
  main.querySelector<HTMLButtonElement>('#'+id)!.click(); hide();
  const d=read(sheetKey);
  expect(d.pending).toBeUndefined();
  expect(d.wb.sheets[d.si].cells['2,1']).toBeUndefined();
  if(id==='addsheet') expect(d.wb.sheets[0].cells['2,1'].f).toContain('1+2');
});
it('preserves the pending formula if sheet deletion is cancelled',async()=>{
  vi.stubGlobal('confirm',()=>false);
  const main=await sheetViews();
  const fx=main.querySelector<HTMLInputElement>('#fx')!;
  fx.focus(); fx.value='=SUM(A1:'; fx.dispatchEvent(new Event('input'));
  main.querySelector<HTMLButtonElement>('#delsheet')!.click(); hide();
  expect(read(sheetKey).pending).toEqual({r:2,c:1,text:'=SUM(A1:'});
  expect(read(sheetKey).wb.sheets).toHaveLength(2);
});
