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

it('restores writer text selection when saving the next draft', async () => {
  vi.stubGlobal('ResizeObserver', class { observe() {} disconnect() {} });
  const key = 'obp.writer.draft.v1';
  const json = {type:'doc',content:[{type:'paragraph',content:[{type:'text',text:'abcd'}]}]};
  localStorage.setItem(key,JSON.stringify({json,from:2,to:4,fmt:'bad'}));
  const main = root(); await mountWriter(main,null);
  main.querySelector('#title')!.dispatchEvent(new Event('input')); hide();
  expect(read(key)).toMatchObject({from:2,to:4,fmt:'docx'});
});
