// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { printJob } from '../src/printing';
import { listRecent, removeRecent } from '../src/recent';
import { showCtxMenu, closeCtxMenu } from '../src/ctxpopup';
import { mountMobile } from '../src/mobile';
import { mountShare } from '../src/share';

afterEach(() => {
  window.dispatchEvent(new Event('paker:leave'));
  closeCtxMenu();
  document.body.replaceChildren();
  vi.restoreAllMocks(); vi.unstubAllGlobals();
});

it('does not open a stale browser print dialog after leaving while images are being prepared', async () => {
  const print = vi.spyOn(window, 'print').mockImplementation(() => {});
  let finish!: () => void;
  const old=Object.getOwnPropertyDescriptor(HTMLImageElement.prototype,'decode');
  Object.defineProperty(HTMLImageElement.prototype,'decode',{configurable:true,value:()=>new Promise<void>(r=>{finish=r;})});
  try {
    const pending = printJob({name:'old',paper:{width:210,height:297},landscape:false,html:'<img src="data:image/png;base64,AAAA">'});
    expect(finish).toBeTypeOf('function');
    window.dispatchEvent(new Event('paker:leave'));
    finish();
    await pending;
    expect(print).not.toHaveBeenCalled();
    expect(document.getElementById('print-root')).toBeNull();
  } finally { if(old)Object.defineProperty(HTMLImageElement.prototype,'decode',old);else Reflect.deleteProperty(HTMLImageElement.prototype,'decode'); }
});

it('releases the recent-file database when list or deletion transactions fail', async () => {
  const close=vi.fn(), transaction=vi.fn(()=>{throw Error('transaction unavailable');});
  vi.stubGlobal('indexedDB',{open:()=>{
    const request={result:{transaction,close},onsuccess:undefined as undefined|(()=>void)};
    queueMicrotask(()=>request.onsuccess?.());
    return request;
  }});
  expect(await listRecent()).toEqual([]);
  await removeRecent('doc:a.docx');
  expect(close).toHaveBeenCalledTimes(2);
});

it('dismisses the context menu on an outside pointer press without requiring a mouse event', () => {
  const action=vi.fn();
  const outside=document.body.appendChild(document.createElement('button'));
  showCtxMenu(5,5,[['Kopiuj',action]]);
  expect(document.querySelector('.ctxmenu')).not.toBeNull();
  outside.dispatchEvent(new Event('pointerdown',{bubbles:true}));
  expect(document.querySelector('.ctxmenu')).toBeNull();
  expect(action).not.toHaveBeenCalled();
});
function mobileFixture() {
  const root=document.body.appendChild(document.createElement('main'));
  root.innerHTML='<div class="writer"><div class="topbar"><button id="undo">Cofnij</button><button id="redo">Ponów</button></div><div class="toolbar"><select id="font"><option value="10">10</option><option value="11" disabled>11</option><option value="12">12</option></select><input id="ink" type="color" value="#002244"></div></div>';
  mountMobile(root,{bar:[{select:'font',title:'Rozmiar'},{step:'font',dir:1,label:'+',title:'Większa'},{step:'font',dir:-1,label:'-',title:'Mniejsza'},{color:'ink',label:'A',title:'Kolor'}],insert:[],more:[],save:()=>{}});
  return root;
}
it('mobile size controls skip disabled sizes, respect bounds and do not change a disabled source',async()=>{
  const root=mobileFixture(), src=root.querySelector<HTMLSelectElement>('#font')!;
  const inc=root.querySelector<HTMLButtonElement>('.m-bar [title="Większa"]')!;
  const dec=root.querySelector<HTMLButtonElement>('.m-bar [title="Mniejsza"]')!;
  const changed=vi.fn();src.addEventListener('change',changed);
  expect(dec.disabled).toBe(true);
  inc.click();
  expect(src.value).toBe('12');
  expect(inc.disabled).toBe(true);
  expect(changed).toHaveBeenCalledOnce();
  src.disabled=true;await Promise.resolve();
  expect(dec.disabled).toBe(true);
  dec.click();expect(changed).toHaveBeenCalledOnce();
});
it('mobile color follows the source and cannot write while source is disabled',async()=>{
  const root=mobileFixture(), src=root.querySelector<HTMLInputElement>('#ink')!;
  const own=root.querySelector<HTMLInputElement>('.m-color input')!;
  expect(own.value).toBe('#002244');
  own.value='#112233';own.dispatchEvent(new Event('input',{bubbles:true}));
  expect(src.value).toBe('#112233');
  src.value='#aabbcc';src.dispatchEvent(new Event('input'));
  expect(own.value).toBe('#aabbcc');
  src.disabled=true;await Promise.resolve();
  expect(own.disabled).toBe(true);
  own.value='#000000';own.dispatchEvent(new Event('input'));
  expect(src.value).toBe('#aabbcc');
});
it('share dialog exposes modal semantics, traps tab and restores focus on Escape',()=>{
  const root=document.body.appendChild(document.createElement('main'));
  root.innerHTML='<div><button id="save"></button><div id="savemenu"><button data-fmt="docx">Word</button></div></div>';
  mountShare(root,()=>({name:'test',paper:{width:210,height:297},landscape:false}),async()=>{});
  const share=root.querySelector<HTMLButtonElement>('#share')!;
  share.focus();share.click();
  const dialog=document.querySelector<HTMLElement>('.sharedlg [role="dialog"]')!;
  expect(dialog.getAttribute('aria-modal')).toBe('true');
  const select=dialog.querySelector('select')!;
  expect(document.activeElement).toBe(select);
  select.dispatchEvent(new KeyboardEvent('keydown',{key:'Tab',shiftKey:true,bubbles:true,cancelable:true}));
  const last=dialog.querySelector('[data-t="close"]')!;
  expect(document.activeElement).toBe(last);
  last.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));
  expect(dialog.isConnected).toBe(false);expect(document.activeElement).toBe(share);
});

it('mobile select change reaches original control before synchronization',()=>{
  const root=mobileFixture(), src=root.querySelector<HTMLSelectElement>('#font')!;
  const own=root.querySelector<HTMLSelectElement>('.m-select')!;
  own.value='12';own.dispatchEvent(new Event('change',{bubbles:true}));
  expect(src.value).toBe('12');expect(own.value).toBe('12');
});
