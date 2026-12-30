// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { mountMenuBar, mountSaveMenu, item, allToolsItem } from '../src/menubar';
import { addRecent } from '../src/recent';
afterEach(()=>{window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();vi.restoreAllMocks();vi.unstubAllGlobals();});
function menu(run=vi.fn(),disabled=()=>false){const parent=document.body.appendChild(document.createElement('main'));const before=parent.appendChild(document.createElement('div'));mountMenuBar(before,[['Edit',[item('Command',run,undefined,{disabled})]]]);const trigger=parent.querySelector<HTMLButtonElement>('[data-m]')!;trigger.click();return {run,trigger,pop:document.querySelector<HTMLElement>('.menupop')!};}
it('P12-029 rechecks dynamic command disabled state at activation',()=>{
 let blocked=false;const m=menu(vi.fn(),()=>blocked);const b=m.pop.querySelector<HTMLButtonElement>('button')!;expect(b.disabled).toBe(false);blocked=true;b.click();expect(m.run).not.toHaveBeenCalled();expect(b.disabled).toBe(true);
});
it('P12-030 composing Escape and arrow keys do not close or move regular and save menus',()=>{
 const m=menu();const b=m.pop.querySelector<HTMLButtonElement>('button')!;b.focus();
 for(const key of ['Escape','ArrowDown']){const event=new KeyboardEvent('keydown',{key,isComposing:true,bubbles:true,cancelable:true});b.dispatchEvent(event);expect(event.defaultPrevented).toBe(false);expect(m.pop.isConnected).toBe(true);}
 b.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));expect(m.pop.isConnected).toBe(false);
 const wrap=document.body.appendChild(document.createElement('div'));wrap.innerHTML='<button id="s">Save</button><div id="save-menu"><button>Word</button></div>';
 const trigger=wrap.querySelector<HTMLElement>('#s')!,save=wrap.querySelector<HTMLElement>('#save-menu')!;mountSaveMenu(trigger,save);trigger.click();expect(save.classList.contains('open')).toBe(true);
 const e=new KeyboardEvent('keydown',{key:'Escape',isComposing:true,bubbles:true,cancelable:true});trigger.dispatchEvent(e);expect(e.defaultPrevented).toBe(false);expect(save.classList.contains('open')).toBe(true);
 trigger.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));expect(save.classList.contains('open')).toBe(false);
});
it('P12-031 toolbar can toggle both ways if localStorage persistence is unavailable',()=>{
 const root=document.body.appendChild(document.createElement('main'));root.innerHTML='<div class="writer"></div>';vi.spyOn(Storage.prototype,'setItem').mockImplementation(()=>{throw Error('blocked');});vi.spyOn(Storage.prototype,'getItem').mockImplementation(()=>null);
 const tool=allToolsItem(root);tool.run();expect(tool.checked?.()).toBe(true);tool.run();expect(tool.checked?.()).toBe(false);
});
it('P12-032 older binary read cannot overwrite a more recently opened file with the same name',async()=>{
 let finish!:(buf:ArrayBuffer)=>void;const old=new File(['old'],'same.docx'),fresh=new File(['newer'],'same.docx');
 Object.defineProperty(old,'arrayBuffer',{value:()=>new Promise<ArrayBuffer>(resolve=>finish=resolve)});
 const put=vi.fn();const tx:{oncomplete?:()=>void;objectStore:()=>unknown}={objectStore:()=>({getAll,put,delete:vi.fn()})};
 const getAll=vi.fn(()=>{const request:{result:unknown[];onsuccess?:()=>void}={result:[]};queueMicrotask(()=>{request.onsuccess?.();tx.oncomplete?.()});return request;});
 const open=vi.fn(()=>{const req:{result:unknown;onsuccess?:()=>void}={result:{transaction:()=>tx,close:vi.fn()}};queueMicrotask(()=>req.onsuccess?.());return req;});vi.stubGlobal('indexedDB',{open});
 const pending=addRecent(old,'dokumenty');await addRecent(fresh,'dokumenty');
 finish(new Uint8Array([1,2,3]).buffer);await pending;
 expect(put).toHaveBeenCalledOnce();expect(put).toHaveBeenCalledWith(expect.objectContaining({id:'dokumenty:same.docx',size:5}));
});
