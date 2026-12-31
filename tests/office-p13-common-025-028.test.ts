// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { addRecent } from '../src/recent';
import { showCtxMenu, closeCtxMenu } from '../src/ctxpopup';
import { mountFindBar } from '../src/findbar';

afterEach(()=>{closeCtxMenu();window.dispatchEvent(new Event('paker:leave'));document.body.replaceChildren();vi.restoreAllMocks();vi.unstubAllGlobals();});
function fakeDb(items: Record<string,unknown>[]=[]){
 const put=vi.fn((item:Record<string,unknown>)=>{items=items.filter(i=>i.id!==item.id);items.push(item);});
 const del=vi.fn((id:string)=>{items=items.filter(i=>i.id!==id)});
 const db={transaction:()=>{const tx:{oncomplete?:()=>void;objectStore:()=>unknown}={objectStore:()=>({put,delete:del,getAll:()=>{const req:{result:unknown[];onsuccess?:()=>void}={result:[...items]};queueMicrotask(()=>{req.onsuccess?.();queueMicrotask(()=>tx.oncomplete?.());});return req;}})};return tx;},close:()=>{}};
 vi.stubGlobal('indexedDB',{open:()=>{const req:{result:unknown;onsuccess?:()=>void}={result:db};queueMicrotask(()=>req.onsuccess?.());return req;}});
 return {put,del,items:()=>items};
}
function pendingFile(name:string){let finish!:(b:ArrayBuffer)=>void;const file=new File(['old'],name);Object.defineProperty(file,'arrayBuffer',{value:()=>new Promise<ArrayBuffer>(r=>finish=r)});return {file,finish:()=>finish(new Uint8Array(file.size).buffer)};}
it('P13-025 stores the time of opening rather than completion across independently read documents',async()=>{
 const store=fakeDb();let now=100;vi.spyOn(Date,'now').mockImplementation(()=>now);
 const old=pendingFile('slow.docx'),p=addRecent(old.file,'dokumenty');
 now=200;await addRecent(new File(['new'],'fast.docx'),'dokumenty');
 now=300;old.finish();await p;
 expect(store.items().map(i=>[i.name,i.ts])).toEqual([['fast.docx',200],['slow.docx',100]]);
});
it('P13-026 a delayed older opening cannot evict any of twelve newer recent documents',async()=>{
 let now=100;vi.spyOn(Date,'now').mockImplementation(()=>now);
 const store=fakeDb(Array.from({length:12},(_,i)=>({id:'dokumenty:new'+i+'.docx',name:'new'+i+'.docx',target:'dokumenty',size:1,ts:200+i})));
 const old=pendingFile('slow.docx'),p=addRecent(old.file,'dokumenty');
 now=1000;old.finish();await p;
 expect(store.put).not.toHaveBeenCalled();expect(store.del).not.toHaveBeenCalled();expect(store.items()).toHaveLength(12);
});
it('P13-027 close a context menu on outer scrolling but retain it while the menu scrolls',()=>{
 const trigger=document.body.appendChild(document.createElement('button'));trigger.focus();
 const pane=document.body.appendChild(document.createElement('div'));
 const run=vi.fn();showCtxMenu(20,30,[['Command',run]]);
 const menu=document.querySelector<HTMLElement>('.ctxmenu')!,button=menu.querySelector('button')!;button.focus();
 menu.dispatchEvent(new Event('scroll'));expect(menu.isConnected).toBe(true);
 pane.dispatchEvent(new Event('scroll'));expect(menu.isConnected).toBe(false);expect(document.activeElement).toBe(trigger);expect(run).not.toHaveBeenCalled();
});
it('P13-028 empty or invalid search prevents all command dispatch, valid query re-enables actions',()=>{
 const root=document.body.appendChild(document.createElement('main')),step=vi.fn(()=>({index:1,total:1})),replaceCurrent=vi.fn(()=>({index:0,total:0})),replaceAll=vi.fn(()=>1);
 const bar=mountFindBar(root,{search:q=>q?1:0,step,replaceCurrent,replaceAll,clear:vi.fn()});bar.open(true);
 const q=root.querySelector<HTMLInputElement>('.fb-q')!,r=root.querySelector<HTMLInputElement>('.fb-r')!;
 const controls=Array.from(root.querySelectorAll<HTMLButtonElement>('[data-a=prev],[data-a=next],[data-a=rep],[data-a=repall]'));
 function tryActs(){expect(controls.every(b=>b.disabled)).toBe(true);for(const b of controls)b.dispatchEvent(new MouseEvent('click',{bubbles:true}));q.dispatchEvent(new KeyboardEvent('keydown',{key:'F3',bubbles:true}));q.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true}));r.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true}));}
 tryActs();expect(step).not.toHaveBeenCalled();expect(replaceCurrent).not.toHaveBeenCalled();expect(replaceAll).not.toHaveBeenCalled();
 root.querySelector<HTMLButtonElement>('[data-a=regex]')!.click();q.value='(';q.dispatchEvent(new Event('input'));tryActs();expect(step).not.toHaveBeenCalled();expect(replaceCurrent).not.toHaveBeenCalled();expect(replaceAll).not.toHaveBeenCalled();
 q.value='abc';q.dispatchEvent(new Event('input'));expect(controls.every(b=>!b.disabled)).toBe(true);expect(step).toHaveBeenCalledWith(0);
 controls.find(b=>b.dataset.a==='next')!.click();expect(step).toHaveBeenLastCalledWith(1);
 controls.find(b=>b.dataset.a==='repall')!.click();expect(replaceAll).toHaveBeenCalledOnce();
});
