// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { addRecent, removeRecent } from '../src/recent';

afterEach(()=>vi.unstubAllGlobals());
it('clearing recent documents cancels an older queued binary read before it can reinsert the file',async()=>{
 let finish!:(b:ArrayBuffer)=>void;
 const f=new File(['old'],'old.docx');Object.defineProperty(f,'arrayBuffer',{value:()=>new Promise<ArrayBuffer>(r=>finish=r)});
 const put=vi.fn(),clear=vi.fn(()=>queueMicrotask(()=>tx.oncomplete?.())),getAll=vi.fn();
 const tx:{oncomplete?:()=>void;objectStore:()=>unknown}={objectStore:()=>({put,clear,getAll})};
 const close=vi.fn(),transaction=vi.fn(()=>tx);
 const open=vi.fn(()=>{const req:{result:unknown;onsuccess?:()=>void}={result:{transaction,close}};queueMicrotask(()=>req.onsuccess?.());return req;});
 vi.stubGlobal('indexedDB',{open});
 const pending=addRecent(f,'dokumenty');
 expect(await removeRecent()).toBe(true);
 finish(new Uint8Array([1,2,3]).buffer);await pending;
 expect(clear).toHaveBeenCalledOnce();expect(getAll).not.toHaveBeenCalled();expect(put).not.toHaveBeenCalled();expect(open).toHaveBeenCalledOnce();
});
it('reports failure when persisted recents cannot be cleared',async()=>{
 vi.stubGlobal('indexedDB',{open:()=>{throw Error('storage not available');}});
 expect(await removeRecent()).toBe(false);
});
