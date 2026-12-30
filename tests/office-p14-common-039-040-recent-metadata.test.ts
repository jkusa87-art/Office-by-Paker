// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { addRecent, getRecent } from '../src/recent';
afterEach(()=>vi.unstubAllGlobals());
function stored(){
 let item: any;
 const put=vi.fn((v:unknown)=>{item=v;});
 const getAll=vi.fn(()=>{const request:{result:unknown[];onsuccess?:()=>void}={result:[]};queueMicrotask(()=>{request.onsuccess?.();tx.oncomplete?.()});return request;});
 const get=vi.fn(()=>{const req:{result:unknown;onsuccess?:()=>void}={result:item};queueMicrotask(()=>req.onsuccess?.());return req;});
 const tx:{oncomplete?:()=>void;objectStore:()=>unknown}={objectStore:()=>({getAll,get,put,delete:vi.fn()})};
 const open=vi.fn(()=>{const req:{result:unknown;onsuccess?:()=>void}={result:{transaction:()=>tx,close:vi.fn()}};queueMicrotask(()=>req.onsuccess?.());return req;});
 vi.stubGlobal('indexedDB',{open});
 return {put,set:(v:unknown)=>{item=v}};
}
it('P14-039 recent file preserves original MIME and supports old typed blobs',async()=>{
 const d=stored();await addRecent(new File(['x'],'a.docx',{type:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'}),'dokumenty');expect(d.put).toHaveBeenCalledOnce();expect((await getRecent('dokumenty:a.docx'))?.type).toBe('application/vnd.openxmlformats-officedocument.wordprocessingml.document');
 d.set({name:'old.csv',data:new Blob(['x'],{type:'text/csv'}),ts:123});expect((await getRecent('tabele:old.csv'))?.type).toBe('text/csv');
});
it('P14-040 recent preserves original lastModified (including epoch), with old timestamps as fallback',async()=>{
 const d=stored();await addRecent(new File(['x'],'a.docx',{lastModified:0}),'dokumenty');expect(d.put).toHaveBeenCalledOnce();expect((await getRecent('dokumenty:a.docx'))?.lastModified).toBe(0);
 d.set({name:'old.csv',data:new Blob(['x']),ts:12345});expect((await getRecent('tabele:old.csv'))?.lastModified).toBe(12345);
});
