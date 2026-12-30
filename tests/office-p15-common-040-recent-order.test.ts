// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { addRecent, listRecent } from '../src/recent';
afterEach(()=>{vi.restoreAllMocks();vi.unstubAllGlobals();});
it('P15-040 recent files opened on the same millisecond preserve opening order after delayed reads',async()=>{
 const items:Record<string,unknown>[]=[];const tx=()=>{const t:{oncomplete?:()=>void;objectStore:()=>unknown}={objectStore:()=>({getAll:()=>{const req:{result:unknown[];onsuccess?:()=>void}={result:[...items]};queueMicrotask(()=>{req.onsuccess?.();queueMicrotask(()=>t.oncomplete?.())});return req;},put:(v:Record<string,unknown>)=>items.push(v),delete:vi.fn()})};return t};
 vi.stubGlobal('indexedDB',{open:()=>{const req:{result:unknown;onsuccess?:()=>void}={result:{transaction:tx,close:()=>{}}};queueMicrotask(()=>req.onsuccess?.());return req;}});
 vi.spyOn(Date,'now').mockReturnValue(100);
 const old=new File(['a'],'first.docx');let finish!:(b:ArrayBuffer)=>void;Object.defineProperty(old,'arrayBuffer',{value:()=>new Promise<ArrayBuffer>(r=>finish=r)});
 const pending=addRecent(old,'dokumenty');await addRecent(new File(['b'],'second.docx'),'dokumenty');finish(new Uint8Array([1]).buffer);await pending;
 const listed=await listRecent();expect(listed.map(e=>e.name)).toEqual(['second.docx','first.docx']);expect(listed.map(e=>e.ts)).toEqual([100,100]);
});
