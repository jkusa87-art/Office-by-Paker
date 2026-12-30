// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { addRecent, listRecent } from '../src/recent';

afterEach(()=>vi.unstubAllGlobals());
const MB=1024*1024;
type Entry={id:string;name:string;target:string;ts:number;size:number;data:{size:number}};
function item(name:string,ts:number,size:number):Entry{
  return {id:'dokumenty:'+name,name,target:'dokumenty',ts,size,data:{size}};
}
function database(entries:Entry[]){
  const records=new Map(entries.map(x=>[x.id,x]));
  function transaction(_store:string,mode?:string){
    const tx:{oncomplete?:()=>void;objectStore:()=>unknown}={objectStore:()=>({
      getAll:()=>{
        const req:{result:Entry[];onsuccess?:()=>void}={result:Array.from(records.values())};
        queueMicrotask(()=>{req.onsuccess?.();tx.oncomplete?.()});return req;
      },
      put:(e:Entry)=>records.set(e.id,e),
      delete:(id:string)=>{records.delete(id);queueMicrotask(()=>tx.oncomplete?.())}
    })};
    return tx;
  }
  vi.stubGlobal('indexedDB',{open:()=>{const req:{result:unknown;onsuccess?:()=>void}={result:{transaction,close:()=>{}}};queueMicrotask(()=>req.onsuccess?.());return req;}});
  return records;
}
function file(name:string,contents='x'){
  const f=new File([contents],name);
  Object.defineProperty(f,'arrayBuffer',{value:async()=>new TextEncoder().encode(contents).buffer});
  return f;
}
it('P17-099 retains a newest prefix under the aggregate cache byte budget, not only the old 12-item cap',async()=>{
  const records=database(Array.from({length:6},(_,i)=>item('old'+i,i+1,25*MB)));
  await addRecent(file('fresh.docx'),'dokumenty');
  expect(records.has('dokumenty:fresh.docx')).toBe(true);
  expect(records.size).toBe(4);
  expect([...records.values()].reduce((s,e)=>s+e.data.size,0)).toBeLessThanOrEqual(100*MB);
  expect((await listRecent()).map(x=>x.name)).toEqual(['fresh.docx','old5','old4','old3']);
});
it('P17-099 counts stored Blob bytes rather than inaccurate metadata',async()=>{
  const entries=Array.from({length:5},(_,i)=>({...item('old'+i,i+1,25*MB),size:1}));
  const records=database(entries);
  await addRecent(file('fresh.docx'),'dokumenty');
  expect(records.size).toBe(4);
  expect(records.has('dokumenty:old0')).toBe(false);
  expect(records.has('dokumenty:old1')).toBe(false);
});
it('P17-100 opening an oversized version removes a stale same-name cached copy without reading the large file',async()=>{
  const records=database([item('same.docx',1,1),item('other.docx',2,1),{...item('same.docx',3,1),id:'tabele:same.docx',target:'tabele'}]);
  const f=new File(['x'],'same.docx');
  Object.defineProperty(f,'size',{value:26*MB});
  const read=vi.fn(()=>{throw Error('must not read oversized file')});Object.defineProperty(f,'arrayBuffer',{value:read});
  await addRecent(f,'dokumenty');
  expect(records.has('dokumenty:same.docx')).toBe(false);
  expect(records.has('dokumenty:other.docx')).toBe(true);
  expect(records.has('tabele:same.docx')).toBe(true);
  expect(read).not.toHaveBeenCalled();
});
it('P17-100 a pending smaller read cannot reinsert the stale copy after opening an oversized replacement',async()=>{
  const records=database([item('same.docx',1,1)]);
  const old=new File(['old'],'same.docx');let finish!:(buf:ArrayBuffer)=>void;
  Object.defineProperty(old,'arrayBuffer',{value:()=>new Promise<ArrayBuffer>(r=>finish=r)});
  const pending=addRecent(old,'dokumenty');
  const big=new File(['x'],'same.docx');Object.defineProperty(big,'size',{value:26*MB});
  await addRecent(big,'dokumenty');finish(new Uint8Array([1]).buffer);await pending;
  expect(records.has('dokumenty:same.docx')).toBe(false);
  await addRecent(file('same.docx','new'),'dokumenty');
  expect(records.get('dokumenty:same.docx')?.size).toBe(3);
});
