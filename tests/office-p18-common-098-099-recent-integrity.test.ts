// @vitest-environment jsdom
import {afterEach,expect,it,vi} from 'vitest';
import {addRecent,getRecent} from '../src/recent';

afterEach(()=>vi.unstubAllGlobals());
function database(rows:Record<string,unknown>[]){
  const records=new Map(rows.map(row=>[row.id,row]));
  const transaction=()=>{
    const tx:{oncomplete?:()=>void;objectStore:()=>unknown}={objectStore:()=>({
      getAll:()=>{
        const req:{result:unknown[];onsuccess?:()=>void}={result:[...records.values()]};
        queueMicrotask(()=>{req.onsuccess?.();tx.oncomplete?.()});return req;
      },
      get:(id:string)=>{
        const req:{result:unknown;onsuccess?:()=>void}={result:records.get(id)};
        queueMicrotask(()=>req.onsuccess?.());return req;
      },
      put:(row:Record<string,unknown>)=>records.set(row.id,row),
      delete:(id:string)=>{records.delete(id);queueMicrotask(()=>tx.oncomplete?.());}
    })};
    return tx;
  };
  vi.stubGlobal('indexedDB',{open:()=>{
    const req:{result:unknown;onsuccess?:()=>void}={result:{transaction,close:()=>{}}};
    queueMicrotask(()=>req.onsuccess?.());return req;
  }});
  return records;
}
const item=(name:string,bytes:string)=>({id:'dokumenty:'+name,name,target:'dokumenty',ts:1,size:bytes.length,data:new Blob([bytes])});
it('P18-098 removes only a stale same-name cached copy when the newly opened file cannot be read',async()=>{
  const records=database([item('a.docx','old'),item('b.docx','other')]);
  const broken=new File(['new'],'a.docx');
  Object.defineProperty(broken,'arrayBuffer',{value:async()=>{throw Error('read failed')}});
  await addRecent(broken,'dokumenty');
  expect(records.has('dokumenty:a.docx')).toBe(false);
  expect(records.has('dokumenty:b.docx')).toBe(true);
});
it('P18-098 does not erase a later successful opening when an earlier read fails late',async()=>{
  const records=database([item('a.docx','old')]);
  const broken=new File(['x'],'a.docx');
  let fail!:(reason:Error)=>void;
  Object.defineProperty(broken,'arrayBuffer',{value:()=>new Promise<ArrayBuffer>((_,reject)=>{fail=reject})});
  const pending=addRecent(broken,'dokumenty');
  const newer=new File(['fresh'],'a.docx');
  Object.defineProperty(newer,'arrayBuffer',{value:async()=>new TextEncoder().encode('fresh').buffer});
  await addRecent(newer,'dokumenty');
  fail(Error('read failed'));await pending;
  expect(records.get('dokumenty:a.docx')?.size).toBe(5);
  expect((await getRecent('dokumenty:a.docx'))?.size).toBe(5);
});
it('P18-099 refuses missing, non-Blob and truncated cached bytes instead of fabricating a document',async()=>{
  const id='dokumenty:a.docx', base={id,name:'a.docx',ts:1};
  const records=database([{...base,size:5}]);
  expect(await getRecent(id)).toBe(null);
  records.set(id,{...base,data:'not a Blob',size:10});
  expect(await getRecent(id)).toBe(null);
  records.set(id,{...base,data:new Blob(['x']),size:5});
  expect(await getRecent(id)).toBe(null);
  records.set(id,{...base,data:new Blob(['x'])});
  expect((await getRecent(id))?.size).toBe(1);
  records.set(id,{...base,size:0,data:new Blob([])});
  expect((await getRecent(id))?.size).toBe(0);
});
