// @vitest-environment jsdom
import {afterEach,expect,it,vi} from 'vitest';
import {addRecent,getRecent,listRecent} from '../src/recent';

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

it('P19-031 invalidates a same-name stale copy after a mismatched binary read',async()=>{
  const records=database([item('a.docx','old'),item('b.docx','other')]);
  const incomplete=new File(['fresh'],'a.docx');
  Object.defineProperty(incomplete,'arrayBuffer',{value:async()=>new Uint8Array([1]).buffer});
  await addRecent(incomplete,'dokumenty');
  expect(records.has('dokumenty:a.docx')).toBe(false);
  expect(records.has('dokumenty:b.docx')).toBe(true);
});
it('P19-032 preserves a later persisted opening when an earlier window finishes late',async()=>{
  const records=database([item('a.docx','old')]);
  const earlier=new File(['earlier'],'a.docx');
  let finish!:(buf:ArrayBuffer)=>void;
  Object.defineProperty(earlier,'arrayBuffer',{value:()=>new Promise<ArrayBuffer>(resolve=>{finish=resolve})});
  const pending=addRecent(earlier,'dokumenty');
  records.set('dokumenty:a.docx',{...item('a.docx','newer'),ts:Date.now()+1000});
  finish(new TextEncoder().encode('earlier').buffer);await pending;
  expect(records.get('dokumenty:a.docx')?.size).toBe(5);
  expect((await getRecent('dokumenty:a.docx'))?.size).toBe(5);
});
it('P19-033 a failed late read in another window cannot delete a newer persisted copy',async()=>{
  const records=database([item('a.docx','old')]);
  const earlier=new File(['earlier'],'a.docx');
  let fail!:(reason:Error)=>void;
  Object.defineProperty(earlier,'arrayBuffer',{value:()=>new Promise<ArrayBuffer>((_,reject)=>{fail=reject})});
  const pending=addRecent(earlier,'dokumenty');
  records.set('dokumenty:a.docx',{...item('a.docx','newer'),ts:Date.now()+1000});
  fail(Error('read error'));await pending;
  expect(records.get('dokumenty:a.docx')?.size).toBe(5);
});
it('P19-034 ignores malformed recent metadata without hiding valid files',async()=>{
  database([{...item('a.docx','x'),ts:NaN},{...item('b.docx','x'),name:null},{...item('c.docx','x'),target:9},item('good.docx','ok')]);
  expect((await listRecent()).map(v=>v.name)).toEqual(['good.docx']);
});
