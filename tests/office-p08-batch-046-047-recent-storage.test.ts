// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { addRecent, getRecent } from '../src/recent';

afterEach(()=>vi.unstubAllGlobals());
function fakeDb(transaction: ReturnType<typeof vi.fn>) {
  const close=vi.fn();
  const db={transaction,close};
  const open=vi.fn(()=>{
    const request={result:db,onsuccess:undefined as undefined|(()=>void)};
    queueMicrotask(()=>request.onsuccess?.());
    return request;
  });
  vi.stubGlobal('indexedDB',{open});
  return {close};
}

it('fetches just the requested recent file, not every stored blob',async()=>{
  const get=vi.fn((id:string)=>{
    const request={result:{id,name:'Raport.docx',data:new Blob(['content'])},onsuccess:undefined as undefined|(()=>void)};
    queueMicrotask(()=>request.onsuccess?.());
    return request;
  });
  const getAll=vi.fn(()=>{throw Error('must not fetch all blobs');});
  const transaction=vi.fn(()=>({objectStore:()=>({get,getAll})}));
  const {close}=fakeDb(transaction);
  const file=await getRecent('doc:Raport.docx');
  expect(file?.name).toBe('Raport.docx');
  expect(file?.size).toBe(7);
  expect(get).toHaveBeenCalledWith('doc:Raport.docx');
  expect(getAll).not.toHaveBeenCalled();
  expect(close).toHaveBeenCalledOnce();
});

it('reads, inserts and trims recent files in the same readwrite transaction',async()=>{
  const items=Array.from({length:12},(_,i)=>({id:'doc:old'+i,name:'old'+i,target:'doc',ts:i,size:1,data:new Blob(['x'])}));
  const put=vi.fn(), del=vi.fn();
  const tx: {oncomplete: undefined|(()=>void); objectStore: () => {getAll: ReturnType<typeof vi.fn>; put: typeof put; delete: typeof del}} = {oncomplete:undefined,objectStore:()=>({getAll,put,delete:del})};
  const getAll=vi.fn(()=>{
    const request={result:items,onsuccess:undefined as undefined|(()=>void)};
    queueMicrotask(()=>{request.onsuccess?.();tx.oncomplete?.();});
    return request;
  });
  const transaction=vi.fn(()=>tx);
  const {close}=fakeDb(transaction);
  await addRecent(new File(['new'],'new.docx'),'doc');
  expect(transaction).toHaveBeenCalledOnce();
  expect(transaction).toHaveBeenCalledWith('files','readwrite');
  expect(put).toHaveBeenCalledWith(expect.objectContaining({id:'doc:new.docx',size:3}));
  expect(del).toHaveBeenCalledWith('doc:old0');
  expect(close).toHaveBeenCalledOnce();
});
