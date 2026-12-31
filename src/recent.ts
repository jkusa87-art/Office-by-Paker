// Ostatnio otwarte pliki: kopie w IndexedDB przeglądarki (tylko na tym urządzeniu).
export interface RecentItem { id: string; name: string; target: string; ts: number; size: number; mime?: string; lastModified?: number; order?: number }
const DB = 'obp-recent', STORE = 'files', MAX_ITEMS = 12, MAX_BYTES = 25 * 1024 * 1024;
// Recent copies are a convenience cache, not the user's saved documents.
// Bound total storage as well as document count and individual file size.
const MAX_TOTAL_BYTES = 100 * 1024 * 1024;
// A pending read of an old opened file must not reinsert it after Clear all.
let clearEpoch = 0;
let openingOrder=0;
// Date.now can be equal for several rapid opens; keep their true timestamp
// but break ties by the sequence of opening, never completion.
const finiteOrZero=(v:unknown)=>typeof v==='number' && Number.isFinite(v)?v:0;
const newest=(a:RecentItem,b:RecentItem)=>finiteOrZero(b.ts)-finiteOrZero(a.ts) || finiteOrZero(b.order)-finiteOrZero(a.order);
// Track only outstanding adds; removing one item must not cancel unrelated reads.
const pendingAdds=new Set<{id:string;cancelled:boolean}>();

const open = (): Promise<IDBDatabase> => new Promise((res, rej) => {
  const rq = indexedDB.open(DB, 1);
  rq.onupgradeneeded = () => rq.result.createObjectStore(STORE, { keyPath: 'id' });
  rq.onsuccess = () => res(rq.result); rq.onerror = () => rej(rq.error);
});
const done = (tx: IDBTransaction) => new Promise<void>((res, rej) => { tx.oncomplete = () => res(); tx.onerror = () => rej(tx.error); tx.onabort = () => rej(tx.error); });
const all = (db: IDBDatabase) => new Promise<(RecentItem & { data: Blob })[]>((res, rej) => { const r = db.transaction(STORE).objectStore(STORE).getAll(); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });
// A different application window can finish caching a newer file while this
// window is still reading an old one. Compare persisted opening timestamps
// in the same transaction before replacing or invalidating an entry.
const invalidateOlder=async(db:IDBDatabase,id:string,openedAt:number,isCurrent:()=>boolean)=>{
  const tx=db.transaction(STORE,'readwrite'),st=tx.objectStore(STORE);
  const complete=done(tx),request=st.getAll();
  request.onsuccess=()=>{
    if(!isCurrent())return;
    const existing=(request.result as RecentItem[]).find(i=>i.id===id);
    if(existing && finiteOrZero(existing.ts)>openedAt)return;
    st.delete(id);
  };
  await complete;
};


export async function addRecent(file: File, target: string): Promise<void> {
  let db: IDBDatabase | undefined;
  const epoch = clearEpoch;
  const openedAt = Date.now(),order=++openingOrder;
  const id = `${target}:${file.name}`;
  const pending={id,cancelled:false};
  pendingAdds.add(pending);
  try {
    if (!('indexedDB' in globalThis)) return;
    // A previous opening of the same recent-list identity may have a slower
    // pending read. It must not overwrite the newer copy after it completes.
    for(const older of pendingAdds)if(older!==pending && older.id===id)older.cancelled=true;
    if (file.size > MAX_BYTES) {
      // The newest opening cannot be cached. Do not silently leave a stale
      // copy under the same name or let an earlier pending read restore it.
      // The transaction affects only the recent cache, never the saved file.
      db = await open();
      if (pending.cancelled || epoch !== clearEpoch) return;
      await invalidateOlder(db,id,openedAt,()=>!pending.cancelled && epoch===clearEpoch);
      return;
    }
    let buf: ArrayBuffer;
    try {
      buf = await file.arrayBuffer();
      // A detached/truncated/corrupt read must invalidate the old copy, never
      // write a record whose bytes disagree with the actual opened file size.
      if(buf.byteLength!==file.size)throw new Error('incomplete recent read');
    } catch {
      // A newer opening whose bytes are unavailable must not leave the
      // previous file of the same identity looking like the current copy.
      // Only remove that cache entry, and never race a later opening.
      if (pending.cancelled || epoch !== clearEpoch) return;
      db = await open();
      if (pending.cancelled || epoch !== clearEpoch) return;
      await invalidateOlder(db,id,openedAt,()=>!pending.cancelled && epoch===clearEpoch);
      return;
    }
    if (pending.cancelled || epoch !== clearEpoch) return;
    db = await open();
    if (pending.cancelled || epoch !== clearEpoch) return;
    const tx = db.transaction(STORE, 'readwrite'); const st = tx.objectStore(STORE);
    const complete = done(tx);
    // Keep reading, inserting and trimming in a single serialized transaction:
    // two simultaneous opens must not both trim an obsolete snapshot.
    const request = st.getAll();
    request.onsuccess = () => {
      if(pending.cancelled || epoch !== clearEpoch)return;
      const items = request.result as (RecentItem & {data: Blob})[];
      if(items.some(i=>i.id===id && finiteOrZero(i.ts)>openedAt))return;
      const candidate = { id, name: file.name, target, ts: openedAt, order, size: file.size, mime: file.type, lastModified: file.lastModified, data: new Blob([buf],{type:file.type}) };
      // The newest items win even if an earlier read finishes very late.
      const ranked = [candidate, ...items.filter(i => i.id !== id)].sort(newest);
      const keep = new Set<string>();
      let total = 0;
      for (const item of ranked.slice(0, MAX_ITEMS)) {
        const size = item.data?.size ?? item.size;
        if (!Number.isSafeInteger(size) || size < 0) continue;
        // Keep a prefix of the newest eligible files rather than skip a
        // recent large document to preserve older small ones.
        if (total + size > MAX_TOTAL_BYTES) break;
        total += size;
        keep.add(item.id);
      }
      if (keep.has(id)) st.put(candidate);
      items.filter(i=>!keep.has(i.id)).forEach(i=>st.delete(i.id));
    };
    await complete;
  } catch { /* tryb prywatny / brak miejsca – to tylko wygoda */ }
  finally { pendingAdds.delete(pending); db?.close(); }
}
export async function listRecent(): Promise<RecentItem[]> {
  let db: IDBDatabase | undefined;
  try { db = await open(); const l = await all(db); return l.filter(i=>i && typeof i.id==='string' && typeof i.name==='string' && typeof i.target==='string' && typeof i.ts==='number' && Number.isFinite(i.ts)).map(({ data: _d, ...m }) => m).sort(newest); } catch { return []; } finally { db?.close(); }
}
export async function getRecent(id: string): Promise<File | null> {
  let db: IDBDatabase | undefined;
  try {
    db = await open();
    const i = await new Promise<(RecentItem & {data: Blob}) | undefined>((resolve,reject) => {
      const request = db!.transaction(STORE).objectStore(STORE).get(id);
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
    // Do not synthesize a file containing the string "undefined" or
    // "[object Object]" when cached bytes are missing or damaged. Legacy
    // records without size metadata still work; a known size must agree.
    if (!i || !(i.data instanceof Blob) || typeof i.name !== 'string' ||
      (i.size !== undefined && (!Number.isSafeInteger(i.size) || i.size < 0 || i.data.size !== i.size))) return null;
    return new File([i.data], i.name,{type:i.mime ?? i.data.type,lastModified:i.lastModified ?? i.ts});
  } catch { return null; } finally { db?.close(); }
}
export async function removeRecent(id?: string): Promise<boolean> {
  // Only an omitted ID requests Clear all. A malformed empty ID must
  // never turn a single-entry deletion into a destructive cache clear.
  if(id!==undefined&&(typeof id!=='string'||!id.trim()))return false;
  if (id===undefined) ++clearEpoch;
  else for(const pending of pendingAdds)if(pending.id===id)pending.cancelled=true;
  let db: IDBDatabase | undefined;
  try { db = await open(); const tx = db.transaction(STORE, 'readwrite'); id ? tx.objectStore(STORE).delete(id) : tx.objectStore(STORE).clear(); await done(tx); return true; } catch { return false; } finally { db?.close(); }
}


