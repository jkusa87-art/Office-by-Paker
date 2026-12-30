// Ostatnio otwarte pliki: kopie w IndexedDB przeglądarki (tylko na tym urządzeniu).
export interface RecentItem { id: string; name: string; target: string; ts: number; size: number }
const DB = 'obp-recent', STORE = 'files', MAX_ITEMS = 12, MAX_BYTES = 25 * 1024 * 1024;
// A pending read of an old opened file must not reinsert it after Clear all.
let clearEpoch = 0;

const open = (): Promise<IDBDatabase> => new Promise((res, rej) => {
  const rq = indexedDB.open(DB, 1);
  rq.onupgradeneeded = () => rq.result.createObjectStore(STORE, { keyPath: 'id' });
  rq.onsuccess = () => res(rq.result); rq.onerror = () => rej(rq.error);
});
const done = (tx: IDBTransaction) => new Promise<void>((res, rej) => { tx.oncomplete = () => res(); tx.onerror = () => rej(tx.error); tx.onabort = () => rej(tx.error); });
const all = (db: IDBDatabase) => new Promise<(RecentItem & { data: Blob })[]>((res, rej) => { const r = db.transaction(STORE).objectStore(STORE).getAll(); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });

export async function addRecent(file: File, target: string): Promise<void> {
  let db: IDBDatabase | undefined;
  const epoch = clearEpoch;
  try {
    if (!('indexedDB' in globalThis) || file.size > MAX_BYTES) return;
    const buf = await file.arrayBuffer();
    if (epoch !== clearEpoch) return;
    db = await open();
    if (epoch !== clearEpoch) return;
    const id = `${target}:${file.name}`;
    const tx = db.transaction(STORE, 'readwrite'); const st = tx.objectStore(STORE);
    const complete = done(tx);
    // Keep reading, inserting and trimming in a single serialized transaction:
    // two simultaneous opens must not both trim an obsolete snapshot.
    const request = st.getAll();
    request.onsuccess = () => {
      const items = request.result as (RecentItem & {data: Blob})[];
      st.put({ id, name: file.name, target, ts: Date.now(), size: file.size, data: new Blob([buf]) });
      items.filter((i) => i.id !== id).sort((a, b) => b.ts - a.ts).slice(MAX_ITEMS - 1).forEach((i) => st.delete(i.id));
    };
    await complete;
  } catch { /* tryb prywatny / brak miejsca – to tylko wygoda */ }
  finally { db?.close(); }
}
export async function listRecent(): Promise<RecentItem[]> {
  let db: IDBDatabase | undefined;
  try { db = await open(); const l = await all(db); return l.map(({ data: _d, ...m }) => m).sort((a, b) => b.ts - a.ts); } catch { return []; } finally { db?.close(); }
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
    return i ? new File([i.data], i.name) : null;
  } catch { return null; } finally { db?.close(); }
}
export async function removeRecent(id?: string): Promise<boolean> {
  if (!id) ++clearEpoch;
  let db: IDBDatabase | undefined;
  try { db = await open(); const tx = db.transaction(STORE, 'readwrite'); id ? tx.objectStore(STORE).delete(id) : tx.objectStore(STORE).clear(); await done(tx); return true; } catch { return false; } finally { db?.close(); }
}
