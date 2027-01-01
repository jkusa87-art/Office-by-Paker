// Wspólne elementy interfejsu pakietu: okna dialogowe, powiadomienia, pobieranie plików.
import { esc } from './io/util';

export function toast(root: HTMLElement, text: string) {
  const t = document.createElement('div');
  t.className = 'toast';
  t.setAttribute('role','status');t.setAttribute('aria-live','polite');
  t.textContent = text;
  root.appendChild(t);
  setTimeout(() => t.remove(), 3500);
}

/** Prosty modal z polami tekstowymi – zastępuje prompt(). */
export function dialog(root: HTMLElement, title: string, fields: { label: string; value: string; type?: string; options?: string[] }[]): Promise<string[] | null> {
  return new Promise((resolve) => {
    const wrap = document.createElement('div');
    wrap.className = 'modal-bg';
    wrap.innerHTML = `<form class="modal"><h3>${esc(title)}</h3>
      ${fields.map((f, i) => f.options ? `<label>${esc(f.label)}<select name="f${i}">${[...(f.value && !f.options.includes(f.value)?[f.value]:[]),...f.options].map((o) => `<option value="${esc(o)}"${o === f.value ? ' selected' : ''}>${esc(o)}</option>`).join('')}</select></label>` : f.type === 'textarea' ? `<label>${esc(f.label)}<textarea name="f${i}" rows="7" style="width:100%;font-family:monospace">${esc(f.value)}</textarea></label>` : `<label>${esc(f.label)}<input name="f${i}" type="${f.type ?? 'text'}" value="${esc(f.value)}"></label>`).join('')}
      <div class="row"><button type="button" class="btn" data-x="cancel">Anuluj</button><button class="btn primary">OK</button></div></form>`;
    const previous = document.activeElement;
    root.appendChild(wrap);
    const form = wrap.querySelector('form')!;
    form.setAttribute('role','dialog');
    form.setAttribute('aria-modal','true');
    form.setAttribute('aria-label',title);
    const controls = () => Array.from(form.querySelectorAll<HTMLElement>('input:not(:disabled):not([type=hidden]), select:not(:disabled), textarea:not(:disabled), button:not(:disabled)')).filter(el=>!el.hidden && !el.closest('[hidden]'));
    let settled = false, composing = false;
    const done = (v: string[] | null, restore = true) => {
      if (settled) return;
      settled = true;
      window.removeEventListener('paker:leave',leave);
      wrap.remove();
      if (restore && v === null && previous instanceof HTMLElement && previous.isConnected) {
        const touchEditor = previous.matches('input,textarea,[contenteditable="true"]') &&
          (navigator.maxTouchPoints > 0 || /Android/i.test(navigator.userAgent));
        if (!touchEditor) previous.focus();
      }
      resolve(v);
    };
    const leave = () => done(null,false);
    window.addEventListener('paker:leave',leave,{once:true});
    wrap.addEventListener('compositionstart',()=>{composing=true;});
    wrap.addEventListener('compositionend',()=>{composing=false;});
    wrap.addEventListener('keydown',e=>{
      if(composing || e.isComposing || e.keyCode===229){e.stopPropagation();return;}
      if(e.key==='Escape'){e.preventDefault();e.stopPropagation();done(null);return;}
      if(e.key==='Tab'){
        const items=controls();if(!items.length)return;
        const i=items.indexOf(document.activeElement as HTMLElement);
        if(i<0 || (e.shiftKey?i===0:i===items.length-1)){
          e.preventDefault();e.stopPropagation();items[e.shiftKey?items.length-1:0].focus();
        }
      }
    });
    (form.querySelector<HTMLElement>('input:not([type=hidden]),select,textarea') ?? form.querySelector<HTMLElement>('.primary'))?.focus();
    form.addEventListener('submit', (e) => { e.preventDefault(); if(composing)return; done(fields.map((_, i) => (form.elements.namedItem(`f${i}`) as HTMLInputElement).value)); });
    wrap.querySelector('[data-x=cancel]')!.addEventListener('click', () => done(null));
    wrap.addEventListener('mousedown', (e) => { if (e.target === wrap) done(null); });
  });
}

export const isNative = () => !!(window as unknown as { Capacitor?: { isNativePlatform?: () => boolean } }).Capacitor?.isNativePlatform?.();

/** Route only this export to the share dialog, even if a normal save runs concurrently. */
export async function captureDownload(trigger: (deliver: typeof download) => Promise<void>) {
  let result: {name: string; blob: Blob} | undefined;
  let multiple = false;
  await trigger(async (name, data, mime) => {
    if (result) { multiple = true; throw new Error('Eksport zawiera więcej niż jeden plik. Zapisz je oddzielnie.'); }
    result = { name, blob: new Blob([data], {type:mime}) };
    return true;
  });
  if (multiple) throw new Error('Eksport zawiera więcej niż jeden plik. Zapisz je oddzielnie.');
  if (!result) throw new Error('Nie udało się przygotować pliku.');
  return result;
}

/** A native document write accepts only a single leaf name, not a path. */
function validateNativeName(name:string) {
  if (!name.trim() || name === '.' || name === '..' || name.includes('/') || name.includes('\\') || /[\x00-\x1f\x7f]/.test(name)) throw new Error('Nieprawidłowa nazwa pliku.');
}

/** Systemowe okno udostępniania w aplikacji na Androidzie. */
export async function shareNative(name: string, blob: Blob, active: () => boolean = () => true) {
  if (!active()) return;
  validateNativeName(name);
  const [{ Filesystem, Directory }, { Share }] = await Promise.all([import('@capacitor/filesystem'), import('@capacitor/share')]);
  if (!active()) return;
  const data = (await readAsDataUrl(blob)).split(',')[1] ?? '';
  if (!active()) return;
  const r = await Filesystem.writeFile({ path: name, data, directory: Directory.Cache });
  if (!active()) return;
  try { await Share.share({ title: name, url: r.uri, dialogTitle: 'Udostępnij plik' }); } catch { /* użytkownik zamknął okno */ }
}

/** Zapis pliku: w przeglądarce/Electronie pobieranie, w aplikacji na Androidzie – do folderu Documents/Office by Paker w telefonie. */
export function documentSaves() {
  let session = {};
  let id: string | undefined;
  const reset = () => { session = {}; id = undefined; };
  window.addEventListener('paker:leave', reset, {once:true});
  return {reset, writer(reuse: boolean) {
    const current = session;
    return async (name:string, data:BlobPart, mime:string) => {
      if (session !== current) return false;
      if ((window as Window & {paker?:unknown}).paker && typeof globalThis.crypto?.randomUUID === 'function') id ??= crypto.randomUUID();
      const ok = await deliverFile(name, data, mime, id, reuse, () => session === current);
      return ok && session === current;
    };
  }};
}

export async function download(name: string, data: BlobPart, mime: string): Promise<boolean> {
  return deliverFile(name, data, mime);
}

async function deliverFile(name:string, data:BlobPart, mime:string, session?:string, reuse = false, active: () => boolean = () => true): Promise<boolean> {
  if (!active()) return false;
  const blob = new Blob([data], { type: mime });
  const bridge = (window as Window & {paker?: {saveDocument?(name:string, bytes:Uint8Array, session?:string, reuse?:boolean):Promise<boolean>}}).paker;
  if (bridge?.saveDocument && /\.(docx|odt|xlsx|ods|pptx|odp|txt|html|csv|tsv)$/i.test(name)) {
    const bytes = new Uint8Array(await blob.arrayBuffer());
    if (!active()) return false;
    return bridge.saveDocument(name, bytes, session, reuse);
  }
  if (isNative()) return nativeSave(name, blob, active);
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = name;
  try { document.body.appendChild(a); a.click(); }
  finally { a.remove(); setTimeout(() => URL.revokeObjectURL(url), 5000); }
  return true;
}

async function nativeSave(name: string, blob: Blob, active: () => boolean): Promise<boolean> {
  validateNativeName(name);
  const { Filesystem, Directory } = await import('@capacitor/filesystem');
  const b64 = (await readAsDataUrl(blob)).split(',')[1] ?? '';
  if (!active()) return false;
  const share = () => { if (active()) void shareNative(name, blob, active); };
  try {
    await Filesystem.writeFile({ path: `Office by Paker/${name}`, data: b64, directory: Directory.Documents, recursive: true });
    if (!active()) return false;
    savedBar(`Zapisano w telefonie: Documents/Office by Paker/${name}`, share);
    return true;
  } catch {
    if (!active()) return false;
    savedBar('Nie udało się zapisać w folderze Documents. Zapisz przez „Udostępnij”.', share);
    share();
    return false;
  }
}

let dismissSavedBar: (()=>void) | undefined;
function savedBar(text: string, share: () => void) {
  dismissSavedBar?.();
  const bar = document.createElement('div'); bar.className = 'savedbar';
  const t = document.createElement('span'); t.textContent = text;
  let timer: ReturnType<typeof setTimeout>;
  const close=()=>{ if(dismissSavedBar!==close)return; dismissSavedBar=undefined; clearTimeout(timer); window.removeEventListener('paker:leave',close); bar.remove(); };
  dismissSavedBar=close;
  const b = document.createElement('button'); b.type = 'button'; b.textContent = 'Udostępnij'; b.addEventListener('click', () => { if(!bar.isConnected)return; close(); share(); });
  bar.append(t, b); document.body.appendChild(bar);
  window.addEventListener('paker:leave',close,{once:true});
  timer=setTimeout(close, 8000);
}

export const readAsDataUrl = (f: Blob) => new Promise<string>((res, rej) => {
  const r = new FileReader();
  r.onload = () => res(String(r.result));
  r.onerror = () => rej(r.error);
  r.onabort = () => rej(new DOMException('Przerwano odczyt pliku.','AbortError'));
  r.readAsDataURL(f);
});
