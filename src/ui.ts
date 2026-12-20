// Wspólne elementy interfejsu pakietu: okna dialogowe, powiadomienia, pobieranie plików.
import { esc } from './io/util';

export function toast(root: HTMLElement, text: string) {
  const t = document.createElement('div');
  t.className = 'toast';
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
      ${fields.map((f, i) => f.options ? `<label>${esc(f.label)}<select name="f${i}">${f.options.map((o) => `<option${o === f.value ? ' selected' : ''}>${esc(o)}</option>`).join('')}</select></label>` : f.type === 'textarea' ? `<label>${esc(f.label)}<textarea name="f${i}" rows="7" style="width:100%;font-family:monospace">${esc(f.value)}</textarea></label>` : `<label>${esc(f.label)}<input name="f${i}" type="${f.type ?? 'text'}" value="${esc(f.value)}"></label>`).join('')}
      <div class="row"><button type="button" class="btn" data-x="cancel">Anuluj</button><button class="btn primary">OK</button></div></form>`;
    root.appendChild(wrap);
    const form = wrap.querySelector('form')!;
    (form.querySelector<HTMLElement>('input') ?? form.querySelector<HTMLElement>('.primary'))?.focus();
    const done = (v: string[] | null) => { wrap.remove(); resolve(v); };
    form.addEventListener('submit', (e) => { e.preventDefault(); done(fields.map((_, i) => (form.elements.namedItem(`f${i}`) as HTMLInputElement).value)); });
    wrap.querySelector('[data-x=cancel]')!.addEventListener('click', () => done(null));
    wrap.addEventListener('mousedown', (e) => { if (e.target === wrap) done(null); });
  });
}

export const isNative = () => !!(window as unknown as { Capacitor?: { isNativePlatform?: () => boolean } }).Capacitor?.isNativePlatform?.();

type Saved = { name: string; blob: Blob };
let sink: ((f: Saved) => void) | null = null;
/** Czy trwa przygotowywanie pliku do udostępnienia (wtedy nie oznaczamy go jako zapisanego). */
export const isCapturing = () => !!sink;
/** Uruchamia zwykły zapis, ale zamiast pobierać oddaje gotowy plik. */
export function captureDownload(trigger: () => void): Promise<Saved> {
  return new Promise((res, rej) => {
    const t = setTimeout(() => { sink = null; rej(new Error('Nie udało się przygotować pliku.')); }, 30000);
    sink = (f) => { clearTimeout(t); queueMicrotask(() => { sink = null; }); res(f); };
    trigger();
  });
}

/** Systemowe okno udostępniania w aplikacji na Androidzie. */
export async function shareNative(name: string, blob: Blob) {
  const [{ Filesystem, Directory }, { Share }] = await Promise.all([import('@capacitor/filesystem'), import('@capacitor/share')]);
  const data = (await readAsDataUrl(blob)).split(',')[1] ?? '';
  const r = await Filesystem.writeFile({ path: name, data, directory: Directory.Cache });
  try { await Share.share({ title: name, url: r.uri, dialogTitle: 'Udostępnij plik' }); } catch { /* użytkownik zamknął okno */ }
}

/** Zapis pliku: w przeglądarce/Electronie pobieranie, w aplikacji na Androidzie – do folderu Documents/Office by Paker w telefonie. */
export async function download(name: string, data: BlobPart, mime: string): Promise<boolean> {
  const blob = new Blob([data], { type: mime });
  if (sink) { sink({ name, blob }); return true; }
  if (isNative()) return nativeSave(name, blob);
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = name;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 5000);
  return true;
}

async function nativeSave(name: string, blob: Blob): Promise<boolean> {
  const { Filesystem, Directory } = await import('@capacitor/filesystem');
  const b64 = (await readAsDataUrl(blob)).split(',')[1] ?? '';
  const share = () => void shareNative(name, blob);
  try {
    await Filesystem.writeFile({ path: `Office by Paker/${name}`, data: b64, directory: Directory.Documents, recursive: true });
    savedBar(`Zapisano w telefonie: Documents/Office by Paker/${name}`, share);
    return true;
  } catch {
    savedBar('Nie udało się zapisać w folderze Documents. Zapisz przez „Udostępnij”.', share);
    share();
    return false;
  }
}

function savedBar(text: string, share: () => void) {
  document.querySelector('.savedbar')?.remove();
  const bar = document.createElement('div'); bar.className = 'savedbar';
  const t = document.createElement('span'); t.textContent = text;
  const b = document.createElement('button'); b.type = 'button'; b.textContent = 'Udostępnij'; b.addEventListener('click', () => { bar.remove(); share(); });
  bar.append(t, b); document.body.appendChild(bar);
  setTimeout(() => bar.remove(), 8000);
}

export const readAsDataUrl = (f: Blob) => new Promise<string>((res, rej) => {
  const r = new FileReader();
  r.onload = () => res(String(r.result));
  r.onerror = () => rej(r.error);
  r.readAsDataURL(f);
});
