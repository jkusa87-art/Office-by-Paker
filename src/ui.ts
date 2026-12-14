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
export function dialog(root: HTMLElement, title: string, fields: { label: string; value: string; type?: string }[]): Promise<string[] | null> {
  return new Promise((resolve) => {
    const wrap = document.createElement('div');
    wrap.className = 'modal-bg';
    wrap.innerHTML = `<form class="modal"><h3>${esc(title)}</h3>
      ${fields.map((f, i) => `<label>${esc(f.label)}<input name="f${i}" type="${f.type ?? 'text'}" value="${esc(f.value)}"></label>`).join('')}
      <div class="row"><button type="button" class="btn" data-x="cancel">Anuluj</button><button class="btn primary">OK</button></div></form>`;
    root.appendChild(wrap);
    const form = wrap.querySelector('form')!;
    (form.querySelector('input') as HTMLInputElement).focus();
    const done = (v: string[] | null) => { wrap.remove(); resolve(v); };
    form.addEventListener('submit', (e) => { e.preventDefault(); done(fields.map((_, i) => (form.elements.namedItem(`f${i}`) as HTMLInputElement).value)); });
    wrap.querySelector('[data-x=cancel]')!.addEventListener('click', () => done(null));
    wrap.addEventListener('mousedown', (e) => { if (e.target === wrap) done(null); });
  });
}

export function download(name: string, data: BlobPart, mime: string) {
  const url = URL.createObjectURL(new Blob([data], { type: mime }));
  const a = document.createElement('a');
  a.href = url; a.download = name;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 5000);
}

export const readAsDataUrl = (f: Blob) => new Promise<string>((res, rej) => {
  const r = new FileReader();
  r.onload = () => res(String(r.result));
  r.onerror = () => rej(r.error);
  r.readAsDataURL(f);
});
