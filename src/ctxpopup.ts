// Wspólne wyskakujące menu kontekstowe (prawy przycisk myszy).
import { esc } from './io/util';

export type CtxEntry = [string, () => unknown] | '-';
let current: HTMLElement | null = null;
export const closeCtxMenu = () => { current?.remove(); current = null; };

export function showCtxMenu(x: number, y: number, items: CtxEntry[]) {
  closeCtxMenu();
  const menu = document.createElement('div'); menu.className = 'ctxmenu';
  menu.innerHTML = items.map((it, i) => (it === '-' ? '<hr>' : `<button data-i="${i}" type="button">${esc(it[0])}</button>`)).join('');
  document.body.appendChild(menu); current = menu;
  menu.style.left = Math.max(4, Math.min(x, innerWidth - menu.offsetWidth - 6)) + 'px';
  menu.style.top = Math.max(4, Math.min(y, innerHeight - menu.offsetHeight - 6)) + 'px';
  menu.addEventListener('click', (ev) => {
    const b = (ev.target as HTMLElement).closest<HTMLElement>('button'); if (!b) return;
    const it = items[+b.dataset.i!]; closeCtxMenu(); if (it !== '-') void it[1]();
  });
  const away = (ev: Event) => { if (current && !current.contains(ev.target as Node)) { closeCtxMenu(); document.removeEventListener('mousedown', away, true); } };
  document.addEventListener('mousedown', away, true);
  window.addEventListener('keydown', (ev) => { if (ev.key === 'Escape') closeCtxMenu(); }, { once: true });
}
