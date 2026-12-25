import { contextIcon } from './contextIcons';

export type CtxEntry = [string, () => unknown] | '-';
let dismiss: (() => void) | undefined;
export const closeCtxMenu = () => dismiss?.();

export function showCtxMenu(x: number, y: number, items: CtxEntry[]) {
  closeCtxMenu();
  const menu = document.createElement('div');
  menu.className = 'ctxmenu';
  items.forEach((it,i) => {
    if (it === '-') { menu.appendChild(document.createElement('hr')); return; }
    const button = document.createElement('button');
    button.type = 'button';
    button.dataset.i = String(i);
    button.append(contextIcon(it[0]), it[0]);
    button.addEventListener('click', () => { closeCtxMenu(); void it[1](); });
    menu.appendChild(button);
  });
  document.body.appendChild(menu);
  menu.style.left = Math.max(4, Math.min(x, innerWidth - menu.offsetWidth - 6)) + 'px';
  menu.style.top = Math.max(4, Math.min(y, innerHeight - menu.offsetHeight - 6)) + 'px';
  const away = (ev: Event) => { if (!menu.contains(ev.target as Node)) closeCtxMenu(); };
  const key = (ev: KeyboardEvent) => { if (ev.key === 'Escape') closeCtxMenu(); };
  dismiss = () => {
    menu.remove();
    document.removeEventListener('mousedown', away, true);
    window.removeEventListener('keydown', key);
    window.removeEventListener('paker:leave', closeCtxMenu);
    dismiss = undefined;
  };
  document.addEventListener('mousedown', away, true);
  window.addEventListener('keydown', key);
  window.addEventListener('paker:leave', closeCtxMenu);
}
