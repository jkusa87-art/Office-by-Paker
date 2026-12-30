import { contextIcon } from './contextIcons';

export type CtxEntry = [string, () => unknown] | '-';
let dismiss: (() => void) | undefined;
export const closeCtxMenu = () => dismiss?.();

export function showCtxMenu(x: number, y: number, items: CtxEntry[]) {
  closeCtxMenu();
  const menu = document.createElement('div');
  menu.className = 'ctxmenu';
  menu.setAttribute('role','menu');
  const previous = document.activeElement;
  const restoreFocus = () => {
    if (previous instanceof HTMLElement && previous.isConnected) previous.focus({preventScroll:true});
  };
  items.forEach((it,i) => {
    if (it === '-') { menu.appendChild(document.createElement('hr')); return; }
    const button = document.createElement('button');
    button.type = 'button';
    button.setAttribute('role','menuitem');
    button.tabIndex = -1;
    button.dataset.i = String(i);
    button.append(contextIcon(it[0]), it[0]);
    button.addEventListener('click', () => {
      const keyboardFocus = menu.contains(document.activeElement);
      closeCtxMenu();
      if (keyboardFocus) restoreFocus();
      void it[1]();
    });
    menu.appendChild(button);
  });
  document.body.appendChild(menu);
  menu.style.left = Math.max(4, Math.min(x, innerWidth - menu.offsetWidth - 6)) + 'px';
  menu.style.top = Math.max(4, Math.min(y, innerHeight - menu.offsetHeight - 6)) + 'px';
  const away = (ev: Event) => { if (!menu.contains(ev.target as Node)) closeCtxMenu(); };
  const viewportChanged = () => {
    const keyboardFocus = menu.contains(document.activeElement);
    closeCtxMenu();
    if (keyboardFocus) restoreFocus();
  };
  const scrolled = (ev: Event) => {
    if (ev.target instanceof Node && menu.contains(ev.target)) return;
    viewportChanged();
  };
  const key = (ev: KeyboardEvent) => {
    // Escape and Tab may be part of an unfinished IME composition.
    if (ev.isComposing || ev.keyCode === 229) return;
    if (ev.key === 'Tab') {
      const keyboardFocus = menu.contains(document.activeElement);
      closeCtxMenu();
      if (keyboardFocus) restoreFocus();
      return;
    }
    if (ev.key === 'Escape') {
      ev.preventDefault(); ev.stopPropagation();
      const keyboardFocus = menu.contains(document.activeElement);
      closeCtxMenu();
      if (keyboardFocus) restoreFocus();
      return;
    }
    if (ev.altKey || ev.ctrlKey || ev.metaKey) return;
    if (!['ArrowDown','ArrowUp','Home','End','Enter',' '].includes(ev.key)) return;
    const buttons = Array.from(menu.querySelectorAll<HTMLButtonElement>('button:not(:disabled)'));
    if (!buttons.length) return;
    ev.preventDefault(); ev.stopPropagation();
    const current = buttons.findIndex(b=>b===document.activeElement);
    if ((ev.key === 'Enter' || ev.key === ' ') && current >= 0) { buttons[current].click(); return; }
    const last = buttons.length - 1;
    const next = ev.key === 'End' ? last : ev.key === 'ArrowUp' ? (current <= 0 ? last : current-1)
      : ev.key === 'ArrowDown' && current < last ? current+1 : 0;
    buttons[next].focus({preventScroll:true});
    buttons[next].scrollIntoView?.({block:'nearest'});
  };
  dismiss = () => {
    menu.remove();
    document.removeEventListener('mousedown', away, true);
    document.removeEventListener('pointerdown', away, true);
    window.removeEventListener('keydown', key, true);
    window.removeEventListener('resize', viewportChanged);
    window.removeEventListener('scroll', scrolled, true);
    window.removeEventListener('blur', closeCtxMenu);
    window.removeEventListener('paker:leave', closeCtxMenu);
    dismiss = undefined;
  };
  document.addEventListener('mousedown', away, true);
  document.addEventListener('pointerdown', away, true);
  window.addEventListener('keydown', key, true);
  window.addEventListener('resize', viewportChanged);
  window.addEventListener('scroll', scrolled, true);
  window.addEventListener('blur', closeCtxMenu);
  window.addEventListener('paker:leave', closeCtxMenu);
}
