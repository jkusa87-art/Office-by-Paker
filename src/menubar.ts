// Pasek menu wspólny dla Dokumentów, Tabel i Prezentacji.
import { esc } from './io/util';

export interface MenuItem { label: string; run: () => void; key?: string; checked?: () => boolean; disabled?: () => boolean }
export type Menu = [string, (MenuItem | '-')[]];

export const item = (label: string, run: () => void, key?: string, extra: Partial<MenuItem> = {}): MenuItem => ({ label, run, key, ...extra });

/** Wstawia pasek menu przed podanym elementem (zwykle paskiem narzędzi). */
export function mountMenuBar(before: Element, menus: Menu[]) {
  const bar = document.createElement('nav');
  bar.className = 'menubar';
  bar.innerHTML = menus.map(([name], i) => `<button type="button" data-m="${i}" aria-haspopup="true">${esc(name)}</button>`).join('');
  before.parentElement!.insertBefore(bar, before);
  let pop: HTMLElement | null = null, open = -1;
  const close = () => { pop?.remove(); pop = null; open = -1; bar.querySelectorAll('.on').forEach((b) => b.classList.remove('on')); document.removeEventListener('mousedown', away, true); document.removeEventListener('keydown', esck, true); };
  const away = (e: Event) => { const t = e.target as Node; if (!pop?.contains(t) && !bar.contains(t)) close(); };
  const esck = (e: KeyboardEvent) => { if (e.key === 'Escape') { e.stopPropagation(); close(); } };
  const show = (i: number) => {
    close(); open = i;
    const btn = bar.children[i] as HTMLElement; btn.classList.add('on');
    const items = menus[i]![1];
    pop = document.createElement('div'); pop.className = 'menupop'; pop.setAttribute('role', 'menu');
    pop.innerHTML = items.map((it, k) => it === '-' ? '<hr>' : `<button type="button" role="menuitem" data-i="${k}"${it.disabled?.() ? ' disabled' : ''}><i>${it.checked?.() ? '✓' : ''}</i><span>${esc(it.label)}</span><kbd>${esc(it.key ?? '')}</kbd></button>`).join('');
    pop.addEventListener('mousedown', (e) => e.preventDefault()); // nie gubimy zaznaczenia w edytorze
    pop.addEventListener('click', (e) => {
      e.stopPropagation();
      const b = (e.target as HTMLElement).closest<HTMLButtonElement>('button'); if (!b || b.disabled) return;
      const it = items[Number(b.dataset.i)]!; close(); if (it !== '-') it.run();
    });
    document.body.appendChild(pop);
    const r = btn.getBoundingClientRect();
    pop.style.top = `${r.bottom}px`;
    pop.style.left = `${Math.max(4, Math.min(r.left, innerWidth - pop.offsetWidth - 4))}px`;
    pop.style.maxHeight = `${innerHeight - r.bottom - 8}px`;
    document.addEventListener('mousedown', away, true); document.addEventListener('keydown', esck, true);
  };
  bar.addEventListener('mousedown', (e) => e.preventDefault());
  bar.addEventListener('click', (e) => {
    e.stopPropagation();
    const b = (e.target as HTMLElement).closest<HTMLElement>('[data-m]'); if (!b) return;
    const i = Number(b.dataset.m); if (open === i) close(); else show(i);
  });
  bar.addEventListener('mouseover', (e) => {
    const b = (e.target as HTMLElement).closest<HTMLElement>('[data-m]');
    if (b && open >= 0 && open !== Number(b.dataset.m)) show(Number(b.dataset.m));
  });
  window.addEventListener('hashchange', close, { once: true });
}

/** Okienko z dowolną treścią i przyciskiem zamknięcia; kliknięcie elementu z data-v zwraca jego wartość. */
export function sheet(root: HTMLElement, title: string, html: string, pick?: (v: string) => void) {
  const wrap = document.createElement('div');
  wrap.className = 'modal-bg';
  wrap.innerHTML = `<div class="modal"><h3>${esc(title)}</h3>${html}<div class="row"><button type="button" class="btn" data-x="1">Zamknij</button></div></div>`;
  root.appendChild(wrap);
  wrap.addEventListener('mousedown', (e) => e.preventDefault());
  wrap.addEventListener('click', (e) => {
    const t = e.target as HTMLElement, v = t.closest<HTMLElement>('[data-v]')?.dataset.v;
    if (v !== undefined) { wrap.remove(); pick?.(v); } else if (t === wrap || t.closest('[data-x]')) wrap.remove();
  });
}

export const shortcutsTable = (rows: [string, string][]) => `<table class="keys">${rows.map(([k, d]) => `<tr><td><kbd>${esc(k)}</kbd></td><td>${esc(d)}</td></tr>`).join('')}</table>`;
export const openSite = () => window.open('https://github.com/jkusa87-art/Office-by-Paker/releases/latest', '_blank', 'noopener');

// ---------- krótki pasek narzędzi (jak w Dokumentach Google): jeden rząd podstaw, reszta w menu
const ALL_KEY = 'obp.toolbar.all';
const readAll = () => { try { return localStorage.getItem(ALL_KEY) === '1'; } catch { return false; } };

/** Zostawia na pasku przyciski `keep` i grupy kontekstowe; resztę (oraz przyciski `top` z górnej belki) chowa. */
export function compactToolbar(root: HTMLElement, keep: string[], top: string[]) {
  const app = root.querySelector<HTMLElement>('.writer')!;
  const bar = app.querySelector<HTMLElement>('.toolbar')!;
  const set = new Set(keep);
  let pending: Element | null = null, shown = false;
  for (const el of Array.from(bar.children)) {
    if (el.classList.contains('sep')) { if (pending || !shown) el.classList.add('tb-extra'); else pending = el; continue; }
    const id = el.id || el.querySelector('input')?.id || '';
    if (el.classList.contains('tablegroup') || el.classList.contains('tablegrp')) continue;
    if (set.has(id)) { shown = true; pending = null; } else el.classList.add('tb-extra');
  }
  pending?.classList.add('tb-extra');
  for (const id of top) app.querySelector('.topbar #' + id)?.classList.add('tb-extra');
  app.classList.toggle('all-tools', readAll());
}

/** Pozycja menu „Widok”: przywraca wszystkie przyciski na pasku (wybór zapamiętany). */
export const allToolsItem = (root: HTMLElement): MenuItem => item('Wszystkie przyciski na pasku', () => {
  const on = !readAll();
  try { localStorage.setItem(ALL_KEY, on ? '1' : '0'); } catch { /* bez zapamiętania */ }
  root.querySelector('.writer')!.classList.toggle('all-tools', on);
  window.dispatchEvent(new Event('resize'));
}, '', { checked: () => !!root.querySelector('.writer.all-tools') });
