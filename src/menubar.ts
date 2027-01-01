// Pasek menu wspólny dla Dokumentów, Tabel i Prezentacji.
import { esc } from './io/util';
import { T } from './i18n';

export interface MenuItem { label: string; run: () => void; key?: string; checked?: () => boolean; disabled?: () => boolean }
export type Menu = [string, (MenuItem | '-')[]];

export const item = (label: string, run: () => void, key?: string, extra: Partial<MenuItem> = {}): MenuItem => ({ label, run, key, ...extra });

// The visual checkmark is decorative; assistive technology needs the actual state.
function menuState(it:MenuItem):{attrs:string;mark:string}{
  if(!it.checked)return {attrs:'role="menuitem"',mark:''};
  const checked=it.checked();
  return {attrs:'role="menuitemcheckbox" aria-checked="'+String(checked)+'"',mark:checked?'✓':''};
}

// Menu zamontowane w danym edytorze: korzysta z nich wyszukiwarka na telefonie.
const mounted = new WeakMap<Element, Menu[]>();
export const menusOf = (root: Element): Menu[] => mounted.get(root.querySelector('.menubar') ?? root) ?? [];

/** Tekst do porównywania: małe litery bez znaków diakrytycznych. */
export const plain = (t: string) => t.toLocaleLowerCase('pl').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/ł/g, 'l');
/** Pozycje pasujące do wpisanych słów, po polsku i w języku programu; niedostępne pomijamy. */
export function searchMenus(menus: Menu[], query: string): { it: MenuItem; menu: string }[] {
  const words = plain(query).split(/\s+/).filter(Boolean), hits: { it: MenuItem; menu: string }[] = [];
  if (!words.length) return hits;
  for (const [menu, items] of menus) for (const it of items) {
    if (it === '-' || it.disabled?.()) continue;
    const text = plain(`${it.label} ${menu} ${it.key ?? ''} ${T(it.label)} ${T(menu)}`);
    if (words.every((w) => text.includes(w))) hits.push({ it, menu });
  }
  return hits;
}

/** Które pozycje długiego menu chować pod „Więcej opcji”: wszystko spoza listy podstaw i zbędne kreski. */
export function foldedItems(items: (MenuItem | '-')[], basic?: string[]): boolean[] {
  if (!basic) return items.map(() => false);
  const set = new Set(basic), shown = items.map((it) => it !== '-' && set.has(it.label));
  return items.map((it, i) => {
    if (it !== '-') return !shown[i];
    const next = items.indexOf('-', i + 1); // kreska ma sens tylko między widocznymi grupami
    return !shown.slice(0, i).includes(true) || !shown.slice(i + 1, next < 0 ? undefined : next).includes(true);
  });
}

/** Wstawia pasek menu przed podanym elementem (zwykle paskiem narzędzi). `basics`: pozycje długich menu widoczne od razu. */
export function mountMenuBar(before: Element, menus: Menu[], basics: Record<string, string[]> = {}) {
  const bar = document.createElement('nav');
  bar.className = 'menubar';
  bar.innerHTML = menus.map(([name], i) => `<button type="button" data-m="${i}" aria-haspopup="true" aria-expanded="false">${esc(name)}</button>`).join('');
  before.parentElement!.insertBefore(bar, before);
  mounted.set(bar, menus);
  let pop: HTMLElement | null = null, open = -1;
  const close = () => {
    bar.children[open]?.setAttribute('aria-expanded', 'false');pop?.remove();pop=null;open=-1;
    bar.querySelectorAll('.on').forEach((b)=>b.classList.remove('on'));
    document.removeEventListener('mousedown',away,true);document.removeEventListener('pointerdown',away,true);document.removeEventListener('keydown',esck,true);
    window.removeEventListener('resize',viewportChanged);window.removeEventListener('scroll',scrolled,true);
  };
  const position=(popup:HTMLElement,anchor:HTMLElement)=>{
    const r=anchor.getBoundingClientRect(),width=Math.max(0,innerWidth-8);
    popup.style.maxWidth=width+'px';popup.style.minWidth=Math.min(250,width)+'px';
    const below=Math.max(0,innerHeight-r.bottom-8),above=Math.max(0,r.top-8);
    const moveAbove=below<Math.min(popup.scrollHeight,120)&&above>below;
    popup.style.maxHeight=(moveAbove?above:below)+'px';
    popup.style.top=moveAbove?'auto':Math.max(4,r.bottom)+'px';
    popup.style.bottom=moveAbove?Math.max(4,innerHeight-r.top)+'px':'auto';
    popup.style.left=Math.max(4,Math.min(r.left,innerWidth-popup.offsetWidth-4))+'px';
  };
  const viewportChanged=()=>{
    if(!pop)return;
    const restore=pop.contains(document.activeElement)&&open>=0?bar.children[open] as HTMLElement:null;
    close();if(restore?.isConnected)restore.focus({preventScroll:true});
  };
  const scrolled=(e:Event)=>{if(e.target instanceof Node&&pop?.contains(e.target))return;viewportChanged();};
  const attachDismiss=()=>{
    document.addEventListener('mousedown',away,true);document.addEventListener('pointerdown',away,true);
    window.addEventListener('resize',viewportChanged);window.addEventListener('scroll',scrolled,true);
  };
  const away = (e: Event) => { const t = e.target as Node; if (!pop?.contains(t) && !bar.contains(t)) close(); };
  const esck = (e: KeyboardEvent) => {
    if (!pop || e.isComposing || e.keyCode===229) return;
    const trigger = bar.children[open] as HTMLElement;
    const inMenu = pop.contains(e.target as Node);
    if (e.key === 'Escape' || e.key === 'Tab') {
      if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); }
      close();
      if (inMenu) trigger.focus();
      return;
    }
    if (e.altKey || e.ctrlKey || e.metaKey || (!inMenu && e.target !== trigger)) return;
    if (!['ArrowDown','ArrowUp','ArrowLeft','ArrowRight','Home','End'].includes(e.key)) return;
    e.stopPropagation();
    e.preventDefault();
    if (e.key === 'ArrowLeft' || e.key === 'ArrowRight') {
      show((open + menus.length + (e.key === 'ArrowLeft' ? -1 : 1)) % menus.length);
    }
    const short = pop.classList.contains('short');
    const items = Array.from(pop.querySelectorAll<HTMLButtonElement>('button:not(:disabled)')).filter((b) => !short || !b.classList.contains('adv'));
    const current = items.findIndex(b => b === document.activeElement);
    const last = items.length - 1;
    const next = e.key === 'End' ? last : e.key === 'ArrowUp' ? (current <= 0 ? last : current - 1)
      : e.key === 'ArrowDown' && current < last ? current + 1 : 0;
    (items[next] ?? (bar.children[open] as HTMLElement)).focus();
  };
  const show = (i: number) => {
    close(); open = i;
    const btn = bar.children[i] as HTMLElement; btn.classList.add('on'); btn.setAttribute('aria-expanded', 'true');
    const items = menus[i]![1];
    pop = document.createElement('div'); pop.className = 'menupop'; pop.setAttribute('role', 'menu');
    const folded = foldedItems(items, bar.closest('.writer.all-tools') ? undefined : basics[menus[i]![0]]), short = folded.includes(true);
    pop.classList.toggle('short', short);
    pop.innerHTML = items.map((it, k) => {
      const adv = folded[k] ? ' class="adv"' : '';
      if(it==='-')return `<hr${adv}>`;
      const state=menuState(it);
      return `<button type="button"${adv} ${state.attrs} data-i="${k}"${it.disabled?.() ? ' disabled' : ''}><i aria-hidden="true">${state.mark}</i><span>${esc(it.label)}</span><kbd>${esc(it.key ?? '')}</kbd></button>`;
    }).join('') + (short ? '<button type="button" class="menu-more" role="menuitem"><i aria-hidden="true">▾</i><span>Więcej opcji</span><kbd></kbd></button>' : '');
    pop.addEventListener('mousedown', (e) => e.preventDefault()); // nie gubimy zaznaczenia w edytorze
    pop.addEventListener('click', (e) => {
      e.stopPropagation();
      const b = (e.target as HTMLElement).closest<HTMLButtonElement>('button'); if (!b || b.disabled) return;
      if (b.classList.contains('menu-more')) {
        const full = pop!, focused = b === document.activeElement;
        full.classList.remove('short'); b.remove(); position(full, btn);
        if (focused) full.querySelector<HTMLButtonElement>('button.adv:not(:disabled)')?.focus();
        return;
      }
      const it = items[Number(b.dataset.i)]!;
      // A command may become unavailable while the popup is open (e.g.
      // after a protection or selection change). Re-check at activation.
      if(it!=='-' && it.disabled?.()){b.disabled=true;return;}
      const restore = pop?.contains(document.activeElement);
      close(); if (restore) btn.focus();
      if (it !== '-') it.run();
    });
    document.body.appendChild(pop);
    position(pop,btn);
    attachDismiss();document.addEventListener('keydown',esck,true);
  };
  bar.addEventListener('keydown', e => {
    const b = (e.target as HTMLElement).closest<HTMLElement>('[data-m]');
    if (!b || e.isComposing || e.keyCode===229 || e.altKey || e.ctrlKey || e.metaKey) return;
    const i = Number(b.dataset.m);
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      show(i);
      esck(e);
    } else if (e.key === 'ArrowLeft' || e.key === 'ArrowRight') {
      e.preventDefault(); e.stopPropagation();
      (bar.children[(i + menus.length + (e.key === 'ArrowLeft' ? -1 : 1)) % menus.length] as HTMLElement).focus();
    }
  });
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
  window.addEventListener('paker:leave', close, { once: true });

  // ---------- szukaj w menu (jak „Wyszukaj w menu” w Dokumentach Google, Alt+/)
  const q = document.createElement('input');
  q.type = 'search'; q.className = 'menusearch'; q.placeholder = '🔍 Szukaj w menu (Alt+/)'; q.title = 'Wpisz, co chcesz zrobić, np. „tabulator”, „wielkie litery”, „linijka”';q.setAttribute('aria-label','Szukaj w menu');
  bar.appendChild(q);
  let hits: { it: MenuItem; menu: string }[] = [], hi = 0, focusBack: Element | null = null;
  const closeSearch = () => { if (pop?.classList.contains('menu-hits')) close(); };
  const runHit = (k: number) => { const h = hits[k]; if (!h || !pop?.classList.contains('menu-hits') || h.it.disabled?.()) return; q.value = ''; closeSearch(); q.blur(); (focusBack as HTMLElement | null)?.focus?.(); h.it.run(); };
  const showHits = () => {
    close();
    hits = searchMenus(menus, q.value);
    if (!q.value.trim()) return;
    hi = 0;
    pop = document.createElement('div'); pop.className = 'menupop menu-hits'; pop.setAttribute('role', 'menu');
    pop.innerHTML = hits.length ? hits.map((h, k) => {
      const state=menuState(h.it);
      return `<button type="button" ${state.attrs} data-k="${k}" class="${k === 0 ? 'hl' : ''}"><i aria-hidden="true">${state.mark}</i><span>${esc(h.it.label)} <small>· ${esc(h.menu)}</small></span><kbd>${esc(h.it.key ?? '')}</kbd></button>`;
    }).join('') : '<p class="nohit">Nic nie znaleziono</p>';
    pop.addEventListener('mousedown', (e) => e.preventDefault());
    pop.addEventListener('click', (e) => { const b = (e.target as HTMLElement).closest<HTMLElement>('[data-k]'); if (b) runHit(Number(b.dataset.k)); });
    document.body.appendChild(pop);
    position(pop,q);
    attachDismiss();
  };
  q.addEventListener('mousedown', (e) => { e.stopPropagation(); if (document.activeElement !== q) focusBack = document.activeElement; });
  q.addEventListener('focus',e=>{if(e.relatedTarget instanceof HTMLElement && e.relatedTarget!==q && e.relatedTarget.isConnected)focusBack=e.relatedTarget;});
  q.addEventListener('input', e=>{if(!(e as InputEvent).isComposing)showHits();});
  q.addEventListener('compositionend',showHits);
  q.addEventListener('keydown', (e) => {
    if(e.isComposing || e.keyCode===229){e.stopPropagation();return;}
    const n = hits.length;
    if (e.key === 'Enter') { e.preventDefault(); runHit(hi); }
    else if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); q.value = ''; closeSearch(); (focusBack as HTMLElement | null)?.focus?.(); }
    else if (e.key === 'Tab') { closeSearch(); }
    else if ((e.key === 'ArrowDown' || e.key === 'ArrowUp') && n && pop?.classList.contains('menu-hits')) {
      e.preventDefault(); hi = (hi + (e.key === 'ArrowDown' ? 1 : n - 1)) % n;
      pop?.querySelectorAll('[data-k]').forEach((b, k) => b.classList.toggle('hl', k === hi));
      pop?.querySelector('.hl')?.scrollIntoView?.({ block: 'nearest' });
    }
  });
  const slash = (e: KeyboardEvent) => {
    if (!bar.isConnected) { document.removeEventListener('keydown', slash); return; }
    if (!e.isComposing && e.keyCode!==229 && e.altKey && !e.ctrlKey && (e.key === '/' || e.code === 'Slash')) { e.preventDefault(); focusBack = document.activeElement; q.focus(); q.select(); }
  };
  document.addEventListener('keydown', slash);
  window.addEventListener('paker:leave', () => {
    close(); closeSearch(); document.removeEventListener('keydown', slash);
  }, { once: true });
}

/** Okienko z dowolną treścią i przyciskiem zamknięcia; kliknięcie elementu z data-v zwraca jego wartość. */
export function sheet(root: HTMLElement, title: string, html: string, pick?: (v: string) => void) {
  const wrap = document.createElement('div');
  wrap.className = 'modal-bg';
  wrap.innerHTML = `<div class="modal" role="dialog" aria-modal="true" aria-label="${esc(title)}"><h3>${esc(title)}</h3>${html}<div class="row"><button type="button" class="btn" data-x="1">Zamknij</button></div></div>`;
  const previous=document.activeElement;
  root.appendChild(wrap);
  const close= (restore=true)=>{
    window.removeEventListener('paker:leave',leave);if(!wrap.isConnected)return;
    wrap.remove();
    if(restore&&previous instanceof HTMLElement&&previous.isConnected){
      const touch=previous.matches('input,textarea,[contenteditable="true"]')&&(navigator.maxTouchPoints>0||/Android/i.test(navigator.userAgent));
      if(!touch)previous.focus({preventScroll:true});
    }
  };
  const leave=()=>close(false);window.addEventListener('paker:leave',leave,{once:true});
  const controls=()=>Array.from(wrap.querySelectorAll<HTMLElement>('button:not(:disabled),input:not(:disabled):not([type=hidden]),select:not(:disabled),textarea:not(:disabled),a[href],[tabindex]:not([tabindex="-1"])')).filter(e=>!e.hidden&&!e.closest('[hidden]'));
  (controls()[0]??wrap.querySelector<HTMLElement>('[data-x]'))?.focus({preventScroll:true});
  wrap.addEventListener('mousedown', (e) => {if(e.target===wrap)e.preventDefault();});
  wrap.addEventListener('keydown',e=>{
    if(e.isComposing||e.keyCode===229){e.stopPropagation();return;}
    if(e.key==='Escape'){e.preventDefault();e.stopPropagation();close();return;}
    if(e.key==='Tab'){
      const items=controls();if(!items.length)return;
      const i=items.indexOf(document.activeElement as HTMLElement);
      if(i<0||(e.shiftKey?i===0:i===items.length-1)){e.preventDefault();e.stopPropagation();items[e.shiftKey?items.length-1:0].focus();}
    }
  });
  wrap.addEventListener('click', (e) => {
    const t = e.target as HTMLElement, v = t.closest<HTMLElement>('[data-v]')?.dataset.v;
    if (v !== undefined) { close(); pick?.(v); } else if (t === wrap || t.closest('[data-x]')) close();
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
  const app=root.querySelector('.writer')!;
  // The actual visible state remains authoritative even if storage is blocked.
  const on = !app.classList.contains('all-tools');
  try { localStorage.setItem(ALL_KEY, on ? '1' : '0'); } catch { /* bez zapamiętania */ }
  app.classList.toggle('all-tools', on);
  window.dispatchEvent(new Event('resize'));
}, '', { checked: () => !!root.querySelector('.writer.all-tools') });

/** Shared save dropdown for all editors, including short desktop windows. */
export function mountSaveMenu(trigger: HTMLElement, menu: HTMLElement) {
  const box = menu.parentElement!;
  const close = (restoreFocus=true) => {
    const restore=restoreFocus && menu.classList.contains('open') && menu.contains(document.activeElement);
    menu.classList.remove('open');
    trigger.setAttribute('aria-expanded', 'false');
    if(restore && trigger.isConnected)trigger.focus();
    document.removeEventListener('click', clickAway);
    window.removeEventListener('resize', resize);
  };
  const clickAway=(e:Event)=>close(e.target instanceof Node && menu.contains(e.target));
  const resize=()=>close();
  const open = () => {
    menu.classList.add('open');
    trigger.setAttribute('aria-expanded', 'true');
    menu.style.maxHeight = Math.max(50, window.innerHeight - menu.getBoundingClientRect().top - 8) + 'px';
    document.addEventListener('click', clickAway);
    window.addEventListener('resize', resize);
  };
  trigger.setAttribute('aria-controls', menu.id);
  trigger.setAttribute('aria-expanded', 'false');
  trigger.addEventListener('click', e => {
    e.stopPropagation();
    if (menu.classList.contains('open')) close(); else open();
  });
  box.addEventListener('focusout', e => {
    if (e.relatedTarget instanceof Node && !box.contains(e.relatedTarget)) close(false);
  });
  box.addEventListener('keydown', e => {
    if (e.isComposing || e.keyCode===229 || e.altKey || e.ctrlKey || e.metaKey) return;
    const shown = menu.classList.contains('open');
    if (!shown && e.key !== 'ArrowDown' && e.key !== 'ArrowUp') return;
    if (!['ArrowDown', 'ArrowUp', 'Home', 'End', 'Escape'].includes(e.key)) return;
    e.preventDefault();
    e.stopPropagation();
    if (e.key === 'Escape') { close(); trigger.focus(); return; }
    const items = Array.from(menu.querySelectorAll<HTMLButtonElement>('button:not(:disabled):not([hidden])'));
    if (!items.length) return;
    if (!shown) open();
    const i = items.findIndex(b => b === document.activeElement);
    const last = items.length - 1;
    const next = e.key === 'Home' ? 0 : e.key === 'End' ? last
      : e.key === 'ArrowUp' ? (i <= 0 ? last : i - 1) : (i + 1) % items.length;
    items[next].focus();
  });
  window.addEventListener('paker:leave', ()=>close(false), { once: true });
  return close;
}
