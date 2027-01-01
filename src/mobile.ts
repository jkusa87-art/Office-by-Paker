// Prosty widok na telefon: wąska góra (cofnij, ponów, wstaw, menu), treść na cały ekran i jeden rząd podstawowych przycisków na dole.
// Przyciski niczego nie robią same – wywołują te z pełnego paska (ukrytego), więc obie wersje działają identycznie.
const QUERY = '(max-width: 700px), (pointer: coarse) and (max-height: 500px)';
export const isPhone = (): boolean => typeof matchMedia === 'function' && matchMedia(QUERY).matches;

import { T } from './i18n';
import { menusOf, plain, searchMenus } from './menubar';

export type MobileItem =
  | { id: string; label: string; title: string; when?: () => boolean } // klika przycisk o tym id
  | { color: string; label: string; title: string } // wybór koloru jak w polu o tym id
  | { select: string; title: string } // kopia listy wyboru
  | { step: string; dir: 1 | -1; label: string; title: string } // większa / mniejsza pozycja listy (rozmiar czcionki)
  | { run: () => void; label: string; title: string; when?: () => boolean };
export type MobileAction = [label: string, run: (() => void) | null, when?: () => boolean, icon?: string]; // bez akcji = nagłówek działu

export interface MobileOpts { bar: MobileItem[]; insert: MobileAction[]; more: MobileAction[]; extra?: MobileItem[]; save: () => void; find?: () => void }

/** Formaty zapisu i drukowanie z rozwijanego menu pełnego paska. */
export const saveActions = (root: HTMLElement): MobileAction[] =>
  Array.from(root.querySelectorAll<HTMLButtonElement>('#savemenu button'))
    .filter(b=>!b.disabled && !b.hidden)
    .map((b) => [`${/^(print|pdf)$/.test(b.dataset.fmt ?? '') ? '🖨' : '💾'} ${b.textContent}`, () => {if(b.isConnected && !b.disabled && !b.hidden)b.click();}]);

export function mountMobile(root: HTMLElement, opts: MobileOpts) {
  const app = root.querySelector<HTMLElement>('.writer')!;
  const top = app.querySelector<HTMLElement>('.topbar')!;
  const el = <T extends HTMLElement>(id: string) => root.querySelector<T>('#' + id);
  const click = (id: string) => {const source=el<HTMLButtonElement>(id);if(source&&!source.disabled&&!source.hidden)source.click();};
  const updaters: (() => void)[] = [];

  const button = (label: string, title: string, run: () => void, cls = 'm-btn') => {
    const b = document.createElement('button');
    b.type = 'button'; b.className = cls; b.title = title; b.setAttribute('aria-label', title); b.innerHTML = label;
    b.addEventListener('mousedown', (e) => e.preventDefault()); // nie chowamy klawiatury i nie gubimy zaznaczenia
    b.addEventListener('click', (e) => { e.stopPropagation(); run(); });
    return b;
  };
  const make = (it: MobileItem): HTMLElement => {
    if ('color' in it) {
      const l = document.createElement('label'); l.className = 'm-btn m-color'; l.title = it.title; l.innerHTML = `${it.label}<input type="color" aria-label="${it.title}">`;
      const own = l.querySelector('input')!;
      own.addEventListener('pointerdown', () => { const src=el<HTMLInputElement>(it.color);if(src&&!src.disabled&&!src.hidden)own.value=src.value; });
      own.addEventListener('input', () => { const src = el<HTMLInputElement>(it.color); if (!src || src.disabled || src.hidden) return; src.value = own.value; src.dispatchEvent(new Event('input')); l.style.borderBottomColor = own.value; });
      updaters.push(() => {
        const src = el<HTMLInputElement>(it.color);
        l.hidden=!!src?.hidden;own.disabled = !src || src.disabled || !!src.hidden;
        if (src) { own.value = src.value; l.style.borderBottomColor = src.value; }
      });
      return l;
    }
    if ('select' in it) {
      const initial=el<HTMLSelectElement>(it.select);
      const s=initial ? initial.cloneNode(true) as HTMLSelectElement : document.createElement('select'); s.removeAttribute('id'); s.className = 'm-select'; s.title = it.title; s.setAttribute('aria-label',it.title);
      s.addEventListener('change', () => {
        const src=el<HTMLSelectElement>(it.select);
        if(!src){s.disabled=true;return;}
        const option=Array.from(src.options).find(o=>o.value===s.value);
        if(src.disabled || src.hidden || !option || option.disabled || option.closest('optgroup')?.disabled){s.value=src.value;return;}
        src.value = s.value; src.dispatchEvent(new Event('change'));
      });
      updaters.push(() => {
        // Imported/custom formats may replace the source select entirely.
        const src=el<HTMLSelectElement>(it.select);
        if(!src){s.disabled=true;return;}
        if (s.innerHTML !== src.innerHTML) s.replaceChildren(...Array.from(src.childNodes, node=>node.cloneNode(true)));
        s.value = src.value;
        s.hidden=!!src.hidden;s.disabled = src.disabled||!!src.hidden;
      });
      return s;
    }
    if ('step' in it) {
      const next = (s: HTMLSelectElement) => {
        for (let i = s.selectedIndex + it.dir; i >= 0 && i < s.options.length; i += it.dir) {
          const option = s.options[i];
          if (!option.disabled && !option.closest('optgroup')?.disabled) return i;
        }
        return -1;
      };
      const b = button(it.label, it.title, () => {
        const s = el<HTMLSelectElement>(it.step);
        if (!s || s.disabled || s.hidden) return;
        const i = next(s);
        if (i < 0) return;
        s.selectedIndex = i; s.dispatchEvent(new Event('change'));
      });
      updaters.push(() => { const s = el<HTMLSelectElement>(it.step); b.hidden=!!s?.hidden;b.disabled = !s || s.disabled || !!s.hidden || next(s) < 0; });
      return b;
    }
    const b = 'id' in it ? button(it.label, it.title, () => click(it.id)) : button(it.label, it.title, it.run);
    updaters.push(() => {
      b.hidden = !!it.when && !it.when();
      if ('id' in it) {
        const source = el<HTMLButtonElement>(it.id);
        b.hidden ||= !!source?.hidden;
        b.disabled = !source || !!source.disabled || !!source.hidden;
        const on=!!source?.classList.contains('active') || !!source?.classList.contains('rec');
        b.classList.toggle('on',on);
        const pressed=source?.getAttribute('aria-pressed');
        if(pressed==='true'||pressed==='false'||pressed==='mixed')b.setAttribute('aria-pressed',pressed);
        else b.removeAttribute('aria-pressed');
      }
    });
    return b;
  };

  // lista wysuwana od dołu („+” i „⋮”)
  let sheet: HTMLElement | null = null;
  let sheetPrevious: Element | null = null;
  const closeSheet = (restore=true) => {
    if(!sheet)return;
    const wasOpen=sheet.isConnected, previous=sheetPrevious;
    sheet.remove();sheet=null;sheetPrevious=null;
    if(restore&&wasOpen&&previous instanceof HTMLElement&&previous.isConnected){
      const touchEditor=previous.matches('input,textarea,[contenteditable="true"]') &&
        (navigator.maxTouchPoints>0 || /Android/i.test(navigator.userAgent));
      if(!touchEditor)previous.focus({preventScroll:true});
    }
  };
  /** `grid`: duże kafelki z ikoną; `menu`: kafelki najczęstszych poleceń, szukanie i zwinięte działy. */
  const openSheet = (items: MobileAction[], title: string, look: 'list' | 'grid' | 'menu' = 'list', quick: MobileAction[] = []) => {
    closeSheet(false);
    items = items.filter((it) => !it[2] || it[2]());
    sheetPrevious=document.activeElement;
    const overlay=document.createElement('div');sheet=overlay;overlay.className = 'm-sheet-bg';
    const box = document.createElement('div'); box.className = 'm-sheet';
    box.setAttribute('role','dialog');box.setAttribute('aria-modal','true');box.setAttribute('aria-label',title);
    const cancel=button('Zamknij','Zamknij',()=>closeSheet(),'m-x');cancel.dataset.action='cancel';
    const div = (cls: string, text = '') => { const d = document.createElement('div'); d.className = cls; d.textContent = text; return d; };
    box.append(cancel, div('m-title', title));
    const row = ([label, run]: MobileAction) => button(label, label, () => { closeSheet(); run!(); }, 'm-row');
    const tile = ([label, run, , icon]: MobileAction) => {
      const text = T(label), m = /^([^\p{L}\d]\S*|[Tπ])\s+(.+)$/u.exec(text);
      const b = button('', text, () => { closeSheet(); run!(); }, 'm-tile');
      const i = document.createElement('i'), s = document.createElement('span');
      i.setAttribute('aria-hidden', 'true'); i.textContent = icon ?? m?.[1] ?? ''; s.textContent = icon ? text : m?.[2] ?? text;
      b.append(i, s);
      b.title = s.textContent; b.setAttribute('aria-label', b.title);
      return b;
    };
    const tiles = (list: MobileAction[]) => { const g = div('m-tiles'); g.append(...list.map(tile)); return g; };
    // działy: nagłówek i to, co pod nim
    const parts: { head: string; rows: MobileAction[] }[] = [];
    for (const it of items) { if (!it[1]) parts.push({ head: it[0], rows: [] }); else { if (!parts.length) parts.push({ head: '', rows: [] }); parts[parts.length - 1].rows.push(it); } }
    if (look !== 'menu') {
      for (const { head, rows } of parts) {
        if (head && head !== title) box.appendChild(div('m-head', head));
        if (look === 'grid') box.appendChild(tiles(rows)); else box.append(...rows.map(row));
      }
    } else {
      if (quick.length) box.appendChild(tiles(quick));
      const find = document.createElement('input'), list = div('m-list');
      find.type = 'search'; find.className = 'm-find'; find.placeholder = 'Szukaj w menu'; find.setAttribute('aria-label', 'Szukaj w menu'); find.enterKeyHint = 'search';
      let open = -1;
      const sections = () => {
        list.replaceChildren();
        parts.forEach(({ head, rows }, n) => {
          if (!head) { list.append(...rows.map(row)); return; }
          const h = button('', head, () => { open = open === n ? -1 : n; sections(); const now = list.querySelectorAll<HTMLElement>('.m-sec')[n]; now?.focus({ preventScroll: true }); now?.scrollIntoView?.({ block: 'nearest' }); }, 'm-row m-sec');
          h.textContent = head; h.setAttribute('aria-expanded', String(open === n));
          list.appendChild(h);
          if (open === n) { const inner = div('m-in'); inner.append(...rows.map(row)); list.appendChild(inner); }
        });
        const all = button('Wszystkie narzędzia', 'Wszystkie narzędzia', () => { closeSheet(); setFull(true); }, 'm-row m-all');
        list.appendChild(all);
      };
      const bare = (t: string) => plain(t).replace(/^[^\p{L}\d]+/u, '').replace(/…$/, '').trim();
      const results = () => {
        const words = plain(find.value).split(/\s+/).filter(Boolean);
        if (!words.length) { sections(); return; }
        const seen = new Set<string>(), found: MobileAction[] = [];
        const add = (it: MobileAction) => { const k = bare(it[0]); if (!seen.has(k)) { seen.add(k); found.push(it); } };
        for (const it of [...quick, ...opts.insert, ...items]) if (it[1] && (!it[2] || it[2]()) && words.every((w) => plain(`${it[0]} ${T(it[0])}`).includes(w))) add(it);
        // wszystko, co jest w menu na komputerze, da się znaleźć także tutaj
        for (const { it } of searchMenus(menusOf(app), find.value)) if (!/^(Wszystkie przyciski na pasku|Skróty klawiszowe|Szukaj w menu…)$/.test(it.label)) add([it.label, () => { if (!it.disabled?.()) it.run(); }]);
        list.replaceChildren(...(found.length ? found.map(row) : [div('m-none', 'Nic nie znaleziono')]));
      };
      find.addEventListener('input', (e) => { if (!(e as InputEvent).isComposing) results(); });
      find.addEventListener('compositionend', results);
      find.addEventListener('focus', () => overlay.classList.add('m-finding')); // klawiatura zasłania dół ekranu, więc menu przechodzi na górę
      find.addEventListener('keydown', (e) => { if (e.key === 'Enter' && !e.isComposing && e.keyCode !== 229 && find.value.trim()) { e.preventDefault(); list.querySelector<HTMLButtonElement>('button')?.click(); } });
      box.append(find, list);
      sections();
    }
    overlay.appendChild(box); app.appendChild(overlay);
    // Dotknięcie pola szukania przesuwa menu na górę, więc puszczenie palca wypada już na tle: to nie jest zamknięcie.
    let pressed: EventTarget | null = null;
    overlay.addEventListener('pointerdown', (e) => { pressed = e.target; });
    overlay.addEventListener('click', (e) => { const outside = !pressed || pressed === overlay; pressed = null; if (e.target === overlay && outside) closeSheet(); });
    overlay.addEventListener('keydown',e=>{
      if(e.isComposing || e.keyCode===229){e.stopPropagation();return;}
      if(e.key==='Escape'){e.preventDefault();e.stopPropagation();closeSheet();return;}
      if(e.key==='Tab'){
        const controls=Array.from(box.querySelectorAll<HTMLButtonElement>('button:not(:disabled):not([hidden]),input'));
        if(!controls.length)return;
        const current=controls.indexOf(document.activeElement as HTMLButtonElement);
        if(current<0 || (e.shiftKey?current===0:current===controls.length-1)){
          e.preventDefault();e.stopPropagation();controls[e.shiftKey?controls.length-1:0].focus();
        }
      }
    });
    cancel.focus({preventScroll:true});
  };

  // „Zapisz” w ostatnim formacie pliku i „Zapisz jako” z wyborem formatu
  const saveSheet = () => openSheet([
    ['💾 Zapisz', opts.save],
    ['📤 Udostępnij…', () => click('share')],
    ['Zapisz jako', null], ...saveActions(root),
    ['Nazwa pliku', null], ['✏️ Zmień nazwę', () => el<HTMLInputElement>('title')?.select()],
  ], 'Zapisywanie');

  const printer = () => Array.from(root.querySelectorAll<HTMLButtonElement>('#savemenu button')).find((b) => /^(print|pdf)$/.test(b.dataset.fmt ?? '') && !b.disabled && !b.hidden);
  const print = () => printer()?.click();

  const actions = document.createElement('div'); actions.className = 'm-actions';
  for (const it of opts.extra ?? []) actions.appendChild(make(it));
  actions.append(
    make({id:'undo',label:'↶',title:'Cofnij'}), make({id:'redo',label:'↷',title:'Ponów'}),
    button('＋', 'Wstaw', () => openSheet(opts.insert,'Wstaw','grid')),
    button('💾', 'Zapisz', saveSheet),
    button('⋮', 'Więcej', () => openSheet(opts.more, 'Więcej', 'menu', [['💾 Zapisz', opts.save], ['📤 Udostępnij…', () => click('share')], ['🖨 Drukuj', print, () => !!printer()], ['🔍 Znajdź', () => opts.find ? opts.find() : click('find'), () => !!opts.find || !!el('find')]].filter((q) => !q[2] || (q[2] as () => boolean)()) as MobileAction[])),
  );
  top.appendChild(actions);

  const bar = document.createElement('div'); bar.className = 'm-bar';
  for (const it of opts.bar) bar.appendChild(make(it));
  app.appendChild(bar);

  const back = button('✕ Wróć do prostego widoku', 'Wróć do prostego widoku', () => setFull(false), 'm-back');
  app.appendChild(back);
  const resized = () => window.dispatchEvent(new Event('resize'));
  function setFull(on: boolean) { app.classList.toggle('m-full', on); resized(); }

  const update = () => updaters.forEach((u) => u());
  const observer = new MutationObserver(update);
  const toolbar = app.querySelector('.toolbar');
  if (toolbar) observer.observe(toolbar, { subtree: true, childList:true, attributes: true, attributeFilter: ['class', 'hidden', 'style', 'disabled', 'selected', 'value','aria-pressed'] });
  for (const id of ['voice','undo','redo', ...[...opts.bar,...(opts.extra??[])].flatMap(item=>'id' in item?[item.id]:'select' in item?[item.select]:'step' in item?[item.step]:'color' in item?[item.color]:[])]) {
    const source=el(id);
    if(source && !toolbar?.contains(source)) observer.observe(source,{subtree:true,childList:true,attributes:true,attributeFilter:['class','hidden','disabled','selected','value','aria-pressed']});
  }
  let frame:number|undefined;
  const onSelection = () => {
    if (!app.isConnected || frame!==undefined) return;
    frame=requestAnimationFrame(()=>{frame=undefined;if(app.isConnected)update();});
  };
  document.addEventListener('selectionchange', onSelection);
  const onSourceChange=(e:Event)=>{
    // The capture-phase listener must not reset a mobile clone before its own handler copies the choice to the source.
    if (e.target instanceof Element && e.target.closest('.m-bar,.m-actions')) return;
    update();
  };
  root.addEventListener('change',onSourceChange,true);
  root.addEventListener('input',onSourceChange,true);
  const mq = typeof matchMedia === 'function' ? matchMedia(QUERY) : null;
  const apply = () => { app.classList.toggle('mobile', !!mq?.matches); if (!mq?.matches) { closeSheet(false); app.classList.remove('m-full'); } update(); resized(); };
  const mqChange=()=>{if(app.isConnected)apply();};
  mq?.addEventListener('change', mqChange);
  window.addEventListener('paker:leave',()=>{
    observer.disconnect();
    document.removeEventListener('selectionchange',onSelection);
    root.removeEventListener('change',onSourceChange,true);
    root.removeEventListener('input',onSourceChange,true);
    mq?.removeEventListener('change',mqChange);
    if(frame!==undefined)cancelAnimationFrame(frame);
    closeSheet(false);
  },{once:true});
  apply();
}
