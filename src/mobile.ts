// Prosty widok na telefon: wąska góra (cofnij, ponów, wstaw, menu), treść na cały ekran i jeden rząd podstawowych przycisków na dole.
// Przyciski niczego nie robią same – wywołują te z pełnego paska (ukrytego), więc obie wersje działają identycznie.
import { isNative } from './ui';

const QUERY = '(max-width: 700px), (pointer: coarse) and (max-height: 500px)';
export const isPhone = (): boolean => typeof matchMedia === 'function' && matchMedia(QUERY).matches;

export type MobileItem =
  | { id: string; label: string; title: string; when?: () => boolean } // klika przycisk o tym id
  | { color: string; label: string; title: string } // wybór koloru jak w polu o tym id
  | { select: string; title: string } // kopia listy wyboru
  | { step: string; dir: 1 | -1; label: string; title: string } // większa / mniejsza pozycja listy (rozmiar czcionki)
  | { run: () => void; label: string; title: string; when?: () => boolean };
export type MobileAction = [string, (() => void) | null]; // bez akcji = nagłówek działu

export interface MobileOpts { bar: MobileItem[]; insert: MobileAction[]; more: MobileAction[]; extra?: MobileItem[]; save: () => void }

/** Formaty z rozwijanego menu pełnego paska. W aplikacji na Androidzie drukowanie nie działa, więc go nie pokazujemy. */
export const saveActions = (root: HTMLElement): MobileAction[] =>
  Array.from(root.querySelectorAll<HTMLButtonElement>('#savemenu button'))
    .filter((b) => !(isNative() && /^(print|pdf)$/.test(b.dataset.fmt ?? '')))
    .map((b) => [`💾 ${b.textContent}`, () => b.click()]);

export function mountMobile(root: HTMLElement, opts: MobileOpts) {
  const app = root.querySelector<HTMLElement>('.writer')!;
  const top = app.querySelector<HTMLElement>('.topbar')!;
  const el = <T extends HTMLElement>(id: string) => root.querySelector<T>('#' + id);
  const click = (id: string) => el(id)?.click();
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
      own.addEventListener('pointerdown', () => { own.value = el<HTMLInputElement>(it.color)?.value ?? own.value; });
      own.addEventListener('input', () => { const src = el<HTMLInputElement>(it.color); if (!src) return; src.value = own.value; src.dispatchEvent(new Event('input')); l.style.borderBottomColor = own.value; });
      return l;
    }
    if ('select' in it) {
      const src = el<HTMLSelectElement>(it.select)!;
      const s = src.cloneNode(true) as HTMLSelectElement; s.removeAttribute('id'); s.className = 'm-select'; s.title = it.title;
      s.addEventListener('change', () => { src.value = s.value; src.dispatchEvent(new Event('change')); });
      updaters.push(() => { s.value = src.value; });
      return s;
    }
    if ('step' in it) return button(it.label, it.title, () => {
      const s = el<HTMLSelectElement>(it.step)!;
      const i = Math.min(s.options.length - 1, Math.max(0, s.selectedIndex + it.dir));
      s.selectedIndex = i; s.dispatchEvent(new Event('change'));
    });
    const b = 'id' in it ? button(it.label, it.title, () => click(it.id)) : button(it.label, it.title, it.run);
    updaters.push(() => {
      if (it.when) b.hidden = !it.when();
      if ('id' in it) b.classList.toggle('on', !!el(it.id)?.classList.contains('active') || !!el(it.id)?.classList.contains('rec'));
    });
    return b;
  };

  // lista wysuwana od dołu („+” i „⋮”)
  let sheet: HTMLElement | null = null;
  const closeSheet = () => { sheet?.remove(); sheet = null; };
  const openSheet = (items: MobileAction[]) => {
    closeSheet();
    sheet = document.createElement('div'); sheet.className = 'm-sheet-bg';
    const box = document.createElement('div'); box.className = 'm-sheet';
    for (const [label, run] of items) {
      if (!run) { const h = document.createElement('div'); h.className = 'm-head'; h.textContent = label; box.appendChild(h); continue; }
      box.appendChild(button(label, label, () => { closeSheet(); run(); }, 'm-row'));
    }
    sheet.appendChild(box); app.appendChild(sheet);
    sheet.addEventListener('click', (e) => { if (e.target === sheet) closeSheet(); });
  };

  // „Zapisz” w ostatnim formacie pliku i „Zapisz jako” z wyborem formatu
  const saveSheet = () => openSheet([
    ['💾 Zapisz', opts.save],
    ['Zapisz jako', null], ...saveActions(root),
    ['Nazwa pliku', null], ['✏️ Zmień nazwę', () => el<HTMLInputElement>('title')?.select()],
  ]);

  const actions = document.createElement('div'); actions.className = 'm-actions';
  for (const it of opts.extra ?? []) actions.appendChild(make(it));
  actions.append(
    button('↶', 'Cofnij', () => click('undo')), button('↷', 'Ponów', () => click('redo')),
    button('＋', 'Wstaw', () => openSheet(opts.insert)),
    button('💾', 'Zapisz', saveSheet),
    button('⋮', 'Więcej', () => openSheet([['Zapisywanie', null], ['💾 Zapisz', opts.save], ['💾 Zapisz jako…', saveSheet], ...opts.more, ['Wszystkie narzędzia', () => setFull(true)]])),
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
  const toolbar = app.querySelector('.toolbar');
  if (toolbar) new MutationObserver(update).observe(toolbar, { subtree: true, attributes: true, attributeFilter: ['class', 'hidden', 'style'] });
  for (const id of ['voice']) { const v = el(id); if (v) new MutationObserver(update).observe(v, { attributes: true, attributeFilter: ['class'] }); }
  document.addEventListener('selectionchange', () => { if (app.isConnected) requestAnimationFrame(update); });

  const mq = typeof matchMedia === 'function' ? matchMedia(QUERY) : null;
  const apply = () => { app.classList.toggle('mobile', !!mq?.matches); if (!mq?.matches) { closeSheet(); app.classList.remove('m-full'); } update(); resized(); };
  mq?.addEventListener('change', () => { if (app.isConnected) apply(); });
  apply();
}
