// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { mountMobile, type MobileAction } from '../src/mobile';
import { foldedItems, item, mountMenuBar, searchMenus, type Menu } from '../src/menubar';
import { mountWriter } from '../src/writer/writer';
import { mountSlides } from '../src/slides/slideapp';

afterEach(() => { window.dispatchEvent(new Event('paker:leave')); document.body.replaceChildren(); localStorage.clear(); delete (globalThis as { PakerI18n?: unknown }).PakerI18n; });
const noop = () => {};
vi.stubGlobal('ResizeObserver', class { observe() {} unobserve() {} disconnect() {} });
const names = (root: ParentNode, sel: string) => Array.from(root.querySelectorAll(sel), (b) => b.textContent);

function phone(more: MobileAction[], menus: Menu[] = [], insert: MobileAction[] = []) {
  const root = document.body.appendChild(document.createElement('main'));
  root.innerHTML = '<div class="writer"><div class="topbar"></div><div class="toolbar"></div></div>';
  mountMenuBar(root.querySelector('.toolbar')!, menus);
  mountMobile(root, { bar: [], insert, more, save: noop });
  const open = (title: string) => root.querySelector<HTMLButtonElement>(`.m-actions [title="${title}"]`)!.click();
  const type = (q: string) => { const f = root.querySelector<HTMLInputElement>('.m-find')!; f.value = q; f.dispatchEvent(new InputEvent('input', { bubbles: true })); };
  return { root, open, type };
}

it('menu „Więcej” ma zwinięte działy i otwiera jeden naraz', () => {
  const run = vi.fn(), d = phone([['Plik', null], ['📄 Nowy', run], ['Edycja', null], ['Zaznacz wszystko', noop]]);
  d.open('Więcej');
  const heads = () => Array.from(d.root.querySelectorAll<HTMLButtonElement>('.m-sec'));
  expect(heads().map((b) => b.textContent)).toEqual(['Plik', 'Edycja']);
  expect(names(d.root, '.m-in button')).toEqual([]);
  heads()[1].click(); expect(names(d.root, '.m-in button')).toEqual(['Zaznacz wszystko']);
  heads()[0].click(); expect(names(d.root, '.m-in button')).toEqual(['📄 Nowy']);
  d.root.querySelector<HTMLButtonElement>('.m-in button')!.click();
  expect(run).toHaveBeenCalledOnce(); expect(d.root.querySelector('.m-sheet')).toBeNull();
});

it('szukanie na telefonie obejmuje „Wstaw” i całe menu z komputera, bez powtórek i niedostępnych', () => {
  const wide = vi.fn(), d = phone([['Plik', null], ['📄 Nowy wykres', noop]], [['Format', [item('Wykres łączony…', wide), item('Nowy wykres…', noop), item('Wykres zablokowany', noop, '', { disabled: () => true })]]], [['Wstaw', null], ['📊 Wykres', noop]]);
  d.open('Więcej'); d.type('WYKRES');
  expect(names(d.root, '.m-list button')).toEqual(['📊 Wykres', '📄 Nowy wykres', 'Wykres łączony…']);
  d.type('laczony'); d.root.querySelector<HTMLButtonElement>('.m-list button')!.click();
  expect(wide).toHaveBeenCalledOnce();
  d.open('Więcej'); d.type('xyz'); expect(d.root.querySelector('.m-list')!.textContent).toBe('Nic nie znaleziono');
  d.type(''); expect(names(d.root, '.m-sec')).toEqual(['Plik']);
});

it('kafelki „Wstaw” rozdzielają ikonę i nazwę', () => {
  const d = phone([], [], [['Wstaw', null], ['🖼 Obraz', noop], ['Wiersz', noop, undefined, '▤'], ['T Pole tekstowe', noop]]);
  d.open('Wstaw');
  expect(names(d.root, '.m-tile i')).toEqual(['🖼', '▤', 'T']);
  expect(names(d.root, '.m-tile span')).toEqual(['Obraz', 'Wiersz', 'Pole tekstowe']);
});

it('szukanie w menu działa też w języku programu', () => {
  (globalThis as { PakerI18n?: unknown }).PakerI18n = { T: (k: string) => k === 'Podział strony' ? 'Page break' : k };
  const menus: Menu[] = [['Wstaw', [item('Podział strony', noop)]]];
  expect(searchMenus(menus, 'page')).toHaveLength(1); expect(searchMenus(menus, 'podzial')).toHaveLength(1); expect(searchMenus(menus, ' ')).toHaveLength(0);
});

it('długie menu pokazuje podstawy, a „Więcej opcji” resztę', () => {
  const items = [item('A', noop), '-' as const, item('B', noop), '-' as const, item('C', noop), item('D', noop)];
  expect(foldedItems(items, ['A', 'D'])).toEqual([false, true, true, false, true, false]);
  expect(foldedItems(items)).not.toContain(true);
  const root = document.body.appendChild(document.createElement('main')); root.innerHTML = '<div class="writer"><div class="toolbar"></div></div>';
  mountMenuBar(root.querySelector('.toolbar')!, [['M', items]], { M: ['A', 'D'] });
  const open = () => root.querySelector<HTMLButtonElement>('.menubar button')!.click();
  open(); const pop = document.querySelector('.menupop')!;
  expect(pop.classList.contains('short')).toBe(true);
  pop.querySelector<HTMLButtonElement>('.menu-more')!.click();
  expect(pop.isConnected).toBe(true); expect(pop.classList.contains('short')).toBe(false); expect(pop.querySelector('.menu-more')).toBeNull();
  open(); root.querySelector('.writer')!.classList.add('all-tools'); open();
  expect(document.querySelector('.menupop')!.classList.contains('short')).toBe(false);
});

it.each([['Dokumenty', mountWriter, { Wstaw: 16, Format: 15, Tabela: 13 }], ['Prezentacje', mountSlides, { Wstaw: 12, Slajd: 14, Format: 14, Tabela: 12, Animacja: 10 }]] as const)('%s: każda podstawowa pozycja istnieje w swoim menu', async (_n, mount, want) => {
  const root = document.body.appendChild(document.createElement('main'));
  await (mount as (r: HTMLElement) => Promise<unknown>)(root);
  for (const [name, count] of Object.entries(want)) {
    const b = Array.from(root.querySelectorAll<HTMLButtonElement>('.menubar button')).find((x) => x.textContent === name)!;
    b.click();
    expect(document.querySelectorAll('.menupop.short > button:not(.adv):not(.menu-more)'), name).toHaveLength(count);
    b.click();
  }
});

it('dotknięcie pola szukania nie zamyka menu, gdy przesunie się ono pod palcem', () => {
  const d = phone([['Plik', null], ['📄 Nowy', noop]]); d.open('Więcej');
  const bg = d.root.querySelector<HTMLElement>('.m-sheet-bg')!;
  d.root.querySelector('.m-find')!.dispatchEvent(new Event('pointerdown', { bubbles: true })); bg.click();
  expect(bg.isConnected).toBe(true);
  bg.dispatchEvent(new Event('pointerdown', { bubbles: true })); bg.click();
  expect(bg.isConnected).toBe(false);
});
