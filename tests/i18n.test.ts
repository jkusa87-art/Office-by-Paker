// @vitest-environment jsdom
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import { readFileSync } from 'node:fs';
import { Editor } from '@tiptap/core';
import { createExtensions } from '../src/writer/extensions';
import { openTableWizard, type TableSpec } from '../src/sheets/wizard';
import { openSlideWizard } from '../src/slides/wizard';
import { openWizard } from '../src/writer/wizard';
import { DOC_TYPES } from '../src/writer/doctemplates';
import { TEMPLATES } from '../src/writer/templates';
import { THEMES } from '../src/slides/model';

const source = readFileSync('public/i18n.js', 'utf8');
const rows = (JSON.parse(/var RAW = (".*");/.exec(source)![1]) as string).split('\n').map((r) => r.split('|'));
const LANGS = ['en', 'de', 'fr', 'es', 'it', 'pt', 'nl', 'cs', 'sk', 'uk', 'ru', 'tr', 'zh'];
const tick = () => new Promise((r) => setTimeout(r, 5));
type W = { T: (k: string, ...a: string[]) => string; PakerI18n?: unknown };
const w = () => window as unknown as W;
let observers: MutationObserver[] = [];
const editors: Editor[] = [];
const Native = MutationObserver;

async function use(lang: string) {
  localStorage.setItem('paker-lang', lang);
  (0, eval)(source);
  await tick();
}
beforeEach(() => {
  document.body.innerHTML = '';
  observers = [];
  vi.stubGlobal('MutationObserver', class extends Native { constructor(cb: MutationCallback) { super(cb); observers.push(this); } });
});
afterEach(() => { editors.splice(0).forEach(ed=>ed.destroy()); observers.forEach((o) => o.disconnect()); vi.unstubAllGlobals(); delete w().PakerI18n; localStorage.clear(); });

it('każdy wiersz słownika ma 14 języków, bez powtórek i z tymi samymi polami', () => {
  const keys = new Set<string>();
  const lossy = /^(To nie jest|Uszkodzony|Niepoprawn)/; // szczegóły techniczne pomijamy w tłumaczeniu
  for (const r of rows) {
    expect(r, r[0]).toHaveLength(14);
    expect(keys.has(r[0]), r[0]).toBe(false); keys.add(r[0]);
    const want = (r[0].match(/\{\d\}/g) ?? []).sort().join();
    r.forEach((t) => { expect(t.trim(), r[0]).not.toBe(''); if (!lossy.test(r[0])) expect((t.match(/\{\d\}/g) ?? []).sort().join(), r[0] + ' → ' + t).toBe(want); });
  }
});

/** Teksty i podpowiedzi w oknie, które nadal są polskim kluczem albo nie zostały przetłumaczone. */
function untranslated(root: Element, before: Set<string>) {
  return [...texts(root)].filter((t) => before.has(t) && /\p{L}{3}/u.test(t));
}
function texts(root: Element) {
  const out = new Set<string>(), walk = document.createTreeWalker(root, 5);
  for (let n: Node | null; (n = walk.nextNode());) {
    if (n.nodeType === 3) { if (n.nodeValue!.trim()) out.add(n.nodeValue!.replace(/\s+/g, ' ').trim()); }
    else for (const a of ['title', 'placeholder']) { const v = (n as Element).getAttribute(a); if (v) out.add(v); }
  }
  return out;
}
const same = new Set(['Mono', '(krok 1 z 4)', '(krok 1 z 3)'].concat(rows.flatMap((r) => r.slice(1).filter((t) => t === r[0]))));
// Use a real document state: the wizard now checks that its source document has not changed.
const editor = () => { const ed=new Editor({extensions:createExtensions(),content:'<p>Document</p>'}); editors.push(ed); return ed; };

for (const lang of LANGS) it(`kreatory są przetłumaczone: ${lang}`, async () => {
  for (const open of [
    () => openWizard(document.body, editor()),
    () => openTableWizard(document.body, () => {}),
    () => openSlideWizard(document.body, THEMES, () => {}),
  ]) {
    document.body.innerHTML = ''; open();
    const polish = texts(document.body);
    document.body.innerHTML = '';
    await use(lang);
    open(); await tick();
    expect(untranslated(document.body, polish).filter((t) => !same.has(t))).toEqual([]);
    observers.forEach((o) => o.disconnect()); delete w().PakerI18n;
  }
});

it('nazwy pism, wzorów i pól do wypełnienia mają tłumaczenia', async () => {
  await use('en');
  const c = { to: '', topic: '', formal: true, place: '', date: '' };
  const fields = DOC_TYPES.flatMap((d) => [...d.body(c).matchAll(/\[wpisz: ([^\]]+)\]/g)].map((m) => m[1]));
  const keys = new Set(rows.map((r) => r[0]));
  const missing = [...DOC_TYPES.map((d) => d.label), ...TEMPLATES.flatMap((t) => [t.name, t.desc]), ...fields]
    .filter((t) => !keys.has(t) && !['PESEL', 'm²', '7 / 14'].includes(t));
  expect([...new Set(missing)]).toEqual([]);
  // Treść wzorów zostaje po polsku, bo dotyczy polskiego prawa.
  expect(DOC_TYPES.find((d) => d.id === 'umowa-auto')!.body(c)).toContain('Kodeksu cywilnego');
});

for (const lang of ['de', 'uk', 'zh']) it(`gotowe kolumny zachowują rodzaj danych i sumę: ${lang}`, async () => {
  await use(lang);
  const apply = vi.fn<(s: TableSpec) => void>();
  openTableWizard(document.body, apply);
  const pre = document.querySelector<HTMLSelectElement>('#t-pre')!;
  pre.value = 'repair'; pre.dispatchEvent(new Event('change'));
  document.querySelector<HTMLButtonElement>('[data-x=go]')!.click(); await tick();
  const cols = apply.mock.calls[0][0].cols;
  expect(cols.map((c) => c.kind)).toEqual(['text', 'date', 'text', 'text', 'text', 'text', 'money', 'text']);
  expect(cols.map((c) => !!c.sum)).toEqual([false, false, false, false, false, false, true, false]);
  expect(cols[6].name).toBe(rows.find((r) => r[0] === 'Koszt')![['pl', ...LANGS].indexOf(lang)]);
});

it('ikona, skrót i wielokropek nie przeszkadzają, a tłumaczenie nie jest tłumaczone drugi raz', async () => {
  await use('cs');
  document.body.innerHTML = '<p id="a">📝 Kreator dokumentu</p><p id="b" title="Pochylenie (Ctrl+I)">Dane</p>';
  await tick();
  expect(document.querySelector('#a')!.textContent).toBe('📝 Průvodce dokumentem');
  expect(document.querySelector('#b')!.getAttribute('title')).toBe('Kurzíva (Ctrl+I)');
  const data = rows.find((r) => r[0] === 'Dane');
  if (data) { document.querySelector('#b')!.appendChild(document.createElement('i')); await tick(); expect(document.querySelector('#b')!.textContent).toBe(data[8]); }
  expect(w().T('nieznany tekst')).toBe('nieznany tekst');
  expect(w().T('constructor')).toBe('constructor');
});
