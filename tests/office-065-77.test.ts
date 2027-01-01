// @vitest-environment jsdom
import { readFileSync } from 'node:fs';
import { afterEach, describe, expect, it } from 'vitest';
import { columnCuts, columnSize, rowSpace } from '../src/writer/pagination';
import { layoutSections, sectionPrintCss } from '../src/writer/pagesections';
import { cmToPx, defaultPage } from '../src/io/page';

const tick = () => new Promise((r) => setTimeout(r, 5));
afterEach(() => { localStorage.clear(); document.body.innerHTML = ''; delete (window as any).PakerI18n; });

describe('0.65.77: kolumny i strony poziome', () => {
  it('odstęp przed kolumnami kończy się tuż za granicą rzędu', () => {
    expect(rowSpace(150, 300)).toBeCloseTo(150.1); expect(rowSpace(300, 300)).toBeCloseTo(0.1);
    expect(rowSpace(300.05, 300)).toBeCloseTo(0.05); expect(rowSpace(301, 300)).toBeCloseTo(299.1);
    expect(columnSize(930.519)).toBe(930.515625);
  });
  it('dokument z kolumnami dostaje kartkę dla każdego ułożenia, a zbędny podział przy zmianie ułożenia nie tworzy strony', () => {
    const sheet = document.createElement('div'), doc = document.createElement('div'), style = document.createElement('style'), page = { ...defaultPage(), cols: 2, colLine: true };
    sheet.id = 'sheet'; doc.className = 'doc'; sheet.append(doc); document.body.append(sheet, style);
    doc.innerHTML = '<p>a</p><div data-page-break class="pagebreak"></div><div data-page-sect data-orient="landscape" class="page-sect"><p>b</p></div><div data-page-break class="pagebreak"></div><p>c</p>';
    const at = layoutSections(doc, sheet, style, page);
    expect(at.papers.map((p) => p.page.landscape)).toEqual([false, true, false]); expect(at.cuts.map((c) => c.turn)).toEqual([true, true]);
    expect(at.papers.map((p) => p.lines.length)).toEqual([1, 0, 1]); expect(at.width).toBeCloseTo(cmToPx(29.7));
  });
  it('uszkodzone wymiary nie dają podziałów', () => {
    const doc = document.createElement('div'); doc.innerHTML = '<p>a</p>';
    expect(columnCuts(doc, NaN, [], () => {}, [{ from: 0, to: 1 }])).toEqual([[]]);
  });
  it('pole ze znakiem wodnym trafia na każdą nazwaną stronę', () => {
    const doc = document.createElement('div'); doc.innerHTML = '<div data-page-sect data-orient="landscape"></div><div data-page-sect data-orient="landscape" data-dims="29.7 42 1 1 1 1"></div>';
    expect(sectionPrintCss(doc, defaultPage(), () => '@top-left-corner{}').match(/@top-left-corner/g)).toHaveLength(2);
  });
});

it('0.65.77: treść użytkownika w nagłówku strony nie jest tłumaczona, a interfejs tak', async () => {
  localStorage.setItem('paker-lang', 'en');
  document.body.innerHTML = '<div id="h" data-notr></div><button id="b">Przejdź do strony…</button><div id="m"></div>';
  (0, eval)(readFileSync('public/i18n.js', 'utf8')); await tick();
  document.getElementById('h')!.innerHTML = '<span>Nagłówek</span>'; document.getElementById('m')!.innerHTML = '<span>strona 3</span>'; await tick();
  expect(document.getElementById('h')!.textContent).toBe('Nagłówek'); expect(document.getElementById('b')!.textContent).toBe('Go to page…'); expect(document.getElementById('m')!.textContent).toBe('page 3');
});
