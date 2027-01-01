// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import { paginate } from '../src/writer/pagination';
import { layoutSections } from '../src/writer/pagesections';
import { defaultPage } from '../src/io/page';

afterEach(() => { document.body.innerHTML = ''; });

describe('0.65.78: podział strony i znak wodny w edytorze', () => {
  it('ręczny podział na samym dole strony nie tworzy pustej strony', () => {
    const at = (top: number) => paginate([{ top: 0, bottom: 96 }, { top, bottom: top + 22, manual: true }, { top: top + 30, bottom: top + 50 }], 100);
    expect(at(98)).toEqual({ cuts: [128], gaps: [] });
    expect(at(104)).toEqual({ cuts: [134], gaps: [] });
    expect(at(60).cuts).toEqual([100]);
  });
  it('dwa podziały pod rząd na dole strony dają jedną pustą stronę', () => {
    expect(paginate([{ top: 0, bottom: 96 }, { top: 98, bottom: 120, manual: true }, { top: 128, bottom: 150, manual: true }, { top: 158, bottom: 170 }], 100).cuts).toEqual([128, 228]);
  });
  it('duży odstęp przed podziałem nadal liczy się jako strony', () => {
    expect(paginate([{ top: 5, bottom: 10 }, { top: 350, bottom: 372, manual: true }, { top: 380, bottom: 390 }], 100).cuts).toEqual([100, 200, 300, 400]);
  });
  it('każda kartka zna początki swoich stron', () => {
    const sheet = document.createElement('div'), doc = document.createElement('div'), style = document.createElement('style');
    sheet.id = 'sheet'; doc.className = 'doc'; sheet.append(doc); document.body.append(sheet, style);
    doc.innerHTML = '<p>a</p><div data-page-sect data-orient="landscape" class="page-sect"><p>b</p></div><p>c</p>';
    expect(layoutSections(doc, sheet, style, defaultPage()).papers.map((p) => p.pages)).toEqual([[0], [0], [0]]);
  });
});
