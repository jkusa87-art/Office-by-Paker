import { describe, it, expect } from 'vitest';
import { writeFileSync, mkdirSync } from 'node:fs';
import { Deck, NUM_FIELD, addSection, moveSection, newDeck, contentSlide, removeSection, sectionRuns } from '../src/slides/model';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { exportOdp, importOdp } from '../src/slides/odp';

const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

function sample(): Deck {
  const d = newDeck();
  d.slides.push(contentSlide(), contentSlide(), contentSlide());
  d.media.m1 = PNG;
  d.master = { bg: '#102030', els: [
    { id: 'logo', type: 'image', x: 860, y: 20, w: 60, h: 40, img: 'm1', alt: 'logo' },
    { id: 'ft', type: 'text', x: 60, y: 500, w: 400, h: 30, paras: [{ runs: [{ t: `Firma · slajd ${NUM_FIELD}`, size: 14, color: '#ffffff' }] }] },
    { id: 'bar', type: 'rect', x: 0, y: 532, w: 960, h: 8, fill: '#dd6b20', paras: [{ runs: [{ t: '' }] }] },
  ] };
  d.slides[1].hideMaster = true;
  d.slides[2].bg = '#ffffff';
  addSection(d, 1, 'Wstęp & cele');
  addSection(d, 3, 'Koniec');
  return d;
}
const names = (d: Deck) => sectionRuns(d).map((r) => `${r.section?.name ?? '-'}:${r.to - r.from}`);

describe('slajd wzorcowy i sekcje', () => {
  for (const [fmt, exp, imp] of [['pptx', exportPptx, importPptx], ['odp', exportOdp, importOdp]] as const) {
    it(`${fmt}: wzorzec, numer slajdu i sekcje przeżywają zapis`, async () => {
      const bytes = await exp(sample());
      mkdirSync('/tmp/obp', { recursive: true });
      writeFileSync(`/tmp/obp/master.${fmt}`, bytes);
      const d = await imp(bytes);
      expect(d.master?.bg).toBe('#102030');
      expect(d.master!.els.map((e) => e.type)).toEqual(['image', 'text', 'rect']);
      expect(d.master!.els[1].paras![0].runs.map((r) => r.t).join('')).toBe(`Firma · slajd ${NUM_FIELD}`);
      expect(d.slides.map((s) => s.bg)).toEqual([undefined, undefined, '#ffffff', undefined]);
      expect(d.slides.map((s) => !!s.hideMaster)).toEqual([false, true, false, false]);
      expect(d.slides[0].els.length).toBe(2);
      // PPTX wymaga sekcji obejmujących wszystkie slajdy
      expect(names(d)).toEqual([fmt === 'pptx' ? 'Sekcja domyślna:1' : '-:1', 'Wstęp & cele:2', 'Koniec:1']);
    });
  }

  it('bez wzorca i sekcji plik ich nie dostaje', async () => {
    for (const d of [await importPptx(await exportPptx(newDeck())), await importOdp(await exportOdp(newDeck()))]) {
      expect(d.master).toBeUndefined();
      expect(d.slides[0].section).toBeUndefined();
    }
  });

  it('przesuwanie i usuwanie sekcji', () => {
    const d = sample();
    expect(moveSection(d, d.slides[3].section!.id, -1)).toBe(1);
    expect(names(d)).toEqual(['-:1', 'Koniec:1', 'Wstęp & cele:2']);
    removeSection(d, d.slides[1].section!.id);
    expect(names(d)).toEqual(['-:2', 'Wstęp & cele:2']);
  });
});
