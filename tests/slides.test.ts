import { describe, it, expect } from 'vitest';
import { writeFileSync, mkdirSync } from 'node:fs';
import { Deck, newId } from '../src/slides/model';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { exportOdp, importOdp } from '../src/slides/odp';

const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
function sample(): Deck {
  return {
    w: 960, h: 540, media: { m1: PNG },
    slides: [
      { bg: '#223344', els: [
        { id: newId(), type: 'text', x: 80, y: 170, w: 800, h: 110, anchor: 'middle', paras: [{ runs: [{ t: 'Tytuł ąęółśżźćń', size: 54, b: true, color: '#ffffff' }], align: 'center' }] },
        { id: newId(), type: 'text', x: 160, y: 300, w: 640, h: 60, paras: [{ runs: [{ t: 'Podtytuł ', size: 28, i: true, color: '#cccccc' }, { t: 'z podkreśleniem', size: 28, u: true, color: '#cccccc' }], align: 'center' }] },
      ] },
      { els: [
        { id: newId(), type: 'text', x: 60, y: 30, w: 840, h: 80, anchor: 'middle', paras: [{ runs: [{ t: 'Punkty', size: 40, b: true }] }] },
        { id: newId(), type: 'text', x: 60, y: 130, w: 500, h: 300, paras: [{ runs: [{ t: 'Pierwszy', size: 26 }], bullet: true }, { runs: [{ t: 'Drugi', size: 26 }], bullet: true }] },
        { id: newId(), type: 'rect', x: 600, y: 140, w: 280, h: 120, fill: '#3366cc', line: '#112244', lineW: 2, anchor: 'middle', paras: [{ runs: [{ t: 'Prostokąt', size: 24, color: '#ffffff' }], align: 'center' }] },
        { id: newId(), type: 'ellipse', x: 620, y: 300, w: 200, h: 140, fill: '#cc3333', anchor: 'middle', paras: [{ runs: [{ t: 'Elipsa', size: 22, color: '#ffffff' }], align: 'center' }] },
        { id: newId(), type: 'image', x: 100, y: 440, w: 80, h: 60, img: 'm1', alt: 'czerwony' },
      ] },
    ],
  };
}
const texts = (d: Deck) => d.slides.map((s) => s.els.map((e) => (e.paras ?? []).map((p) => p.runs.map((r) => r.t).join('')).join('/')).join('|'));

describe('prezentacje', () => {
  const check = (d: Deck) => {
    expect(d.slides.length).toBe(2);
    expect(d.w).toBe(960); expect(d.h).toBe(540);
    expect(texts(d)).toEqual(texts(sample()));
    const t = d.slides[0].els[0];
    expect(t.paras![0].runs[0]).toMatchObject({ size: 54, b: true, color: '#ffffff' });
    expect(t.paras![0].align).toBe('center'); expect(t.anchor).toBe('middle');
    expect(d.slides[0].bg).toBe('#223344');
    expect(d.slides[0].els[1].paras![0].runs[0].i).toBe(true); expect(d.slides[0].els[1].paras![0].runs[1].u).toBe(true);
    const s2 = d.slides[1].els;
    expect(s2[1].paras!.every((p) => p.bullet)).toBe(true);
    expect(s2[2]).toMatchObject({ type: 'rect', fill: '#3366cc' }); expect(s2[3].type).toBe('ellipse');
    expect(s2[4].type).toBe('image'); expect(Object.values(d.media)[0]).toContain('data:image/png');
    expect(Math.abs(s2[2].x - 600)).toBeLessThan(1); expect(Math.abs(s2[2].w - 280)).toBeLessThan(1);
  };
  it('PPTX round-trip', async () => { const b = await exportPptx(sample()); mkdirSync('/tmp/obp', { recursive: true }); writeFileSync('/tmp/obp/test.pptx', b); check(await importPptx(b)); });
  it('ODP round-trip', async () => { const b = await exportOdp(sample()); writeFileSync('/tmp/obp/test.odp', b); check(await importOdp(b)); });
});

import { THEMES, applyTheme, newDeck as nd, twoColSlide, pictureSlide, sectionSlide } from '../src/slides/model';
describe('motywy i układy', () => {
  it('motyw koloruje tło i tekst', () => {
    const d = nd(); d.slides.push(twoColSlide(), pictureSlide(), sectionSlide());
    applyTheme(d, THEMES[1]);
    expect(d.slides.every((s) => s.bg === THEMES[1].bg)).toBe(true);
    const t = d.slides[1].els[0].paras![0].runs[0]; expect(t.color).toBe(THEMES[1].title);
    expect(d.slides[1].els[1].paras![0].runs[0].color).toBe(THEMES[1].text);
    expect(d.slides[3].els[1].fill).toBe(THEMES[1].accent);
  });
});

describe('kształty i linie', () => {
  const mk = () => { const d = nd(); d.slides[0].els = [
    { id: 'a', type: 'arrow', x: 100, y: 100, w: 200, h: 80, line: '#ff0000', lineW: 3, fv: true },
    { id: 'b', type: 'line', x: 50, y: 300, w: 300, h: 0, line: '#00aa00', lineW: 2 },
    { id: 'c', type: 'triangle', x: 400, y: 100, w: 120, h: 100, fill: '#0000ff', paras: [{ runs: [{ t: '' }] }] },
    { id: 'd', type: 'diamond', x: 500, y: 300, w: 100, h: 100, fill: '#00ffff', paras: [{ runs: [{ t: '' }] }] },
    { id: 'e', type: 'rightArrow', x: 600, y: 100, w: 150, h: 80, fill: '#ffaa00', paras: [{ runs: [{ t: '' }] }] }]; return d; };
  const chk = (d: ReturnType<typeof nd>) => { const e = d.slides[0].els; const ty = (t: string) => e.find((x) => x.type === t);
    expect(e.map((x) => x.type).sort()).toEqual(['arrow', 'diamond', 'line', 'rightArrow', 'triangle']);
    expect(ty('arrow')!.fv).toBe(true); expect(Math.round(ty('arrow')!.w)).toBe(200); expect(Math.round(ty('arrow')!.h)).toBe(80); expect(ty('arrow')!.line).toBe('#ff0000'); };
  it('PPTX', async () => chk(await importPptx(await exportPptx(mk()))));
  it('ODP', async () => chk(await importOdp(await exportOdp(mk()))));
});
