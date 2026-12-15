import { describe, it, expect } from 'vitest';
import { writeFileSync } from 'node:fs';
import { newDeck, blankSlide, newId } from '../src/slides/model';
import { exportPptx, importPptx } from '../src/slides/pptx';

describe('animacje obiektów (PPTX)', () => {
  it('zapis i odczyt animacji wejścia', async () => {
    const d = newDeck(); d.slides = [blankSlide()];
    const mk = (t: string, anim?: any) => ({ id: newId(), type: 'text' as const, x: 50, y: 50, w: 300, h: 60, paras: [{ runs: [{ t }] }], anim });
    d.slides[0].els.push(mk('A', 'fade'), mk('B'), mk('C', 'wipe'), mk('D', 'appear'));
    const bytes = await exportPptx(d);
    writeFileSync('/tmp/w/anim.pptx', bytes);
    const back = await importPptx(bytes as any);
    const got = back.slides[0].els.filter((e: any) => e.paras?.[0]?.runs?.[0]?.t).map((e: any) => [e.paras[0].runs[0].t, e.anim]);
    expect(got).toEqual([['A', 'fade'], ['B', undefined], ['C', 'wipe'], ['D', 'appear']]);
  });
});

import { exportOdp, importOdp } from '../src/slides/odp';
describe('animacje obiektów (ODP)', () => {
  it('zapis i odczyt animacji wejścia', async () => {
    const d = newDeck(); d.slides = [blankSlide()];
    const mk = (t: string, anim?: any) => ({ id: newId(), type: 'text' as const, x: 50, y: 50, w: 300, h: 60, paras: [{ runs: [{ t }] }], anim });
    d.slides[0].els.push(mk('A', 'fade'), mk('B'), mk('C', 'wipe'), mk('D', 'appear'));
    const bytes = await exportOdp(d);
    writeFileSync('/tmp/w/anim2.odp', bytes);
    const back = await importOdp(bytes as any);
    const got = back.slides[0].els.filter((e: any) => e.paras?.[0]?.runs?.[0]?.t).map((e: any) => [e.paras[0].runs[0].t, e.anim]);
    expect(got).toEqual([['A', 'fade'], ['B', undefined], ['C', 'wipe'], ['D', 'appear']]);
  });
});
