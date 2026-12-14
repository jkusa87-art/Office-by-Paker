import { describe, it, expect } from 'vitest';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { contentSlide, newDeck } from '../src/slides/model';
import { writeFileSync } from 'node:fs';
describe('notatki i przejścia w PPTX', () => {
  it('zapis i odczyt', async () => {
    const d = newDeck(); d.slides.push(contentSlide());
    d.slides[0].notes = 'Powitaj salę.\nPokaż agendę.'; d.slides[0].transition = 'fade';
    d.slides[1].transition = 'push';
    const bytes = await exportPptx(d);
    writeFileSync('/tmp/obp/notes_test.pptx', bytes);
    const back = await importPptx(bytes);
    expect(back.slides[0].notes).toBe('Powitaj salę.\nPokaż agendę.');
    expect(back.slides[0].transition).toBe('fade');
    expect(back.slides[1].transition).toBe('push');
    expect(back.slides[1].notes).toBeUndefined();
  });
  it('bez notatek nie dodaje części notatek', async () => {
    const JSZip = (await import('jszip')).default;
    const z = await JSZip.loadAsync(await exportPptx(newDeck()));
    expect(Object.keys(z.files).some((f) => f.includes('notes'))).toBe(false);
  });
});

import { exportOdp, importOdp } from '../src/slides/odp';
describe('notatki i przejścia w ODP', () => {
  it('zapis i odczyt', async () => {
    const d = newDeck(); d.slides.push(contentSlide(), contentSlide());
    d.slides[0].notes = 'Powitaj salę.\nPokaż agendę.'; d.slides[0].transition = 'fade'; d.slides[1].transition = 'push'; d.slides[2].transition = 'zoom'; d.slides[2].bg = '#112233';
    const bytes = await exportOdp(d); writeFileSync('/tmp/obp/notes_test.odp', bytes);
    const back = await importOdp(bytes);
    expect(back.slides[0].notes).toBe('Powitaj salę.\nPokaż agendę.');
    expect(back.slides.map((s) => s.transition)).toEqual(['fade', 'push', 'zoom']);
    expect(back.slides[2].bg).toBe('#112233'); expect(back.slides[1].notes).toBeUndefined();
  });
});
