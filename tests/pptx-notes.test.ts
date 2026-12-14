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
