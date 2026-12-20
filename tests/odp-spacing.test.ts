import { expect, it } from 'vitest';
import JSZip from 'jszip';
import { newDeck, makeTable } from '../src/slides/model';
import { exportOdp, importOdp } from '../src/slides/odp';

it('ODP zachowuje wcięcia, tabulatory i puste wiersze w notatkach i tabelach', async () => {
  const deck = newDeck();
  const text = '  Plan  A & B\t10:30\n\n Koniec  ';
  const table = makeTable(2, 2);
  table.cells![0][0] = text;
  deck.slides[0].els = [table];
  deck.slides[0].notes = text;
  const bytes = await exportOdp(deck);
  const slide = (await importOdp(bytes)).slides[0];
  expect(slide.notes).toBe(text);
  expect(slide.els[0].cells![0][0]).toBe(text);
});

it('ODP czyta ręczne podziały wiersza i odstępy wewnątrz wyróżnień', async () => {
  const deck = newDeck();
  deck.slides[0].notes = 'TEST_NOTES';
  const zip = await JSZip.loadAsync(await exportOdp(deck));
  const xml = await zip.file('content.xml')!.async('string');
  zip.file('content.xml', xml.replace('TEST_NOTES', 'A<text:line-break/><text:span>B<text:s text:c="3"/>C</text:span><text:tab/>D'));
  const back = await importOdp(await zip.generateAsync({ type: 'uint8array' }));
  expect(back.slides[0].notes).toBe('A\nB   C\tD');
});
