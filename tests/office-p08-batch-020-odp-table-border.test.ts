import { expect, it } from 'vitest';
import { newDeck, makeTable } from '../src/slides/model';
import { exportOdp, importOdp } from '../src/slides/odp';

it('ODP preserves table border color, thickness and explicit absence', async () => {
  const d = newDeck();
  const a = makeTable(2, 2), b = makeTable(2, 2);
  a.line = '#124578'; a.lineW = 2.5;
  b.lineW = 0;
  a.cells![1][1] = 'Dane';
  d.slides[0].els = [a, b];
  const back = await importOdp(await exportOdp(d));
  expect(back.slides[0].els[0]).toMatchObject({line:'#124578',lineW:2.5});
  expect(back.slides[0].els[0].cells![1][1]).toBe('Dane');
  expect(back.slides[0].els[1].lineW).toBe(0);
});

