import { describe, it, expect } from 'vitest';
import { newDeck, blankSlide, makeTable, tableEdit } from '../src/slides/model';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { exportOdp, importOdp } from '../src/slides/odp';

function deckWithTable() {
  const d = newDeck(); d.slides = [blankSlide()];
  const t = makeTable(3, 2, 100, 120, 500);
  t.cells = [['Imię', 'Wiek'], ['Ala', '30'], ['Jan', '41']]; t.colW = [0.7, 0.3]; t.fs = 20;
  d.slides[0].els.push(t);
  return d;
}
describe('tabele w prezentacjach', () => {
  it('edycja wierszy i kolumn', () => {
    const t = makeTable(2, 2);
    tableEdit(t, 'addRow'); tableEdit(t, 'addCol', 1);
    expect(t.cells!.length).toBe(3); expect(t.cells![0].length).toBe(3); expect(t.colW!.length).toBe(3);
    tableEdit(t, 'delRow', 0); tableEdit(t, 'delCol', 0);
    expect(t.cells!.length).toBe(2); expect(t.cells![0].length).toBe(2);
  });
  for (const [name, ex, im] of [['PPTX', exportPptx, importPptx], ['ODP', exportOdp, importOdp]] as const) {
    it(`${name}: zapis i odczyt`, async () => {
      const bytes = await (ex as any)(deckWithTable());
      const back = await (im as any)(bytes);
      const t = back.slides[0].els.find((e: any) => e.type === 'table');
      expect(t).toBeTruthy();
      expect(t.cells).toEqual([['Imię', 'Wiek'], ['Ala', '30'], ['Jan', '41']]);
      expect(Math.round(t.colW[0] * 10)).toBe(7);
      expect(Math.round(t.w)).toBe(500);
    });
  }
});
