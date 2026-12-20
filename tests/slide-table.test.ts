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

it('preserves proportions on insert and delete', () => {
  const t = deckWithTable().slides[0].els[0];
  t.rowH = [0.2,0.3,0.5];
  tableEdit(t, 'addCol', 1);
  tableEdit(t, 'delCol', 1);
  expect(t.colW![0]).toBeCloseTo(0.7);
  tableEdit(t, 'delRow', 1);
  expect(t.h).toBeCloseTo(84);
  expect(t.rowH![0]).toBeCloseTo(24/84);
});

for (const [name, save, open] of [['PPTX', exportPptx, importPptx], ['ODP', exportOdp, importOdp]] as const) {
  it(name + ' retains unequal row heights', async () => {
    const d = deckWithTable();
    d.slides[0].els[0].rowH = [0.2,0.3,0.5];
    const back = await open(await save(d));
    const t = back.slides[0].els.find(el => el.type === 'table')!;
    expect(t.rowH![0]).toBeCloseTo(0.2);
    expect(t.rowH![2]).toBeCloseTo(0.5);
  });
}

it('ODP preserves a table without a header', async () => {
  const deck = deckWithTable();
  deck.slides[0].els[0].hdr = false;
  const back = await importOdp(await exportOdp(deck));
  expect(back.slides[0].els.find(el => el.type === 'table')?.hdr).toBe(false);
});

it('ODP expands repeated rows and cells without moving subsequent text', async () => {
  const JSZip = (await import('jszip')).default;
  const zip = await JSZip.loadAsync(await exportOdp(deckWithTable()));
  const xml = (await zip.file('content.xml')!.async('string'))
    .replace('<table:table-row ', '<table:table-row table:number-rows-repeated="2" ')
    .replace('<table:table-cell ', '<table:table-cell table:number-columns-repeated="2" ')
    .replace('<table:table-column ', '<table:table-column table:number-columns-repeated="2" ');
  zip.file('content.xml', xml);
  const back = await importOdp(await zip.generateAsync({type:'uint8array'}));
  const table = back.slides[0].els.find(el => el.type === 'table')!;
  expect(table.cells).toHaveLength(4);
  expect(table.cells![1]).toEqual(['Imię','Imię','Wiek']);
  expect(table.cells![2]).toEqual(['Ala','30','']);
  expect(table.colW![0]).toBeCloseTo(0.7/1.7);
});
