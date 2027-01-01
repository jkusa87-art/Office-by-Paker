// @vitest-environment jsdom
import { describe, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { mergeTableCells, newDeck, newId, splitTableCells, tableEdit, tableEditTracks, tableSpans, makeTable, type Deck, type El } from '../src/slides/model';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { exportOdp, importOdp } from '../src/slides/odp';
import { attachWhereItEnds, connectorFromPath, followLine, joinShapes, lineEnds, placeLine, pointOn, remapEnds, reshapeLine, settleLines, sitesOf } from '../src/slides/links';
import { connectorPoints } from '../src/slides/paint';
import { dialog } from '../src/ui';
import { mountSlides } from '../src/slides/slideapp';

const shape = (id: string, x: number, y: number, more: Partial<El> = {}): El => ({ id, type: 'rect', x, y, w: 100, h: 60, fill: '#2b6cb0', paras: [{ runs: [{ t: id }] }], ...more });
const line = (more: Partial<El> = {}): El => ({ id: 'l', type: 'arrow', x: 0, y: 0, w: 1, h: 1, line: '#333333', lineW: 2, ...more });
const deckOf = (els: El[]): Deck => { const d = newDeck(); d.slides = [{ els }]; return d; };
const near = (a: readonly number[], b: readonly number[], d = 0.6) => a.forEach((v, i) => expect(Math.abs(v - b[i])).toBeLessThan(d));

describe('0.65.74: łączniki', () => {
  it('łączy najbliższe boki i idzie za kształtem', () => {
    const a = shape('a', 100, 100), b = shape('b', 400, 120), l = line(); joinShapes(l, a, b);
    expect(lineEnds(l)).toEqual([[200, 130], [400, 150]]);
    const els = [a, b, l], old = new Map(els.map((e) => [e.id, structuredClone(e)]));
    b.x = 0; b.y = 400; expect(settleLines(els, (id) => old.get(id))).toBe(true);
    expect(lineEnds(l)).toEqual([[200, 130], [0, 430]]); expect([l.fh, l.fv]).toEqual([true, undefined]);
  });
  it('przesunięta osobno odczepia się, a z kształtami zostaje', () => {
    const a = shape('a', 100, 100), b = shape('b', 400, 120), l = line(); joinShapes(l, a, b);
    const els = [a, b, l], old = new Map(els.map((e) => [e.id, structuredClone(e)]));
    for (const e of els) { e.x += 30; e.y += 7; }
    settleLines(els, (id) => old.get(id)); expect(l.ends?.from?.id).toBe('a'); expect(l.ends?.to?.id).toBe('b');
    const now = new Map(els.map((e) => [e.id, structuredClone(e)]));
    l.x += 40; settleLines(els, (id) => now.get(id)); expect(l.ends).toBeUndefined();
  });
  it('usunięty kształt zwalnia koniec, a kopia trzyma się kopii', () => {
    const a = shape('a', 100, 100), b = shape('b', 400, 120), l = line(); joinShapes(l, a, b);
    const copy = structuredClone([a, l]); remapEnds(copy, new Map([['a', 'a2'], ['l', 'l2']]));
    expect(copy[1].ends).toMatchObject({ from: { id: 'a2' } }); expect(copy[1].ends?.to).toBeUndefined();
    settleLines([a, l], () => undefined); expect(l.ends?.to).toBeUndefined(); expect(l.ends?.from?.id).toBe('a');
  });
  it('miejsce zaczepienia obraca się i odbija razem z kształtem', () => {
    near(pointOn(shape('a', 0, 0, { rotation: 90 }), 1, 0.5), [50, 80], 0.01);
    near(pointOn(shape('a', 0, 0, { type: 'triangle', fh: true }), 0.2, 0), [80, 0], 0.01);
  });
  it('łącznik łamany wychodzi i wchodzi prostopadle do boków z każdej strony', () => {
    const a = shape('a', 300, 300);
    for (const [x, y] of [[600, 300], [0, 300], [300, 0], [300, 600], [600, 0], [10, 20], [320, 420], [450, 310]]) for (const i of [0, 1, 2, 3]) for (const j of [0, 1, 2, 3]) {
      const b = shape('b', x, y), l = line({ conn: { n: 3, adj: [0.5] } }), S = sitesOf(a).points;
      l.ends = { from: { id: 'a', x: S[i][0], y: S[i][1], site: i }, to: { id: 'b', x: S[j][0], y: S[j][1], site: j } };
      followLine(l, [a, b]);
      const p = connectorPoints(l.conn!, l.w, l.h, l.fh, l.fv).map(([u, v]) => [u + l.x, v + l.y]), out = [[0, -1], [-1, 0], [0, 1], [1, 0]];
      near(p[0], pointOn(a, ...S[i])); near(p[p.length - 1], pointOn(b, ...S[j]));
      const go = (q: number[], r: number[], k: number) => (r[0] - q[0]) * out[k][0] + (r[1] - q[1]) * out[k][1];
      expect(go(p[0], p[1], i)).toBeGreaterThan(-0.2); expect(go(p[p.length - 1], p[p.length - 2], j)).toBeGreaterThan(-0.2);
    }
  });
  for (const kind of ['straight', 'bent', 'curved'] as const) it(`${kind}: PPTX i ODP zachowują przyczepienie`, async () => {
    const a = shape('a', 100, 100), b = shape('b', 500, 300, { type: 'ellipse' }), c = shape('c', 100, 400, { type: 'star5' }), l = line(), m = line({ id: 'm' });
    for (const x of [l, m]) if (kind !== 'straight') reshapeLine(x, kind, []);
    joinShapes(l, a, b); joinShapes(m, c, a);
    const d = deckOf([l, a, b, c, m]), pptx = await exportPptx(d);
    const xml = await (await JSZip.loadAsync(pptx)).file('ppt/slides/slide1.xml')!.async('string');
    expect(xml).toMatch(/<a:stCxn id="3" idx="\d"\/><a:endCxn id="4" idx="\d"\/>/);
    for (const back of [await importPptx(pptx), await importOdp(await exportOdp(d))]) {
      const [l2, a2, b2, c2, m2] = back.slides[0].els;
      expect([l2.ends?.from?.id, l2.ends?.to?.id, m2.ends?.from?.id, m2.ends?.to?.id]).toEqual([a2.id, b2.id, c2.id, a2.id]);
      expect(l2.ends?.to?.site).toBe(l.ends!.to!.site); expect(!!l2.conn).toBe(kind !== 'straight');
      near(lineEnds(l2).flat(), lineEnds(l).flat());
      const old = new Map(back.slides[0].els.map((e) => [e.id, structuredClone(e)])); b2.x += 50;
      settleLines(back.slides[0].els, (id) => old.get(id)); near(lineEnds(l2)[1], [lineEnds(l)[1][0] + 50, lineEnds(l)[1][1]]);
    }
  });
  it('grot tylko na początku: końce z pliku nie zamieniają się miejscami', async () => {
    const a = shape('a', 100, 100), b = shape('b', 500, 300), l = line(); joinShapes(l, a, b);
    const zip = await JSZip.loadAsync(await exportPptx(deckOf([a, b, l]))), f = 'ppt/slides/slide1.xml', xml = await zip.file(f)!.async('string');
    zip.file(f, xml.replace(/<a:tailEnd[^>]*\/>/, '<a:headEnd type="triangle"/>'));
    const [a2, b2, l2] = (await importPptx(await zip.generateAsync({ type: 'uint8array' }))).slides[0].els;
    expect([l2.ends?.from?.id, l2.ends?.to?.id]).toEqual([b2.id, a2.id]); near(lineEnds(l2)[0], pointOn(b, l.ends!.to!.x, l.ends!.to!.y));
  });
  it('czyta łamaną linię LibreOffice', () => {
    expect(connectorFromPath('M2000 3000h1500v2000h1500')).toEqual({ n: 3, adj: [0.5] });
    expect(connectorFromPath('M0 0v500h800')).toEqual({ n: 2, adj: [], vert: true });
    expect(connectorFromPath('M0 0C750 0 250 1000 1000 1000')).toEqual({ curved: true, n: 3, adj: [0.5] });
    expect(connectorFromPath('M5291 5290v5293')).toEqual({ n: 3, adj: [0.5], vert: true });
    expect(connectorFromPath('M0 0L100 300')).toBeUndefined();
  });
  it('koniec daleko od kształtu nie jest przyczepiany', () => {
    const l = line(); placeLine(l, [0, 0], [50, 50]); attachWhereItEnds(l, 'to', shape('a', 500, 500), 0); expect(l.ends).toBeUndefined();
  });
});

it('0.65.74: okno z listą oddaje wybór także po przetłumaczeniu napisów', async () => {
  const root = document.createElement('div'); document.body.append(root);
  const got = dialog(root, 'X', [{ label: 'Groty', value: 'Na końcu', options: ['Na końcu', 'Bez grotów'] }]);
  const list = root.querySelector('select')!; list.options[0].textContent = 'At the end'; list.options[1].textContent = 'No arrowheads'; list.selectedIndex = 1;
  root.querySelector('form')!.dispatchEvent(new Event('submit', { cancelable: true })); expect(await got).toEqual(['Bez grotów']);
});

it('0.65.74: koniec linii przyciąga się do kształtu, a linia idzie za nim; cofanie działa', async () => {
  vi.stubGlobal('matchMedia', () => ({ matches: false, addEventListener() {}, removeEventListener() {} }));
  const deck = deckOf([shape('a', 400, 100), { id: 'l', type: 'arrow', x: 100, y: 300, w: 100, h: 50, line: '#333333', lineW: 2 }]);
  localStorage.setItem('obp.slides.draft.v1', JSON.stringify({ deck, cur: 0 }));
  const root = document.body.appendChild(document.createElement('main')); await mountSlides(root, null);
  const els = () => (window as unknown as { __slides: { deck: Deck } }).__slides.deck.slides[0].els, at = (x: number, y: number) => ({ bubbles: true, cancelable: true, clientX: x, clientY: y });
  const scale = parseFloat(/scale\(([\d.]+)/.exec(root.querySelector<HTMLElement>('#stage')!.style.transform)![1]);
  const drag = (q: string, dx: number, dy: number) => { root.querySelector(q)!.dispatchEvent(new MouseEvent('pointerdown', at(0, 0))); window.dispatchEvent(new MouseEvent('pointermove', at(dx * scale, dy * scale))); window.dispatchEvent(new MouseEvent('pointerup', at(0, 0))); };
  drag('#stage [data-id="l"]', 0, 0); expect(root.querySelectorAll('#handles [data-h]')).toHaveLength(2);
  drag('#handles [data-end="to"]', 202, -218); // koniec (200,350) -> lewy bok kształtu (400,130)
  expect(els()[1].ends?.to).toMatchObject({ id: 'a', site: 1 }); expect(lineEnds(els()[1])).toEqual([[100, 300], [400, 130]]);
  drag('#stage [data-id="a"]', 100, 100); expect(lineEnds(els()[1])[1]).toEqual([500, 230]);
  root.querySelector<HTMLElement>('#undo')!.click(); expect(lineEnds(els()[1])[1]).toEqual([400, 130]); expect(els()[1].ends?.to?.id).toBe('a');
  window.dispatchEvent(new Event('paker:leave')); document.body.replaceChildren(); localStorage.clear(); vi.unstubAllGlobals();
});

describe('0.65.74: scalanie komórek', () => {
  const table = () => { const t = makeTable(4, 4); t.cells = t.cells!.map((r, i) => r.map((_, j) => `${i}${j}`)); return t; };
  it('scala z tekstem, rozszerza o wcześniejsze scalenia i rozdziela', () => {
    const t = table(); t.cells![1][2] = '';
    Object.assign(t, mergeTableCells(t, { r1: 1, c1: 1, r2: 1, c2: 2 })); expect(t.cells![1]).toEqual(['10', '11', '', '13']);
    Object.assign(t, mergeTableCells(t, { r1: 1, c1: 2, r2: 2, c2: 2 }));
    expect(tableSpans(t).of.get('1:1')).toEqual([2, 2]); expect(t.cells![1][1]).toBe('11\n21\n22');
    expect(mergeTableCells(t, { r1: 0, c1: 0, r2: 0, c2: 0 })).toBeUndefined();
    Object.assign(t, splitTableCells(t, { r1: 2, c1: 2, r2: 2, c2: 2 })); expect(tableSpans(t).of.size).toBe(0); expect(t.cellStyles).toBeUndefined();
    expect(splitTableCells(t, { r1: 0, c1: 0, r2: 3, c2: 3 })).toBeUndefined();
  });
  it('wstawianie i usuwanie wierszy i kolumn zmienia rozmiar scalenia', () => {
    const t = table(); Object.assign(t, mergeTableCells(t, { r1: 1, c1: 1, r2: 2, c2: 2 })); const text = t.cells![1][1];
    tableEdit(t, 'addRow', 2); expect(tableSpans(t).of.get('1:1')).toEqual([3, 2]);
    tableEdit(t, 'addCol', 1); expect(tableSpans(t).of.get('1:2')).toEqual([3, 2]);
    tableEdit(t, 'delRow', 1); expect(tableSpans(t).of.get('1:2')).toEqual([2, 2]); expect(t.cells![1][2]).toBe(text);
    Object.assign(t, tableEditTracks(t, 'col', 3, 1, false)); expect(tableSpans(t).of.get('1:2')).toEqual([2, 1]);
    Object.assign(t, tableEditTracks(t, 'row', 2, 2, true)); expect(tableSpans(t).of.get('1:2')).toEqual([4, 1]);
  });
  it('scalenie przechodzi przez PPTX i ODP', async () => {
    const t = table(); Object.assign(t, mergeTableCells(t, { r1: 1, c1: 0, r2: 2, c2: 1 })); const d = deckOf([t]); void newId;
    for (const b of [await importPptx(await exportPptx(d)), await importOdp(await exportOdp(d))]) { const x = b.slides[0].els[0]; expect(tableSpans(x).of.get('1:0')).toEqual([2, 2]); expect(x.cells![1][0]).toBe('10\n11\n20\n21'); }
  });
});
