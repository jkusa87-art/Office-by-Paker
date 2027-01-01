// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import JSZip from 'jszip';
import { blankSlide, newDeck, type Deck, type El } from '../src/slides/model';
import { approximatedSlides, exportPptx, importPptx } from '../src/slides/pptx';
import { mountSlides, paintSlide } from '../src/slides/slideapp';
import { mountSheets } from '../src/sheets/sheetapp';
import { calcColumns } from '../src/sheets/wizard';
import { Evaluator } from '../src/sheets/formula';
import { parseInput, typedPercent, type Workbook } from '../src/sheets/model';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';

const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a0uUAAAAASUVORK5CYII=';
const draft = 'obp.sheets.draft.v1';
const el = (id: string, p: Partial<El> = {}): El => ({ id, type: 'text', x: 10, y: 15, w: 100, h: 50, paras: [{ runs: [{ t: id }] }], ...p });
const deck = (...els: El[]): Deck => ({ ...newDeck(), media: { img: 'data:image/png;base64,' + png }, slides: [{ ...blankSlide(), els }] });
const picture = () => el('p', { type: 'image', img: 'img', paras: undefined });
const S = 'ppt/slides/slide1.xml', SR = 'ppt/slides/_rels/slide1.xml.rels';
async function changed(d: Deck, path: string, f: (s: string) => string, more?: (z: JSZip) => void) {
  const z = await JSZip.loadAsync(await exportPptx(d)), before = await z.file(path)!.async('string'), after = f(before);
  expect(after).not.toBe(before); z.file(path, after); more?.(z);
  return importPptx(await z.generateAsync({ type: 'uint8array' }));
}
async function saved(d: Deck) {
  const z = await JSZip.loadAsync(await exportPptx(d)), xml = await z.file(S)!.async('string'), rels = await z.file(SR)!.async('string');
  const doc = new DOMParser().parseFromString(rels, 'application/xml'), ids = new Set<string>();
  for (const r of Array.from(doc.getElementsByTagName('Relationship'))) {
    ids.add(r.getAttribute('Id')!); if (r.getAttribute('TargetMode') === 'External') continue;
    const path = new URL(r.getAttribute('Target')!, 'http://x/' + S).pathname.slice(1); expect(z.file(path), path).toBeTruthy();
  }
  for (const m of xml.matchAll(/\br:(?:id|embed|link)="([^"]+)"/g)) expect(ids.has(m[1]), m[1]).toBe(true);
  return { xml, rels, z };
}
afterEach(() => { window.dispatchEvent(new Event('paker:leave')); document.body.replaceChildren(); localStorage.clear(); vi.restoreAllMocks(); vi.unstubAllGlobals(); });

it('ujemne kadrowanie: obraz mniejszy od ramki, ten sam zapis po zapisaniu', async () => {
  const d = await changed(deck(picture()), S, (s) => s.replace('<a:stretch>', '<a:srcRect l="-25000" t="10000" r="-25000" b="0"/><a:stretch>'));
  expect(d.slides[0].els[0].crop).toEqual({ left: -.25, top: .1, right: -.25, bottom: 0 });
  expect(approximatedSlides.get(d)).toBeUndefined();
  const box = document.createElement('div'); paintSlide(box, d, d.slides[0]);
  const img = box.querySelector('img')!; expect(parseFloat(img.style.width)).toBeCloseTo(66.667, 2); expect(parseFloat(img.style.left)).toBeCloseTo(16.667, 2);
  expect((await saved(d)).xml).toContain('<a:srcRect l="-25000" t="10000" r="-25000" b="0"/>');
});
it('niemożliwe kadrowanie i zła przezroczystość nie blokują pliku', async () => {
  const d = await changed(deck(picture(), el('Tekst')), S, (s) => s.replace('<a:stretch>', '<a:srcRect l="60000" r="60000"/><a:stretch>'));
  expect(d.slides[0].els).toHaveLength(2); expect(approximatedSlides.get(d)).toEqual([1]);
  expect((await saved(d)).xml).toContain('l="60000"');
});
it('obraz bez pliku, podlinkowany albo EMF zostaje w pliku, reszta slajdu działa', async () => {
  const gone = await changed(deck(picture(), el('Tekst')), SR, (s) => s.replace('image1.png', 'brak.png'));
  expect(gone.slides[0].els.map((e) => e.type)).toEqual(['rect', 'text']); expect(gone.slides[0].els[0].raw).toBeTruthy();
  const out = await saved(gone); expect(out.xml).toContain('<p:pic'); expect(out.rels).not.toContain('brak.png');
  const linked = await changed(deck(picture()), SR, (s) => s.replace(/Target="[^"]*image1\.png"/, 'Target="https://example.org/a.png" TargetMode="External"'));
  expect((await saved(linked)).rels).toContain('https://example.org/a.png');
  const emf = await changed(deck(picture()), SR, (s) => s.replace('image1.png', 'image1.emf'), (z) => z.file('ppt/media/image1.emf', 'emf-data'));
  const kept = await saved(emf), name = Object.keys(kept.z.files).find((f) => f.endsWith('image1.emf'))!;
  expect(await kept.z.file(name)!.async('string')).toBe('emf-data');
  expect((await importPptx(await exportPptx(emf))).slides[0].els).toHaveLength(1);
});
it('obrócony obiekt w nierówno rozciągniętej grupie otwiera się i zachowuje środek', async () => {
  const d = deck(el('a', { type: 'rect', grp: 'g', rotation: 90 }), el('b', { grp: 'g', x: 200 }));
  const r = await changed(d, S, (s) => s.replace(/(<p:grpSpPr><a:xfrm><a:off [^>]*\/><a:ext cx=")([1-9]\d+)/, (_m, h, cx) => h + Number(cx) * 2));
  const a = r.slides[0].els[0];
  expect(a.rotation).toBe(90); expect(a.w).toBeCloseTo(100, 1); expect(a.h).toBeCloseTo(100, 1);
  expect(a.x + a.w / 2).toBeCloseTo(110, 1); expect(approximatedSlides.get(r)).toEqual([1]);
});
it('ujemny margines pola tekstowego zostawia tekst do edycji', async () => {
  const r = await changed(deck(el('Tekst', { insets: { left: 5, top: 5, right: 5, bottom: 5 } })), S, (s) => s.replace(/lIns="\d+"/, 'lIns="-12700"'));
  expect(r.slides[0].els[0].paras![0].runs[0].t).toBe('Tekst'); expect(r.slides[0].els[0].insets?.left).toBe(0);
});

const wbOf = (cells: Workbook['sheets'][0]['cells']): Workbook => ({ sheets: [{ name: 'A', cells, merges: [], colW: {} }] } as unknown as Workbook);
it('kosztorys: wzory liczą netto, VAT i brutto, „zw.” to zero, puste wiersze są puste', () => {
  const names = ['Lp.', 'Nazwa', 'Ilość', 'Cena netto', 'Wartość netto', 'VAT', 'Kwota VAT', 'Wartość brutto'], calc = calcColumns(names)!;
  const rows = [['Usługa', 3, 33.33, .23], ['Szkolenie', 1, 100, 'zw.'], [undefined, undefined, undefined, undefined]] as const;
  const cells: Workbook['sheets'][0]['cells'] = {};
  rows.forEach((r, i) => { [1, 2, 3, 5].forEach((c, k) => { if (r[k] !== undefined) cells[`${i + 1},${c}`] = { v: r[k] as string | number }; }); calc.forEach((f, c) => { if (f) cells[`${i + 1},${c}`] = { f: f.replace(/#/g, String(i + 2)).replace(/@/g, '1') }; }); });
  const ev = new Evaluator(wbOf(cells)), row = (r: number) => [0, 4, 6, 7].map((c) => ev.value(0, r, c));
  expect(row(1)).toEqual([1, 99.99, 23, 122.99]); expect(row(2)).toEqual([2, 100, 0, 100]); expect(row(3)).toEqual(['', '', '', '']);
  expect(calcColumns(['Kod', 'Nazwa', 'Ilość', 'Cena zakupu', 'Cena sprzedaży'])).toBeUndefined();
  const pct = { s: { fmt: '0.00%' } }, typed = (x: string, p = pct) => typedPercent(parseInput(x, p), x)?.v;
  expect([typed('23'), typed('5,5'), typed('23%'), typed('0,23'), typed('-8'), typed('zw.')]).toEqual([.23, .055, .23, .23, -.08, 'zw.']);
  expect(typed('23', { s: { fmt: '0 "%"' } })).toBe(23);
});
async function wizard(preset: string, type: (root: HTMLElement) => void = () => {}) {
  vi.stubGlobal('matchMedia', () => ({ matches: false, addEventListener() {}, removeEventListener() {} }));
  const root = document.body.appendChild(document.createElement('main')); await mountSheets(root, null);
  root.querySelector<HTMLButtonElement>('#tblwiz')!.click();
  const pre = root.querySelector<HTMLSelectElement>('#t-pre')!; pre.value = preset; pre.dispatchEvent(new Event('change')); type(root);
  root.querySelector<HTMLButtonElement>('[data-x=go]')!.click();
  await vi.waitFor(() => expect(root.querySelector('#t-pre')).toBeNull());
  window.dispatchEvent(new Event('pagehide'));
  return JSON.parse(localStorage.getItem(draft)!).wb as Workbook;
}
it('budżet domowy: sumy kategorii, „Inne” i saldo zgadzają się, także po zapisie do XLSX', async () => {
  const wb = await wizard('budget'), sh = wb.sheets[0];
  const put = (r: number, cat: string, out?: number, inc?: number) => { sh.cells[`${r},1`] = { ...sh.cells[`${r},1`], v: cat }; if (out) sh.cells[`${r},3`].v = out; if (inc) sh.cells[`${r},4`].v = inc; };
  put(1, 'Jedzenie', 200); put(2, 'Jedzenie', 50.5); put(3, 'Wynagrodzenie', undefined, 5000); put(4, 'Prezenty', 100);
  for (const book of [wb, await importXlsx(await exportXlsx(wb))]) {
    const ev = new Evaluator(book), s = book.sheets[0], find = (t: string) => Number(Object.entries(s.cells).find(([k, c]) => k.endsWith(',6') && c.v === t)![0].split(',')[0]);
    const pair = (t: string) => [7, 8].map((c) => ev.value(0, find(t), c));
    expect(pair('Jedzenie')).toEqual([250.5, 0]); expect(pair('Inne')).toEqual([100, 0]); expect(pair('Razem')).toEqual([350.5, 5000]);
    expect(ev.value(0, find('Saldo'), 8)).toBe(4649.5); expect(s.dv).toHaveLength(1);
  }
});
it('kreator kosztorysu wstawia wzory i sumuje netto, VAT i brutto', async () => {
  const sh = (await wizard('quote')).sheets[0];
  expect(sh.cells['1,7'].f).toContain('E2+G2'); expect(sh.cells['21,4'].f).toBe('SUM(E2:E21)'); expect(sh.cells['21,6'].f).toBe('SUM(G2:G21)'); expect(sh.cells['21,7'].f).toBe('SUM(H2:H21)'); expect(sh.cells['21,3'].f).toBeUndefined();
});
it('po otwarciu podaje slajdy do sprawdzenia i nie zgłasza przerwania', async () => {
  vi.stubGlobal('matchMedia', () => ({ matches: false, addEventListener() {}, removeEventListener() {} }));
  const z = await JSZip.loadAsync(await exportPptx(deck(picture(), el('Tekst'))));
  z.file(SR, (await z.file(SR)!.async('string')).replace('image1.png', 'brak.png'));
  const file = new File([await z.generateAsync({ type: 'arraybuffer' })], 'a.pptx'), root = document.body.appendChild(document.createElement('main')), seen: string[] = [];
  const watch = new MutationObserver((list) => list.forEach((m) => m.addedNodes.forEach((n) => { if ((n as HTMLElement).className === 'toast') seen.push(n.textContent!); })));
  watch.observe(root, { childList: true });
  await mountSlides(root, file);
  await vi.waitFor(() => expect(seen.some((t) => t.endsWith('Sprawdź slajdy: 1'))).toBe(true), { timeout: 6000, interval: 100 });
  expect(seen.join()).not.toContain('Przerwano'); watch.disconnect();
}, 10000);
