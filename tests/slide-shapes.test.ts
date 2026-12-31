import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { exportOdp, importOdp } from '../src/slides/odp';
import { customPath, EXTRA_SHAPES, fromOdf, pathToCustom, shapePath, toOdf } from '../src/slides/shapes';

const load = () => importPptx(new Uint8Array(readFileSync('tests/fixtures/ksztalty.pptx')));
it('chmura, serce i wykres pierścieniowy przetrwają zapis PPTX', async () => {
  const deck = await load(); expect(deck.slides[0].els.filter((e) => e.geom).map((e) => e.geom!.prst)).toEqual(['cloud', 'heart']);
  const z = await JSZip.loadAsync(await exportPptx(deck)), xml = await z.file('ppt/slides/slide1.xml')!.async('string');
  expect(xml).toContain('prst="cloud"'); expect(xml).toContain('prst="heart"'); expect(xml).toContain('CHMURKA');
  expect(await z.file(Object.keys(z.files).find(f=>/^ppt\/charts\/[^/]+\.xml$/.test(f))!)!.async('string')).toContain('<c:doughnutChart>');
});
it('kształty wracają z ODP jako ta sama ścieżka', async () => {
  const src = await load(); src.slides[0].els = src.slides[0].els.filter((e) => e.type !== 'chart'); // podgląd wykresu powstaje dopiero w przeglądarce
  const back = await importOdp(await exportOdp(src)), shapes = back.slides[0].els.filter((e) => e.geom); expect(shapes).toHaveLength(2);
  expect(shapes[0].geom!.path!.startsWith('M 20 88 C 6 88')).toBe(true);
  expect((await JSZip.loadAsync(await exportPptx(back))).file('ppt/slides/slide1.xml')).toBeTruthy();
});
it('każdy kształt z menu ma poprawną ścieżkę i zapis własnej geometrii', () => {
  for (const [k] of EXTRA_SHAPES) {
    const p = shapePath({ prst: k })!; expect(p, k).toMatch(/^M[-\d. MLCZ]+Z$/); expect(fromOdf(toOdf(p), '0 0 21600 21600'), k).toBeTruthy();
    const e = new DOMParser().parseFromString(pathToCustom(p).replace('<a:custGeom>', '<a:custGeom xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'), 'application/xml').documentElement; expect(customPath(e), k).toBeTruthy();
  }
});
