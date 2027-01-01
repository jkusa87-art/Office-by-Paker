// @vitest-environment jsdom
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { exportOdp, importOdp } from '../src/slides/odp';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { newDeck, newId, slideBackdrop, type Deck } from '../src/slides/model';
import { htmlToParas, paintSlide, parasToHtml } from '../src/slides/slideapp';
import { chartSvg } from '../src/sheets/chart';
import { readChartPaint, stackRanges } from '../src/sheets/chart-paint';
import { parseChartXml } from '../src/sheets/chart-read';
import { Evaluator } from '../src/sheets/formula';
import { newWorkbook } from '../src/sheets/model';

const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const both = async (d: Deck) => [await importPptx(await exportPptx(d)), await importOdp(await exportOdp(d))];

describe('0.65.73', () => {
  it('kolor i rozmiar punktora przechodzą przez PPTX, ODP i edycję', async () => {
    const d = newDeck();
    d.slides = [{ els: [{ id: newId(), type: 'text', x: 10, y: 10, w: 400, h: 200, paras: [
      { bullet: true, markColor: '#c00000', markSize: 0.7, runs: [{ t: 'Punkt', size: 24 }] },
      { bullet: true, bulletChar: '✓', runs: [{ t: 'Zwykły', size: 24, color: '#00aa00' }] }] }] }];
    for (const b of await both(d)) { const [p, q] = b.slides[0].els[0].paras!; expect([p.markColor, p.markSize]).toEqual(['#c00000', 0.7]); expect([q.markColor, q.markSize]).toEqual([undefined, undefined]); }
    const box = document.createElement('div'); box.innerHTML = parasToHtml(d.slides[0].els[0].paras!); document.body.append(box);
    expect(box.querySelector('p')!.getAttribute('style')).toMatch(/--mark:16\.8px;--mark-ink:#c00000/);
    expect(htmlToParas(box)[0]).toMatchObject({ bullet: true, markColor: '#c00000', markSize: 0.7 });
  });
  it('obraz w tle slajdu zostaje w ODP i PPTX, także kafelki, a zmiana koloru go usuwa', async () => {
    const d = newDeck(); d.media.tlo = PNG; d.slides = [{ els: [], bgImg: 'tlo' }, { els: [], bgImg: 'tlo', bgTile: [40, 30] }, { els: [] }];
    const [pptx, odp] = await both(d);
    for (const b of [pptx, odp]) { expect(slideBackdrop(b, b.slides[0])).toBe(PNG); expect(slideBackdrop(b, b.slides[1])).toBe(PNG); expect(b.slides[2].bgImg).toBeUndefined(); }
    expect(odp.slides[0].bgTile).toBeUndefined(); expect(odp.slides[1].bgTile![0]).toBeCloseTo(40, 0);
    const box = document.createElement('div'); paintSlide(box, odp, odp.slides[0]); expect(box.style.backgroundImage).toContain('data:image/png');
    odp.slides[0].bg = '#123456'; for (const b of await both(odp)) { expect(b.slides[0].bg).toBe('#123456'); expect(b.slides[0].bgImg).toBeUndefined(); }
  });
  it('obraz w tle wzorca LibreOffice widać na slajdzie bez własnego tła', async () => {
    const d = newDeck(); d.media.tlo = PNG; d.slides = [{ els: [], bgImg: 'tlo' }];
    const z = await JSZip.loadAsync(await exportOdp(d));
    const styles = await z.file('styles.xml')!.async('string'), content = await z.file('content.xml')!.async('string');
    const own = /<style:style style:name="dp1"[\s\S]*?<\/style:style>/.exec(content)![0];
    z.file('content.xml', content.replace(own, '').replace(' draw:style-name="dp1"', ''));
    z.file('styles.xml', styles.replace('</office:automatic-styles>', own.replace('dp1', 'Mtlo') + '</office:automatic-styles>').replace('<style:master-page style:name="Default"', '<style:master-page style:name="Default" draw:style-name="Mtlo"'));
    const back = await importOdp(await z.generateAsync({ type: 'uint8array' })); expect(slideBackdrop(back, back.slides[0])).toBe(PNG);
  });
  const C = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
  const ser = (i: number, color: string, vals: number[]) => `<c:ser><c:idx val="${i}"/><c:tx><c:v>S${i}</c:v></c:tx><c:spPr>${color}</c:spPr><c:cat><c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt></c:strLit></c:cat><c:val><c:numLit><c:ptCount val="2"/>${vals.map((v, k) => `<c:pt idx="${k}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numLit></c:val></c:ser>`;
  const xml = `<c:chartSpace ${C}><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="stacked"/>${ser(0, '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>', [1, 2])}${ser(1, '', [3, 4])}<c:dLbls><c:showVal val="1"/></c:dLbls></c:barChart></c:plotArea></c:chart></c:chartSpace>`;
  const look = () => { const doc = new DOMParser().parseFromString(xml, 'application/xml'); return { ch: parseChartXml(doc)!, paint: readChartPaint(doc, 'column', (f) => { const v = f?.children[0]?.getAttribute('val'); return v ? '#' + v.toLowerCase() : undefined; }, (i) => ['#4472c4', '#ed7d31'][i])! }; };
  it('wykres z PowerPointa zachowuje kolory, etykiety i skumulowanie w ODP i po zmianie danych', async () => {
    const { ch, paint } = look(); expect(paint).toEqual({ stack: 'stacked', labels: { value: true }, colors: ['#ff0000', '#ed7d31'] });
    const d = newDeck(); d.slides = [{ els: [{ id: newId(), type: 'chart', x: 0, y: 0, w: 400, h: 300, ch, chLook: paint }] }];
    for (const b of await both(d)) expect(b.slides[0].els[0].chLook).toEqual(paint);
  });
  it('koło zachowuje kolory wycinków i procenty', async () => {
    const d = newDeck(), paint = { labels: { percent: true }, points: ['#111111', '#222222'] };
    d.slides = [{ els: [{ id: newId(), type: 'chart', x: 0, y: 0, w: 400, h: 300, ch: { type: 'pie', title: '', cats: ['A', 'B'], series: [{ name: 'S', vals: [1, 3] }] }, chLook: paint }] }];
    for (const b of await both(d)) expect(b.slides[0].els[0].chLook).toMatchObject(paint);
    expect(chartSvg({ type: 'pie', title: '', paint }, d.slides[0].els[0].ch!, 400, 300)).toMatch(/>75%<\/text>/);
  });
  it('wykres skumulowany rysuje słupki jeden na drugim i nie przepuszcza obcych wartości', () => {
    expect(stackRanges([{ vals: [1, -2] }, { vals: [3, -4] }], 2, false)).toEqual([[[0, 1], [0, -2]], [[1, 4], [-2, -6]]]);
    expect(stackRanges([{ vals: [1] }, { vals: [3] }], 1, true)).toEqual([[[0, 25]], [[25, 100]]]);
    const { ch, paint } = look(), box = document.createElement('div'); box.innerHTML = chartSvg({ type: 'column', title: '', paint }, ch, 400, 300);
    const r = [...box.querySelectorAll('rect')].filter((e) => e.querySelector('title')); expect(r).toHaveLength(4); expect(r[0].getAttribute('x')).toBe(r[2].getAttribute('x'));
    expect(Number(r[2].getAttribute('y')) + Number(r[2].getAttribute('height'))).toBeCloseTo(Number(r[0].getAttribute('y')), 0); expect(box.querySelectorAll('.chart-label')).toHaveLength(4);
    expect(chartSvg({ type: 'column', title: '', paint: { colors: ['"><script>'] } }, ch, 400, 300)).not.toContain('script');
  });
  it('tekst jako warunek daje błąd, a PRAWDA i liczby działają', () => {
    const calc = (f: string) => { const wb = newWorkbook(); wb.sheets[0].cells['0,0'] = { v: 'tekst' }; wb.sheets[0].cells['5,0'] = { f }; return String(new Evaluator(wb).value(0, 5, 0)); };
    for (const f of ['JEŻELI("tekst";1;2)', 'NIE("tekst")', 'JEŻELI(A1;1;2)', 'ORAZ("tekst";PRAWDA)', 'JEŻELI("";1;2)', 'WARUNKI("tekst";1)']) expect(calc(f), f).toBe('#ARG!');
    expect(['JEŻELI("PRAWDA";1;2)', 'JEŻELI(0;1;2)', 'JEŻELI(B1;1;2)', 'NIE(FAŁSZ)'].map(calc)).toEqual(['1', '2', '2', 'true']);
  });
});
