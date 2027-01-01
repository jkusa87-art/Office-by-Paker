import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { exportOdp, importOdp } from '../src/slides/odp';
import { newDeck, newId, tableSpans, tableTransposeSquare, tableEditTracks, sortSlideTable, type Deck, type El } from '../src/slides/model';
import { connectorPoints, gradientCss, gradientOf, makeConnector, makeGradient, plainBullet, reverseConnector } from '../src/slides/paint';
import { evaluateOdfPath, fromSvgPath, odfPreset } from '../src/slides/shapes';
import { paintSlide } from '../src/slides/slideapp';
import { parseOdfChart, odfChartXml } from '../src/slides/odp-chart';

const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const deckOf = (...els: Partial<El>[]): Deck => { const d = newDeck(); d.slides = [{ els: els.map((e) => ({ id: newId(), type: 'rect', x: 50, y: 60, w: 200, h: 100, ...e }) as El) }]; return d; };
/** Plik PPTX z podanymi obiektami slajdu i motywem z gradientem, cieniem i grubszą linią. */
async function file(shapes: string, more: (z: JSZip) => Promise<void> | void = () => {}) {
  const z = await JSZip.loadAsync(await exportPptx(deckOf()));
  const edit = async (p: string, f: (s: string) => string) => z.file(p, f(await z.file(p)!.async('string')));
  await edit('ppt/slides/slide1.xml', (s) => s.replace('</p:spTree>', shapes + '</p:spTree>'));
  await edit('ppt/theme/theme1.xml', (s) => s.replace(/<a:fillStyleLst>.*?<\/a:fillStyleLst>/, '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill></a:fillStyleLst>')
    .replace(/<a:effectStyleLst>.*?<\/a:effectStyleLst>/, '<a:effectStyleLst><a:effectStyle><a:effectLst><a:outerShdw blurRad="50800" dist="25400" dir="5400000"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle></a:effectStyleLst>'));
  await more(z); return importPptx(await z.generateAsync({ type: 'uint8array' }));
}
const style = '<p:style><a:lnRef idx="3"><a:schemeClr val="accent2"/></a:lnRef><a:fillRef idx="2"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="1"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>';
const sp = (pr: string, body = '', st = style) => `<p:sp ${A}><p:nvSpPr><p:cNvPr id="20" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="127000" y="127000"/><a:ext cx="1270000" cy="635000"/></a:xfrm>${pr}</p:spPr>${st}<p:txBody>${body || '<a:bodyPr/><a:p><a:r><a:t>x</a:t></a:r></a:p>'}</p:txBody></p:sp>`;
const both = async (d: Deck) => [await importPptx(await exportPptx(d)), await importOdp(await exportOdp(d))];

describe('0.65.72: prezentacje', () => {
  it('kształt bierze gradient, cień, kolor i grubość linii ze stylu motywu', async () => {
    const d = await file(sp('<a:prstGeom prst="ellipse"/>')), e = d.slides[0].els[0];
    expect(gradientOf(e)?.stops.map((s) => s.color)).toEqual(['#4472c4', '#ffffff']); expect(e.grad!.angle).toBe(90);
    expect(e.shadow).toMatchObject({ dy: 2, blur: 4, color: '#000000', opacity: 0.4 }); expect(e.shadow!.dx).toBeCloseTo(0);
    expect([e.line, e.lineW]).toEqual(['#ed7d31', 1.5]);
    for (const back of await both(d)) {
      const b = back.slides[0].els[0];
      expect(b.type).toBe('ellipse'); expect(gradientOf(b)?.stops).toEqual(e.grad!.stops); expect(b.grad!.angle).toBeCloseTo(90); expect(b.shadow!.dy).toBeCloseTo(2, 1); expect(b.shadow!.opacity).toBeCloseTo(0.4);
    }
  });
  it('zmiana koloru usuwa gradient, a pusta lista efektów usuwa cień', async () => {
    const e = (await file(sp('<a:prstGeom prst="rect"/><a:effectLst/>'))).slides[0].els[0]; expect(e.shadow).toBeUndefined();
    e.fill = '#123456'; expect(gradientOf(e)).toBeUndefined();
    const d = newDeck(); d.slides = [{ els: [e] }]; for (const b of await both(d)) { expect(b.slides[0].els[0].fill).toBe('#123456'); expect(b.slides[0].els[0].grad).toBeUndefined(); }
  });
  it('uszkodzony gradient nie trafia do stylu strony', () => {
    const g = makeGradient('linear', 0, [{ at: 0, color: '#000000' }, { at: 1, color: '#ffffff' }])!; expect(gradientCss(g)).toBe('linear-gradient(90deg, rgba(0,0,0,1) 0%, rgba(255,255,255,1) 100%)');
    expect(gradientOf({ fill: g.base, grad: { ...g, stops: [{ at: 0, color: 'url(x)' }, { at: 1, color: '#ffffff' }] } })).toBeUndefined();
  });
  it('pomniejszony tekst i pole dopasowane do tekstu zostają takie, jak w pliku', async () => {
    const d = await file(sp('<a:prstGeom prst="rect"/>', '<a:bodyPr><a:normAutofit fontScale="50000" lnSpcReduction="20000"/></a:bodyPr><a:p><a:r><a:rPr sz="2400"/><a:t>mały</a:t></a:r></a:p>') + sp('<a:prstGeom prst="rect"/>', '<a:bodyPr><a:spAutoFit/></a:bodyPr><a:p><a:r><a:t>pole</a:t></a:r></a:p>').replace('id="20"', 'id="21"'));
    const [a, b] = d.slides[0].els; expect(a.paras![0].runs[0].size).toBe(12); expect(a.paras![0].lineSpacing).toBeCloseTo(0.8);
    const xml = async () => (await JSZip.loadAsync(await exportPptx(d))).file('ppt/slides/slide1.xml')!.async('string');
    expect(await xml()).toContain('<a:spAutoFit/>'); b.h += 30; expect(await xml()).not.toContain('<a:spAutoFit/>');
  });
  it('łącznik łamany zachowuje kształt, także obrócony i ze strzałką na początku', async () => {
    const cxn = (xf: string, prst: string, ln = '') => `<p:cxnSp ${A}><p:nvCxnSpPr><p:cNvPr id="30" name="C"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm ${xf}><a:off x="1270000" y="1270000"/><a:ext cx="2540000" cy="1270000"/></a:xfrm>${prst}<a:ln w="25400">${ln}</a:ln></p:spPr>${style}</p:cxnSp>`;
    const bent = '<a:prstGeom prst="bentConnector3"><a:avLst><a:gd name="adj1" fmla="val 25000"/></a:avLst></a:prstGeom>';
    const e = (await file(cxn('', bent))).slides[0].els[0]; expect(e.conn).toEqual({ n: 3, adj: [0.25] }); expect(e.line).toBe('#ed7d31');
    const turned = await file(cxn('rot="5400000"', bent, '<a:headEnd type="triangle"/>')), t = turned.slides[0].els[0];
    expect([t.w, t.h]).toEqual([100, 200]); expect(t.type).toBe('arrow'); expect(t.conn).toEqual({ n: 3, adj: [0.75], vert: true });
    const pts = connectorPoints(t.conn!, t.w, t.h, t.fh, t.fv);
    for (const back of await both(turned)) { const b = back.slides[0].els[0]; expect(b.conn).toEqual(t.conn); connectorPoints(b.conn!, b.w, b.h, b.fh, b.fv).forEach((p, i) => { expect(p[0]).toBeCloseTo(pts[i][0], 0); expect(p[1]).toBeCloseTo(pts[i][1], 0); }); expect(b.x).toBeCloseTo(t.x, 0); }
    const box = document.createElement('div'); paintSlide(box, turned, turned.slides[0]); expect(box.querySelector('path[marker-end]')?.getAttribute('d')).toMatch(/^M.*L.*L.*L/);
  });
  it('odwrócony łącznik przechodzi przez te same punkty', () => {
    for (const n of [2, 3, 4, 5]) { const c = makeConnector('bentConnector' + n, [0.2, 0.3, 0.6])!; expect(connectorPoints(reverseConnector(c), 10, 20, true, true).map((p) => p.map((v) => Math.round(v * 1e6) / 1e6))).toEqual(connectorPoints(c, 10, 20).reverse().map((p) => p.map((v) => Math.round(v * 1e6) / 1e6))); }
  });
  const table = (rows: string, pr = 'firstRow="1" bandRow="1"', id = '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}') => `<p:graphicFrame ${A}><p:nvGraphicFramePr><p:cNvPr id="40" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1905000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr ${pr}><a:tableStyleId>${id}</a:tableStyleId></a:tblPr><a:tblGrid><a:gridCol w="1270000"/><a:gridCol w="1270000"/></a:tblGrid>${rows}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
  const tc = (t: string, at = '') => `<a:tc ${at}><a:txBody><a:bodyPr/><a:p>${t ? `<a:r><a:t>${t}</a:t></a:r>` : ''}</a:p></a:txBody><a:tcPr/></a:tc>`, tr = (...c: string[]) => `<a:tr h="635000">${c.join('')}</a:tr>`;
  it('styl tabeli daje pasy, kolory i ramki, a scalenie zostaje w PPTX i ODP', async () => {
    const d = await file(table(tr(tc('A'), tc('B')) + tr(tc('1'), tc('2')) + tr(tc('Razem', 'gridSpan="2"'), tc('', 'hMerge="1"')))), e = d.slides[0].els[0];
    expect(e.fill).toBe('#4472c4'); expect(e.cellStyles!['1:0'].fill).toBe('#cfd5ea'); expect(e.cellStyles!['2:0'].fill).toBe('#e9ebf5');
    expect(e.cellStyles!['1:0'].borders!.top!.width).toBe(3); expect(e.cellStyles!['0:0'].borders!.bottom!.width).toBe(3);
    expect([...tableSpans(e).of]).toEqual([['2:0', [1, 2]]]);
    for (const b of await both(d)) { const x = b.slides[0].els[0]; expect([...tableSpans(x).hidden.keys()]).toEqual(['2:1']); expect(x.cellStyles!['1:0'].fill).toBe('#cfd5ea'); }
    const box = document.createElement('div'); paintSlide(box, d, d.slides[0]); const last = box.querySelector('tr:last-child')!; expect(last.children).toHaveLength(1); expect((last.children[0] as HTMLTableCellElement).colSpan).toBe(2);
  });
  it('scalenie przechodzi przez zmiany tabeli i nigdy nie zasłania tekstu', () => {
    const t: El = { id: 't', type: 'table', x: 0, y: 0, w: 90, h: 90, cells: [['a', '', 'c'], ['d', 'e', 'f'], ['g', 'h', 'i']], cellStyles: { '0:0': { span: [1, 2] } } };
    expect([...tableSpans({ ...t, ...tableTransposeSquare(t, { r1: 0, c1: 0, r2: 2, c2: 2 }) }).of]).toEqual([['0:0', [2, 1]]]);
    expect([...tableSpans({ ...t, ...tableEditTracks(t, 'row', 0, 1, true) }).of.keys()]).toEqual(['1:0']);
    expect([...tableSpans({ ...t, ...sortSlideTable(t, 0, 'desc', 'text') }).of.keys()]).toEqual(['2:0']);
    t.cells![0][1] = 'tekst'; expect(tableSpans(t).of.size).toBe(0);
    expect(tableSpans({ ...t, cells: [['a', '']], cellStyles: { '0:0': { span: [9, 9] } } }).of.get('0:0')).toEqual([1, 2]);
  });
  it('punktory i wcięcia pochodzą z układu i wzorca', async () => {
    const body = (lvl: string, t: string) => `<a:p><a:pPr${lvl}/><a:r><a:t>${t}</a:t></a:r></a:p>`;
    const ph = (idx: string, x: string) => `<p:sp ${A}><p:nvSpPr><p:cNvPr id="5${idx}" name="P"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="${idx}"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1905000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/>${x}</p:txBody></p:sp>`;
    const d = await file(ph('1', body('', 'a') + body(' lvl="1"', 'b')) + ph('2', body('', 'Przed')), async (z) => {
      const m = 'ppt/slideMasters/slideMaster1.xml', l = 'ppt/slideLayouts/slideLayout1.xml';
      z.file(m, (await z.file(m)!.async('string')).replace(/<p:bodyStyle>.*?<\/p:bodyStyle>/, '<p:bodyStyle><a:lvl1pPr marL="342900" indent="-342900"><a:spcBef><a:spcPct val="20000"/></a:spcBef><a:buChar char="•"/><a:defRPr sz="3000"/></a:lvl1pPr><a:lvl2pPr marL="742950" indent="-285750"><a:buChar char="–"/><a:defRPr sz="2800"/></a:lvl2pPr></p:bodyStyle>'));
      z.file(l, (await z.file(l)!.async('string')).replace('</p:spTree>', `<p:sp ${A}><p:nvSpPr><p:cNvPr id="9" name="L"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="2"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr marL="0" indent="0"><a:buNone/></a:lvl1pPr></a:lstStyle><a:p/></p:txBody></p:sp></p:spTree>`));
    });
    const [list, plain] = d.slides[0].els;
    expect(list.paras![0]).toMatchObject({ bullet: true, spaceBefore: 6 }); expect(list.paras![0].indentLeft).toBeUndefined();
    expect(list.paras![1]).toMatchObject({ bulletChar: '–', bulletLevel: 1, indentLeft: 58.5, firstLineIndent: -22.5 }); expect(plain.paras![0].bullet).toBeUndefined();
    for (const b of await both(d)) { const p = b.slides[0].els[0].paras!; expect(p[1]).toMatchObject({ bulletChar: '–', bulletLevel: 1 }); expect(p[1].indentLeft).toBeCloseTo(58.5, 1); expect(p[1].firstLineIndent).toBeCloseTo(-22.5, 1); expect(b.slides[0].els[1].paras![0].bullet).toBeUndefined(); }
  });
  it('znaki z czcionek symbolicznych stają się zwykłymi znakami', () => { expect(plainBullet('§', 'Wingdings')).toBe('▪'); expect(plainBullet('\uf0fc', 'Wingdings')).toBe('✓'); expect(plainBullet('·', 'Symbol')).toBe('•'); expect(plainBullet('–', 'Arial')).toBe('–'); });
  it('wykres wraca z ODP z danymi każdego rodzaju', async () => {
    for (const type of ['column', 'bar', 'line', 'area', 'pie', 'scatter'] as const) {
      const ch: NonNullable<El['ch']> = { type, title: 'Sprzedaż & koszt', cats: ['1', '2', '3'], series: [{ name: 'A', vals: [1, -2.5, 3] }, { name: 'B', vals: [4, 0, 6], missing: [false, true, false] }] };
      expect(parseOdfChart(odfChartXml(ch, '10cm', '5cm')), type).toEqual(ch);
    }
    const d = deckOf({ type: 'chart', ch: { type: 'combo', title: '', cats: ['x'], series: [{ name: 'K', vals: [1], kind: 'column' }, { name: 'L', vals: [2], kind: 'line', sec: true }] } });
    const back = await importOdp(await exportOdp(d)), c = back.slides[0].els[0]; expect(c.ch).toEqual(d.slides[0].els[0].ch);
    c.ch!.series[0].vals = [9]; expect((await importOdp(await exportOdp(back))).slides[0].els[0].ch!.series[0].vals).toEqual([9]);
  });
  it('czyta kształty LibreOffice: nazwy z PowerPointa, równania i ścieżki SVG', () => {
    expect(odfPreset('ooxml-homePlate', '40000')).toMatchObject({ prst: 'homePlate' }); expect(odfPreset('can', null)).toEqual({ prst: 'can' }); expect(odfPreset('non-primitive', null)).toBeUndefined();
    expect(evaluateOdfPath('M 0 0 L ?f1 0 ?f1 ?f0 0 $0 Z N', '0 0 0 0', '50', new Map([['f0', 'logheight/2'], ['f1', 'if(1,max(logwidth-10*2,0),0)']]), 200, 100)).toBe('M0 0 L90 0 L90 50 L0 50 Z');
    expect(evaluateOdfPath('M ?a 0 L 1 1', '0 0 0 0', '', new Map([['a', '?a+1']]), 10, 10)).toBeUndefined();
    expect(fromSvgPath('m0 0l10 0v10h-10z', '0 0 10 10')).toBe('M0 0 L100 0 L100 100 L0 100 Z');
  });
});
