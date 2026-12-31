import { expect, it } from 'vitest';
import JSZip from 'jszip';
import { exportPptx, importPptx } from '../src/slides/pptx';
import { exportOdp, importOdp } from '../src/slides/odp';
import { animationSteps, ANIMS } from '../src/slides/anim';
import { applyLayout, slideFrom } from '../src/slides/template';
import { contentSlide, type Deck, type El } from '../src/slides/model';

const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const rect = (id: string, o: Partial<El> = {}): El => ({ id, type: 'rect', x: 100, y: 100, w: 200, h: 80, fill: '#ff0000', paras: [{ runs: [{ t: id }] }], ...o });
const deckOf = (els: El[]): Deck => ({ w: 960, h: 540, media: {}, slides: [{ els }] });

/** Plik z dwoma układami: używanym (z logo) i nieużywanym. */
async function withLayouts() {
  const zip = await JSZip.loadAsync(await exportPptx(deckOf([rect('a')])));
  const sp = (id: number, ph: string, x: number, name: string) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr>${ph}</p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x}" y="127000"/><a:ext cx="2540000" cy="1270000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${ph ? '' : '<a:solidFill><a:srgbClr val="00AA55"/></a:solidFill>'}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>`;
  const layout = (name: string, x: number, extra = '') => `<p:sldLayout ${NS} type="obj" preserve="1"><p:cSld name="${name}"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${sp(2, '<p:ph type="title"/>', x, 'Tytuł')}${sp(3, '<p:ph idx="1"/>', x + 127000, 'Treść')}${extra}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;
  zip.file('ppt/slideLayouts/slideLayout1.xml', layout('Z logo', 254000, sp(9, '', 5080000, 'Logo')));
  zip.file('ppt/slideLayouts/slideLayout2.xml', layout('Nieużywany', 1270000));
  zip.file('ppt/slideLayouts/_rels/slideLayout2.xml.rels', await zip.file('ppt/slideLayouts/_rels/slideLayout1.xml.rels')!.async('string'));
  const edit = async (p: string, f: (s: string) => string) => zip.file(p, f(await zip.file(p)!.async('string')));
  await edit('[Content_Types].xml', (s) => s.replace('</Types>', '<Override PartName="/ppt/slideLayouts/slideLayout2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/></Types>'));
  await edit('ppt/slideMasters/slideMaster1.xml', (s) => s.replace('</p:sldLayoutIdLst>', '<p:sldLayoutId id="2147483650" r:id="rId9"/></p:sldLayoutIdLst>'));
  await edit('ppt/slideMasters/_rels/slideMaster1.xml.rels', (s) => s.replace('</Relationships>', '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout2.xml"/></Relationships>'));
  await edit('ppt/slides/slide1.xml', (s) => s.replace('<p:cNvSpPr/><p:nvPr/>', '<p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr>'));
  return importPptx(await zip.generateAsync({ type: 'uint8array' }));
}

it('wszystkie układy z PPTX zostają, a logo układu nie dubluje się na slajdzie', async () => {
  const deck = await withLayouts();
  expect(deck.tpl!.layouts.map((l) => l.name)).toEqual(['Z logo', 'Nieużywany']);
  expect(deck.slides[0].els.map((e) => !!e.lay)).toEqual([true, false]);
  expect(deck.tpl!.layouts[1].slide!.els.map((e) => e.ph?.type ?? 'obj')).toEqual(['title', 'obj']);
  const zip = await JSZip.loadAsync(await exportPptx(deck)), slide = await zip.file('ppt/slides/slide1.xml')!.async('string');
  expect(slide).not.toContain('Logo'); expect(slide).toContain('<p:ph type="title"/>');
  expect(await zip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string')).toContain('/ppt/slideLayouts/slideLayout1.xml');
  const again = await importPptx(await zip.generateAsync({ type: 'uint8array' }));
  expect(again.tpl!.layouts.map((l) => l.name)).toEqual(['Z logo', 'Nieużywany']); expect(again.slides[0].els).toHaveLength(2);
});

it('zmienione logo zostaje na slajdzie, a oryginał z układu się chowa', async () => {
  const deck = await withLayouts(); deck.slides[0].els[0].x += 50;
  const xml = await (await JSZip.loadAsync(await exportPptx(deck))).file('ppt/slides/slide1.xml')!.async('string');
  expect(xml).toContain('showMasterSp="0"'); expect(xml).toContain('Logo');
});

it('nowy slajd z układu, zmiana układu i slajd bez układu zapisują się poprawnie', async () => {
  const deck = await withLayouts(), [logo, other] = deck.tpl!.layouts;
  deck.slides.push(slideFrom(other), contentSlide()); applyLayout(deck.slides[0], other);
  expect(deck.slides[0].els.filter((e) => e.lay)).toHaveLength(0); expect(deck.slides[0].els[0].x).toBeCloseTo(100);
  const back = await importPptx(await exportPptx(deck));
  expect(back.slides.map((s) => s.layout)).toEqual([other.path, other.path, 'ppt/slideLayouts/slideLayout3.xml']);
  expect(back.tpl!.layouts.map((l) => l.name)).toEqual(['Z logo', 'Nieużywany', 'Pusty']); void logo;
});

it('zmieniony wzorzec zapisuje się razem z układami', async () => {
  const deck = await withLayouts(); deck.master = { els: [rect('pasek', { x: 0, y: 500, w: 960, h: 40, fill: '#123456' })], bg: '#ffeecc' };
  const back = await importPptx(await exportPptx(deck));
  expect(back.master!.bg).toBe('#ffeecc'); expect(back.master!.els[0].fill).toBe('#123456'); expect(back.tpl!.layouts).toHaveLength(2);
});

const all = () => ANIMS.map((a, i): El => rect(a.id, { anim: a.id, y: i * 20, ...(a.dir ? { animDirection: 'bottom' } : {}), ...(i % 3 === 1 ? { animStart: 'with', animDelay: 250 } : i % 3 === 2 ? { animStart: 'after' } : {}), ...(a.preset === 1 ? {} : { animDuration: 750 }) }));
const look = (d: Deck) => d.slides[0].els.map((e) => [e.anim, e.animStart, e.animDelay, e.animDuration, e.animDirection]);
it.each([['PPTX', exportPptx, importPptx], ['ODP', exportOdp, importOdp]] as const)('wszystkie animacje przechodzą przez %s', async (_n, save, open) => {
  const deck = deckOf(all()), back = await open(await save(deck));
  expect(look(back).map((x) => x.slice(0, 2).concat(x[4] as never))).toEqual(look(deck).map((x) => x.slice(0, 2).concat(x[4] as never)));
  for (const [i, e] of back.slides[0].els.entries()) if (deck.slides[0].els[i].animDuration) expect(Math.abs((e.animDuration ?? 500) - 750)).toBeLessThan(20);
});

it('kroki pokazu łączą efekty „z poprzednim” i „po poprzednim”', () => {
  const s = animationSteps([rect('a', { anim: 'fade' }), rect('b', { anim: 'fly', animStart: 'with', animDelay: 200 }), rect('c', { anim: 'spin', animStart: 'after', animDuration: 1000 }), rect('d', { anim: 'xFade' })]);
  expect(s.map((x) => x.items.map((y) => y.at))).toEqual([[0, 200, 700], [0]]); expect(s[0].ms).toBe(1700);
  expect(animationSteps([rect('a', { anim: 'fade', animStart: 'after' })])[0].auto).toBe(true);
});

it('oryginalna oś czasu zostaje, dopóki animacje się nie zmienią', async () => {
  const zip = await JSZip.loadAsync(await exportPptx(deckOf([rect('a', { anim: 'fade' }), rect('b')]))), p = 'ppt/slides/slide1.xml';
  zip.file(p, (await zip.file(p)!.async('string')).replace('presetID="10"', 'presetID="55"'));
  const deck = await importPptx(await zip.generateAsync({ type: 'uint8array' }));
  deck.slides[0].els.unshift(rect('nowy'));
  let xml = await (await JSZip.loadAsync(await exportPptx(deck))).file(p)!.async('string');
  expect(xml).toContain('presetID="55"'); expect(xml).toContain('spid="3"');
  deck.slides[0].els[1].anim = 'zoom';
  xml = await (await JSZip.loadAsync(await exportPptx(deck))).file(p)!.async('string');
  expect(xml).toContain('presetID="23"'); expect(xml).not.toContain('presetID="55"');
});

it.each([['PPTX', exportPptx, importPptx], ['ODP', exportOdp, importOdp]] as const)('film i dźwięk przechodzą przez %s', async (_n, save, open) => {
  const deck = deckOf([{ id: 'v', type: 'image', x: 10, y: 10, w: 320, h: 180, img: 'p', av: { kind: 'video', media: 'f', loop: true, ...(_n === 'PPTX' ? { auto: true } : {}) } }, { id: 'm', type: 'image', x: 10, y: 300, w: 160, h: 90, img: 'p', av: { kind: 'audio', media: 'g' } }]);
  deck.media = { p: PNG, f: 'data:video/mp4;base64,AAAAIGZ0eXA=', g: 'data:audio/mpeg;base64,SUQzBAA=' };
  const back = await open(await save(deck)), [v, m] = back.slides[0].els;
  expect(v.av).toMatchObject({ kind: 'video', loop: true, ...(_n === 'PPTX' ? { auto: true } : {}) }); expect(back.media[v.av!.media!]).toBe(deck.media.f);
  expect(m.av!.kind).toBe('audio'); expect(back.media[m.av!.media!]).toBe(deck.media.g);
});

it.runIf(!!process.env.PLIKI)('prawdziwe pliki', async () => {
  const fs = await import('node:fs'), dir = process.env.PLIKI!;
  for (const f of fs.readdirSync(dir).filter((x) => /^in.*\.pptx$/.test(x))) {
    const deck = await importPptx(fs.readFileSync(`${dir}/${f}`));
    fs.writeFileSync(`${dir}/out-${f}`, await exportPptx(deck));
    fs.writeFileSync(`${dir}/out-${f}.odp`, await exportOdp({ ...deck, slides: deck.slides.filter((s) => !s.els.some((e) => e.type === 'chart')) }));
    if (deck.tpl) { deck.slides.push(...deck.tpl.layouts.map(slideFrom)); fs.writeFileSync(`${dir}/lay-${f}`, await exportPptx(deck)); }
  }
  const d = deckOf(all()); fs.writeFileSync(`${dir}/anim.pptx`, await exportPptx(d)); fs.writeFileSync(`${dir}/anim.odp`, await exportOdp(d));
}, 60000);
