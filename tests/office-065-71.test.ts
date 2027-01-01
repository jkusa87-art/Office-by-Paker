import { describe, expect, it } from 'vitest';
import { Editor } from '@tiptap/core';
import JSZip from 'jszip';
import { createExtensions } from '../src/writer/extensions';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';
import { exportOdt } from '../src/io/odt-export';
import { importOdt } from '../src/io/odt-import';
import { defaultPage, type PageSetup } from '../src/io/page';
import { bulletText, lookAttr, numberText, parseLook, parseTabs, tabsData } from '../src/io/tabs-lists';
import { tabWidth } from '../src/writer/tabstops';
import { hfCells, pageCss, printsMarginBoxes } from '../src/writer/printPage';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const docx = async (body: string, parts: Record<string, string> = {}) => {
  const zip = new JSZip(); zip.file('word/document.xml', `<w:document ${W}><w:body>${body}</w:body></w:document>`);
  for (const [k, v] of Object.entries(parts)) zip.file(`word/${k}.xml`, v);
  return importDocx(await zip.generateAsync({ type: 'uint8array' }));
};
const p = (text: string, ppr = '') => `<w:p>${ppr ? `<w:pPr>${ppr}</w:pPr>` : ''}<w:r><w:t>${text}</w:t></w:r></w:p>`;
const json = (html: string) => { const e = new Editor({ extensions: createExtensions(), content: html, parseOptions: { preserveWhitespace: 'full' } }); const j = e.getJSON() as any; e.destroy(); return j; };
const both = async (html: string, page: PageSetup = defaultPage()) => [await importDocx(await exportDocx(json(html), 't', page)), await importOdt(await exportOdt(json(html), 't', page))];

describe('0.65.71: dokumenty wyglądają tak samo po otwarciu i zapisie', () => {
  it('tabulatory: pozycja, wyrównanie i kropki wracają z DOCX i ODT', async () => {
    for (const r of await both('<p data-tabs="8:c;16:r:dot">A\tB\t12 zł</p>')) expect(r.html).toMatch(/data-tabs="8(\.0\d*)?:c;16(\.0\d*)?:r:dot"/);
    expect(parseTabs('8:c;zepsute')).toEqual([]);
    expect(tabsData([{ pos: 16, kind: 'right', leader: 'dot' }, { pos: 8, kind: 'center' }])).toBe('8:c;16:r:dot');
  });
  it('ODT liczy tabulator od wcięcia akapitu', async () => {
    const r = await importOdt(await exportOdt(json('<p data-il="2" data-tabs="10:l">A\tB</p>')));
    expect(r.html).toContain('data-tabs="10:l"');
  });
  it('style z Worda: „clear” usuwa tabulator odziedziczony', async () => {
    const styles = `<w:styles ${W}><w:style w:type="paragraph" w:styleId="X"><w:name w:val="X"/><w:pPr><w:tabs><w:tab w:val="left" w:pos="1440"/><w:tab w:val="right" w:pos="9072" w:leader="dot"/></w:tabs></w:pPr></w:style></w:styles>`;
    const { html } = await docx(p('a', '<w:pStyle w:val="X"/><w:tabs><w:tab w:val="clear" w:pos="1440"/></w:tabs>'), { styles });
    expect(html).toContain('data-tabs="16:r:dot"');
  });
  it('szerokość tabulatora: do prawej, do środka i siatka po ostatnim', () => {
    const cm = 96 / 2.54;
    expect(tabWidth([{ pos: 10, kind: 'right', leader: 'dot' }], 100, 50, 0, 600)).toMatchObject({ width: expect.closeTo(10 * cm - 151), leader: 'dot' });
    expect(tabWidth([{ pos: 10, kind: 'center' }], 100, 50, 0, 600).width).toBeCloseTo(10 * cm - 126);
    expect(tabWidth([{ pos: 16, kind: 'right' }], 100, 50, 0, 300).width).toBeCloseTo(149); // wąski ekran
    expect(tabWidth([], 10, 0, 0, 600).width).toBeCloseTo(1.27 * cm - 10);
  });
  it('numeracja „§ 1.”, „1.1.” i „a)” z wcięciami wraca z DOCX i ODT', async () => {
    const a = (t: string, l: number, h: number, b = false) => lookAttr({ text: t, left: l, hang: h, ...(b ? { bold: true } : {}) });
    const html = `<ol data-ls="legal"${a('§ %1.', 1, 1)}><li><p>X</p><ol${a('%1.%2.', 2, 1)}><li><p>Y</p><ol type="a"${a('%3)', 3, 1)}><li><p>Z</p></li></ol></li></ol></li></ol>`;
    for (const r of await both(html)) {
      expect(r.html).toContain('§ %1.'); expect(r.html).toContain('%1.%2.'); expect(r.html).toContain('%3)'); expect(r.html).toContain('type="a"');
    }
    const xml = await (await JSZip.loadAsync(await exportDocx(json(html)))).file('word/document.xml')!.async('string');
    expect(new Set(xml.match(/<w:numId w:val="\d+"/g))).toHaveProperty('size', 1); // jedna definicja, więc %1 zna swój numer
  });
  it('zwykła lista nie dostaje opisu, a punktory z czcionek symbolowych są czytelne', async () => {
    for (const r of await both('<ol><li><p>a</p></li></ol><ul><li><p>b</p></li></ul>')) expect(r.html).not.toContain('data-lf');
    expect(bulletText('\uf0b7', 'Symbol')).toBe('•'); expect(bulletText('\uf0fc', 'Wingdings')).toBe('✓'); expect(bulletText('–', null)).toBe('–');
    expect(parseLook('["%1.",1]', true)).toBeNull(); expect(parseLook('["•",1,1]', true)).toBeNull();
    expect(numberText(4, 'upperRoman')).toBe('IV'); expect(numberText(28, 'lowerLetter')).toBe('bb');
  });
  it('numer nagłówka z listy wielopoziomowej zostaje w tekście', async () => {
    const lvl = (i: number, t: string) => `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="${t}"/></w:lvl>`;
    const numbering = `<w:numbering ${W}><w:abstractNum w:abstractNumId="1">${lvl(0, '%1.')}${lvl(1, '%1.%2.')}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>`;
    const styles = `<w:styles ${W}>${[1, 2].map((n) => `<w:style w:type="paragraph" w:styleId="H${n}"><w:name w:val="heading ${n}"/><w:pPr><w:numPr><w:ilvl w:val="${n - 1}"/><w:numId w:val="1"/></w:numPr></w:pPr></w:style>`).join('')}</w:styles>`;
    const h = (n: number, t: string) => p(t, `<w:pStyle w:val="H${n}"/>`);
    const { html } = await docx(h(1, 'A') + h(2, 'B') + h(2, 'C') + h(1, 'D') + h(2, 'E'), { numbering, styles });
    expect(html.replace(/<[^>]+>/g, '|').replace(/\|+/g, '|')).toBe('|1. A|1.1. B|1.2. C|2. D|2.1. E|');
  });
  it('nagłówek bez pogrubienia i z własnym rozmiarem', async () => {
    const styles = `<w:styles ${W}><w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/><w:rPr><w:sz w:val="32"/></w:rPr></w:style></w:styles>`;
    const { html } = await docx(p('Tytuł', '<w:pStyle w:val="H1"/>'), { styles });
    expect(html).toContain('data-nb="1"'); expect(html).toContain('font-size:16pt');
    for (const r of await both(html)) { expect(r.html).toMatch(/<h1[^>]*data-nb="1"/); expect(r.html).toContain('font-size:16pt'); }
    for (const r of await both('<h1>Zwykły</h1>')) expect(r.html).not.toContain('data-nb');
  });
  it('czcionka motywu Worda', async () => {
    const styles = `<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>`;
    const theme = '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:fontScheme name="x"><a:majorFont><a:latin typeface="Aptos Display"/></a:majorFont><a:minorFont><a:latin typeface="Aptos"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>';
    expect((await docx(p('a'), { styles, 'theme/theme1': theme })).html).toContain('Aptos');
  });
  it('styl tabeli: pasy, kolor nagłówka, linie, a tabela bez linii zostaje bez linii', async () => {
    const styles = `<w:styles ${W}><w:style w:type="table" w:styleId="T"><w:name w:val="T"/><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="8" w:color="112233"/><w:insideH w:val="single" w:sz="8" w:color="112233"/></w:tblBorders><w:tblCellMar><w:top w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr><w:tcPr><w:shd w:val="clear" w:fill="4F81BD"/></w:tcPr></w:tblStylePr><w:tblStylePr w:type="band1Horz"><w:tcPr><w:shd w:val="clear" w:fill="D3DFEE"/></w:tcPr></w:tblStylePr></w:style></w:styles>`;
    const row = (t: string) => `<w:tr><w:tc>${p(t)}</w:tc></w:tr>`, rows = row('H') + row('1') + row('2');
    const { html } = await docx(`<w:tbl><w:tblPr><w:tblStyle w:val="T"/><w:tblLook w:firstRow="1" w:noHBand="0" w:noVBand="1" w:firstColumn="0"/></w:tblPr>${rows}</w:tbl><w:tbl>${row('x')}</w:tbl>`, { styles });
    const el = document.createElement('div'); el.innerHTML = html; const td = Array.from(el.querySelectorAll('td'));
    expect(td.map((c) => c.getAttribute('data-bg'))).toEqual(['#4f81bd', '#d3dfee', null, null]);
    expect(td[0].querySelector('strong')).not.toBeNull(); expect(td[0].getAttribute('data-cborder')).toContain('single:8:112233');
    expect(td[3].getAttribute('data-bd')).toBe('none');
  });
  it('nagłówek strony: lewa i prawa część, „Strona X z Y”, położenie i czcionka', async () => {
    const page: PageSetup = { ...defaultPage(), header: 'Umowa\t\tPoufne', footer: 'Strona {#} z {##}', footerAlign: 'right', hfSize: 11, hfColor: '#000000', border: { style: 'double', size: 6, color: 'C00000', space: 24 } };
    for (const r of await both('<p>x</p>', page)) {
      expect(r.page).toMatchObject({ header: 'Umowa\t\tPoufne', footer: 'Strona {#} z {##}', num: 'none', footerAlign: 'right', hfSize: 11, hfColor: '#000000' });
      expect(r.page!.border).toMatchObject({ style: 'double', color: 'C00000' }); expect(r.page!.border!.space).toBeCloseTo(24, 0);
      expect(r.page!.mt).toBeCloseTo(2.54, 1);
    }
  });
  it('wydruk ma prawdziwe numery stron na marginesie', () => {
    const page: PageSetup = { ...defaultPage(), header: 'L\tŚ\tP', footer: 'Strona {#} z {##}', numStart: 5, diffFirst: true };
    expect(hfCells(page, 'header', 'default')).toEqual(['"L"', '"Ś"', '"P"']);
    const css = pageCss(page, true);
    expect(css).toContain('counter(page, decimal)'); expect(css).toContain('counter(pages)'); expect(css).toContain(':first { counter-increment:page 5;');
    expect(pageCss(page, false)).not.toContain('counter');
    expect(hfCells({ ...page, header: 'a"}<b' }, 'header', 'default')[1]).not.toMatch(/a"\}|</);
    expect(printsMarginBoxes('Chrome/109.0')).toBe(false); expect(printsMarginBoxes('Chrome/140.0')).toBe(true);
  });
  it('sekcja od nowej strony zachowuje podział, a podział nie zostawia pustej kartki', async () => {
    const { html } = await docx(p('a', '<w:sectPr/>') + p('b') + '<w:sectPr/>');
    expect(html).toContain('data-page-break');
    const xml = await (await JSZip.loadAsync(await exportDocx(json('<p>a</p><div data-page-break></div><p>b</p>')))).file('word/document.xml')!.async('string');
    expect(xml).toContain('<w:pageBreakBefore/>'); expect(xml).not.toContain('w:type="page"');
    expect((await docx(p('a', '<w:sectPr/>') + p('b') + '<w:sectPr><w:type w:val="continuous"/></w:sectPr>')).html).not.toContain('data-page-break');
  });
  it('odstępy w komórkach takie jak na ekranie', async () => {
    const html = '<table><tbody><tr><td><p>a</p></td></tr></tbody></table>';
    const xml = await (await JSZip.loadAsync(await exportDocx(json(html)))).file('word/document.xml')!.async('string');
    expect(xml).toMatch(/<w:tc>.*w:after="0"/);
    for (const r of await both(html)) expect(r.html).not.toContain('data-sa');
  });
});
