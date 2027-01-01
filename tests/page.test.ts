import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { writeFileSync, mkdirSync } from 'node:fs';
import { exportDocx } from '../src/io/docx-export';
import { exportOdt } from '../src/io/odt-export';
import { importDocx } from '../src/io/docx-import';
import { importOdt } from '../src/io/odt-import';
import { defaultPage } from '../src/io/page';

const doc: any = { type: 'doc', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Treść próbna' }] }] };
mkdirSync('/tmp/obp', { recursive: true });
const cases = [
  { name: 'land-right', p: { ...defaultPage(), landscape: true, ml: 1.5, mr: 1.5, mt: 2, mb: 3, header: 'Raport', footer: 'Poufne', num: 'footer-right' as const } },
  { name: 'a5-center', p: { ...defaultPage(), w: 14.8, h: 21, header: '', footer: '', num: 'footer-center' as const } },
  { name: 'hdr', p: { ...defaultPage(), header: 'Nagłówek', num: 'header-right' as const } },
];
describe('układ strony', () => {
  for (const c of cases) {
    it('DOCX ' + c.name, async () => {
      const b = await exportDocx(doc, 't', c.p); writeFileSync(`/tmp/obp/pg_${c.name}.docx`, b);
      const r = await importDocx(b);
      expect(r.page?.landscape).toBe(c.p.landscape);
      expect(r.page?.w).toBeCloseTo(c.p.w, 1); expect(r.page?.h).toBeCloseTo(c.p.h, 1);
      expect(r.page?.ml).toBeCloseTo(c.p.ml, 1); expect(r.page?.mb).toBeCloseTo(c.p.mb, 1);
      expect(r.page?.header).toBe(c.p.header); expect(r.page?.footer).toBe(c.p.footer); expect(r.page?.num).toBe(c.p.num);
    });
    it('ODT ' + c.name, async () => {
      const b = await exportOdt(doc, 't', c.p); writeFileSync(`/tmp/obp/pg_${c.name}.odt`, b);
      const r = await importOdt(b);
      expect(r.page?.landscape).toBe(c.p.landscape);
      expect(r.page?.w).toBeCloseTo(c.p.w, 1); expect(r.page?.h).toBeCloseTo(c.p.h, 1);
      expect(r.page?.mt).toBeCloseTo(c.p.mt, 1); expect(r.page?.mr).toBeCloseTo(c.p.mr, 1);
      expect(r.page?.header).toBe(c.p.header); expect(r.page?.footer).toBe(c.p.footer); expect(r.page?.num).toBe(c.p.num);
    });
  }
  it('domyślna strona nie dodaje nagłówka/stopki', async () => {
    const z = await JSZip.loadAsync(await exportDocx(doc, 't'));
    expect(Object.keys(z.files).some((f) => /header|footer/.test(f))).toBe(false);
  });
});

describe('inna pierwsza strona i komentarze ODT', () => {
  const p = { ...defaultPage(), header: 'Zwykły nagłówek', footer: 'Stopka', diffFirst: true, headerFirst: 'Strona tytułowa', footerFirst: 'Pierwsza stopka', num: 'footer-center' as const };
  const long: any = { type: 'doc', content: Array.from({ length: 70 }, (_, i) => ({ type: 'paragraph', content: [{ type: 'text', text: 'Akapit ' + i }] })) };
  it('DOCX', async () => {
    const b = await exportDocx(long, 't', p); writeFileSync('/tmp/obp/first.docx', b);
    const r = await importDocx(b);
    expect(r.page?.diffFirst).toBe(true); expect(r.page?.headerFirst).toBe('Strona tytułowa'); expect(r.page?.footerFirst).toBe('Pierwsza stopka'); expect(r.page?.header).toBe('Zwykły nagłówek');
  });
  it('ODT', async () => {
    const b = await exportOdt(long, 't', p); writeFileSync('/tmp/obp/first.odt', b);
    const r = await importOdt(b);
    expect(r.page?.diffFirst).toBe(true); expect(r.page?.headerFirst).toBe('Strona tytułowa'); expect(r.page?.footerFirst).toBe('Pierwsza stopka'); expect(r.page?.header).toBe('Zwykły nagłówek');
  });
  it('komentarz ODT', async () => {
    const mark = { type: 'comment', attrs: { id: 'c9', text: 'Do poprawy', author: 'Ewa', date: '2026-12-14T10:00:00.000Z' } };
    const d: any = { type: 'doc', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Ala ' }, { type: 'text', text: 'ma kota', marks: [mark] }, { type: 'text', text: ' i psa' }] }] };
    const b = await exportOdt(d, 't', defaultPage()); writeFileSync('/tmp/obp/cmt.odt', b);
    const r = await importOdt(b);
    expect(r.html).toContain('data-comment="Do poprawy"'); expect(r.html).toContain('data-author="Ewa"');
    expect(r.html).toMatch(/data-comment-id[^>]*>ma kota<\/span>/);
  });
});

describe('strony parzyste i nieparzyste', () => {
  const p = { ...defaultPage(), header: 'Nieparzysta', footer: 'Stopka N', diffEven: true, headerEven: 'Parzysta', footerEven: 'Stopka P', num: 'footer-center' as const };
  const long: any = { type: 'doc', content: Array.from({ length: 130 }, (_, i) => ({ type: 'paragraph', content: [{ type: 'text', text: 'Akapit ' + i }] })) };
  it('DOCX', async () => {
    const b = await exportDocx(long, 't', p); writeFileSync('/tmp/obp/even.docx', b);
    const r = await importDocx(b);
    expect(r.page?.diffEven).toBe(true); expect(r.page?.headerEven).toBe('Parzysta'); expect(r.page?.footerEven).toBe('Stopka P'); expect(r.page?.header).toBe('Nieparzysta');
  });
  it('ODT', async () => {
    const b = await exportOdt(long, 't', p); writeFileSync('/tmp/obp/even.odt', b);
    const r = await importOdt(b);
    expect(r.page?.diffEven).toBe(true); expect(r.page?.headerEven).toBe('Parzysta'); expect(r.page?.footerEven).toBe('Stopka P'); expect(r.page?.header).toBe('Nieparzysta');
  });
});

import { expandToc as xt } from '../src/io/util';
describe('spis ilustracji', () => {
  it('rozwija się do akapitów', () => {
    const doc = { type: 'doc', content: [{ type: 'lof' }, { type: 'paragraph', content: [{ type: 'text', text: 'Rysunek 1: Wykres' }] }, { type: 'paragraph', content: [{ type: 'text', text: 'Zwykły' }] }] } as never;
    const out = xt(doc) as { content: { content: { text: string }[] }[] };
    expect(out.content.map((p) => p.content?.[0]?.text)).toEqual(['Spis ilustracji', 'Rysunek 1: Wykres', 'Rysunek 1: Wykres', 'Zwykły']);
  });
});

it('reserves ODT header and footer space inside the supplied margins', async () => {
  const page = {...defaultPage(), header:'Raport', footer:'Stopka', mt:2.54, mb:3};
  const bytes = await exportOdt(doc,'Margins',page);
  const xml = await (await JSZip.loadAsync(bytes)).file('styles.xml')!.async('string');
  const parsed = new DOMParser().parseFromString(xml, 'application/xml');
  const style = 'urn:oasis:names:tc:opendocument:xmlns:style:1.0';
  const fo = 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0';
  const layout = parsed.getElementsByTagNameNS(style, 'page-layout-properties')[0];
  const bands = parsed.getElementsByTagNameNS(style, 'header-footer-properties');
  expect(bands).toHaveLength(2);
  // The actual text-area reservation includes both the header/footer height
  // and its separation from text, not just the height of the band.
  for (const [i, edge, gap, expected] of [[0,'top','bottom',page.mt],[1,'bottom','top',page.mb]] as const) {
    const margin = parseFloat(layout.getAttributeNS(fo,'margin-'+edge)!);
    const height = parseFloat(bands[i].getAttributeNS(fo,'min-height')!);
    const spacing = parseFloat(bands[i].getAttributeNS(fo,'margin-'+gap)!);
    // LibreOffice wlicza odstęp od tekstu w wysokość pasma (sprawdzone na wydruku).
    expect(height).toBeCloseTo(1.3,8);
    expect(spacing).toBe(0.3);
    expect(margin+height).toBeCloseTo(expected,8);
  }
  expect((await importOdt(bytes)).page).toMatchObject({mt:2.54,mb:3});
});

it('activates the base header for even-only text without creating phantom footers', async () => {
  const page = {...defaultPage(),diffEven:true,headerEven:'Lewa',diffFirst:true,headerFirst:'Pierwsza'};
  const bytes = await exportOdt(doc,'Variants',page);
  const xml = await (await JSZip.loadAsync(bytes)).file('styles.xml')!.async('string');
  expect(xml).toContain('<style:header>');
  expect(xml).not.toContain('<style:footer-left>');
  expect(xml).not.toContain('<style:footer-first>');
  expect((await importOdt(bytes)).page).toMatchObject({header:'',headerFirst:'Pierwsza',headerEven:'Lewa'});
});

it('keeps literal replacement tokens in ODT watermark text', async () => {
  const page = {...defaultPage(),watermark:'$1 i $&',header:'Firma'};
  const bytes = await exportOdt(doc,'Watermark',page);
  expect((await importOdt(bytes)).page?.watermark).toBe(page.watermark);
});
