// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import { Editor } from '@tiptap/core';
import JSZip from 'jszip';
import { createExtensions } from '../src/writer/extensions';
import { insertPageBreak, setColumns, toggleColumnLine } from '../src/writer/nodes';
import { insertOrientedPage, sectionPrintCss, setOrientation } from '../src/writer/pagesections';
import { printSections } from '../src/writer/pagination';
import { marginCss } from '../src/writer/printPage';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';
import { exportOdt } from '../src/io/odt-export';
import { importOdt } from '../src/io/odt-import';
import { defaultPage, normalizePage, sectionPage, sectionSetup, type PageSetup } from '../src/io/page';

const editors: Editor[] = [];
const edit = (content: string) => { const e = new Editor({ element: document.createElement('div'), extensions: createExtensions(), content }); editors.push(e); return e; };
afterEach(() => { editors.splice(0).forEach((e) => e.destroy()); });
const at = (e: Editor, text: string) => { let p = -1; e.state.doc.descendants((n, pos) => { if (p < 0 && n.isText && n.text!.includes(text)) p = pos + n.text!.indexOf(text); }); return p; };
const select = (e: Editor, a: string, b = a) => e.commands.setTextSelection({ from: at(e, a), to: at(e, b) + (a === b ? 0 : b.length) });
const shape = (e: Editor) => (e.getJSON().content as any[]).map((n) => (n.type === 'pageSection' ? `${n.attrs!.land ? 'L' : 'P'}[${n.content!.map((c: any) => c.content?.[0]?.text ?? c.type).join(',')}]` : n.content?.[0]?.text ?? n.type)).join(' ');
const html = '<p>a</p><div data-page-sect data-orient="landscape"><p>b</p><div data-page-break></div><p>c</p></div><p>d</p>';
const kinds = [['DOCX', exportDocx, importDocx], ['ODT', exportOdt, importOdt]] as const;
const again = async (k: (typeof kinds)[number], content: string, page?: Partial<PageSetup>) => {
  const p = normalizePage({ ...defaultPage(), ...page }), file = await k[1](edit(content).getJSON() as never, 'x', p), back = await k[2](file as never);
  return { file, page: back.page!, shape: shape(edit(back.html)), html: back.html };
};

describe('0.65.76: strony pionowe i poziome', () => {
  it('kładzie zaznaczenie na stronie poziomej i z powrotem', () => {
    const e = edit('<p>a</p><div data-page-break></div><p>b</p><p>c</p><p>d</p>');
    select(e, 'b', 'c'); expect(setOrientation(e, true, false)).toBe(true); expect(shape(e)).toBe('a L[b,c] d');
    expect(setOrientation(e, true, false)).toBe(false);
    expect(setOrientation(e, false, false)).toBe(true); expect(shape(e)).toBe('a b c d');
  });
  it('wstawia nową stronę w każdym ułożeniu', () => {
    const e = edit('<p>a</p><p>d</p>');
    select(e, 'a'); insertOrientedPage(e, true, false); expect(shape(e)).toBe('a L[paragraph] d');
    e.commands.insertContent('x'); insertPageBreak(e); e.commands.insertContent('y'); expect(shape(e)).toBe('a L[x,pageBreak,y] d');
    insertOrientedPage(e, false, false); e.commands.insertContent('z'); expect(shape(e)).toBe('a L[x,pageBreak,y] z pageBreak d');
  });
  it('strona pozioma na końcu nie dokłada pustej strony', () => {
    const e = edit('<p>a</p>'); select(e, 'a'); insertOrientedPage(e, true, false); expect(shape(e)).toBe('a L[paragraph]');
    insertOrientedPage(e, false, false); expect(shape(e)).toBe('a L[paragraph] paragraph');
  });
  it('kolumny działają wewnątrz strony poziomej, a nie obejmują zmiany ułożenia', () => {
    const e = edit(html); select(e, 'b'); expect(setColumns(e, 2)).toBe(true); expect(shape(e)).toBe('a L[columns,pageBreak,c] d');
    e.commands.selectAll(); expect(setColumns(e, 3)).toBe(false);
  });
  for (const k of kinds) {
    it(`${k[0]}: ułożenie stron zostaje po zapisie`, async () => {
      expect((await again(k, html)).shape).toBe('a L[b,pageBreak,c] d');
      expect((await again(k, '<div data-page-sect><p>b</p></div><p>c</p><div data-page-sect><p>e</p></div>', { landscape: k[0] === 'DOCX' })).html).not.toContain('\u0001');
      expect((await again(k, '<p>a</p><div data-page-sect><p>b</p></div>')).shape).toBe('a L[b]');
      const r = await again(k, '<p>a</p><div data-page-sect data-orient="portrait"><p>b</p></div><p>c</p>', { landscape: true });
      expect(r.shape).toBe('a P[b] c'); expect(r.page.landscape).toBe(true);
    });
    it(`${k[0]}: inny papier i marginesy fragmentu`, async () => {
      const r = await again(k, '<p>a</p><div data-page-sect data-dims="29.7 42 1 1.5 2 3"><p>b</p></div><p>c</p>');
      const dims = /data-dims="([^"]+)"/.exec(r.html)![1]!.split(' ').map(Number); [29.7, 42, 1, 1.5, 2, 3].forEach((v, i) => expect(Math.abs(dims[i]! - v)).toBeLessThan(0.02));
      expect((await again(k, html, { header: 'N', footer: 'S', num: 'footer-right' })).html).not.toContain('data-dims');
    });
    it(`${k[0]}: nagłówek pierwszej strony nie wraca po stronie poziomej, a numeracja idzie dalej`, async () => {
      const r = await again(k, html, { diffFirst: true, header: 'Zwykły', headerFirst: 'Pierwszy', num: 'footer-center', numStart: 5 });
      expect(r.shape).toBe('a L[b,pageBreak,c] d'); expect(r.page).toMatchObject({ header: 'Zwykły', headerFirst: 'Pierwszy', numStart: 5, diffFirst: true });
      const xml = await (await JSZip.loadAsync(r.file)).file(k[0] === 'DOCX' ? 'word/document.xml' : 'content.xml')!.async('string');
      expect(xml.match(k[0] === 'DOCX' ? /w:titlePg/g : /style:page-number="5"/g)).toHaveLength(1);
    });
    it(`${k[0]}: linia między kolumnami`, async () => {
      const r = await again(k, '<p>a</p><div data-columns data-count="2" data-gap="1" data-line="1"><p>b</p></div><div data-page-sect><div data-columns data-count="3" data-gap="1" data-line="1"><p>c</p></div></div><p>d</p>');
      expect(r.html.match(/data-line="1"/g)).toHaveLength(2); expect(r.shape).toBe('a columns L[columns] d'); expect(r.page.colLine).toBeUndefined();
      expect((await again(k, '<p>a</p><p>b</p>', { cols: 2, colLine: true })).page).toMatchObject({ cols: 2, colLine: true });
      expect((await again(k, html, { cols: 2, colLine: true })).shape).toBe('a L[b,pageBreak,c] d');
    });
    it(`${k[0]}: pogrubienie wiersza nagłówka`, async () => {
      const r = await again(k, '<table><tbody><tr><th><p>Nazwa</p></th><th><p data-nb="1">Cena</p></th></tr><tr><td><p>x</p></td><td><p>1</p></td></tr></tbody></table><p>k</p>');
      expect(r.html).not.toContain('<strong>'); expect(r.html).not.toContain('data-sname');
      expect(r.html).toMatch(/<th[^>]*><p>Nazwa/); expect(r.html).toMatch(/<th[^>]*><p data-nb="1">Cena/);
    });
  }
  it('DOCX: pogrubienie nagłówka jest w stylu akapitu', async () => {
    const zip = await JSZip.loadAsync(await exportDocx(edit('<table><tbody><tr><th><p>N</p></th></tr></tbody></table>').getJSON() as never));
    expect(await zip.file('word/document.xml')!.async('string')).toContain('<w:pStyle w:val="PakerTableHeading"/>');
    expect(await zip.file('word/styles.xml')!.async('string')).toMatch(/w:styleId="PakerTableHeading"[\s\S]*?<w:b\/>/);
  });
  it('linię we fragmencie włącza i wyłącza to samo polecenie', () => {
    const e = edit('<p>a</p><div data-columns data-count="2"><p>b</p></div>');
    select(e, 'a'); expect(toggleColumnLine(e)).toBeNull(); select(e, 'b'); expect(toggleColumnLine(e)).toBe(true); expect(e.getHTML()).toContain('column-rule'); expect(toggleColumnLine(e)).toBe(false);
  });
  it('wydruk: nazwane strony, a w kolumnach osobne grupy bez pustych kartek', () => {
    const page = defaultPage(), doc = document.createElement('div'); doc.innerHTML = '<p>a</p><div data-page-break></div><div data-page-sect data-orient="landscape" class="page-sect"><p>b</p></div><div data-page-break></div><p>c</p>';
    expect(sectionPrintCss(doc, page, (p) => marginCss(p, true))).toContain('size:29.7cm 21cm; margin:2.54cm 2.54cm 2.54cm 2.54cm;');
    expect(Array.from(printSections(doc).children, (s) => s.textContent)).toEqual(['a', 'b', 'c']);
  });
  it('wymiary fragmentu zapisuje tylko wtedy, gdy są inne', () => {
    const page = defaultPage(), own = sectionPage(page, { land: true });
    expect(sectionSetup(page, { ...own, w: 29.7, h: 21, landscape: true })).toEqual({ land: true, dims: null });
    expect(sectionPage(page, { land: true, dims: 'x' })).toEqual(own);
  });
});
