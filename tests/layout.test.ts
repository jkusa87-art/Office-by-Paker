import { describe, it, expect } from 'vitest';
import { Editor } from '@tiptap/core';
import JSZip from 'jszip';
import { writeFileSync, mkdirSync } from 'node:fs';
import { createExtensions } from '../src/writer/extensions';
import { mergeDocument, tableToData } from '../src/writer/mailmerge';
import { titleBlocks } from '../src/writer/titlepage';
import { defaultPage, normalizePage } from '../src/io/page';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';
import { exportOdt } from '../src/io/odt-export';
import { importOdt } from '../src/io/odt-import';

const make = (content: unknown) => new Editor({ extensions: createExtensions(), content: content as any });

describe('kolumny, znak wodny, strona tytułowa, korespondencja', () => {
  const body = '<p>Szanowny <span data-merge="Imię">«Imię»</span> z <span data-merge="Miasto">«Miasto»</span></p>' + '<p>Lorem ipsum dolor sit amet. </p>'.repeat(80);

  for (const [fmt, exp, imp] of [['docx', exportDocx, importDocx], ['odt', exportOdt, importOdt]] as const) {
    for (const header of ['', 'Raport']) {
      it(`${fmt}: kolumny i znak wodny (nagłówek „${header}”)`, async () => {
        const page = { ...defaultPage(), cols: 2, colGap: 0.8, watermark: 'POUFNE & <tajne>', header };
        const bytes = await exp(make(body).getJSON() as any, 'T', page);
        mkdirSync('/tmp/obp', { recursive: true });
        writeFileSync(`/tmp/obp/layout${header}.${fmt}`, bytes);
        const r = await imp(bytes);
        expect(r.page).toMatchObject({ cols: 2, watermark: 'POUFNE & <tajne>', header });
        expect(r.page!.colGap).toBeCloseTo(0.8, 1);
        const e = make(r.html);
        expect(e.getText()).not.toContain('POUFNE');
        let fields = 0; e.state.doc.descendants((n) => { if (n.type.name === 'mergeField') fields++; });
        expect(fields).toBe(2);
      });
    }
  }

  it('DOCX zawiera pola MERGEFIELD i poprawny XML', async () => {
    const zip = await JSZip.loadAsync(await exportDocx(make(body).getJSON() as any, 'T', { ...defaultPage(), watermark: 'A' }));
    expect(await zip.file('word/document.xml')!.async('string')).toContain('MERGEFIELD Imię');
    for (const f of Object.keys(zip.files).filter((n) => n.endsWith('.xml'))) {
      const d = new DOMParser().parseFromString(await zip.file(f)!.async('string'), 'application/xml');
      expect(d.getElementsByTagName('parsererror'), f).toHaveLength(0);
    }
  });

  it('scala rekordy, każdy na nowej stronie', () => {
    const data = tableToData([['Imię', 'Miasto', ''], ['Anna', 'Kielce', 'x'], ['', '', ''], ['Jan', '', '']]);
    expect(data.fields).toEqual(['Imię', 'Miasto']);
    expect(data.rows).toHaveLength(2);
    const out = make(mergeDocument(make(body).getJSON() as any, data.rows));
    const text = out.getText();
    expect(text).toContain('Szanowny Anna z Kielce');
    expect(text).toContain('Szanowny Jan z ');
    expect(text).not.toContain('«');
    expect(out.getJSON().content!.filter((n) => n.type === 'pageBreak')).toHaveLength(1);
  });

  it('strona tytułowa kończy się podziałem strony i pomija puste pola', () => {
    const b = titleBlocks('center', { title: 'Raport', subtitle: '', author: 'JK', org: '', date: '' });
    expect(b.map((x) => x.type)).toEqual(['paragraph', 'paragraph', 'pageBreak']);
    expect(make({ type: 'doc', content: [...b, { type: 'paragraph' }] }).getText()).toContain('Raport');
  });

  it('normalizePage pilnuje zakresu kolumn', () => {
    expect(normalizePage({ w: 21, h: 29.7, cols: 9 }).cols).toBe(3);
    expect(normalizePage({ w: 21, h: 29.7 }).cols).toBe(1);
  });
});

describe('strona tytułowa przy dwóch kolumnach', () => {
  const content = () => ({ type: 'doc', content: [...titleBlocks('center', { title: 'Raport roczny', subtitle: 'Podsumowanie', author: 'JK', org: '', date: '2026' }), ...Array.from({ length: 70 }, () => ({ type: 'paragraph', content: [{ type: 'text', text: 'Lorem ipsum dolor sit amet.' }] }))] });
  for (const [fmt, exp, imp] of [['docx', exportDocx, importDocx], ['odt', exportOdt, importOdt]] as const) {
    it(`${fmt}: tytułowa jednokolumnowa, treść w kolumnach, po odczycie tak samo`, async () => {
      const page = { ...defaultPage(), cols: 2, header: 'Firma', diffFirst: true };
      const bytes = await exp(make(content()).getJSON() as any, 'T', page);
      writeFileSync(`/tmp/obp/title.${fmt}`, bytes);
      const r = await imp(bytes);
      expect(r.page).toMatchObject({ cols: 2, header: 'Firma', diffFirst: true });
      const nodes = make(r.html).getJSON().content!;
      const breaks = nodes.filter((n) => n.type === 'pageBreak');
      expect(breaks).toHaveLength(1);
      expect(breaks[0]!.attrs!.title).toBe(true);
      expect(nodes.filter((n) => n.type === 'paragraph' && n.content)).toHaveLength(74);
    });
  }
});

describe('kolumny dla fragmentu', () => {
  const doc = (tail: boolean) => ({ type: 'doc', content: [
    { type: 'paragraph', content: [{ type: 'text', text: 'Wstęp przed kolumnami' }] },
    { type: 'columns', attrs: { count: 3, gap: 0.7 }, content: Array.from({ length: 40 }, (_, i) => ({ type: 'paragraph', content: [{ type: 'text', text: `Wiersz ${i} lorem ipsum dolor sit amet` }] })) },
    ...(tail ? [{ type: 'paragraph', content: [{ type: 'text', text: 'Zakończenie' }] }] : []),
  ] });
  for (const [fmt, exp, imp] of [['docx', exportDocx, importDocx], ['odt', exportOdt, importOdt]] as const) {
    for (const tail of [true, false]) {
      it(`${fmt}: sekcja z 3 kolumnami (${tail ? 'z tekstem po niej' : 'na końcu dokumentu'})`, async () => {
        const bytes = await exp(make(doc(tail)).getJSON() as any, 'T', defaultPage());
        writeFileSync(`/tmp/obp/sec${tail ? 'T' : 'F'}.${fmt}`, bytes);
        const r = await imp(bytes);
        expect(r.page?.cols ?? 1).toBe(1);
        const nodes = make(r.html).getJSON().content!;
        const col = nodes.filter((n) => n.type === 'columns');
        expect(col).toHaveLength(1);
        expect(col[0]!.attrs).toMatchObject({ count: 3 });
        expect(col[0]!.attrs!.gap).toBeCloseTo(0.7, 1);
        expect(col[0]!.content).toHaveLength(40);
        expect(nodes.filter((n) => n.type === 'paragraph' && n.content)).toHaveLength(tail ? 2 : 1);
        expect(nodes[nodes.length - 1]!.type).toBe(tail ? 'paragraph' : 'columns');
      });
    }
  }
});

for (const [fmt,save,open] of [['DOCX',exportDocx,importDocx],['ODT',exportOdt,importOdt]] as const) {
  it(fmt + ' retains different gaps within a two-column document', async () => {
    const page = {...defaultPage(), cols:2, colGap:1.25};
    const editor = make('<p>Before</p><div data-columns data-count="2" data-gap="0"><p>A</p></div><div data-columns data-count="2" data-gap="0.43"><p>B</p></div><p>After</p>');
    const bytes = await save(editor.getJSON() as any, 'Test', page);
    const back = await open(bytes);
    const sections = make(back.html).getJSON().content!.filter(n => n.type === 'columns');
    expect(sections).toHaveLength(2);
    expect(sections[0].attrs?.gap).toBe(0);
    expect(sections[1].attrs?.gap).toBeCloseTo(0.43,2);
    expect(back.page?.cols).toBe(2);
  });
}

it('ODT keeps a title and manual break without inserting a blank paragraph', async () => {
  const page = {...defaultPage(),cols:3};
  const editor = make('<h1>Title</h1><div data-page-break data-title></div><p>First</p><div data-page-break></div><p>End</p>');
  const bytes = await exportOdt(editor.getJSON() as any,'Test',page);
  const zip = await JSZip.loadAsync(bytes);
  const xml = await zip.file('content.xml')!.async('string');
  expect(xml).toContain('fo:break-after="page"');
  expect(xml).toContain('fo:break-before="page"');
  const back = await importOdt(bytes);
  expect(back.page?.cols).toBe(3);
  const nodes = make(back.html).getJSON().content!;
  expect(nodes.map(n => n.type)).toEqual(['heading','pageBreak','paragraph','pageBreak','paragraph']);
  expect(nodes[1].attrs?.title).toBe(true);
});
