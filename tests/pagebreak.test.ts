import { describe, it, expect } from 'vitest';
import { Editor } from '@tiptap/core';
import { createExtensions } from '../src/writer/extensions';
import { insertPageBreak } from '../src/writer/nodes';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';
import { exportOdt } from '../src/io/odt-export';
import { importOdt } from '../src/io/odt-import';

const p = (t: string) => ({ type: 'paragraph', content: [{ type: 'text', text: t }] });
const doc = { type: 'doc', content: [p('Strona pierwsza'), { type: 'pageBreak' }, p('Strona druga')] };
const shape = /Strona pierwsza<\/p><div data-page-break[^>]*><\/div><p[^>]*>(<span[^>]*>)?Strona druga/;

// jsdom nie liczy układu, a focus() przewija do kursora z opóźnieniem
const rect = { top: 0, bottom: 0, left: 0, right: 0, width: 0, height: 0 };
for (const proto of [Text.prototype, Range.prototype] as any[]) { proto.getClientRects = () => [rect]; proto.getBoundingClientRect = () => rect; }

describe('podział strony', () => {
  it('po wstawieniu kursor ląduje w nowym akapicie za podziałem', () => {
    const el = document.createElement('div'); document.body.appendChild(el);
    const ed = new Editor({ element: el, extensions: createExtensions(), content: '<p>AlaOla</p><ul><li><p>x</p></li></ul>' });
    ed.commands.setTextSelection(4); insertPageBreak(ed); ed.commands.insertContent('1');
    expect(ed.getHTML()).toMatch(/^<p>Ala<\/p><div data-page-break[^>]*><\/div><p>1Ola<\/p>/);
    ed.commands.setTextSelection(ed.state.doc.content.size - 7); insertPageBreak(ed); ed.commands.insertContent('2');
    expect(ed.getHTML()).toMatch(/<\/ul><div data-page-break[^>]*><\/div><p>2<\/p>/);
    return new Promise<void>((done) => setTimeout(() => { ed.destroy(); done(); }, 100));
  });
  it('DOCX w obie strony, bez dodatkowych akapitów', async () => {
    const { html } = await importDocx(await exportDocx(doc as never, 't'));
    expect(html).toMatch(shape);
    expect(html.match(/<p/g)).toHaveLength(2);
  });
  it('ODT w obie strony', async () => {
    const { html } = await importOdt(await exportOdt(doc as never, 't'));
    expect(html).toMatch(shape);
    expect(html.match(/<p/g)).toHaveLength(2);
  });
});
