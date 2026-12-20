import { describe, it, expect } from 'vitest';
import { Editor } from '@tiptap/core';
import JSZip from 'jszip';
import { writeFileSync, mkdirSync } from 'node:fs';
import { createExtensions } from '../src/writer/extensions';
import { changeIndent, setPara } from '../src/writer/paragraph';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';
import { exportOdt } from '../src/io/odt-export';
import { importOdt } from '../src/io/odt-import';

const SAMPLE = `
<h1>Nagłówek</h1><p data-pstyle="title">Tytuł</p><p>Zwykły</p>
<p data-sb="12" data-sa="0" data-lh="1.5" data-il="2" data-ir="1" data-fi="1.25">Z formatowaniem</p>
<p data-lh="14pt" data-il="1.5" data-fi="-0.75">Wysunięcie</p>
<p data-lh="min18pt">Co najmniej</p>
<h2 data-sb="24" data-il="1">Wcięty nagłówek</h2>
<ul><li><p data-sa="10">Punkt</p></li></ul>
<blockquote><p>Cytat</p></blockquote>
<table><tbody><tr><td><p>komórka</p></td></tr></tbody></table>`;

const make = (content = SAMPLE) => new Editor({ extensions: createExtensions(), content });
/** Cechy akapitów po tekście (tylko niepuste). */
function formats(ed: Editor) {
  const out: Record<string, Record<string, unknown>> = {};
  ed.state.doc.descendants((n) => {
    if (!n.isTextblock || !n.textContent) return true;
    out[n.textContent] = Object.fromEntries(['spaceBefore', 'spaceAfter', 'lineHeight', 'indentLeft', 'indentRight', 'indentFirst']
      .filter((k) => n.attrs[k] != null).map((k) => [k, n.attrs[k]]));
    return false;
  });
  return out;
}

describe('formatowanie akapitu', () => {
  for (const [name, exp, imp] of [['docx', exportDocx, importDocx], ['odt', exportOdt, importOdt]] as const) {
    it(`${name}: zapis i odczyt nic nie gubi i nic nie dodaje`, async () => {
      const ed = make();
      const bytes = await exp(ed.getJSON() as any, 'Test');
      mkdirSync('/tmp/obp', { recursive: true });
      writeFileSync(`/tmp/obp/para.${name}`, bytes);
      const { html } = await imp(bytes);
      expect(formats(make(html))).toEqual(formats(ed));
    });
  }

  it('DOCX: akapit bez ustawień w obcym pliku to pojedyncza interlinia bez odstępów', async () => {
    const zip = new JSZip();
    zip.file('word/document.xml', '<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>x</w:t></w:r></w:p></w:body></w:document>');
    const { html } = await importDocx(await zip.generateAsync({ type: 'uint8array' }));
    expect(formats(make(html)).x).toEqual({ spaceAfter: 0, lineHeight: '1' });
  });

  it('wcięcie działa na zaznaczone akapity i nie schodzi poniżej zera', () => {
    const ed = make('<p>a</p><p>b</p>');
    ed.commands.selectAll();
    changeIndent(ed, 1); changeIndent(ed, 1);
    expect(formats(ed)).toEqual({ a: { indentLeft: 2.5 }, b: { indentLeft: 2.5 } });
    changeIndent(ed, -1); changeIndent(ed, -1); changeIndent(ed, -1);
    expect(formats(ed)).toEqual({ a: {}, b: {} });
    setPara(ed, () => ({ spaceAfter: 0 }));
    expect(ed.getHTML()).toContain('margin-bottom: 0pt');
  });
});

for (const [fmt, save, open] of [['DOCX', exportDocx, importDocx], ['ODT', exportOdt, importOdt]] as const) {
  it(fmt + ' keeps paragraph pagination and table headers', async () => {
    const editor = make('<p data-keep-next="1">A</p><p data-keep-lines="1">B</p><table><tr><th>Title</th></tr><tr><td>Body</td></tr></table>');
    const bytes = await save(editor.getJSON() as any, 'Test');
    const {html} = await open(bytes);
    const back = make(html);
    expect(back.getHTML()).toContain('data-keep-next="1"');
    expect(back.getHTML()).toContain('data-keep-lines="1"');
    expect(back.getHTML()).toMatch(/<th[ >]/);
    expect(back.getHTML()).toMatch(/<td[ >]/);
  });
}

it('keeps multiline contract rows together in ODT without losing address breaks', async () => {
  const editor = make('<table><tr><th>Adres</th></tr><tr><td>Rynek 2<br>Opole</td></tr></table>');
  const bytes = await exportOdt(editor.getJSON() as any, 'Umowa');
  const xml = await (await JSZip.loadAsync(bytes)).file('content.xml')!.async('string');
  expect(xml).toContain('<style:table-row-properties fo:keep-together="always"/>');
  expect(xml.match(/<table:table-row table:style-name="KeepRow">/g)).toHaveLength(2);
  const back = make((await importOdt(bytes)).html);
  expect(back.getHTML()).toContain('Rynek 2<br>Opole');
  editor.destroy();
  back.destroy();
});
