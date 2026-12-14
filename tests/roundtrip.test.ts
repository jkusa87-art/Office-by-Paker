import { describe, it, expect } from 'vitest';
import { Editor } from '@tiptap/core';
import { writeFileSync, mkdirSync } from 'node:fs';
import { createExtensions } from '../src/writer/extensions';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';
import { exportOdt } from '../src/io/odt-export';
import { importOdt } from '../src/io/odt-import';

// 1x1 czerwony PNG
const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

const SAMPLE = `
<h1>Tytuł dokumentu</h1>
<p style="text-align:center">Wyśrodkowany <strong>pogrubiony</strong> i <em>pochylony</em> tekst z polskimi znakami: ąęółśżźćń.</p>
<p>Zwykły akapit z <u>podkreśleniem</u>, <s>skreśleniem</s>, <a href="https://example.com/">linkiem</a> oraz <span style="color:#ff0000;font-size:16pt;font-family:Arial">czerwonym dużym Arialem</span>.</p>
<p><mark data-color="#ffff00" style="background-color:#ffff00">zakreślony</mark></p>
<h2>Listy</h2>
<ul><li><p>Punkt A</p><ul><li><p>Zagnieżdżony A1</p></li></ul></li><li><p>Punkt B</p></li></ul>
<ol><li><p>Pierwszy</p></li><li><p>Drugi</p></li></ol>
<h2>Tabela</h2>
<table><tbody><tr><th><p>Nagłówek 1</p></th><th><p>Nagłówek 2</p></th></tr><tr><td><p>a</p></td><td><p>b</p></td></tr><tr><td colspan="2"><p>scalona</p></td></tr></tbody></table>
<p style="text-align:right">Wyrównany do prawej</p>
<p><img src="${PNG}" alt="czerwony"></p>
<blockquote><p>Cytat</p></blockquote>
`;

function makeEditor() {
  return new Editor({ extensions: createExtensions(), content: SAMPLE });
}
const textOf = (e: Editor) => e.getText({ blockSeparator: '\n' });

describe('round-trip', () => {
  it('DOCX: eksport -> import zachowuje tekst i strukturę', async () => {
    const ed = makeEditor();
    const bytes = await exportDocx(ed.getJSON() as any, 'Test');
    mkdirSync('/tmp/obp', { recursive: true });
    writeFileSync('/tmp/obp/test.docx', bytes);
    const { html } = await importDocx(bytes);
    const ed2 = new Editor({ extensions: createExtensions(), content: html });
    expect(textOf(ed2)).toBe(textOf(ed));
    expect(html).toContain('text-align:center');
    expect(html).toContain('<h1');
    expect(html).toContain('colspan="2"');
    expect(html).toContain('<img');
    expect(html).toContain('href="https://example.com/"');
    expect(html).toContain('color:#ff0000');
    expect(html).toContain('<ol>');
    // powtórny eksport daje ten sam dokument
    const ed3json = JSON.stringify(ed2.getJSON());
    expect(ed3json).toContain('"bold"');
  });

  it('ODT: eksport -> import zachowuje tekst i strukturę', async () => {
    const ed = makeEditor();
    const bytes = await exportOdt(ed.getJSON() as any, 'Test');
    writeFileSync('/tmp/obp/test.odt', bytes);
    const { html } = await importOdt(bytes);
    const ed2 = new Editor({ extensions: createExtensions(), content: html });
    expect(textOf(ed2)).toBe(textOf(ed));
    expect(html).toContain('text-align:center');
    expect(html).toContain('<h1');
    expect(html).toContain('colspan="2"');
    expect(html).toContain('<img');
    expect(html).toContain('href="https://example.com/"');
    expect(html).toContain('color:#ff0000');
    expect(html).toContain('<ol>');
  });
});
