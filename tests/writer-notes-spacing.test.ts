import { expect, it } from 'vitest';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';
import { exportOdt } from '../src/io/odt-export';
import { importOdt } from '../src/io/odt-import';
import JSZip from 'jszip';

const text = '  Źródło  A & B\t2026\n\n  Drugi wiersz  ';
const doc = { type: 'doc', content: [{ type: 'paragraph', content: [
  { type: 'text', text: 'Fragment', marks: [{ type: 'comment', attrs: { id: 'c1', text, author: 'Jan' } }] },
  { type: 'footnote', attrs: { text } },
  { type: 'text', text: ' koniec' },
  { type: 'footnote', attrs: { kind: 'end', text } },
] }] };

for (const [fmt, save, open] of [['docx', exportDocx, importDocx], ['odt', exportOdt, importOdt]] as const) {
  it(fmt + ' zachowuje akapity i tabulatory w przypisach i komentarzach', async () => {
    const bytes = await save(doc, 'Notatki');
    const result = await open(bytes);
    const root = document.createElement('div');
    root.innerHTML = result.html;
    expect(root.querySelector('[data-comment]')?.getAttribute('data-comment')).toBe(text);
    expect(Array.from(root.querySelectorAll('[data-footnote]'), el => el.getAttribute('data-footnote'))).toEqual([text, text]);
    expect(root.querySelector('[data-kind=end]')).toBeTruthy();
    const zip = await JSZip.loadAsync(bytes);
    const part = fmt === 'docx' ? 'word/comments.xml' : 'content.xml';
    const xml = await zip.file(part)!.async('string');
    const tab = fmt === 'docx' ? '<w:tab/>' : '<text:tab/>';
    expect(xml).toContain(tab);
    zip.file(part, xml.replace(tab, fmt === 'docx' ? '<w:br/>' : '<text:line-break/>'));
    root.innerHTML = (await open(await zip.generateAsync({ type: 'uint8array' }))).html;
    expect(root.querySelector('[data-comment]')?.getAttribute('data-comment')).toBe(text.replace('\t', '\n'));
  });
}
