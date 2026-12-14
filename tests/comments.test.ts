import { describe, it, expect } from 'vitest';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';

describe('komentarze DOCX', () => {
  it('zapis i odczyt zachowuje komentarz', async () => {
    const mark = { type: 'comment', attrs: { id: 'c1', text: 'Popraw to', author: 'Jan', date: '2026-12-14T10:00:00.000Z' } };
    const doc: any = { type: 'doc', content: [{ type: 'paragraph', content: [
      { type: 'text', text: 'Zwykły ' }, { type: 'text', text: 'oznaczony', marks: [mark, { type: 'bold' }] }, { type: 'text', text: ' tekst', marks: [mark] }, { type: 'text', text: ' koniec' } ] }] };
    const bin = await exportDocx(doc, 't'); (await import('node:fs')).writeFileSync('/tmp/obp/cmt.docx', bin);
    const r = await importDocx(bin);
    expect(r.html).toContain('data-comment="Popraw to"');
    expect(r.html).toContain('data-author="Jan"');
    expect((r.html.match(/data-comment-id/g) ?? []).length).toBe(1);
  });
});
