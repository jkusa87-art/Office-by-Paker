import { describe, it, expect } from 'vitest';
import { writeFileSync, mkdirSync } from 'node:fs';
import { exportDocx } from '../src/io/docx-export';
import { exportOdt } from '../src/io/odt-export';
import { importDocx } from '../src/io/docx-import';
import { importOdt } from '../src/io/odt-import';

const t = (text: string, marks?: any[]) => ({ type: 'text', text, marks });
const doc: any = { type: 'doc', content: [
  { type: 'toc' },
  { type: 'heading', attrs: { level: 1 }, content: [t('Wstęp')] },
  { type: 'paragraph', content: [t('Tekst z przypisem'), { type: 'footnote', attrs: { text: 'Pierwszy przypis' } }, t(' dalej'), { type: 'footnote', attrs: { text: 'Drugi' } }] },
  { type: 'heading', attrs: { level: 2 }, content: [t('Podrozdział')] },
] };
mkdirSync('/tmp/obp', { recursive: true });
describe('przypisy i spis treści', () => {
  it('DOCX: przypisy i spis w obie strony', async () => {
    const b = await exportDocx(doc, 't'); writeFileSync('/tmp/obp/fn.docx', b);
    const h = (await importDocx(b)).html;
    expect(h).toContain('data-footnote="Pierwszy przypis"'); expect(h).toContain('data-footnote="Drugi"');
    expect(h).toContain('Spis treści'); expect((h.match(/Wstęp/g) ?? []).length).toBe(2);
  });
  it('ODT: przypisy i spis w obie strony', async () => {
    const b = await exportOdt(doc, 't'); writeFileSync('/tmp/obp/fn.odt', b);
    const h = (await importOdt(b)).html;
    expect(h).toContain('data-footnote="Pierwszy przypis"'); expect(h).toContain('data-footnote="Drugi"');
    expect(h).toContain('Spis treści');
  });
});
