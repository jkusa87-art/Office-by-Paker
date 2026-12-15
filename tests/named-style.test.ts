import { it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { importDocx } from '../src/io/docx-import';
import { exportDocx } from '../src/io/docx-export';

it('nazwany styl akapitu: import → eksport zachowuje nazwę', async () => {
  const r: any = await importDocx(readFileSync('tests/fixtures/named-style.docx') as any);
  const html: string = typeof r === 'string' ? r : r.html;
  expect(html).toContain('data-sname="Cytat firmowy"');
  expect(html.match(/data-sname/g)!.length).toBe(1);
  const json = { type: 'doc', content: [{ type: 'paragraph', attrs: { sname: 'Cytat firmowy', spaceBefore: 12 }, content: [{ type: 'text', text: 'x' }] }] };
  const z = await JSZip.loadAsync(await exportDocx(json as any));
  const st = await z.file('word/styles.xml')!.async('string');
  const doc = await z.file('word/document.xml')!.async('string');
  expect(st).toContain('w:val="Cytat firmowy"');
  expect(doc).toContain('<w:pStyle w:val="S_Cytatfirmowy"/>');
  const back: any = await importDocx(await z.generateAsync({ type: 'uint8array' }));
  expect(typeof back === 'string' ? back : back.html).toContain('data-sname="Cytat firmowy"');
});

import { importOdt } from '../src/io/odt-import';
import { exportOdt } from '../src/io/odt-export';
it('nazwany styl akapitu w ODT: eksport → import', async () => {
  const json = { type: 'doc', content: [
    { type: 'paragraph', attrs: { sname: 'Cytat firmowy', spaceBefore: 12 }, content: [{ type: 'text', text: 'x' }] },
    { type: 'paragraph', content: [{ type: 'text', text: 'y' }] }] };
  const bytes = await exportOdt(json as any);
  const z = await JSZip.loadAsync(bytes);
  expect(await z.file('styles.xml')!.async('string')).toContain('style:display-name="Cytat firmowy"');
  const back: any = await importOdt(bytes);
  const html: string = typeof back === 'string' ? back : back.html;
  expect(html).toContain('data-sname="Cytat firmowy"');
  expect(html.match(/data-sname/g)!.length).toBe(1);
});
