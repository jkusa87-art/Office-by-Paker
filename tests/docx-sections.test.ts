import { it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { importDocx } from '../src/io/docx-import';
it('sekcje: nagłówek odziedziczony, orientacja z pierwszej sekcji', async () => {
  const r: any = await importDocx(readFileSync('tests/fixtures/word-like.docx') as any);
  expect(r.page.landscape).toBeFalsy();
  expect(r.page.header).toContain('Nagłówek firmowy');
  expect(r.page.num).not.toBe('none');
});
