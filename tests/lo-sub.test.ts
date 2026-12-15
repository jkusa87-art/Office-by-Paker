import { it, expect } from 'vitest';
import { readFileSync, existsSync } from 'node:fs';
import { importDocx } from '../src/io/docx-import';
import { importOdt } from '../src/io/odt-import';
const has = existsSync('tests/fixtures/lo-report.docx');
it.skipIf(!has)('indeksy z LibreOffice (position / procenty)', async () => {
  for (const [f, imp] of [['lo-report.docx', importDocx], ['lo-report.odt', importOdt]] as const) {
    const r: any = await imp(readFileSync('tests/fixtures/' + f) as any);
    const html = typeof r === 'string' ? r : r.html;
    expect(html).toMatch(/<sub[ >]/); expect(html).toMatch(/<sup[ >]/);
  }
});
