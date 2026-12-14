import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import { writeFileSync, mkdirSync } from 'node:fs';
import { exportDocx } from '../src/io/docx-export';
import { exportOdt } from '../src/io/odt-export';
import { importDocx } from '../src/io/docx-import';
import { importOdt } from '../src/io/odt-import';
import { defaultPage } from '../src/io/page';

const doc: any = { type: 'doc', content: [{ type: 'paragraph', content: [{ type: 'text', text: 'Treść próbna' }] }] };
mkdirSync('/tmp/obp', { recursive: true });
const cases = [
  { name: 'land-right', p: { ...defaultPage(), landscape: true, ml: 1.5, mr: 1.5, mt: 2, mb: 3, header: 'Raport', footer: 'Poufne', num: 'footer-right' as const } },
  { name: 'a5-center', p: { ...defaultPage(), w: 14.8, h: 21, header: '', footer: '', num: 'footer-center' as const } },
  { name: 'hdr', p: { ...defaultPage(), header: 'Nagłówek', num: 'header-right' as const } },
];
describe('układ strony', () => {
  for (const c of cases) {
    it('DOCX ' + c.name, async () => {
      const b = await exportDocx(doc, 't', c.p); writeFileSync(`/tmp/obp/pg_${c.name}.docx`, b);
      const r = await importDocx(b);
      expect(r.page?.landscape).toBe(c.p.landscape);
      expect(r.page?.w).toBeCloseTo(c.p.w, 1); expect(r.page?.h).toBeCloseTo(c.p.h, 1);
      expect(r.page?.ml).toBeCloseTo(c.p.ml, 1); expect(r.page?.mb).toBeCloseTo(c.p.mb, 1);
      expect(r.page?.header).toBe(c.p.header); expect(r.page?.footer).toBe(c.p.footer); expect(r.page?.num).toBe(c.p.num);
    });
    it('ODT ' + c.name, async () => {
      const b = await exportOdt(doc, 't', c.p); writeFileSync(`/tmp/obp/pg_${c.name}.odt`, b);
      const r = await importOdt(b);
      expect(r.page?.landscape).toBe(c.p.landscape);
      expect(r.page?.w).toBeCloseTo(c.p.w, 1); expect(r.page?.h).toBeCloseTo(c.p.h, 1);
      expect(r.page?.mt).toBeCloseTo(c.p.mt, 1); expect(r.page?.mr).toBeCloseTo(c.p.mr, 1);
      expect(r.page?.header).toBe(c.p.header); expect(r.page?.footer).toBe(c.p.footer); expect(r.page?.num).toBe(c.p.num);
    });
  }
  it('domyślna strona nie dodaje nagłówka/stopki', async () => {
    const z = await JSZip.loadAsync(await exportDocx(doc, 't'));
    expect(Object.keys(z.files).some((f) => /header|footer/.test(f))).toBe(false);
  });
});
