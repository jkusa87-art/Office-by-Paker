import { it, expect } from 'vitest';
import { Editor } from '@tiptap/core';
import { createExtensions } from '../src/writer/extensions';
import { defaultPage } from '../src/io/page';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';
it('duży dokument (4000 akapitów) w rozsądnym czasie', async () => {
  const html = Array.from({ length: 4000 }, (_, i) => `<p>Akapit ${i} <b>pogrubiony</b> i zwykły tekst, który ma trochę długości, aby wypełnić linię.</p>`).join('');
  const ed = new Editor({ extensions: createExtensions(), content: html });
  let t = performance.now();
  const bytes = await exportDocx(ed.getJSON() as any, 'T', defaultPage());
  const te = performance.now() - t; t = performance.now();
  await importDocx(bytes as any);
  const ti = performance.now() - t;
  console.log('export ms', Math.round(te), 'import ms', Math.round(ti));
  expect(te).toBeLessThan(15000); expect(ti).toBeLessThan(15000);
}, 60000);
