import { it, expect } from 'vitest';
import JSZip from 'jszip';
import { exportOdt } from '../src/io/odt-export';
import { importOdt } from '../src/io/odt-import';

const sample = (text:string, marks:unknown[] = []) => exportOdt({
  type:'doc', content:[{type:'paragraph', content:[{type:'text', text, marks}]}]
} as never, 'Test');

it('encodes edge spaces explicitly and normalizes CRLF in ODT', async () => {
  const zip = await JSZip.loadAsync(await sample('  Ala  ma\r\n kota '));
  const xml = await zip.file('content.xml')!.async('string');
  expect(xml).toContain('<text:s text:c="2"/>Ala<text:s text:c="2"/>ma<text:line-break/><text:s text:c="1"/>kota<text:s text:c="1"/>');
});
it('keeps deleted spacing, tabs and line breaks apart from metadata', async () => {
  const bytes = await sample('A  B\tC\nD', [{type:'deletion',attrs:{id:'d',author:'Ewa'}}]);
  const root = document.createElement('div');
  root.innerHTML = (await importOdt(bytes)).html;
  const del = root.querySelector('[data-del]')!;
  expect(del.textContent?.replace(/\u00a0/g,' ')).toBe('A  B\tCD');
  expect(del.querySelectorAll('br')).toHaveLength(1);
});
