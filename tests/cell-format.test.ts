import { describe, it, expect } from 'vitest';
import { Editor } from '@tiptap/core';
import { writeFileSync } from 'node:fs';
import { createExtensions } from '../src/writer/extensions';
import { defaultPage } from '../src/io/page';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';
import { exportOdt } from '../src/io/odt-export';
import { importOdt } from '../src/io/odt-import';

const html = '<table><tbody><tr><th>A</th><th data-bg="#ff0000">B</th></tr><tr><td data-bg="#ffff00">1</td><td data-bd="none">2</td></tr></tbody></table>';
const cells = (ed: Editor) => { const out: any[] = []; ed.state.doc.descendants((n) => { if (n.type.name === 'tableCell' || n.type.name === 'tableHeader') out.push({ bg: n.attrs.bg, bd: n.attrs.bd }); }); return out; };
describe('tło i obramowanie komórek', () => {
  it('HTML zachowuje atrybuty', () => {
    const ed = new Editor({ extensions: createExtensions(), content: html });
    expect(cells(ed)).toEqual([{ bg: null, bd: null }, { bg: '#ff0000', bd: null }, { bg: '#ffff00', bd: null }, { bg: null, bd: 'none' }]);
  });
  for (const [fmt, exp, imp] of [['docx', exportDocx, importDocx], ['odt', exportOdt, importOdt]] as const) {
    it(`${fmt}: zapis i odczyt`, async () => {
      const ed = new Editor({ extensions: createExtensions(), content: html });
      const bytes = await exp(ed.getJSON() as any, 'T', defaultPage());
      writeFileSync(`/tmp/w/cells.${fmt}`, bytes);
      const back = await imp(bytes as any);
      const ed2 = new Editor({ extensions: createExtensions(), content: typeof back === 'string' ? back : (back as any).html ?? back });
      expect(cells(ed2)).toEqual([{ bg: null, bd: null }, { bg: '#ff0000', bd: null }, { bg: '#ffff00', bd: null }, { bg: null, bd: 'none' }]);
    });
  }
});
