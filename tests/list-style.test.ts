import { describe, it, expect } from 'vitest';
import { Editor } from '@tiptap/core';
import { writeFileSync } from 'node:fs';
import { createExtensions } from '../src/writer/extensions';
import { defaultPage } from '../src/io/page';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';
import { exportOdt } from '../src/io/odt-export';
import { importOdt } from '../src/io/odt-import';

const html = (ls: string) => `<ol data-ls="${ls}"><li><p>A</p><ol><li><p>A1</p><ol><li><p>A1a</p></li></ol></li><li><p>A2</p></li></ol></li><li><p>B</p></li></ol>`;
const top = (ed: Editor) => { let v: any = 'none'; ed.state.doc.descendants((n) => { if (n.type.name === 'orderedList' && v === 'none') v = n.attrs.ls; }); return v; };
describe('style numeracji list', () => {
  it('HTML', () => { expect(top(new Editor({ extensions: createExtensions(), content: html('legal') }))).toBe('legal'); });
  for (const ls of ['legal', 'outline']) for (const [fmt, exp, imp] of [['docx', exportDocx, importDocx], ['odt', exportOdt, importOdt]] as const) {
    it(`${fmt} ${ls}`, async () => {
      const ed = new Editor({ extensions: createExtensions(), content: html(ls) });
      const bytes = await exp(ed.getJSON() as any, 'T', defaultPage());
      writeFileSync(`/tmp/w/ls_${ls}.${fmt}`, bytes);
      const back: any = await imp(bytes as any);
      const ed2 = new Editor({ extensions: createExtensions(), content: typeof back === 'string' ? back : back.html ?? back });
      expect(top(ed2)).toBe(ls);
    });
  }
});
