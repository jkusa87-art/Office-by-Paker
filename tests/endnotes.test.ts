import { describe, it, expect } from 'vitest';
import { Editor } from '@tiptap/core';
import { writeFileSync } from 'node:fs';
import { createExtensions } from '../src/writer/extensions';
import { defaultPage } from '../src/io/page';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';
import { exportOdt } from '../src/io/odt-export';
import { importOdt } from '../src/io/odt-import';

const notes = (ed: Editor) => { const o: any[] = []; ed.state.doc.descendants((n) => { if (n.type.name === 'footnote') o.push([n.attrs.kind, n.attrs.text]); }); return o; };
describe('przypisy końcowe', () => {
  for (const [fmt, exp, imp] of [['docx', exportDocx, importDocx], ['odt', exportOdt, importOdt]] as const) {
    it(`${fmt}: zapis i odczyt`, async () => {
      const ed = new Editor({ extensions: createExtensions(), content: '<p>Tekst<sup data-footnote="dolny"></sup> dalej<sup data-footnote="końcowy A" data-kind="end"></sup> i<sup data-footnote="końcowy B" data-kind="end"></sup>.</p>' });
      const bytes = await exp(ed.getJSON() as any, 'T', defaultPage());
      writeFileSync(`/tmp/w/en.${fmt}`, bytes);
      const back: any = await imp(bytes as any);
      const ed2 = new Editor({ extensions: createExtensions(), content: typeof back === 'string' ? back : back.html ?? back });
      expect(notes(ed2)).toEqual([['foot', 'dolny'], ['end', 'końcowy A'], ['end', 'końcowy B']]);
    });
  }
});
