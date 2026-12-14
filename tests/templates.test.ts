import { describe, it, expect } from 'vitest';
import { Editor } from '@tiptap/core';
import { createExtensions } from '../src/writer/extensions';
import { TEMPLATES } from '../src/writer/templates';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';
import { exportOdt } from '../src/io/odt-export';
import { importOdt } from '../src/io/odt-import';

const mk = (content: string) => new Editor({ element: document.createElement('div'), extensions: createExtensions(), content });
const styled = (ed: Editor) => { const out: string[] = []; ed.state.doc.descendants((n) => { if (n.type.name === 'paragraph' && n.attrs.pstyle) out.push(`${n.attrs.pstyle}:${n.textContent}`); }); return out; };

describe('szablony i style Tytuł/Podtytuł', () => {
  it.each(TEMPLATES.map((t) => [t.id, t] as const))('%s: zachowuje tytuły po DOCX i ODT', async (_id, t) => {
    const src = mk(t.html);
    const json = src.getJSON() as never;
    const want = styled(src);
    expect(want.length).toBeGreaterThan(0);
    for (const html of [(await importDocx(await exportDocx(json, t.name))).html, (await importOdt(await exportOdt(json, t.name))).html]) {
      const back = mk(html);
      expect(styled(back)).toEqual(want);
      expect(back.getText().replace(/\s+/g, '')).toContain(src.getText().replace(/\s+/g, '').slice(0, 40));
      back.destroy();
    }
    src.destroy();
  });
});
