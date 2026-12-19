import { it, expect } from 'vitest';
import { Editor } from '@tiptap/core';
import { createExtensions } from '../src/writer/extensions';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';
import { exportOdt } from '../src/io/odt-export';
import { importOdt } from '../src/io/odt-import';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';

for (const [name, save, open] of [['DOCX', exportDocx, importDocx], ['ODT', exportOdt, importOdt]] as const) {
  it(name + ' retains unequal widths across merged cells', async () => {
    const editor = new Editor({ extensions: createExtensions(), content:
      '<table><tr><td colspan="2" colwidth="110,240">A</td></tr><tr><td colwidth="110">B</td><td colwidth="240">C</td></tr></table>' });
    try {
      const {html} = await open(await save(editor.getJSON() as any, 'Test'));
      editor.commands.setContent(html);
      const widths: number[][] = [];
      editor.state.doc.descendants(n => { if (n.type.name === 'tableCell') widths.push(n.attrs.colwidth); });
      expect(widths).toEqual([[110,240],[110],[240]]);
    } finally { editor.destroy(); }
  });
}
it('XLSX retains explicit heights near common defaults', async () => {
  const rowH = {0:20,1:24,2:25};
  const bytes = await exportXlsx({sheets:[{name:'A', cells:{}, merges:[], colW:{}, rowH}]});
  expect((await importXlsx(bytes)).sheets[0].rowH).toEqual(rowH);
});
