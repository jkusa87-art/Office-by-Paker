import { describe, it, expect } from 'vitest';
import { Editor } from '@tiptap/core';
import JSZip from 'jszip';
import { createExtensions } from '../src/writer/extensions';
import { defaultPage } from '../src/io/page';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';
import { exportOdt } from '../src/io/odt-export';
import { importOdt } from '../src/io/odt-import';
import { tasksFromHtml } from '../src/io/util';
import { changeCase, convertCase, moveBlock } from '../src/writer/everyday';

const mk = (content: string) => new Editor({ extensions: createExtensions(), content, parseOptions: { preserveWhitespace: 'full' } });
const press = (ed: Editor, key: string, opts: KeyboardEventInit = {}) => {
  const ev = new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...opts });
  ed.view.someProp('handleKeyDown', (f) => f(ed.view, ev));
  return ev;
};

describe('codzienne funkcje edytora', () => {
  it('Tab wstawia tabulator, Shift+Tab go usuwa', () => {
    const ed = mk('<p>ab</p>');
    ed.commands.setTextSelection(2);
    press(ed, 'Tab');
    expect(ed.state.doc.textContent).toBe('a\tb');
    press(ed, 'Tab', { shiftKey: true });
    expect(ed.state.doc.textContent).toBe('ab');
  });
  it('Tab w liście nadal zmienia poziom', () => {
    const ed = mk('<ul><li><p>A</p></li><li><p>B</p></li></ul>');
    ed.commands.setTextSelection(7);
    press(ed, 'Tab');
    expect(ed.state.doc.textContent).toBe('AB');
    let nested = false; ed.state.doc.descendants((n, _p, parent) => { if (n.type.name === 'bulletList' && parent?.type.name === 'listItem') nested = true; });
    expect(nested).toBe(true);
  });
  it('tabulator przechodzi przez DOCX i ODT', async () => {
    const ed = mk('<p>Imię:\tJan</p>');
    const docx = await exportDocx(ed.getJSON() as any, 'T', defaultPage());
    const xml = await (await JSZip.loadAsync(docx)).file('word/document.xml')!.async('string');
    expect(xml).toContain('<w:tab/>');
    const back: any = await importDocx(docx as any);
    expect(mk(back.html).state.doc.textContent).toBe('Imię:\tJan');
    const odt = await exportOdt(ed.getJSON() as any, 'T', defaultPage());
    const back2: any = await importOdt(odt as any);
    expect(mk(typeof back2 === 'string' ? back2 : back2.html).state.doc.textContent).toBe('Imię:\tJan');
  });
  it('wielkość liter', () => {
    expect(convertCase('ala ma KOTA. to jest łódź', 'sentence')).toBe('Ala ma kota. To jest łódź');
    expect(convertCase('ala ma kota', 'title')).toBe('Ala Ma Kota');
    expect(convertCase('żółw', 'upper')).toBe('ŻÓŁW');
    const ed = mk('<p>ala <strong>ma</strong> kota</p>');
    ed.commands.selectAll();
    changeCase(ed, 'upper');
    expect(ed.state.doc.textContent).toBe('ALA MA KOTA');
    expect(ed.getHTML()).toContain('<strong>MA</strong>');
  });
  it('przenoszenie akapitu w górę i w dół', () => {
    const ed = mk('<p>1</p><p>2</p><p>3</p>');
    ed.commands.setTextSelection(5); // w „2”
    moveBlock(ed, -1);
    expect(ed.getText({ blockSeparator: ',' })).toBe('2,1,3');
    moveBlock(ed, 1); moveBlock(ed, 1);
    expect(ed.getText({ blockSeparator: ',' })).toBe('1,3,2');
    expect(ed.state.selection.$from.parent.textContent).toBe('2');
  });
  it('lista zadań zapisuje się jako ☐/☑ i wraca jako lista', async () => {
    const ed = mk('<ul data-type="taskList"><li data-type="taskItem" data-checked="true"><p>Mleko</p></li><li data-type="taskItem" data-checked="false"><p>Chleb</p></li></ul>');
    for (const [exp, imp] of [[exportDocx, importDocx], [exportOdt, importOdt]] as const) {
      const bytes = await exp(ed.getJSON() as any, 'T', defaultPage());
      const back: any = await imp(bytes as any);
      const ed2 = mk(tasksFromHtml(typeof back === 'string' ? back : back.html));
      const items: [string, boolean][] = [];
      ed2.state.doc.descendants((n) => { if (n.type.name === 'taskItem') items.push([n.textContent, n.attrs.checked]); });
      expect(items).toEqual([['Mleko', true], ['Chleb', false]]);
    }
  });
});
