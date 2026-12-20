import { afterEach, expect, it, vi } from 'vitest';
import { Editor } from '@tiptap/core';
import { createExtensions } from '../src/writer/extensions';
import { saveAsTemplate, openTemplates } from '../src/writer/extras';
import { findFields, nextField } from '../src/writer/formfields';
import { exportDocx } from '../src/io/docx-export';
import { importDocx } from '../src/io/docx-import';
import { exportOdt } from '../src/io/odt-export';
import { importOdt } from '../src/io/odt-import';

const root = document.body;
let ed: Editor;
afterEach(() => {
  vi.restoreAllMocks();
  ed?.destroy();
  root.replaceChildren();
  localStorage.removeItem('obp.tpls.v1');
});

it('wzór dopisany po tabeli zachowuje wcześniejsze pola także w DOCX i ODT', async () => {
  ed = new Editor({ extensions: createExtensions(), content: '<table><tr><td><p>Stare [wpisz: nazwisko]</p></td></tr></table>' });
  ed.commands.selectAll();
  localStorage.setItem('obp.tpls.v1', JSON.stringify([{ name: 'Drugi', html: '<p>Nowe [wpisz: nazwisko]</p>', at: 1 }]));
  openTemplates(root, ed);
  root.querySelector<HTMLButtonElement>('[data-use]')!.click();
  const inputs = root.querySelectorAll<HTMLInputElement>('.fillfields input');
  expect(inputs).toHaveLength(1);
  inputs[0].value = 'Kowalski';
  root.querySelector<HTMLButtonElement>('.fillfields .primary')!.click();
  expect(ed.getText()).toContain('Stare [wpisz: nazwisko]');
  expect(ed.getText()).toContain('Nowe Kowalski');
  expect(nextField(ed)).toBe(1);
  for (const [save, open] of [[exportDocx, importDocx], [exportOdt, importOdt]] as const) {
    const back = await open(await save(ed.getJSON(), 'Wzór'));
    const other = new Editor({ extensions: createExtensions(), content: back.html });
    try {
      expect(findFields(other.state.doc)).toHaveLength(1);
      expect(other.getText()).toContain('Stare [wpisz: nazwisko]');
      expect(other.getText()).toContain('Nowe Kowalski');
    } finally { other.destroy(); }
  }
});

it('nie zgłasza sukcesu, kiedy brakuje miejsca na wzór', async () => {
  ed = new Editor({ extensions: createExtensions(), content: '<p>Wzór</p>' });
  vi.spyOn(Storage.prototype, 'setItem').mockImplementation(() => { throw new Error('quota'); });
  const result = saveAsTemplate(root, ed, 'Wzór');
  root.querySelector<HTMLButtonElement>('.primary')!.click();
  await result;
  expect(root.querySelector('.toast')?.textContent).toContain('Nie zapisano');
});
