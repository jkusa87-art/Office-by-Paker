import { expect, it, vi } from 'vitest';
import { Editor } from '@tiptap/core';
import { createExtensions } from '../src/writer/extensions';
import { appendTemplate, fillFieldsDialog } from '../src/writer/formfields';

it('does not modify read-only Writer documents when appending a template or applying a previously opened fill-fields dialog', () => {
  const root = document.createElement('div');
  document.body.appendChild(root);
  const ed = new Editor({extensions: createExtensions(), content: '<p>[wpisz: imię]</p>'});
  const toast = vi.fn();
  try {
    const original = ed.getJSON();
    fillFieldsDialog(root, ed, toast);
    const input = root.querySelector<HTMLInputElement>('input')!;
    expect(input).not.toBeNull();
    input.value = 'Jan';
    // Read-only mode can be entered while the dialog is still open.
    ed.setEditable(false);
    expect(appendTemplate(ed, '<p>Nowy szablon</p>')).toBeNull();
    const form = root.querySelector('form')!;
    form.dispatchEvent(new Event('submit', {bubbles:true,cancelable:true}));
    expect(ed.getJSON()).toEqual(original);
    expect(toast).toHaveBeenLastCalledWith(root, 'Dokument jest tylko do odczytu. Nie wstawiono pól.');
    // Preserve the draft field input and let the user retry once editing is enabled.
    expect(input.value).toBe('Jan');
    ed.setEditable(true);
    form.dispatchEvent(new Event('submit', {bubbles:true,cancelable:true}));
    expect(ed.state.doc.textContent).toBe('Jan');
  } finally { ed.destroy(); root.remove(); }
});

