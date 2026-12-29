import { expect, it } from 'vitest';
import { Editor } from '@tiptap/core';
import { createExtensions } from '../src/writer/extensions';
import { mountOutline } from '../src/writer/everyday';

it('includes field-only headings, inline caption numbers, cross-references and hard breaks in the Writer outline', () => {
  const root = document.createElement('div');
  document.body.appendChild(root);
  const editor = new Editor({extensions: createExtensions(), content:
    '<p><span data-bm="Source">Źródło</span></p>' +
    '<h1><span data-seq="Rysunek">1</span></h1>' +
    '<h2>Rozdział<br><span data-xref="Source">Źródło</span></h2>' +
    '<h3>Tekst</h3>'});
  try {
    mountOutline(editor, root, () => {}).set(true);
    const buttons = Array.from(root.querySelectorAll<HTMLButtonElement>('.outline button[data-pos]'));
    expect(buttons.map(b=>b.textContent)).toEqual(['1','Rozdział Źródło','Tekst']);
    expect(editor.state.doc.resolve(Number(buttons[0].dataset.pos)).parent.type.name).toBe('heading');
  } finally { editor.destroy(); root.remove(); }
});

