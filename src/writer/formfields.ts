// Pola do uzupełnienia w dokumencie: tekst w nawiasach kwadratowych zaczynający się od „wpisz”, np. [wpisz: imię i nazwisko].
import { Extension, type Editor } from '@tiptap/core';
import { Plugin, PluginKey, TextSelection } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import type { Node as PMNode } from '@tiptap/pm/model';

export const FIELD_RE = /\[wpisz[^\]\n]{0,80}\]/gi;
interface Hit { from: number; to: number }

export function findFields(doc: PMNode): Hit[] {
  const hits: Hit[] = [];
  doc.descendants((node, pos) => {
    if (!node.isText || !node.text) return true;
    FIELD_RE.lastIndex = 0;
    for (let m = FIELD_RE.exec(node.text); m; m = FIELD_RE.exec(node.text)) hits.push({ from: pos + m.index, to: pos + m.index + m[0].length });
    return false;
  });
  return hits;
}

const pk = new PluginKey('formfields');
export const FormFields = Extension.create({
  name: 'formFields',
  addProseMirrorPlugins() {
    return [new Plugin({
      key: pk,
      props: { decorations: (st) => DecorationSet.create(st.doc, findFields(st.doc).map((h) => Decoration.inline(h.from, h.to, { class: 'form-field' }))) },
    })];
  },
  addKeyboardShortcuts() { return { F4: () => { nextField(this.editor); return true; } }; },
});

/** Zaznacza następne pole za kursorem (po ostatnim wraca do pierwszego). Zwraca liczbę pól w dokumencie. */
export function nextField(editor: Editor): number {
  const hits = findFields(editor.state.doc);
  if (!hits.length) return 0;
  const pos = editor.state.selection.to;
  const h = hits.find((x) => x.from >= pos) ?? hits[0];
  editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, h.from, h.to)).scrollIntoView());
  editor.view.focus();
  return hits.length;
}
