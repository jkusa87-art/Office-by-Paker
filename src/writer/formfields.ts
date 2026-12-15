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

/** Okno „Wypełnij pola”: lista wszystkich pól z miejscem na wpisanie; zatwierdzenie podmienia je w dokumencie. */
export function fillFieldsDialog(root: HTMLElement, editor: Editor, toast: (r: HTMLElement, t: string) => void) {
  const hits = findFields(editor.state.doc);
  if (!hits.length) { toast(root, 'Brak pól do uzupełnienia.'); return; }
  const doc = editor.state.doc;
  const bg = document.createElement('div'); bg.className = 'modal-bg';
  const esc = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const rows = hits.map((h, i) => {
    const label = doc.textBetween(h.from, h.to).replace(/^\[wpisz:?\s*/i, '').replace(/\]$/, '') || 'wartość';
    const ctx = doc.textBetween(Math.max(0, h.from - 28), h.from, ' ', ' ').trim();
    return `<label>${esc(label)}<small>${ctx ? '…' + esc(ctx) : ''}</small><input data-i="${i}" placeholder="${esc(label)}"></label>`;
  }).join('');
  bg.innerHTML = `<form class="modal wide fillfields"><h3>Wypełnij pola (${hits.length})</h3><div class="ff-list">${rows}</div><p class="wiz-note">Pole zostawione puste pozostanie w dokumencie do późniejszego uzupełnienia.</p><div class="row"><button type="button" class="btn" data-x="cancel">Anuluj</button><span class="spacer"></span><button class="btn primary">Wstaw do dokumentu</button></div></form>`;
  root.appendChild(bg);
  const close = () => { bg.remove(); editor.commands.focus(); };
  bg.querySelector('[data-x=cancel]')!.addEventListener('click', close);
  bg.querySelector('form')!.addEventListener('submit', (e) => {
    e.preventDefault();
    const vals = [...bg.querySelectorAll<HTMLInputElement>('input')].map((x) => x.value.trim());
    let tr = editor.state.tr;
    for (let i = hits.length - 1; i >= 0; i--) if (vals[i]) tr = tr.insertText(vals[i], hits[i].from, hits[i].to);
    editor.view.dispatch(tr); close();
    toast(root, 'Pola wstawione.');
  });
  bg.querySelector<HTMLInputElement>('input')!.focus();
}
