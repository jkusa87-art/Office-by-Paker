// Śledzenie zmian: znaczniki wstawień i usunięć, tryb rejestrowania oraz akceptowanie/odrzucanie.
import { Extension, Mark, type Editor } from '@tiptap/core';
import { AllSelection, Plugin, PluginKey, TextSelection, type Selection, type Transaction } from '@tiptap/pm/state';
import { Fragment, Slice, type Node as PMNode, type MarkType } from '@tiptap/pm/model';

const attrs = () => ({ id: { default: '' }, author: { default: '' }, date: { default: '' } });
const parse = (tag: string) => [{ tag: `span[${tag}]`, getAttrs: (el: HTMLElement | string) => { const e = el as HTMLElement; return { id: e.getAttribute('data-id') ?? '', author: e.getAttribute('data-author') ?? '', date: e.getAttribute('data-date') ?? '' }; } }];

export const Insertion = Mark.create({
  name: 'insertion', inclusive: true, excludes: '',
  addAttributes: attrs, parseHTML: () => parse('data-ins'),
  renderHTML: ({ mark }) => ['span', { 'data-ins': '', 'data-id': mark.attrs.id, 'data-author': mark.attrs.author, 'data-date': mark.attrs.date, class: 'chg-ins', title: `Wstawił(a): ${mark.attrs.author || 'Autor'}` }, 0],
});
export const Deletion = Mark.create({
  name: 'deletion', inclusive: false, excludes: '',
  addAttributes: attrs, parseHTML: () => parse('data-del'),
  renderHTML: ({ mark }) => ['span', { 'data-del': '', 'data-id': mark.attrs.id, 'data-author': mark.attrs.author, 'data-date': mark.attrs.date, class: 'chg-del', title: `Usunął(ęła): ${mark.attrs.author || 'Autor'}` }, 0],
});

const key = new PluginKey('track');
const SKIP = 'track-skip';
const newId = () => 't' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);

export interface TrackStorage { enabled: boolean; author: string }

function markAt(doc: PMNode, pos: number, type: MarkType) {
  if (pos < 0 || pos > doc.content.size) return null;
  const $p = doc.resolve(pos);
  const n = $p.nodeAfter?.isText ? $p.nodeAfter : $p.nodeBefore?.isText ? $p.nodeBefore : null;
  return n?.marks.find((m) => m.type === type) ?? null;
}
const textBefore = (doc: PMNode, pos: number, type: MarkType) => { const n = doc.resolve(pos).nodeBefore; return n?.isText ? n.marks.find((m) => m.type === type) ?? null : null; };
const textAfter = (doc: PMNode, pos: number, type: MarkType) => { const n = doc.resolve(pos).nodeAfter; return n?.isText ? n.marks.find((m) => m.type === type) ?? null : null; };

/** Oznacza zakres jako usunięty (tekst wstawiony wcześniej w trybie śledzenia jest usuwany naprawdę). Zwraca liczbę realnie usuniętych znaków. */
function deleteTracked(tr: Transaction, from: number, to: number, st: TrackStorage): number {
  const { insertion, deletion } = tr.doc.type.schema.marks;
  const segs: { from: number; to: number; ins: boolean; del: boolean }[] = [];
  tr.doc.nodesBetween(from, to, (n, pos) => {
    if (!n.isText) return true;
    const a = Math.max(from, pos), b = Math.min(to, pos + n.nodeSize);
    if (b > a) segs.push({ from: a, to: b, ins: n.marks.some((m) => m.type === insertion), del: n.marks.some((m) => m.type === deletion) });
    return false;
  });
  const prev = textBefore(tr.doc, from, deletion) ?? textAfter(tr.doc, to, deletion);
  const id = prev?.attrs.id || newId(); const date = prev?.attrs.date || new Date().toISOString();
  let removed = 0;
  for (const s of segs.reverse()) {
    if (s.ins) { tr.delete(s.from, s.to); removed += s.to - s.from; }
    else if (!s.del) tr.addMark(s.from, s.to, deletion.create({ id, author: st.author, date }));
  }
  return removed;
}

const isTextRange = (s: Selection) => s instanceof TextSelection || s instanceof AllSelection;

/** Przed podmianą zaznaczenia: stary tekst zostaje jako usunięty, a kursor ląduje za nim. */
function retireSelection(tr: Transaction, st: TrackStorage) {
  const { from, to, empty } = tr.selection;
  if (empty || !isTextRange(tr.selection)) return;
  deleteTracked(tr, from, to, st);
  tr.setSelection(TextSelection.near(tr.doc.resolve(tr.mapping.map(to, -1)), -1));
}

/** Wstawiany fragment nie przenosi starych znaczników: usunięty tekst odpada, reszta liczy się jako nowa wstawka. */
function freshFragment(f: Fragment): Fragment {
  const out: PMNode[] = [];
  f.forEach((n) => {
    if (n.marks.some((m) => m.type.name === 'deletion')) return;
    const c = n.isText ? n : n.copy(freshFragment(n.content));
    out.push(c.mark(c.marks.filter((m) => m.type.name !== 'insertion')));
  });
  return Fragment.fromArray(out);
}

/** Dla wstawek spoza schowka tekstowego (np. obraz): zachowuje zaznaczony tekst jako usunięty. */
export function keepSelectionAsDeleted(editor: Editor) {
  const st = (editor.storage as unknown as { trackChanges: TrackStorage }).trackChanges;
  if (!st.enabled) return;
  const tr = editor.state.tr; retireSelection(tr, st);
  editor.view.dispatch(tr);
}

export const TrackChanges = Extension.create<object, TrackStorage>({
  name: 'trackChanges',
  addStorage() { return { enabled: false, author: 'Autor' }; },
  addProseMirrorPlugins() {
    const st = this.storage;
    return [new Plugin({
      key,
      appendTransaction(trs, _old, state) {
        if (!st.enabled) return null;
        const ranges: [number, number][] = [];
        for (const tr of trs) {
          if (!tr.docChanged || tr.getMeta(SKIP)) continue;
          tr.steps.forEach((step, i) => {
            const slice = (step as any).slice; if (!slice || !slice.size) return;
            tr.mapping.maps[i].forEach((_a: number, _b: number, ns: number, ne: number) => {
              const rest = tr.mapping.slice(i + 1);
              const f = rest.map(ns, -1), t = rest.map(ne, 1);
              if (t > f) ranges.push([f, t]);
            });
          });
        }
        if (!ranges.length) return null;
        const { insertion } = state.schema.marks; const t2 = state.tr; let any = false;
        for (const [f, t] of ranges) {
          const prev = textBefore(state.doc, f, insertion);
          const id = prev?.attrs.id || newId(); const date = prev?.attrs.date || new Date().toISOString();
          const attrsV = { id, author: st.author, date };
          state.doc.nodesBetween(f, t, (n, pos) => {
            if (!n.isInline) return true;
            if (n.marks.some((m) => m.type === insertion)) return false;
            t2.addMark(Math.max(f, pos), Math.min(t, pos + n.nodeSize), insertion.create(attrsV)); any = true; return false;
          });
        }
        if (!any) return null;
        t2.setMeta(SKIP, true); t2.setMeta('addToHistory', true);
        return t2;
      },
      props: {
        handleTextInput(view, from, to, text) {
          if (!st.enabled || from === to) return false;
          const tr = view.state.tr; const removed = deleteTracked(tr, from, to, st);
          const at = to - removed;
          tr.insertText(text, at);
          tr.setSelection(TextSelection.create(tr.doc, at + text.length));
          view.dispatch(tr); return true;
        },
        handlePaste(view, _ev, slice) {
          if (!st.enabled || !(isTextRange(view.state.selection))) return false;
          const tr = view.state.tr; retireSelection(tr, st);
          tr.replaceSelection(new Slice(freshFragment(slice.content), slice.openStart, slice.openEnd));
          view.dispatch(tr.scrollIntoView().setMeta('paste', true).setMeta('uiEvent', 'paste')); return true;
        },
        handleDOMEvents: {
          cut(view, ev) {
            const e = ev as ClipboardEvent; const sel = view.state.selection;
            if (!st.enabled || sel.empty || !isTextRange(sel) || !e.clipboardData) return false;
            const { dom, text } = view.serializeForClipboard(sel.content());
            e.clipboardData.clearData();
            e.clipboardData.setData('text/html', dom.innerHTML); e.clipboardData.setData('text/plain', text);
            e.preventDefault();
            const tr = view.state.tr; deleteTracked(tr, sel.from, sel.to, st);
            tr.setSelection(TextSelection.near(tr.doc.resolve(tr.mapping.map(sel.from, -1))));
            view.dispatch(tr.setMeta('uiEvent', 'cut')); return true;
          },
        },
        handleKeyDown(view, ev) {
          if (!st.enabled || (ev.key !== 'Backspace' && ev.key !== 'Delete') || ev.ctrlKey || ev.metaKey || ev.altKey) return false;
          const { from, to, empty, $from } = view.state.selection;
          let a = from, b = to;
          if (empty) {
            if (ev.key === 'Backspace') { if ($from.parentOffset === 0) return false; a = from - 1; }
            else { if ($from.parentOffset >= $from.parent.content.size) return false; b = from + 1; }
          }
          const tr = view.state.tr; const removed = deleteTracked(tr, a, b, st);
          const pos = ev.key === 'Backspace' || !empty ? a : b - removed;
          tr.setSelection(TextSelection.create(tr.doc, Math.max(0, Math.min(pos, tr.doc.content.size))));
          view.dispatch(tr); ev.preventDefault(); return true;
        },
      },
    })];
  },
});

export interface Change { id: string; kind: 'ins' | 'del'; author: string; date: string; text: string; ranges: [number, number][] }

export function listChanges(doc: PMNode): Change[] {
  const out = new Map<string, Change>();
  doc.descendants((n, pos) => {
    if (!n.isText) return true;
    for (const m of n.marks) {
      const kind = m.type.name === 'insertion' ? 'ins' : m.type.name === 'deletion' ? 'del' : null; if (!kind) continue;
      const k = kind + m.attrs.id;
      const c = out.get(k) ?? out.set(k, { id: m.attrs.id, kind, author: m.attrs.author, date: m.attrs.date, text: '', ranges: [] }).get(k)!;
      c.text += n.text; c.ranges.push([pos, pos + n.nodeSize]);
    }
    return false;
  });
  return [...out.values()];
}

/** Akceptuje lub odrzuca zmiany (ids = null: wszystkie). */
export function resolveChanges(editor: Editor, ids: string[] | null, accept: boolean) {
  const all = listChanges(editor.state.doc).filter((c) => !ids || ids.includes(c.kind + c.id));
  const tr = editor.state.tr; const { insertion, deletion } = editor.schema.marks;
  const items = all.flatMap((c) => c.ranges.map((r) => ({ r, c }))).sort((a, b) => b.r[0] - a.r[0]);
  for (const { r, c } of items) {
    const drop = (c.kind === 'ins') !== accept;
    if (drop) tr.delete(r[0], r[1]); else tr.removeMark(r[0], r[1], c.kind === 'ins' ? insertion : deletion);
  }
  tr.setMeta(SKIP, true);
  editor.view.dispatch(tr);
}
