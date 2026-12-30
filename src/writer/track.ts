// Śledzenie zmian: znaczniki wstawień i usunięć, tryb rejestrowania oraz akceptowanie/odrzucanie.
import { Extension, Mark, type Editor } from '@tiptap/core';
import { AllSelection, Plugin, PluginKey, TextSelection, type Selection, type Transaction } from '@tiptap/pm/state';
import { Fragment, Slice, type Node as PMNode, type MarkType } from '@tiptap/pm/model';
import { NodeSelection } from '@tiptap/pm/state';
import { CellSelection, TableMap, isInTable, selectedRect } from '@tiptap/pm/tables';
import { dropPoint } from '@tiptap/pm/transform';
import { isHistoryTransaction } from '@tiptap/pm/history';
import type { EditorView } from '@tiptap/pm/view';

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
type Stamp = { id: string; date: string };
function deleteTracked(tr: Transaction, from: number, to: number, st: TrackStorage, group?: Stamp): number {
  const { insertion, deletion } = tr.doc.type.schema.marks;
  const segs: { from: number; to: number; ins: boolean; del: boolean }[] = [];
  tr.doc.nodesBetween(from, to, (n, pos) => {
    if (!n.isInline) return true;
    const a = Math.max(from, pos), b = Math.min(to, pos + n.nodeSize);
    if (b > a) segs.push({ from: a, to: b, ins: n.marks.some((m) => m.type === insertion), del: n.marks.some((m) => m.type === deletion) });
    return false;
  });
  // A new deletion must never adopt the identity/date of a different
  // reviewer's adjacent deletion, even when both were made in one session.
  const prev = [textBefore(tr.doc, from, deletion), textAfter(tr.doc, to, deletion)]
    .find(m => m?.attrs.author === st.author && m.attrs.id);
  const id = group?.id ?? (prev?.attrs.id || newId()); const date = group?.date ?? (prev?.attrs.date || new Date().toISOString());
  let removed = 0;
  for (const s of segs.reverse()) {
    if (s.ins) { tr.delete(s.from, s.to); removed += s.to - s.from; }
    else if (!s.del) tr.addMark(s.from, s.to, deletion.create({ id, author: st.author, date }));
  }
  return removed;
}

// Segment only the contiguous text surrounding the caret; inline atoms
// are independent positions and may not become part of a grapheme.
const Segmenter = (Intl as unknown as { Segmenter?: new (locale?: string, opts?: {granularity:'grapheme'}) => {segment(text:string):{containing(index:number):{index:number;segment:string}|undefined}} }).Segmenter;
const graphemeSegmenter = Segmenter ? new Segmenter(undefined,{granularity:'grapheme'}) : null;
function graphemeRange(parent:PMNode, offset:number, backwards:boolean):[number,number] | null {
  const segmenter=graphemeSegmenter;
  if (!segmenter) return null;
  const target=offset-(backwards?1:0);
  let start=0, text='', result:[number,number]|null=null;
  const check=()=>{
    if(target>=start&&target<start+text.length) {
      const match=segmenter.segment(text).containing(target-start);
      if(match) result=[start+match.index,start+match.index+match.segment.length];
    }
    text='';
  };
  parent.forEach((n,pos)=>{
    if (n.isText) { if(!text) start=pos; text+=n.text; }
    else check();
  });
  check();
  return result;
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
  if (editor.isDestroyed || !editor.isEditable) return;
  const st = (editor.storage as unknown as { trackChanges: TrackStorage }).trackChanges;
  if (!st.enabled) return;
  const tr = editor.state.tr; retireSelection(tr, st);
  editor.view.dispatch(tr);
}

// ---------- zaznaczone komórki tabeli i przeciąganie
const PARA = (tr: Transaction) => tr.doc.type.schema.nodes.paragraph!;

/** Oznacza zawartość komórki jako usuniętą. */
const stamp = (): Stamp => ({ id: newId(), date: new Date().toISOString() });
function retireCell(tr: Transaction, cellPos: number, st: TrackStorage, group: Stamp) {
  const cell = tr.doc.nodeAt(cellPos)!;
  deleteTracked(tr, cellPos + 1, cellPos + cell.nodeSize - 1, st, group); // jedna operacja = jedna zmiana
}

/** Dopisuje treść na końcu komórki (pusty ostatni akapit zostaje wypełniony). */
function appendToCell(tr: Transaction, cellPos: number, content: Fragment) {
  const cell = tr.doc.nodeAt(cellPos)!;
  const end = cellPos + cell.nodeSize - 1;
  const blocks = content.firstChild?.isInline ? Fragment.from(PARA(tr).create(null, content)) : content;
  if (!blocks.size) return;
  const last = cell.lastChild!;
  if (last.isTextblock && !last.content.size) tr.replaceWith(end - last.nodeSize, end, blocks);
  else if (last.isTextblock && blocks.childCount === 1 && blocks.firstChild!.isTextblock) tr.insert(end - 1, blocks.firstChild!.content);
  else tr.insert(end, blocks);
}

/** Pozycje komórek zaznaczenia w kolejności dokumentu. */
const cellPositions = (sel: CellSelection) => { const out: number[] = []; sel.forEachCell((_n, pos) => out.push(pos)); return out.sort((a, b) => a - b); };

/** Usuwa (śledzone) zawartość zaznaczonych komórek; `put` trafia do pierwszej z nich. Tabela zostaje. */
function retireCells(tr: Transaction, st: TrackStorage, put?: Fragment) {
  const sel = tr.selection as CellSelection;
  const cells = cellPositions(sel);
  const group = stamp();
  for (const pos of [...cells].reverse()) retireCell(tr, pos, st, group);
  const first = tr.mapping.map(cells[0]!, -1);
  if (put?.size) appendToCell(tr, first, put);
  const cell = tr.doc.nodeAt(first)!;
  tr.setSelection(TextSelection.near(tr.doc.resolve(first + cell.nodeSize - 1), -1));
}

/** Wiersze komórek ze schowka (null, gdy wklejana treść to nie komórki). */
function sliceRows(slice: Slice): PMNode[][] | null {
  let f = slice.content;
  while (f.childCount === 1 && f.firstChild!.type.spec.tableRole === 'table') f = f.firstChild!.content;
  const role = f.firstChild?.type.spec.tableRole;
  const cellsOf = (n: PMNode) => { const out: PMNode[] = []; n.forEach((c) => out.push(c)); return out; };
  if (role === 'row') { const rows: PMNode[][] = []; f.forEach((r) => rows.push(cellsOf(r))); return rows; }
  if (role === 'cell' || role === 'header_cell') { const row: PMNode[] = []; f.forEach((c) => row.push(c)); return [row]; }
  return null;
}

/** Wkleja komórki na komórki: stara treść zostaje jako usunięta, nowa jako wstawiona. Tabela nie rośnie. */
function pasteCells(view: EditorView, rows: PMNode[][], st: TrackStorage): boolean {
  const state = view.state;
  const r = selectedRect(state);
  const sel = state.selection instanceof CellSelection;
  const bottom = sel ? r.bottom : Math.min(r.map.height, r.top + rows.length);
  const right = sel ? r.right : Math.min(r.map.width, r.left + Math.max(...rows.map((x) => x.length)));
  const targets: { pos: number; content: Fragment }[] = [];
  const seen = new Set<number>();
  for (let y = r.top; y < bottom; y++) {
    const src = rows[(y - r.top) % rows.length]!;
    for (let x = r.left; x < right; x++) {
      const rel = (r.map as TableMap).map[y * r.map.width + x]!;
      if (seen.has(rel) || !src.length) continue;
      seen.add(rel);
      targets.push({ pos: r.tableStart + rel, content: freshFragment(src[(x - r.left) % src.length]!.content) });
    }
  }
  const tr = state.tr;
  const group = stamp();
  for (const t of targets.sort((a, b) => b.pos - a.pos)) {
    retireCell(tr, t.pos, st, group);
    // The first paragraph can be empty even when later paragraphs contain
    // an image or another non-text inline atom. Only skip a truly empty cell.
    if (t.content.size && !(t.content.childCount===1 && t.content.firstChild?.isTextblock && !t.content.firstChild.content.size))
      appendToCell(tr, t.pos, t.content);
  }
  view.dispatch(tr.scrollIntoView().setMeta('paste', true));
  return true;
}

/** Przeniesienie przeciągnięciem: w starym miejscu zostaje tekst usunięty, w nowym pojawia się wstawiony. */
function dropMoved(view: EditorView, ev: DragEvent, slice: Slice, st: TrackStorage): boolean {
  const dragged = (view as unknown as { dragging?: { node?: NodeSelection } }).dragging?.node;
  const src = dragged ?? view.state.selection;
  const cells = src instanceof CellSelection;
  if (!cells && !isTextRange(src) && !(src instanceof NodeSelection && src.node.isInline)) return false;
  const at = view.posAtCoords({ left: ev.clientX, top: ev.clientY });
  if (!at) return false;
  ev.preventDefault();
  if (!cells && at.pos >= src.from && at.pos <= src.to) return true; // upuszczone na siebie
  const fresh = new Slice(freshFragment(slice.content), slice.openStart, slice.openEnd);
  const target = dropPoint(view.state.doc, at.pos, fresh) ?? at.pos;
  const tr = view.state.tr;
  if (cells) { const group = stamp(); for (const pos of cellPositions(src as CellSelection).reverse()) retireCell(tr, pos, st, group); }
  else deleteTracked(tr, src.from, src.to, st);
  const pos = tr.mapping.map(target);
  const before = tr.doc.content.size;
  tr.replaceRange(pos, pos, fresh);
  const end = pos + tr.doc.content.size - before;
  tr.setSelection(TextSelection.between(tr.doc.resolve(Math.min(pos, tr.doc.content.size)), tr.doc.resolve(Math.max(0, Math.min(end, tr.doc.content.size)))));
  view.focus();
  view.dispatch(tr.setMeta('uiEvent', 'drop'));
  return true;
}

export const TrackChanges = Extension.create<object, TrackStorage>({
  name: 'trackChanges',
  priority: 1000, // przed obsługą klawiszy i schowka z tabel
  addStorage() { return { enabled: false, author: 'Autor' }; },
  addProseMirrorPlugins() {
    const st = this.storage;
    return [new Plugin({
      key,
      appendTransaction(trs, _old, state) {
        if (!st.enabled) return null;
        const ranges: [number, number][] = [];
        for (const tr of trs) {
          if (!tr.docChanged || tr.getMeta(SKIP) || isHistoryTransaction(tr)) continue;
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
          const neighbor = textBefore(state.doc, f, insertion);
          const prev = neighbor?.attrs.author === st.author ? neighbor : null;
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
          if (!st.enabled) return false;
          if (view.state.selection instanceof CellSelection) {
            const tr = view.state.tr; retireCells(tr, st, Fragment.from(view.state.schema.text(text)));
            view.dispatch(tr); return true;
          }
          if (from === to) {
            const ins = view.state.schema.marks.insertion;
            const marks = view.state.storedMarks ?? view.state.doc.resolve(from).marks();
            if (!marks.some(m => m.type === ins && m.attrs.author !== st.author)) return false;
            // ProseMirror normally inherits the inclusive insertion mark at a
            // caret. Explicitly start a new reviewer's insertion instead.
            const tr = view.state.tr.setStoredMarks(marks.filter(m => m.type !== ins || m.attrs.author === st.author));
            tr.insertText(text, from, to);
            view.dispatch(tr); return true;
          }
          const tr = view.state.tr; const removed = deleteTracked(tr, from, to, st);
          const at = to - removed;
          tr.insertText(text, at);
          tr.setSelection(TextSelection.create(tr.doc, at + text.length));
          view.dispatch(tr); return true;
        },
        handleDrop(view, ev, slice, moved) {
          return st.enabled && moved ? dropMoved(view, ev as DragEvent, slice, st) : false;
        },
        handlePaste(view, _ev, slice) {
          if (!st.enabled) return false;
          if (isInTable(view.state)) {
            const rows = sliceRows(slice);
            if (rows?.length) return pasteCells(view, rows, st);
          }
          if (view.state.selection instanceof CellSelection) {
            const tr = view.state.tr; retireCells(tr, st, freshFragment(slice.content));
            view.dispatch(tr.scrollIntoView().setMeta('paste', true)); return true;
          }
          if (!isTextRange(view.state.selection)) return false;
          const tr = view.state.tr; retireSelection(tr, st);
          tr.replaceSelection(new Slice(freshFragment(slice.content), slice.openStart, slice.openEnd));
          view.dispatch(tr.scrollIntoView().setMeta('paste', true).setMeta('uiEvent', 'paste')); return true;
        },
        handleDOMEvents: {
          cut(view, ev) {
            const e = ev as ClipboardEvent; const sel = view.state.selection;
            if (!st.enabled || sel.empty || !(isTextRange(sel) || sel instanceof CellSelection) || !e.clipboardData) return false;
            // If clipboard publication fails, suppress the browser's native
            // cut as well. Never retire or delete the original selection.
            e.preventDefault();
            try {
              const { dom, text } = view.serializeForClipboard(sel.content());
              e.clipboardData.clearData();
              e.clipboardData.setData('text/html', dom.innerHTML); e.clipboardData.setData('text/plain', text);
            } catch { return true; }
            const tr = view.state.tr;
            if (sel instanceof CellSelection) retireCells(tr, st);
            else { deleteTracked(tr, sel.from, sel.to, st); tr.setSelection(TextSelection.near(tr.doc.resolve(tr.mapping.map(sel.from, -1)))); }
            view.dispatch(tr.setMeta('uiEvent', 'cut')); return true;
          },
        },
        handleKeyDown(view, ev) {
          if (!st.enabled || (ev.key !== 'Backspace' && ev.key !== 'Delete') || ev.ctrlKey || ev.metaKey || ev.altKey) return false;
          if (view.state.selection instanceof CellSelection) {
            const tr = view.state.tr; retireCells(tr, st);
            view.dispatch(tr); ev.preventDefault(); return true;
          }
          const { from, to, empty, $from } = view.state.selection;
          let a = from, b = to;
          if (empty) {
            // Prefer a complete user-visible grapheme (accents, flags,
            // emoji ZWJ sequences) across formatting runs. Older webviews
            // without Intl.Segmenter retain the existing surrogate safety.
            const cluster=graphemeRange($from.parent,$from.parentOffset,ev.key==='Backspace');
            if(cluster) {
              a=$from.start()+cluster[0]; b=$from.start()+cluster[1];
            } else if (ev.key === 'Backspace') {
              if ($from.parentOffset === 0) return false;
              const text=$from.nodeBefore?.text ?? '';
              const n=text.length;
              const pair=n>=2 && text.charCodeAt(n-2)>=0xd800 && text.charCodeAt(n-2)<=0xdbff &&
                text.charCodeAt(n-1)>=0xdc00 && text.charCodeAt(n-1)<=0xdfff;
              a=from-(pair?2:1);
            } else {
              if ($from.parentOffset >= $from.parent.content.size) return false;
              b=from+(($from.nodeAfter?.text?.codePointAt(0)??0)>0xffff?2:1);
            }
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
    if (!n.isInline) return true;
    for (const m of n.marks) {
      const kind = m.type.name === 'insertion' ? 'ins' : m.type.name === 'deletion' ? 'del' : null; if (!kind) continue;
      const k = kind + m.attrs.id;
      const c = out.get(k) ?? out.set(k, { id: m.attrs.id, kind, author: m.attrs.author, date: m.attrs.date, text: '', ranges: [] }).get(k)!;
      c.text += n.isText ? n.text : n.type.name === 'hardBreak' ? '\n' : n.type.name === 'image' ? '[obraz]' : n.type.name === 'footnote' ? '[przypis]' : n.textContent || n.type.spec.leafText?.(n) || ''; c.ranges.push([pos, pos + n.nodeSize]);
    }
    return false;
  });
  return [...out.values()];
}

/** Akceptuje lub odrzuca zmiany (ids = null: wszystkie). */
export function resolveChanges(editor: Editor, ids: string[] | null, accept: boolean) {
  if (editor.isDestroyed || !editor.isEditable) return;
  const all = listChanges(editor.state.doc).filter((c) => !ids || ids.includes(c.kind + c.id));
  const tr = editor.state.tr; const { insertion, deletion } = editor.schema.marks;
  const items = all.flatMap((c) => c.ranges.map((r) => ({ r, c }))).sort((a, b) => b.r[0] - a.r[0]);
  for (const { r, c } of items) {
    const drop = (c.kind === 'ins') !== accept;
    // Imported or overlapping revisions may share some or all of a range.
    // Once a prior revision has deleted it, never apply stale coordinates to
    // adjacent text or adjacent revisions that were not selected.
    const from = tr.mapping.map(r[0],1), to = tr.mapping.map(r[1],-1);
    if(to<=from)continue;
    if (drop) tr.delete(from,to);
    else {
      const type = c.kind === 'ins' ? insertion : deletion;
      // Removing by type would erase every concurrent revision mark on that
      // text, even when the user selected just one of the revisions.
      const marks = new Map<string, ReturnType<MarkType['create']>>();
      tr.doc.nodesBetween(from,to,n=>{
        for(const m of n.marks) if(m.type===type && m.attrs.id===c.id)
          marks.set(JSON.stringify(m.attrs),m);
      });
      for(const m of marks.values()) tr.removeMark(from,to,m);
    }
  }
  tr.setMeta(SKIP, true);
  editor.view.dispatch(tr);
}
