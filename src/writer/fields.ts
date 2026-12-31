// Pola dokumentu: automatyczny numer podpisu (SEQ), zakładki i odsyłacze (REF).
// Numery i teksty odsyłaczy są trzymane w atrybutach i odświeżane po każdej zmianie.
import { Extension, Mark, Node, type Editor } from '@tiptap/core';
import { Plugin, PluginKey, TextSelection, EditorState, type Transaction } from '@tiptap/pm/state';
import type { Node as PMNode } from '@tiptap/pm/model';
import { eqPlain } from './equation';

export const CAPTION_LABELS = ['Rysunek', 'Tabela', 'Ilustracja'];
export const MISSING = 'Błąd: brak zakładki';

export const SeqField = Node.create({
  name: 'seqField', group: 'inline', inline: true, atom: true, selectable: true,
  addAttributes() { return { label: { default: 'Rysunek', rendered: false }, n: { default: 1, rendered: false } }; },
  parseHTML() { return [{ tag: 'span[data-seq]', getAttrs: (el) => ({ label: (el as HTMLElement).getAttribute('data-seq'), n: Number((el as HTMLElement).textContent) || 1 }) }]; },
  renderHTML({ node }) { return ['span', { 'data-seq': node.attrs.label, class: 'seq' }, String(node.attrs.n)]; },
  renderText({ node }) { return String(node.attrs.n); },
});

export const XRef = Node.create({
  name: 'xref', group: 'inline', inline: true, atom: true, selectable: true,
  addAttributes() { return { target: { default: '', rendered: false }, text: { default: '', rendered: false } }; },
  parseHTML() { return [{ tag: 'span[data-xref]', getAttrs: (el) => ({ target: (el as HTMLElement).getAttribute('data-xref'), text: (el as HTMLElement).textContent ?? '' }) }]; },
  renderHTML({ node }) { return ['span', { 'data-xref': node.attrs.target, class: 'xref', title: 'Odsyłacz (Ctrl+klik: przejdź)' }, node.attrs.text || MISSING]; },
  renderText({ node }) { return node.attrs.text || MISSING; },
});

export const Bookmark = Mark.create({
  name: 'bookmark', inclusive: false, excludes: '',
  addAttributes() { return { name: { default: '', rendered: false } }; },
  parseHTML() { return [{ tag: 'span[data-bm]', getAttrs: (el) => ({ name: (el as HTMLElement).getAttribute('data-bm') }) }]; },
  renderHTML({ mark }) { return ['span', { 'data-bm': mark.attrs.name, class: 'bm' }, 0]; },
});

const leaf = (n: PMNode) => (n.type.name === 'seqField' ? String(n.attrs.n) : n.type.name === 'xref' ? n.attrs.text : n.type.name === 'hardBreak' ? ' ' : n.type.name === 'mergeField' ? `«${n.attrs.name ?? ''}»` : n.type.name === 'equation' ? eqPlain(String(n.attrs.src ?? '')) : '');
/** Bieżący tekst nagłówka/podpisu do żywych indeksów i wydruku. */
export const fullText = (n: PMNode): string => {
  if (!n.isTextblock) return n.textBetween(0, n.content.size, ' ', leaf);
  let text = '';
  n.forEach(c => {
    if (!c.marks.some(m => m.type.name === 'deletion')) text += c.isText ? c.text ?? '' : leaf(c) ?? '';
  });
  return text;
};

const deleted = (n: PMNode) => n.marks.some((m) => m.type.name === 'deletion');

export interface BookmarkInfo { name: string; from: number; to: number; text: string }
export function listBookmarks(doc: PMNode): BookmarkInfo[] {
  const out = new Map<string, BookmarkInfo>();
  doc.descendants((n, pos) => {
    if (!n.isInline) return true;
    for (const m of n.marks) {
      if (m.type.name !== 'bookmark') continue;
      const t = deleted(n) ? '' : n.isText ? n.text! : leaf(n);
      const b = out.get(m.attrs.name);
      if (!b) out.set(m.attrs.name, { name: m.attrs.name, from: pos, to: pos + n.nodeSize, text: t });
      else { if (pos > b.to) b.text += ' '; b.text += t; b.to = pos + n.nodeSize; }
    }
    return false;
  });
  return [...out.values()];
}

// Resolve the graph of references from source text, not from stale cached xref
// display values. This makes refresh idempotent even for self-referential bookmarks.
export const CYCLIC_REF = 'Błąd: cykliczny odsyłacz';
export const COMPLEX_REF = 'Błąd: zbyt złożony odsyłacz';
type RefPart = string | {target:string};
type RefValue = {text:string; height:number; error?:true; depthLimited?:true};
function bookmarkValues(doc: PMNode) {
  const sources = new Map<string,{to:number; parts:RefPart[]}>();
  doc.descendants((n,pos)=>{
    if (!n.isInline) return true;
    for (const mark of n.marks) {
      if (mark.type.name !== 'bookmark') continue;
      const name = String(mark.attrs.name ?? '');
      let source = sources.get(name);
      if (!source) sources.set(name,source={to:pos,parts:[]});
      if (pos > source.to) source.parts.push(' ');
      source.to = pos+n.nodeSize;
      source.parts.push(deleted(n) ? '' : n.isText ? n.text! :
        n.type.name === 'xref' ? {target:String(n.attrs.target ?? '')} : leaf(n) || '');
    }
    return false;
  });
  const memo = new Map<string,RefValue>(), active = new Set<string>();
  const error = (text:string,depthLimited=false):RefValue=>({text,error:true,height:0,...(depthLimited?{depthLimited:true as const}:{})});
  const resolve = (name:string):RefValue => {
    if(active.has(name)) return error(CYCLIC_REF);
    if(active.size>=64) return error(COMPLEX_REF,true);
    const cached=memo.get(name);
    // A cached shallow resolution is only usable if its complete dependency
    // chain fits within the remaining depth budget of this caller.
    if(cached) return active.size+cached.height<=64?cached:error(COMPLEX_REF,true);
    const source=sources.get(name);
    if(!source) return {text:MISSING,height:1};
    active.add(name);
    let result:RefValue={text:'',height:1};
    try {
      for(const part of source.parts){
        const value:RefValue=typeof part==='string'?{text:part,height:0}:resolve(part.target);
        if(value.error){result=value;break;}
        if(result.text.length+value.text.length>1000000){result=error(COMPLEX_REF);break;}
        result.text+=value.text;
        result.height=Math.max(result.height,value.height+1);
      }
    } finally {active.delete(name);}
    // Do not poison a short, valid later reference with a temporary error
    // caused only by a different caller's depth. Intrinsic errors are stable.
    if(!result.depthLimited)memo.set(name,result);
    return result;
  };
  return (name:string)=>resolve(name).text;
}

/** Numeruje podpisy i odświeża odsyłacze. Zwraca null, gdy nic się nie zmieniło. */
function refresh(state: EditorState): Transaction | null {
  const tr = state.tr;
  const count = new Map<string, number>();
  let fields = false;
  state.doc.descendants((n, pos) => {
    if (n.type.name === 'xref') fields = true;
    if (n.type.name !== 'seqField' || deleted(n)) return true;
    fields = true;
    const v = (count.get(n.attrs.label) ?? 0) + 1;
    count.set(n.attrs.label, v);
    if (v !== n.attrs.n) tr.setNodeMarkup(pos, undefined, { ...n.attrs, n: v }, n.marks);
    return false;
  });
  if (!fields) return null;
  const resolveBookmark = bookmarkValues(tr.doc);
  tr.doc.descendants((n, pos) => {
    if (n.type.name !== 'xref') return true;
    const text = resolveBookmark(String(n.attrs.target ?? ''));
    if (text !== n.attrs.text) tr.setNodeMarkup(pos, undefined, { ...n.attrs, text }, n.marks);
    return false;
  });
  // 'track-skip': automatyczne przeliczenie nie jest śledzoną zmianą
  return tr.docChanged ? tr.setMeta('track-skip', true).setMeta('addToHistory', false) : null;
}

/** Recalculate cached fields on an isolated generated document, before export. */
export function refreshDocumentFields(doc:PMNode):PMNode {
  const state=EditorState.create({doc});
  return refresh(state)?.doc??doc;
}

export const Fields = Extension.create({
  name: 'fields',
  onCreate() { if (this.editor.isDestroyed) return; const tr = refresh(this.editor.state); if (tr) this.editor.view.dispatch(tr); },
  addProseMirrorPlugins() {
    return [new Plugin({
      key: new PluginKey('fields'),
      appendTransaction: (trs, _old, state) => (trs.some((t) => t.docChanged) ? refresh(state) : null),
      props: {
        handleClickOn: (view, _pos, node, _nodePos, ev) => {
          if (node.type.name !== 'xref' || !(ev.ctrlKey || ev.metaKey)) return false;
          const b = listBookmarks(view.state.doc).find((x) => x.name === node.attrs.target);
          if (b) view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, b.from, b.to)).scrollIntoView());
          return true;
        },
      },
    })];
  },
});

/** Nazwa zakładki zgodna z Wordem: litery, cyfry i _, zaczyna się od litery, do 40 znaków. */
export const bookmarkName = (s: string): string => {
  const cleaned=s.normalize('NFC').trim().replace(/\s+/g, '_').replace(/[^\p{L}\p{N}_]/gu, '').replace(/^[\p{N}_]+/u, '');
  // Word's 40 UTF-16-unit limit must not split an astral Unicode letter.
  return cleaned.slice(0,40).replace(/[\uD800-\uDBFF]$/,'');
};

export function addBookmark(editor: Editor, name: string, from: number, to: number): boolean {
  if(editor.isDestroyed||!editor.isEditable||!name||!Number.isInteger(from)||!Number.isInteger(to)||
     from<0||from>=to||to>editor.state.doc.content.size)return false;
  const type = editor.schema.marks.bookmark!;
  const tr = editor.state.tr;
  const old = listBookmarks(tr.doc).find((b) => b.name === name);
  if (old) tr.removeMark(old.from, old.to, type.create({ name }));
  tr.addMark(from, to, type.create({ name }));
  // A range can be valid structurally but allow no bookmark mark (e.g. code).
  // Do not dispatch the removal of the old bookmark in that situation.
  if(!listBookmarks(tr.doc).some(b=>b.name===name))return false;
  if(tr.docChanged)editor.view.dispatch(tr);
  return true;
}
export function removeBookmark(editor: Editor, name: string) {
  if(editor.isDestroyed||!editor.isEditable)return;
  const b = listBookmarks(editor.state.doc).find((x) => x.name === name);
  if (b) editor.view.dispatch(editor.state.tr.removeMark(b.from, b.to, editor.schema.marks.bookmark!.create({ name })));
}

export interface RefTarget { kind: 'bookmark' | 'heading' | 'caption'; title: string; name?: string; from: number; to: number }
/** Wszystko, do czego można wstawić odsyłacz: zakładki, nagłówki i podpisy. */
export function refTargets(doc: PMNode): RefTarget[] {
  const out: RefTarget[] = listBookmarks(doc).filter((b) => !b.name.startsWith('_')).map((b) => ({ kind: 'bookmark' as const, title: `${b.name}: ${b.text}`, name: b.name, from: b.from, to: b.to }));
  doc.descendants((n, pos) => {
    if (!n.isTextblock) return true;
    if (!n.content.size) return false;
    const start = pos + 1, end = pos + n.nodeSize - 1;
    // Reference targets describe the current text, not removed revisions.
    // Keep original positions so an inserted bookmark preserves the revision history.
    let title='', numbered='', numEnd=0;
    n.forEach((c,off)=>{
      if(deleted(c))return;
      title+=c.isText?c.text??'':leaf(c)??'';
      if(!numEnd&&c.type.name==='seqField'){numEnd=start+off+c.nodeSize;numbered=title;}
    });
    if (n.type.name === 'heading' && title.trim()) out.push({ kind: 'heading', title, from: start, to: end });
    if (numEnd) {
      out.push({ kind: 'caption', title: numbered, from: start, to: numEnd });
      if (title.trim() !== numbered.trim()) out.push({ kind: 'caption', title, from: start, to: end });
    }
    return false;
  });
  return out;
}

/** Wstawia odsyłacz; dla nagłówka i podpisu zakłada w razie potrzeby ukrytą zakładkę. */
export function insertRef(editor: Editor, t: RefTarget) {
  if(editor.isDestroyed||!editor.isEditable)return;
  const bookmarks=listBookmarks(editor.state.doc);
  // A dialog can outlive its target. Never insert a dangling reference to a
  // deleted bookmark, or mark an invalid/mark-disallowing range.
  if(t.name&&!bookmarks.some(b=>b.name===t.name))return;
  if(!t.name&&(!Number.isInteger(t.from)||!Number.isInteger(t.to)||t.from<0||
     t.from>=t.to||t.to>editor.state.doc.content.size))return;
  // A stale unnamed heading/caption may still have valid numeric offsets
  // after editing; confirm the exact current target before adding a bookmark.
  if(!t.name && !refTargets(editor.state.doc).some(x=>x.kind===t.kind && x.from===t.from && x.to===t.to && x.title===t.title))return;
  let name = t.name ?? bookmarks.find((b) => b.from === t.from && b.to === t.to)?.name;
  const at = editor.state.selection.to;
  const create = !name;
  if (!name){
    const used=new Set(bookmarks.map(b=>b.name));
    const stem='_Ref'+Date.now().toString(36)+Math.floor(Math.random()*1e4).toString(36);
    name=stem;
    // Hidden destinations must stay unique even when time/random repeat;
    // otherwise the new mark silently extends an older bookmark.
    for(let i=1;used.has(name);i++)name=stem+'_'+i.toString(36);
  }
  const target=name;
  if(create){
    const type=editor.schema.marks.bookmark;
    if(!type)return;
    const trial=editor.state.tr.addMark(t.from,t.to,type.create({name:target}));
    if(!listBookmarks(trial.doc).some(b=>b.name===target))return;
  }
  const content={ type:'xref', attrs:{target} };
  if(!editor.can().insertContentAt(at,content))return;
  // The implicit bookmark and reference are one edit, even if far apart.
  editor.chain().focus().command(({tr,state,dispatch})=>{
    if(create&&dispatch)tr.addMark(t.from,t.to,state.schema.marks.bookmark.create({name:target}));
    return true;
  }).insertContentAt(at,content).run();
}

/** Podpis pod bieżącym blokiem (dla tabeli – nad nią, jak w Wordzie). */
export function insertCaption(editor: Editor, label: string) {
  if(editor.isDestroyed||!editor.isEditable)return;
  const { $from, $to } = editor.state.selection;
  const above = label === 'Tabela' && editor.isActive('table');
  // A table inside a quote or a list still needs its own caption, not
  // a paragraph before the whole enclosing quote/list.
  let tableDepth=0;
  if(above)for(let depth=$from.depth;depth>0;depth--)
    if($from.node(depth).type.name==='table'){tableDepth=depth;break;}
  // Keep a figure caption next to its paragraph inside a cell, quote or list
  // item when that container accepts paragraphs. Fall back to an outer
  // block only when the nearer parent cannot hold another paragraph.
  let pos = $to.pos;
  if(above && tableDepth) pos=$from.before(tableDepth);
  else for(let depth=$to.depth;depth>0;depth--){
    const parent=$to.node(depth-1),index=$to.indexAfter(depth-1);
    if(parent.canReplaceWith(index,index,editor.schema.nodes.paragraph)){
      pos=$to.after(depth);break;
    }
  }
  const marks = [{ type: 'italic' }];
  editor.chain().focus().insertContentAt(pos, { type: 'paragraph', attrs: { textAlign: 'center' }, content: [
    { type: 'text', text: `${label} `, marks }, { type: 'seqField', attrs: { label }, marks }, { type: 'text', text: ': ', marks },
  ] }).run();
  // kursor na końcu nowego podpisu
  const node = editor.state.doc.nodeAt(pos);
  if (node) editor.commands.setTextSelection(pos + node.nodeSize - 1);
}

