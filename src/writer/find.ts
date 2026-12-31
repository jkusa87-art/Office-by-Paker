import { Extension, type Editor } from '@tiptap/core';
import { Plugin, PluginKey, TextSelection, type Transaction } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import type { Node as PMNode } from '@tiptap/pm/model';
import { FindAdapter, FindOpts, makeRegex, FindReplacementLimitError } from '../findbar';

interface Hit { from: number; to: number; match?: RegExpExecArray }
const MAX_REPLACEMENT_TEXT=8000000,MAX_REPLACEMENTS=100000,MAX_REPLACEMENT_BREAKS=100000;
// Limit the number of structural nodes as well as text bytes before dispatch.
function countBreaks(text:string,limit=MAX_REPLACEMENT_BREAKS):number {
  let count=0;
  for(let i=0;i<text.length;i++){
    const c=text.charCodeAt(i);
    if(c!==10&&c!==13)continue;
    if(c===13&&text.charCodeAt(i+1)===10)i++;
    if(++count>limit)throw new FindReplacementLimitError();
  }
  return count;
}
function replacement(hit: Hit, value: string, limit=MAX_REPLACEMENT_TEXT) {
  const m = hit.match;
  if (!m) {if(value.length>limit)throw new FindReplacementLimitError();return value;}
  // Lookaround captures can contain a synthetic non-text boundary even when
  // the full match does not. Never insert this sentinel into the document.
  const capture=(s:string|undefined)=> (s??'').replace(/\u0001/g,'');
  const expand=(original:string,token:string):string=> {
    if (token === '$') return '$';
    if (token === '&') return m[0];
    if (token === '`') return m.input.slice(0,m.index).replace(/\u0001/g,'');
    if (token === "'") return m.input.slice(m.index+m[0].length).replace(/\u0001/g,'');
    if (token.startsWith('<')) return m.groups ? capture(m.groups[token.slice(1,-1)]) : original;
    const k = Number(token);
    if (k > 0 && k < m.length) return capture(m[k]);
    if (k >= 10 && Number(token[0]) < m.length) return capture(m[Number(token[0])]) + token[1];
    return original;
  };
  let used=0,last=0;
  const output=value.replace(/\$(\$|&|`|'|\d{1,2}|<[^>]+>)/g,(original,token:string,offset:number)=>{
    const part=expand(original,token);
    used+=offset-last+part.length;last=offset+original.length;
    if(used>limit)throw new FindReplacementLimitError();
    return part;
  });
  if(used+value.length-last>limit)throw new FindReplacementLimitError();
  return output;
}
// A newline in a replacement (including a captured manual line break) must
// remain a structural hard break in ordinary paragraphs, not collapsed HTML whitespace.
function replaceHit(tr: Transaction, hit: Hit, text: string): number {
  const {from,to} = hit;
  const $from = tr.doc.resolve(from), $to = tr.doc.resolve(to);
  const schema = tr.doc.type.schema, hardBreak = schema.nodes.hardBreak;
  if (!/[\r\n]/.test(text) || !hardBreak || !$from.parent.type.contentMatch.matchType(hardBreak)) {
    tr.insertText(text,from,to);
    return text.length;
  }
  const marks = $from.marksAcross($to) ?? [];
  const nodes: PMNode[] = [];
  text.split(/\r\n?|\n/).forEach((part,i) => {
    if (i) nodes.push(hardBreak.create(null,null,marks));
    if (part) nodes.push(schema.text(part,marks));
  });
  tr.replaceWith(from,to,nodes);
  return nodes.reduce((n,node)=>n+node.nodeSize,0);
}
interface FState { q: string; o: FindOpts; hits: Hit[]; cur: number; deco: DecorationSet }
const key = new PluginKey<FState>('find');

function collect(doc: PMNode, q: string, o: FindOpts): Hit[] {
  const re = makeRegex(q, o); const hits: Hit[] = [];
  if (!re) return hits;
  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;
    let text = ''; const map: number[] = [];
    node.descendants((n, p) => {
      if (n.marks.some(mark => mark.type.name === 'deletion')) {
        // Revisions are retained so they can be rejected. Never search as if
        // that historical content were editable, or join across its range.
        map.push(pos + 1 + p); text += '\u0001';
      } else if (n.isText) { for (let i = 0; i < n.text!.length; i++) { map.push(pos + 1 + p + i); } text += n.text; }
      else if (n.isLeaf) { map.push(pos + 1 + p); text += n.type.name === 'hardBreak' ? '\n' : '\u0001'; }
    });
    re.lastIndex = 0;
    for (let m = re.exec(text); m; m = re.exec(text)) {
      if (!m[0].length) { re.lastIndex += (text.codePointAt(m.index) ?? 0) > 0xffff ? 2 : 1; continue; }
      const barrier=m[0].indexOf('\u0001');
      if(barrier>=0){
        // A greedy match may cross an inline object or a tracked deletion.
        // Do not discard later valid matches by advancing to its far end.
        re.lastIndex=m.index+barrier+1;
        continue;
      }
      hits.push({ match: o.regex ? m : undefined, from: map[m.index], to: map[m.index + m[0].length - 1] + 1 });
    }
    return false;
  });
  return hits;
}
const decorate = (doc: PMNode, hits: Hit[], cur: number) =>
  DecorationSet.create(doc, hits.map((h, i) => Decoration.inline(h.from, h.to, { class: i === cur ? 'find-hit find-cur' : 'find-hit' })));

export const FindExtension = Extension.create({
  name: 'find',
  addProseMirrorPlugins() {
    return [new Plugin<FState>({
      key,
      state: {
        init: () => ({ q: '', o: { matchCase: false, whole: false }, hits: [], cur: 0, deco: DecorationSet.empty }),
        apply(tr, st) {
          const meta = tr.getMeta(key) as Partial<FState> | undefined;
          let { q, o, cur } = st;
          if (meta) { if (meta.q !== undefined) q = meta.q; if (meta.o) o = meta.o; if (meta.cur !== undefined) cur = meta.cur; }
          if (!meta && !tr.docChanged) return st;
          const hits = !tr.docChanged && meta?.q === undefined && !meta?.o ? st.hits : q ? collect(tr.doc, q, o) : [];
          cur = hits.length ? Math.max(0, Math.min(cur, hits.length - 1)) : 0;
          return { q, o, hits, cur, deco: decorate(tr.doc, hits, cur) };
        },
      },
      props: { decorations: (s) => key.getState(s)?.deco ?? DecorationSet.empty },
    })];
  },
});

export function writerFindAdapter(editor: Editor): FindAdapter {
  const st = () => key.getState(editor.state)!;
  const goto = (cur: number) => {
    const s = st(); if (!s.hits.length) return;
    const h = s.hits[cur];
    const tr = editor.state.tr.setMeta(key, { cur }).setSelection(TextSelection.create(editor.state.doc, h.from, h.to)).scrollIntoView();
    editor.view.dispatch(tr);
  };
  const info = () => { const s = st(); return { index: s.hits.length ? s.cur + 1 : 0, total: s.hits.length }; };
  return {
    seed: () => { const { from, to } = editor.state.selection; return from !== to ? editor.state.doc.textBetween(from, to, '\n', '\n') : ''; },
    search(q, o) {
      // zaczynamy od trafienia najbliższego kursorowi
      editor.view.dispatch(editor.state.tr.setMeta(key, { q, o, cur: 0 }));
      const s = st(); const pos = editor.state.selection.from;
      const i = s.hits.findIndex((h) => h.from >= pos);
      if (s.hits.length) editor.view.dispatch(editor.state.tr.setMeta(key, { cur: i < 0 ? 0 : i }));
      return s.hits.length;
    },
    step(dir) {
      const s = st(); if (!s.hits.length) return { index: 0, total: 0 };
      goto((s.cur + (s.hits.length === 0 ? 0 : dir) + s.hits.length) % s.hits.length);
      return info();
    },
    replaceCurrent(r) {
      if (!editor.isEditable || editor.isDestroyed) return editor.isDestroyed ? {index:0,total:0} : info();
      const s = st(); if (!s.hits.length) return { index: 0, total: 0 };
      const h = s.hits[s.cur];
      const text = replacement(h, r);
      countBreaks(text);
      let size = h.to-h.from;
      if (text !== editor.state.doc.textBetween(h.from,h.to,'','\n')) {
        const tr = editor.state.tr;
        size = replaceHit(tr,h,text);
        editor.view.dispatch(tr);
      }
      const n = st();
      if (n.hits.length) {
        const next = n.hits.findIndex(hit => hit.from >= h.from + size);
        goto(next < 0 ? 0 : next);
      }
      return info();
    },
    replaceAll(r) {
      if (!editor.isEditable || editor.isDestroyed) return 0;
      const s = st(); if (!s.hits.length) return 0;
      // Preflight expanded substitutions before creating any transaction.
      // Regex context tokens can amplify a short replacement quadratically.
      const plan:{hit:Hit;text:string}[]=[];
      let total=0,breaks=0;
      for(const h of s.hits){
        const text=replacement(h,r,MAX_REPLACEMENT_TEXT-total);
        if(text===editor.state.doc.textBetween(h.from,h.to,'','\n'))continue;
        total+=text.length;
        breaks+=countBreaks(text,MAX_REPLACEMENT_BREAKS-breaks);
        if(total>MAX_REPLACEMENT_TEXT||plan.length>=MAX_REPLACEMENTS)throw new FindReplacementLimitError();
        plan.push({hit:h,text});
      }
      if(!plan.length)return 0;
      const tr=editor.state.tr;
      for(let i=plan.length-1;i>=0;i--)replaceHit(tr,plan[i].hit,plan[i].text);
      editor.view.dispatch(tr);
      return plan.length;
    },
    clear() { editor.view.dispatch(editor.state.tr.setMeta(key, { q: '', cur: 0 })); },
  };
}
