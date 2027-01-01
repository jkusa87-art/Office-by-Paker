// Codzienne funkcje edytora, jak w LibreOffice Writer i Dokumentach Google:
// tabulator, przenoszenie akapitów, skróty wyrównania, znaki niedrukowane, kopiowanie formatowania,
// wielkość liter, zmiana rozmiaru czcionki krokami, konspekt dokumentu i linijka z wcięciami.
import { Extension, type Editor } from '@tiptap/core';
import { AllSelection, Plugin, PluginKey, TextSelection, type EditorState } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { Fragment, type Mark, type Node as PMNode } from '@tiptap/pm/model';
import { changeIndent, currentPara, setPara } from './paragraph';
import { FLOW, PARA_KEYS } from '../io/para';
import { esc } from '../io/util';
import { fullText } from './fields';

// ---------- tabulator i skróty
const marksKey = new PluginKey<{ on: boolean; deco: DecorationSet }>('formattingMarks');

function markDecos(doc: PMNode): DecorationSet {
  const out: Decoration[] = [];
  doc.descendants((n, pos) => {
    if (n.isText) {
      const t = n.text ?? '';
      for (let i = 0; i < t.length; i++) {
        const c = t[i];
        if (c === ' ') out.push(Decoration.inline(pos + i, pos + i + 1, { class: 'fm-sp' }));
        else if (c === '\t') out.push(Decoration.inline(pos + i, pos + i + 1, { class: 'fm-tab' }));
        else if (c === '\u00a0') out.push(Decoration.inline(pos + i, pos + i + 1, { class: 'fm-nb' }));
      }
    } else if (n.type.name === 'hardBreak') out.push(Decoration.widget(pos, () => Object.assign(document.createElement('span'), { className: 'fm-br', textContent: '↵' }), { side: -1 }));
    return true;
  });
  return DecorationSet.create(doc, out);
}

/** Przenosi akapit (lub punkt listy) z zaznaczeniem o jedno miejsce w górę lub w dół. */
export function moveBlock(editor: Editor, dir: -1 | 1): boolean {
  if (!editor.isEditable || editor.isDestroyed) return false;
  return editor.commands.command(({ state, tr, dispatch }) => {
    const sel = state.selection;
    if (!(sel instanceof TextSelection)) return false;
    const { $from, $to } = sel;
    let d = $from.depth;
    while (d > 0 && !$from.node(d).isTextblock) d--;
    if (d === 0) return false;
    if (d > 1 && /^(listItem|taskItem)$/.test($from.node(d - 1).type.name)) d--;
    const parent = $from.node(d - 1);
    // Moving only the first block of a selection across different parents
    // can shift unrelated content or leave the selection outside the document.
    if ($to.depth < d || $to.node(d - 1) !== parent) return false;
    const i0 = $from.index(d - 1);
    let i1 = $to.index(d - 1), effectiveTo=sel.to;
    // A selection ending just before the first character of the next
    // paragraph does not include that paragraph's contents.
    if(!sel.empty&&i1>i0&&parent.child(i1-1).isTextblock&&$to.node(d).isTextblock&&$to.pos===$to.start(d)){
      i1--;effectiveTo=$to.before(d)-1;
    }
    const adjacent = dir < 0 ? i0 - 1 : i1 + 1;
    if (adjacent < 0 || adjacent >= parent.childCount) return false;
    const neighbor = parent.child(adjacent);
    const selected = Array.from({length:i1-i0+1}, (_,i) => parent.child(i0+i));
    const replacement = Fragment.fromArray(dir < 0 ? [...selected,neighbor] : [neighbor,...selected]);
    const first = Math.min(i0,adjacent), last = Math.max(i1,adjacent)+1;
    if (!parent.canReplace(first,last,replacement)) return false;
    if (dispatch) {
      const start = $from.before(d) - (dir < 0 ? neighbor.nodeSize : 0);
      tr.replaceWith(start,start+replacement.size,replacement);
      const delta = dir * neighbor.nodeSize;
      const anchor=sel.anchor===sel.to?effectiveTo:sel.anchor;
      const head=sel.head===sel.to?effectiveTo:sel.head;
      tr.setSelection(TextSelection.create(tr.doc,anchor+delta,head+delta)).scrollIntoView();
    }
    return true;
  });
}

export const Everyday = Extension.create({
  name: 'everyday',
  priority: 50, // listy i tabele obsługują Tab pierwsze
  addStorage() { return { marks: false }; },
  addKeyboardShortcuts() {
    const ed = this.editor;
    return {
      Tab: () => {
        if (ed.isActive('table') || ed.isActive('listItem') || ed.isActive('taskItem')) return false;
        return ed.commands.command(({ tr, dispatch }) => { if (dispatch) tr.insertText('\t').scrollIntoView(); return true; });
      },
      'Shift-Tab': () => {
        if (ed.isActive('table') || ed.isActive('listItem') || ed.isActive('taskItem')) return false;
        const { $from, empty } = ed.state.selection;
        if (empty && $from.parent.textBetween(Math.max(0, $from.parentOffset - 1), $from.parentOffset) === '\t') {
          return ed.commands.command(({ tr }) => { tr.delete($from.pos - 1, $from.pos); return true; });
        }
        changeIndent(ed, -1);
        return true; // nie wychodzimy kursorem z dokumentu
      },
      'Alt-Shift-ArrowUp': () => moveBlock(ed, -1), 'Alt-Shift-ArrowDown': () => moveBlock(ed, 1),
      'Ctrl-Alt-ArrowUp': () => moveBlock(ed, -1), 'Ctrl-Alt-ArrowDown': () => moveBlock(ed, 1),
      'Mod-Shift-Space': () => ed.commands.insertContent({ type: 'text', text: '\u00a0' }),
      'Mod-F10': () => { toggleFormattingMarks(ed); return true; },
    };
  },
  addProseMirrorPlugins() {
    return [new Plugin({
      key: marksKey,
      state: {
        init: () => ({ on: false, deco: DecorationSet.empty }),
        apply(tr, v, _old, state: EditorState) {
          const m = tr.getMeta(marksKey) as boolean | undefined;
          const on = m ?? v.on;
          if (!on) return { on, deco: DecorationSet.empty };
          if (m !== undefined || tr.docChanged) return { on, deco: markDecos(state.doc) };
          return v;
        },
      },
      props: {
        decorations: (s) => marksKey.getState(s)?.deco,
        attributes: (s): Record<string, string> => (marksKey.getState(s)?.on ? { 'data-marks': '1' } : {}),
      },
    })];
  },
});

/** Ctrl+L/E/R/J jak w LibreOffice i Wordzie (przed skrótem Ctrl+E „kod” z zestawu startowego). */
export const AlignKeys = Extension.create({
  name: 'alignKeys',
  priority: 1000,
  addKeyboardShortcuts() {
    const align = (a: string) => () => this.editor.commands.setTextAlign(a);
    return { 'Mod-l': align('left'), 'Mod-e': align('center'), 'Mod-r': align('right'), 'Mod-j': align('justify') };
  },
});

export const marksShown = (ed: Editor) => !!marksKey.getState(ed.state)?.on;
export function toggleFormattingMarks(ed: Editor) {
  ed.view.dispatch(ed.state.tr.setMeta(marksKey, !marksShown(ed)));
}

// ---------- wielkość liter
export type CaseMode = 'upper' | 'lower' | 'title' | 'sentence' | 'toggle';
export function convertCase(s: string, mode: CaseMode): string {
  switch (mode) {
    case 'upper': return s.toLocaleUpperCase('pl');
    case 'lower': return s.toLocaleLowerCase('pl');
    case 'toggle': return [...s].map((c) => (c === c.toLocaleUpperCase('pl') ? c.toLocaleLowerCase('pl') : c.toLocaleUpperCase('pl'))).join('');
    case 'title': return s.toLocaleLowerCase('pl').replace(/(^|[\s\-–—("„'/])(\p{L})/gu, (_m, a: string, b: string) => a + b.toLocaleUpperCase('pl'));
    case 'sentence': return s.toLocaleLowerCase('pl').replace(/(^\s*["„“«‘'(\[{]*|[.!?…]\s+["„“«‘'(\[{]*)(\p{L})/gu, (_m, a: string, b: string) => a + b.toLocaleUpperCase('pl'));
  }
}

/** Zmienia wielkość liter w zaznaczeniu (bez zaznaczenia – w bieżącym słowie), zachowując formatowanie. */
export function changeCase(editor: Editor, mode: CaseMode): boolean {
  if (!editor.isEditable || editor.isDestroyed) return false;
  let { from, to, empty } = editor.state.selection;
  if (empty) { const w = wordAt(editor.state, from); if (!w) return false; ({ from, to } = w); }
  return editor.commands.command(({ state, tr }) => {
    const segs: { pos: number; text: string; marks: readonly Mark[] }[] = [];
    // CellSelection has separate ranges for each selected cell. Its primary
    // from/to alone silently misses other cells; keep document order for edits.
    const ranges=empty?[{from,to}]:state.selection.ranges.map(r=>({from:r.$from.pos,to:r.$to.pos}));
    for(const range of ranges)state.doc.nodesBetween(range.from,range.to,(n,pos)=>{
      if(!n.isText)return true;
      if(n.marks.some(m=>m.type.name==='deletion'))return false;
      const a=Math.max(range.from,pos),b=Math.min(range.to,pos+n.nodeSize);
      if(b>a)segs.push({pos:a,text:n.text!.slice(a-pos,b-pos),marks:n.marks});
      return false;
    });
    if(!segs.length)return false;
    segs.sort((a,b)=>a.pos-b.pos);
    // Keep word/sentence context across formatting marks, not across paragraph
    // boundaries or inline atoms. Adjacent text segments have contiguous positions.
    const groups: (typeof segs)[] = [];
    for(const segment of segs) {
      const group=groups[groups.length-1],prev=group?.[group.length-1];
      if(prev && prev.pos+prev.text.length===segment.pos)group.push(segment);
      else groups.push([segment]);
    }
    const parts=groups.flatMap(group=>{
      const all=group.map(s=>s.text).join(''),conv=convertCase(all,mode);
      let lengths=group.map(s=>s.text.length);
      if(conv.length!==all.length){
        // Capitalizing ß and other expanding characters changes UTF-16 lengths.
        // Keep the capitalization context of the whole word across mark boundaries.
        if(mode==='title'||mode==='sentence'){
          const lower=all.toLocaleLowerCase('pl');
          lengths=group.map(s=>s.text.toLocaleLowerCase('pl').length);
          if(lengths.reduce((a,b)=>a+b,0)===lower.length){
            const pattern=mode==='title'?/(^|[\s\-–—("„'/])(\p{L})/gu:/(^\s*["„“«‘'(\[{]*|[.!?…]\s+["„“«‘'(\[{]*)(\p{L})/gu;
            const changes=Array.from(lower.matchAll(pattern),m=>({at:m.index!+m[1].length,extra:m[2].toLocaleUpperCase('pl').length-m[2].length}));
            let start=0,i=0;
            lengths=lengths.map(len=>{
              const end=start+len;let growth=0;
              while(i<changes.length&&changes[i].at<end){growth+=changes[i++].extra;}
              start=end;return len+growth;
            });
          }
        }else lengths=group.map(s=>convertCase(s.text,mode).length);
      }
      if(lengths.reduce((a,b)=>a+b,0)!==conv.length)return group.map(s=>convertCase(s.text,mode));
      let k=0;
      return lengths.map(len=>{const p=conv.slice(k,k+len);k+=len;return p;});
    });
    for (let i = segs.length - 1; i >= 0; i--) {
      const s = segs[i]!, p = parts[i]!;
      if (p !== s.text) tr.replaceWith(s.pos, s.pos + s.text.length, state.schema.text(p, s.marks));
    }
    if (!empty) {
      // Select-all spans the document boundary, not a valid TextSelection.
      if (state.selection instanceof AllSelection) tr.setSelection(new AllSelection(tr.doc));
      else if (state.selection instanceof TextSelection) {
        const end = tr.mapping.map(to);
        const reverse = state.selection.anchor > state.selection.head;
        tr.setSelection(TextSelection.create(tr.doc, reverse ? end : from, reverse ? from : end));
      }
    }
    return true;
  });
}

function wordAt(state: EditorState, pos: number): { from: number; to: number } | null {
  const $p = state.doc.resolve(pos);
  if (!$p.parent.isTextblock) return null;
  // ProseMirror positions include inline atoms and hard breaks, while textContent
  // omits them. Preserve their widths and treat them as word boundaries.
  let text='';
  $p.parent.forEach(n=>{text+=n.isText&&!n.marks.some(m=>m.type.name==='deletion')?n.text!:'\uFFFC'.repeat(n.nodeSize);});
  const off=$p.parentOffset;
  for(const match of text.matchAll(/[\p{L}\p{M}\p{N}_'-]+/gu)){
    const a=match.index!,b=a+match[0].length;
    if(a>off)break;
    if(off<=b)return {from:$p.start()+a,to:$p.start()+b};
  }
  return null;
}

// ---------- rozmiar czcionki krokami (Ctrl+Shift+> / Ctrl+Shift+<)
const STEPS = [6, 7, 8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 32, 36, 40, 48, 54, 60, 66, 72, 80, 96];
export function stepFontSize(editor: Editor, dir: 1 | -1, current: number) {
  if (!editor.isEditable || editor.isDestroyed || !Number.isFinite(current) || current<=0) return;
  const next = dir > 0 ? STEPS.find((s) => s > current + 0.01) ?? Math.min(400, current + 10) : [...STEPS].reverse().find((s) => s < current - 0.01) ?? Math.max(1, current - 1);
  // Imported font sizes can exceed the interactive limits. A directional
  // command must never make the opposite edit at or beyond those limits.
  if(dir>0 ? next<=current : next>=current)return;
  editor.chain().focus().setFontSize(`${next}pt`).run();
}

// ---------- kopiowanie formatowania (pędzel)
const FORMAT_MARKS = ['bold', 'italic', 'underline', 'strike', 'superscript', 'subscript', 'textStyle', 'highlight', 'characterFormat', 'code'];
export function mountFormatPainter(editor: Editor, btn: HTMLElement, onState: (on: boolean) => void) {
  let saved: { marks: Mark[]; para: Record<string, unknown> } | null = null, sticky = false;
  const dom = editor.view.dom as HTMLElement;
  const off = () => { saved = null; sticky = false; btn.classList.remove('active'); dom.classList.remove('painting'); onState(false); };
  const start = (keep: boolean) => {
    if (!editor.isEditable || editor.isDestroyed) { off(); return; }
    const selection=editor.state.selection;
    let {$from}=selection;
    // CellSelection/AllSelection starts at a structural parent. Resolve the
    // first actual selected text block in document order instead of copying
    // blank attributes from a table row or root node.
    if(!$from.parent.isTextblock){
      let source:number|undefined;
      const ranges=[...selection.ranges].sort((a,b)=>a.$from.pos-b.$from.pos);
      for(const range of ranges){
        editor.state.doc.nodesBetween(range.$from.pos,range.$to.pos,(n,pos)=>{
          if(source!==undefined)return false;
          if(n.isTextblock){source=pos+1;return false;}
          return true;
        });if(source!==undefined)break;
      }
      if(source===undefined){off();return;}
      $from=editor.state.doc.resolve(source);
    }
    const marks = (selection.empty&&editor.state.storedMarks ? editor.state.storedMarks : ($from.parentOffset > 0 || $from.parent.content.size === 0 ? $from.marks() : $from.nodeAfter?.marks ?? $from.marks())).filter((m) => FORMAT_MARKS.includes(m.type.name));
    const para: Record<string, unknown> = { textAlign: $from.parent.attrs.textAlign ?? null };
    // Copy visual paragraph formatting, including flow constraints, but not
    // semantic heading level, named style, or bookmark identity.
    for (const k of [...PARA_KEYS,'pbg','direction',...Object.keys(FLOW)]) para[k] = $from.parent.attrs[k] ?? null;
    saved = { marks: [...marks], para }; sticky = keep;
    btn.classList.add('active'); dom.classList.add('painting'); onState(true);
  };
  const apply = () => {
    if (!saved) return;
    if (!editor.isEditable || editor.isDestroyed) { off(); return; }
    let { from, to, empty } = editor.state.selection;
    if (empty) { const w = wordAt(editor.state, from); if (w) ({ from, to } = w); }
    const s = saved;
    editor.commands.command(({ state, tr }) => {
      const ranges=empty?[{from,to}]:state.selection.ranges.map(r=>({from:r.$from.pos,to:r.$to.pos}));
      const visited=new Set<number>();
      for(const range of ranges){
        if(range.to>range.from){
          const live:{from:number;to:number}[]=[];
          state.doc.nodesBetween(range.from,range.to,(n,pos)=>{
            if(!n.isInline)return true;
            if(n.marks.some(m=>m.type.name==='deletion'))return false;
            const a=Math.max(range.from,pos),b=Math.min(range.to,pos+n.nodeSize),prev=live[live.length-1];
            if(b>a){if(prev?.to===a)prev.to=b;else live.push({from:a,to:b});}
            return false;
          });
          for(const part of live){
            for(const name of FORMAT_MARKS){const t=state.schema.marks[name];if(t)tr.removeMark(part.from,part.to,t);}
            for(const m of s.marks)tr.addMark(part.from,part.to,m);
          }
        }
        state.doc.nodesBetween(range.from,Math.max(range.from,range.to),(n,pos)=>{
          if(n.type.name!=='paragraph'&&n.type.name!=='heading')return true;
          if(!visited.has(pos)){
            visited.add(pos);
            if(Object.entries(s.para).some(([k,v])=>!Object.is(n.attrs[k]??null,v)))
              tr.setNodeMarkup(pos,undefined,{...n.attrs,...s.para});
          }
          return false;
        });
      }
      return true;
    });
    if (!sticky) off();
  };
  btn.addEventListener('click', () => { if (saved) off(); else start(false); editor.view.focus(); });
  btn.addEventListener('dblclick', () => { start(true); editor.view.focus(); });
  let pending=0;
  const mouseup=()=>{
    if(!saved||editor.isDestroyed)return;
    const source=saved,doc=editor.state.doc;
    clearTimeout(pending);
    pending=window.setTimeout(()=>{
      if(!editor.isDestroyed&&saved===source&&editor.state.doc===doc)apply();
    },0);
  };
  const keydown=(e:KeyboardEvent)=>{if(e.key==='Escape'&&saved)off();};
  dom.addEventListener('mouseup',mouseup);
  document.addEventListener('keydown',keydown);
  editor.on('destroy',()=>{
    clearTimeout(pending);
    dom.removeEventListener('mouseup',mouseup);
    document.removeEventListener('keydown',keydown);
    if(saved)off();
  });
  return { active: () => !!saved, toggle: () => (saved ? off() : start(false)) };
}

// ---------- konspekt dokumentu (lista nagłówków z boku, jak w Dokumentach Google)
export function mountOutline(editor: Editor, host: HTMLElement, onClose: () => void) {
  const box = document.createElement('aside');
  box.className = 'outline'; box.hidden = true;
  host.appendChild(box);
  let timer = 0;
  let renderedDoc: PMNode | null = null;
  const render = () => {
    if (box.hidden || editor.isDestroyed) return;
    renderedDoc=editor.state.doc;
    const items: string[] = [];
    const cur = editor.state.selection.from;
    let curIdx = -1;
    editor.state.doc.descendants((n, pos) => {
      const isHead = n.type.name === 'heading' || (n.type.name === 'paragraph' && (n.attrs.pstyle === 'title' || n.attrs.pstyle === 'subtitle'));
      if (!isHead) return n.type.name !== 'paragraph';
      // Inline caption numbers, references and manual line breaks are visible
      // heading content, although raw ProseMirror textContent omits these atoms.
      const t = fullText(n).trim(); if (!t) return false;
      const lvl = n.type.name === 'heading' ? Number(n.attrs.level) : n.attrs.pstyle === 'title' ? 0 : 1;
      if (pos <= cur) curIdx = items.length;
      items.push(`<button type="button" data-pos="${pos + 1}" style="padding-left:${6 + lvl * 12}px" class="${n.type.name === 'heading' ? 'h' : 't'}${lvl}">${esc(t)}</button>`);
      return false;
    });
    box.innerHTML = `<div class="ol-head"><b>Konspekt</b><button type="button" class="ol-x" title="Zamknij">✕</button></div>`
      + (items.length ? items.map((h, i) => (i === curIdx ? h.replace('class="', 'class="cur ') : h)).join('') : '<p class="ol-empty">Nagłówki dodane do dokumentu pojawią się tutaj.</p>');
  };
  const later = () => { clearTimeout(timer); timer = window.setTimeout(render, 250); };
  editor.on('update', later); editor.on('selectionUpdate', later);
  editor.on('destroy',()=>{clearTimeout(timer);box.remove();});
  box.addEventListener('mousedown', (e) => e.preventDefault());
  box.addEventListener('click', (e) => {
    const t = e.target as HTMLElement;
    if (t.closest('.ol-x')) { onClose(); return; }
    const b = t.closest<HTMLElement>('[data-pos]'); if (!b) return;
    // A heading position from the previous render may now point into unrelated text.
    if(editor.isDestroyed)return;
    if(renderedDoc!==editor.state.doc){render();return;}
    const pos = Number(b.dataset.pos);
    editor.chain().focus().setTextSelection(pos).run();
    const el = editor.view.domAtPos(pos).node as HTMLElement;
    (el.nodeType === 1 ? el : el.parentElement)?.scrollIntoView({ block: 'start', behavior: 'smooth' });
  });
  return { set(on: boolean) { box.hidden = !on; render(); }, get shown() { return !box.hidden; } };
}

// ---------- linijka z wcięciami (przeciąganie znaczników jak w LibreOffice i Dokumentach Google)
export interface RulerPage { width: number; ml: number; mr: number; mt: number; cm: number; pl?: number; pr?: number } // pl, pr: margines widoku, gdy kartka jest węższa od najszerszej
export function mountRuler(editor: Editor, sheet: HTMLElement, page: () => RulerPage) {
  const r = document.createElement('div');
  r.className = 'ruler'; r.setAttribute('aria-hidden', 'true');
  r.innerHTML = '<div class="r-band"></div><div class="r-ticks"></div><span class="r-mk r-first" title="Wcięcie pierwszego wiersza"></span><span class="r-mk r-left" title="Wcięcie z lewej"></span><span class="r-mk r-right" title="Wcięcie z prawej"></span><span class="r-tip" hidden></span>';
  sheet.prepend(r);
  const $ = (c: string) => r.querySelector<HTMLElement>(c)!;
  const validPage=(p:RulerPage)=>[p.width,p.ml,p.mr,p.mt,p.cm].every(Number.isFinite)&&
    p.width>0&&p.ml>=0&&p.mr>=0&&p.mt>=0&&p.cm>0&&p.width>p.ml+p.mr&&p.width/p.cm<=2048;
  let requested=true;
  const layout = () => {
    const p = page();
    if(!validPage(p)){$('.r-ticks').replaceChildren();r.hidden=true;return;}
    r.hidden=!requested;
    r.style.margin = `-${p.mt}px -${p.pr ?? p.mr}px ${Math.max(0, p.mt - 22)}px -${p.pl ?? p.ml}px`;
    const band = $('.r-band'); band.style.left = p.ml + 'px'; band.style.right = p.mr + 'px';
    let h = '';
    const n = Math.floor((p.width - p.ml) / p.cm);
    for (let i = -Math.floor(p.ml / p.cm); i <= n; i++) {
      const x = p.ml + i * p.cm;
      h += `<i style="left:${x}px" class="${i === 0 ? 'z' : ''}">${i !== 0 ? Math.abs(i) : ''}</i>`;
      if (x + p.cm / 2 < p.width) h += `<i class="h" style="left:${x + p.cm / 2}px"></i>`;
    }
    $('.r-ticks').innerHTML = h;
    sync();
  };
  const sync = () => {
    if (r.offsetParent === null) return;
    const p = page();if(!validPage(p))return;
    const c = currentPara(editor);
    $('.r-left').style.left = p.ml + c.indentLeft * p.cm + 'px';
    $('.r-first').style.left = p.ml + (c.indentLeft + c.indentFirst) * p.cm + 'px';
    $('.r-right').style.left = p.width - p.mr - c.indentRight * p.cm + 'px';
  };
  editor.on('selectionUpdate', sync); editor.on('update', sync);
  let drag: { kind: 'left' | 'first' | 'right'; pointer:number; doc:PMNode; selection:EditorState['selection']; geometry:string; preview?:number; usable?:number; contentCm?:number } | null = null;
  const geometry=(p:RulerPage)=>JSON.stringify([p.width,p.ml,p.mr,p.mt,p.cm]);
  const tip = $('.r-tip');
  const cmAt = (clientX: number) => {
    const p = page(), b = r.getBoundingClientRect(), scale = b.width / p.width || 1;
    return ((clientX - b.left) / scale - p.ml) / p.cm;
  };
  const snap = (v: number) => Math.round(v * 4) / 4;
  r.addEventListener('pointerdown', (e) => {
    const t = (e.target as HTMLElement).closest<HTMLElement>('.r-mk');
    if (!t||drag||e.button!==0||editor.isDestroyed||!editor.isEditable||!validPage(page())) return;
    e.preventDefault();
    drag = { kind: t.classList.contains('r-first') ? 'first' : t.classList.contains('r-right') ? 'right' : 'left', pointer:e.pointerId,
      doc:editor.state.doc,selection:editor.state.selection,geometry:geometry(page()) };
    r.setPointerCapture?.(e.pointerId);
  });
  r.addEventListener('pointermove', (e) => {
    if (!drag||e.pointerId!==drag.pointer) return;
    const p = page();
    if(editor.isDestroyed||!editor.isEditable||drag.doc!==editor.state.doc||!drag.selection.eq(editor.state.selection)||drag.geometry!==geometry(p)||!validPage(p)){
      drag=null;tip.hidden=true;if(!editor.isDestroyed)sync();return;
    }
    const contentCm = (p.width - p.ml - p.mr) / p.cm;
    const usable=Math.max(0,contentCm-1);
    const x = snap(cmAt(e.clientX));
    if(!Number.isFinite(x))return;
    const positive=(v:unknown)=>typeof v==='number'&&Number.isFinite(v)?Math.max(0,v):0;
    const clamp=(v:number,upper:number)=>Math.max(0,Math.min(v,Math.max(0,upper)));
    const kind=drag.kind;
    const current=currentPara(editor);
    const left=positive(current.indentLeft),right=positive(current.indentRight),first=positive(current.indentFirst);
    const value=kind==='left'?clamp(x,usable-right-first):kind==='right'?clamp(snap(contentCm-x),usable-left-first):Math.max(-left,Math.min(x-left,Math.max(0,usable-right-left)));
    drag.preview=x;drag.usable=usable;drag.contentCm=contentCm;
    if(kind==='left'){
      $('.r-left').style.left=p.ml+value*p.cm+'px';
      $('.r-first').style.left=p.ml+(value+current.indentFirst)*p.cm+'px';
    }else if(kind==='right')$('.r-right').style.left=p.width-p.mr-value*p.cm+'px';
    else $('.r-first').style.left=p.ml+(left+value)*p.cm+'px';
    const name=kind==='left'?'Z lewej':kind==='right'?'Z prawej':'Pierwszy wiersz';
    const label= name+': '+value.toFixed(2).replace('.', ',')+' cm';
    tip.hidden = false; tip.textContent = label;
    tip.style.left = (r.getBoundingClientRect().width ? (e.clientX - r.getBoundingClientRect().left) / (r.getBoundingClientRect().width / p.width) : 0) + 'px';
  });
  const end = (e:PointerEvent) => {
    if(!drag||e.pointerId!==drag.pointer)return;
    const current=drag;drag=null;tip.hidden=true;
    const p=page();
    // A drag is one edit. Cancel/lost capture or a changed document,
    // selection, or page geometry restores markers without touching data.
    if(e.type==='pointerup'&&current.preview!==undefined&&current.usable!==undefined&&current.contentCm!==undefined&&
       !editor.isDestroyed&&editor.isEditable&&current.doc===editor.state.doc&&current.selection.eq(editor.state.selection)&&current.geometry===geometry(p)&&validPage(p)){
      const positive=(v:unknown)=>typeof v==='number'&&Number.isFinite(v)?Math.max(0,v):0;
      const clamp=(v:number,upper:number)=>Math.max(0,Math.min(v,Math.max(0,upper)));
      const x=current.preview,usable=current.usable,contentCm=current.contentCm,kind=current.kind;
      setPara(editor,a=>{
        const left=positive(a.indentLeft),right=positive(a.indentRight),first=positive(a.indentFirst);
        if(kind==='left')return {indentLeft:clamp(x,usable-right-first)||null};
        if(kind==='right')return {indentRight:clamp(snap(contentCm-x),usable-left-first)||null};
        return {indentFirst:Math.max(-left,Math.min(x-left,Math.max(0,usable-right-left)))||null};
      });
    }
    if(!editor.isDestroyed){sync();if(e.type==='pointerup')editor.view.focus();}
  };
  r.addEventListener('pointerup', end); r.addEventListener('pointercancel', end);r.addEventListener('lostpointercapture',end);
  editor.on('destroy',()=>{drag=null;r.remove();});
  r.addEventListener('dblclick', (e) => { if (!(e.target as HTMLElement).closest('.r-mk')) (sheet.closest('.writer')?.querySelector('#para') as HTMLElement | null)?.click(); });
  return { layout, sync, set(on: boolean) { requested=on;r.hidden=!on;if(on)layout(); }, get shown() { return !r.hidden; } };
}

// ---------- emoji (Wstaw → Emoji)
export const EMOJI = '😀 😃 😄 😁 😆 😅 😂 🙂 😉 😊 😇 🥰 😍 😘 😋 😎 🤩 🤔 🤗 🤫 😐 😴 😢 😭 😡 😱 🥳 👍 👎 👏 🙌 🙏 💪 👋 ✌️ 🤝 👀 ❤️ 🧡 💛 💚 💙 💜 🖤 💔 ✅ ❌ ⚠️ ❗ ❓ 💡 🔥 ⭐ 🌟 ✨ 🎉 🎁 🎂 🎈 📌 📎 📅 📞 📧 ✉️ 🏠 🚗 ✈️ ⏰ ☀️ 🌧️ ❄️ 🌍 🍀 🌹 ☕ 🍕 🍎 💰 📈 📉 🔒 🔑 📝 📖 💻 📱 🖨️ 🎵'.split(' ');



