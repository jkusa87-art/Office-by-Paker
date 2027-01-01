import { lookCss, lookData, lookMulti, parseLook } from '../io/tabs-lists';
import { Extension, Node, Mark, type Editor } from '@tiptap/core';
import { NodeSelection, TextSelection } from '@tiptap/pm/state';
import { Fragment, type Node as PMNode, type ResolvedPos } from '@tiptap/pm/model';
import { opaqueCssColor } from './css-color';
import { colorToHex, esc, sizeToPt } from '../io/util';
import { CELL_SIDES, cellVAlign, cellDirection, parsePadding, normalPadding, paddingData, parseBorders, normalBorders, bordersData, borderCss, rowHeight, paddingValue, normalBorder, type CellPadding, type CellBorders } from '../io/table-format';
import { fullText } from './fields';
import { parseEq, eqHtml, eqPlain } from './equation';

/** Przypis dolny: znacznik w tekście (numer liczony automatycznie), treść w atrybucie. */
export const Footnote = Node.create({
  name: 'footnote', group: 'inline', inline: true, atom: true, selectable: true,
  addAttributes() { return { text: { default: '' }, kind: { default: 'foot' } }; },
  parseHTML() { return [{ tag: 'sup[data-footnote]', priority: 1000, getAttrs: (el) => ({ text: (el as HTMLElement).getAttribute('data-footnote') ?? '', kind: (el as HTMLElement).getAttribute('data-kind') === 'end' ? 'end' : 'foot' }) }]; },
  renderHTML({ node }) { return ['sup', { 'data-footnote': node.attrs.text, ...(node.attrs.kind === 'end' ? { 'data-kind': 'end' } : {}), class: node.attrs.kind === 'end' ? 'fn en' : 'fn', title: node.attrs.text }]; },
});

/** Równanie w zapisie liniowym (a/b, x^2, sqrt(x), alpha…); w DOCX trafia jako wzór Worda (OMML). */
export const Equation = Node.create({
  name: 'equation', group: 'inline', inline: true, atom: true, selectable: true,
  addAttributes() { return { src: { default: '' } }; },
  parseHTML() { return [{ tag: 'span[data-eq]', getAttrs: (el) => ({ src: (el as HTMLElement).getAttribute('data-eq') ?? '' }) }]; },
  renderHTML({ node }) { return ['span', { 'data-eq': node.attrs.src, class: 'eq' }]; },
  renderText({ node }) { return eqPlain(String(node.attrs.src ?? '')); },
  addNodeView() {
    return ({ node }) => {
      const dom = document.createElement('span');
      dom.className = 'eq'; dom.setAttribute('data-eq', node.attrs.src); dom.contentEditable = 'false';
      dom.title = 'Równanie — kliknij dwukrotnie, aby edytować';
      dom.innerHTML = eqHtml(parseEq(String(node.attrs.src)));
      return { dom };
    };
  },
});

/** Spis treści: żywy, odświeża się przy każdej zmianie nagłówków. Przy zapisie zamienia się w zwykłe akapity. */
export const Toc = Node.create({
  name: 'toc', group: 'block', atom: true, selectable: true, draggable: true,
  parseHTML() { return [{ tag: 'div[data-toc]' }]; },
  renderHTML() { return ['div', { 'data-toc': '', class: 'toc' }]; },
  addNodeView() {
    return ({ editor }) => {
      const dom = document.createElement('div');
      dom.className = 'toc'; dom.setAttribute('data-toc', ''); dom.contentEditable = 'false';
      const render = () => {
        const items: string[] = [];
        editor.state.doc.descendants((n) => {
          if (n.type.name === 'heading' && fullText(n).trim()) items.push(`<div class="toc-i l${n.attrs.level}">${esc(fullText(n).trim())}</div>`);
        });
        dom.innerHTML = '<div class="toc-t">Spis treści</div>' + (items.join('') || '<div class="toc-e">(brak nagłówków — ustaw styl „Nagłówek 1–3”)</div>');
      };
      render(); editor.on('update', render);
      return { dom, destroy: () => { editor.off('update', render); } };
    };
  },
});

export const CAPTION_RE = /^(Rysunek|Tabela|Ilustracja)\s+(\d+)\b/;

/** Spis ilustracji: żywa lista akapitów zaczynających się od „Rysunek N”. */
export const Lof = Node.create({
  name: 'lof', group: 'block', atom: true, selectable: true, draggable: true,
  parseHTML() { return [{ tag: 'div[data-lof]' }]; },
  renderHTML() { return ['div', { 'data-lof': '', class: 'toc' }]; },
  addNodeView() {
    return ({ editor }) => {
      const dom = document.createElement('div');
      dom.className = 'toc'; dom.setAttribute('data-lof', ''); dom.contentEditable = 'false';
      const render = () => {
        const items: string[] = [];
        editor.state.doc.descendants((n) => { if (n.type.name === 'paragraph' && CAPTION_RE.test(fullText(n).trim())) items.push(`<div class="toc-i">${esc(fullText(n).trim())}</div>`); });
        dom.innerHTML = '<div class="toc-t">Spis ilustracji</div>' + (items.join('') || '<div class="toc-e">(brak podpisów — użyj przycisku „Podpis”)</div>');
      };
      render(); editor.on('update', render);
      return { dom, destroy: () => { editor.off('update', render); } };
    };
  },
});

/** Komentarz do zaznaczonego fragmentu: treść i autor w atrybutach znacznika. */
export const Comment = Mark.create({
  name: 'comment', inclusive: false, excludes: '',
  addAttributes() {
    return { id: { default: '' }, text: { default: '' }, author: { default: '' }, date: { default: '' } };
  },
  parseHTML() {
    return [{ tag: 'span[data-comment-id]', getAttrs: (el) => { const e = el as HTMLElement; return { id: e.getAttribute('data-comment-id') ?? '', text: e.getAttribute('data-comment') ?? '', author: e.getAttribute('data-author') ?? '', date: e.getAttribute('data-date') ?? '' }; } }];
  },
  renderHTML({ mark }) {
    return ['span', { 'data-comment-id': mark.attrs.id, 'data-comment': mark.attrs.text, 'data-author': mark.attrs.author, 'data-date': mark.attrs.date, class: 'cmt', title: `${mark.attrs.author ? mark.attrs.author + ': ' : ''}${mark.attrs.text}` }, 0];
  },
});

/** Ręczny podział strony (Ctrl+Enter). */
export const PageBreak = Node.create({
  name: 'pageBreak', group: 'block', atom: true, selectable: true, priority: 1000,
  // title: koniec strony tytułowej (przy kilku kolumnach strona tytułowa zostaje jednokolumnowa)
  addAttributes() { return { title: { default: false, rendered: false } }; },
  parseHTML() { return [{ tag: 'div[data-page-break]', getAttrs: (el) => ({ title: (el as HTMLElement).hasAttribute('data-title') }) }]; },
  renderHTML({ node }) { return ['div', { 'data-page-break': '', class: 'pagebreak', ...(node.attrs.title ? { 'data-title': '' } : {}) }]; },
  addKeyboardShortcuts() {
    const edge = (start: boolean) => this.editor.commands.command(({ tr }) => {
      tr.setSelection(start ? TextSelection.atStart(tr.doc) : TextSelection.atEnd(tr.doc));
      tr.scrollIntoView();
      return true;
    });
    return {
      'Mod-Enter': () => insertPageBreak(this.editor),
      'Mod-Home': () => edge(true),
      'Mod-End': () => edge(false),
    };
  },
});

/** Głębokość, na której stoją akapity strony: 0 w dokumencie, 1 we fragmencie pionowym lub poziomym. */
const pageBase = ($pos: ResolvedPos) => ($pos.depth && $pos.node(1).type.name === 'pageSection' ? 1 : 0);
export const COLUMN_RULE = '0.5pt solid #000';

/** Dzieli akapit w miejscu kursora i wstawia między części podział strony. */
export function insertPageBreak(editor: Editor): boolean {
  if (!editor.isEditable || editor.isDestroyed) return false;
  const selection=editor.state.selection;
  // A selected block (TOC, page break, table, etc.) is not selected text:
  // insert after it without deleting the original node or calling splitBlock
  // on a non-text selection.
  if(selection instanceof NodeSelection&&selection.node.isBlock){
    const {schema,tr}=editor.state,position=selection.$from.depth>pageBase(selection.$from)?selection.$from.after(pageBase(selection.$from)+1):selection.to;
    const atom=schema.nodes.pageBreak.create(),next=tr.doc.nodeAt(position);
    tr.insert(position,next?.type.name==='paragraph'&&!next.content.size?atom:[atom,schema.nodes.paragraph.create()]);
    tr.setSelection(TextSelection.create(tr.doc,position+atom.nodeSize+1)).scrollIntoView();
    editor.view.dispatch(tr);return true;
  }
  if(!(selection instanceof TextSelection))return false;
  if (editor.isActive('table')) return true; // w komórce tabeli podział strony nie ma sensu
  const chain = editor.chain().focus();
  // Tiptap's deleteSelection() returns false for a collapsed selection;
  // running it unnecessarily makes the whole chain report failure.
  if (!editor.state.selection.empty) chain.deleteSelection();
  if (editor.state.selection.$from.depth > pageBase(editor.state.selection.$from) + 1) {
    // Lists and blockquotes use a break after their outer block. Do not
    // split the current list/quote paragraph before inserting that break.
    return chain.command(({tr,state})=>{
      const { $from } = tr.selection;
      const pos = $from.depth ? $from.after(pageBase($from) + 1) : $from.pos;
      const next = tr.doc.nodeAt(pos);
      const breakNode = state.schema.nodes.pageBreak!.create();
      // StarterKit adds a trailing paragraph after a list/quote. Reuse an
      // existing empty paragraph, instead of introducing a duplicate.
      tr.insert(pos, next?.type.name === 'paragraph' && next.content.size === 0
        ? breakNode : [breakNode,state.schema.nodes.paragraph!.create()]);
      tr.setSelection(TextSelection.create(tr.doc,pos+breakNode.nodeSize+1));
      return true;
    }).scrollIntoView().run();
  }
  return chain.splitBlock().command(({ tr, state }) => {
    const { pageBreak, paragraph } = state.schema.nodes;
    const { $from } = tr.selection;
    const at = pageBase($from) + 1;
    if ($from.depth === at) { tr.insert($from.before(at), pageBreak!.create()); return true; }
    // lista lub cytat: podział i nowy akapit za całym blokiem
    const pos = $from.after(at);
    tr.insert(pos, [pageBreak!.create(), paragraph!.create()]);
    tr.setSelection(TextSelection.create(tr.doc, pos + 2));
    return true;
  }).scrollIntoView().run();
}

/** Styl „Tytuł” / „Podtytuł” jako cecha akapitu (nie trafia do spisu treści). */
export const ParaStyle = Extension.create({
  name: 'paraStyle',
  addGlobalAttributes() {
    return [{ types: ['paragraph'], attributes: { pstyle: {
      default: null, keepOnSplit: false,
      parseHTML: (el) => el.getAttribute('data-pstyle'),
      renderHTML: (a) => (a.pstyle ? { 'data-pstyle': a.pstyle } : {}),
    } } }];
  },
});

/** Fragment tekstu składany w kolumnach (w Wordzie: sekcja ciągła, w LibreOffice: sekcja z kolumnami). */
export const Columns = Node.create({
  name: 'columns', group: 'block', content: 'block+', defining: true, isolating: true,
  addAttributes() { return { count: { default: 2, rendered: false }, gap: { default: 1.25, rendered: false }, line: { default: false, rendered: false } }; },
  parseHTML() { return [{ tag: 'div[data-columns]', getAttrs: (el) => {
    const e = el as HTMLElement;
    const number = (name:string, fallback:number) => {
      const raw=e.getAttribute(name)?.trim() ?? '';
      if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/.test(raw))return fallback;
      const n=Number(raw);return Number.isFinite(n)?n:fallback;
    };
    const count=number('data-count',2), gap=number('data-gap',1.25);
    return { count:Number.isInteger(count)?Math.min(3,Math.max(1,count)):2, gap:Math.max(0,Math.min(15,gap)), line:e.getAttribute('data-line')==='1' };
  } }]; },
  renderHTML({ node }) { return ['div', { 'data-columns': '', 'data-count': node.attrs.count, 'data-gap': node.attrs.gap, ...(node.attrs.line ? { 'data-line': '1' } : {}), class: 'cols-sec', style: `column-count:${node.attrs.count};column-gap:${node.attrs.gap}cm${node.attrs.line ? `;column-rule:${COLUMN_RULE}` : ''}` }, 0]; },
});

/** Włącza lub wyłącza linię między kolumnami we fragmencie z kursorem; null = kursor stoi poza takim fragmentem. */
export function toggleColumnLine(editor: Editor): boolean | null {
  if (!editor.isEditable || editor.isDestroyed) return null;
  const { $from } = editor.state.selection;
  for (let d = $from.depth; d > 0; d--) {
    const n = $from.node(d); if (n.type.name !== 'columns') continue;
    editor.view.dispatch(editor.state.tr.setNodeMarkup($from.before(d), undefined, { ...n.attrs, line: !n.attrs.line }));
    return !n.attrs.line;
  }
  return null;
}

/** Ustawia kolumny dla zaznaczonych bloków (1 = zdejmuje sekcję kolumnową). */
export function setColumns(editor: Editor, count: number, gap = 1.25): boolean {
  if (!editor.isEditable || editor.isDestroyed || !Number.isInteger(count) || count<1 || count>3 ||
      (count>1 && (!Number.isFinite(gap) || gap<0 || gap>15))) return false;
  const { state } = editor; const { $from, $to } = state.selection;
  // When both endpoints are in the same section, edit that section directly.
  // Do not mistake a cross-section selection for a selection of its first part.
  for (let d = $from.depth; d > 0; d--) {
    const n = $from.node(d);
    if (n.type.name !== 'columns') continue;
    if($to.depth>=d&&$to.before(d)===$from.before(d)){
      const pos = $from.before(d),tr=state.tr;
      if (count <= 1) tr.replaceWith(pos, pos + n.nodeSize, n.content);
      else if(n.attrs.count!==count||n.attrs.gap!==gap) tr.setNodeMarkup(pos, undefined, { ...n.attrs,count,gap });
      if(tr.docChanged)editor.view.dispatch(tr);
      return true;
    }
    // Crossing out of an imported nested section has no safe top-level
    // interpretation; leave the document untouched instead of nesting it.
    if(d>pageBase($from)+1)return false;
    break;
  }
  // Ctrl+A and top-level NodeSelection have depth 0. Their positions
  // already delimit the selected blocks, so calling before(1)/after(1)
  // would throw instead of formatting the selection.
  // Zaznaczenie w jednym fragmencie pionowym lub poziomym zostaje w tym fragmencie.
  const inside = pageBase($from), base = inside && $to.depth && $from.before(1) === $to.before(1) ? inside : 0;
  const from = $from.depth > base ? $from.before(base + 1) : $from.pos;
  const endBeforeNext = $to.depth===base+1 && $to.parent.isTextblock && $to.parentOffset===0 && $to.before(base+1)>from;
  const to = $to.depth > base ? endBeforeNext ? $to.before(base + 1) : $to.after(base + 1) : $to.pos;
  if (to<=from) return false;
  const parent=$from.node(base),start=state.doc.resolve(from).index(base),end=state.doc.resolve(to).index(base);
  const input:PMNode[]=[];for(let i=start;i<end;i++)input.push(parent.child(i));
  if(!input.length||count>1&&input.some(n=>n.type.name==='pageSection'))return false;
  const output:PMNode[]=[],pending:PMNode[]=[];
  let changed=false,invalid=false;
  const cls=state.schema.nodes.columns!;
  const flush=()=>{
    if(!pending.length)return;
    if(count===1)output.push(...pending);
    else{output.push(cls.create({count,gap},Fragment.fromArray([...pending])));changed=true;}
    pending.length=0;
  };
  for(const node of input){
    if(node.type.name==='pageBreak'){
      // Manual page breaks remain at the outer document level: Word/ODT
      // page breaks cannot be silently repurposed as column breaks.
      flush();output.push(node);continue;
    }
    if(node.type.name==='columns'){
      flush();
      if(count===1){node.content.forEach(n=>output.push(n));changed=true;}
      else if(node.attrs.count!==count||node.attrs.gap!==gap){output.push(node.type.create({...node.attrs,count,gap},node.content,node.marks));changed=true;}
      else output.push(node);
      continue;
    }
    if(count>1)node.descendants(n=>{
      if(n.type.name==='columns'||n.type.name==='pageBreak'){invalid=true;return false;}
      return true;
    });
    pending.push(node);
  }
  flush();
  if(invalid||!changed)return false;
  const replacement=Fragment.fromArray(output);
  if(!parent.canReplace(start,end,replacement))return false;
  editor.view.dispatch(state.tr.replaceWith(from,to,replacement));
  return true;
}


/** Tło i obramowanie komórek tabeli (atrybuty `bg` – kolor #rrggbb, `bd` – 'none' = bez obramowania). */
// External HTML clipboard values have no Paker data attributes. Convert
// only absolute CSS lengths; percentages, em and automatic sizes need layout.
function tableCssPoints(value:string):number|null{
  const v=value.trim();
  if(/^0(?:\.0+)?(?:px|pt|cm|mm|in|pc|q)?$/i.test(v))return 0;
  if(!/^(?:\d+(?:\.\d*)?|\.\d+)(?:px|pt|cm|mm|in|pc|q)$/i.test(v))return null;
  return sizeToPt(v);
}
function cssCellPadding(el:HTMLElement):CellPadding|null{
  const out:CellPadding={};
  for(const side of CELL_SIDES){
    const points=tableCssPoints(el.style.getPropertyValue('padding-'+side));
    if(points!==null){const v=paddingValue(Math.round(points*20));if(v!==null)out[side]=v;}
  }
  return Object.keys(out).length?out:null;
}
function cssCellBorders(el:HTMLElement):CellBorders|null{
  const out:CellBorders={};
  for(const side of CELL_SIDES){
    const prefix='border-'+side+'-',style=el.style.getPropertyValue(prefix+'style').trim().toLowerCase();
    const points=tableCssPoints(el.style.getPropertyValue(prefix+'width'));
    if(style==='none'||style==='hidden'||points===0){
      const edge=normalBorder({style:'none'});if(edge)out[side]=edge;continue;
    }
    const raw=el.style.getPropertyValue(prefix+'color').trim();
    // Native cell borders are opaque. Do not silently flatten a translucent CSS color.
    const color=!raw||raw.toLowerCase()==='currentcolor'?'auto':opaqueCssColor(raw);
    if(points===null||color===null)continue;
    const edge=normalBorder({style:style==='solid'?'single':style,size:Math.max(1,Math.round(points*8)),color});
    if(edge)out[side]=edge;
  }
  return Object.keys(out).length?out:null;
}
function htmlRowHeight(el:HTMLElement):number|null{
  const explicit=el.getAttribute('data-row-height');
  if(explicit!==null)return rowHeight(explicit);
  const css=el.style.height||el.style.minHeight;
  const legacy=el.getAttribute('height')?.trim()??'';
  const points=tableCssPoints(css||(/^\d+(?:\.\d+)?$/.test(legacy)?legacy+'px':legacy));
  return points===null?null:rowHeight(Math.round(points*20));
}
export const CellFormat = Extension.create({
  name: 'cellFormat',
  addGlobalAttributes() {
    return [{
      types: ['tableCell', 'tableHeader'],
      attributes: {
        valign:{default:null,parseHTML:(el:HTMLElement)=>cellVAlign(el.getAttribute('data-valign')||el.style.verticalAlign||el.getAttribute('valign')),
          renderHTML:(a:Record<string,unknown>)=>{const v=cellVAlign(a.valign);return v?{'data-valign':v,style:'vertical-align:'+(v==='center'?'middle':v)}:{}}},
        cellDirection:{default:null,parseHTML:(el:HTMLElement)=>cellDirection(el.getAttribute('data-cell-direction')||el.style.writingMode),
          renderHTML:(a:Record<string,unknown>)=>{const v=cellDirection(a.cellDirection);return v?{'data-cell-direction':v,style:'writing-mode:'+v}:{}}},
        cellPadding:{default:null,parseHTML:(el:HTMLElement)=>el.hasAttribute('data-cpad')?parsePadding(el.getAttribute('data-cpad')):cssCellPadding(el),
          renderHTML:(a:Record<string,unknown>)=>{const v=normalPadding(a.cellPadding);return v?{'data-cpad':paddingData(v),style:CELL_SIDES.filter(s=>v[s]!=null).map(s=>'padding-'+s+':'+v[s]!/20+'pt').join(';')}:{};}},
        cellBorders:{default:null,parseHTML:(el:HTMLElement)=>el.hasAttribute('data-cborder')?parseBorders(el.getAttribute('data-cborder')):cssCellBorders(el),
          renderHTML:(a:Record<string,unknown>)=>{const v=normalBorders(a.cellBorders);return v?{'data-cborder':bordersData(v),...(a.bd==='none'?{}:{style:CELL_SIDES.filter(s=>v[s]).map(s=>'border-'+s+':'+borderCss(v[s]!)).join(';')})}:{};}},
        bg: {
          default: null,
          parseHTML: (el: HTMLElement) => {
            const raw=el.hasAttribute('data-bg')?el.getAttribute('data-bg'):el.style.backgroundColor||el.getAttribute('bgcolor');
            const color=opaqueCssColor(raw);return color?(el.hasAttribute('data-bg')&&/^#[0-9a-f]{6}$/i.test(raw!)?raw:'#'+color):null;
          },
          renderHTML: (a: Record<string, any>) => { const color=typeof a.bg==='string'?opaqueCssColor(a.bg):null;const bg=color?(/^#[0-9a-f]{6}$/i.test(a.bg)?a.bg:'#'+color):null;return bg?{'data-bg':bg,style:'background-color:'+bg}:{}; },
        },
        bd: {
          default: null,
          parseHTML: (el: HTMLElement) => {
            const explicit = el.getAttribute('data-bd');
            if (explicit) return explicit;
            // Pasted HTML commonly expresses a borderless cell as CSS.
            // Preserve the legacy uniform borderless flag; mixed explicit
            // CSS sides are independently represented by cellBorders.
            const css = el.style;
            const absent = (style:string,width:string) =>
              /^(?:none|hidden)(?:\s+(?:none|hidden)){0,3}$/i.test(style.trim()) ||
              /^0(?:px|pt|cm|mm|in|pc|em|rem)?(?:\s+0(?:px|pt|cm|mm|in|pc|em|rem)?){0,3}$/i.test(width.trim());
            const noBorder = [
              [css.borderTopStyle,css.borderTopWidth],
              [css.borderRightStyle,css.borderRightWidth],
              [css.borderBottomStyle,css.borderBottomWidth],
              [css.borderLeftStyle,css.borderLeftWidth],
            ].every(([style,width])=>absent(style||css.borderStyle||(css.border==='none'?'none':''),width||css.borderWidth));
            return noBorder ? 'none' : null;
          },
          renderHTML: (a: Record<string, any>) => (a.bd === 'none' ? { 'data-bd': 'none', style: 'border-color:transparent' } : {}),
        },
      },
    },{types:['tableRow'],attributes:{
      rowHeight:{default:null,parseHTML:htmlRowHeight,
        renderHTML:(a:Record<string,unknown>)=>{const h=rowHeight(a.rowHeight);return h?{'data-row-height':h,style:'height:'+h/20+'pt'}:{}}},
      rowHeightMode:{default:null,parseHTML:(el:HTMLElement)=>htmlRowHeight(el)===null?null:el.getAttribute('data-row-height-mode')==='exact'?'exact':'minimum',
        renderHTML:(a:Record<string,unknown>)=>rowHeight(a.rowHeight)?{'data-row-height-mode':a.rowHeightMode==='exact'?'exact':'minimum'}:{}},
      rowSplit:{default:null,parseHTML:(el:HTMLElement)=>el.hasAttribute('data-row-split')?(el.getAttribute('data-row-split')==='1'?true:null):(el.style.getPropertyValue('break-inside')||el.style.getPropertyValue('page-break-inside')).trim().toLowerCase()==='auto'?true:null,
        renderHTML:(a:Record<string,unknown>)=>a.rowSplit===true?{'data-row-split':'1',style:'break-inside:auto'}:{}},
    }}];
  },
});


/** Obtaczanie tekstu wokół obrazu: `wrap` = 'left' | 'right' (obraz pływający) albo null (w tekście). */
export const ImageWrap = Extension.create({
  name: 'imageWrap',
  addGlobalAttributes() {
    return [{
      types: ['image'],
      attributes: {
        // Preserve the raster alternative of a native vector image across
        // the editor's JSON/HTML roundtrip without exposing it as a new image.
        svgFallback: {
          default:null,
          parseHTML:(el:HTMLElement)=>{
            const uri=el.getAttribute('data-svg-fallback');
            return uri&&uri.length<=44*1024*1024&&/^data:image\/(png|jpeg|gif|bmp);base64,[A-Za-z0-9+/=]+$/.test(uri)?uri:null;
          },
          renderHTML:(a:Record<string,any>)=>typeof a.svgFallback==='string'&&typeof a.src==='string'&&a.src.startsWith('data:image/svg+xml;')
            ? {'data-svg-fallback':a.svgFallback}:{},
        },
        wrap: {
          default: null,
          parseHTML: (el: HTMLElement) => {
            const raw = el.hasAttribute('data-wrap') ? el.getAttribute('data-wrap') :
              el.style.cssFloat || el.getAttribute('align');
            const side = raw?.trim().toLowerCase();
            return side === 'left' || side === 'right' ? side : null;
          },
          renderHTML: (a: Record<string, any>) => {
            const style: string[] = [];
            const floating = a.wrap === 'left' || a.wrap === 'right';
            if (floating) style.push(`float:${a.wrap}`, `margin:${a.wrap === 'left' ? '4px 14px 4px 0' : '4px 0 4px 14px'}`);
            const width = Number(a.width), height = Number(a.height);
            // The editor deliberately uses height:auto and max-width:100%.
            // Supply a preferred ratio for images with two explicit dimensions,
            // so a stretched imported image renders at that ratio even when
            // constrained by the page width. Otherwise keep its natural ratio.
            if (Number.isFinite(width) && width > 0 && Number.isFinite(height) && height > 0)
              style.push(`aspect-ratio:${width} / ${height}`);
            return { ...(floating ? { 'data-wrap': a.wrap } : {}), ...(style.length ? { style: style.join(';') } : {}) };
          },
        },
      },
    }];
  },
});


/** Styl numeracji listy numerowanej: null (1. a. i.), 'legal' (1. 1.1. 1.1.1.), 'outline' (I. A. 1. a.) + Tab/Shift+Tab zmieniają poziom. */
export const ListStyle = Extension.create({
  name: 'listStyle',
  addGlobalAttributes() {
    const lf = (ordered: boolean) => ({
      default: null,
      parseHTML: (el: HTMLElement) => { const l = parseLook(el.getAttribute('data-lf'), ordered); return l ? lookData(l) : null; },
      renderHTML: (a: Record<string, any>) => { const l = parseLook(a.lf, ordered); return l ? { 'data-lf': a.lf, style: lookCss(l, ordered), ...({ a: { 'data-lt': 'la' }, A: { 'data-lt': 'ua' }, i: { 'data-lt': 'lr' }, I: { 'data-lt': 'ur' } } as Record<string, object>)[a.type] ?? {}, ...(lookMulti(l) ? { 'data-lm': '1' } : {}) } : {}; },
    });
    return [{ types: ['bulletList'], attributes: { lf: lf(false) } }, {
      types: ['orderedList'], attributes: { lf: lf(true) },
    }, {
      types: ['orderedList'],
      attributes: {
        ls: {
          default: null,
          parseHTML: (el: HTMLElement) => (['legal', 'outline'].includes(el.getAttribute('data-ls') ?? '') ? el.getAttribute('data-ls') : null),
          renderHTML: (a: Record<string, any>) => (a.ls ? { 'data-ls': a.ls } : {}),
        },
      },
    }];
  },
  addKeyboardShortcuts() {
    return {
      Tab: () => (this.editor.isActive('listItem') ? this.editor.commands.sinkListItem('listItem') || true : false),
      'Shift-Tab': () => (this.editor.isActive('listItem') ? this.editor.commands.liftListItem('listItem') || true : false),
    };
  },
});


