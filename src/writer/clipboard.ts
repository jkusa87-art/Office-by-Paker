import { DOMParser as ModelParser, Fragment, Slice, type ResolvedPos, type Node as PMNode } from '@tiptap/pm/model';
import { TableMap } from '@tiptap/pm/tables';
import { parseSeparated } from '../io/delimited';
import { esc } from '../io/util';
import { MISSING } from './fields';
import { eqPlain } from './equation';

/** Only infer a spreadsheet for rectangular, multi-row tabular data. */
export function calcTable(text: string): string | undefined {
  // Limit table inference before allocating a matrix or expanded HTML.
  // Large inputs remain available to the ordinary literal-text paste path.
  if (text.length > 4*1024*1024 || !text.includes('\t') || !/[\r\n]/.test(text)) return;
  let rows: string[][];
  try { rows = parseSeparated(text,'\t',50000); }
  catch { return undefined; } // Malformed tabular text remains available for literal paste.
  const width = rows[0]?.length;
  if (rows.length < 2 || width < 2 || rows.length * width > 50000 || rows.some(r => r.length !== width)) return;
  return '<table><tbody>' + rows.map(row => '<tr>' + row.map(value =>
    '<td><p>' + esc(value).replace(/\r\n?|\n/g,'<br>') + '</p></td>').join('') + '</tr>').join('') + '</tbody></table>';
}

export function parseClipboardText(text: string, context: ResolvedPos, plain: boolean) {
  const schema = context.doc.type.schema;
  const table = !plain && calcTable(text);
  if (table) {
    const container = document.createElement('div');
    container.innerHTML = table;
    return ModelParser.fromSchema(schema).parseSlice(container,{ preserveWhitespace:true,context });
  }
  const marks = context.marks();
  return Slice.maxOpen(Fragment.fromArray(text.split(/\r\n?|\n/).map(line =>
    schema.nodes.paragraph.create(null,line ? schema.text(line,marks) : undefined))));
}

/** Copy a live-content view for plain TSV, retaining revisions in the
 * rich HTML/source document. Empty paragraphs and table structure survive. */
function liveClipboardNode(node:PMNode):PMNode{
  const children:PMNode[]=[];let changed=false;
  node.forEach(child=>{
    if(child.isInline&&child.marks.some(mark=>mark.type.name==='deletion')){changed=true;return;}
    const live=child.childCount?liveClipboardNode(child):child;
    children.push(live);if(live!==child)changed=true;
  });
  return changed?node.copy(Fragment.fromArray(children)):node;
}

export function tableClipboardText(slice: Slice): string {
  const first = slice.content.firstChild;
  if (!first) return '';
  const role = first.type.spec.tableRole;
  const table = role === 'table' && slice.content.childCount === 1 ? first :
    role === 'row' ? first.type.schema.nodes.table.create(null,slice.content) : null;
  if (!table) return '';
  const map = TableMap.get(table);
  const rows: string[] = [];
  for (let r=0; r<map.height; r++) {
    const values: string[] = [];
    for (let c=0; c<map.width; c++) {
      const index = r*map.width+c, pos = map.map[index];
      // TableMap uses zero for a missing slot in a ragged imported table.
      // Position zero points to a row, not to a real cell.
      if(!pos){values.push('');continue;}
      if ((c && map.map[index-1] === pos) || (r && map.map[index-map.width] === pos)) {
        values.push(''); continue;
      }
      const raw = table.nodeAt(pos);
      const cell = raw?liveClipboardNode(raw):null;
      const text = cell?.textBetween(0,cell.content.size,'\n',node => {
        switch (node.type.name) {
          case 'hardBreak': return '\n';
          case 'seqField': return String(node.attrs.n ?? '');
          case 'xref': return String(node.attrs.text || MISSING);
          case 'mergeField': return `«${node.attrs.name ?? ''}»`;
          case 'equation': return eqPlain(String(node.attrs.src ?? ''));
          default: return node.type.spec.leafText?.(node) ?? '';
        }
      }) ?? '';
      values.push(/["\t\r\n]/.test(text) ? '"' + text.replace(/"/g,'""') + '"' : text);
    }
    rows.push(values.join('\t'));
  }
  // A trailing line break alone is only a record terminator in TSV.
  // Emit the last blank row explicitly, including a covered vertical merge.
  // Multi-column blank rows already carry their tab delimiters.
  if(map.width===1&&rows.length&&rows[rows.length-1]==='')rows[rows.length-1]='""';
  return rows.join('\n');
}

/** Calc still exports legacy font and alignment attributes in HTML. */
export function calcHtml(html: string): string {
  if (!/<table\b/i.test(html)) return html;
  const template = document.createElement('template');
  template.innerHTML = html;
  // Only actual ProseMirror metadata suppresses spreadsheet normalization.
  if(template.content.querySelector('[data-pm-slice]'))return html;
  const legacySizes = [0,10,13,16,18,24,32,48];
  for (const font of template.content.querySelectorAll<HTMLElement>('td font,th font')) {
    const span = document.createElement('span');
    // Inline CSS takes precedence over obsolete HTML presentational attributes.
    span.style.color = font.style.color || font.getAttribute('color') || '';
    // Assign through CSSOM rather than concatenate untrusted clipboard CSS.
    span.style.fontFamily = font.style.fontFamily || font.getAttribute('face') || '';
    const size = font.getAttribute('size')?.trim() ?? '';
    if (font.style.fontSize) span.style.fontSize=font.style.fontSize;
    else if (/^[1-7]$/.test(size)) span.style.fontSize = legacySizes[Number(size)] + 'px';
    else if (/^[+-]\d+$/.test(size)) {
      // HTML's legacy relative font size is relative to the default size 3.
      // Clamp to the seven legal sizes before indexing the conversion table.
      const relative = Math.max(1, Math.min(7, 3 + Number(size)));
      span.style.fontSize = legacySizes[relative] + 'px';
    }
    if (!span.style.color && !span.style.fontFamily && !span.style.fontSize) continue;
    while (font.firstChild) span.appendChild(font.firstChild);
    font.appendChild(span);
  }
  for (const cell of template.content.querySelectorAll<HTMLElement>('td,th')) {
    // Excel/Calc can set text properties on TD/TH and paragraphs rather than
    // spans. Materialize inherited CSS on the text runs recognized by the
    // editor, respecting more specific formatting on nested elements.
    const props = ['color','fontFamily','fontSize'] as const;
    type TextStyle = Partial<Record<typeof props[number],string>>;
    const values = (el:HTMLElement, inherited:TextStyle):TextStyle => {
      const current={...inherited};
      for(const p of props) {
        const value=el.style[p];
        if(value && value!=='inherit' && value!=='unset') current[p]=value;
      }
      return current;
    };
    // Table, row group and row can define inherited text properties too.
    // Stop at the containing table so a nested table is handled independently.
    const ancestors:HTMLElement[]=[];
    for(let parent=cell.parentElement;parent;parent=parent.parentElement){
      ancestors.unshift(parent);
      if(parent.tagName==='TABLE')break;
    }
    const base=values(cell,ancestors.reduce<TextStyle>((style,el)=>values(el,style),{}));
    {
      // Paragraphs and descendants may carry all the styling even when the
      // TD itself has none. Traverse them and only wrap styled text.
      const apply=(n:globalThis.Node, inherited:TextStyle)=>{
        if(n.nodeType===3 && n.nodeValue) {
          if(!props.some(p=>inherited[p]))return;
          const span=document.createElement('span');
          for(const p of props) if(inherited[p]) span.style[p]=inherited[p]!;
          if(!span.getAttribute('style')) return;
          n.parentNode?.insertBefore(span,n); span.appendChild(n);
          return;
        }
        if(!(n instanceof HTMLElement) || /^(TD|TH|TABLE|SCRIPT|STYLE|TEXTAREA)$/.test(n.tagName))return;
        const current=values(n,inherited);
        for(const child of Array.from(n.childNodes))apply(child,current);
      };
      for(const n of Array.from(cell.childNodes))apply(n,base);
    }
    // Calc/HTML may align the whole table, a row group or one row.
    // Nearest supported declaration wins; never inherit from an outer table.
    const alignment = (el:HTMLElement) => {
      const raw=(el.style.textAlign || el.getAttribute('align') || '').toLowerCase();
      return ['left','right','center','justify'].includes(raw)?raw:undefined;
    };
    const inherited = alignment(cell) ?? ancestors.reduce<string|undefined>((current,el)=>alignment(el)??current,undefined);
    if (inherited && !cell.querySelector('p,div,table,ul,ol,h1,h2,h3,h4,h5,h6') && cell.firstChild) {
      const p = document.createElement('p');
      while (cell.firstChild) p.appendChild(cell.firstChild);
      cell.appendChild(p);
    }
    for (const child of Array.from(cell.children)) {
      if (!(child instanceof HTMLElement)) continue;
      // A simple DIV in HTML clipboard cells is a paragraph, not a nested layout.
      // Preserve the explicit alignment and other inline attributes when converting.
      if (child.tagName === 'DIV' && !child.querySelector('p,div,table,ul,ol,h1,h2,h3,h4,h5,h6,blockquote,pre,section,article,hr')) {
        const p = document.createElement('p');
        for (const attr of Array.from(child.attributes)) p.setAttribute(attr.name,attr.value);
        const explicit = child.getAttribute('align')?.toLowerCase();
        if (!p.style.textAlign && explicit && ['left','right','center','justify'].includes(explicit)) p.style.textAlign = explicit;
        if (!p.style.textAlign && inherited) p.style.textAlign = inherited;
        while (child.firstChild) p.appendChild(child.firstChild);
        child.replaceWith(p);
      } else if (/^(P|H[1-6])$/.test(child.tagName) && !child.style.textAlign) {
        const explicit = child.getAttribute('align')?.toLowerCase();
        if (explicit && ['left','right','center','justify'].includes(explicit)) child.style.textAlign = explicit;
        else if (inherited) child.style.textAlign = inherited;
      }
    }
  }
  return template.innerHTML;
}

