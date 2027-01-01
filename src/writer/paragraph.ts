import { Extension, type Editor } from '@tiptap/core';
import { opaqueCssColor } from './css-color';
import { parseTabs, tabsData } from '../io/tabs-lists';
import { FLOW, PARA_DATA, PARA_KEYS, ParaFmt, ParaKind, paraCss, paraDefaults, parseLine } from '../io/para';

const INDENT_STEP = 1.25; // cm

// External HTML clipboard content uses CSS lengths rather than Paker's
// data attributes. Convert absolute CSS units; ignore relative lengths that
// require layout context. The editor's own data attributes remain authoritative.
const ptPerUnit: Record<string,number> = {pt:1,px:0.75,cm:72/2.54,mm:72/25.4,in:72,pc:12,q:72/101.6};
const round = (n:number, precision=100) => Math.round(n*precision)/precision;
function cssPoints(value:string):number|null {
  const match=/^([+-]?(?:\d+(?:\.\d*)?|\.\d+))(pt|px|cm|mm|in|pc|q)?$/i.exec(value.trim());
  if(!match)return null;
  const n=Number(match[1]), unit=match[2]?.toLowerCase();
  if(!unit)return n===0 ? 0 : null;
  const points=n*ptPerUnit[unit];
  return Number.isFinite(points) ? points : null;
}
function cssParagraphValue(el:HTMLElement,k:typeof PARA_KEYS[number]):string|number|null {
  if(k==='lineHeight'){
    const value=el.style.lineHeight.trim();
    const relative=/^(\d+(?:\.\d*)?|\.\d+)(%)?$/.exec(value);
    // paraCss translates Paker's line count to CSS using the factor 1.2.
    const line=relative ? String(round(Number(relative[1])/(relative[2]?120:1.2),1000))
      : (()=>{const points=cssPoints(value);return points!==null ? round(points)+'pt' : ''})();
    return parseLine(line) ? line : null;
  }
  const prop={spaceBefore:'margin-top',spaceAfter:'margin-bottom',indentLeft:'margin-left',indentRight:'margin-right',indentFirst:'text-indent'}[k];
  const points=cssPoints(el.style.getPropertyValue(prop));
  if(points===null || (k.startsWith('space')&&points<0))return null;
  return round(k.startsWith('space') ? points : points*2.54/72);
}


export const ParaFormat = Extension.create({
  name: 'paraFormat',
  addGlobalAttributes() {
    const attributes: Record<string, any> = {};
    for (const [key, attr] of Object.entries(FLOW)) {
      attributes[key] = {
        default: null, keepOnSplit: false,
        parseHTML: (el: HTMLElement) => {
          const v = el.getAttribute(attr);
          if(v !== null)return v === '1' ? true : v === '0' ? false : null;
          // Imported HTML often carries flow constraints in plain CSS.
          // Only the supported page constraints are translated into this model.
          if(key==='widowControl'){
            const values=[el.style.widows,el.style.orphans].filter(Boolean);
            return values.length?values.some(v=>Number(v)>1):null;
          }
          if(key==='contextualSpacing')return null;
          const css = (key==='keepNext' ?
            el.style.getPropertyValue('break-after') || el.style.getPropertyValue('page-break-after') :
            el.style.getPropertyValue('break-inside') || el.style.getPropertyValue('page-break-inside')).trim().toLowerCase();
          return css==='avoid' || css==='avoid-page' ? true : css==='auto' ? false : null;
        },
        renderHTML: (a: Record<string, unknown>) => a[key] == null ? {} : { [attr]: a[key] ? '1' : '0', ...(key==='widowControl'?{style:a[key]?'widows:2;orphans:2':'widows:1;orphans:1'}:{}) },
      };
    }
    attributes.tabs={default:null,keepOnSplit:true,parseHTML:(el:HTMLElement)=>{const t=parseTabs(el.getAttribute('data-tabs'));return t.length?tabsData(t):null;},
      renderHTML:(a:Record<string,unknown>)=>a.tabs?{'data-tabs':String(a.tabs)}:{}};
    attributes.nobold={default:null,keepOnSplit:true,parseHTML:(el:HTMLElement)=>el.getAttribute('data-nb')==='1'||null,
      renderHTML:(a:Record<string,unknown>)=>a.nobold===true?{'data-nb':'1'}:{}};
    attributes.direction={default:null,keepOnSplit:true,parseHTML:(el:HTMLElement)=>{
      const attr=el.getAttribute('dir')?.trim().toLowerCase();
      const css=el.style.direction.trim().toLowerCase();
      return attr==='rtl'||attr==='ltr'?attr:css==='rtl'||css==='ltr'?css:null;
    },renderHTML:(a:Record<string,unknown>)=>a.direction==='rtl'||a.direction==='ltr'?{dir:a.direction}:{}};
    attributes.pbg={default:null,keepOnSplit:true,parseHTML:(el:HTMLElement)=>{
      const v=el.hasAttribute('data-p-bg')?el.getAttribute('data-p-bg'):el.style.backgroundColor;
      const color=opaqueCssColor(v);return color?'#'+color:null;
    },renderHTML:(a:Record<string,unknown>)=>typeof a.pbg==='string'&&/^#[0-9a-f]{6}$/i.test(a.pbg)?{'data-p-bg':a.pbg,style:'background-color:'+a.pbg}:{}};
    for (const k of PARA_KEYS) {
      attributes[k] = {
        default: null, keepOnSplit: true,
        parseHTML: (el: HTMLElement) => {
          const v = el.getAttribute(PARA_DATA[k]);
          if (v == null) return cssParagraphValue(el,k);
          if (v.trim() === '') return null;
          if (k === 'lineHeight') return parseLine(v) ? v.trim() : null;
          const decimal = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/;
          return decimal.test(v.trim()) && Number.isFinite(Number(v)) ? Number(v) : null;
        },
        renderHTML: (a: Record<string, any>) => (a[k] == null ? {} : { [PARA_DATA[k]]: String(a[k]), style: paraCss(k, a[k]) }),
      };
    }
    return [{ types: ['paragraph', 'heading'], attributes }, { types: ['paragraph'], attributes: {
      sname: { default: null, keepOnSplit: true, parseHTML: (el: HTMLElement) => el.getAttribute('data-sname') || null, renderHTML: (a: Record<string, any>) => (a.sname ? { 'data-sname': String(a.sname) } : {}) },
    } }];
  },
  addKeyboardShortcuts() {
    return {
      'Mod-]': () => changeIndent(this.editor, 1),
      'Mod-[': () => changeIndent(this.editor, -1),
    };
  },
});

/** Ustawia cechy wszystkich akapitów i nagłówków w zaznaczeniu. `fn` zwraca zmiany dla danego bloku. */
export function setPara(editor: Editor, fn: (attrs: Record<string, any>) => ParaFmt): boolean {
  if (!editor.isEditable || editor.isDestroyed) return false;
  return editor.commands.command(({ tr, state, dispatch }) => {
    // A table's CellSelection has a separate range for every selected cell.
    // Using only selection.from/to silently formats just the primary cell.
    const visited = new Set<number>();
    for (const {$from, $to} of state.selection.ranges) state.doc.nodesBetween($from.pos, $to.pos, (node, pos) => {
      if (node.type.name !== 'paragraph' && node.type.name !== 'heading') return true;
      if (visited.has(pos)) return false;
      visited.add(pos);
      if (dispatch) {
        const patch = fn(node.attrs);
        if (Object.entries(patch).some(([key,value]) => !Object.is(node.attrs[key],value)))
          tr.setNodeMarkup(pos, undefined, { ...node.attrs, ...patch });
      }
      return false;
    });
    return true;
  });
}

/** Cechy pierwszego akapitu w zaznaczeniu, z uzupełnionymi wartościami domyślnymi. */
export function currentPara(editor: Editor): Required<{ [K in keyof ParaFmt]: NonNullable<ParaFmt[K]> }> {
  const selection=editor.state.selection;
  const ranges=[...selection.ranges].sort((a,b)=>a.$from.pos-b.$from.pos);
  const $from=ranges[0]?.$from??selection.$from;
  let node = $from.parent;
  // AllSelection and table selections can start at a structural node rather than a paragraph.
  if(node.type.name!=='paragraph'&&node.type.name!=='heading'){
    let found=false;
    for(const range of ranges){
      editor.state.doc.nodesBetween(range.$from.pos,range.$to.pos,(n)=>{
        if(found)return false;
        if(n.type.name==='paragraph'||n.type.name==='heading'){node=n;found=true;return false;}
        return true;
      });
      if(found)break;
    }
  }
  const kind: ParaKind = node.type.name === 'heading' ? (`h${node.attrs.level}` as ParaKind) : ((node.attrs.pstyle as ParaKind) ?? 'p');
  const d = paraDefaults(kind);
  for (const k of PARA_KEYS) if (node.attrs[k] != null) (d as any)[k] = node.attrs[k];
  return d;
}

/** Zwiększa lub zmniejsza wcięcie; w listach przenosi punkt o poziom. */
export function changeIndent(editor: Editor, dir: 1 | -1): boolean {
  if (!editor.isEditable || editor.isDestroyed) return false;
  const listType = editor.isActive('taskItem') ? 'taskItem' : editor.isActive('listItem') ? 'listItem' : null;
  if (listType) {
    return dir > 0 ? editor.commands.sinkListItem(listType) : editor.commands.liftListItem(listType);
  }
  return setPara(editor, (a) => {
    const current = a.indentLeft ?? 0;
    if (!Number.isFinite(current) || (dir > 0 && current >= 12) || (dir < 0 && current <= 0)) return {};
    const v = Math.min(12, Math.max(0, Math.round((current + dir * INDENT_STEP) * 100) / 100));
    return { indentLeft: v || null };
  });
}

