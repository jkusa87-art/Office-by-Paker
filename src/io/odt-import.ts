import { normalizeNoteSettings, noteFormatFromOdf, noteRestartFromOdf, notePositionFromOdf, type NoteKind } from './note-format';
import { tableAlign, tableWidthValue, tablePreferredPercent, tableTwips, tableLayoutHtml, type TableLayout } from './table-layout';
import { CELL_SIDES, cellVAlign, cellDirection, ODT_CELL_PADDING, paddingValue, paddingData, normalBorder, customBorders, bordersData, rowHeight, type CellPadding, type CellBorders, type CellBorder } from './table-format';
import { parseOfficeXml, internalPartPath } from './office-xml';
import { MATHML, mathmlToLinear } from './mathml';
import { eqPlain } from '../writer/equation';
import { packageImage } from './package-image';
import { widthAttr } from './util';
// Import ODT (OpenDocument Text) -> HTML dla edytora.
import PakerZip from './paker-zip.mjs';
import { chartFromOdf, controlFromOdt, odtLen, paraBorderFrom, shapeFromOdt } from './odt-objects';
import type { ChartNode } from './word-objects';
import { Flow, flowData, ParaFmt, ParaKind, paraDefaults, diffPara, paraData } from './para';
import { esc, firstFontFamily } from './util';
import { runHtml, styledRunHtml, type RunProps, safeUnderline, safeUnderlineInk, safeSpacing, safeScale, safeLanguage, safeEmphasis } from './writer-run';

const NS_TEXT = 'urn:oasis:names:tc:opendocument:xmlns:text:1.0';
function spaceCount(el: Element): number {
  const count = Number(el.getAttributeNS(NS_TEXT, 'c') ?? '1');
  return Number.isSafeInteger(count) && count > 0 && count <= 65536 ? count : 1;
}

function noteText(root: Element, single = false): string {
  function read(node: Node): string {
    if (node.nodeType === 3) return (node.nodeValue ?? '').replace(/[ \r\n\t]+/g, ' ');
    if (node.nodeType !== 1) return '';
    const el = node as Element;
    if (el.namespaceURI === NS_TEXT) {
      if (el.localName === 's') return ' '.repeat(spaceCount(el));
      if (el.localName === 'tab') return '\t';
      if (el.localName === 'line-break') return '\n';
    }
    return Array.from(node.childNodes, read).join('');
  }
  if (single) return read(root);
  // Notes and annotations can contain styled headings and paragraphs in
  // lists or tables. Keep document order and do not duplicate nested text.
  const paragraph=(n:Element)=>n.namespaceURI===NS_TEXT&&(n.localName==='p'||n.localName==='h');
  return Array.from(root.getElementsByTagNameNS(NS_TEXT,'*'))
    .filter(n=>{
      if(!paragraph(n))return false;
      for(let a=n.parentElement;a&&a!==root;a=a.parentElement)if(paragraph(a))return false;
      return true;
    }).map(read).join('\n');
}

const NS_STYLE = 'urn:oasis:names:tc:opendocument:xmlns:style:1.0';
const NS_FO = 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0';
const NS_TABLE = 'urn:oasis:names:tc:opendocument:xmlns:table:1.0';
const NS_DRAW = 'urn:oasis:names:tc:opendocument:xmlns:drawing:1.0';
const NS_SVG = 'urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0';
const NS_XLINK = 'http://www.w3.org/1999/xlink';

type OdtPara = ParaFmt & Flow & {pbg?:string|null;pbd?:string|null;tabs?:TabStop[]};
interface StyleDef { para: OdtPara; breakBefore?: boolean; breakAfter?: boolean; name: string; family: string; display?: string; auto?: boolean; parent?: string; align?: string; rtl?: boolean; run: RunProps; sizePercent?: number }

function kids(el: Element): Element[] {
  const out: Element[] = [];
  for (let c = el.firstElementChild; c; c = c.nextElementSibling) out.push(c);
  return out;
}
const is = (el: Element, ns: string, name: string) => el.namespaceURI === ns && el.localName === name;

function cm(v: string | null): number | null {
  const match = /^([+-]?(?:\d+(?:\.\d*)?|\.\d+))\s*(cm|mm|in|pt|pc|px)$/.exec(v?.trim() ?? '');
  if (!match) return null;
  const scale: Record<string, number> = { cm: 1, mm: .1, in: 2.54, pt: 2.54 / 72, pc: 2.54 / 6, px: 2.54 / 96 };
  const n = Number(match[1]) * scale[match[2]];
  return Number.isFinite(n) ? n : null;
}

function relativeFontSize(size: string | undefined, percent: number): string | undefined {
  const base = cm(size ?? '11pt');
  const pt = (base ?? (11 * 2.54 / 72)) / 2.54 * 72 * percent / 100;
  return Number.isFinite(pt) && pt > 0 ? `${Number(pt.toPrecision(12))}pt` : undefined;
}

function toPx(v: string | null): number | null {
  const n = cm(v);
  return n != null && n >= 0 ? Math.round(n * 96 / 2.54) : null;
}

import { bulletText, defaultLeft, hfRich, isDefaultLook, lookAttr, PAGE_TOKEN, safeLeader, safePageBorder, tabsData, TOTAL_TOKEN, type ListLook, type PageBorder, type TabStop } from './tabs-lists';
import { sectionSetup, sectionTag, PageSetup, defaultPage, normalizePage, safePageNum, safePageStart, pageFormatFromOdf, type PageNumFormat } from './page';

/** Odstępy (pt), interlinia i wcięcia (cm) zapisane w style:paragraph-properties. */
function odtPara(pp: Element | undefined): OdtPara {
  const f: OdtPara = {};
  if (!pp) return f;
  const next = pp.getAttributeNS(NS_FO, 'keep-with-next'), lines = pp.getAttributeNS(NS_FO, 'keep-together');
  if (next) f.keepNext = next === 'always';
  if (lines) f.keepLines = lines === 'always';
  const w=pp.getAttributeNS(NS_FO,'widows'),o=pp.getAttributeNS(NS_FO,'orphans');
  if(w!=null||o!=null)f.widowControl=(w==null||Number(w)>1)||(o==null||Number(o)>1);
  const contextual=pp.getAttributeNS(NS_STYLE,'contextual-spacing')??pp.getAttributeNS('urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0','contextual-spacing');
  if(contextual!=null)f.contextualSpacing=contextual==='true'||contextual==='1';
  const stops=kids(pp).find(c=>is(c,NS_STYLE,'tab-stops'));
  if(stops)f.tabs=kids(stops).filter(c=>is(c,NS_STYLE,'tab-stop')).flatMap((t):TabStop[]=>{
    const pos=cm(t.getAttributeNS(NS_STYLE,'position')),type=t.getAttributeNS(NS_STYLE,'type')??'left';if(pos==null)return [];
    const style=t.getAttributeNS(NS_STYLE,'leader-style'),mark=t.getAttributeNS(NS_STYLE,'leader-text')??'';
    const leader=safeLeader(style&&style!=='none'?(mark==='-'?'hyphen':mark==='_'||mark===' '?'underscore':'dot'):undefined);
    return [{pos,kind:type==='center'||type==='right'?type:type==='char'?'decimal':'left',...(leader?{leader}:{})}];
  });
  const bg=pp.getAttributeNS(NS_FO,'background-color');
  if(bg==='transparent')f.pbg=null;else if(bg&&/^#[0-9a-f]{6}$/i.test(bg))f.pbg=bg.toLowerCase();
  const border=paraBorderFrom(pp);if(border!==undefined)f.pbd=border;
  const pt = (v: number) => Math.round((v / 2.54) * 72 * 10) / 10;
  const side = (n: string) => cm(pp.getAttributeNS(NS_FO, `margin-${n}`) || pp.getAttributeNS(NS_FO, 'margin'));
  const top = side('top'), bottom = side('bottom'), left = side('left'), right = side('right'), first = cm(pp.getAttributeNS(NS_FO, 'text-indent'));
  if (top != null) f.spaceBefore = pt(top);
  if (bottom != null) f.spaceAfter = pt(bottom);
  if (left != null) f.indentLeft = left;
  if (right != null) f.indentRight = right;
  if (first != null) f.indentFirst = first;
  const lh = pp.getAttributeNS(NS_FO, 'line-height');
  const atLeast = cm(pp.getAttributeNS(NS_STYLE, 'line-height-at-least'));
  const percent = /^([0-9]+(?:\.[0-9]*)?|\.[0-9]+)%$/.exec(lh?.trim() ?? '');
  if (percent && Number.isFinite(Number(percent[1])) && Number(percent[1]) > 0) f.lineHeight = String(Number((Number(percent[1])/100).toPrecision(12)));
  else if (lh === 'normal') f.lineHeight = '1';
  else if (cm(lh ?? null) != null) f.lineHeight = `${Number((cm(lh)!/2.54*72).toPrecision(12))}pt`;
  else if (atLeast != null) f.lineHeight = `min${Number((atLeast/2.54*72).toPrecision(12))}pt`;
  return f;
}

export async function importOdt(data: ArrayBuffer | Uint8Array): Promise<{ html: string; page?: PageSetup }> {
  const zip = await PakerZip.loadAsync(data);
  const parse = parseOfficeXml;
  const contentStr = await zip.file('content.xml')?.async('string');
  if (!contentStr) throw new Error('To nie jest poprawny plik ODT (brak content.xml).');
  const stylesStr = await zip.file('styles.xml')?.async('string');
  const content = parse(contentStr);
  const officeNS = 'urn:oasis:names:tc:opendocument:xmlns:office:1.0';
  const root = content.documentElement;
  const bodies = kids(root).filter(el => is(el, officeNS, 'body'));
  const texts = bodies.length === 1 ? kids(bodies[0]).filter(el => is(el, officeNS, 'text')) : [];
  if (root.namespaceURI !== officeNS || !['document-content','document'].includes(root.localName) || texts.length !== 1)
    throw new Error('Uszkodzony plik ODT (brak prawidłowej treści dokumentu).');
  const body = texts[0];

  const styles = new Map<string, StyleDef>();
  let defaultRun: RunProps = {};
  let defaultAlign: string | undefined;
  let defaultRtl=false;
  const textStyles = new Map<string, StyleDef>();
  const masterNames = new Map<string,string>();
  const pageStarts=new Map<string,number>();
  const sectionStyles = new Map<string, Element>();
  const graphicEls = new Map<string, Element>();
  /** Właściwość stylu graficznego (albo tekstu w nim) razem z dziedziczeniem. */
  const graphicProp = (name: string | null, ns: string, attr: string, part = 'graphic-properties'): string | null => {
    const seen = new Set<string>();
    while (name && !seen.has(name)) { seen.add(name); const st = graphicEls.get(name); if (!st) return null; const v = kids(st).find((c) => is(c, NS_STYLE, part))?.getAttributeNS(ns, attr); if (v) return v; name = st.getAttributeNS(NS_STYLE, 'parent-style-name'); }
    return null;
  };
  let boxes: { html: string; own: boolean }[] = [], controlN = 0;
  /** Pole tekstowe lub kształt; akapity w środku zostają edytowalne. */
  const shapeHtml = async (el: Element): Promise<boolean> => {
    const st = el.getAttributeNS(NS_DRAW, 'style-name'), s = shapeFromOdt(el, (ns, n) => graphicProp(st, ns, n), graphicProp(st, NS_FO, 'color', 'text-properties')); if (!s) return false;
    const outer = boxes; boxes = [];
    const inner = await blocks(kids(el).find((c) => is(c, NS_DRAW, 'text-box')) ?? el), nested = boxes.map((b) => b.html).join(''); boxes = outer;
    boxes.push({ own: s.wrap === 'none', html: `<div data-shape="${esc(JSON.stringify(s))}">${inner || '<p></p>'}</div>` + nested }); return true;
  };
  const graphicStyles = new Map<string, { parent?: string; wrap?: string; pos?: string }>();
  const resolveGraphic = (name: string | null) => {
    const chain: { wrap?: string; pos?: string }[] = [], seen = new Set<string>();
    while (name && !seen.has(name)) {
      seen.add(name); const item = graphicStyles.get(name); if (!item) break;
      chain.push(item); name = item.parent ?? null;
    }
    return Object.assign({}, ...chain.reverse()) as { wrap?: string; pos?: string };
  };
  const columnStyles = new Map<string, { width?: number; relative?:number; parent?: string }>();
  const tableStyles = new Map<string,{width?:number;parent?:string;master?:string;layout:TableLayout}>();
  const resolveTableLayout=(name:string):TableLayout=>{
    const seen=new Set<string>(),chain:TableLayout[]=[];
    while(name&&!seen.has(name)){
      seen.add(name);const t=tableStyles.get(name);if(!t)break;
      chain.push(t.layout);name=t.parent??'';
    }
    return Object.assign({},...chain.reverse());
  };
  const tableWidth = (name:string):number=>{
    const seen=new Set<string>();
    while(name&&!seen.has(name)){
      seen.add(name);const st=tableStyles.get(name);if(!st)break;
      if(st.width!==undefined)return st.width;name=st.parent??'';
    }
    return 0;
  };
  const relativeColumnWidth=(name:string):number=>{
    const seen=new Set<string>();
    while(name&&!seen.has(name)){
      seen.add(name);const st=columnStyles.get(name);if(!st)break;
      if(st.relative!==undefined)return st.relative;name=st.parent??'';
    }
    return 0;
  };
  const columnWidth = (name: string): number => {
    const seen=new Set<string>();
    while(name&&!seen.has(name)){
      seen.add(name);const col=columnStyles.get(name);if(!col)break;
      if(col.width!==undefined)return col.width;
      name=col.parent??'';
    }
    return 0;
  };
  const borderSides=['top','right','bottom','left'] as const;
  type BorderSide=typeof borderSides[number];
  type CellStyle = { bg?: string | null; bd?: boolean; edges?:Partial<Record<BorderSide,boolean>>; parent?: string;
    valign?:'top'|'center'|'bottom';direction?:'vertical-rl'|'horizontal-tb';padding?:CellPadding;borders?:CellBorders };
  const measure=(v:string|null):number|null=>{const n=cm(v);return n==null?null:Math.round(n*1440/2.54);};
  const parseCellBorder=(v:string|null):CellBorder|null=>{
    if(!v)return null;if(v==='none'||v==='hidden')return normalBorder({style:'none'});
    const parts=v.trim().split(/\s+/),style=parts.find(x=>['solid','double','dashed','dotted'].includes(x));
    const color=parts.find(x=>/^#[0-9a-f]{6}$/i.test(x));
    const width=parts.map(x=>cm(x)).find(n=>n!=null);
    if(!style||width==null)return null;
    return normalBorder({style:style==='solid'?'single':style,size:Math.round(width*72/2.54*8),color:color?.slice(1)??'auto'});
  };
  type RowStyle={parent?:string;height?:number;mode?:'exact'|'minimum';split?:boolean};
  const rowStyles=new Map<string,RowStyle>();
  const resolveRow=(name:string):RowStyle=>{
    const seen=new Set<string>(),chain:RowStyle[]=[];
    while(name&&!seen.has(name)){seen.add(name);const st=rowStyles.get(name);if(!st)break;chain.push(st);name=st.parent??'';}
    return Object.assign({},...chain.reverse());
  };
  const cellStyles = new Map<string, CellStyle>();
  let defaultCell:CellStyle={};
  const resolveCell = (name: string): CellStyle => {
    const chain: CellStyle[] = [], seen = new Set<string>();
    while (name && !seen.has(name)) {
      seen.add(name);
      const item = cellStyles.get(name);
      if (!item) break;
      chain.push(item); name = item.parent ?? '';
    }
    const inherited=[defaultCell,...chain.reverse()];
    const result:CellStyle=Object.assign({},...inherited);
    const edges:Partial<Record<BorderSide,boolean>>=Object.assign({},...inherited.map(st=>st.edges));
    result.bd=borderSides.every(side=>edges[side]===true);
    result.padding=Object.assign({},...inherited.map(st=>st.padding));
    result.borders=Object.assign({},...inherited.map(st=>st.borders));
    return result;
  };
  const listLevels = new Map<string,Map<number,Element>>();
  const listEnds = new Map<string,{next:number; style:string}>();
  const numberedEnds = new Map<string,number>();
  const lastNumbers = new Map<string,number>();
  const startOf = (node?: Element) => {
    const raw = node?.getAttributeNS(NS_TEXT,'start-value');
    const n = Number(raw);
    return raw && Number.isSafeInteger(n) && n >= 0 ? n : undefined;
  };
  const listLsMap = new Map<string, string>();

  const fontFaces = (doc: Document): Map<string,string> => {
    const faces = new Map<string,string>();
    for (const face of Array.from(doc.getElementsByTagNameNS(NS_STYLE,'font-face'))) {
      const name = face.getAttributeNS(NS_STYLE,'name');
      const family = face.getAttributeNS(NS_SVG,'font-family');
      if (name && family?.trim()) faces.set(name,family);
    }
    return faces;
  };
  const shared = stylesStr ? parse(stylesStr) : undefined;
  const sharedFaces = shared ? fontFaces(shared) : new Map<string,string>();
  const collect = (root: Document, faces: Map<string,string>) => {
    for (const st of [...Array.from(root.getElementsByTagNameNS(NS_STYLE, 'style')), ...Array.from(root.getElementsByTagNameNS(NS_STYLE, 'default-style'))]) {
      const name = st.getAttributeNS(NS_STYLE, 'name') ?? '';
      const paragraphDefault = st.localName === 'default-style' && st.getAttributeNS(NS_STYLE, 'family') === 'paragraph';
      const cellDefault=st.localName==='default-style'&&st.getAttributeNS(NS_STYLE,'family')==='table-cell';
      if (!name && !paragraphDefault && !cellDefault) continue;
      const pageProperties=kids(st).find(c=>is(c,NS_STYLE,'paragraph-properties')||is(c,NS_STYLE,'table-properties'));
      const pageStart=pageProperties?.getAttributeNS(NS_STYLE,'page-number');
      if(pageStart&&/^\d+$/.test(pageStart))pageStarts.set(name,safePageStart(pageStart));
      if (st.getAttributeNS(NS_STYLE, 'family') === 'section') sectionStyles.set(name, st);
      if (st.getAttributeNS(NS_STYLE, 'family') === 'graphic') {
        graphicEls.set(name, st);
        const gp = kids(st).find(c => is(c, NS_STYLE, 'graphic-properties'));
        const wrap = gp?.getAttributeNS(NS_STYLE, 'wrap'), pos = gp?.getAttributeNS(NS_STYLE, 'horizontal-pos');
        graphicStyles.set(name, { parent: st.getAttributeNS(NS_STYLE, 'parent-style-name') ?? undefined, ...(wrap ? { wrap } : {}), ...(pos ? { pos } : {}) });
      }
      if(st.getAttributeNS(NS_STYLE,'family')==='table-column'){
        const column=kids(st).find(c=>is(c,NS_STYLE,'table-column-properties'));
        const width=toPx(column?.getAttributeNS(NS_STYLE,'column-width')??null);
        const ratio=/^([0-9]+(?:\.[0-9]+)?)\*$/.exec(column?.getAttributeNS(NS_STYLE,'rel-column-width')?.trim()??'');
        const relative=ratio?Number(ratio[1]):0;
        columnStyles.set(name,{parent:st.getAttributeNS(NS_STYLE,'parent-style-name')??undefined,...(width!=null&&width>0?{width}:{}),
          ...(Number.isFinite(relative)&&relative>0?{relative}:{})});
      }
      if(st.getAttributeNS(NS_STYLE,'family')==='table'){
        const tp=kids(st).find(c=>is(c,NS_STYLE,'table-properties'));
        const width=toPx(tp?.getAttributeNS(NS_STYLE,'width')??null);
        const a=(ns:string,key:string)=>tp?.getAttributeNS(ns,key)??null;
        const pct=tablePreferredPercent(a(NS_STYLE,'rel-width'));
        const fixed=tableWidthValue(measure(a(NS_STYLE,'width')),'fixed');
        const align=a(NS_TABLE,'align');
        const margin=(side:string)=>tableTwips(measure(a(NS_FO,'margin-'+side)??a(NS_FO,'margin')));
        const writing=a(NS_STYLE,'writing-mode');
        const keep=a(NS_FO,'keep-with-next'),split=a(NS_STYLE,'may-break-between-rows');
        const layout:TableLayout={
          ...(align!=null?{tableAlign:tableAlign(align==='margins'?'left':align)}:{}),
          ...(pct!=null?{tableWidthMode:'percent',tableWidth:pct}:fixed!=null?{tableWidthMode:'fixed',tableWidth:fixed}:{}),
          ...(margin('left')!=null?{tableIndent:margin('left')}:{}),
          ...(margin('top')!=null?{tableBefore:margin('top')}:{}),
          ...(margin('bottom')!=null?{tableAfter:margin('bottom')}:{}),
          ...(writing!=null?{tableRTL:writing==='rl-tb'}:{}),
          ...(keep!=null?{tableKeepNext:keep==='always' || keep==='true'}:{}),
          ...(split!=null?{tableKeepTogether:split==='false' || split==='0'}:{}),
        };
        tableStyles.set(name,{parent:st.getAttributeNS(NS_STYLE,'parent-style-name')??undefined,master:st.getAttributeNS(NS_STYLE,'master-page-name')??undefined,...(width!=null&&width>0?{width}:{}),layout});
      }
      if(st.getAttributeNS(NS_STYLE,'family')==='table-row'){
        const prop=kids(st).find(c=>is(c,NS_STYLE,'table-row-properties'));
        const height=rowHeight(measure(prop?.getAttributeNS(NS_STYLE,'row-height')??null));
        const min=rowHeight(measure(prop?.getAttributeNS(NS_STYLE,'min-row-height')??null));
        const keep=prop?.getAttributeNS(NS_FO,'keep-together');
        rowStyles.set(name,{parent:st.getAttributeNS(NS_STYLE,'parent-style-name')??undefined,
          ...(height?{height,mode:'exact' as const}:min?{height:min,mode:'minimum' as const}:{}),
          ...(keep?{split:keep==='auto'}:{})});
      }
      if (st.getAttributeNS(NS_STYLE, 'family') === 'table-cell') {
        const cp = kids(st).find((c) => is(c, NS_STYLE, 'table-cell-properties'));
        const b = cp?.getAttributeNS(NS_FO, 'background-color');
        const border = cp?.getAttributeNS(NS_FO, 'border');
        const item: CellStyle = { parent: st.getAttributeNS(NS_STYLE, 'parent-style-name') ?? undefined };
        if (b === 'transparent') item.bg = null;
        else if (b && /^#[0-9a-f]{6}$/i.test(b)) item.bg = b.toLowerCase();
        const edges:Partial<Record<BorderSide,boolean>>={};
        if(border)for(const side of borderSides)edges[side]=border==='none';
        for(const side of borderSides){
          const value=cp?.getAttributeNS(NS_FO,'border-'+side);
          if(value)edges[side]=value==='none';
        }
        item.edges=edges;
        const va=cellVAlign(cp?.getAttributeNS(NS_STYLE,'vertical-align'));
        if(va)item.valign=va;
        const mode=cp?.getAttributeNS(NS_STYLE,'writing-mode');
        const direction=cellDirection(mode==='tb-rl'||mode==='tb'?'vertical-rl':mode==='lr-tb'||mode==='lr'?'horizontal-tb':null);
        if(direction)item.direction=direction;
        const padding:CellPadding={},borders:CellBorders={};
        for(const k of CELL_SIDES){
          const n=paddingValue(measure(cp?.getAttributeNS(NS_FO,'padding-'+k)??cp?.getAttributeNS(NS_FO,'padding')??null));
          if(n!=null)padding[k]=n;
          const b=parseCellBorder(cp?.getAttributeNS(NS_FO,'border-'+k)??border??null);
          if(b)borders[k]=b;
        }
        item.padding=padding;item.borders=borders;
        if(cellDefault)defaultCell=item;else cellStyles.set(name, item);
      }
      const run: RunProps = {};
      let sizePercent: number | undefined;
      const tp = kids(st).find((c) => is(c, NS_STYLE, 'text-properties'));
      if (tp) {
        const a = (n: string, ns = NS_FO) => tp.getAttributeNS(ns, n);
        const weight = a('font-weight');
        if (weight && /^(bold|normal|[1-9]00)$/.test(weight)) run.b = weight === 'bold' || Number(weight) >= 600;
        const slant = a('font-style');
        if (slant && /^(italic|oblique|normal)$/.test(slant)) run.i = slant !== 'normal';
        const us = a('text-underline-style', NS_STYLE);
        const ut=a('text-underline-type',NS_STYLE);
        if(us||ut){run.u=us!=='none'&&ut!=='none';run.underlineKind=run.u?safeUnderline(ut==='double'?'double':us==='solid'?'single':us):undefined;}
        const ui=a('text-underline-color',NS_STYLE);if(ui!==null)run.underlineColor=safeUnderlineInk(ui);
        const ls = a('text-line-through-style', NS_STYLE),lt=a('text-line-through-type',NS_STYLE);
        if(ls||lt){run.s=ls!=='none'&&lt!=='none';run.doubleStrike=run.s&&lt==='double';}
        const cap=a('text-transform'),variant=a('font-variant');
        if(cap==='uppercase')run.caps='all';else if(variant==='small-caps')run.caps='small';else if(cap!==null||variant!==null)run.caps=undefined;
        const spacing=a('letter-spacing');
        if(spacing!==null){const value=spacing==='normal'?0:cm(spacing);if(value!==null)run.spacing=safeSpacing(Number((value*72/2.54).toPrecision(12)));}
        const tag=a('rfc-language-tag',NS_STYLE),lang=a('language'),country=a('country');
        if(tag!==null||lang!==null)run.language=safeLanguage(tag??(lang&&lang!=='none'?lang+(country&&country!=='none'?'-'+country:''):''));
        const scale=a('text-scale',NS_STYLE);if(scale!==null&&/^\d+(?:\.\d+)?%$/.test(scale))run.scale=safeScale(scale.slice(0,-1));
        const em=a('text-emphasize',NS_STYLE);
        if(em!==null){const [kind,position]=em.trim().split(/\s+/);run.emphasis=safeEmphasis(kind==='accent'?'comma':kind==='dot'&&position==='below'?'underDot':kind);}
        const kern=a('letter-kerning',NS_STYLE);if(kern==='true'||kern==='false')run.kerning=kern==='true'?0:'off';
        const tpos = a('text-position', NS_STYLE);
        if (tpos) {
          const n = tpos.startsWith('super') ? 1 : tpos.startsWith('sub') ? -1 : parseFloat(tpos);
          if (Number.isFinite(n)) { run.sup = n > 0; run.sub = n < 0; }
        }
        const c = a('color');
        if (a('use-window-font-color', NS_STYLE) === 'true') run.color = undefined;
        else if (c && /^#[0-9a-f]{6}$/i.test(c)) run.color = c.toLowerCase();
        const bg = a('background-color');
        if (bg === 'transparent') run.bg = undefined;
        else if (bg && /^#[0-9a-f]{6}$/i.test(bg)) run.bg = bg.toLowerCase();
        const fs = a('font-size');
        const relative = /^\s*(\d+(?:\.\d+)?|\.\d+)%\s*$/.exec(fs ?? '');
        if (relative && Number.isFinite(Number(relative[1])) && Number(relative[1]) > 0) sizePercent = Number(relative[1]);
        const sizeCm = cm(fs);
        if (fs && sizeCm != null && sizeCm > 0) {
          // ODF permits all absolute length units, not only pt and px.
          const pt = (sizeCm / 2.54) * 72;
          if (/^\d+(?:\.\d+)?(?:pt|px)$|^\.\d+(?:pt|px)$/.test(fs)) run.size = fs;
          else if (Number.isFinite(pt) && pt > 0) run.size = `${Number(pt.toPrecision(12))}pt`;
        }
        // ODF style:font-name is an identifier, not necessarily an installed font.
        const fontName = a('font-name', NS_STYLE);
        const ff = a('font-family') ?? (fontName ? faces.get(fontName) : null);
        if (ff) run.font = firstFontFamily(ff);
        else if(fontName) run.font=fontName;
      }
      const pp = kids(st).find((c) => is(c, NS_STYLE, 'paragraph-properties'));
      const align = pp?.getAttributeNS(NS_FO, 'text-align') ?? undefined;
      const mode=pp?.getAttributeNS(NS_STYLE,'writing-mode');
      const rtl=mode==='rl-tb'||mode==='rl'?true:mode==='lr-tb'||mode==='lr'?false:undefined;
      if (paragraphDefault) {
        if (sizePercent !== undefined) {
          const resolved = relativeFontSize(defaultRun.size,sizePercent);
          if (resolved) run.size = resolved;
        }
        // The native Writer normal typography is represented without explicit marks.
        if (run.font === 'Calibri') run.font = undefined;
        if (run.size === '11pt') run.size = undefined;
        // The exporter writes pl-PL as the ordinary document default; do
        // not turn that implicit default into a mark on every text run. Explicit
        // text/paragraph styles (including an explicitly chosen pl-PL) still
        // retain their language; other document default languages remain visible.
        if (run.language === 'pl-PL') run.language = undefined;
        defaultRun = { ...defaultRun, ...run }; if (align) defaultAlign = align; if(rtl!==undefined) defaultRtl=rtl; continue;
      }
      const family = st.getAttributeNS(NS_STYLE, 'family') ?? '';
      if (family && family !== 'paragraph' && family !== 'text') continue;
      const master = st.getAttributeNS(NS_STYLE, 'master-page-name');
      if (family !== 'text' && master) masterNames.set(name, master);
      const target = family === 'text' ? textStyles : styles;
      const pageBreak = (side: string) => {
        const value = pp?.getAttributeNS(NS_FO, side);
        return value ? value === 'page' || value === 'even-page' || value === 'odd-page' : undefined;
      };
      target.set(name, {
        para: odtPara(pp),
        name, display: st.getAttributeNS(NS_STYLE, 'display-name') ?? undefined, auto: (st.parentNode as Element | null)?.localName === 'automatic-styles', family: st.getAttributeNS(NS_STYLE, 'family') ?? '',
        parent: st.getAttributeNS(NS_STYLE, 'parent-style-name') ?? undefined, align, rtl, run, sizePercent,
        breakAfter: pageBreak('break-after'),
        breakBefore: pageBreak('break-before'),
      });
    }
    for (const ls of Array.from(root.getElementsByTagNameNS(NS_TEXT, 'list-style'))) {
      const name = ls.getAttributeNS(NS_STYLE, 'name');
      if (!name) continue;
      const levels = new Map<number,Element>();
      for (const level of kids(ls)) {
        if (level.namespaceURI === NS_TEXT && level.localName.startsWith('list-level-style-'))
          levels.set(Number(level.getAttributeNS(NS_TEXT,'level')) || 1,level);
      }
      listLevels.set(name,levels);
      const first = levels.get(1), second = levels.get(2);
      listLsMap.delete(name);
      if (first?.localName === 'list-level-style-number') {
        if (first.getAttributeNS(NS_STYLE,'num-format') === 'I' && second?.getAttributeNS(NS_STYLE,'num-format') === 'A') listLsMap.set(name,'outline');
        else if (Number(second?.getAttributeNS(NS_TEXT,'display-levels')) > 1) listLsMap.set(name,'legal');
      }
    }
  };
  if (shared) collect(shared,sharedFaces);
  // Automatic styles may refer to shared faces or a separate local declaration.
  collect(content,new Map([...sharedFaces,...fontFaces(content)]));

  let blockNo = 0;
  function hasBreak(name: string | null, side: 'breakBefore' | 'breakAfter') {
    const seen = new Set<string>();
    while (name && !seen.has(name)) {
      seen.add(name);
      // Zmiana wzorca strony w środku dokumentu też zaczyna nową stronę.
      if (side === 'breakBefore' && blockNo > 1 && masterNames.get(name)) return true;
      const style = styles.get(name);
      if (style?.[side] !== undefined) return style[side];
      name = style?.parent ?? null;
    }
    return false;
  }

  const resolveRun = (name: string | null, source = styles, surrounding: RunProps = {}): RunProps => {
    const list: StyleDef[] = [];
    const seen = new Set<string>();
    while (name && source.has(name) && !seen.has(name)) {
      seen.add(name);
      const s = source.get(name)!;
      list.push(s);
      name = s.parent ?? null;
    }
    let p: RunProps = source === styles ? { ...defaultRun } : {};
    for (const s of list.reverse()) {
      const inheritedSize = p.size ?? surrounding.size ?? defaultRun.size;
      p = { ...p, ...s.run };
      if(s.sizePercent !== undefined){
        const resolved = relativeFontSize(inheritedSize,s.sizePercent);
        if(resolved) p.size = resolved;
      }
    }
    return p;
  };
  // W plikach ODT pozycja tabulatora liczy się od wcięcia akapitu, chyba że ustawienia mówią inaczej (np. po konwersji z Worda).
  const settingsStr = await zip.file('settings.xml')?.async('string');
  const tabsFromIndent = !/config:name="TabsRelativeToIndent"[^>]*>\s*false/.test(settingsStr ?? '');
  const defPara = [...(shared ? [shared] : []), content]
    .flatMap((d) => Array.from(d.getElementsByTagNameNS(NS_STYLE, 'default-style')))
    .filter((s) => s.getAttributeNS(NS_STYLE, 'family') === 'paragraph')
    .map((s) => odtPara(kids(s).find((c) => is(c, NS_STYLE, 'paragraph-properties'))))
    .reduce((a, b) => ({ ...a, ...b }), {} as OdtPara);
  /** Atrybuty data-* z formatowaniem akapitu; w listach liczy się tylko styl nadany wprost. */
  const paraAttr = (name: string | null, kind: ParaKind, inItem: boolean, quote = false): string => {
    let f: OdtPara = {};
    const seen = new Set<string>();
    let cur = name;
    while (cur && styles.has(cur) && !seen.has(cur)) {
      seen.add(cur);
      f = { ...styles.get(cur)!.para, ...f };
      cur = styles.get(cur)!.parent ?? null;
    }
    f = { spaceBefore: 0, spaceAfter: 0, lineHeight: '1', indentLeft: 0, indentRight: 0, indentFirst: 0, ...defPara, ...f };
    const tabs = (f.tabs ?? []).map((t) => ({ ...t, pos: t.pos + (tabsFromIndent && !inItem ? f.indentLeft ?? 0 : 0) }));
    if (inItem) { delete f.indentLeft; delete f.indentRight; delete f.indentFirst; }
    const def = paraDefaults(kind);
    if (quote) def.indentLeft = 1;
    if (inItem) def.spaceAfter = 2; else if (inCell && kind === 'p') def.spaceAfter = 0;
    return flowData(f) + paraData(diffPara(f, def))+(tabs.length?' data-tabs="'+tabsData(tabs)+'"':'')+(f.pbg?' data-p-bg="'+f.pbg+'"':'')+(f.pbd&&!quote?' data-pbd="'+esc(f.pbd)+'"':'')+
      (resolveDirection(name)==='rtl'?' dir="rtl"':resolveDirection(name)==='ltr'?' dir="ltr"':'');
  };
  let inCell = false, inHead = false;
  /** Wygląd nagłówka inny niż nasz domyślny: rozmiar zostaje w tekście, a brak pogrubienia w akapicie. */
  const headLook = (name: string | null, run: RunProps, usual: string): string => {
    const look = resolveStyleRun(name);
    if (!look.size || look.size === usual) delete run.size;
    const plain = look.b === false || (look.b === undefined && !!look.size); delete run.b;
    return plain ? ' data-nb="1"' : '';
  };
  /** Cechy tekstu zapisane w samych stylach akapitu, bez ustawień domyślnych dokumentu. */
  const resolveStyleRun = (name: string | null): RunProps => {
    const chain: StyleDef[] = [], seen = new Set<string>();
    while (name && styles.has(name) && !seen.has(name)) { seen.add(name); const s = styles.get(name)!; chain.push(s); name = s.parent ?? null; }
    let p: RunProps = {};
    for (const s of chain.reverse()) { p = { ...p, ...s.run }; if (s.sizePercent !== undefined) { const size = relativeFontSize(p.size ?? defaultRun.size, s.sizePercent); if (size) p.size = size; } }
    return p;
  };
  const snameAttr = (name: string | null, named: unknown, inItem: boolean, quote: boolean): string => {
    if (!name || named || inItem || quote) return '';
    let sd = styles.get(name);
    const seen = new Set<string>();
    while (sd?.auto && sd.parent && !seen.has(sd.name)) { seen.add(sd.name); sd = styles.get(sd.parent); }
    if (!sd || sd.auto) return '';
    const dn = sd.display ?? sd.name.replace(/_20_/g, ' ');
    if (!/^PakerNamed\d+$/.test(sd.name) && /^(standard|default|text body|body text|list paragraph|list contents|table contents|preformatted|heading|title|subtitle|quotations|header|footer|caption|index|contents|footnote|endnote|bibliography|table heading|horizontal line|first line indent|text body indent)/i.test(dn)) return '';
    return ` data-sname="${esc(dn)}"`;
  };
  const alignValue = (align: string | undefined,rtl:boolean): string | null =>
    align==='start'?(rtl?'right':'left'):align==='end'?(rtl?'left':'right'):
    align==='center'||align==='right'||align==='left'||align==='justify'?align:rtl?'right':null;
  const resolveDirection=(name:string|null):'rtl'|'ltr'|null=>{
    const seen=new Set<string>();
    while(name&&styles.has(name)&&!seen.has(name)){
      seen.add(name);const st=styles.get(name)!;
      if(st.rtl!==undefined)return st.rtl?'rtl':'ltr';
      name=st.parent??null;
    }
    return defaultRtl?'rtl':null;
  };
  const resolveAlign = (name: string | null): string | null => {
    const seen = new Set<string>();
    let align:string|undefined, rtl:boolean|undefined;
    while (name && styles.has(name) && !seen.has(name)) {
      seen.add(name);
      const s = styles.get(name)!;
      align??=s.align; rtl??=s.rtl;
      name = s.parent ?? null;
    }
    return alignValue(align??defaultAlign,rtl??defaultRtl);
  };

  const isQuote = (name: string | null): boolean => {
    const seen = new Set<string>();
    while (name && !seen.has(name)) {
      if (/^(Quotations|Block_20_Quotation|Quote)$/i.test(name)) return true;
      seen.add(name);
      name = styles.get(name)?.parent ?? null;
    }
    return false;
  };

  const codeStyle = (name:string|null):boolean => {
    const seen=new Set<string>();
    while(name&&!seen.has(name)){
      seen.add(name);
      const st=styles.get(name);
      if(name==='Preformatted_20_Text'||st?.display==='Preformatted Text')return true;
      name=st?.parent??null;
    }
    return false;
  };
  const codeText=(p:Element):string|null=>{
    let text='';
    for(const node of Array.from(p.childNodes)){
      if(node.nodeType===3){text+=(node.nodeValue??'').replace(/[ \t\r\n]+/g,' ');continue;}
      if(node.nodeType!==1)continue;
      const el=node as Element;
      if(el.namespaceURI!==NS_TEXT)return null;
      if(el.localName==='s')text+=' '.repeat(spaceCount(el));
      else if(el.localName==='tab')text+='\t';
      else if(el.localName==='line-break')text+='\n';
      else return null;
    }
    return text;
  };
  const horizontalLine = (name: string | null): boolean => {
    const seen=new Set<string>();
    while(name && !seen.has(name)){
      seen.add(name);
      const st=styles.get(name);
      if(name==='Horizontal_20_Line' || st?.display==='Horizontal Line')return true;
      name=st?.parent??null;
    }
    return false;
  };
  const namedStyle = (name: string | null): 'title' | 'subtitle' | null => {
    const seen = new Set<string>();
    while (name && !seen.has(name)) {
      if (name === 'Title') return 'title';
      if (name === 'Subtitle') return 'subtitle';
      seen.add(name);
      name = styles.get(name)?.parent ?? null;
    }
    return null;
  };

  function embeddedImage(img:Element):string|null {
    const binary=kids(img).find(c=>is(c,'urn:oasis:names:tc:opendocument:xmlns:office:1.0','binary-data'));
    const raw=binary?.textContent??'';
    if(!raw||raw.length>44*1024*1024)return null;
    const encoded=raw.replace(/\s/g,'');
    if(!encoded||encoded.length%4!==0||!/^[A-Za-z0-9+/]*={0,2}$/.test(encoded))return null;
    try{
      const b=atob(encoded), byte=(i:number)=>b.charCodeAt(i);
      const mime=[137,80,78,71,13,10,26,10].every((v,i)=>byte(i)===v)?'image/png'
        : b.startsWith('GIF87a')||b.startsWith('GIF89a')?'image/gif'
        : byte(0)===255&&byte(1)===216&&byte(2)===255?'image/jpeg'
        : b.startsWith('BM')?'image/bmp'
        : b.startsWith('RIFF')&&b.slice(8,12)==='WEBP'?'image/webp':null;
      return mime?`data:${mime};base64,${encoded}`:null;
    }catch{return null;}
  }

  async function frameHtml(el: Element, deletedRegion=false): Promise<string> {
    // ODF formulas can be inline MathML or embedded Object N/content.xml.
    // Resolve package-local content only. A preview image remains the fallback.
    for(const obj of kids(el).filter(c=>is(c,NS_DRAW,'object'))){
      let math=obj.getElementsByTagNameNS(MATHML,'math')[0];
      if(!math){
        const href=obj.getAttributeNS(NS_XLINK,'href')??'';
        const path=internalPartPath('content.xml',href);
        if(path){
          const name=path.endsWith('.xml')?path:path+'/content.xml';
          let decoded=name;try{decoded=decodeURIComponent(name);}catch{/* literal percent */}
          const file=zip.file(name)??zip.file(decoded);
          try{
            const raw=await file?.async('string');
            if (raw && raw.length <= 16 * 1024 * 1024 && raw.includes('chart:chart')) {
              const ch = chartFromOdf(parse(raw)); if (ch) return `<span data-chart="${esc(JSON.stringify({ ch, w: Math.round(odtLen(el.getAttributeNS(NS_SVG, 'width')) ?? 480), h: Math.round(odtLen(el.getAttributeNS(NS_SVG, 'height')) ?? 290) } satisfies ChartNode))}"></span>`;
            }
            if(raw&&raw.length<=4*1024*1024){
              const root=parse(raw).documentElement;
              math=root.namespaceURI===MATHML&&root.localName==='math'?root:root.getElementsByTagNameNS(MATHML,'math')[0];
            }
          }catch{/* malformed formula: retain any preview image */}
        }
      }
      const source=math?mathmlToLinear(math):null;
      if(source)return `<span data-eq="${esc(source)}" class="eq">${esc(eqPlain(source))}</span>`;
    }
    const box = kids(el).find(c => is(c, NS_DRAW, 'text-box'));
    if (box) {
      const lines: string[] = [];
      for (const para of Array.from(box.getElementsByTagNameNS(NS_TEXT, '*'))) {
        if (is(para, NS_TEXT, 'p') || is(para, NS_TEXT, 'h')) lines.push(await inline(para, resolveRun(para.getAttributeNS(NS_TEXT, 'style-name')),deletedRegion));
      }
      if (lines.some(Boolean)) return lines.join('<br>');
    }
    let src: string|null=null,vector:string|null=null,raster:string|null=null;
    for (const img of kids(el).filter(c => is(c, NS_DRAW, 'image'))) {
      const href=img.getAttributeNS(NS_XLINK,'href');
      const uri=(href?await packageImage(zip,href):null)??embeddedImage(img);
      if(!uri)continue;
      src??=uri;
      if(uri.startsWith('data:image/svg+xml;'))vector??=uri;
      if(/^data:image\/(png|jpeg|gif|bmp);base64,/.test(uri))raster??=uri;
      if(vector&&raster)break;
    }
    src=vector??src;
    if (!src) return '';
    const w = toPx(el.getAttributeNS(NS_SVG, 'width'));
    const h = toPx(el.getAttributeNS(NS_SVG, 'height'));
    const title = el.getElementsByTagNameNS(NS_SVG, 'title')[0]?.textContent ?? '';
    const alt = el.getElementsByTagNameNS(NS_SVG, 'desc')[0]?.textContent ?? title;
    const gp = resolveGraphic(el.getAttributeNS(NS_DRAW, 'style-name'));
    const wrapA = el.getAttributeNS(NS_TEXT, 'anchor-type') !== 'as-char' && /^(parallel|dynamic|left|right)$/.test(gp.wrap ?? '')
      ? (gp.pos === 'right' || gp.wrap === 'left' ? 'right' : 'left') : '';
    return `<img src="${src}" alt="${esc(alt)}"${title ? ` title="${esc(title)}"` : ""}${w ? ` width="${w}"` : ""}${h ? ` height="${h}"` : ""}${wrapA ? ` data-wrap="${wrapA}"` : ''}${vector&&raster?` data-svg-fallback="${raster}"`:''}>`;
  }

  // zakładki mogą zaczynać się w jednym akapicie, a kończyć w innym
  const openBm = new Set<string>();
  const openIns = new Map<string, string>();
  const rangeComments = new Map<string,string>();
  const rangedNames = new Set<string>();
  const officeNs = 'urn:oasis:names:tc:opendocument:xmlns:office:1.0';
  for(const end of Array.from(body.getElementsByTagNameNS(officeNs,'annotation-end'))){
    // Deleted archival regions must never cause unclosed live point comments
    // to become global ranges.
    let archived=false;
    for(let parent=end.parentElement;parent&&parent!==body;parent=parent.parentElement){
      if(is(parent,NS_TEXT,'tracked-changes')){archived=true;break;}
    }
    const name=end.getAttributeNS(officeNs,'name');if(!archived&&name)rangedNames.add(name);
  }
  const inBookmarks = (html: string) => (html ? [...openBm].reduce((h, name) => `<span data-bm="${esc(name)}">${h}</span>`, html) : '');

  // ---------- inline
  async function inline(parent: Element, base: RunProps, deletedRegion=false): Promise<string> {
    let out = '';
    const openCm: string[] = [];
    const scoped = (html: string) => html && !deletedRegion ? [...openIns.values()].reduce((h,attrs)=>`<span data-ins ${attrs}>${h}</span>`,html) : html;
    const commented = (html: string) => html && !deletedRegion ? [...rangeComments.values()].reduce((h,start)=>start+h+'</span>',html) : html;
    const marked = (html: string) => commented(scoped(inBookmarks(html)));
    const odoc = parent.ownerDocument;
    const chg = (id: string | null) => {
      const r = Array.from(odoc.getElementsByTagNameNS(NS_TEXT, 'changed-region')).find((x) => x.getAttributeNS(NS_TEXT, 'id') === id);
      if (!r) return null;
      const k = Array.from(r.children).find((c) => c.localName === 'insertion' || c.localName === 'deletion'); if (!k) return null;
      const ci = k.getElementsByTagNameNS('urn:oasis:names:tc:opendocument:xmlns:office:1.0', 'change-info')[0];
      const DC = 'http://purl.org/dc/elements/1.1/';
      return { kind: k.localName as 'insertion' | 'deletion', author: ci?.getElementsByTagNameNS(DC, 'creator')[0]?.textContent ?? '', date: ci?.getElementsByTagNameNS(DC, 'date')[0]?.textContent ?? '', paragraphs: kids(k).filter(p => is(p, NS_TEXT, 'p') || is(p, NS_TEXT, 'h')) };
    };
    const chgAttr = (id: string, c: { author: string; date: string }) => `data-id="o${esc(id)}" data-author="${esc(c.author)}" data-date="${esc(c.date)}"`;
    for (let node = parent.firstChild; node; node = node.nextSibling) {
      if (node.nodeType === 1 && (node as Element).namespaceURI === 'urn:oasis:names:tc:opendocument:xmlns:office:1.0') {
        const oe = node as Element;
        const nm = oe.getAttributeNS('urn:oasis:names:tc:opendocument:xmlns:office:1.0', 'name') ?? '';
        if (oe.localName === 'annotation') {
          const txt = noteText(oe);
          const au = oe.getElementsByTagNameNS('http://purl.org/dc/elements/1.1/', 'creator')[0]?.textContent ?? '';
          const dt = oe.getElementsByTagNameNS('http://purl.org/dc/elements/1.1/', 'date')[0]?.textContent ?? '';
          if (txt) {
            const start=`<span data-comment-id="c${esc(nm)}" data-comment="${esc(txt)}" data-author="${esc(au)}" data-date="${esc(dt)}">`;
            if(!deletedRegion&&rangedNames.has(nm))rangeComments.set(nm,start);
            else { out+=start;openCm.push(nm); }
          }
        } else if (oe.localName === 'annotation-end') {
          if(!deletedRegion&&rangeComments.delete(nm))continue;
          const i = openCm.indexOf(nm); if (i >= 0) { openCm.splice(i, 1); out += '</span>'; }
        }
        continue;
      }
      if (node.nodeType === 3) {
        const t = (node.nodeValue ?? '').replace(/[ \t\r\n]+/g, ' ');
        if (t) out += marked(runHtml(t, base));
        continue;
      }
      if (node.nodeType !== 1) continue;
      const el = node as Element;
      if (el.namespaceURI === NS_TEXT) {
        // A malformed/cyclic changed-region reference must not recursively
        // import itself. Bookmarks inside deleted regions also must not
        // change the enclosing live document's bookmark state.
        if(deletedRegion && ['change-start','change-end','change','bookmark-start','bookmark-end','reference-mark-start','reference-mark-end'].includes(el.localName))continue;
        switch (el.localName) {
          case 'span': {
            const props = { ...base, ...resolveRun(el.getAttributeNS(NS_TEXT, 'style-name'), textStyles, base) };
            out += await inline(el, props,deletedRegion);
            break;
          }
          case 'a': {
            const href = el.getAttributeNS(NS_XLINK, 'href');
            // Hyperlink character styles belong to the anchor itself as well
            // as any nested text:span. Retain them before processing children.
            const props = { ...base, ...resolveRun(el.getAttributeNS(NS_TEXT,'style-name'),textStyles,base) };
            const inner = await inline(el, props,deletedRegion);
            out += href ? `<a href="${esc(href)}">${inner}</a>` : inner;
            break;
          }
          case 's': out += marked(runHtml(' '.repeat(spaceCount(el)), base)); break;
          case 'database-display': { const f = el.getAttributeNS(NS_TEXT, 'column-name') ?? ''; if (f) out += marked(styledRunHtml(`<span data-merge="${esc(f)}">«${esc(f)}»</span>`,base)); break; }
          case 'reference-mark-start': case 'bookmark-start': { const n = el.getAttributeNS(NS_TEXT, 'name'); if (n) openBm.add(n); break; }
          case 'reference-mark-end': case 'bookmark-end': openBm.delete(el.getAttributeNS(NS_TEXT, 'name') ?? ''); break;
          case 'sequence': {
            const label=el.getAttributeNS(NS_TEXT,'name')??'Rysunek';
            const format=el.getAttributeNS(NS_STYLE,'num-format');
            const formula=el.getAttributeNS(NS_TEXT,'formula')?.replace(/^[A-Za-z_][\w.-]*:/,'').trim();
            const cached=(el.textContent??'').trim();
            const increment=formula===undefined || formula.replace(/\s*\+\s*1$/,'')===label && /\+\s*1$/.test(formula);
            if((format && format!=='1')||!increment||!/^\d+$/.test(cached)||Number(cached)<1||!Number.isSafeInteger(Number(cached)))
              out+=await inline(el,base,deletedRegion);
            else out+=marked(styledRunHtml(`<span data-seq="${esc(label)}">${cached}</span>`,base));
            break;
          }
          case 'reference-ref': case 'bookmark-ref': {
            const format=el.getAttributeNS(NS_TEXT,'reference-format');
            const target=el.getAttributeNS(NS_TEXT,'ref-name');
            if(target && (!format || format==='text'))
              out += marked(styledRunHtml(`<span data-xref="${esc(target)}">${esc(el.textContent ?? '')}</span>`,base));
            else out += await inline(el,base,deletedRegion);
            break;
          }
          case 'tab': out += marked(runHtml('\t', base)); break;
          case 'line-break': out += marked('<br>'); break;
          case 'change-start': { const id = el.getAttributeNS(NS_TEXT, 'change-id'); const c = chg(id); if (id && c && c.kind === 'insertion') openIns.set(id, chgAttr(id, c)); break; }
          case 'change-end': { const id = el.getAttributeNS(NS_TEXT,'change-id'); if (id) openIns.delete(id); break; }
          case 'change': {
            const id=el.getAttributeNS(NS_TEXT,'change-id'); const c=chg(id);
            if(c && c.kind==='deletion'){
              const parts:string[]=[];
              // Reuse the normal inline style/link parser for deleted
              // text, rather than reducing the revision to plain text.
              for(const p of c.paragraphs)parts.push(await inline(p,base,true));
              const body=parts.join('<br>');
              if(body)out+=commented(scoped(`<span data-del ${chgAttr(id!,c)}>${body}</span>`));
            }
            break;
          }
          case 'note': {
            const bodies = kids(el).filter(c => is(c, NS_TEXT, 'note-body'));
            if (bodies.length > 1) throw new Error('Niejednoznaczna treść przypisu ODT.');
            const txt = bodies[0] ? noteText(bodies[0]) : '';
            if (el.getAttributeNS(NS_TEXT, 'note-class') === 'endnote') out += marked(`<sup data-footnote="${esc(txt)}" data-kind="end"></sup>`); else out += marked(`<sup data-footnote="${esc(txt)}"></sup>`);
            break;
          }
          case 'note-body': case 'tracked-changes': break;
          default: out += await inline(el, base,deletedRegion); break; // date itp.
        }
      } else if (el.localName === 'content-control' && el.namespaceURI === 'urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0') {
        const inner = await inline(el, base, deletedRegion); out += inner ? `<span data-sdt="${esc(controlFromOdt(el))}" data-cid="o${++controlN}">${inner}</span>` : '';
      } else if (!deletedRegion && el.namespaceURI === NS_DRAW && parent.localName !== 'a' && (/^(custom-shape|rect|ellipse|circle)$/.test(el.localName) || (el.localName === 'frame' && kids(el).some((c) => is(c, NS_DRAW, 'text-box')))) && await shapeHtml(el)) {
        // kształt czeka w `boxes` na swój akapit
      } else if (is(el, NS_DRAW, 'frame')) {
        out += marked(await frameHtml(el,deletedRegion));
      } else if (is(el, NS_DRAW, 'a')) {
        const href = el.getAttributeNS(NS_XLINK, 'href');
        const inner = await inline(el, base,deletedRegion);
        out += href && inner ? `<a href="${esc(href)}">${inner}</a>` : inner;
      }
    }
    return out + '</span>'.repeat(openCm.length);
  }

  const alignAttr = (a: string | null) => (a ? ` style="text-align:${a}"` : '');

  const separated = (columns: Element) => kids(columns).some((c) => is(c, NS_STYLE, 'column-sep') && c.getAttributeNS(NS_STYLE, 'style') !== 'none' && (cm(c.getAttributeNS(NS_STYLE, 'width')) ?? 0) > 0);
  const tc: { v: { count: number; gap: number; line: boolean } | null } = { v: null };

  /** Wygląd poziomu listy (wzór numeru, punktor, wcięcie), jeśli różni się od naszego. */
  const lookOf = (level: Element, no: number, ordered: boolean, ls?: string): string => {
    const props = kids(level).find((c) => is(c, NS_STYLE, 'list-level-properties')), pos = props && kids(props).find((c) => is(c, NS_STYLE, 'list-level-label-alignment'));
    let left = cm(pos?.getAttributeNS(NS_FO, 'margin-left') ?? null), hang = -(cm(pos?.getAttributeNS(NS_FO, 'text-indent') ?? null) ?? 0);
    if (!pos && props) { const before = cm(props.getAttributeNS(NS_TEXT, 'space-before')) ?? 0, width = cm(props.getAttributeNS(NS_TEXT, 'min-label-width')) ?? 0; if (before || width) { left = before + width; hang = width; } }
    const L = no - 1; let text: string;
    if (ordered) {
      const shown = Math.min(no, Math.max(1, Number(level.getAttributeNS(NS_TEXT, 'display-levels')) || 1)), pattern = level.getAttributeNS('urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0', 'num-list-format');
      text = pattern ? pattern.replace(/%([1-9])%/g, '%$1') : (level.getAttributeNS(NS_STYLE, 'num-prefix') ?? '') + Array.from({ length: shown }, (_, k) => '%' + (no - shown + k + 1)).join('.') + (level.getAttributeNS(NS_STYLE, 'num-suffix') ?? '');
      if (!/%[1-9]/.test(text)) text = `%${no}.`;
    } else {
      const own = level.localName === 'list-level-style-bullet' ? level.getAttributeNS(NS_TEXT, 'bullet-char') : null, tp = kids(level).find((c) => is(c, NS_STYLE, 'text-properties'));
      text = own ? bulletText(own, tp?.getAttributeNS(NS_FO, 'font-family') ?? tp?.getAttributeNS(NS_STYLE, 'font-name') ?? null) : '•';
    }
    if (left == null && level.getAttributeNS(NS_STYLE, 'num-suffix') == null) return '';
    const look: ListLook = { text, left: left ?? defaultLeft(L), hang: left == null ? 0.635 : Math.max(0, hang) };
    return isDefaultLook(look, L, ordered, ls ?? null) ? '' : lookAttr(look);
  };

  /** Pierwszy akapit, nagłówek albo tabela; od niego zależy, jaki wzorzec strony zaczyna fragment. */
  const openingOf = (el: Element): Element | undefined => {
    if (is(el, NS_TEXT, 'p') || is(el, NS_TEXT, 'h') || is(el, NS_TABLE, 'table')) return el;
    if (['list', 'list-item', 'list-header', 'section'].some((n) => is(el, NS_TEXT, n))) for (const c of kids(el)) { const found = openingOf(c); if (found) return found; }
    return undefined;
  };
  const masterAt = (el: Element): string | undefined => {
    const first = openingOf(el); if (!first) return undefined;
    const table = is(first, NS_TABLE, 'table'), seen = new Set<string>();
    let name = first.getAttributeNS(table ? NS_TABLE : NS_TEXT, 'style-name') ?? undefined;
    while (name && !seen.has(name)) {
      seen.add(name);
      const found = table ? tableStyles.get(name)?.master : masterNames.get(name); if (found) return found;
      name = table ? tableStyles.get(name)?.parent : styles.get(name)?.parent;
    }
    return undefined;
  };

  // ---------- bloki
  async function blocks(container: Element, listKind: 'ul' | 'ol' = 'ul', inItem = false, parentStyle = '', depth = 1): Promise<string> {
    let out = '';
    for (const el of kids(container)) {
      const master = container === body ? masterAt(el) : undefined;
      if (master) out += `\u0001${master}\u0001`;
      if (el.namespaceURI === NS_TEXT) {
        switch (el.localName) {
          case 'section': {
            const sc = sectionStyles.get(el.getAttributeNS(NS_TEXT, 'style-name') ?? '');
            const col = sc && Array.from(sc.getElementsByTagNameNS(NS_STYLE, 'columns'))[0];
            const requested = Number(col?.getAttributeNS(NS_FO, 'column-count'));
            const count = Number.isSafeInteger(requested) && requested > 0 ? Math.min(requested, 3) : 1;
            const g = col?.getAttributeNS(NS_FO, 'column-gap') ?? '';
            const width = cm(g);
            const gap = width != null && width >= 0 ? width : 1.25;
            const line = count > 1 && !!col && separated(col);
            const inner = await blocks(el, listKind, inItem, parentStyle, depth);
            if (count > 1 && !sc?.getAttributeNS(NS_STYLE, 'name')?.startsWith('obpCols' + count + '_') && !el.nextElementSibling && out.replace(/\u0001[^\u0001]*\u0001$/, '').endsWith('<div data-page-break></div>')) { tc.v = { count, gap, line }; out += inner; }
            else out += col ? `<div data-columns data-count="${count}" data-gap="${gap}"${line ? ' data-line="1"' : ''}>${inner}</div>` : inner;
            break;
          }
          case 'p': {
            blockNo++;
            const sn = el.getAttributeNS(NS_TEXT, 'style-name');
            if(!inItem&&codeStyle(sn)&&!openBm.size&&!openIns.size&&!rangeComments.size){
              const code=codeText(el);
              if(code!==null){
                if(hasBreak(sn,'breakBefore'))out+='<div data-page-break></div>';
                out+='<pre><code>'+esc(code)+'</code></pre>';
                if(hasBreak(sn,'breakAfter'))out+='<div data-page-break></div>';
                break;
              }
            }
            let after = '';
            const named = namedStyle(sn);
            const pr = resolveRun(sn), headBold = !!pr.b;
            if (inHead && !named) pr.b = false; // pogrubienie wiersza nagłówka daje edytor
            const nb = named ? headLook(sn, pr, named === 'title' ? '26pt' : '14pt') : '';
            if (named === 'subtitle' && pr.color === '#555555') delete pr.color;
            const before = boxes; boxes = [];
            const body = await inline(el, pr), mine = boxes; boxes = before;
            const quote = isQuote(sn) && !inItem;
            if (mine.length) {
              const al = resolveAlign(sn), html = mine.map((b) => (al === 'center' || al === 'right' ? b.html.replace('&quot;wrap&quot;:&quot;none&quot;', `&quot;wrap&quot;:&quot;none&quot;,&quot;align&quot;:&quot;${al}&quot;`) : b.html)).join('');
              if (!inItem) { out += html; if (!body && mine.every((b) => b.own)) break; } else after = html;
            }
            if(!body && !inItem && horizontalLine(sn)){
              if(hasBreak(sn,'breakBefore'))out += '<div data-page-break></div>';
              out += '<hr>';
              if(hasBreak(sn,'breakAfter'))out += '<div data-page-break></div>';
              break;
            }
            // Wiersz nagłówka jest w edytorze pogrubiony; akapit bez pogrubienia w pliku dostaje znacznik.
            const thin = inHead && !named && !inItem && body && !headBold && !/^<strong>(?:(?!<\/strong>)[\s\S])*<\/strong>$/.test(body) ? ' data-nb="1"' : '';
            const ph = `<p${thin}${named ? ` data-pstyle="${named}"` : ''}${named === 'title' ? nb : ''}${snameAttr(sn, named, inItem, quote)}${alignAttr(resolveAlign(sn))}${paraAttr(sn, named ?? 'p', inItem, quote)}>${body}</p>`;
            if (!inItem && hasBreak(sn, 'breakBefore')) { out += '<div data-page-break></div>'; if (!body) break; }
            out += (quote ? `<blockquote>${ph}</blockquote>` : ph) + after;
            if (!inItem && hasBreak(sn, 'breakAfter')) out += '<div data-page-break></div>';
            break;
          }
          case 'h': {
            blockNo++;
            const sn = el.getAttributeNS(NS_TEXT, 'style-name');
            const lvl = Math.min(Math.max(parseInt(el.getAttributeNS(NS_TEXT, 'outline-level') ?? '1', 10) || 1, 1), 6);
            const run = resolveRun(sn);
            if (!inItem && hasBreak(sn, 'breakBefore')) out += '<div data-page-break></div>';
            const nb = headLook(sn, run, ['20pt', '16pt', '14pt', '12pt', '11pt', '11pt'][lvl - 1]!);
            const before = boxes; boxes = [];
            const text = await inline(el, inItem ? { ...run, b: true } : run), mine = boxes.map((b) => b.html).join(''); boxes = before;
            out += inItem
              ? `<p${alignAttr(resolveAlign(sn))}${paraAttr(sn, 'p', true)}>${text}</p>${mine}`
              : `${mine}<h${lvl}${nb}${alignAttr(resolveAlign(sn))}${paraAttr(sn, `h${lvl}` as ParaKind, false)}>${text}</h${lvl}>`;
            if (!inItem && hasBreak(sn, 'breakAfter')) out += '<div data-page-break></div>';
            break;
          }
          case 'numbered-paragraph':
          case 'list': {
            const numbered = el.localName === 'numbered-paragraph';
            const ref = el.getAttributeNS(NS_TEXT,'continue-list');
            const prior = ref ? listEnds.get(ref) : undefined;
            const sn = el.getAttributeNS(NS_TEXT,'style-name') || prior?.style || parentStyle;
            const levels = listLevels.get(sn);
            const levelNo = numbered ? Number(el.getAttributeNS(NS_TEXT,'level')) || 1 : depth;
            const level = levels?.get(levelNo) ?? levels?.get(1);
            const kind = level ? (level.localName === 'list-level-style-number' ? 'ol' : 'ul') : numbered ? 'ol' : listKind;
            const fmt = level?.getAttributeNS(NS_STYLE,'num-format') ?? '';
            const ls = listLsMap.get(sn);
            const attrs = kind === 'ul' ? '' : ls && !(ls === 'legal' && levelNo > 1 && /^[aAiI]$/.test(fmt)) ? ' data-ls="' + ls + '"' :
              /^[aAiI]$/.test(fmt) ? ' type="' + fmt + '"' : '';
            const lf = level ? lookOf(level, levelNo, kind === 'ol', ls) : '';
            if (numbered) {
              const key = levelNo + ':' + (el.getAttributeNS(NS_TEXT,'list-id') || sn);
              const number = startOf(el) ?? numberedEnds.get(key) ?? startOf(level) ?? 1;
              const start = kind === 'ol' && number !== 1 ? ' start="' + number + '"' : '';
              const content = await blocks(el,kind,true,sn,levelNo+1);
              out += '<' + kind + attrs + lf + start + '><li>' + (content || '<p></p>') + '</li></' + kind + '>';
              numberedEnds.set(key,number+1);
              break;
            }
            const key = depth + ':' + sn;
            const resume = /^(true|1)$/.test(el.getAttributeNS(NS_TEXT,'continue-numbering') ?? '');
            let next = (ref ? prior?.next : resume ? lastNumbers.get(key) : undefined) ?? startOf(level) ?? 1;
            let open = false;
            for (const li of kids(el)) {
              if (is(li, NS_TEXT, 'list-header')) {
                if (open) { out += '</' + kind + '>'; open = false; }
                out += await blocks(li,kind,true,sn,depth+1);
                continue;
              }
              if (!is(li, NS_TEXT, 'list-item')) continue;
              const restart = kind === 'ol' ? startOf(li) : undefined;
              if (restart !== undefined && restart !== next) {
                if (open) out += '</ol>';
                open = false;
                next = restart;
              }
              if (!open) {
                const start = kind === 'ol' && next !== 1 ? ' start="' + next + '"' : '';
                out += '<' + kind + attrs + lf + start + '>';
                open = true;
              }
              let inner = await blocks(li,kind,true,sn,depth+1);
              if (!/^<p[ >]/.test(inner)) inner = '<p></p>' + inner;
              out += '<li>' + inner + '</li>';
              next++;
            }
            if (open) out += '</' + kind + '>';
            if (kind === 'ol') {
              lastNumbers.set(key,next);
              const id = el.getAttributeNS('http://www.w3.org/XML/1998/namespace','id');
              if (id) listEnds.set(id,{next,style:sn});
            }
            break;
          }
          case 'section': case 'index-body': case 'table-of-content': case 'alphabetical-index': case 'illustration-index':
            out += await blocks(el, listKind, inItem, parentStyle, depth); break;
          default: break;
        }
      } else if (is(el, NS_TABLE, 'table')) {
        out += await table(el);
      } else if (is(el,NS_DRAW,'a')) {
        // A linked page- or paragraph-anchored object can appear directly
        // inside office:text as well as within a text:p.
        const href=el.getAttributeNS(NS_XLINK,'href');
        const inner=await inline(el,{});
        if(inner)out+=`<p>${href?`<a href="${esc(href)}">${inner}</a>`:inner}</p>`;
      } else if (is(el, NS_DRAW, 'frame')) {
        const box = kids(el).find(c => is(c, NS_DRAW, 'text-box'));
        if (box && !inItem && await shapeHtml(el)) { out += boxes.splice(0).map((b) => b.html).join(''); continue; }
        if (box) { out += await blocks(box, listKind, inItem, parentStyle, depth); continue; }
        const f = await frameHtml(el);
        if (f) out += `<p>${f}</p>`;
      }
    }
    return out.replace(/<\/blockquote><blockquote>/g, '');
  }

  async function table(tbl: Element): Promise<string> {
    blockNo++;
    const grid: number[] = [], defaults: string[] = [], weights:number[]=[];
    const count = (el: Element, attr: string, limit: number) => {
      const raw = el.getAttributeNS(NS_TABLE, attr) ?? '1';
      const n = Number(raw);
      if (!/^\+?\d+$/.test(raw.trim()) || !Number.isSafeInteger(n) || n < 1)
        throw new Error('Niepoprawny rozmiar tabeli ODT.');
      if (limit < 1 || n > limit) throw new Error('Zbyt duża tabela ODT. Podziel ją na mniejsze części.');
      return n;
    };
    function columns(parent: Element) {
      for (const column of kids(parent)) {
        if (column.namespaceURI !== NS_TABLE) continue;
        if (['table-columns','table-header-columns','table-column-group'].includes(column.localName)) {
          columns(column); continue;
        }
        if (column.localName !== 'table-column') continue;
        const copies = count(column, 'number-columns-repeated', 16384 - grid.length);
        const colStyle=column.getAttributeNS(NS_TABLE,'style-name')??'';
        const width=columnWidth(colStyle),weight=relativeColumnWidth(colStyle);
        const style = column.getAttributeNS(NS_TABLE,'default-cell-style-name') ?? '';
        for (let i = 0; i < copies; i++) { grid.push(width); weights.push(weight); defaults.push(style); }
      }
    }
    columns(tbl);
    const width=tableWidth(tbl.getAttributeNS(NS_TABLE,'style-name')??'');
    const fixedWidth=grid.reduce((sum,n)=>sum+n,0),left=width-fixedWidth;
    const missing=grid.map((w,i)=>w?0:weights[i]);
    if(left>0&&grid.every((w,i)=>w>0||missing[i]>0)){
      const max=Math.max(0,...missing);
      if(max>0){
        const sum=missing.reduce((total,x)=>total+x/max,0);
        for(let i=0;i<grid.length;i++)if(!grid[i])grid[i]=Math.max(1,left*(missing[i]/max)/sum);
      }
    }
    let remaining = 100000, rowsLeft = 100000, bytesLeft = 32 * 1024 * 1024;
    let rowsHtml = '';
    const rowsOf = async (container: Element, header: boolean): Promise<string> => {
      let h = '';
      for (const c of kids(container)) {
        if (is(c, NS_TABLE, 'table-row')) {
          const reps = count(c, 'number-rows-repeated', rowsLeft);
          rowsLeft -= reps;
          const rowStyle = c.getAttributeNS(NS_TABLE, 'default-cell-style-name');
          const rsStyle=resolveRow(c.getAttributeNS(NS_TABLE,'style-name')??'');
          let rowH = '<tr'+(rsStyle.height?' data-row-height="'+rsStyle.height+'" data-row-height-mode="'+(rsStyle.mode??'minimum')+'"':'')+(rsStyle.split?' data-row-split="1"':'')+'>';
          let col = 0;
          for (const cell of kids(c)) {
            if (is(cell, NS_TABLE, 'covered-table-cell')) {
              // Covered positions also consume logical columns, even when they emit no HTML.
              const raw = cell.getAttributeNS(NS_TABLE, 'number-columns-repeated') ?? '1';
              const covered = Number(raw);
              if (!/^\d+$/.test(raw) || !Number.isSafeInteger(covered) || covered < 1 || covered > 16384 - col)
                throw new Error('Niepoprawny rozmiar tabeli ODT.');
              col += covered;
            }
            if (!is(cell, NS_TABLE, 'table-cell')) continue;
            const cs = count(cell, 'number-columns-spanned', 16384);
            const rs = count(cell, 'number-rows-spanned', 100000);
            const rep = count(cell, 'number-columns-repeated', Math.min(16384 - col, Math.floor(remaining / reps)));
            remaining -= reps * rep;
            const wasCell = inCell, wasHead = inHead; inCell = true; inHead = header;
            let inner = await blocks(cell); inCell = wasCell; inHead = wasHead;
            if (!inner) {
              const office = 'urn:oasis:names:tc:opendocument:xmlns:office:1.0';
              const value = ['string-value','value','date-value','time-value','boolean-value']
                .map(attr => cell.getAttributeNS(office, attr)).find(v => v !== null);
              inner = '<p>' + esc(value ?? '') + '</p>';
            }
            const tag = header ? 'th' : 'td';
            for (let i = 0; i < rep; i++) {
              const csn = cell.getAttributeNS(NS_TABLE, 'style-name') || rowStyle || defaults[col] || '';
              // CellD/CellH are ordinary style names, not reserved identifiers.
              const cst = resolveCell(csn);
              const pad=cst.padding??{},customPad=CELL_SIDES.some(k=>pad[k]!=null&&pad[k]!==ODT_CELL_PADDING[k]);
              const borders=cst.bd?null:customBorders(cst.borders??{});
              const extra=(cst.valign?' data-valign="'+cst.valign+'"':'')+
                (cst.direction?' data-cell-direction="'+cst.direction+'"':'')+
                (customPad?' data-cpad="'+paddingData(pad)+'"':'')+(borders?' data-cborder="'+bordersData(borders)+'"':'');
              const attrs = (cs > 1 ? ` colspan="${cs}"` : '') + (rs > 1 ? ` rowspan="${rs}"` : '') + (cst?.bg && !(header && cst.bg === '#eeeeee') ? ` data-bg="${cst.bg}"` : '') + (cst?.bd ? ' data-bd="none"' : '')+extra;
              const html = `<${tag}${attrs}${widthAttr(grid, col++, cs)}>${inner}</${tag}>`;
              bytesLeft -= html.length * reps;
              if (bytesLeft < 0) throw new Error('Zbyt duża zawartość tabeli ODT.');
              rowH += html;
            }
          }
          rowH += '</tr>';
          for (let i = 0; i < reps; i++) h += rowH;
        } else if (is(c, NS_TABLE, 'table-header-rows')) h += await rowsOf(c, true);
        else if (is(c, NS_TABLE, 'table-rows') || is(c, NS_TABLE, 'table-row-group')) h += await rowsOf(c, header);
      }
      return h;
    };
    rowsHtml = await rowsOf(tbl, false);
    return `<table${tableLayoutHtml(resolveTableLayout(tbl.getAttributeNS(NS_TABLE,'style-name')??''))}><tbody>${rowsHtml}</tbody></table>`;
  }

  /** Kartka wzorca strony: wymiary i marginesy do tekstu w centymetrach. */
  const masterGeometry = (name: string) => {
    const named = (tag: string, want: string | null) => (shared && want ? Array.from(shared.getElementsByTagNameNS(NS_STYLE, tag)).find((e) => e.getAttributeNS(NS_STYLE, 'name') === want) : undefined);
    const mp = named('master-page', name), pl = named('page-layout', mp?.getAttributeNS(NS_STYLE, 'page-layout-name') ?? null);
    const pp = pl && kids(pl).find((c) => is(c, NS_STYLE, 'page-layout-properties')); if (!mp || !pp) return null;
    const v = (e: Element, a: string) => cm(e.getAttributeNS(NS_FO, a)), w = v(pp, 'page-width'), h = v(pp, 'page-height'); if (!w || !h) return null;
    const edge = (side: string) => (v(pp, 'margin-' + side) ?? v(pp, 'margin') ?? 0) + (v(pp, 'padding-' + side) ?? v(pp, 'padding') ?? 0);
    const band = (kind: 'header' | 'footer') => {
      if (!kids(mp).some((c) => is(c, NS_STYLE, kind) && !['false', '0'].includes(c.getAttributeNS(NS_STYLE, 'display') ?? ''))) return 0;
      const style = kids(pl).find((c) => is(c, NS_STYLE, kind + '-style')), props = style && kids(style).find((c) => is(c, NS_STYLE, 'header-footer-properties'));
      return props ? Math.max(0, cm(props.getAttributeNS(NS_SVG, 'height')) ?? v(props, 'min-height') ?? 0, v(props, kind === 'header' ? 'margin-bottom' : 'margin-top') ?? 0) : 0;
    };
    return { w, h, landscape: pp.getAttributeNS(NS_STYLE, 'print-orientation') === 'landscape' || w > h, mt: edge('top') + band('header'), mr: edge('right'), mb: edge('bottom') + band('footer'), ml: edge('left') };
  };
  /** Fragmenty na kartkach innych niż podstawowa; sama zmiana wzorca zaczyna stronę, więc podział obok jest zbędny. */
  function turnPages(h: string, page: PageSetup, base: string): string {
    if (!h.includes('\u0001')) return h;
    const BREAK = '<div data-page-break></div>', parts = h.split('\u0001'), out: { tag: string; html: string }[] = [], usual = masterGeometry(base);
    const tagOf = (name: string) => {
      const g = name === base ? null : masterGeometry(name); if (!g || !usual) return '';
      const size = (x: typeof g) => [x.w, x.h].sort((a, b) => a - b), other = size(g).some((v, i) => Math.abs(v - size(usual)[i]!) > 0.5);
      return g.landscape !== usual.landscape || other ? sectionTag(sectionSetup(page, g)) : '';
    };
    for (let i = 0; i < parts.length; i += 2) {
      const html = parts[i]!, tag = i ? tagOf(parts[i - 1]!) : '', last = out[out.length - 1];
      if (last && last.tag === tag) last.html += html; else if (last || html) out.push({ tag, html: last ? html.replace(/^(<div data-columns[^>]*>)?<div data-page-break><\/div>/, '$1') : html });
    }
    return out.map((o, i) => {
      let html = o.html; while (i < out.length - 1 && html.endsWith(BREAK)) html = html.slice(0, -BREAK.length);
      if (o.tag && html.startsWith('<p></p><div data-columns')) html = html.slice(7);
      return o.tag ? `${o.tag}${html || '<p></p>'}</div>` : html;
    }).join('');
  }

  let html = await blocks(body);
  let page: PageSetup | undefined, baseMaster = '';
  try {
    if (shared) {
      const sd = shared;
      const masters = Array.from(sd.getElementsByTagNameNS(NS_STYLE, 'master-page'));
      const firstBlock=(parent:Element):Element|undefined=>{
        for(const el of kids(parent)){
          if(is(el,NS_TEXT,'p')||is(el,NS_TEXT,'h')||is(el,NS_TABLE,'table'))return el;
          if(is(el,NS_TEXT,'list')||is(el,NS_TEXT,'list-item')||is(el,NS_TEXT,'list-header')||is(el,NS_TEXT,'section')){
            const nested=firstBlock(el);if(nested)return nested;
          }
        }
        return undefined;
      };
      const opening=firstBlock(body);
      const startsWithTable=!!opening&&is(opening,NS_TABLE,'table');
      let name = opening?.getAttributeNS(startsWithTable?NS_TABLE:NS_TEXT, 'style-name');
      const visited = new Set<string>();
      let active:string|undefined,numStart:number|undefined;
      while(name&&!visited.has(name)){
        visited.add(name);
        numStart??=pageStarts.get(name);
        if(startsWithTable){
          const style=tableStyles.get(name);
          if(style?.master){active=style.master;break;}
          name=style?.parent;
        }else{
          active=masterNames.get(name);
          if(active)break;
          name=styles.get(name)?.parent;
        }
      }
      const mp = masters.find(m => active && m.getAttributeNS(NS_STYLE, 'name') === active) ??
        masters.find(m => m.getAttributeNS(NS_STYLE, 'name') === 'Standard') ?? masters[0];
      baseMaster = mp?.getAttributeNS(NS_STYLE, 'name') ?? '';
      const lname = mp?.getAttributeNS(NS_STYLE, 'page-layout-name');
      const pl = Array.from(sd.getElementsByTagNameNS(NS_STYLE, 'page-layout')).find((l) => l.getAttributeNS(NS_STYLE, 'name') === lname);
      const pp = pl && Array.from(pl.children).find((c) => c.localName === 'page-layout-properties');
      if (pp) {
        const len = (n: string) => {
          const v = pp.getAttributeNS(NS_FO, n) ?? (n.startsWith('margin-') ? pp.getAttributeNS(NS_FO, 'margin') : null);
          return cm(v) ?? (v && /^\d+(?:\.\d+)?$/.test(v) ? Number(v) : undefined);
        };
        const w = len('page-width'), h = len('page-height');
        const visiblePart = (kind: string) => mp && kids(mp).find(c =>
          is(c, NS_STYLE, kind) && !['false','0'].includes(c.getAttributeNS(NS_STYLE, 'display') ?? ''));
        const bodyMargin = (kind: 'header' | 'footer') => {
          const margin = len(kind === 'header' ? 'margin-top' : 'margin-bottom');
          if (margin == null || !visiblePart(kind) || !pl) return margin;
          const style = kids(pl).find(c => is(c, NS_STYLE, kind + '-style'));
          const props = style && kids(style).find(c => is(c, NS_STYLE, 'header-footer-properties'));
          if (!props) return margin;
          // Writer's page margin ends at the header/footer, not at the body text.
          const height = cm(props.getAttributeNS(NS_SVG, 'height')) ?? cm(props.getAttributeNS(NS_FO, 'min-height'));
          const spacing=cm(props.getAttributeNS(NS_FO,kind==='header'?'margin-bottom':'margin-top'))??cm(props.getAttributeNS(NS_FO,'margin'))??0;
          // LibreOffice wlicza odstęp od tekstu w wysokość pasma nagłówka.
          return margin + Math.max(0, height ?? 0, spacing);
        };
        const hfText = (kind: string) => {
          const el = visiblePart(kind);
          let text='',num=false,total=false,tab=false,inParagraph=false,tabStep='\t',rich='',firstAlign:string|null=null,look:RunProps|undefined,paraRun:RunProps={};
          let align:string|null=null,position:'left'|'center'|'right'|undefined,format:PageNumFormat|undefined;
          function read(node:Node){
            if(node.nodeType===3){const t=node.nodeValue??'';if(t.trim())tab=false;text+=t.replace(/[ \t\r\n]+/g,' ');rich+=t.replace(/[ \t\r\n]+/g,' ');
              if(!look&&t.trim()){const sp=node.parentElement;look={...paraRun,...(sp&&is(sp,NS_TEXT,'span')?resolveRun(sp.getAttributeNS(NS_TEXT,'style-name'),textStyles,paraRun):{})};}return;}
            if(node.nodeType!==1)return;
            const e=node as Element;
            if(e.localName==='custom-shape'||e.localName==='annotation')return;
            if(is(e,NS_TEXT,'p')){text+=' ';rich+=rich?'\n':'';paraRun=resolveRun(e.getAttributeNS(NS_TEXT,'style-name'));align=resolveAlign(e.getAttributeNS(NS_TEXT,'style-name'));firstAlign??=align??'left';{const stops=styles.get(e.getAttributeNS(NS_TEXT,'style-name')??'')?.para.tabs??[];tabStep=stops.length===1&&stops[0]!.kind==='right'?'\t\t':'\t';}tab=false;inParagraph=false;}
            if(is(e,NS_TEXT,'page-number')){
              num=true;inParagraph=true;rich+=PAGE_TOKEN;
              position=tab||align==='right'||align==='end'?'right':align==='left'||align==='start'?'left':align==='center'?'center':undefined;
              const f=e.getAttributeNS(NS_STYLE,'num-format');if(f)format=pageFormatFromOdf(f);
              text=text.replace(/\s*·\s*$/,'');return;
            }
            if(is(e,NS_TEXT,'page-count')){rich+=TOTAL_TOKEN;
              if(!(inParagraph&&/\/\s*$/.test(text))){text+=e.textContent??'';return;}}
            if(is(e,NS_TEXT,'page-count')&&inParagraph&&/\/\s*$/.test(text)){total=true;text=text.replace(/\s*\/\s*$/,'');return;}
            if(is(e,NS_TEXT,'tab')){tab=true;text+=' ';rich+=tabStep;return;}
            if(is(e,NS_TEXT,'s')){text+=' ';rich+=' ';return;}
            if(is(e,NS_TEXT,'line-break')){text+='\n';rich+='\n';tab=false;return;}
            for(const child of Array.from(e.childNodes))read(child);
          }
          if(el)read(el);
          const plain=text.replace(/[^\S\n]+/g,' ').replace(/ *\n */g,'\n').trim();
          rich=rich.replace(/[^\S\n\t]+/g,' ').replace(/ *([\n\t]) */g,'$1').replace(/\t+(?=\n|$)/g,'').replace(/^[ \n]+|[ \n]+$/g,'');
          const simple=!rich.includes(TOTAL_TOKEN)&&!/\{#\}[\s\S]*\S/.test(rich)||total;
          const columns=rich.replace(/\t+\{#\}(?: ?\/ ?\{##\})?$/,'').includes('\t')&&!!rich.replace(/[\t{}#\s]/g,'');
          const full=(num||hfRich(rich))&&!simple||columns?rich:null;
          return {text:full??plain,num:full===null&&num,total:full===null&&total,position,format,align:firstAlign as string|null,look};
        };
        const hd = hfText('header'), ft = hfText('footer');
        const hL = hfText('header-left'), fL = hfText('footer-left');
        const diffEven = !!(visiblePart('header-left') || visiblePart('footer-left'));
        const h1 = hfText('header-first'), f1 = hfText('footer-first');
        const diffFirst = !!(visiblePart('header-first') || visiblePart('footer-first'));
        const position=(head:typeof hd,foot:typeof hd)=>safePageNum(foot.num?'footer-'+(foot.position??'center'):head.num?'header-'+(head.position??'right'):'none');
        const format=hd.format??ft.format??hL.format??fL.format??h1.format??f1.format??pageFormatFromOdf(pp.getAttributeNS(NS_STYLE,'num-format'));
        const colEl = Array.from(pp.children).find((c) => c.localName === 'columns');
        const wmEl = mp && Array.from(mp.getElementsByTagName('*')).find((e) => e.localName === 'custom-shape' && /WaterMark/i.test(e.getAttribute('draw:name') ?? ''));
        const gap = colEl?.getAttributeNS(NS_FO, 'column-gap') ?? '';
        const hfLook=(r:RunProps)=>{const size=parseFloat(r.size??'11'),color=r.color??'#000000';return size===10&&color==='#555555'?{}:{hfSize:/px$/.test(r.size??'')?size*.75:size,hfColor:color};};
        // Ramka strony: w ODF margines kończy się na ramce, a dalej jest odstęp do tekstu.
        const inset=(side:string)=>cm(pp.getAttributeNS(NS_FO,'padding-'+side)??pp.getAttributeNS(NS_FO,'padding'))??0;
        const edge=parseCellBorder(pp.getAttributeNS(NS_FO,'border')??pp.getAttributeNS(NS_FO,'border-top'));
        const border:PageBorder|undefined=edge&&edge.style!=='none'?safePageBorder({style:edge.style,size:edge.size,color:edge.color==='auto'?'000000':edge.color,space:(len('margin-top')??1)/2.54*72}):undefined;
        const plus=(v:number|undefined,add:number)=>v===undefined?v:v+add;
        if (w && h) page = normalizePage({
          cols: parseInt(colEl?.getAttributeNS(NS_FO, 'column-count') ?? '1', 10) || 1,
          colGap: cm(gap) ?? undefined,
          ...(colEl && separated(colEl) ? { colLine: true } : {}),
          watermark: wmEl?.textContent ?? '',
          w, h, landscape: pp.getAttributeNS(NS_STYLE, 'print-orientation') === 'landscape',
          mt: plus(bodyMargin('header'),inset('top')), mb: plus(bodyMargin('footer'),inset('bottom')), ml: plus(len('margin-left'),inset('left')), mr: plus(len('margin-right'),inset('right')),
          ...(hd.text&&!/\t/.test(hd.text)&&!hd.num&&(hd.align==='left'||hd.align==='right')?{headerAlign:hd.align}:{}),
          ...(ft.text&&!/\t/.test(ft.text)&&!ft.num&&(ft.align==='left'||ft.align==='right')?{footerAlign:ft.align}:{}),
          ...(hd.look||ft.look?hfLook(hd.look??ft.look!):{}),
          ...(border?{border}:{}),
          header: hd.text, footer: ft.text, diffEven, headerEven: hL.text, footerEven: fL.text, diffFirst, headerFirst: h1.text, footerFirst: f1.text,
          num:position(hd,ft),...(numStart!==undefined?{numStart}:{}),
          ...(format!=='decimal'?{numFormat:format}:{}),
          ...(diffFirst?{numFirst:position(h1,f1)}:{}),...(diffEven?{numEven:position(hL,fL)}:{}),
          ...(hd.total||ft.total||h1.total||f1.total||hL.total||fL.total?{numTotal:true}:{}),
          ...(visiblePart('header')?{headerDist:plus(len('margin-top'),inset('top'))}:{}),...(visiblePart('footer')?{footerDist:plus(len('margin-bottom'),inset('bottom'))}:{}),
        });
      }
    }
  } catch { /* strona domyślna */ }
  html = turnPages(html, page ?? defaultPage(), baseMaster);
  // sekcja z kolumnami po stronie tytułowej
  let out = html || '<p></p>';
  const titleCols = tc.v;
  if (titleCols && page && out.includes('<div data-page-break></div>')) {
    page = normalizePage({ ...page, cols: titleCols.count, colGap: titleCols.gap, colLine: titleCols.line });
    out = out.replace('<div data-page-break></div>', '<div data-page-break data-title></div>');
  }
  // Notes configuration is document-level under office:styles, not a
  // similarly named element embedded in body content or a section.
  const globalStyles=[shared?.documentElement,root].flatMap(e=>e?kids(e).filter(c=>is(c,officeNS,'styles')):[]);
  const readNotes=(kind:NoteKind)=>{
    const name=kind==='foot'?'footnote':'endnote';
    const configs=globalStyles.flatMap(el=>kids(el).filter(c=>is(c,NS_TEXT,'notes-configuration')&&c.getAttributeNS(NS_TEXT,'note-class')===name));
    const el=configs[0];if(!el)return undefined;
    const a=(ns:string,p:string)=>el.getAttributeNS(ns,p);
    return normalizeNoteSettings({format:noteFormatFromOdf(a(NS_STYLE,'num-format')),start:a(NS_TEXT,'start-value'),restart:noteRestartFromOdf(a(NS_TEXT,'start-numbering-at')),
      position:kind==='foot'?notePositionFromOdf(a(NS_TEXT,'footnotes-position')):undefined,prefix:a(NS_STYLE,'num-prefix'),suffix:a(NS_STYLE,'num-suffix')},kind);
  };
  const footnoteSettings=readNotes('foot'),endnoteSettings=readNotes('end');
  if(footnoteSettings||endnoteSettings)page=normalizePage({...(page??defaultPage()),footnoteSettings,endnoteSettings});
  return { html: out, page };
}








