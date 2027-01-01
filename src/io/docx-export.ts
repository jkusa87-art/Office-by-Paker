import { wordNoteXml, wordNoteProperties, type NoteKind } from './note-format';
import { tableLayout, tableAvailableWidth, layoutColumnWidths } from './table-layout';
import { characterProps, safeUnderline, safeUnderlineInk } from './writer-run';
import { CELL_SIDES, cellVAlign, cellDirection, DOCX_CELL_PADDING, normalPadding, normalBorders, rowHeight } from './table-format';
import { fitImage, printableArea } from './page';
import { prepareDocxImages, rasterFallback } from './raster-image';
import { firstFontFamily, tableWidths } from './util';
// Eksport JSON-a ProseMirror -> DOCX (biblioteka `docx`, licencja MIT).
import { parseEq, type Eq } from '../writer/equation';
import { PageBreak,
  AlignmentType, BorderStyle, CommentRangeEnd, CommentRangeStart, CommentReference, DeletedTextRun, InsertedTextRun, Document, InternalHyperlink, ExternalHyperlink, FootnoteReferenceRun, EndnoteReferenceRun, Footer, Header, HeadingLevel, HorizontalPositionAlign, HorizontalPositionRelativeFrom, VerticalPositionRelativeFrom, TextWrappingType, TextWrappingSide, ImageRun, Math as DMath, MathRun, MathFraction, MathSuperScript, MathSubScript, MathSubSuperScript, MathPreSubSuperScript, MathLimitLower, MathLimitUpper, MathRadical, XmlComponent, XmlAttributeComponent, LevelFormat,
  PageNumber, PageOrientation, Packer, PageBorderOffsetFrom, Paragraph, Tab, TabStopType, ShadingType, Table, TableCell, TableRow, TableLayoutType, TextRun, UnderlineType, WidthType,
} from 'docx';
import { PageSetup, defaultPage, dropEdgeBreaks, sectionPage, contentCm, cmToTwip, pageVariant, pageNumPosition, safePageStart, safePageFormat } from './page';
import { parseLine } from './para';
import { defaultLeft, hfParts, hfRich, parseLook, parseTabs, type ListLook } from './tabs-lists';
import PakerZip from './paker-zip.mjs';
import { chartRun, controlOpen, finishParts, frameXml, objectXml, safeParaBorder, shapeXml, type ChartNode, type KeptNode, type Parts, type ShapeData } from './word-objects';
import { bookmarkEdges, commentEdges, esc, expandToc, PMNode, colorToHex, dataUriToBytes, imageSize, sizeToPt } from './util';

/** Styl akapitu w wierszu nagłówka tabeli; po nim poznajemy też pliki zapisane przed 0.65.76. */
const HEAD_CELL = 'PakerTableHeading';
type Block = Paragraph | Table;



const HEADINGS = [
  HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3,
  HeadingLevel.HEADING_4, HeadingLevel.HEADING_5, HeadingLevel.HEADING_6,
];

interface Ctx {
  area: ReturnType<typeof printableArea>;
  olCount: number;
  numbering: any[];
  inQuote: boolean;
  inCell?: boolean;
  inHead?: boolean; // komórka wiersza nagłówka: tekst jest pogrubiony, tak jak na ekranie
  styles?: Map<string, Record<string, any>>;
}

function alignOf(attrs?: Record<string, any>) {
  switch (attrs?.textAlign) {
    case 'left': return AlignmentType.LEFT;
    case 'center': return AlignmentType.CENTER;
    case 'right': return AlignmentType.RIGHT;
    case 'justify': return AlignmentType.JUSTIFIED;
    default: return undefined;
  }
}

function runOpts(node: PMNode, extra: Record<string, any> = {}) {
  const o: Record<string, any> = { text: node.text ?? '', ...extra };
  for (const m of node.marks ?? []) {
    switch (m.type) {
      case 'bold': o.bold = true; break;
      case 'notBold': o.bold = false; break;
      case 'italic': o.italics = true; break;
      case 'underline': {
        const color=safeUnderlineInk(m.attrs?.ink);
        o.underline={type:safeUnderline(m.attrs?.kind)??UnderlineType.SINGLE,...(color?{color:color.slice(1)}:{})};break;
      }
      case 'strike': if(m.attrs?.double===true)o.doubleStrike=true;else o.strike=true;break;
      case 'characterFormat': {
        const p=characterProps(m.attrs??{});
        if(p.caps==='all')o.allCaps=true;else if(p.caps==='small')o.smallCaps=true;
        if(p.spacing!==undefined)o.characterSpacing=Math.round(p.spacing*20);
        if(p.language)o.language={value:p.language};
        if(p.emphasis)o.emphasisMark={type:p.emphasis};
        if(p.scale!==undefined)o.scale=Math.round(p.scale);
        if(typeof p.kerning==='number')o.kern=p.kerning===0?'0pt':Math.round(p.kerning*2);
        break;
      }
      case 'superscript': o.superScript = true; break;
      case 'subscript': o.subScript = true; break;
      case 'code': o.font = 'Courier New'; break;
      case 'highlight': {
        const c = colorToHex(m.attrs?.color) ?? 'FFFF00';
        o.shading = { type: ShadingType.CLEAR, fill: c, color: 'auto' };
        break;
      }
      case 'textStyle': {
        const c = colorToHex(m.attrs?.color);
        if (c) o.color = c;
        const pt = sizeToPt(m.attrs?.fontSize);
        if (pt) o.size = Math.round(pt * 2);
        const ff = m.attrs?.fontFamily as string | undefined;
        if (ff) o.font = firstFontFamily(ff);
        break;
      }
      default: break;
    }
  }
  return o;
}

/** Znak tabulacji jako <w:tab/> (Word i LibreOffice nie zawsze czytają go z samego tekstu). */
function tabbed(o: Record<string, any>): Record<string, any> {
  const t = o.text as string | undefined;
  if (!t || !t.includes('\t')) return o;
  const { text: _t, ...rest } = o;
  const children: (string | Tab)[] = [];
  t.split('\t').forEach((part, i) => { if (i) children.push(new Tab()); if (part) children.push(part); });
  return { ...rest, children };
}

function noteParagraphs(value: unknown, size?: number): Paragraph[] {
  return String(value ?? '').split(/\r\n?|\n/).map(text =>
    new Paragraph({ children: [new TextRun(tabbed({ text, size }))] }));
}

let FN: Record<number, { children: Paragraph[] }> = {};
let FN_N = 0;
let EN: Record<number, { children: Paragraph[] }> = {};
let EN_N = 0;
let CHG_N = 1000;
let CM: { id: number; author: string; date: Date; children: Paragraph[] }[] = [];
let CM_EDGES: ReturnType<typeof commentEdges> = { start: new Map(), end: new Map(), ranges: [] };
// Pola i zakładki: biblioteka wstawia znacznik, a po spakowaniu podmieniamy go na właściwy XML.
type Mark = { kind: 'field'; instr: string; value: string } | { kind: 'bmStart'; name: string } | { kind: 'bmEnd'; name: string }
  | { kind: 'xml'; xml: string } | { kind: 'sdt'; pr: string } | { kind: 'chart'; c: ChartNode; xml?: string } | { kind: 'object'; o: KeptNode; xml?: string } | { kind: 'boxStart'; s: ShapeData; text: boolean } | { kind: 'boxEnd' } | { kind: 'frame'; v: string }
  | { kind: 'chgStart'; tag: 'ins' | 'del'; id: number; author: string; date: string } | { kind: 'chgEnd'; tag: 'ins' | 'del' };
let MARKS: Mark[] = [];
let markerId = 0;
let BM: ReturnType<typeof bookmarkEdges> = { start: new Map(), end: new Map() };
const holder = (m: Mark, opts: Record<string, any> = {}) => new TextRun({ ...opts, break: undefined, text: `\uE001${markerId}:${MARKS.push(m) - 1}\uE001` } as any);

function fillMarks(xml: string, marks: Mark[], exportId: number): string {
  const ids = new Map<string, number>();
  const sdtIds = new Set<string>();
  const idOf = (name: string) => ids.get(name) ?? ids.set(name, ids.size + 1).get(name)!;
  const out = xml.replace(/<w:r>(<w:rPr\/>|<w:rPr>(?:(?!<\/w:rPr>)[\s\S])*<\/w:rPr>)?<w:t(?: [^>]*)?>\uE001(\d+):(\d+)\uE001<\/w:t><\/w:r>/g, (_all, rPr = '', id, i) => {
    const m = marks[Number(i)];
    if (!m || Number(id) !== exportId) return _all;
    if (m.kind === 'bmStart') return `<w:bookmarkStart w:id="${idOf(m.name)}" w:name="${esc(m.name)}"/>`;
    if (m.kind === 'xml') return m.xml;
    if (m.kind === 'chart' || m.kind === 'object') return m.xml ?? '';
    if (m.kind === 'sdt') return controlOpen(m.pr, sdtIds);
    if (m.kind === 'boxStart') return `\uE002S${i}\uE002`;
    if (m.kind === 'boxEnd') return '\uE002E\uE002';
    if (m.kind === 'frame') return `\uE003${i}\uE003`;
    if (m.kind === 'bmEnd') return `<w:bookmarkEnd w:id="${idOf(m.name)}"/>`;
    if (m.kind === 'chgStart') return `<w:${m.tag} w:id="${m.id}" w:author="${esc(m.author)}" w:date="${esc(m.date)}">`;
    if (m.kind === 'chgEnd') return `</w:${m.tag}>`;
    const r = (x: string) => `<w:r>${rPr}${x}</w:r>`;
    return r('<w:fldChar w:fldCharType="begin"/>') + r(`<w:instrText xml:space="preserve"> ${esc(m.instr)} </w:instrText>`) + r('<w:fldChar w:fldCharType="separate"/>') +
      r(`<w:t xml:space="preserve">${esc(m.value)}</w:t>`) + r('<w:fldChar w:fldCharType="end"/>');
  });
  // w usuniętym fragmencie tekst i kod pola mają własne znaczniki
  return out.replace(/<w:del [^>]*>[\s\S]*?<\/w:del>/g, (seg) => seg.replace(/<(\/?)w:t([ >])/g, '<$1w:delText$2').replace(/<(\/?)w:instrText([ >])/g, '<$1w:delInstrText$2'));
}

const PPR = /^(<w:p(?:\s[^>]*)?>)(<w:pPr\/>|<w:pPr>[\s\S]*?<\/w:pPr>)?/;
/** Akapity pola tekstowego powstają w treści dokumentu (listy i obrazy mają wspólną numerację), a tu trafiają do kształtu. */
function placeBoxes(xml: string, marks: Mark[], id: () => number): string {
  for (;;) {
    const at = xml.lastIndexOf('\uE002S'); if (at < 0) break;
    const from = xml.lastIndexOf('<w:p>', at), i = Number(/^\uE002S(\d+)\uE002/.exec(xml.slice(at, at + 16))![1]), open = xml.indexOf('</w:p>', at) + 6, end = xml.indexOf('\uE002E\uE002', open), close = xml.lastIndexOf('<w:p>', end), after = xml.indexOf('</w:p>', end) + 6;
    const m = marks[i] as Extract<Mark, { kind: 'boxStart' }>, run = shapeXml(m.s, m.text ? xml.slice(open, close) : '', id()), rest = xml.slice(after);
    const next = m.s.wrap !== 'none' && /^<w:p(?:\s[^>]*[^/])?>/.test(rest) && !rest.startsWith('<w:p>\uE002') ? PPR.exec(rest) : null;
    const jc = m.s.wrap === 'none' && m.s.align ? `<w:pPr><w:jc w:val="${m.s.align}"/></w:pPr>` : '';
    xml = xml.slice(0, from) + (next ? next[0] + run + rest.slice(next[0].length) : `<w:p>${jc}${run}</w:p>` + rest);
  }
  // Ramka akapitu ma stałe miejsce na liście właściwości: za stylem i zasadami podziału strony.
  return xml.replace(/<w:p>(<w:pPr\/>|<w:pPr>(?:(?!<\/w:pPr>)[\s\S])*<\/w:pPr>)?((?:(?!<\/w:p>|<w:p[ >])[\s\S])*?)\uE003(\d+)\uE003/g, (_a, ppr = '', mid: string, i: string) => {
    const f = frameXml((marks[Number(i)] as Extract<Mark, { kind: 'frame' }>).v), inner = ppr.replace(/^<w:pPr\/?>|<\/w:pPr>$/g, ''), head = /^(?:<w:(?:pStyle|keepNext|keepLines|pageBreakBefore)\b[^>]*\/>)*/.exec(inner)![0];
    return `<w:p><w:pPr>${head}${f}${inner.slice(head.length)}</w:pPr>${mid}`;
  });
}

// docx does not expose a high-level accent/bar class. Build these two
// native OMML containers with the same XML component API as its math nodes.
class OmmlNode extends XmlComponent {
  constructor(name:string,children:any[]=[]){super(name);this.root.push(...children);}
}
class OmmlVal extends XmlAttributeComponent<{val:string}> {
  protected readonly xmlKeys={val:'m:val'};
}
const ommlValue=(name:string,val:string)=>new OmmlNode(name,[new OmmlVal({val})]);
const limitOperator=(x:Eq)=>x.k==='t'&&/^(lim|max|min)$/.test(x.s);

function omml(x: Eq): any[] {
  switch (x.k) {
    case 'seq': return x.c.flatMap(omml);
    case 'grp': return [new MathRun('('), ...x.c.flatMap(omml), new MathRun(')')];
    case 't': return x.s ? [new MathRun(x.s)] : [];
    case 'f': return [new MathFraction({ numerator: omml(x.n), denominator: omml(x.d) })];
    case 'fracstyle': return [new OmmlNode('m:f',[new OmmlNode('m:fPr',[ommlValue('m:type',x.style==='nobar'?'noBar':'skw')]),new OmmlNode('m:num',x.n.flatMap(omml)),new OmmlNode('m:den',x.d.flatMap(omml))])];
    case 'limpair':{
      let inner=x.base.flatMap(omml);
      if(x.lower.length)inner=[new MathLimitLower({children:inner,limit:x.lower.flatMap(omml)})];
      if(x.upper.length)inner=[new MathLimitUpper({children:inner,limit:x.upper.flatMap(omml)})];
      return inner;
    }
    case 'box':return [new OmmlNode('m:borderBox',[new OmmlNode('m:e',x.base.flatMap(omml))])];
    case 'brace':return [new OmmlNode('m:groupChr',[new OmmlNode('m:groupChrPr',[ommlValue('m:chr',x.bottom?'⏟':'⏞'),ommlValue('m:pos',x.bottom?'bot':'top'),ommlValue('m:vertJc',x.bottom?'top':'bot')]),new OmmlNode('m:e',x.base.flatMap(omml))])];
    case 'sup': return x.b.k==='sub'
      ? [new MathSubSuperScript({children:omml(x.b.b),subScript:omml(x.b.e),superScript:omml(x.e)})]
      : limitOperator(x.b)
        ? [new MathLimitUpper({children:omml(x.b),limit:omml(x.e)})]
        : [new MathSuperScript({ children: omml(x.b), superScript: omml(x.e) })];
    case 'sub': return x.b.k==='sup'
      ? [new MathSubSuperScript({children:omml(x.b.b),subScript:omml(x.e),superScript:omml(x.b.e)})]
      : limitOperator(x.b)
        ? [new MathLimitLower({children:omml(x.b),limit:omml(x.e)})]
        : [new MathSubScript({ children: omml(x.b), subScript: omml(x.e) })];
    case 'pre': return [new MathPreSubSuperScript({children:x.base.flatMap(omml),subScript:x.sub.flatMap(omml),superScript:x.sup.flatMap(omml)})];
    case 'acc': return [new OmmlNode('m:acc',[new OmmlNode('m:accPr',[ommlValue('m:chr',x.mark)]),new OmmlNode('m:e',x.base.flatMap(omml))])];
    case 'bar': return [new OmmlNode('m:bar',[new OmmlNode('m:barPr',[ommlValue('m:pos',x.bottom?'bot':'top')]),new OmmlNode('m:e',x.base.flatMap(omml))])];
    case 'rad': return [new MathRadical({ children: x.c.flatMap(omml), ...(x.degree ? { degree: x.degree.flatMap(omml) } : {}) })];
  }
}

// URI fragment IDs can be percent-escaped; a Word bookmark anchor is a name, not a URI.
// Quote field arguments containing separators or literal quotation marks.
const fieldArg = (value:string):string => /[\s"\\]/.test(value)
  ? '"' + value.replace(/\\/g,'\\\\').replace(/"/g,'\\"') + '"' : value;
const bookmarkAnchor = (href: string): string => {
  const fragment=href.slice(1);
  try { return decodeURIComponent(fragment); } catch { return fragment; }
};

function inline(ctx: Ctx, nodes: PMNode[] | undefined): (TextRun | InternalHyperlink | ExternalHyperlink | ImageRun | FootnoteReferenceRun)[] {
  const out: (TextRun | InternalHyperlink | ExternalHyperlink | ImageRun | FootnoteReferenceRun | CommentRangeStart | CommentRangeEnd)[] = [];
  let control = '';
  const list = nodes ?? [], cid = (n?: PMNode) => { const m = n?.marks?.find((x) => x.type === 'control'); return m ? String(m.attrs?.cid ?? '') + '\u0000' + String(m.attrs?.pr ?? '') : ''; };
  for (const [index, n] of list.entries()) {
    const own = cid(n);
    if (own && own !== control) out.push(holder({ kind: 'sdt', pr: String(n.marks!.find((x) => x.type === 'control')!.attrs?.pr ?? '') }));
    control = own;
    for (const range of CM_EDGES.start.get(n) ?? []) out.push(new CommentRangeStart(range.id));
    for (const name of BM.start.get(n) ?? []) out.push(holder({ kind: 'bmStart', name }));
    // zmiany śledzone na obrazach, polach i przypisach (tekst ma własne przebiegi w:ins/w:del)
    const atomChg = n.type !== 'text' ? n.marks?.find((m) => m.type === 'deletion') ?? n.marks?.find((m) => m.type === 'insertion') : undefined;
    const chgTag = atomChg?.type === 'deletion' ? 'del' : 'ins';
    if (atomChg) out.push(holder({ kind: 'chgStart', tag: chgTag, id: ++CHG_N, author: String(atomChg.attrs?.author || 'Autor'), date: String(atomChg.attrs?.date || new Date().toISOString()) }));
    if (n.type === 'seqField' || n.type==='mergeField' || n.type==='xref') {
      const label=String(n.attrs?.label??'Rysunek'),f=String(n.attrs?.name??'');
      const instr=n.type==='seqField'?`SEQ ${fieldArg(label)} \\* ARABIC`:n.type==='mergeField'?`MERGEFIELD ${fieldArg(f)}`:`REF ${fieldArg(String(n.attrs?.target??''))} \\h`;
      const value=n.type==='seqField'?String(n.attrs?.n??1):n.type==='mergeField'?`«${f}»`:String(n.attrs?.text??'');
      const field=holder({kind:'field',instr,value},runOpts({...n,text:''}));
      const href=n.marks?.find(m=>m.type==='link')?.attrs?.href;
      if(typeof href==='string'&&href)out.push(href.startsWith('#')&&href.length>1
        ? new InternalHyperlink({anchor:bookmarkAnchor(href),children:[field]})
        : new ExternalHyperlink({link:href,children:[field]}));
      else out.push(field);
    } else if (n.type === 'text') {
      const link = n.marks?.find((m) => m.type === 'link');
      const parts = (n.text ?? '').split('\n');
      parts.forEach((part, idx) => {
        const opts = runOpts({ ...n, text: part }, idx > 0 ? { break: 1 } : {});
        if (link?.attrs?.href) {
          const href = String(link.attrs.href);
          // The normal appearance belongs to a character style; only
          // an actual text-style mark produces a direct run color.
          const children = [new TextRun(tabbed({ ...opts, style: 'PakerHyperlink' }) as any)];
          // Hyperlinks are emitted as their own run container. Wrap that
          // container in the tracked revision instead of dropping the mark.
          const revision = n.marks?.find(m=>m.type==='deletion') ?? n.marks?.find(m=>m.type==='insertion');
          const tag = revision?.type==='deletion' ? 'del' : 'ins';
          if(revision)out.push(holder({kind:'chgStart',tag,id:++CHG_N,author:String(revision.attrs?.author || 'Autor'),date:String(revision.attrs?.date || new Date().toISOString())}));
          out.push(href.startsWith('#') && href.length > 1
            ? new InternalHyperlink({ anchor: bookmarkAnchor(href), children })
            : new ExternalHyperlink({ link: href, children }));
          if(revision)out.push(holder({kind:'chgEnd',tag}));
        } else {
          const ins = n.marks?.find((m) => m.type === 'insertion'), del = n.marks?.find((m) => m.type === 'deletion');
          const chg = (m: any) => ({ id: ++CHG_N, author: String(m.attrs?.author || 'Autor'), date: String(m.attrs?.date || new Date().toISOString()) });
          if (del) out.push(new DeletedTextRun({ ...tabbed(opts), ...chg(del) } as any) as any);
          else if (ins) out.push(new InsertedTextRun({ ...tabbed(opts), ...chg(ins) } as any) as any);
          else out.push(new TextRun(tabbed(opts) as any));
        }
      });
    } else if (n.type === 'footnote' && n.attrs?.kind === 'end') {
      const id = ++EN_N;
      EN[id] = { children: noteParagraphs(n.attrs?.text, 20) };
      out.push(new EndnoteReferenceRun(id) as any);
    } else if (n.type === 'footnote') {
      const id = ++FN_N;
      FN[id] = { children: noteParagraphs(n.attrs?.text, 20) };
      out.push(new FootnoteReferenceRun(id));
    } else if (n.type === 'equation') {
      const math=new DMath({ children: omml(parseEq(String(n.attrs?.src ?? ''))) });
      const href=n.marks?.find(m=>m.type==='link')?.attrs?.href;
      if(typeof href==='string'&&href)out.push(href.startsWith('#')&&href.length>1
        ? new InternalHyperlink({anchor:bookmarkAnchor(href),children:[math]})
        : new ExternalHyperlink({link:href,children:[math]}));
      else out.push(math as any);
    } else if (n.type === 'hardBreak') {
      const br=new TextRun({break:1});
      const href=n.marks?.find(m=>m.type==='link')?.attrs?.href;
      if(typeof href==='string'&&href)out.push(href.startsWith('#')&&href.length>1
        ? new InternalHyperlink({anchor:bookmarkAnchor(href),children:[br]})
        : new ExternalHyperlink({link:href,children:[br]}));
      else out.push(br);
    } else if (n.type === 'docChart' && n.attrs?.c) out.push(holder({ kind: 'chart', c: n.attrs.c as ChartNode }));
    else if (n.type === 'docObject' && n.attrs?.o) out.push(holder({ kind: 'object', o: n.attrs.o as KeptNode }));
    else if (n.type === 'image') {
      const img = imageRun(n, ctx);
      if (img) {
        const href = n.marks?.find(m => m.type==='link')?.attrs?.href;
        if(typeof href==='string' && href) out.push(href.startsWith('#')&&href.length>1
          ? new InternalHyperlink({anchor:bookmarkAnchor(href),children:[img]})
          : new ExternalHyperlink({link:href,children:[img]}));
        else out.push(img);
      } else if (n.attrs?.alt) out.push(new TextRun({ text: `[${n.attrs.alt}]` }));
    }
    if (atomChg) out.push(holder({ kind: 'chgEnd', tag: chgTag }));
    for (const name of BM.end.get(n) ?? []) out.push(holder({ kind: 'bmEnd', name }));
    for (const range of CM_EDGES.end.get(n) ?? []) { out.push(new CommentRangeEnd(range.id)); out.push(new TextRun({ children: [new CommentReference(range.id)] })); }
    if (own && cid(list[index + 1]) !== own) out.push(holder({ kind: 'xml', xml: '</w:sdtContent></w:sdt>' }));
  }
  return out as any;
}

function imageRun(n: PMNode, ctx: Ctx): ImageRun | null {
  const src = n.attrs?.src as string | undefined;
  if (!src) return null;
  const d = dataUriToBytes(src);
  if (!d) return null;
  const type = d.mime === 'image/svg+xml' ? 'svg' : d.mime === 'image/png' ? 'png' : d.mime === 'image/jpeg' ? 'jpg' : d.mime === 'image/gif' ? 'gif' : d.mime === 'image/bmp' ? 'bmp' : null;
  if (!type) return null;
  const fallback=type==='svg'?rasterFallback(n.attrs?.svgFallback):null;
  if(type==='svg'&&!fallback)return null;
  const nat = imageSize(d.bytes) ?? (fallback?imageSize(fallback.data):null) ?? { w: 300, h: 200 };
  const { w, h } = fitImage(nat, n.attrs?.width, n.attrs?.height, ctx.area);
  const wrap = n.attrs?.wrap === 'left' || n.attrs?.wrap === 'right' ? n.attrs.wrap : null;
  const floating = wrap ? {
    horizontalPosition: { relative: HorizontalPositionRelativeFrom.COLUMN, align: wrap === 'left' ? HorizontalPositionAlign.LEFT : HorizontalPositionAlign.RIGHT },
    verticalPosition: { relative: VerticalPositionRelativeFrom.PARAGRAPH, offset: 0 },
    wrap: { type: TextWrappingType.SQUARE, side: TextWrappingSide.BOTH_SIDES },
    margins: { top: 50800, bottom: 50800, left: 127000, right: 127000 },
    allowOverlap: false,
  } : undefined;
  return new ImageRun({ type, data: d.bytes, ...(fallback?{fallback}:{}), transformation: { width: w, height: h }, ...(floating ? { floating } : {}), altText: { name: 'obraz', description: n.attrs?.alt ?? '', title: n.attrs?.title ?? '' } } as any);
}

const breaksInto = (n: PMNode | undefined) => !!n && (n.type === 'paragraph' || n.type === 'heading') && !!n.content?.length;

/** Kopia węzła musi zachować granice zakładek i komentarzy przypisane do oryginału. */
function remap(from: PMNode, to: PMNode) {
  if (from === to) return;
  for (const map of [CM_EDGES.start, CM_EDGES.end, BM.start, BM.end] as Map<PMNode, any>[]) if (map.has(from)) map.set(to, map.get(from));
}

function paragraph(node: PMNode, ctx: Ctx, extra: Record<string, any> = {}): Paragraph {
  // Styl nagłówka w naszym pliku jest pogrubiony; nagłówek bez pogrubienia zaznaczamy w tekście.
  if (node.attrs?.nobold === true && node.content && (node.type === 'heading' || node.attrs?.pstyle === 'title'))
    node = { ...node, content: node.content.map((n) => {
      if (n.type !== 'text' || n.marks?.some((m) => m.type === 'bold')) return n;
      const copy = { ...n, marks: [...(n.marks ?? []), { type: 'notBold' }] }; remap(n, copy); return copy;
    }) };
  const base: Record<string, any> = { widowControl: true, children: inline(ctx, node.content), alignment: alignOf(node.attrs), ...extra };
  if(node.attrs?.direction==='rtl'||node.attrs?.direction==='ltr')base.bidirectional=node.attrs.direction==='rtl';
  if(node.attrs?.widowControl!=null)base.widowControl=node.attrs.widowControl===true;
  if(node.attrs?.contextualSpacing!=null)base.contextualSpacing=node.attrs.contextualSpacing===true;
  if(typeof node.attrs?.pbg==='string'&&/^#[0-9a-f]{6}$/i.test(node.attrs.pbg))base.shading={type:ShadingType.CLEAR,fill:node.attrs.pbg.slice(1).toUpperCase(),color:'auto'};
  const border = safeParaBorder(node.attrs?.pbd);
  if (border) base.border = Object.fromEntries(Object.entries(border).map(([k, e]) => [k, { style: e!.style, size: e!.size, color: e!.color, space: e!.space }]));
  if (typeof node.attrs?.pframe === 'string') base.children = [holder({ kind: 'frame', v: node.attrs.pframe }), ...base.children];
  if (node.attrs?.pageBreakBefore === true) base.pageBreakBefore = true;
  if (node.attrs?.keepNext != null) base.keepNext = node.attrs.keepNext;
  if (node.attrs?.keepLines != null) base.keepLines = node.attrs.keepLines;
  if (ctx.inQuote && !base.style) base.style = 'Quote';
  if (node.attrs?.pstyle === 'title') base.style = 'Title';
  if (node.attrs?.pstyle === 'subtitle') base.style = 'Subtitle';
  const tabs = parseTabs(node.attrs?.tabs);
  if (tabs.length) base.tabStops = tabs.map((t) => ({ type: t.kind === 'decimal' ? 'decimal' : t.kind, position: cmToTwip(t.pos), ...(t.leader ? { leader: t.leader } : {}) }));
  Object.assign(base, paraProps({ ...(base.numbering || ctx.inCell ? { spaceAfter: base.numbering ? 2 : 0 } : {}), ...Object.fromEntries(Object.entries(node.attrs ?? {}).filter(([, v]) => v != null)) }, !base.numbering));
  if (base.numbering) {
    // Word rysuje numer czcionką końca akapitu, więc nadajemy mu czcionkę tekstu.
    const first = node.content?.find((n) => n.type === 'text'); if (first) { const o = runOpts({ ...first, text: '' }); const run = Object.fromEntries(['font', 'size', 'color'].filter((k) => o[k] !== undefined).map((k) => [k, o[k]])); if (Object.keys(run).length) base.run = run; }
  }
  const sn = typeof node.attrs?.sname === 'string' ? node.attrs.sname : '';
  if (sn && node.type === 'paragraph' && !base.style && !base.numbering) {
    const stem = 'S_' + (sn.replace(/[^\p{L}\p{N}]/gu, '') || 'Style');
    if (!ctx.styles) ctx.styles = new Map();
    let id=stem, suffix=2;
    // Word style IDs are package-wide. Names differing only in whitespace
    // or punctuation must not accidentally share one style declaration.
    while (ctx.styles.has(id) && ctx.styles.get(id)?.name !== sn) id=stem+'_'+suffix++;
    base.style = id;
    if (!ctx.styles.has(id)) ctx.styles.set(id, { id, name: sn, basedOn: 'Normal', next: id, quickFormat: true, ...(paraProps(node.attrs, true).spacing ? { paragraph: paraProps(node.attrs, true) } : paraProps(node.attrs, true).indent ? { paragraph: paraProps(node.attrs, true) } : {}) });
  }
  if (ctx.inHead && node.attrs?.nobold !== true && !base.heading && !base.style) base.style = HEAD_CELL;
  return new Paragraph(base as any);
}

/** Odstępy, interlinia i wcięcia zapisane bezpośrednio w akapicie (w listach wcięcie daje numeracja). */
function paraProps(a: Record<string, any> | undefined, withIndent: boolean): Record<string, any> {
  const spacing: Record<string, any> = {}, indent: Record<string, any> = {};
  if (a?.spaceBefore != null) spacing.before = Math.round(a.spaceBefore * 20);
  if (a?.spaceAfter != null) spacing.after = Math.round(a.spaceAfter * 20);
  const l = a?.lineHeight ? parseLine(String(a.lineHeight)) : null;
  if (l) { spacing.line = Math.round(l.n * (l.mode === 'auto' ? 240 : 20)); spacing.lineRule = l.mode; }
  if (withIndent) {
    if (a?.indentLeft != null) indent.left = cmToTwip(a.indentLeft);
    if (a?.indentRight != null) indent.right = cmToTwip(a.indentRight);
    if (a?.indentFirst != null) { if (a.indentFirst < 0) indent.hanging = cmToTwip(-a.indentFirst); else indent.firstLine = cmToTwip(a.indentFirst); }
  }
  return { ...(Object.keys(spacing).length ? { spacing } : {}), ...(Object.keys(indent).length ? { indent } : {}) };
}

function listContinuation(ctx: Ctx, level: number): string {
  const id = 'ListContinue' + (level + 1);
  ctx.styles ??= new Map();
  if (!ctx.styles.has(id)) ctx.styles.set(id, {
    id, name: 'List Continue ' + (level + 1), basedOn: 'Normal', next: id,
    paragraph: { indent: { left: 720 * (level + 1) } },
  });
  return id;
}

const listKey = (n: PMNode) => `${n.attrs?.type ?? '1'}|${n.attrs?.lf ?? ''}`;
const hasLook = (n: PMNode): boolean => (n.type === 'orderedList' && !!parseLook(n.attrs?.lf, true)) || (n.content ?? []).some((c) => /^(orderedList|bulletList|listItem)$/.test(c.type) && hasLook(c));
function collectLevels(n: PMNode, level: number, at: Map<number, PMNode>) {
  if (level > 8) return;
  if (n.type === 'orderedList' && !at.has(level)) at.set(level, n);
  for (const item of n.content ?? []) for (const c of item.content ?? []) if (c.type === 'orderedList') collectLevels(c, level + 1, at);
}
const lookStyle = (l: ListLook | null, i: number) => ({ ...(l?.bold ? { run: { bold: true } } : {}), paragraph: { indent: { left: cmToTwip(l?.left ?? defaultLeft(i)), hanging: cmToTwip(l?.hang ?? 0.635) } } });

function listBlocks(node: PMNode, ctx: Ctx, level: number, ref: string | null): Block[] {
  const ordered = node.type === 'orderedList';
  const start = Number(node.attrs?.start ?? 1);
  const explicit = new Map([['a',LevelFormat.LOWER_LETTER],['A',LevelFormat.UPPER_LETTER],
    ['i',LevelFormat.LOWER_ROMAN],['I',LevelFormat.UPPER_ROMAN],['1',LevelFormat.DECIMAL]]).get(node.attrs?.type);
  const own = parseLook(node.attrs?.lf, ordered);
  const shared = ref ? ctx.numbering.find((n) => n.reference === ref)?.look?.[level] : undefined;
  if (shared !== undefined ? shared !== listKey(node) || start !== 1 : explicit || start !== 1) ref = null;
  let reference = ordered ? (ref ?? `ol-${++ctx.olCount}`) : 'bullets';
  if (!ordered && own) {
    reference = 'bl-' + level + '-' + JSON.stringify(own);
    const at = ctx.numbering.findIndex((n) => n.key === reference);
    if (at < 0) ctx.numbering.push({ key: reference, reference: reference = `bl-${ctx.numbering.length + 1}`, levels: Array.from({ length: 9 }, (_, i) => ({ level: i, format: LevelFormat.BULLET, text: i === level ? own.text : ['•', '◦', '▪'][i % 3], alignment: AlignmentType.LEFT, style: lookStyle(i === level ? own : null, i) })) });
    else reference = ctx.numbering[at].reference;
  }
  if (ordered && !ref && hasLook(node)) {
    // Cała wielopoziomowa lista w jednej definicji, żeby „%1.%2.” znało numer z wyższego poziomu.
    const at = new Map<number, PMNode>(); collectLevels(node, level, at);
    ctx.numbering.push({
      reference, look: Object.fromEntries([...at].map(([i, n]) => [i, listKey(n)])),
      levels: Array.from({ length: 9 }, (_, i) => {
        const n = at.get(i), l = n ? parseLook(n.attrs?.lf, true) : null, legal = (n ?? node).attrs?.ls === 'legal' || node.attrs?.ls === 'legal';
        const fmt = new Map([['a', LevelFormat.LOWER_LETTER], ['A', LevelFormat.UPPER_LETTER], ['i', LevelFormat.LOWER_ROMAN], ['I', LevelFormat.UPPER_ROMAN]]).get(n?.attrs?.type);
        return { level: i, start: i === level && Number.isSafeInteger(start) && start >= 0 ? start : 1, format: fmt ?? (n || legal ? LevelFormat.DECIMAL : [LevelFormat.DECIMAL, LevelFormat.LOWER_LETTER, LevelFormat.LOWER_ROMAN][i % 3]),
          text: l?.text ?? (legal ? Array.from({ length: i + 1 }, (_, k) => `%${k + 1}`).join('.') + '.' : `%${i + 1}.`), alignment: AlignmentType.LEFT, style: lookStyle(l, i) };
      }),
    });
  } else if (ordered && !ref) {
    ctx.numbering.push({
      reference,
      levels: Array.from({ length: 9 }, (_, i) => ({
        level: i,
        start: i === level && Number.isSafeInteger(start) && start >= 0 ? start : 1,
        format: i === level && explicit && !node.attrs?.ls ? explicit : node.attrs?.ls === 'outline' ? [LevelFormat.UPPER_ROMAN, LevelFormat.UPPER_LETTER, LevelFormat.DECIMAL, LevelFormat.LOWER_LETTER][i % 4] : node.attrs?.ls === 'legal' ? LevelFormat.DECIMAL : [LevelFormat.DECIMAL, LevelFormat.LOWER_LETTER, LevelFormat.LOWER_ROMAN][i % 3],
        text: node.attrs?.ls === 'legal' ? Array.from({ length: i + 1 }, (_, k) => `%${k + 1}`).join('.') + '.' : `%${i + 1}.`,
        alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 720 * (i + 1), hanging: 360 } } },
      })),
    });
  }
  const out: Block[] = [];
  for (const item of node.content ?? []) {
    let numbered = false;
    for (const child of item.content ?? []) {
      if (child.type === 'bulletList' || child.type === 'orderedList') {
        out.push(...listBlocks(child, ctx, Math.min(level + 1, 8), ordered && child.type === 'orderedList' ? reference : null));
      } else if (child.type === 'paragraph') {
        out.push(paragraph(child, ctx, numbered ? { style: listContinuation(ctx, level), ...(own ? { indent: { left: cmToTwip(own.left) } } : {}) } : { numbering: { reference, level } }));
        numbered = true;
      } else {
        out.push(...block(child, ctx));
      }
    }
  }
  return out;
}

function tableBlock(node: PMNode, ctx: Ctx): Table {
  const rowsN = node.content ?? [];
  const layout=tableLayout(node.attrs);
  const target=tableAvailableWidth(layout,ctx.area.w);
  const columnWidths=layoutColumnWidths(layout,tableWidths(rowsN[0]?.content??[],target,rowsN),ctx.area.w).map(w=>Math.max(1,Math.round(w*15)));
  const cols=columnWidths.length;
  const occupied = Array(cols).fill(0);
  let col = 0;
  const border = { style: BorderStyle.SINGLE, size: 4, color: '999999' };
  const borders = { top: border, bottom: border, left: border, right: border };
  const noBorder = { style: BorderStyle.NONE, size: 0, color: 'auto' };
  const rows = rowsN.map(
    (tr, index) => {
      col = 0;
      return new TableRow({
        cantSplit: tr.attrs?.rowSplit!==true,
        ...(rowHeight(tr.attrs?.rowHeight)?{height:{value:rowHeight(tr.attrs?.rowHeight)!,rule:tr.attrs?.rowHeightMode==='exact'?'exact':'atLeast'}}:{}),
        tableHeader: (tr.content ?? []).every((c) => c.type === 'tableHeader') && (tr.content ?? []).length > 0,
        children: (tr.content ?? []).map((tc) => {
          const colspan = Number(tc.attrs?.colspan) || 1;
          const rowspan = Number(tc.attrs?.rowspan) || 1;
          while (occupied[col] > index) col++;
          const width = columnWidths.slice(col, col + colspan).reduce((a,b) => a+b, 0);
          occupied.fill(index + rowspan, col, col + colspan);
          col += colspan;
          // Cell interiors are narrower than the page; constrain nested
          // tables and inline images to their actual available width.
          const padding={...DOCX_CELL_PADDING,...normalPadding(tc.attrs?.cellPadding)};
          const vb=normalBorders(tc.attrs?.cellBorders);
          const cellBorders={...borders};
          for(const k of CELL_SIDES){const edge=vb?.[k];if(edge)cellBorders[k]={style:edge.style,size:edge.size,color:edge.color} as typeof border;}
          const va=cellVAlign(tc.attrs?.valign),direction=cellDirection(tc.attrs?.cellDirection);
          const outer=ctx.area;
          ctx.area={...outer,w:Math.max(1,Math.min(outer.w,Math.floor((width-padding.left-padding.right)/15)))};
          let children:Block[];
          const wasCell=ctx.inCell,wasHead=ctx.inHead;ctx.inCell=true;ctx.inHead=tc.type==='tableHeader';
          try{children=spaceTables((tc.content ?? []).flatMap((b) => block(b, ctx)));}
          finally{ctx.area=outer;ctx.inCell=wasCell;ctx.inHead=wasHead;}
          if (!children.length) children = [new Paragraph({})];
          return new TableCell({
            children,
            columnSpan: colspan > 1 ? colspan : undefined,
            rowSpan: rowspan > 1 ? rowspan : undefined,
            width: { size: width, type: WidthType.DXA },
            borders: tc.attrs?.bd === 'none' ? { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder } : cellBorders,
            shading: tc.attrs?.bg && /^#[0-9a-f]{6}$/i.test(tc.attrs.bg) ? { type: ShadingType.CLEAR, fill: tc.attrs.bg.slice(1).toUpperCase(), color: 'auto' } : tc.type === 'tableHeader' ? { type: ShadingType.CLEAR, fill: 'EEEEEE', color: 'auto' } : undefined,
            margins:padding,
            ...(va?{verticalAlign:va}:{}),
            ...(direction?{textDirection:direction==='vertical-rl'?'tbRl':'lrTb'}:{}),
          });
        }),
      });
    });
  return new Table({
    rows,
    width: layout.tableWidthMode==='percent'&&layout.tableWidth!=null?{size:layout.tableWidth/50,type:WidthType.PERCENTAGE}:
      {size:columnWidths.reduce((a,b)=>a+b,0),type:WidthType.DXA},
    columnWidths, layout: layout.tableAutoFit?TableLayoutType.AUTOFIT:TableLayoutType.FIXED,
    ...(layout.tableAlign?{alignment:layout.tableAlign}:{}),
    ...(layout.tableIndent!=null?{indent:{size:layout.tableIndent,type:WidthType.DXA}}:{}),
    ...(layout.tableRTL?{visuallyRightToLeft:true}:{}),
    ...(layout.tableSpacing!=null?{cellSpacing:{type:'dxa' as const,value:layout.tableSpacing}}:{}),
  });
}

// Word wymaga akapitu na końcu komórki/dokumentu i między sąsiednimi tabelami.
function spaceTables(blocks: Block[]): Block[] {
  const out: Block[] = [];
  blocks.forEach((b, i) => {
    out.push(b);
    if (b instanceof Table && (i === blocks.length - 1 || blocks[i + 1] instanceof Table)) out.push(new Paragraph({}));
  });
  return out;
}

function block(node: PMNode, ctx: Ctx): Block[] {
  switch (node.type) {
    case 'paragraph': return [paragraph(node, ctx)];
    case 'heading': {
      const lvl = Math.min(Math.max(Number(node.attrs?.level) || 1, 1), 6);
      return [paragraph(node, ctx, { heading: HEADINGS[lvl - 1] })];
    }
    case 'bulletList': case 'orderedList': return listBlocks(node, ctx, 0, null);
    case 'blockquote': {
      const prev = ctx.inQuote;
      ctx.inQuote = true;
      const r = (node.content ?? []).flatMap((c) => block(c, ctx));
      ctx.inQuote = prev;
      return r;
    }
    case 'codeBlock': {
      const text = (node.content ?? []).map((c) => c.text ?? '').join('');
      return [new Paragraph({
        style:'PakerCodeBlock',
        children:text.split(/\r\n?|\n/).map((line,i)=>new TextRun(tabbed({text:line,font:'Courier New',size:20,...(i?{break:1}:{})}) as any)),
        shading:{type:ShadingType.CLEAR,fill:'F2F2F2',color:'auto'}
      })];
    }
    case 'pageBreak': return [new Paragraph({ children: [new PageBreak()] })];
    case 'horizontalRule':
      return [new Paragraph({ border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: '999999', space: 1 } } })];
    case 'table': return [tableBlock(node, ctx)];
    case 'wordShape': {
      const s = node.attrs?.s as ShapeData, outer = ctx.area, kids = node.content ?? [], quote = ctx.inQuote;
      ctx.area = { ...outer, w: Math.max(1, Math.min(outer.w, Math.floor(s.w - (s.pad?.[1] ?? 9.6) - (s.pad?.[3] ?? 9.6)))) }; ctx.inQuote = false;
      let inner: Block[]; try { inner = spaceTables(kids.flatMap((c) => block(c, ctx))); } finally { ctx.area = outer; ctx.inQuote = quote; }
      // Kształt bez tekstu zapisujemy bez pustego pola tekstowego.
      const text = !!s.box || kids.length > 1 || !!kids[0]?.content?.length;
      return [new Paragraph({ children: [holder({ kind: 'boxStart', s, text })] }), ...inner, new Paragraph({ children: [holder({ kind: 'boxEnd' })] })];
    }
    case 'image': return [new Paragraph({ children: inline(ctx, [node]), alignment: alignOf(node.attrs) })];
    default:
      return (node.content ?? []).flatMap((c) => block(c, ctx));
  }
}

function hfParagraph(text:string,position:'left'|'center'|'right'|null,width:number,total=false,page:PageSetup,kind:'header'|'footer'):Paragraph {
  const kids:TextRun[]=[];
  const size=Math.round((page.hfSize??10)*2),color=(page.hfColor??'#555555').slice(1).toUpperCase();
  const run=(t:string,br=0)=>new TextRun({text:t,size,color,...(br?{break:br}:{})});
  const num=()=>new TextRun({children:[PageNumber.CURRENT],size,color});
  const align=kind==='header'?page.headerAlign:page.footerAlign;
  if(!position&&hfRich(text)){
    text.split('\n').forEach((line,i)=>hfParts(line).forEach((p,k)=>{
      const br=i&&!k?{break:1}:{};
      if(p.field)kids.push(new TextRun({children:[p.field==='page'?PageNumber.CURRENT:PageNumber.TOTAL_PAGES],size,color,...br}));
      else kids.push(new TextRun({...tabbed({text:p.text}),size,color,...br} as any));
    }));
    return new Paragraph({spacing:{after:0},...(text.includes('\t')?{alignment:AlignmentType.LEFT,tabStops:[{type:TabStopType.CENTER,position:Math.round(width/2)},{type:TabStopType.RIGHT,position:width}]}:{alignment:align??AlignmentType.CENTER}),children:kids});
  }
  const numbers=()=>{kids.push(num());if(total)kids.push(run(' / '),new TextRun({children:[PageNumber.TOTAL_PAGES],size,color}));};
  if(text)text.replace(/\r\n?/g,'\n').split('\n').forEach((line,i)=>kids.push(run(line,i?1:0)));
  if(position==='right'){
    kids.push(new TextRun({children:[new Tab()],size}),num());
    if(total)kids.push(run(' / '),new TextRun({children:[PageNumber.TOTAL_PAGES],size,color}));
    return new Paragraph({tabStops:[{type:TabStopType.RIGHT,position:width}],children:kids});
  }
  if(position){if(text)kids.push(run('  ·  '));numbers();}
  return new Paragraph({alignment:position==='left'?AlignmentType.LEFT:position?AlignmentType.CENTER:align??AlignmentType.CENTER,children:kids});
}

export function buildDocx(json: PMNode, title = 'Dokument', page: PageSetup = defaultPage()): Document {

  FN = {}; FN_N = 0; EN = {}; EN_N = 0;
  json = expandToc(json);
  CM_EDGES = commentEdges(json);
  CM = CM_EDGES.ranges.map(({id,mark})=>{
    const date=new Date(String(mark.attrs?.date??''));
    return {id,author:String(mark.attrs?.author||'Autor'),date:Number.isFinite(date.getTime())?date:new Date(),children:noteParagraphs(mark.attrs?.text)};
  });
  markerId = Math.max(Date.now(), markerId + 1);
  MARKS = []; BM = bookmarkEdges(json);
  const ctx: Ctx = { area: printableArea(page), olCount: 0, numbering: [], inQuote: false };
  // strona tytułowa przy kilku kolumnach to osobna, jednokolumnowa sekcja
  const all = json.content ?? [];
  const cut = page.cols > 1 ? all.findIndex((n) => n.type === 'pageBreak' && n.attrs?.title) : -1;
  // sekcje: strona tytułowa, zwykły tekst (kolumny strony) i fragmenty z własnymi kolumnami
  type Start = 'nextPage' | 'continuous';
  const segs: { cols: number; gap: number; line: boolean; page: PageSetup; children: Block[]; type: Start; filler?: boolean }[] = [];
  const addSeg = (nodes: PMNode[], cols: number, gap: number, line: boolean, own: PageSetup, type: Start) => {
    ctx.area = printableArea(own, cols, gap);
    // Podział strony dołączamy do następnego akapitu: osobny pusty akapit na końcu pełnej strony dawałby pustą kartkę.
    const children = spaceTables(nodes.flatMap((n, i) => {
      const next = nodes[i + 1], prev = nodes[i - 1];
      if (n.type === 'pageBreak' && breaksInto(next)) return [];
      return block(n.type !== 'pageBreak' && prev?.type === 'pageBreak' && breaksInto(n) ? { ...n, attrs: { ...n.attrs, pageBreakBefore: true } } : n, ctx);
    }));
    if (children.length) segs.push({ cols, gap, line, page: own, children, type, filler: nodes[nodes.length - 1]?.type === 'table' });
  };
  if (cut > 0) addSeg(all.slice(0, cut), 1, page.colGap, false, page, 'nextPage');
  // Nowa strona po stronie tytułowej i przy każdej zmianie ułożenia kartki; poza tym sekcje idą dalej na tej samej stronie.
  let fresh = cut > 0;
  const start = (): Start => { const type = fresh ? 'nextPage' : 'continuous'; fresh = false; return type; };
  const addRun = (nodes: PMNode[], own: PageSetup) => {
    let run: PMNode[] = [];
    const flush = () => { if (run.length) addSeg(run, own.cols, own.colGap, own.colLine === true, own, start()); run = []; };
    for (const n of nodes) {
      if (n.type === 'columns') { flush(); addSeg(n.content ?? [], Number(n.attrs?.count) || 2, Number(n.attrs?.gap ?? page.colGap), n.attrs?.line === true, own, start()); }
      else run.push(n);
    }
    flush();
  };
  let plain: PMNode[] = [];
  const addPlain = () => { if (plain.length) addRun(plain, page); plain = []; };
  for (const n of dropEdgeBreaks(cut > 0 ? all.slice(cut + 1) : all)) {
    if (n.type !== 'pageSection') { plain.push(n); continue; }
    addPlain(); fresh = true; addRun(n.content ?? [], sectionPage(page, n.attrs ?? {})); fresh = true;
  }
  addPlain();
  // ostatnia sekcja dokumentu wyznacza kolumny strony, więc po fragmencie z własnymi kolumnami dokładamy pusty akapit
  if (segs.length && (all[all.length - 1] as PMNode).type === 'columns') segs.push({ cols: page.cols, gap: page.colGap, line: page.colLine === true, page, children: [new Paragraph({})], type: 'continuous' });
  if (!segs.length) segs.push({ cols: page.cols, gap: page.colGap, line: page.colLine === true, page, children: [new Paragraph({})], type: 'nextPage' });
  // Akapit po tabeli na końcu kartki tylko trzyma ustawienia strony: bardzo niski nie tworzy pustej strony.
  segs.forEach((s, i) => {
    if (segs[i + 1]?.type === 'nextPage' && s.children[s.children.length - 2] instanceof Table && s.children[s.children.length - 1] instanceof Paragraph && s.filler)
      s.children[s.children.length - 1] = new Paragraph({ spacing: { before: 0, after: 0, line: 20, lineRule: 'exact' } });
  });
  const children = segs[0]!.children;
  const bullets = {
    reference: 'bullets',
    levels: Array.from({ length: 9 }, (_, i) => ({
      level: i, format: LevelFormat.BULLET, text: ['•', '◦', '▪'][i % 3], alignment: AlignmentType.LEFT,
      style: { paragraph: { indent: { left: 720 * (i + 1), hanging: 360 } } },
    })),
  };
  const heading = (n: number, size: number, before = 240) => ({
    id: `Heading${n}`, name: `heading ${n}`, basedOn: 'Normal', next: 'Normal', quickFormat: true,
    run: { size, bold: true, font: 'Calibri' },
    paragraph: { spacing: { before, after: 120 }, keepNext: true, outlineLevel: n - 1 },
  });
  const doc = (sections: any[]) => new Document({
    creator: 'Office by Paker',
    ...(page.diffEven ? { evenAndOddHeaderAndFooters: true } : {}),
    title,
    ...(() => { return Object.keys(FN).length ? { footnotes: FN } : {}; })(),
    ...(() => { return Object.keys(EN).length ? { endnotes: EN } : {}; })(),
    ...(CM.length ? { comments: { children: CM } } : {}),
    numbering: { config: [bullets, ...ctx.numbering.map(({ reference, levels }) => ({ reference, levels }))] },
    styles: {
      default: {
        document: { run: { font: 'Calibri', size: 22 }, paragraph: { spacing: { after: 120, line: 276, lineRule: 'auto' } } },
        title: { run: { size: 52, bold: true }, paragraph: { spacing: { after: 160 } } },
      },
      characterStyles: [
        { id: 'PakerHyperlink', name: 'Paker Hyperlink', basedOn: 'DefaultParagraphFont',
          run: { color: '0563C1', underline: { type: UnderlineType.SINGLE } } },
      ],
      paragraphStyles: [
        { id:'PakerCodeBlock', name:'Paker Code Block', basedOn:'Normal', next:'Normal', run:{font:'Courier New',size:20},
          paragraph:{spacing:{after:0}} },
        { id: HEAD_CELL, name: 'Paker Table Heading', basedOn: 'Normal', next: HEAD_CELL, run: { bold: true } },
        { id: 'Subtitle', name: 'Subtitle', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 28, color: '555555' }, paragraph: { spacing: { after: 200 } } },
        { id: 'Quote', name: 'Quote', basedOn: 'Normal', next: 'Normal', quickFormat: true,
          paragraph: { indent: { left: 720 }, border: { left: { style: BorderStyle.SINGLE, size: 12, color: 'AAAAAA', space: 8 } } } },
        heading(1, 40, 360), heading(2, 32), heading(3, 28), heading(4, 24), heading(5, 22), heading(6, 22), ...((ctx.styles ? [...ctx.styles.values()] : []) as any[])],
    },
    sections,
  });
  const column = (x: (typeof segs)[number]) => ({ count: x.cols, space: cmToTwip(x.gap), equalWidth: true, ...(x.line && x.cols > 1 ? { separate: true } : {}) });
  const layoutOf = (page: PageSetup) => {
  const width = cmToTwip(contentCm(page));
  const hf=(kind:'header'|'footer',variant:'default'|'first'|'even')=>{
    const text=kind==='header'?(variant==='first'?page.headerFirst:variant==='even'?page.headerEven:page.header):
      (variant==='first'?page.footerFirst:variant==='even'?page.footerEven:page.footer);
    return hfParagraph(text,pageNumPosition(pageVariant(page,variant),kind),width,page.numTotal===true,page,kind);
  };
  const pageNumbers={...(safePageStart(page.numStart)!==1?{start:safePageStart(page.numStart)}:{}),
    ...(safePageFormat(page.numFormat)!=='decimal'?{formatType:safePageFormat(page.numFormat)}:{})};
  const made: any =
      {
        properties: {
          ...(page.diffFirst ? { titlePage: true } : {}),
          page: {
            size: { width: cmToTwip(page.w), height: cmToTwip(page.h), orientation: page.landscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT },
            ...(Object.keys(pageNumbers).length?{pageNumbers}:{}),
            ...(page.border?{borders:{pageBorders:{offsetFrom:PageBorderOffsetFrom.PAGE},...Object.fromEntries(['Top','Right','Bottom','Left'].map(k=>['pageBorder'+k,{style:page.border!.style,size:page.border!.size,color:page.border!.color,space:Math.min(31,Math.round(page.border!.space))}]))}}:{}),
            margin: { top: cmToTwip(page.mt), bottom: cmToTwip(page.mb), left: cmToTwip(page.ml), right: cmToTwip(page.mr), header:page.headerDist!=null?cmToTwip(Math.max(0,Math.min(page.mt,page.headerDist))):709, footer:page.footerDist!=null?cmToTwip(Math.max(0,Math.min(page.mb,page.footerDist))):709 },
          },
        },
        ...((page.header || pageNumPosition(page.num,'header') || page.diffFirst || page.diffEven || page.watermark) ? { headers: {
          default: new Header({children:[hf('header','default')]}),
          ...(page.diffEven?{even:new Header({children:[hf('header','even')]})}:{}),
          ...(page.diffFirst?{first:new Header({children:[hf('header','first')]})}:{}),
        }}:{}),
        ...((page.footer || pageNumPosition(page.num,'footer') || page.diffFirst || page.diffEven) ? { footers: {
          default: new Footer({children:[hf('footer','default')]}),
          ...(page.diffEven?{even:new Footer({children:[hf('footer','even')]})}:{}),
          ...(page.diffFirst?{first:new Footer({children:[hf('footer','first')]})}:{}),
        }}:{}),
      };
  return made;
  };
  const main = layoutOf(segs[0]!.page), whole = { ...main, properties: { ...main.properties, ...(segs[0]!.cols > 1 ? { column: column(segs[0]!) } : {}) }, children };
  if (segs.length === 1) return doc([whole]);
  const layouts = new Map([[segs[0]!.page, main]]);
  const following = (own: PageSetup) => {
  const made = layouts.get(own) ?? layouts.set(own, layoutOf(own)).get(own);
  const { titlePage: _t, ...rest } = made.properties;
  // Continuous sections must not restart page numbers.
  if(rest.page.pageNumbers){const {start:_start,...following}=rest.page.pageNumbers;rest.page={...rest.page,pageNumbers:Object.keys(following).length?following:undefined};}
  const noFirst = (h?: Record<string, unknown>) => (h ? Object.fromEntries(Object.entries(h).filter(([k]) => k !== 'first')) : undefined);
  return { properties: rest, headers: noFirst(made.headers), footers: noFirst(made.footers) };
  };
  return doc(segs.map((s, i) => {
    if (i === 0) return whole;
    const own = following(s.page);
    return { ...own, properties: { ...own.properties, column: column(s), type: s.type }, children: s.children };
  }));
}

const watermarkRun = (text: string, i: number) =>
  `<w:r><w:pict><v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e"><v:path textpathok="t"/><v:textpath on="t" fitshape="t"/></v:shapetype>` +
  `<v:shape id="PowerPlusWaterMarkObject${i}" o:spid="_x0000_s${2049 + i}" type="#_x0000_t136" style="position:absolute;margin-left:0;margin-top:0;width:460pt;height:115pt;rotation:315;z-index:-251655168;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin" o:allowincell="f" fillcolor="silver" stroked="f"><v:fill opacity=".5"/>` +
  `<v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt" string="${esc(text)}"/></v:shape></w:pict></w:r>`;

/** Znak wodny trafia do każdego nagłówka (tak zapisuje go Word). */
async function addWatermark(zip: PakerZip, text: string) {
  let i = 0;
  for (const name of Object.keys(zip.files).filter((f) => /^word\/header\d*\.xml$/.test(f))) {
    let xml = await zip.file(name)!.async('string');
    if (!/xmlns:v=/.test(xml)) xml = xml.replace('<w:hdr ', '<w:hdr xmlns:v="urn:schemas-microsoft-com:vml" ');
    if (!/xmlns:o=/.test(xml)) xml = xml.replace('<w:hdr ', '<w:hdr xmlns:o="urn:schemas-microsoft-com:office:office" ');
    const run = watermarkRun(text, ++i);
    xml = xml.replace(/<w:p(\s[^>]*)?\/>/, '<w:p$1></w:p>').replace(/(<w:p(?:\s[^>]*)?>)(<w:pPr\/>|<w:pPr>[\s\S]*?<\/w:pPr>)?/, (_m, p, pr = '') => p + pr + run);
    zip.file(name, xml);
  }
}

export async function exportDocx(json: PMNode, title?: string, page?: PageSetup): Promise<Uint8Array> {
  const prepared=await prepareDocxImages(json);
  const document = buildDocx(prepared, title, page);
  // Capture before the first await. Another export can build its own fields during packing.
  const marks = MARKS, exportId = markerId;
  const buf = await Packer.toArrayBuffer(document);
  const notes=[wordNoteXml(page?.footnoteSettings,'foot'),wordNoteXml(page?.endnoteSettings,'end')].join('');
  if (!marks.length && !page?.watermark && !notes) return new Uint8Array(buf);
  const zip = await PakerZip.loadAsync(buf);
  if (marks.length) {
    const parts: Parts = { zip, rels: [], ct: [], ns: {}, count: { n: 0 }, charts: 0, id: 5000 };
    for (const m of marks) if (m.kind === 'chart') m.xml = await chartRun(m.c, parts); else if (m.kind === 'object') m.xml = objectXml(m.o, parts);
    const body = placeBoxes(fillMarks(await zip.file('word/document.xml')!.async('string'), marks, exportId), marks, () => ++parts.id);
    zip.file('word/document.xml', await finishParts(parts, body));
  }
  if (page?.watermark) await addWatermark(zip, page.watermark);
  if(notes){
    const part=zip.file('word/settings.xml');if(!part)throw new Error('Brak części ustawień DOCX.');
    let xml=await part.async('string');
    // Only the XML just generated by the docx library is patched. Retain any
    // separator references produced by the library; emit properties in schema order.
    for(const kind of ['foot','end'] as NoteKind[]){
      const value=kind==='foot'?page?.footnoteSettings:page?.endnoteSettings;
      const child=wordNoteProperties(value,kind);if(!child)continue;
      const tag=kind==='foot'?'footnotePr':'endnotePr';
      const re=new RegExp('<w:'+tag+'(?:\\s[^>]*)?>([\\s\\S]*?)</w:'+tag+'>|<w:'+tag+'(?:\\s[^>]*)?\\s*/>');
      if(re.test(xml))xml=xml.replace(re,(_,inside='')=>{
        const remaining=inside.replace(/<w:(pos|numFmt|numStart|numRestart)\b[^>]*\/>|<w:(pos|numFmt|numStart|numRestart)\b[^>]*>[\s\S]*?<\/w:\2>/g,'');
        return '<w:'+tag+'>'+child+remaining+'</w:'+tag+'>';
      });
      else{
        const at=kind==='foot'&&xml.includes('<w:endnotePr')?xml.indexOf('<w:endnotePr'):xml.indexOf('<w:compat');
        const end=at>=0?at:xml.lastIndexOf('</w:settings>');
        if(end<0)throw new Error('Niepoprawna część ustawień DOCX.');
        xml=xml.slice(0,end)+wordNoteXml(value,kind)+xml.slice(end);
      }
    }
    zip.file('word/settings.xml',xml);
  }
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}





