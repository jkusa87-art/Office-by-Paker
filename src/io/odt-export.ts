import { odfNoteXml } from './note-format';
import { tableLayout, tableAvailableWidth, layoutColumnWidths } from './table-layout';
import { characterProps, safeUnderline, safeUnderlineInk } from './writer-run';
import { CELL_SIDES, cellVAlign, cellDirection, ODT_CELL_PADDING, normalPadding, normalBorders, borderCss, rowHeight } from './table-format';
import { fitImage, printableArea } from './page';
import { tableWidths } from './util';
// Eksport JSON-a ProseMirror -> ODT (OpenDocument Text, ISO/IEC 26300). Własny zapis.
import { eqPlain } from '../writer/equation';
import { mathmlDocument } from './mathml';
import { rasterFallback } from './raster-image';
import PakerZip from './paker-zip.mjs';
import { odfChart, odtControlOpen, odtParaBorder, odtShape } from './odt-objects';
import type { ChartNode, KeptNode, ShapeData } from './word-objects';
import { parseLine } from './para';
import { defaultLeft, hfParts, hfRich, parseLook, parseTabs, type ListLook } from './tabs-lists';
import { bookmarkEdges, commentEdges, expandToc, PMNode, PMMark, colorToHex, dataUriToBytes, esc, extFromMime, firstFontFamily, quoteFontFamily, imageSize, sizeToPt } from './util';
import { PageSetup, defaultPage, dropEdgeBreaks, sectionPage, contentCm, pageW, pageH, pageVariant, pageNumPosition, safePageStart, safePageFormat, odfPageFormat, formatPageNumber, noteLabel } from './page';

const NS = [
  'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"',
  'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"',
  'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"',
  'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"',
  'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"',
  'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"',
  'xmlns:xlink="http://www.w3.org/1999/xlink"',
  'xmlns:dc="http://purl.org/dc/elements/1.1/"',
  'xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0"',
  'xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"',
  'xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"',
].join(' ');

const PX_TO_CM = 2.54 / 96;
const cm = (px: number) => `${(px * PX_TO_CM).toFixed(3)}cm`;


/** W `extraPara` po znaku \u0001 mogą stać gotowe elementy potomne (tabulatory), a po \u0002 cechy tekstu. */
function paraXml(extra: string): string {
  const [head, text = ''] = extra.split('\u0002'), [attrs, children = ''] = head!.split('\u0001');
  return `<style:paragraph-properties ${attrs!.trim()}${children ? `>${children}</style:paragraph-properties>` : '/>'}${text ? `<style:text-properties ${text}/>` : ''}`;
}

const columnsXml = (count: number, gap: number, line?: boolean) => `<style:columns fo:column-count="${count}" fo:column-gap="${gap}cm"${line ? '><style:column-sep style:width="0.018cm" style:color="#000000" style:height="100%" style:vertical-align="top" style:style="solid"/></style:columns>' : '/>'}`;

class Ctx {
  listFormats = new Set<string>();
  listStyles = new Map<string, string>(); // definicja poziomów -> nazwa
  inCell = false;
  area: ReturnType<typeof printableArea>;
  own: PageSetup; // kartka bieżącego fragmentu (pionowa lub pozioma)
  constructor(public page: PageSetup) { this.area = printableArea(page); this.own = page; }
  textStyles = new Map<string, string>(); // klucz -> nazwa
  textStyleXml: string[] = [];
  paraStyles = new Map<string, string>();
  paraStyleXml: string[] = [];
  namedStyles = new Map<string, string>();
  private namedIds = new Map<string, string>();
  namedStyle(sname: string, props: string): string {
    let id = this.namedIds.get(sname);
    if (!id) {
      id = `PakerNamed${this.namedIds.size + 1}`;
      this.namedIds.set(sname, id);
      this.namedStyles.set(id, `<style:style style:name="${id}" style:display-name="${esc(sname)}" style:family="paragraph" style:parent-style-name="Standard" style:class="text">${props ? paraXml(props) : ''}</style:style>`);
    }
    return id;
  }
  pictures: { name: string; bytes: Uint8Array; mime: string }[] = [];
  formulas: {name:string;xml:string}[]=[];
  tableN = 0;
  tableStyleXml: string[] = [];
  frameN = 0;
  regions: string[] = [];
  bm: ReturnType<typeof bookmarkEdges> = { start: new Map(), end: new Map() };
  cm: ReturnType<typeof commentEdges> = { start: new Map(), end: new Map(), ranges: [] };
  sequences = new Set<string>();
  sectionIndex = 0;
  secStyles = new Set<string>();
  charts: { name: string; xml: string }[] = [];
  shapeN = 0;
  /** kształty czekające na akapit, do którego są zakotwiczone */
  floating = '';
  takeFloating() { const x = this.floating; this.floating = ''; return x; }
  restFloating() { const x = this.takeFloating(); return x ? `<text:p text:style-name="Standard">${x}</text:p>` : ''; }
  chgN = 0;
  chgIds = new Map<string, string>();

  textStyle(marks: PMMark[]): { style: string | null; link: string | null } {
    const props: string[] = [];
    let link: string | null = null;
    for (const m of marks) {
      switch (m.type) {
        case 'bold': props.push('fo:font-weight="bold"'); break;
        case 'italic': props.push('fo:font-style="italic"'); break;
        case 'underline': {
          const kind=safeUnderline(m.attrs?.kind),ink=safeUnderlineInk(m.attrs?.ink);
          props.push(`style:text-underline-style="${kind==='dotted'||kind==='dash'||kind==='wave'?kind:'solid'}"${kind==='double'?' style:text-underline-type="double"':''} style:text-underline-width="auto" style:text-underline-color="${ink??'font-color'}"`);break;
        }
        case 'strike': props.push('style:text-line-through-style="solid"'+(m.attrs?.double===true?' style:text-line-through-type="double"':''));break;
        case 'characterFormat': {
          const p=characterProps(m.attrs??{});
          if(p.caps==='all')props.push('fo:text-transform="uppercase"');else if(p.caps==='small')props.push('fo:font-variant="small-caps"');
          if(p.spacing!==undefined)props.push(`fo:letter-spacing="${p.spacing}pt"`);
          if(p.language){const region=p.language.split('-').find((v,i)=>i>0&&/^[A-Z]{2}$/.test(v));props.push(`fo:language="${p.language.split('-')[0]}"${region?` fo:country="${region}"`:''} style:rfc-language-tag="${p.language}"`);}
          if(p.emphasis)props.push(`style:text-emphasize="${p.emphasis==='underDot'?'dot below':p.emphasis==='comma'?'accent above':p.emphasis+' above'}"`);
          if(p.scale!==undefined)props.push(`style:text-scale="${p.scale}%"`);
          if(p.kerning!==undefined){const fontSize=sizeToPt(marks.find(m=>m.type==='textStyle')?.attrs?.fontSize)??11;props.push(`style:letter-kerning="${p.kerning!=='off'&&fontSize>=p.kerning?'true':'false'}"`);}
          break;
        }
        case 'superscript': props.push('style:text-position="super 58%"'); break;
        case 'subscript': props.push('style:text-position="sub 58%"'); break;
        case 'code': props.push('fo:font-family="\'Courier New\'"'); break;
        case 'link': link = m.attrs?.href ?? null; break;
        case 'highlight': props.push(`fo:background-color="#${colorToHex(m.attrs?.color) ?? 'FFFF00'}"`); break;
        case 'textStyle': {
          const c = colorToHex(m.attrs?.color);
          if (c) props.push(`fo:color="#${c}"`);
          const pt = sizeToPt(m.attrs?.fontSize);
          if (pt) props.push(`fo:font-size="${pt}pt"`);
          const ff = m.attrs?.fontFamily as string | undefined;
          if (ff) {
            const family=firstFontFamily(ff);
            if(family) props.push(`fo:font-family="${esc(/[,"'\\]/.test(family) ? quoteFontFamily(family) : family)}"`);
          }
          break;
        }
        default: break;
      }
    }
    if (!props.length) return { style: null, link };
    const key = props.join(' ');
    let name = this.textStyles.get(key);
    if (!name) {
      name = `T${this.textStyles.size + 1}`;
      this.textStyles.set(key, name);
      this.textStyleXml.push(`<style:style style:name="${name}" style:family="text"><style:text-properties ${key}/></style:style>`);
    }
    return { style: name, link };
  }

  paraStyle(parent: string, align?: string | null, extraPara = ''): string {
    const a = align === 'center' ? 'center' : align === 'right' ? 'end' : align === 'justify' ? 'justify' : align === 'left' ? 'left' : null;
    if (!a && !extraPara) return parent;
    const key = `${parent}|${a}|${extraPara}`;
    let name = this.paraStyles.get(key);
    if (!name) {
      name = `P${this.paraStyles.size + 1}`;
      this.paraStyles.set(key, name);
      const props = `${a ? `fo:text-align="${a}" ` : ''}${extraPara}`.trim();
      this.paraStyleXml.push(
        `<style:style style:name="${name}" style:family="paragraph" style:parent-style-name="${parent}">` +
          paraXml(props) + `</style:style>`,
      );
    }
    return name;
  }
}

function noteParagraphs(value: unknown, standard = false): string {
  return String(value ?? '').split(/\r\n?|\n/).map(line => {
    const body = esc(line).replace(/^ +| +$| {2,}/g, run => '<text:s text:c="' + run.length + '"/>').replace(/\t/g, '<text:tab/>');
    return '<text:p' + (standard ? ' text:style-name="Standard"' : '') + '>' + body + '</text:p>';
  }).join('');
}

function spaces(text: string, start = true, end = true): string {
  return esc(text.replace(/\r\n?/g, '\n')).replace(/&quot;/g, '"')
    .replace(/ +/g, (run, offset, source) => {
      const after = offset + run.length;
      const atStart = offset === 0 ? start : /[\t\n]/.test(source[offset-1]);
      const atEnd = after === source.length ? end : /[\t\n]/.test(source[after]);
      return run.length === 1 && !atStart && !atEnd ? ' ' : '<text:s text:c="' + run.length + '"/>';
    })
    .replace(/\t/g, '<text:tab/>').replace(/\n/g, '<text:line-break/>');
}

function frame(n: PMNode, ctx: Ctx): string {
  const src = n.attrs?.src as string | undefined;
  const d = src ? dataUriToBytes(src) : null;
  const ext = d ? extFromMime(d.mime) : null;
  if (!d || !ext) return n.attrs?.alt ? esc(`[${n.attrs.alt}]`) : '';
  const nat = imageSize(d.bytes) ?? { w: 300, h: 200 };
  const { w, h } = fitImage(nat, n.attrs?.width, n.attrs?.height, ctx.area);
  const name = `Pictures/img${ctx.pictures.length + 1}.${ext}`;
  ctx.pictures.push({ name, bytes: d.bytes, mime: d.mime });
  const fallback=d.mime==='image/svg+xml'?rasterFallback(n.attrs?.svgFallback):null;
  let fallbackName='';
  if(fallback){
    fallbackName=`Pictures/img${ctx.pictures.length+1}.${fallback.type}`;
    ctx.pictures.push({name:fallbackName,bytes:fallback.data,mime:fallback.type==='jpg'?'image/jpeg':'image/'+fallback.type});
  }
  ctx.frameN++;
  return (
    `<draw:frame draw:style-name="${n.attrs?.wrap === 'left' ? 'frL' : n.attrs?.wrap === 'right' ? 'frR' : 'fr1'}" draw:name="Obraz${ctx.frameN}" text:anchor-type="${n.attrs?.wrap === 'left' || n.attrs?.wrap === 'right' ? 'paragraph' : 'as-char'}" svg:width="${cm(w)}" svg:height="${cm(h)}">` +
    `<draw:image xlink:href="${name}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>` +
    (fallbackName?`<draw:image xlink:href="${fallbackName}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>`:'')+
    `${n.attrs?.title?`<svg:title>${esc(n.attrs.title)}</svg:title>`:''}${n.attrs?.alt!=null?`<svg:desc>${esc(n.attrs.alt)}</svg:desc>`:''}</draw:frame>`
  );
}

let FN_N = 0;
let EN_N = 0;

function renderLeaf(n: PMNode, ctx: Ctx, start=true, end=true): string {
  if (n.type === 'seqField' || n.type === 'xref') {
    const { style, link } = ctx.textStyle(n.marks ?? []);
    let seg: string;
    if (n.type === 'seqField') {
      const label = String(n.attrs?.label ?? 'Rysunek'), v = Number(n.attrs?.n) || 1;
      ctx.sequences.add(label);
      seg = `<text:sequence text:ref-name="ref${esc(label)}${v - 1}" text:name="${esc(label)}" text:formula="ooow:${esc(label)}+1" style:num-format="1">${v}</text:sequence>`;
    } else seg = `<text:bookmark-ref text:reference-format="text" text:ref-name="${esc(String(n.attrs?.target))}">${spaces(String(n.attrs?.text ?? ''))}</text:bookmark-ref>`;
    const styled=style?`<text:span text:style-name="${style}">${seg}</text:span>`:seg;
    return link?`<text:a xlink:type="simple" xlink:href="${esc(link)}">${styled}</text:a>`:styled;
  }
  if (n.type === 'mergeField') {
    const { style, link } = ctx.textStyle(n.marks ?? []);
    const f = esc(String(n.attrs?.name ?? ''));
    const seg = `<text:database-display text:database-name="" text:table-name="dane" text:table-type="table" text:column-name="${f}">«${f}»</text:database-display>`;
    const styled=style?`<text:span text:style-name="${style}">${seg}</text:span>`:seg;
    return link?`<text:a xlink:type="simple" xlink:href="${esc(link)}">${styled}</text:a>`:styled;
  }
  if (n.type === 'text' || n.type === 'hardBreak') {
    const { style, link } = ctx.textStyle(n.marks ?? []);
    let seg = n.type === 'hardBreak' ? '<text:line-break/>' : spaces(n.text ?? '',start,end);
    if (style) seg = `<text:span text:style-name="${style}">${seg}</text:span>`;
    if (link) seg = `<text:a xlink:type="simple" xlink:href="${esc(link)}">${seg}</text:a>`;
    return seg;
  }
  if (n.type === 'image') {
    const image=frame(n,ctx),href=n.marks?.find(m=>m.type==='link')?.attrs?.href;
    return typeof href==='string'&&href&&image.startsWith('<draw:frame')
      ? `<draw:a xlink:type="simple" xlink:href="${esc(href)}">${image}</draw:a>` : image;
  }
  if (n.type === 'docChart' && n.attrs?.c) {
    const c = n.attrs.c as ChartNode, name = 'Wykres ' + (ctx.charts.length + 1), k = Math.min(1, ctx.area.w / c.w); ctx.charts.push({ name, xml: odfChart(c) });
    return `<draw:frame draw:style-name="fr1" draw:name="Wykres${ctx.charts.length}" text:anchor-type="as-char" svg:width="${cm(c.w * k)}" svg:height="${cm(c.h * k)}"><draw:object xlink:href="./${name}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>`;
  }
  if (n.type === 'docObject' && n.attrs?.o) { const o = n.attrs.o as KeptNode; return o.img ? frame({ type: 'image', attrs: { src: o.img, alt: o.label, width: o.w, height: o.h } }, ctx) : esc(`[${o.label}]`); }
  if (n.type === 'equation') {
    const source=String(n.attrs?.src??''),plain=eqPlain(source);
    if(!source.trim())return '';
    const name='Object '+(ctx.formulas.length+1);
    ctx.formulas.push({name,xml:mathmlDocument(source)});
    const width=Math.max(16,Math.min(ctx.area.w,Array.from(plain).length*9+12));
    const height=Math.min(ctx.area.h,/[\/^_]|sqrt|root|pre|acc|bar/.test(source)?40:20);
    const formula=`<draw:frame draw:style-name="fr1" draw:name="Formula${ctx.formulas.length}" text:anchor-type="as-char" svg:width="${cm(width)}" svg:height="${cm(height)}"><draw:object xlink:href="./${name}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>`;
    const href=n.marks?.find(m=>m.type==='link')?.attrs?.href;
    return typeof href==='string'&&href?`<draw:a xlink:type="simple" xlink:href="${esc(href)}">${formula}</draw:a>`:formula;
  }
  if (n.type === 'footnote' && n.attrs?.kind === 'end') { const id = ++EN_N; return `<text:note text:id="edn${id}" text:note-class="endnote"><text:note-citation>${esc(noteLabel(ctx.page.endnoteSettings,id-1))}</text:note-citation><text:note-body>${noteParagraphs(n.attrs?.text, true)}</text:note-body></text:note>`; }
  if (n.type === 'footnote') { const id = ++FN_N; return `<text:note text:id="ftn${id}" text:note-class="footnote"><text:note-citation>${esc(noteLabel(ctx.page.footnoteSettings,id-1))}</text:note-citation><text:note-body>${noteParagraphs(n.attrs?.text, true)}</text:note-body></text:note>`; }
  return '';
}

function inline(nodes: PMNode[] | undefined, ctx: Ctx): string {
  let out = '', i = 0;
  const list = nodes ?? [];
  let curIns: string | null = null;
  const chgDate = (m: PMMark) => esc(String(m.attrs?.date || new Date().toISOString()).replace(/Z$/, '').replace(/\.\d+$/, ''));
  const region = (m: PMMark, kind: 'insertion' | 'deletion', deletedBody = '') => {
    const key = `${kind}:${String(m.attrs?.id || '')}`;
    // Deletion markers represent their own historical bodies; reusing one
    // for distinct segments would substitute other text or atoms on import.
    let id = kind === 'insertion' ? ctx.chgIds.get(key) : undefined;
    if (!id) {
      id = `ct${++ctx.chgN}`;
      if (kind === 'insertion') ctx.chgIds.set(key, id);
      ctx.regions.push(`<text:changed-region text:id="${id}"><text:${kind}><office:change-info><dc:creator>${esc(String(m.attrs?.author || 'Autor'))}</dc:creator><dc:date>${chgDate(m)}</dc:date></office:change-info>${kind === 'deletion' ? `<text:p text:style-name="Standard">${deletedBody}</text:p>` : ''}</text:${kind}></text:changed-region>`);
    }
    return id;
  };
  const closeIns = () => { if (curIns !== null) { out += `<text:change-end text:change-id="${curIns}"/>`; curIns = null; } };
  const begin = (n:PMNode) => {
    for (const range of ctx.cm.start.get(n) ?? []) {
      const cm=range.mark;
      out+=`<office:annotation office:name="pakerComment${range.id}"><dc:creator>${esc(String(cm.attrs?.author || 'Autor'))}</dc:creator><dc:date>${chgDate(cm)}</dc:date>${noteParagraphs(cm.attrs?.text)}</office:annotation>`;
    }
    for (const name of ctx.bm.start.get(n) ?? []) out+=`<text:bookmark-start text:name="${esc(name)}"/>`;
  };
  const finish = (n:PMNode) => {
    for (const name of ctx.bm.end.get(n) ?? []) out+=`<text:bookmark-end text:name="${esc(name)}"/>`;
    for (const range of ctx.cm.end.get(n) ?? []) out+=`<office:annotation-end office:name="pakerComment${range.id}"/>`;
  };
  const edgeStart = (n:PMNode) => ctx.bm.start.has(n) || ctx.cm.start.has(n);
  const edgeEnd = (n:PMNode) => ctx.bm.end.has(n) || ctx.cm.end.has(n);
  const textLeaf=(n:PMNode|undefined)=>n?.type==='text'||n?.type==='hardBreak';
  const cid = (x?: PMNode) => { const m = x?.marks?.find((k) => k.type === 'control'); return m ? String(m.attrs?.cid ?? '') + '\u0000' + String(m.attrs?.pr ?? '') : ''; };
  let control = '';
  const sync = (x?: PMNode) => {
    const next = cid(x); if (next === control) return;
    if (control) { closeIns(); out += '</loext:content-control>'; }
    if (next) { closeIns(); let text = ''; for (let k = i; k < list.length && cid(list[k]) === next; k++) text += list[k].text ?? ''; out += odtControlOpen(String(x!.marks!.find((k) => k.type === 'control')!.attrs?.pr ?? ''), text); }
    control = next;
  };
  while (i < list.length) {
    const n = list[i]; sync(n);
    const delM = n.marks?.find(m=>m.type==='deletion');
    if (delM) {
      closeIns(); begin(n);
      const first=i;
      let body='', last=n;
      // A bookmark/comment boundary in a deleted run is also a native
      // deletion-marker boundary, so restored text keeps its exact range.
      const matches=(node:PMNode|undefined)=>!!node&&textLeaf(node)&&node.marks?.some(m=>m.type==='deletion'&&String(m.attrs?.id||'')===String(delM.attrs?.id||'')&&m.attrs?.author===delM.attrs?.author&&m.attrs?.date===delM.attrs?.date);
      do {
        last=list[i]; const next=list[i+1];
        const join=textLeaf(last)&&!!next&&matches(next)&&cid(next)===cid(last)&&!edgeEnd(last)&&!edgeStart(next);
        body+=renderLeaf(last,ctx,i===first,!join); i++;
        if(!join)break;
      } while(i<list.length);
      if(body)out+=`<text:change text:change-id="${region(delM,'deletion',body)}"/>`;
      finish(last);
      continue;
    }
    const insM=n.marks?.find(m=>m.type==='insertion'), iid=insM?region(insM,'insertion'):null;
    if(iid!==curIns){closeIns();if(iid){out+=`<text:change-start text:change-id="${iid}"/>`;curIns=iid;}}
    begin(n);
    out+=renderLeaf(n,ctx,i===0||list[i-1].type==='hardBreak',i===list.length-1||list[i+1].type==='hardBreak');
    finish(n); i++;
  }
  sync(); closeIns();
  return out;
}

/** fo:* dla odstępów, interlinii i wcięć (w listach wcięcie daje styl listy). */
function paraProps(a: Record<string, any> | undefined, withIndent: boolean): string {
  const out: string[] = [];
  const pt = (v: number) => `${((v * 2.54) / 72).toFixed(3)}cm`;
  if (a?.pageBreakAfter) out.push('fo:break-after="page"');
  if (a?.pageBreakBefore) out.push('fo:break-before="page"');
  if(a?.direction==='rtl'||a?.direction==='ltr')out.push('style:writing-mode="'+(a.direction==='rtl'?'rl-tb':'lr-tb')+'"');
  if(a?.widowControl!=null)out.push('fo:widows="'+(a.widowControl?2:1)+'" fo:orphans="'+(a.widowControl?2:1)+'"');
  if(a?.contextualSpacing!=null)out.push('loext:contextual-spacing="'+(a.contextualSpacing?'true':'false')+'"');
  if(typeof a?.pbg==='string'&&/^#[0-9a-f]{6}$/i.test(a.pbg))out.push('fo:background-color="'+a.pbg+'"');
  const border = odtParaBorder(a?.pbd); if (border) out.push(border);
  if (a?.keepNext != null) out.push('fo:keep-with-next="' + (a.keepNext ? 'always' : 'auto') + '"');
  if (a?.keepLines != null) out.push('fo:keep-together="' + (a.keepLines ? 'always' : 'auto') + '"');
  if (a?.spaceBefore != null) out.push(`fo:margin-top="${pt(a.spaceBefore)}"`);
  if (a?.spaceAfter != null) out.push(`fo:margin-bottom="${pt(a.spaceAfter)}"`);
  const l = a?.lineHeight ? parseLine(String(a.lineHeight)) : null;
  if (l) out.push(l.mode === 'auto' ? `fo:line-height="${Number((l.n * 100).toPrecision(12))}%"` : l.mode === 'exact' ? `fo:line-height="${l.n}pt"` : `style:line-height-at-least="${l.n}pt"`);
  if (withIndent) {
    if (a?.indentLeft != null) out.push(`fo:margin-left="${a.indentLeft}cm"`);
    if (a?.indentRight != null) out.push(`fo:margin-right="${a.indentRight}cm"`);
    if (a?.indentFirst != null) out.push(`fo:text-indent="${a.indentFirst}cm"`);
  }
  const tabs = parseTabs(a?.tabs), base = withIndent ? Number(a?.indentLeft ?? 0) : 0;
  const stops = tabs.length ? '\u0001<style:tab-stops>' + tabs.map((t) => `<style:tab-stop style:position="${Number((t.pos - base).toFixed(3))}cm"${t.kind === 'left' ? '' : ` style:type="${t.kind === 'decimal' ? 'char' : t.kind}"${t.kind === 'decimal' ? ' style:char=","' : ''}`}${t.leader ? ` style:leader-style="${t.leader === 'dot' ? 'dotted' : 'solid'}" style:leader-text="${{ dot: '.', hyphen: '-', underscore: '_' }[t.leader]}"` : ''}/>`).join('') + '</style:tab-stops>' : '';
  return out.join(' ') + stops + (a?.nobold === true ? '\u0002fo:font-weight="normal"' : '');
}

function para(n: PMNode, ctx: Ctx, parent: string, inList = false): string {
  let named = n.attrs?.pstyle === 'title' ? 'Title' : n.attrs?.pstyle === 'subtitle' ? 'Subtitle' : parent;
  if (typeof n.attrs?.sname === 'string' && n.attrs.sname && named === parent && parent === 'Standard' && !inList) named = ctx.namedStyle(n.attrs.sname, paraProps(n.attrs, true));
  // Odstępy takie same jak na ekranie: w komórkach 0, w punktach listy 2 pt.
  const attrs = n.attrs?.spaceAfter == null && (inList || (ctx.inCell && parent !== 'Quotations')) && named === parent ? { ...n.attrs, spaceAfter: inList ? 2 : 0 } : n.attrs;
  // „Bez odstępu między akapitami tego samego stylu” działa tylko wtedy, gdy lista ma styl inny niż tekst za nią.
  const style = ctx.paraStyle(inList && named === 'Standard' && n.attrs?.contextualSpacing === true ? 'List' : named, n.attrs?.textAlign, paraProps(attrs, !inList));
  return `<text:p text:style-name="${style}">${ctx.takeFloating()}${inline(n.content, ctx)}</text:p>`;
}

function inheritLs(n: PMNode, ls: string) {
  for (const c of n.content ?? []) { if (c.type === 'orderedList' && !c.attrs?.ls) c.attrs = { ...(c.attrs ?? {}), ls }; inheritLs(c, ls); }
}

/** Definicja poziomów, gdy którykolwiek ma własny wzór numeru, punktor albo wcięcie. */
function listLook(root: PMNode, depth: number): string | null {
  const at = new Map<number, PMNode>(); let custom = false;
  const walk = (n: PMNode, level: number) => {
    if (level > 9) return;
    if (!at.has(level)) at.set(level, n);
    if (parseLook(n.attrs?.lf, n.type === 'orderedList')) custom = true;
    for (const item of n.content ?? []) for (const c of item.content ?? []) if (c.type === 'orderedList' || c.type === 'bulletList') walk(c, level + 1);
  };
  walk(root, depth); if (!custom) return null;
  return Array.from({ length: 10 }, (_, i) => {
    const n = at.get(i), ordered = n ? n.type === 'orderedList' : root.type === 'orderedList', l: ListLook | null = n ? parseLook(n.attrs?.lf, ordered) : null, left = l?.left ?? defaultLeft(i), hang = l?.hang ?? 0.635, no = i + 1;
    const props = `<style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="listtab" text:list-tab-stop-position="${left}cm" fo:text-indent="${-hang}cm" fo:margin-left="${left}cm"/></style:list-level-properties>` + (l?.bold ? '<style:text-properties fo:font-weight="bold"/>' : '');
    if (!ordered) return `<text:list-level-style-bullet text:level="${no}" text:bullet-char="${esc(l?.text || ['•', '◦', '▪'][i % 3]!)}">${props}</text:list-level-style-bullet>`;
    const legal = n?.attrs?.ls === 'legal' || root.attrs?.ls === 'legal', fmt = /^[aAiI]$/.test(String(n?.attrs?.type)) ? n!.attrs!.type : n || legal ? '1' : ['1', 'a', 'i'][i % 3];
    const text = l?.text ?? (legal ? Array.from({ length: no }, (_v, k) => `%${k + 1}`).join('.') + '.' : `%${no}.`), first = text.search(/%[1-9]/), last = text.search(/%[1-9](?![\s\S]*%[1-9])/), shown = text.match(/%[1-9]/g)!.length;
    return `<text:list-level-style-number text:level="${no}"${bold(l)}${first ? ` style:num-prefix="${esc(text.slice(0, first))}"` : ''} style:num-suffix="${esc(text.slice(last + 2))}" loext:num-list-format="${esc(text.replace(/%([1-9])/g, '%$1%'))}" style:num-format="${fmt}"${shown > 1 ? ` text:display-levels="${Math.min(no, shown)}"` : ''}>${props}</text:list-level-style-number>`;
  }).join('');
}
const bold = (l: ListLook | null) => (l?.bold ? ' text:style-name="ListBold"' : '');

function list(n: PMNode, ctx: Ctx, depth = 0): string {
  if (n.type === 'orderedList' && n.attrs?.ls) inheritLs(n, n.attrs.ls);
  let style = n.type === 'orderedList' ? (n.attrs?.ls === 'legal' ? 'L3' : n.attrs?.ls === 'outline' ? 'L4' : 'L2') : 'L1';
  const type = n.attrs?.type;
  if (style === 'L2' && typeof type === 'string' && /^[aAiI1]$/.test(type)) {
    style = 'List' + type.charCodeAt(0);
    ctx.listFormats.add(type);
  }
  const look = listLook(n, depth);
  if (look) { const key = look; style = ctx.listStyles.get(key) ?? 'LF' + (ctx.listStyles.size + 1); ctx.listStyles.set(key, style); }
  const start = Number(n.attrs?.start ?? 1);
  let first = true;
  let h = `<text:list text:style-name="${style}">`;
  for (const item of n.content ?? []) {
    const restart = first && n.type === 'orderedList' && Number.isSafeInteger(start) && start >= 0 && start !== 1;
    h += restart ? '<text:list-item text:start-value="' + start + '">' : '<text:list-item>';
    first = false;
    for (const c of item.content ?? []) h += c.type === 'paragraph' ? para(c, ctx, 'Standard', true) : c.type === 'bulletList' || c.type === 'orderedList' ? list(c, ctx, depth + 1) : block(c, ctx, 'Standard');
    h += '</text:list-item>';
  }
  return h + '</text:list>';
}

function table(n: PMNode, ctx: Ctx): string {
  const rows = n.content ?? [];

  const id = ++ctx.tableN;
  const tname = `Table${id}`;
  const layout=tableLayout(n.attrs),target=tableAvailableWidth(layout,ctx.area.w);
  const widths=layoutColumnWidths(layout,tableWidths(rows[0]?.content??[],target,rows),ctx.area.w).map(w=>w*PX_TO_CM);
  const cols=widths.length;
  ctx.tableStyleXml.push(
    `<style:style style:name="${tname}" style:family="table"><style:table-properties style:width="${widths.reduce((a,b)=>a+b,0).toFixed(4)}cm" table:border-model="collapsing" table:align="${layout.tableAlign??'left'}"${layout.tableWidthMode==='percent'&&layout.tableWidth!=null?' style:rel-width="'+layout.tableWidth/50+'%"':''}${layout.tableIndent!=null?' fo:margin-left="'+layout.tableIndent/20+'pt"':''}${layout.tableRTL?' style:writing-mode="rl-tb"':''}${layout.tableKeepNext?' fo:keep-with-next="always"':''}${layout.tableKeepTogether?' style:may-break-between-rows="false"':''}${layout.tableBefore!=null?' fo:margin-top="'+layout.tableBefore/20+'pt"':''}${layout.tableAfter!=null?' fo:margin-bottom="'+layout.tableAfter/20+'pt"':''}/></style:style>`,
    ...widths.map((w,i) => `<style:style style:name="${tname}.C${i}" style:family="table-column"><style:table-column-properties style:column-width="${w.toFixed(4)}cm"/></style:style>`),
  );
  let h = `<table:table table:name="${tname}" table:style-name="${tname}">`;
  h += widths.map((_,i) => `<table:table-column table:style-name="${tname}.C${i}"/>`).join("");
  // komórki scalone w pionie – śledzimy zajęte pozycje, aby wstawić covered-table-cell
  const occupied: number[] = Array(cols).fill(0);
  let headerCount = 0;
  while (rows[headerCount]?.content?.length && rows[headerCount].content!.every(cell => cell.type === 'tableHeader')) headerCount++;
  if (headerCount) h += '<table:table-header-rows>';
  for (const [index,tr] of rows.entries()) {
    const ht=rowHeight(tr.attrs?.rowHeight),split=tr.attrs?.rowSplit===true;
    let rowStyle='KeepRow';
    if(ht||split){
      rowStyle='RowX'+ctx.secStyles.size;
      const props='fo:keep-together="'+(split?'auto':'always')+'"'+(ht?' style:'+(tr.attrs?.rowHeightMode==='exact'?'row-height':'min-row-height')+'="'+ht/20+'pt"':'');
      ctx.secStyles.add('<style:style style:name="'+rowStyle+'" style:family="table-row"><style:table-row-properties '+props+'/></style:style>');
    }
    h += '<table:table-row table:style-name="'+rowStyle+'">';
    let col = 0;
    for (const tc of tr.content ?? []) {
      while (col < cols && occupied[col] > 0) { h += '<table:covered-table-cell/>'; occupied[col]--; col++; }
      const cs = Number(tc.attrs?.colspan) || 1;
      const rs = Number(tc.attrs?.rowspan) || 1;
      const attrs = (cs > 1 ? ` table:number-columns-spanned="${cs}"` : '') + (rs > 1 ? ` table:number-rows-spanned="${rs}"` : '');
      let cstyle = tc.type === 'tableHeader' ? 'CellH' : 'CellD';
      const cbg = tc.attrs?.bg && /^#[0-9a-f]{6}$/i.test(tc.attrs.bg) ? tc.attrs.bg.toLowerCase() : null, cnb = tc.attrs?.bd === 'none';
      const va=cellVAlign(tc.attrs?.valign),direction=cellDirection(tc.attrs?.cellDirection);
      const customPad=normalPadding(tc.attrs?.cellPadding),padding={...ODT_CELL_PADDING,...customPad};
      const customBorders=normalBorders(tc.attrs?.cellBorders);
      if (cbg || cnb || va || direction || customPad || customBorders) {
        const nm = 'CellX'+ctx.secStyles.size;
        const props=['fo:padding="0.1cm"','fo:border="'+(cnb?'none':'0.5pt solid #999999')+'"'];
        if(cbg||tc.type==='tableHeader')props.push('fo:background-color="'+(cbg??'#eeeeee')+'"');
        if(va)props.push('style:vertical-align="'+(va==='center'?'middle':va)+'"');
        if(direction)props.push('style:writing-mode="'+(direction==='vertical-rl'?'tb-rl':'lr-tb')+'"');
        if(customPad)for(const k of CELL_SIDES)if(customPad[k]!=null)props.push('fo:padding-'+k+'="'+customPad[k]!/20+'pt"');
        if(!cnb&&customBorders)for(const k of CELL_SIDES)if(customBorders[k])props.push('fo:border-'+k+'="'+borderCss(customBorders[k]!)+'"');
        ctx.secStyles.add('<style:style style:name="'+nm+'" style:family="table-cell"><style:table-cell-properties '+props.join(' ')+'/></style:style>');
        cstyle = nm;
      }
      let inner = '';
      const outer=ctx.area,cellWidth=widths.slice(col,col+cs).reduce((a,b)=>a+b,0);
      ctx.area={...outer,w:Math.max(1,Math.min(outer.w,Math.floor((cellWidth-(padding.left+padding.right)*2.54/1440)/PX_TO_CM)))};
      const wasCell=ctx.inCell;ctx.inCell=true;
      try{for (const c of tc.content ?? []) inner += block(c, ctx, tc.type === 'tableHeader' ? 'Table_20_Heading' : 'Standard');}
      finally{ctx.area=outer;ctx.inCell=wasCell;}
      inner += ctx.restFloating();
      if (!inner) inner = '<text:p text:style-name="Standard"/>';
      h += `<table:table-cell table:style-name="${cstyle}" office:value-type="string"${attrs}>${inner}</table:table-cell>`;
      for (let k = 0; k < cs; k++) { if (rs > 1) occupied[col + k] = rs - 1; }
      for (let k = 1; k < cs; k++) h += '<table:covered-table-cell/>';
      col += cs;
    }
    while (col < cols && occupied[col] > 0) { h += '<table:covered-table-cell/>'; occupied[col]--; col++; }
    h += '</table:table-row>';
    if (index + 1 === headerCount) h += '</table:table-header-rows>';
  }
  return h + '</table:table>';
}

function block(n: PMNode, ctx: Ctx, parent = 'Standard'): string {
  switch (n.type) {
    case 'paragraph': return para(n, ctx, parent);
    case 'heading': {
      const lvl = Math.min(Math.max(Number(n.attrs?.level) || 1, 1), 6);
      const style = ctx.paraStyle(`Heading_20_${lvl}`, n.attrs?.textAlign, paraProps(n.attrs, true));
      return `<text:h text:style-name="${style}" text:outline-level="${lvl}">${ctx.takeFloating()}${inline(n.content, ctx)}</text:h>`;
    }
    case 'bulletList': case 'orderedList': return list(n, ctx);
    case 'blockquote': return (n.content ?? []).map((c) => (c.type === 'paragraph' ? para(c, ctx, 'Quotations') : block(c, ctx, 'Quotations'))).join('');
    case 'codeBlock': {
      const text = (n.content ?? []).map((c) => c.text ?? '').join('');
      // A single native preformatted paragraph with explicit line breaks
      // preserves the boundaries of adjacent code blocks on reimport.
      return `<text:p text:style-name="Preformatted_20_Text">${spaces(text)}</text:p>`;
    }
    case 'columns': {
      const count = Math.min(3, Math.max(1, Number(n.attrs?.count) || 2)), gap = Number(n.attrs?.gap ?? 1.25);
      const line = n.attrs?.line === true, name = `obpCols${count}_${String(gap).replace('.', '_')}${line ? '_l' : ''}`;
      ctx.secStyles.add(`<style:style style:name="${name}" style:family="section"><style:section-properties>${columnsXml(count, gap, line)}</style:section-properties></style:style>`);
      const outer = ctx.area;
      ctx.area = printableArea(ctx.own, count, gap);
      const section = `<text:section text:style-name="${name}" text:name="Kolumny${++ctx.sectionIndex}">${(n.content ?? []).map((c) => block(c, ctx, parent)).join('')}${ctx.restFloating()}</text:section>`;
      ctx.area = outer;
      return section;
    }
    case 'pageBreak': return `<text:p text:style-name="${ctx.paraStyle('Standard', null, 'fo:break-before="page"')}"/>`;
    case 'horizontalRule': return '<text:p text:style-name="Horizontal_20_Line"/>';
    case 'table': return table(n, ctx);
    case 'wordShape': {
      const s = n.attrs?.s as ShapeData, outer = ctx.area, waiting = ctx.takeFloating(), kids = n.content ?? [], rich = kids.some((c) => !/^(paragraph|heading|bulletList|orderedList)$/.test(c.type));
      ctx.area = { ...outer, w: Math.max(1, Math.min(outer.w, Math.floor(s.w - (s.pad?.[1] ?? 9.6) - (s.pad?.[3] ?? 9.6)))) };
      let inner: string; try { inner = kids.map((c) => block(c, ctx)).join('') + ctx.restFloating(); } finally { ctx.area = outer; ctx.floating = waiting; }
      const out = odtShape(s, inner, String(++ctx.shapeN), rich); ctx.secStyles.add(out.style);
      if (s.wrap === 'none') return `<text:p text:style-name="${ctx.paraStyle('Standard', s.align, '')}">${ctx.takeFloating()}${out.xml}</text:p>`;
      ctx.floating += out.xml; return '';
    }
    case 'image': return `<text:p text:style-name="Standard">${frame(n, ctx)}</text:p>`;
    default: return (n.content ?? []).map((c) => block(c, ctx, parent)).join('');
  }
}

const listLevels = (kind: 'bullet' | 'number', variant?: 'legal' | 'outline', fixed?: string) =>
  Array.from({ length: 10 }, (_, i) => {
    const lvl = i + 1;
    const props = `<style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="listtab" text:list-tab-stop-position="${(1.27 * lvl).toFixed(2)}cm" fo:text-indent="-0.635cm" fo:margin-left="${(1.27 * lvl).toFixed(2)}cm"/></style:list-level-properties>`;
    if (kind === 'bullet') {
      return `<text:list-level-style-bullet text:level="${lvl}" text:bullet-char="${['•', '◦', '▪'][i % 3]}">${props}</text:list-level-style-bullet>`;
    }
    const fmt = fixed || (variant === 'outline' ? ['I', 'A', '1', 'a'][i % 4] : variant === 'legal' ? '1' : ['1', 'a', 'i'][i % 3]);
    if (variant === 'legal') return `<text:list-level-style-number text:level="${lvl}" style:num-suffix="." style:num-format="1" text:display-levels="${lvl}">${props}</text:list-level-style-number>`;
    return `<text:list-level-style-number text:level="${lvl}" style:num-suffix="." style:num-format="${fmt}">${props}</text:list-level-style-number>`;
  }).join('');

// znak wodny: kształt z tekstem (jak „Format → Znak wodny” w LibreOffice), obrócony o 45° na środku strony
function odtWatermark(pg: PageSetup): string {
  if (!pg.watermark) return '';
  const w = 16, h = 4, a = Math.PI / 4;
  const cx = (pageW(pg) - pg.ml - pg.mr) / 2, cy = (pageH(pg) - pg.mt - pg.mb) / 2;
  const x = cx - (w / 2) * Math.cos(a) - (h / 2) * Math.sin(a), y = cy + (w / 2) * Math.sin(a) - (h / 2) * Math.cos(a);
  return `<draw:custom-shape text:anchor-type="paragraph" draw:z-index="0" draw:name="PowerPlusWaterMarkObject" draw:style-name="obpWM" svg:width="${w}cm" svg:height="${h}cm" draw:transform="rotate (${a.toFixed(6)}) translate (${x.toFixed(3)}cm ${y.toFixed(3)}cm)">` +
    `<text:p>${esc(pg.watermark)}</text:p><draw:enhanced-geometry svg:viewBox="0 0 21600 21600" draw:text-path="true" draw:type="fontwork-plain-text" draw:text-path-mode="shape" draw:text-path-scale="path" draw:text-path-same-letter-heights="false" draw:text-areas="0 0 21600 21600" draw:modifiers="10800" draw:enhanced-path="M 0 0 L 21600 0 N M 0 21600 L 21600 21600 N"/></draw:custom-shape>`;
}

/** Wstawia znak wodny do pierwszego akapitu każdego nagłówka (tworząc nagłówek, gdy go brak). */
function withWatermark(xml: string, pg: PageSetup, tag: string): string {
  const wm = odtWatermark(pg);
  if (!wm) return xml;
  if (!xml) return `<style:${tag}><text:p text:style-name="HFCenter">${wm}</text:p></style:${tag}>`;
  return xml.replace(/<text:p([^>]*?)\/>/, (_, attrs) => `<text:p${attrs}>${wm}</text:p>`).replace(new RegExp(`(<style:${tag}><text:p[^>]*>)(?!<draw:)`), (_, start) => start + wm);
}

function odtHf(pg: PageSetup, kind: 'header' | 'footer', variant:'default'|'first'|'even'='default'): string {
  const text = variant==='first'?(kind==='header'?pg.headerFirst:pg.footerFirst):variant==='even'?(kind==='header'?pg.headerEven:pg.footerEven):kind==='header'?pg.header:pg.footer;
  const position=pageNumPosition(pageVariant(pg,variant),kind);
  if (!text && !position) return '';
  const fmt=safePageFormat(pg.numFormat);
  const number= '<text:page-number text:select-page="current"'+(fmt==='decimal'?'':' style:num-format="'+odfPageFormat(fmt)+'"')+'>'+formatPageNumber(safePageStart(pg.numStart),fmt)+'</text:page-number>';
  const num=number+(pg.numTotal?' / <text:page-count>1</text:page-count>':'');
  let inner: string, style: string;
  const align=kind==='header'?pg.headerAlign:pg.footerAlign;
  if(!position&&hfRich(text)){
    const all='<text:page-count>1</text:page-count>';
    inner=text.split('\n').map(line=>hfParts(line).map(p=>p.field==='page'?number:p.field==='total'?all:spaces(p.text!,false,false)).join('')).join('<text:line-break/>');
    style=text.includes('\t')?'HFTabs':align==='left'?'HFLeft':align==='right'?'HFEnd':'HFCenter';
  } else
  if (position==='right') { inner = spaces(text)+'<text:tab/>'+num; style = 'HFRight'; }
  else { inner = position ? (text ? spaces(text)+'  ·  ' : '')+num : spaces(text); style = position==='left'||!position&&align==='left'?'HFLeft':!position&&align==='right'?'HFEnd':'HFCenter'; }
  const tag=kind+(variant==='even'?'-left':variant==='first'?'-first':'');
  return '<style:'+tag+'><text:p text:style-name="'+style+'">'+inner+'</text:p></style:'+tag+'>';
}

const STYLES_XML = (pg: PageSetup, named: string[] = [], turns: PageSetup[] = []): string => {
  const layoutXml = (pg: PageSetup, name: string): { layout: string; header: string; footer: string } => {
  // ODF reserves the header and footer inside the text area, unlike PageSetup.
  function makeBand(kind: 'header' | 'footer', margin: number) {
    const ordinary = odtHf(pg, kind);
    const even = pg.diffEven ? odtHf(pg, kind, 'even') : '';
    const first = pg.diffFirst ? odtHf(pg,kind,'first') : '';
    const enabled = ordinary || even || first || (kind === 'header' && pg.watermark);
    if (!enabled) return { margin, height: 0, gap:0, xml: '' };
    const distance=kind==='header'?pg.headerDist:pg.footerDist;
    const remaining=distance===undefined?undefined:Math.max(0,margin-distance);
    const height = Math.min(1, Math.max(0, remaining??margin / 2));
    const wrap = (tag: string, value: string) => {
      const xml = value || `<style:${tag}><text:p text:style-name="HFCenter"/></style:${tag}>`;
      return kind === 'header' ? withWatermark(xml, pg, tag) : xml;
    };
    const gap=remaining===undefined?Math.min(0.3,height/3,Math.max(0,margin-height)):Math.max(0,remaining-height);
    return {
      margin: Number((margin - height-gap).toFixed(6)), height,gap,
      xml: wrap(kind, ordinary) +
        (pg.diffEven ? wrap(kind + '-left', even) : '') +
        (pg.diffFirst ? wrap(kind + '-first', first) : ''),
    };
  }
  const header = makeBand('header', pg.mt), footer = makeBand('footer', pg.mb);
  const band = (b: { height: number; gap: number }) => Number((b.height + b.gap).toFixed(6)); // wysokość pasma zawiera odstęp od tekstu
  // Ramka strony: margines sięga do ramki, a reszta dotychczasowego marginesu staje się odstępem od tekstu.
  const gapCm=pg.border?pg.border.space*2.54/72:0;
  const edge=(v:number)=>pg.border?Math.min(v,gapCm):v,pad=(v:number)=>Number(Math.max(0,v-edge(v)).toFixed(4));
  const borderXml=pg.border?` fo:border="${borderCss(pg.border)}" fo:padding-top="${pad(header.margin)}cm" fo:padding-bottom="${pad(footer.margin)}cm" fo:padding-left="${pad(pg.ml)}cm" fo:padding-right="${pad(pg.mr)}cm"`:'';
  return {
    header: header.xml, footer: footer.xml,
    layout: `<style:page-layout style:name="${name}"><style:page-layout-properties fo:page-width="${pageW(pg)}cm" fo:page-height="${pageH(pg)}cm" style:num-format="${odfPageFormat(pg.numFormat)}" style:print-orientation="${pg.landscape ? 'landscape' : 'portrait'}" fo:margin-top="${edge(header.margin)}cm" fo:margin-bottom="${edge(footer.margin)}cm" fo:margin-left="${edge(pg.ml)}cm" fo:margin-right="${edge(pg.mr)}cm"${borderXml}>${pg.cols > 1 ? columnsXml(pg.cols, pg.colGap, pg.colLine) : ''}</style:page-layout-properties>` +
    `<style:header-style><style:header-footer-properties fo:min-height="${band(header)}cm" fo:margin-bottom="${header.gap}cm"/></style:header-style><style:footer-style><style:header-footer-properties fo:min-height="${band(footer)}cm" fo:margin-top="${footer.gap}cm"/></style:footer-style></style:page-layout>`,
  };
  };
  // Wzorce stron: podstawowy, ten sam bez osobnej pierwszej strony (powrót po zmianie ułożenia) i po jednym na każde ułożenie.
  const main = layoutXml(pg, 'pm1'), hfText=`fo:font-size="${pg.hfSize??10}pt" fo:color="${pg.hfColor??'#555555'}"`;
  const others = turns.map((t, i) => ({ name: turnName(i), ...layoutXml(t, 'pm' + (i + 2)) }));
  // Tabulatory nagłówka zależą od szerokości kartki, więc inne ułożenie ma własne style.
  const ownTabs = (xml: string, i: number) => xml.replace(/text:style-name="(HFRight|HFTabs)"/g, `text:style-name="$1${i + 2}"`);
  const tabStyles = (p: PageSetup, no = '') =>
    `<style:style style:name="HFRight${no}" style:family="paragraph"><style:paragraph-properties><style:tab-stops><style:tab-stop style:position="${contentCm(p).toFixed(2)}cm" style:type="right"/></style:tab-stops></style:paragraph-properties><style:text-properties ${hfText}/></style:style>` +
    `<style:style style:name="HFTabs${no}" style:family="paragraph"><style:paragraph-properties><style:tab-stops><style:tab-stop style:position="${(contentCm(p)/2).toFixed(2)}cm" style:type="center"/><style:tab-stop style:position="${contentCm(p).toFixed(2)}cm" style:type="right"/></style:tab-stops></style:paragraph-properties><style:text-properties ${hfText}/></style:style>`;
  const head = (n: number, size: number) =>
    `<style:style style:name="Heading_20_${n}" style:display-name="Heading ${n}" style:family="paragraph" style:parent-style-name="Heading" style:next-style-name="Standard" style:default-outline-level="${n}" style:class="text">` +
    (n === 1 ? '<style:paragraph-properties fo:margin-top="0.635cm"/>' : '') +
    `<style:text-properties fo:font-size="${size}pt" fo:font-weight="bold"/></style:style>`;
  return (
    `<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${NS} office:version="1.3">` +
    `<office:font-face-decls/>` +
    `<office:styles>` +
    `<style:style style:name="ListBold" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>` +
    `<style:style style:name="HFCenter" style:family="paragraph"><style:paragraph-properties fo:text-align="center"/><style:text-properties ${hfText}/></style:style>` +
    `<style:style style:name="HFLeft" style:family="paragraph"><style:paragraph-properties fo:text-align="left"/><style:text-properties ${hfText}/></style:style>` +
    tabStyles(pg) + turns.map((t, i) => tabStyles(t, String(i + 2))).join('') +
    `<style:style style:name="HFEnd" style:family="paragraph"><style:paragraph-properties fo:text-align="end"/><style:text-properties ${hfText}/></style:style>` +
    `<style:default-style style:family="paragraph"><style:paragraph-properties fo:margin-bottom="0.212cm" fo:widows="2" fo:orphans="2" fo:line-height="115%"/><style:text-properties style:font-name="Calibri" fo:font-family="Calibri" fo:font-size="11pt" fo:language="pl" fo:country="PL"/></style:default-style>` +
    `<style:style style:name="Standard" style:family="paragraph" style:class="text"/>` +
    `<style:style style:name="List" style:family="paragraph" style:parent-style-name="Standard" style:class="list"/>` +
    `<style:style style:name="Frame" style:family="graphic"/>` +
    `<style:style style:name="Heading" style:family="paragraph" style:parent-style-name="Standard" style:next-style-name="Standard" style:class="text"><style:paragraph-properties fo:margin-top="0.423cm" fo:margin-bottom="0.212cm" fo:keep-with-next="always"/></style:style>` +
    head(1, 20) + head(2, 16) + head(3, 14) + head(4, 12) + head(5, 11) + head(6, 11) +
 `<style:style style:name="Title" style:family="paragraph" style:parent-style-name="Standard" style:class="chapter"><style:paragraph-properties fo:margin-bottom="0.282cm"/><style:text-properties fo:font-size="26pt" fo:font-weight="bold"/></style:style>` +
    `<style:style style:name="Subtitle" style:family="paragraph" style:parent-style-name="Standard" style:class="chapter"><style:paragraph-properties fo:margin-bottom="0.353cm"/><style:text-properties fo:font-size="14pt" fo:color="#555555"/></style:style>` +
    `<style:style style:name="Quotations" style:display-name="Quotations" style:family="paragraph" style:parent-style-name="Standard" style:class="html"><style:paragraph-properties fo:margin-left="1cm" fo:margin-right="0cm" fo:border-left="1.5pt solid #aaaaaa" fo:padding-left="0.3cm"/></style:style>` +
    `<style:style style:name="Preformatted_20_Text" style:display-name="Preformatted Text" style:family="paragraph" style:parent-style-name="Standard" style:class="html"><style:paragraph-properties fo:margin-bottom="0cm" fo:background-color="#f2f2f2"/><style:text-properties fo:font-family="'Courier New'" fo:font-size="10pt"/></style:style>` +
    `<style:style style:name="Horizontal_20_Line" style:display-name="Horizontal Line" style:family="paragraph" style:parent-style-name="Standard" style:class="html"><style:paragraph-properties fo:margin-top="0cm" fo:margin-bottom="0.2cm" fo:border-bottom="0.5pt solid #999999" fo:padding="0cm"/></style:style>` +
    `<style:style style:name="Table_20_Heading" style:display-name="Table Heading" style:family="paragraph" style:parent-style-name="Standard" style:class="extra"><style:text-properties fo:font-weight="bold"/></style:style>` +
    named.join('') + odfNoteXml(pg.footnoteSettings,'foot') + odfNoteXml(pg.endnoteSettings,'end') + `</office:styles>` +
    `<office:automatic-styles>` +
    (pg.watermark ? `<style:style style:name="obpWM" style:family="graphic"><style:graphic-properties draw:stroke="none" draw:fill="solid" draw:fill-color="#c0c0c0" draw:opacity="50%" draw:auto-grow-height="false" draw:auto-grow-width="false" fo:min-width="16cm" fo:min-height="4cm" style:wrap="run-through" style:run-through="background" style:number-wrapped-paragraphs="no-limit" style:vertical-pos="middle" style:vertical-rel="page-content" style:horizontal-pos="center" style:horizontal-rel="page-content"/></style:style>` : '') +
    main.layout + others.map((o) => o.layout).join('') + `</office:automatic-styles>` +
    `<office:master-styles><style:master-page style:name="Standard" style:page-layout-name="pm1">${main.header}${main.footer}</style:master-page>` +
    others.map((o, i) => `<style:master-page style:name="${o.name}" style:page-layout-name="pm${i + 2}">${ownTabs(o.header + o.footer, i)}</style:master-page>`).join('') + `</office:master-styles>` +
    `</office:document-styles>`
  );
};

const turnName = (i: number) => 'PakerTurn' + (i + 1);

/** Odstęp między akapitami to większa z dwóch wartości, tak jak na ekranie i w Wordzie (LibreOffice domyślnie je dodaje). */
const SETTINGS_XML = '<?xml version="1.0" encoding="UTF-8"?><office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" xmlns:ooo="http://openoffice.org/2004/office" office:version="1.3"><office:settings><config:config-item-set config:name="ooo:configuration-settings">' +
  Object.entries({ AddParaTableSpacing: false, AddParaTableSpacingAtStart: true, AddExternalLeading: true, UseFormerLineSpacing: false, UseFormerObjectPositioning: false, UseFormerTextWrapping: false, UseOldNumbering: false, UseOldPrinterMetrics: false, AddFrameOffsets: false, ConsiderTextWrapOnObjPos: false, IgnoreFirstLineIndentInNumbering: false, DoNotResetParaAttrsForNumFont: false, DoNotJustifyLinesWithManualBreak: false, TableRowKeep: false, IgnoreTabsAndBlanksForLineCalculation: false, TabsRelativeToIndent: true })
    .map(([k, v]) => `<config:config-item config:name="${k}" config:type="boolean">${v}</config:config-item>`).join('') + '</config:config-item-set></office:settings></office:document-settings>';

export async function exportOdt(json: PMNode, title = 'Dokument', page: PageSetup = defaultPage()): Promise<Uint8Array> {
  FN_N = 0; EN_N = 0; json = expandToc(json);
  const ctx = new Ctx(page);
  ctx.bm = bookmarkEdges(json);
  ctx.cm = commentEdges(json);
  // strona tytułowa przy kilku kolumnach: kolumny dostaje tylko sekcja z treścią, nie cała strona
  const all = json.content ?? [];
  const cut = page.cols > 1 ? all.findIndex((n) => n.type === 'pageBreak' && n.attrs?.title) : -1;
  const xml = (list: PMNode[], count = page.cols, own = page) => {
    ctx.own = own; ctx.area = printableArea(own, count);
    // Attach a manual break to the next text block. A stand-alone empty
    // paragraph would occupy the first line (or column) of the new page.
    let result = '';
    for (let i = 0; i < list.length; i++) {
      const current = list[i], next = list[i+1];
      if (current.type === 'pageBreak' && next?.content?.length &&
          (next.type === 'paragraph' || next.type === 'heading')) {
        result += block({...next, attrs:{...next.attrs, pageBreakBefore:true}}, ctx);
        i++;
      } else result += block(current, ctx);
    }
    return result + ctx.restFloating();
  };
  const cover = all.slice(0, cut + 1);
  const last = cover[cut - 1];
  if (last && (last.type === 'paragraph' || last.type === 'heading')) {
    cover.pop();
    cover[cut - 1] = {...last, attrs:{...last.attrs, pageBreakAfter:true}};
  }
  /** Pierwszy akapit albo tabela fragmentu dostaje styl, który zaczyna stronę według podanego wzorca. */
  let openings = 0;
  const openWith = (body: string, master: string, number?: number) => body.replace(/<(text:p|text:h|table:table)\b[^>]*?\b(text|table):style-name="([^"]+)"[^>]*>/,(tag,element,ns,style)=>{
    const table=element==='table:table',family=table?'table':'paragraph',property=family+'-properties', name = number === undefined ? 'PakerOpen' + (++openings) : 'PakerPageStart';
    const target=table?ctx.tableStyleXml:ctx.paraStyleXml, numbered = number === undefined ? '' : ' style:page-number="'+number+'"';
    const original=target.find(x=>x.startsWith('<style:style style:name="'+style+'"'));
    if(original){
      // Automatic styles may only inherit common styles, not another
      // automatic style. Copy the original properties to the new style.
      let clone=original.replace(/ style:master-page-name="[^"]*"/,'').replace('style:name="'+style+'"','style:name="'+name+'" style:master-page-name="'+(/ style:master-page-name="([^"]*)"/.exec(original)?.[1]??master)+'"');
      const marker='<style:'+property;
      if(numbered){
        if(clone.includes(marker))clone=clone.replace(marker,marker+numbered);
        else clone=clone.replace('</style:style>',marker+numbered+'/></style:style>');
      }
      target.push(clone);
    }else target.push('<style:style style:name="'+name+'" style:family="'+family+'" style:parent-style-name="'+style+'" style:master-page-name="'+master+'">'+(numbered?'<style:'+property+numbered+'/>':'')+'</style:style>');
    return tag.replace(ns+':style-name="'+style+'"',ns+':style-name="'+name+'"');
  });
  const turns: PageSetup[] = [], turnKeys: string[] = [];
  const masterOf = (own: PageSetup) => { const key = JSON.stringify(own); let i = turnKeys.indexOf(key); if (i < 0) { i = turnKeys.push(key) - 1; turns.push(own); } return turnName(i); };
  const blank = '<text:p text:style-name="Standard"/>', main = dropEdgeBreaks(cut > 0 ? all.slice(cut + 1) : all);
  let bodies = 0;
  const plain = (list: PMNode[]) => cut > 0 ? `<text:section text:style-name="obpCols" text:name="Treść${++bodies > 1 ? bodies : ''}">${xml(list) || blank}</text:section>` : xml(list);
  let bodyXml = cut > 0 ? xml(cover, 1) : '';
  if (main.some((n) => n.type === 'pageSection')) {
    let run: PMNode[] = [], turned = false;
    const flush = () => {
      if (!run.length) return;
      // Powrót do ułożenia dokumentu: osobny wzorzec bez nagłówka pierwszej strony.
      const made = plain(run); run = [];
      bodyXml += turned ? openWith(made, page.diffFirst ? masterOf({ ...page, cols: cut > 0 ? 1 : page.cols, diffFirst: false, headerFirst: '', footerFirst: '' }) : 'Standard') : made;
      turned = false;
    };
    for (const n of main) {
      if (n.type !== 'pageSection') { run.push(n); continue; }
      flush();
      const own = { ...sectionPage(page, n.attrs ?? {}), ...(bodyXml ? { diffFirst: false, headerFirst: '', footerFirst: '' } : {}) }, list = n.content ?? [];
      // Wzorca strony nie da się zmienić wewnątrz sekcji z kolumnami.
      bodyXml += openWith((list[0]?.type === 'columns' ? blank : '') + (xml(list, 1, own) || blank), masterOf(own)); turned = true;
    }
    flush(); ctx.own = page;
  } else bodyXml += plain(main);
  bodyXml ||= blank;
  const firstPage=safePageStart(page.numStart);
  if(firstPage!==1)bodyXml=openWith(bodyXml,'Standard',firstPage);
  const colsStyle = cut > 0 ? `<style:style style:name="obpCols" style:family="section"><style:section-properties>${columnsXml(page.cols, page.colGap, page.colLine)}</style:section-properties></style:style>` : '';
  const content =
    `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS} office:version="1.3">` +
    `<office:font-face-decls/>` +
    `<office:automatic-styles>` +
    ctx.textStyleXml.join('') + ctx.paraStyleXml.join('') + ctx.tableStyleXml.join('') +
    `<style:style style:name="KeepRow" style:family="table-row"><style:table-row-properties fo:keep-together="always"/></style:style>` +
    `<style:style style:name="CellD" style:family="table-cell"><style:table-cell-properties fo:padding="0.1cm" fo:border="0.5pt solid #999999"/></style:style>` +
    `<style:style style:name="CellH" style:family="table-cell"><style:table-cell-properties fo:padding="0.1cm" fo:border="0.5pt solid #999999" fo:background-color="#eeeeee"/></style:style>` +
    `<style:style style:name="frL" style:family="graphic"><style:graphic-properties style:wrap="parallel" style:run-through="foreground" style:number-wrapped-paragraphs="no-limit" style:vertical-pos="top" style:vertical-rel="paragraph" style:horizontal-pos="left" style:horizontal-rel="paragraph" fo:margin-right="0.25cm" fo:margin-top="0.1cm" fo:margin-bottom="0.1cm" fo:padding="0cm" fo:border="none"/></style:style>` +
    `<style:style style:name="frR" style:family="graphic"><style:graphic-properties style:wrap="parallel" style:run-through="foreground" style:number-wrapped-paragraphs="no-limit" style:vertical-pos="top" style:vertical-rel="paragraph" style:horizontal-pos="right" style:horizontal-rel="paragraph" fo:margin-left="0.25cm" fo:margin-top="0.1cm" fo:margin-bottom="0.1cm" fo:padding="0cm" fo:border="none"/></style:style>` +
    `<style:style style:name="fr1" style:family="graphic"><style:graphic-properties style:vertical-pos="top" style:vertical-rel="baseline" style:horizontal-pos="center" style:horizontal-rel="paragraph" fo:padding="0cm" fo:border="none"/></style:style>` +
    Array.from(ctx.listStyles, ([xml, name]) => `<text:list-style style:name="${name}">${xml}</text:list-style>`).join('') +
    `<text:list-style style:name="L1">${listLevels('bullet')}</text:list-style>` +
    `<text:list-style style:name="L2">${listLevels('number')}</text:list-style>` +
    `<text:list-style style:name="L3">${listLevels('number', 'legal')}</text:list-style>` +
    `<text:list-style style:name="L4">${listLevels('number', 'outline')}</text:list-style>` +
    Array.from(ctx.listFormats, type => '<text:list-style style:name="List' + type.charCodeAt(0) + '">' +
      listLevels('number',undefined,type) + '</text:list-style>').join('') +
    `${colsStyle}${[...ctx.secStyles].join('')}</office:automatic-styles>` +
    `<office:body><office:text>${ctx.regions.length ? `<text:tracked-changes text:track-changes="false">${ctx.regions.join('')}</text:tracked-changes>` : ''}${ctx.sequences.size ? `<text:sequence-decls>${[...ctx.sequences].map((s) => `<text:sequence-decl text:display-outline-level="0" text:name="${esc(s)}"/>`).join('')}</text:sequence-decls>` : ''}${bodyXml}</office:text></office:body></office:document-content>`;

  const manifest =
    `<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">` +
    `<manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="application/vnd.oasis.opendocument.text"/>` +
    `<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>` +
    `<manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>` +
    `<manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/>` +
    `<manifest:file-entry manifest:full-path="settings.xml" manifest:media-type="text/xml"/>` +
    ctx.pictures.map((p) => `<manifest:file-entry manifest:full-path="${p.name}" manifest:media-type="${p.mime}"/>`).join('') +
    ctx.charts.map((f) => `<manifest:file-entry manifest:full-path="${f.name}/" manifest:media-type="application/vnd.oasis.opendocument.chart" manifest:version="1.3"/><manifest:file-entry manifest:full-path="${f.name}/content.xml" manifest:media-type="text/xml"/>`).join('') +
    ctx.formulas.map(f=>`<manifest:file-entry manifest:full-path="${f.name}/" manifest:media-type="application/vnd.oasis.opendocument.formula" manifest:version="1.3"/><manifest:file-entry manifest:full-path="${f.name}/content.xml" manifest:media-type="text/xml"/>`).join('')+
    `</manifest:manifest>`;

  const now = new Date().toISOString();
  const meta =
    `<?xml version="1.0" encoding="UTF-8"?><office:document-meta ${NS} office:version="1.3"><office:meta>` +
    `<dc:title>${esc(title)}</dc:title><meta:generator>Office by Paker</meta:generator>` +
    `<meta:creation-date>${now}</meta:creation-date><dc:date>${now}</dc:date></office:meta></office:document-meta>`;

  const zip = new PakerZip();
  zip.file('mimetype', 'application/vnd.oasis.opendocument.text', { compression: 'STORE' }); // musi być pierwszy i nieskompresowany
  zip.file('META-INF/manifest.xml', manifest);
  zip.file('content.xml', content);
  zip.file('styles.xml', STYLES_XML(cut > 0 ? { ...page, cols: 1 } : page, [...ctx.namedStyles.values()], turns));
  zip.file('meta.xml', meta);
  zip.file('settings.xml', SETTINGS_XML);
  for (const p of ctx.pictures) zip.file(p.name, p.bytes);
  for (const f of ctx.charts) zip.file(f.name + '/content.xml', f.xml);
  for(const f of ctx.formulas)zip.file(f.name+'/content.xml',f.xml);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', mimeType: 'application/vnd.oasis.opendocument.text' });
}





