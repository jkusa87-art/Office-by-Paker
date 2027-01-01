import { normalizeNoteSettings, noteRestartFromWord, type NoteKind } from './note-format';
import { tableAlign, tableWidthValue, tablePreferredPercent, tableTwips, tableLayoutHtml, type TableLayout } from './table-layout';
import { CELL_SIDES, cellVAlign, paddingValue, paddingData, DOCX_CELL_PADDING, normalBorder, customBorders, bordersData, rowHeight, type CellPadding, type CellBorders } from './table-format';
import { parseOfficeXml, officeRelationships, internalPartPath } from './office-xml';
import { packageImage } from './package-image';
import { widthAttr } from './util';
import { bulletText, defaultLeft, hfRich, isDefaultLook, lookAttr, numberText, PAGE_TOKEN, safeLeader, safePageBorder, tabsData, TOTAL_TOKEN, type ListLook, type PageBorder, type TabKind, type TabStop } from './tabs-lists';
// Własny import DOCX -> HTML (dla edytora). Zachowuje wyrównanie, kolory, rozmiary, listy,
// tabele (z scalaniem komórek), hiperłącza i obrazy.
import PakerZip from './paker-zip.mjs';
import { parseChartXml } from '../sheets/chart-read';
import { captureAnchor, readRels } from '../sheets/xlsx-foreign';
import { cleanControl, newControl, readFrame, readParaBorder, readShape, readVml, shapeSvg, themeColors, colorIn, type ChartNode, type KeptNode, type ShapeData } from './word-objects';
import { ommlToLinear } from '../writer/equation';
import { Flow, flowData, ParaFmt, ParaKind, paraDefaults, diffPara, paraData } from './para';
import { esc } from './util';
import { runHtml, styledRunHtml, type RunProps, safeUnderline, safeUnderlineInk, safeSpacing, safeScale, safeLanguage, safeEmphasis, safeKerning } from './writer-run';

function noteText(root: Element): string {
  // A move-from revision can contain ordinary w:t nodes, not just delText.
  const visible = (el: Element, boundary: Element, excludeNestedParagraph = false) => {
    for (let a = el.parentElement; a && a !== boundary; a = a.parentElement) {
      if (a.namespaceURI === W && (['del', 'moveFrom'].includes(a.localName) ||
          (excludeNestedParagraph && a.localName === 'p'))) return false;
    }
    return true;
  };
  return Array.from(root.getElementsByTagNameNS(W, 'p')).filter(p => visible(p, root)).map(p =>
    Array.from(p.getElementsByTagNameNS(W, 'r')).filter(r => visible(r, p, true)).map(r =>
      Array.from(r.children, node => {
        if (node.namespaceURI !== W) return '';
        switch (node.localName) {
          case 't': return node.textContent ?? '';
          case 'br': case 'cr': return '\n';
          case 'ptab': case 'tab': return '\t';
          case 'noBreakHyphen': return '\u2011';
          case 'softHyphen': return '\u00ad';
          case 'sym': return symbolText(node);
          default: return '';
        }
      }).join('')).join('')).join('\n');
}

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const HIGHLIGHTS: Record<string, string> = {
  yellow: '#ffff00', green: '#00ff00', cyan: '#00ffff', magenta: '#ff00ff', blue: '#0000ff',
  red: '#ff0000', darkBlue: '#000080', darkCyan: '#008080', darkGreen: '#008000',
  darkMagenta: '#800080', darkRed: '#800000', darkYellow: '#808000', darkGray: '#808080',
  lightGray: '#c0c0c0', black: '#000000', white: '#ffffff',
};

function kids(el: Element, name?: string): Element[] {
  const out: Element[] = [];
  for (let c = el.firstElementChild; c; c = c.nextElementSibling) {
    if (!name || c.localName === name) out.push(c);
  }
  return out;
}
function kid(el: Element | null | undefined, name: string): Element | null {
  if (!el) return null;
  for (let c = el.firstElementChild; c; c = c.nextElementSibling) if (c.localName === name) return c;
  return null;
}
function wordKid(el: Element | null | undefined, name: string): Element | null {
  return el ? kids(el, name).find(e=>e.namespaceURI===W) ?? null : null;
}
function wattr(el: Element | null | undefined, name: string, ns = W): string | null {
  if (!el) return null;
  return el.getAttributeNS(ns, name) ?? el.getAttribute((ns === W ? 'w:' : 'r:') + name);
}
function symbolText(el:Element):string {
  const raw=wattr(el,'char')??'';
  const cp=/^[0-9a-f]{4,6}$/i.test(raw)?parseInt(raw,16):0;
  return cp>=0x20&&cp<=0x10ffff&&!(cp>=0xd800&&cp<=0xdfff)&&cp!==0xfffe&&cp!==0xffff
    ? String.fromCodePoint(cp) : '';
}

function onOff(el: Element | null): boolean | undefined {
  if (!el) return undefined;
  const v = wattr(el, 'val');
  return !(v === '0' || v === 'false' || v === 'off');
}

// PAGE is rendered dynamically. Only promote an adjacent slash-separated
// NUMPAGES to the same live counter; unrelated cached fields remain text.
function readHeaderFooter(d: Document) {
  const pageField = (code: string) => /^\s*PAGE(?:\s|\\|$)/i.test(code);
  const totalField=(code:string)=>/^\s*NUMPAGES(?:\s|\\|$)/i.test(code);
  const fields: { code: string; hidden: boolean; seen?: boolean }[] = [];
  let text='',num=false,total=false,hidden=0,tabBefore=false,pageInParagraph=false;
  let tabStep='\t',rich='',firstAlign:'left'|'center'|'right'|null=null,look:{size?:number;color?:string}|undefined; // wiersz z częściami i polami, w zapisie z tabulatorami
  let paragraphAlign:'left'|'center'|'right'|undefined,position:typeof paragraphAlign;
  const mark=(code:string):boolean=>{
    if(pageField(code)){
      rich+=PAGE_TOKEN;
      num=true;pageInParagraph=true;position=tabBefore?'right':paragraphAlign;
      text=text.replace(/\s*·\s*$/,'');return true;
    }
    if(totalField(code))rich+=TOTAL_TOKEN;
    if(totalField(code)&&pageInParagraph&&/\/\s*$/.test(text)){
      total=true;text=text.replace(/\s*\/\s*$/,'');return true;
    }
    return false;
  };
  const pending:Element[]=[d.documentElement];
  while(pending.length){
    const el=pending.pop()!;
    if(el.namespaceURI===W){
      switch(el.localName){
        case 'del':case 'moveFrom':case 'rPr':continue;
        case 'p':{
          const align=wattr(kid(kid(el,'pPr'),'jc'),'val');
          paragraphAlign=align==='right'||align==='end'?'right':align==='left'||align==='start'?'left':align==='center'?'center':undefined;
          // Jeden tabulator do prawej krawędzi: w naszym zapisie prawa część stoi za dwoma tabulatorami.
          {const stops=kids(kid(kid(el,'pPr'),'tabs')??el,'tab').filter(t=>wattr(t,'val')!=='clear');tabStep=stops.length===1&&/^(right|end)$/.test(wattr(stops[0],'val')??'')?'\t\t':'\t';}
          if(firstAlign===null)firstAlign=paragraphAlign??'left';
          tabBefore=false;pageInParagraph=false;if(!hidden){text+=' ';rich+=rich?'\n':'';}break;
        }
        case 'pPr':continue;
        case 'fldSimple':if(mark(wattr(el,'instr')??''))continue;if(totalField(wattr(el,'instr')??'')){if(!hidden)text+=el.textContent??'';continue;}break;
        case 'instrText':if(fields.length)fields[fields.length-1].code+=el.textContent??'';continue;
        case 'fldChar':{
          const type=wattr(el,'fldCharType');
          if(type==='begin')fields.push({code:'',hidden:false});
          else if(type==='separate'||type==='end'){
            const field=fields[fields.length-1];
            if(field&&!field.hidden&&!field.seen){field.seen=true;if(mark(field.code)){field.hidden=true;hidden++;}}
            if(type==='end'&&fields.pop()?.hidden)hidden--;
          }continue;
        }
        // A content tab earlier on this line still positions a later PAGE field.
        case 't':if(!hidden){text+=el.textContent??'';if(!fields.length||fields.every(f=>!totalField(f.code)))rich+=el.textContent??'';if(!look&&el.textContent?.trim()){
          const rp=wordKid(el.parentElement,'rPr'),sz=Number(wattr(wordKid(rp,'sz'),'val')),color=wattr(wordKid(rp,'color'),'val');
          look={...(sz>0?{size:sz/2}:{}),...(color&&/^[0-9a-f]{6}$/i.test(color)?{color:'#'+color.toLowerCase()}:{})};
        }}continue;
        case 'tab':case 'ptab':if(!hidden){text+=' ';rich+=tabStep;tabBefore=true;}continue;
        case 'br':case 'cr':if(!hidden){text+='\n';rich+='\n';tabBefore=false;}continue;
        case 'noBreakHyphen':if(!hidden){text+='‑';rich+='‑';}continue;
        case 'softHyphen':if(!hidden){text+='\u00ad';rich+='\u00ad';}continue;
        case 'sym':if(!hidden){text+=symbolText(el);rich+=symbolText(el);}continue;
      }
    }
    for(let child=el.lastElementChild;child;child=child.previousElementSibling)pending.push(child);
  }
  const wm=Array.from(d.getElementsByTagNameNS('urn:schemas-microsoft-com:vml','textpath')).find(t=>t.hasAttribute('string'))?.getAttribute('string')??'';
  const plain=text.split('\n').map(line=>line.replace(/[^\S\n]+/g,' ').trim()).join('\n').trim();
  rich=rich.replace(/[^\S\n\t]+/g,' ').replace(/ *([\n\t]) */g,'$1').replace(/\t+(?=\n|$)/g,'').replace(/^[ \n]+|[ \n]+$/g,'');
  // Zwykły numer z boku lub na środku mają już własne ustawienie; pełny zapis jest dla pozostałych układów.
  const simple=!rich.includes(TOTAL_TOKEN)&&!/\{#\}[\s\S]*\S/.test(rich)||total;
  const columns=rich.replace(/\t+\{#\}(?: ?\/ ?\{##\})?$/,'').includes('\t')&&!!rich.replace(/[\t{}#\s]/g,'');
  const full=(num||hfRich(rich))&&!simple||columns?rich:null;
  return {text:full??plain,num:full===null&&num,position,total:full===null&&total,wm,align:firstAlign??'left',look};
}

interface StyleDef {
  ppr: RawPara; isDefault: boolean;
  id: string; name: string; basedOn?: string; type: string;
  jc?: string; bidi?: boolean; numId?: string; ilvl?: string; outline?: number; rpr: RunProps; hasRun: boolean;
}
const HEAD_SIZES = ['20pt', '16pt', '14pt', '12pt', '11pt', '11pt'];
interface LevelDef { fmt: string; text?: string; start: number; left?: number; first?: number; bold?: boolean; font?: string | null; suffix?: string }

/** Surowe wartości w:spacing i w:ind (twipy), łączone po kolei: domyślne → style → akapit. */
interface RawPara extends Flow { tabs?: (TabStop | { pos: number; clear: true })[]; pbd?: string | null; breakBefore?: boolean; pbg?:string|null; before?: number; after?: number; beforeLines?: number; afterLines?: number; line?: number; lineRule?: string; left?: number; right?: number; start?: number; end?: number; first?: number }

function rawPara(pPr: Element | null): RawPara {
  const r: RawPara = {};
  const num = (el: Element | null, ...names: string[]) => {
    for (const n of names) { const v = wattr(el, n); if (v != null && /^-?\d+(\.\d+)?$/.test(v)) return Number(v); }
    return undefined;
  };
  const sp = kid(pPr, 'spacing'), ind = kid(pPr, 'ind');
  const set = <K extends keyof RawPara>(k: K, v: RawPara[K] | undefined) => { if (v !== undefined) r[k] = v; };
  const tabs = kids(pPr ? kid(pPr, 'tabs') ?? pPr : document.createElement('i'), 'tab').flatMap((t): NonNullable<RawPara['tabs']> => {
    const pos = num(t, 'pos'), val = wattr(t, 'val') ?? 'left'; if (pos === undefined) return [];
    if (val === 'clear') return [{ pos: twipToCm(pos), clear: true }];
    const kind: TabKind | null = val === 'left' || val === 'start' || val === 'num' ? 'left' : val === 'center' ? 'center' : val === 'right' || val === 'end' ? 'right' : val === 'decimal' ? 'decimal' : null;
    const lead = wattr(t, 'leader'), leader = safeLeader(lead === 'middleDot' ? 'dot' : lead === 'heavy' ? 'underscore' : lead);
    return kind ? [{ pos: twipToCm(pos), kind, ...(leader ? { leader } : {}) }] : [];
  });
  if (tabs.length) r.tabs = tabs;
  set('breakBefore', onOff(kid(pPr, 'pageBreakBefore')));
  set('keepNext', onOff(kid(pPr, 'keepNext')));
  set('keepLines', onOff(kid(pPr, 'keepLines')));
  set('widowControl',onOff(kid(pPr,'widowControl')));
  set('contextualSpacing',onOff(kid(pPr,'contextualSpacing')));
  const pbd=readParaBorder(kid(pPr,'pBdr'));if(pbd!==undefined)r.pbd=pbd?JSON.stringify(pbd):null;
  const shade=kid(pPr,'shd'),fill=wattr(shade,'fill');
  if(shade&&(wattr(shade,'val')==='nil'||fill==='auto'))r.pbg=null;
  else if(fill&&/^[0-9a-f]{6}$/i.test(fill))r.pbg='#'+fill.toLowerCase();
  for(const side of ['before','after'] as const){
    const relative=side==='before'?'beforeLines':'afterLines';
    const value=num(sp,side), lineValue=num(sp,relative);
    set(side,value);
    // A concrete direct spacing value resets an inherited relative value.
    if(lineValue!==undefined&&lineValue>=0)r[relative]=lineValue;
    else if(value!==undefined)r[relative]=undefined;
  }
  set('line', num(sp, 'line'));
  set('lineRule', wattr(sp, 'lineRule') ?? undefined);
  set('left', num(ind, 'left')); set('right', num(ind, 'right'));
  set('start', num(ind, 'start')); set('end', num(ind, 'end'));
  const hanging = num(ind, 'hanging');
  set('first', hanging !== undefined ? -hanging : num(ind, 'firstLine'));
  return r;
}

/** Normalize logical indentation in each precedence layer, so a direct
 * physical margin can override a logical margin inherited from a style. */
function physicalPara(r:RawPara, rtl:boolean):RawPara {
  const {start,end,...out}=r;
  const left=rtl?end:start, right=rtl?start:end;
  if(left!==undefined)out.left=left;
  if(right!==undefined)out.right=right;
  return out;
}

/** Tabulatory zbieramy z kolejnych warstw; „clear” usuwa odziedziczony. */
function mergeTabs(layers: (RawPara['tabs'] | undefined)[]): TabStop[] {
  const at = new Map<number, TabStop>();
  for (const layer of layers) for (const t of layer ?? []) { const k = Math.round(t.pos * 100); if ('clear' in t) { for (const near of [k - 1, k, k + 1]) at.delete(near); } else at.set(k, t); }
  return [...at.values()];
}

/** `full` = wartości skuteczne (braki to zera Worda); inaczej tylko to, co zapisane wprost. */
function paraFmtOf(r: RawPara, full: boolean): ParaFmt {
  const pt = (v: number | undefined) => (v === undefined ? (full ? 0 : null) : v / 20);
  const cm = (v: number | undefined) => (v === undefined ? (full ? 0 : null) : twipToCm(v));
  const line = r.line === undefined ? (full ? '1' : null)
    : r.lineRule === 'exact' ? `${r.line / 20}pt` : r.lineRule === 'atLeast' ? `min${r.line / 20}pt` : String(Number((r.line / 240).toPrecision(12)));
  // beforeLines/afterLines are hundredths of a line. When the source
  // specifies an exact line height, the editor can recover the exact points.
  // An automatic height depends on font metrics, so keep native twips there.
  const space=(side:'before'|'after')=>{
    const rel=r[side==='before'?'beforeLines':'afterLines'];
    return rel!==undefined&&r.lineRule==='exact'&&r.line!==undefined&&r.line>0
      ? pt(r.line*rel/100) : pt(r[side]);
  };
  return { spaceBefore: space('before'), spaceAfter: space('after'), lineHeight: line, indentLeft: cm(r.left), indentRight: cm(r.right), indentFirst: cm(r.first) };
}

export interface DocxImportResult { html: string; page?: PageSetup; }

import { PageSetup, sectionSetup, sectionTag, normalizePage, twipToCm, defaultPage, safePageNum, safePageStart, safePageFormat } from './page';

const PB = '\uE000PB\uE000'; // chwilowy znacznik podziału strony
const SECT_BREAK = '<div data-page-break></div>';

export async function importDocx(data: ArrayBuffer | Uint8Array): Promise<DocxImportResult> {
  const zip = await PakerZip.loadAsync(data);
  const read = async (p: string) => zip.file(p)?.async('string') ?? null;
  const parse = parseOfficeXml;

  const docXml = await read('word/document.xml');
  if (!docXml) throw new Error('To nie jest poprawny plik DOCX (brak word/document.xml).');
  const doc = parse(docXml);
  const root = doc.documentElement;
  const bodies = Array.from(root.children).filter(el => el.namespaceURI === W && el.localName === 'body');
  if (root.namespaceURI !== W || root.localName !== 'document' || bodies.length !== 1)
    throw new Error('Uszkodzony plik DOCX (brak prawidłowej treści dokumentu).');
  const body = bodies[0];
  const stylesXml = await read('word/styles.xml');
  const numXml = await read('word/numbering.xml');
  const relsXml = await read('word/_rels/document.xml.rels');

  // Part tables must not let a nested record or duplicate identifier replace
  // a legitimate note/comment. Accept only the actual direct part records.
  function records(xml: string, plural: string, singular: string): Element[] {
    const part = parse(xml).documentElement;
    if (part.namespaceURI !== W || part.localName !== plural)
      throw new Error('Niepoprawna część przypisów lub komentarzy DOCX.');
    const seen = new Set<string>();
    const items = Array.from(part.children).filter(el => el.namespaceURI === W && el.localName === singular);
    for (const item of items) {
      const id = wattr(item, 'id');
      if (!id || seen.has(id)) throw new Error('Niejednoznaczny identyfikator przypisu lub komentarza DOCX.');
      seen.add(id);
    }
    return items;
  }
  const endnotes = new Map<string, string>();
  const enXml = await read('word/endnotes.xml');
  if (enXml) {
    for (const f of records(enXml, 'endnotes', 'endnote')) {
      const t = wattr(f, 'type');
      if (t === 'separator' || t === 'continuationSeparator' || t === 'continuationNotice') continue;
      endnotes.set(wattr(f, 'id') ?? '', noteText(f));
    }
  }
  const footnotes = new Map<string, string>();
  const fnXml = await read('word/footnotes.xml');
  if (fnXml) {
    for (const f of records(fnXml, 'footnotes', 'footnote')) {
      const t = wattr(f, 'type');
      if (t === 'separator' || t === 'continuationSeparator' || t === 'continuationNotice') continue;
      const txt = noteText(f);
      footnotes.set(wattr(f, 'id') ?? '', txt);
    }
  }

  const comments = new Map<string, { text: string; author: string; date: string }>();
  const cmXml = await read('word/comments.xml');
  if (cmXml) {
    for (const c of records(cmXml, 'comments', 'comment')) {
      const txt = noteText(c);
      comments.set(wattr(c, 'id') ?? '', { text: txt, author: wattr(c, 'author') ?? '', date: wattr(c, 'date') ?? '' });
    }
  }

  // --- relacje
  const rels = new Map<string, { target: string; mode: string | null }>();
  if (relsXml) {
    for (const r of officeRelationships(parse(relsXml), true)) {
      const id = r.getAttribute('Id');
      if (!id || rels.has(id)) throw new Error('Niejednoznaczna relacja DOCX.');
      rels.set(id, { target: r.getAttribute('Target') ?? '', mode: r.getAttribute('TargetMode') });
    }
  }

  // --- czcionki motywu (Word zapisuje w stylach samo odwołanie, np. „minorHAnsi”)
  const themeXml = await read('word/theme/theme1.xml');
  const themeFont = new Map<string, string>();
  if (themeXml) try {
    const fonts = parse(themeXml).getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main', 'fontScheme')[0];
    for (const k of ['major', 'minor']) { const face = kid(kid(fonts, k + 'Font'), 'latin')?.getAttribute('typeface')?.trim(); if (face) themeFont.set(k, face); }
  } catch { /* uszkodzony motyw nie blokuje treści */ }
  // --- style
  const styles = new Map<string, StyleDef>();
  const styleRoot = stylesXml ? parse(stylesXml).documentElement : null;
  const wordChildren = (el: Element | null, name: string) =>
    el ? Array.from(el.children).filter(c => c.namespaceURI === W && c.localName === name) : [];
  if (styleRoot) {
    if (styleRoot.namespaceURI !== W || styleRoot.localName !== 'styles') throw new Error('Niepoprawna część stylów DOCX.');
    for (const s of wordChildren(styleRoot, 'style')) {
      const id = wattr(s, 'styleId') ?? '';
      if (!id || styles.has(id)) throw new Error('Niejednoznaczny identyfikator stylu DOCX.');
      const pPr = kid(s, 'pPr');
      const numPr = kid(pPr, 'numPr');
      styles.set(id, {
        ppr: rawPara(pPr), isDefault: ['1', 'true', 'on'].includes(wattr(s, 'default') ?? ''),
        id, type: wattr(s, 'type') ?? 'paragraph',
        name: wattr(kid(s, 'name'), 'val') ?? id,
        basedOn: wattr(kid(s, 'basedOn'), 'val') ?? undefined,
        jc: wattr(kid(pPr, 'jc'), 'val') ?? undefined, bidi: onOff(wordKid(pPr,'bidi')),
        numId: wattr(kid(numPr, 'numId'), 'val') ?? undefined,
        ilvl: wattr(kid(numPr, 'ilvl'), 'val') ?? undefined,
        outline: kid(pPr, 'outlineLvl') ? parseInt(wattr(kid(pPr, 'outlineLvl'), 'val') ?? '9', 10) : undefined,
        rpr: parseRPr(kid(s, 'rPr')), hasRun: !!kid(s, 'rPr'),
      });
    }
  }
  // Style tabel: trzymamy same elementy, a cechy komórki liczymy przy jej odczycie.
  const tableStyleEls = new Map<string, Element>();
  let defaultTableStyle: string | undefined;
  for (const s of wordChildren(styleRoot, 'style')) if (wattr(s, 'type') === 'table') {
    const id = wattr(s, 'styleId')!; tableStyleEls.set(id, s);
    if (['1', 'true', 'on'].includes(wattr(s, 'default') ?? '')) defaultTableStyle = id;
  }
  /** Łańcuch stylów tabeli od ogólnego do szczegółowego. */
  const tableChain = (id: string | null | undefined): Element[] => {
    const out: Element[] = [], seen = new Set<string>();
    while (id && tableStyleEls.has(id) && !seen.has(id)) { seen.add(id); const el = tableStyleEls.get(id)!; out.unshift(el); id = wattr(kid(el, 'basedOn'), 'val'); }
    return out;
  };
  // Domyślna czcionka/rozmiar dokumentu – nie zapisujemy ich w każdym przebiegu.
  const defaults: RunProps = {};
  const defaultGroups = wordChildren(styleRoot, 'docDefaults');
  if (defaultGroups.length > 1) throw new Error('Niejednoznaczne ustawienia domyślne DOCX.');
  const defaultGroup = defaultGroups[0] ?? null;
  const runDefaults = wordChildren(defaultGroup, 'rPrDefault');
  const paragraphDefaults = wordChildren(defaultGroup, 'pPrDefault');
  if (runDefaults.length > 1 || paragraphDefaults.length > 1) throw new Error('Niejednoznaczne ustawienia domyślne DOCX.');
  if (styleRoot) {
    Object.assign(defaults, parseRPr(wordChildren(runDefaults[0] ?? null, 'rPr')[0] ?? null));
  }
  const docParaDefaults = wordChildren(paragraphDefaults[0] ?? null, 'pPr')[0] ?? null;
  const paraBase: RawPara = rawPara(docParaDefaults);
  const hasDefaults = !!docParaDefaults || paragraphDefaults.length > 0;
  /** Cechy ze stylu tabeli dla akapitów bieżącej komórki. */
  let inCell: { ppr: RawPara; rpr: RunProps } | null = null;
  let inHead = false;
  const defaultJc = wattr(wordKid(docParaDefaults, 'jc'), 'val');
  const defaultBidi=onOff(wordKid(docParaDefaults,'bidi'))??false;
  const defaultStyle = Array.from(styles.values()).find((s) => s.type === 'paragraph' && s.isDefault)?.id;
  const chain = (id: string | undefined): StyleDef[] => {
    const out: StyleDef[] = [];
    const seen = new Set<string>();
    while (id && styles.has(id) && !seen.has(id)) {
      seen.add(id);
      const s = styles.get(id)!;
      out.push(s);
      id = s.basedOn;
    }
    return out; // od najbardziej szczegółowego
  };

  // --- numeracja
  const numToAbstract = new Map<string, string>();
  const abstractLevels = new Map<string, Map<number, LevelDef>>();
  const concreteLevels = new Map<string,Map<number,LevelDef>>();
  const overrideStarts = new Map<string,Set<number>>();
  function levelDef(l: Element | null, base?: LevelDef, override?: Element | null): LevelDef {
    const ind = rawPara(kid(l,'pPr'));
    const start = Number(wattr(override ?? null,'val') ?? wattr(kid(l,'start'),'val') ?? base?.start ?? 1);
    return {
      start: Number.isSafeInteger(start) && start >= 0 ? start : 1,
      fmt: wattr(kid(l,'numFmt'),'val') ?? base?.fmt ?? 'decimal',
      text: wattr(kid(l,'lvlText'),'val') ?? base?.text ?? '',
      left: ind.left ?? ind.start ?? base?.left, first: ind.first ?? base?.first,
      bold: onOff(wordKid(kid(l,'rPr'),'b')) ?? base?.bold, font: wattr(wordKid(kid(l,'rPr'),'rFonts'),'ascii') ?? base?.font,
      suffix: wattr(kid(l,'suff'),'val') ?? base?.suffix
    };
  }
  if (numXml) {
    const nd = parse(numXml).documentElement;
    if (nd.namespaceURI !== W || nd.localName !== 'numbering') throw new Error('Niepoprawna część numeracji DOCX.');
    const levelIndex = (el: Element) => {
      const raw = wattr(el, 'ilvl');
      if (raw == null || !/^\d+$/.test(raw) || Number(raw) > 8) throw new Error('Niepoprawny poziom numeracji DOCX.');
      return Number(raw);
    };
    for (const a of wordChildren(nd, 'abstractNum')) {
      const id = wattr(a, 'abstractNumId') ?? '';
      if (!id || abstractLevels.has(id)) throw new Error('Niejednoznaczna numeracja DOCX.');
      const lv = new Map<number, LevelDef>();
      for (const l of wordChildren(a, 'lvl')) {
        const i = levelIndex(l);
        if (lv.has(i)) throw new Error('Niejednoznaczna numeracja DOCX.');
        lv.set(i, levelDef(l));
      }
      abstractLevels.set(id, lv);
    }
    const seenNums = new Set<string>();
    for (const n of wordChildren(nd, 'num')) {
      const id = wattr(n,'numId') ?? '';
      if (!id || seenNums.has(id)) throw new Error('Niejednoznaczna numeracja DOCX.');
      seenNums.add(id);
      const aid = wattr(wordChildren(n, 'abstractNumId')[0] ?? null, 'val');
      if (aid == null) continue;
      numToAbstract.set(id,aid);
      const levels = new Map(abstractLevels.get(aid));
      const starts = new Set<number>();
      const seenOverrides = new Set<number>();
      for (const o of wordChildren(n,'lvlOverride')) {
        const i = levelIndex(o);
        if (seenOverrides.has(i)) throw new Error('Niejednoznaczna numeracja DOCX.');
        seenOverrides.add(i);
        const start = kid(o,'startOverride');
        if (start) starts.add(i);
        levels.set(i,levelDef(kid(o,'lvl'),levels.get(i),start));
      }
      concreteLevels.set(id,levels);
      overrideStarts.set(id,starts);
    }
  }
  const listLs = (numId: string): string => {
    const lv = concreteLevels.get(numId);
    if (!lv) return '';
    if (lv.get(0)?.fmt === 'upperRoman' && lv.get(1)?.fmt === 'upperLetter') return ' data-ls="outline"';
    if (/%1\.%2/.test(lv.get(1)?.text ?? '')) return ' data-ls="legal"';
    return '';
  };
  const listTypes = new Map([['lowerRoman','i'],['upperRoman','I'],['lowerLetter','a'],['upperLetter','A']]);
  const counters = new Map<string,Map<number,number>>();

  function parseRPr(rpr: Element | null): RunProps {
    const p: RunProps = {}; let posSz = false;
    if (!rpr) return p;
    const complex = onOff(wordKid(rpr, 'cs')) === true || onOff(wordKid(rpr, 'rtl')) === true;
    const b = (complex ? onOff(wordKid(rpr,'bCs')) : undefined) ?? onOff(wordKid(rpr, 'b')); if (b !== undefined) p.b = b;
    const i = (complex ? onOff(wordKid(rpr,'iCs')) : undefined) ?? onOff(wordKid(rpr, 'i')); if (i !== undefined) p.i = i;
    const strike=onOff(wordKid(rpr,'strike')),doubleStrike=onOff(wordKid(rpr,'dstrike'));
    if(strike!==undefined)p.s=strike;
    if(doubleStrike!==undefined)p.doubleStrike=doubleStrike;
    const caps=onOff(wordKid(rpr,'caps')),smallCaps=onOff(wordKid(rpr,'smallCaps'));
    if(caps===true)p.caps='all';else if(smallCaps===true)p.caps='small';else if(caps!==undefined||smallCaps!==undefined)p.caps=undefined;
    const spacing=wattr(wordKid(rpr,'spacing'),'val');
    if(spacing!==null&&/^-?\d+$/.test(spacing))p.spacing=safeSpacing(Number(spacing)/20);
    const scale=wattr(wordKid(rpr,'w'),'val');
    if(scale!==null)p.scale=safeScale(scale.replace(/%$/,''));
    const lang=wattr(wordKid(rpr,'lang'),'val');
    if(lang!==null)p.language=safeLanguage(lang);
    const emphasis=wattr(wordKid(rpr,'em'),'val');
    if(emphasis!==null)p.emphasis=safeEmphasis(emphasis);
    const kern=wattr(wordKid(rpr,'kern'),'val');
    if(kern!==null){if(/^\d+$/.test(kern))p.kerning=safeKerning(Number(kern)/2);else if(/^\d+(?:\.\d+)?pt$/.test(kern))p.kerning=safeKerning(Number(kern.slice(0,-2)));}
    const va = wattr(wordKid(rpr, 'vertAlign'), 'val');
    if (va === 'superscript' || va === 'subscript' || va === 'baseline') {
      p.sup = va === 'superscript';
      p.sub = va === 'subscript';
    } else if (!va) {
      const pos = Number(wattr(wordKid(rpr, 'position'), 'val') ?? NaN);
      if (Number.isFinite(pos)) { p.sup = pos > 0; p.sub = pos < 0; posSz = pos !== 0; }
    }
    const u = wordKid(rpr, 'u');
    if (u) {
      const val=wattr(u,'val')??'single';p.u=val!=='none';
      p.underlineKind=p.u?safeUnderline(val):undefined;
      const color=wattr(u,'color');p.underlineColor=p.u&&color?safeUnderlineInk('#'+color):undefined;
    }
    const c = wattr(wordKid(rpr, 'color'), 'val');
    if (c === 'auto') p.color = undefined;
    else if (c && /^[0-9a-f]{6}$/i.test(c)) p.color = '#' + c.toLowerCase();
    const sz = (complex ? wattr(wordKid(rpr, 'szCs'), 'val') : null) ?? wattr(wordKid(rpr, 'sz'), 'val');
    if (sz && /^\d+$/.test(sz) && !posSz) p.size = `${parseInt(sz, 10) / 2}pt`;
    const hl = wattr(wordKid(rpr, 'highlight'), 'val');
    if (hl && HIGHLIGHTS[hl]) p.bg = HIGHLIGHTS[hl];
    else {
      const fill = wattr(wordKid(rpr, 'shd'), 'fill');
      if (fill === 'auto' || wattr(wordKid(rpr, 'shd'), 'val') === 'nil') p.bg = undefined;
      else if (fill && /^[0-9a-f]{6}$/i.test(fill)) p.bg = '#' + fill.toLowerCase();
      else if (hl === 'none') p.bg = undefined;
    }
    const f = wordKid(rpr, 'rFonts');
    const eastAsian = wattr(f, 'eastAsia');
    const preferred = complex ? wattr(f, 'cs') : wattr(f, 'hint') === 'eastAsia' ? eastAsian : null;
    const themed = wattr(f, 'asciiTheme') ?? wattr(f, 'hAnsiTheme'), fromTheme = themed ? themeFont.get(themed.startsWith('major') ? 'major' : 'minor') : undefined;
    const font = preferred ?? fromTheme ?? wattr(f, 'ascii') ?? wattr(f, 'hAnsi') ?? eastAsian;
    if (font) p.font = font;
    return p;
  }

  async function imageFor(rid: string): Promise<string | null> {
    const rel = rels.get(rid);
    if (!rel || rel.mode === 'External') return null;
    return packageImage(zip, rel.target, 'word/');
  }

  // ---------- kształty, wykresy, formanty i obiekty zachowywane w całości
  const theme = themeColors(themeXml), docRels = await readRels(zip, 'word/document.xml');
  let boxes: { html: string; own: boolean }[] = [], controlN = 0;
  let blockSdt: string | null = null;
  const cellSdt = new Map<Element, string>();
  const sdtHtml = (pr: string, inner: string) => `<span data-sdt="${esc(pr)}" data-cid="k${++controlN}">${inner}</span>`;
  const sdtPrOf = (el: Element): string | null => { const pr = wordKid(el, 'sdtPr'); return pr && !kid(pr, 'docPartObj') && !kid(pr, 'docPartList') ? cleanControl(pr) : null; };
  const json = (v: unknown) => esc(JSON.stringify(v));
  const addShape = async (found: { data: ShapeData; content: Element | null }) => {
    const outer = boxes; boxes = [];
    const inner = found.content ? await blocks(found.content) : '';
    const nested = boxes.map((b) => b.html).join(''); boxes = outer;
    boxes.push({ own: found.data.wrap === 'none', html: `<div data-shape="${json(found.data)}">${inner || '<p></p>'}</div>` + nested });
  };
  const sizeOf = (el: Element) => { const e = Array.from(el.getElementsByTagName('*')).find((x) => x.localName === 'extent'); return { w: Math.max(16, Math.round((Number(e?.getAttribute('cx')) || 1905000) / 9525)), h: Math.max(16, Math.round((Number(e?.getAttribute('cy')) || 952500) / 9525)) }; };
  /** Przybliżony podgląd grupy kształtów; w pliku zostaje oryginał. */
  const groupPreview = async (drawing: Element, w: number, h: number): Promise<string | undefined> => {
    const A = 'http://schemas.openxmlformats.org/drawingml/2006/main', top = Array.from(drawing.getElementsByTagName('*')).find((e) => /^(wgp|wpc)$/.test(e.localName)); if (!top) return undefined;
    const n = (e: Element | null, a: string) => Number(e?.getAttribute(a)) || 0; let out = '';
    const draw = async (g: Element, tf: (x: number, y: number) => [number, number], sx: number, sy: number): Promise<void> => {
      for (const e of Array.from(g.children)) {
        const xf = kid(kid(e, 'spPr') ?? kid(e, 'grpSpPr'), 'xfrm'), off = kid(xf, 'off'), ext = kid(xf, 'ext'); if (!off || !ext) continue;
        const [x, y] = tf(n(off, 'x'), n(off, 'y')), ew = n(ext, 'cx') * sx, eh = n(ext, 'cy') * sy;
        if (e.localName === 'grpSp') { const co = kid(xf, 'chOff'), ce = kid(xf, 'chExt'), kx = ew / (n(ce, 'cx') || 1), ky = eh / (n(ce, 'cy') || 1); await draw(e, (a, b) => [x + (a - n(co, 'x')) * kx, y + (b - n(co, 'y')) * ky], kx, ky); continue; }
        const rid = e.localName === 'pic' ? e.getElementsByTagNameNS(A, 'blip')[0]?.getAttributeNS(R, 'embed') : null, pic = rid ? await imageFor(rid) : null;
        if (pic) { out += `<image href="${esc(pic)}" x="${x}" y="${y}" width="${ew}" height="${eh}" preserveAspectRatio="none"/>`; continue; }
        const sp = kid(e, 'spPr'), ref = (k: string) => { const q = kid(kid(e, 'style'), k); return q && Number(q.getAttribute('idx')) > 0 ? colorIn(q, theme) : undefined; }, ln = kid(sp, 'ln');
        const fill = kid(sp, 'noFill') ? 'none' : colorIn(kid(sp, 'solidFill'), theme) ?? ref('fillRef') ?? 'none', line = kid(ln, 'noFill') ? 'none' : colorIn(kid(ln, 'solidFill'), theme) ?? ref('lnRef') ?? 'none';
        const prst = kid(sp, 'prstGeom')?.getAttribute('prst') ?? 'rect', path = shapeSvg({ prst } as ShapeData), style = `fill="${fill}" stroke="${line}" stroke-width="1" vector-effect="non-scaling-stroke"`;
        out += path ? `<path transform="translate(${x} ${y}) scale(${ew / 100} ${eh / 100})" d="${path}" ${style}/>` : prst === 'ellipse' ? `<ellipse cx="${x + ew / 2}" cy="${y + eh / 2}" rx="${ew / 2}" ry="${eh / 2}" ${style}/>` : `<rect x="${x}" y="${y}" width="${ew}" height="${eh}" ${style}/>`;
        const text = kid(e, 'txbx') ? noteText(kid(e, 'txbx')!).split('\n').filter(Boolean) : [];
        text.slice(0, 6).forEach((t, i) => { out += `<text x="${x + ew / 2}" y="${y + eh / 2 + (i - (text.length - 1) / 2) * 15 + 4}" font-size="12" text-anchor="middle" fill="${ref('fontRef') ?? '#000000'}">${esc(t.slice(0, 80))}</text>`; });
      }
    };
    const xf = kid(kid(top, 'grpSpPr'), 'xfrm'), co = kid(xf, 'chOff'), ce = kid(xf, 'chExt'), kx = w / (n(ce, 'cx') || w * 9525), ky = h / (n(ce, 'cy') || h * 9525);
    await draw(top, (a, b) => [(a - n(co, 'x')) * kx, (b - n(co, 'y')) * ky], kx, ky);
    if (!out) return undefined;
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" font-family="Calibri,Arial,sans-serif">${out}</svg>`;
    return 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg);
  };
  const keptHtml = async (node: Element, label: string, img?: string): Promise<string> => {
    const size = sizeOf(node), o: KeptNode = { keep: await captureAnchor(zip, node, docRels, label, { x: 0, y: 0, ...size }), label, ...size, ...(img ? { img } : {}) };
    return `<span data-object="${json(o)}"></span>`;
  };
  /** Rysunek inny niż zwykły obraz: `node` to całość do zachowania, `drawing` – jego w:drawing. */
  const drawingHtml = async (node: Element, drawing: Element): Promise<string> => {
    const shape = readShape(drawing, theme); if (shape) { await addShape(shape); return ''; }
    const uri = drawing.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main', 'graphicData')[0]?.getAttribute('uri') ?? '', size = sizeOf(drawing);
    if (/drawingml\/2006\/chart$/.test(uri)) {
      const rid = drawing.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/chart', 'chart')[0]?.getAttributeNS(R, 'id'), part = docRels.find((x) => x.id === rid && !x.external), raw = part && await read(part.target);
      let ch: ChartNode['ch'] | null = null; try { ch = raw ? parseChartXml(parse(raw)) : null; } catch { /* zostaje oryginał */ }
      if (ch) return `<span data-chart="${json({ ch, ...size, keep: await captureAnchor(zip, node, docRels, 'Wykres', { x: 0, y: 0, ...size }), key: JSON.stringify(ch) } satisfies ChartNode)}"></span>`;
    }
    const label = /chart/i.test(uri) ? 'Wykres' : /diagram$/.test(uri) ? 'Schemat SmartArt' : /Group$/i.test(uri) ? 'Grupa kształtów' : /Canvas$/i.test(uri) ? 'Kanwa z rysunkiem' : /ink/i.test(uri) ? 'Rysunek odręczny' : 'Obiekt z Worda';
    return keptHtml(node, label, await groupPreview(drawing, size.w, size.h));
  };
  /** Pole formularza ze starszego Worda -> formant z tą samą listą. */
  const formHtml = (ff: Element, instr: string, result: string): string => {
    const name = wattr(kid(ff, 'name'), 'val') ?? '', list = kid(ff, 'ddList'), box = kid(ff, 'checkBox');
    if (/DROPDOWN/i.test(instr) && list) {
      const items = kids(list, 'listEntry').map((e) => wattr(e, 'val') ?? '').filter(Boolean), at = Number(wattr(kid(list, 'result'), 'val') ?? wattr(kid(list, 'default'), 'val') ?? 0);
      return sdtHtml(newControl('dropdown', name, items), esc(items[at] ?? items[0] ?? '\u2002\u2002\u2002'));
    }
    if (/CHECKBOX/i.test(instr) && box) { const on = onOff(kid(box, 'checked')) ?? onOff(kid(box, 'default')) ?? false; return sdtHtml(newControl('checkbox', name).replace('w14:checked w14:val="0"', `w14:checked w14:val="${on ? 1 : 0}"`), on ? '☒' : '☐'); }
    return sdtHtml(newControl('text', name), esc(result) || '\u2002\u2002\u2002');
  };
  const isForm = (f: { instr: string; ff?: Element }) => !!f.ff && /^\s*FORM(TEXT|CHECKBOX|DROPDOWN)\b/i.test(f.instr);

  // zakładki i pola mogą zaczynać się w jednym akapicie, a kończyć w innym
  const openBm = new Map<string, string>();
  const openComments = new Set<string>();
  const commentOpen = (id: string) => {
    const cm=comments.get(id)!;
    return `<span data-comment-id="c${esc(id)}" data-comment="${esc(cm.text)}" data-author="${esc(cm.author)}" data-date="${esc(cm.date)}">`;
  };
  const openFields: { ff?: Element; instr: string; result: string; separated: boolean; format?:RunProps }[] = [];
  const bookmark = (c: Element) => {
    const id = wattr(c, 'id') ?? '';
    if (c.localName === 'bookmarkEnd') openBm.delete(id);
    else { const name = wattr(c, 'name'); if (name && name !== '_GoBack') openBm.set(id, name); }
  };
  const inBookmarks = (html: string) => (html ? [...openBm.values()].reduce((h, name) => `<span data-bm="${esc(name)}">${h}</span>`, html) : '');
  /** SEQ i REF zamieniamy na nasze pola; inne pola zostają zwykłym tekstem (wynik). */
  const fieldCode = /^\s*(SEQ|REF|MERGEFIELD)\s+(?:"((?:[^"\\]|\\.)+)"|([^\s"\\]+))/i;
  const ownField = (instr: string) => {
    const m=fieldCode.exec(instr);
    if(!m)return false;
    // REF can display a relative position, footnote or list number rather
    // than bookmark text. Keep its Word-calculated result for those switches.
    const kind=m[1].toUpperCase(), switches=instr.slice(m[0].length);
    if(kind==='REF')return !/\\(?:p|n|r|w|f|t)(?=\s|$)/i.test(switches);
    if(kind==='SEQ'){
      if(/\\(?:c|r|s|h|#)(?=\s|$)/i.test(switches))return false;
      for(const f of switches.matchAll(/\\\*\s+(\w+)/g))if(!/^(?:ARABIC|MERGEFORMAT|CHARFORMAT)$/i.test(f[1]))return false;
    }
    return true;
  };
  const fieldHtml = (instr: string, result: string): string => {
    const m = fieldCode.exec(instr)!;
    const arg = m[2] !== undefined ? m[2].replace(/\\(["\\])/g,'$1') : m[3];
    if (m[1].toUpperCase() === 'MERGEFIELD') return `<span data-merge="${esc(arg)}">«${esc(arg)}»</span>`;
    return m[1].toUpperCase() === 'SEQ'
      ? `<span data-seq="${esc(arg)}">${parseInt(result, 10) || 1}</span>`
      : `<span data-xref="${esc(arg)}">${esc(result)}</span>`;
  };

  /** Some Word documents use a field instruction instead of w:hyperlink.
   * Keep the cached, formatted field result as a link without executing the
   * field or following its destination. Unsupported schemes stay plain text. */
  const hyperlinkField=(instr:string):string|null=>{
    const prefix=/^\s*HYPERLINK(?=\s|$)/i.exec(instr);
    if(!prefix)return null;
    const tokens=Array.from(instr.slice(prefix[0].length).matchAll(/"((?:[^"\\]|\\.)*)"|([^\s"]+)/g),
      m=>({value:m[1]!==undefined?m[1].replace(/\\(["\\])/g,'$1'):m[2],quoted:m[1]!==undefined}));
    let target='',anchor='';
    for(let i=0;i<tokens.length;i++){
      const {value,quoted}=tokens[i];
      if(!quoted&&/^\\[a-z]$/i.test(value)){
        const key=value.toLowerCase();
        if(key==='\\l')anchor=tokens[++i]?.value??'';
        else if(key==='\\o'||key==='\\t')i++;
      }else if(!target)target=value;
    }
    const clean=(v:string)=>!/[\x00-\x1f\x7f]/.test(v);
    if(!clean(target)||!clean(anchor))return null;
    target=target.trim();
    if(!target)return anchor?'#'+anchor:null;
    const scheme=/^([a-z][a-z0-9+.-]*):/i.exec(target);
    if((scheme&&!/^(https?|mailto|tel|ftp)$/i.test(scheme[1]))||target.includes('\\')||target.startsWith('//'))return null;
    return target+(anchor&&!target.includes('#')?'#'+encodeURIComponent(anchor):'');
  };

  // ---------- konwersja
  const parHtml = async (p: Element, base: RunProps, headLevel: number): Promise<string> => {
    return inlineChildren(p, base, headLevel, null);
  };

  // A single Word run can contain field boundaries, instructions and visible text.
  function* inlineParts(parent: Element) {
    for (const child of kids(parent)) {
      const word = child.namespaceURI === W;
      const math = child.namespaceURI === 'http://schemas.openxmlformats.org/officeDocument/2006/math' && ['oMath','oMathPara'].includes(child.localName);
      const alternate = child.namespaceURI === 'http://schemas.openxmlformats.org/markup-compatibility/2006' && child.localName === 'AlternateContent';
      if (!word && !math && !alternate) continue;
      if (child.localName !== 'r' || !(kid(child, 'fldChar') || kid(child, 'instrText'))) {
        yield child;
        continue;
      }
      const props = kid(child, 'rPr');
      for (const part of kids(child)) {
        if (part === props) continue;
        const run = child.cloneNode(false) as Element;
        if (props && !['fldChar', 'instrText'].includes(part.localName)) run.appendChild(props.cloneNode(true));
        run.appendChild(part.cloneNode(true));
        yield run;
      }
    }
  }

  async function inlineChildren(parent: Element, base: RunProps, headLevel: number, link: string | null): Promise<string> {
    let out = '';
    const rendered: string[] = [];
    const closeRendered = (keep=0) => { out += '</span>'.repeat(rendered.length-keep); rendered.length=keep; };
    const content = (html: string) => {
      if (!html) return;
      const wanted=[...openComments];
      let common=0;
      while (common<rendered.length && common<wanted.length && rendered[common]===wanted[common]) common++;
      closeRendered(common);
      for (const id of wanted.slice(common)) { out += commentOpen(id); rendered.push(id); }
      out += inBookmarks(html);
    };
    // Recursive inline containers can have their own range boundaries. Close
    // our HTML wrappers before entering them; the shared IDs remain active.
    const nested=async (el:Element, href=link)=>{closeRendered();return inlineChildren(el,base,headLevel,href);};
    for (const c of inlineParts(parent)) {
      switch (c.localName) {
        case 'commentRangeStart': {
          const id = wattr(c, 'id') ?? '';
          if (comments.get(id)?.text) openComments.add(id);
          break;
        }
        case 'commentRangeEnd': { openComments.delete(wattr(c, 'id') ?? ''); break; }
        case 'r': {
          const fc = wattr(kid(c, 'fldChar'), 'fldCharType');
          const it = kid(c, 'instrText');
          if (fc === 'begin') { openFields.push({ instr: '', result: '', separated: false, ff: kid(kid(c, 'fldChar'), 'ffData') ?? undefined }); break; }
          const top = openFields[openFields.length - 1];
          if (it && top && !top.separated) { top.instr += it.textContent ?? ''; break; }
          if (fc === 'separate') { if (top) top.separated = true; break; }
          if (fc === 'end') {
            const f = openFields.pop();
            if (f && isForm(f)) { content(styledRunHtml(formHtml(f.ff!, f.instr, f.result), f.format ?? {})); break; }
            if (f && ownField(f.instr) && !openFields.some(parent => ownField(parent.instr))) content(styledRunHtml(fieldHtml(f.instr,f.result),f.format??{}));
            break;
          }
          const own = openFields.find((f) => isForm(f) || ownField(f.instr));
          if (own) {
            if(own.separated){
              const value=kids(c,'t').map(t=>t.textContent??'').join('');
              if(value){own.format??=effectiveRun(c,base,headLevel,link);own.result+=value;}
            }
            break;
          }
          const fieldLink=[...openFields].reverse().map(f=>f.separated?hyperlinkField(f.instr):null).find(Boolean);
          const rendered=await runToHtml(c,base,headLevel,fieldLink??link);
          content(fieldLink && !link && rendered ? `<a href="${esc(fieldLink)}">${rendered}</a>` : rendered);
          break;
        }
        case 'bookmarkStart': case 'bookmarkEnd': bookmark(c); break;
        case 'oMath': case 'oMathPara': {
          const maths = c.localName === 'oMath' ? [c] : Array.from(c.children).filter((m) => m.localName === 'oMath');
          for (const m of maths) content(`<span data-eq="${esc(ommlToLinear(m))}" class="eq"></span>`);
          break;
        }
        case 'hyperlink': {
          const rid = wattr(c, 'id', R);
          const rel = rid ? rels.get(rid) : undefined;
          const anchor = wattr(c, 'anchor');
          // A hyperlink may have both a relationship target and a separate
          // fragment. Word uses this representation for bookmarks in another file.
          const href = rel?.mode === 'External'
            ? rel.target + (anchor && !rel.target.includes('#') ? '#' + encodeURIComponent(anchor) : '')
            : anchor ? '#' + anchor : null;
          const inner = await nested(c, href);
          out += href ? `<a href="${esc(href)}">${inner}</a>` : inner;
          break;
        }
        case 'ins': case 'del': case 'moveFrom': case 'moveTo': {
          const moved = c.localName === 'moveFrom' || c.localName === 'moveTo';
          // Malformed moves without a revision ID cannot be individually
          // accepted/rejected. Retain the prior final-text recovery behavior.
          if (moved && !wattr(c, 'id')) {
            if (c.localName === 'moveTo') { closeRendered(); out += await inlineChildren(c, base, headLevel, link); }
            break;
          }
          const kind = c.localName === 'del' || c.localName === 'moveFrom' ? 'del' : 'ins';
          const attr = `data-id="${moved ? 'move' : 't'}${esc(wattr(c, 'id') ?? '')}" data-author="${esc(wattr(c, 'author') ?? '')}" data-date="${esc(wattr(c, 'date') ?? '')}"`;
          const inner = await nested(c);
          out += inner ? `<span data-${kind} ${attr}>${inner}</span>` : '';
          break;
        }
        case 'fldSimple': {
          const instr = wattr(c, 'instr') ?? '';
          if (ownField(instr)) {
            const result=Array.from(c.getElementsByTagNameNS(W,'t')).map(t=>t.textContent??'').join('');
            const first=Array.from(c.getElementsByTagNameNS(W,'r')).find(r=>kids(r,'t').some(t=>!!t.textContent));
            const format=first?effectiveRun(first,base,headLevel,link):{};
            content(styledRunHtml(fieldHtml(instr,result),format));break;
          }
          const href=hyperlinkField(instr);
          if(href&&!link){const inner=await nested(c,href); out+=inner?`<a href="${esc(href)}">${inner}</a>`:''; break;}
          closeRendered(); out += await inlineChildren(c, base, headLevel, link); break;
        }
        case 'AlternateContent': {
          const content = kid(c, 'Fallback') ?? kid(c, 'Choice');
          if (content) { closeRendered(); out += await inlineChildren(content, base, headLevel, link); }
          break;
        }
        case 'smartTag': case 'sdtContent': case 'customXml':
          closeRendered(); out += await inlineChildren(c, base, headLevel, link); break;
        case 'sdt': { const sc = kid(c, 'sdtContent'); if (sc) { closeRendered(); const pr = sdtPrOf(c), inner = await inlineChildren(sc, base, headLevel, link); out += pr && !inner.includes(PB) && !inner.includes('data-sdt=') ? sdtHtml(pr, inner || '\u2002\u2002\u2002') : inner; } break; }
        default: break; // proofErr, pPr itd. pomijamy
      }
    }
    closeRendered(); return out;
  }

  const textBoxText = (root:Element):string => Array.from(root.getElementsByTagNameNS(W,'txbxContent'))
    .filter(box=>{for(let a=box.parentElement;a&&a!==root;a=a.parentElement)if(a.namespaceURI===W&&a.localName==='txbxContent')return false; return true;})
    .map(box=>noteText(box)).filter(Boolean).map(text=>text.split('\n').map(esc).join('<br>')).join('<br>');

  function effectiveRun(r:Element,base:RunProps,headLevel:number,_link:string|null):RunProps {
    const direct = parseRPr(wordKid(r, 'rPr'));
    const rstyle = wattr(wordKid(wordKid(r, 'rPr'), 'rStyle'), 'val') ?? undefined;
    let override: RunProps = {};
    for (const s of chain(rstyle).reverse()) override = { ...override, ...s.rpr };
    override = { ...override, ...direct };
    const props: RunProps = { ...base, ...override };
    // Wygląd nagłówka różny od naszego domyślnego zostaje w `base` (zob. paraInfo).
    if (props.size === '11pt' && !headLevel) delete props.size;
    if (props.font === 'Calibri' && !(headLevel && override.font !== undefined)) delete props.font;
    if (_link) {
      // Paker's link styling supplies the ordinary hyperlink color, but a
      // manually recolored hyperlink should retain that explicit run color.
      if (direct.color === undefined) delete props.color;
      if(!props.underlineColor&&(!props.underlineKind||props.underlineKind==='single'))delete props.u;
    }
    return props;
  }

  async function runToHtml(r:Element,base:RunProps,headLevel:number,_link:string|null):Promise<string> {
    const props=effectiveRun(r,base,headLevel,_link);
    let out = '';
    let buf = '';
    const flush = () => { if (buf) { out += runHtml(buf, props); buf = ''; } };
    const flat: Element[] = [];
    for (const c of kids(r)) {
      if (c.localName === 'AlternateContent') {
        const choice = kid(c, 'Fallback') ?? kid(c, 'Choice'), drawn = kid(kid(c, 'Choice'), 'drawing');
        // Nowszy zapis (Choice) ma pełny kształt; Fallback to tylko jego uproszczona kopia.
        if (drawn) flat.push(drawn.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/picture', 'pic').length && !readShape(drawn, theme) && /picture$/.test(drawn.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main', 'graphicData')[0]?.getAttribute('uri') ?? '') ? drawn : c);
        else if (choice) flat.push(...kids(choice));
      } else flat.push(c);
    }
    for (const c of flat) {
      if (c.localName === 'AlternateContent') { flush(); out += await drawingHtml(c, kid(kid(c, 'Choice'), 'drawing')!); continue; }
      if (c.namespaceURI !== W) continue;
      switch (c.localName) {
        case 't': case 'delText': buf += c.textContent ?? ''; break;
        case 'ptab': case 'tab': buf += '\t'; break;
        case 'noBreakHyphen': buf += '‑'; break;
        case 'softHyphen': buf += '\u00ad'; break;
        case 'sym': {
          const symbol=symbolText(c);
          if(symbol){
            flush(); out+=runHtml(symbol,{...props,font:wattr(c,'font')??props.font});
          }
          break;
        }
        case 'endnoteReference': { flush(); out += `<sup data-footnote="${esc(endnotes.get(wattr(c, 'id') ?? '') ?? '')}" data-kind="end"></sup>`; break; }
        case 'footnoteReference': { flush(); out += `<sup data-footnote="${esc(footnotes.get(wattr(c, 'id') ?? '') ?? '')}"></sup>`; break; }
        case 'cr': case 'br': {
          const t = wattr(c, 'type');
          if (t === 'page') { flush(); out += PB; break; }
          // A native column break is not yet a separate editor node.
          // Keep the visible separation instead of joining adjacent text.
          flush(); out += '<br>'; break;
        }
        case 'object': {
          flush(); const rid = Array.from(c.getElementsByTagNameNS('urn:schemas-microsoft-com:vml', 'imagedata'))[0]?.getAttributeNS(R, 'id'), img = rid ? await imageFor(rid) : null;
          const css = /width:([\d.]+)pt;height:([\d.]+)pt/.exec(c.getElementsByTagNameNS('urn:schemas-microsoft-com:vml', 'shape')[0]?.getAttribute('style') ?? ''), html = await keptHtml(c, 'Osadzony obiekt', img ?? undefined);
          out += css ? html.replace(/&quot;w&quot;:\d+,&quot;h&quot;:\d+/g, `&quot;w&quot;:${Math.round(Number(css[1]) * 96 / 72)},&quot;h&quot;:${Math.round(Number(css[2]) * 96 / 72)}`) : html; break;
        }
        case 'pict': {
          flush();
          const vml = readVml(c); if (vml) { await addShape(vml); break; }
          if (!c.getElementsByTagNameNS('urn:schemas-microsoft-com:vml', 'imagedata').length && !c.getElementsByTagNameNS(W, 'txbxContent').length && c.getElementsByTagNameNS('urn:schemas-microsoft-com:vml', '*').length) { out += await keptHtml(c, 'Rysunek z Worda'); break; }
          const VML='urn:schemas-microsoft-com:vml', OFFICE='urn:schemas-microsoft-com:office:office';
          const px=(value:string|null|undefined):number|null=>{
            const m=/^([+]?(?:\d+(?:\.\d+)?|\.\d+))(px|pt|in|cm|mm|pc)?$/i.exec(value?.trim()??'');
            if(!m)return null;
            const scales:Record<string,number>={px:1,pt:96/72,in:96,cm:96/2.54,mm:96/25.4,pc:16};
            const n=Number(m[1])*scales[(m[2]??'px').toLowerCase()];return Number.isFinite(n)&&n>0?Math.max(1,Math.round(n)):null;
          };
          for(const data of Array.from(c.getElementsByTagNameNS(VML,'imagedata'))){
            const rid=wattr(data,'id',R)??data.getAttributeNS(OFFICE,'relid');
            const src=rid?await imageFor(rid):null;if(!src)continue;
            const shape=data.parentElement;
            const style=new Map<string,string>((shape?.getAttribute('style')??'').split(';').map((d):[string,string]=>{const i=d.indexOf(':');return i>=0?[d.slice(0,i).trim().toLowerCase(),d.slice(i+1).trim()]:['',''];}));
            const w=px(style.get('width')),h=px(style.get('height'));
            const title=data.getAttributeNS(OFFICE,'title')||shape?.getAttribute('title')||'';
            const alt=shape?.getAttribute('alt')||title;
            out+=`<img src="${src}" alt="${esc(alt)}"${title?` title="${esc(title)}"`:''}${w?` width="${w}"`:''}${h?` height="${h}"`:''}>`;
          }
          out+=textBoxText(c);
          break;
        }
        case 'drawing': {
          flush();
          if (!/picture$/.test(c.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main', 'graphicData')[0]?.getAttribute('uri') ?? 'picture') && !c.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/picture', 'pic').length || readShape(c, theme) || /Group$|Canvas$/.test(c.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main', 'graphicData')[0]?.getAttribute('uri') ?? '')) { out += await drawingHtml(c, c); break; }
          const blip = c.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main', 'blip')[0];
          const rid = blip ? wattr(blip, 'embed', R) : null;
          const svg=blip?.getElementsByTagNameNS('http://schemas.microsoft.com/office/drawing/2016/SVG/main','svgBlip')[0];
          const svgRid=svg?wattr(svg,'embed',R):null;
          const vector=svgRid?await imageFor(svgRid):null;
          const raster=rid?await imageFor(rid):null;
          const src=vector?.startsWith('data:image/svg+xml;')?vector:raster;
          const fallback=src===vector&&raster&&/^data:image\/(png|jpeg|gif|bmp);base64,/.test(raster)?raster:null;
          if (src) {
            const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
            const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
            const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
            const ext = c.getElementsByTagNameNS(WP, 'extent')[0];
            const pic = c.getElementsByTagNameNS(PIC,'pic')[0];
            const spPr=pic?.getElementsByTagNameNS(PIC,'spPr')[0];
            const xfrm=spPr?.getElementsByTagNameNS(A,'xfrm')[0];
            const shapeExtent=xfrm?.getElementsByTagNameNS(A,'ext')[0];
            const dimension=(e:Element|undefined,name:string)=>{
              const raw=e?.getAttribute(name)??'';
              const n=Number(raw);
              return /^\d+$/.test(raw)&&Number.isSafeInteger(n)&&n>0?n:0;
            };
            // The drawing container takes priority. Some producers omit it
            // but still include the picture's native DrawingML shape extent.
            const cx=dimension(ext,'cx')||dimension(shapeExtent,'cx');
            const cy=dimension(ext,'cy')||dimension(shapeExtent,'cy');
            const dp = c.getElementsByTagNameNS(WP, 'docPr')[0];
            const picProps=pic?.getElementsByTagNameNS(PIC,'cNvPr')[0];
            const title = dp?.getAttribute('title') || picProps?.getAttribute('title') || '';
            const alt = dp?.getAttribute('descr') || picProps?.getAttribute('descr') || title;
            const wh = (cx > 0 ? ` width="${Math.max(1, Math.round(cx / 9525))}"` : "") + (cy > 0 ? ` height="${Math.max(1, Math.round(cy / 9525))}"` : "");
            const anc = c.getElementsByTagNameNS(WP, 'anchor')[0];
            let wrapA = '';
            if (anc && /^(wrapSquare|wrapTight|wrapThrough)$/.test(Array.from(anc.children).map((x) => x.localName).find((n) => n.startsWith('wrap')) ?? '')) {
              const ph = anc.getElementsByTagNameNS(WP, 'positionH')[0];
              const al = ph?.getElementsByTagNameNS(WP, 'align')[0]?.textContent;
              const off = parseInt(ph?.getElementsByTagNameNS(WP, 'posOffset')[0]?.textContent ?? '0', 10);
              wrapA = al === 'right' || (al !== 'left' && off > 2000000) ? 'right' : 'left';
            }
            out += `<img src="${src}" alt="${esc(alt)}"${title ? ` title="${esc(title)}"` : ""}${wh}${wrapA ? ` data-wrap="${wrapA}"` : ''}${fallback?` data-svg-fallback="${fallback}"`:''}>`;
          }
          out+=textBoxText(c);
          break;
        }
        default: break;
      }
    }
    flush();
    return out;
  }

  function paraInfo(p: Element, openLevels: number[]) {
    const pPr = kid(p, 'pPr');
    const sid = wattr(kid(pPr, 'pStyle'), 'val') ?? undefined;
    const ch = chain(sid ?? defaultStyle);
    let jc = wattr(kid(pPr, 'jc'), 'val');
    let bidi=onOff(wordKid(pPr,'bidi'));
    let numId = wattr(kid(kid(pPr, 'numPr'), 'numId'), 'val');
    let ilvl = wattr(kid(kid(pPr, 'numPr'), 'ilvl'), 'val');
    let outline: number | undefined = kid(pPr, 'outlineLvl') ? parseInt(wattr(kid(pPr, 'outlineLvl'), 'val') ?? '9', 10) : undefined;
    for (const s of ch) {
      if (jc == null && s.jc) jc = s.jc;
      if(bidi===undefined && s.bidi!==undefined) bidi=s.bidi;
      if (numId == null && s.numId) numId = s.numId;
      if (ilvl == null && s.ilvl) ilvl = s.ilvl;
      if (outline == null && s.outline != null) outline = s.outline;
    }
    let heading = 0;
    let pstyle: 'title' | 'subtitle' | null = null;
    for (const s of ch) {
      const m = /^heading\s*([1-9])$/i.exec(s.name) ?? /^Heading([1-9])$/.exec(s.id);
      if (m) { heading = parseInt(m[1], 10); break; }
      if (/^title$/i.test(s.name)) { pstyle = 'title'; break; }
      if (/^subtitle$/i.test(s.name)) { pstyle = 'subtitle'; break; }
    }
    if (!heading && !pstyle && outline != null && outline >= 0 && outline <= 5) heading = outline + 1;
    const continued = /^ListContinue([1-9]?)$/i.exec(sid ?? '') ??
      /^List Continue(?: ([1-9]))?$/i.exec(ch[0]?.name ?? '');
    const continuation = continued && !heading && !pstyle && (!numId || numId === '0') &&
      openLevels.includes(Number(continued[1] || 1) - 1) ? Number(continued[1] || 1) - 1 : null;
    const isList = continuation !== null || !!numId && numId !== '0' && !heading;
    const rtl=bidi??defaultBidi;
    const direct = physicalPara(rawPara(pPr),rtl);
    // wcięcie elementu listy opisuje sama lista (zob. ListLook)
    const layers = [paraBase, ...(inCell ? [inCell.ppr] : []), ...(sid ? [...ch] : chain(defaultStyle)).reverse().map((s) => s.ppr)].map((p) => physicalPara(p,rtl));
    const inherited: RawPara = Object.assign({}, ...layers);
    let raw: RawPara = { ...inherited, ...direct };
    const tabs = mergeTabs([...layers, direct].map((l) => l.tabs));
    // Numeracja nadana w stylu ustępuje wcięciom stylu, a nadana wprost – ma przed nimi pierwszeństwo.
    const ownNum = !!wattr(kid(kid(pPr, 'numPr'), 'numId'), 'val');
    const fromStyle = ownNum ? {} : Object.assign({}, ...[...ch].reverse().map((s) => physicalPara(s.ppr,rtl))) as RawPara;
    const numInd = { left: direct.left ?? fromStyle.left, first: direct.first ?? fromStyle.first };
    if (isList) raw = { ...raw, left: undefined, right: undefined, first: undefined };
    const quoteStyle = ch.some((s) => /^(quote|quotations|block text|block quotation|intense quote)$/i.test(s.name));
    const kind: ParaKind = heading ? (`h${Math.min(heading, 6)}` as ParaKind) : pstyle ?? 'p';
    const def = paraDefaults(kind);
    if (quoteStyle) def.indentLeft = 1.27;
    if (isList) def.spaceAfter = 2; else if (inCell && kind === 'p') def.spaceAfter = 0;
    const full = !isList || hasDefaults, values = paraFmtOf(raw, full);
    if (isList) values.indentLeft = values.indentRight = values.indentFirst = null;
    let fmt = flowData(raw) + paraData(diffPara(values, def))+(tabs.length ? ` data-tabs="${tabsData(tabs)}"` : '')+
      (rtl?' dir="rtl"':bidi===false?' dir="ltr"':'')+(raw.pbg?' data-p-bg="'+raw.pbg+'"':'');
    // Naszą własną kreskę cytatu rysuje edytor; inne obramowania stylu przenosimy.
    const border=quoteStyle&&/AAAAAA/.test(raw.pbd??'')?direct.pbd:raw.pbd,frame=readFrame(wordKid(pPr,'framePr'));
    if(border)fmt+=` data-pbd="${esc(border)}"`;
    if(frame)fmt+=` data-frame="${esc(frame)}"`;
    const own = sid ? ch[0] : undefined;
    if (continuation === null && own && !heading && !pstyle && !quoteStyle && own.name && !/^(normal|default paragraph font|list paragraph|body text|standardowy|akapit z listą|paker table heading)$/i.test(own.name)) fmt += ` data-sname="${esc(own.name)}"`;
    let base: RunProps = { ...defaults, ...(inCell?.rpr ?? {}) };
    for (const s of [...ch].reverse()) base = { ...base, ...s.rpr };
    if (heading || pstyle) {
      const look: RunProps = Object.assign({}, ...[...ch].reverse().map((s) => s.rpr));
      const usual = pstyle === 'title' ? '26pt' : pstyle === 'subtitle' ? '14pt' : HEAD_SIZES[Math.min(heading, 6) - 1];
      if (!look.size || look.size === usual) delete base.size;
      if (pstyle !== 'subtitle') { const own = Array.from(p.getElementsByTagNameNS(W, 'r')).filter((r) => wordKid(r, 't')).map((r) => onOff(wordKid(wordKid(r, 'rPr'), 'b')));
        if (look.b === true ? own.length > 0 && own.every((b) => b === false) : ch.some((s) => s.hasRun)) fmt += ' data-nb="1"'; delete base.b; }
    }
    if (inHead && !heading && !pstyle) {
      // Wiersz nagłówka jest w edytorze pogrubiony; akapit bez pogrubienia w pliku dostaje znacznik.
      const own = Array.from(p.getElementsByTagNameNS(W, 'r')).filter((r) => wordKid(r, 't')).map((r) => onOff(wordKid(wordKid(r, 'rPr'), 'b')));
      if (own.length && (base.b === true ? own.every((b) => b === false) : !own.every((b) => b === true))) fmt += ' data-nb="1"';
      delete base.b;
    }
    jc ??= defaultJc;
    // The editor stores physical alignment. Map the source's logical
    // start/end using inherited w:bidi rather than assuming LTR.
    const align=jc==='start'?(rtl?'right':'left'):jc==='end'?(rtl?'left':'right'):
      jc==='center'?'center':jc==='right'?'right':jc==='left'?'left':
      jc==='both'||jc==='distribute'?'justify':rtl?'right':null;
    return {
      continuation, breakBefore:raw.breakBefore, heading: Math.min(heading, 6), pstyle, align, base, quote: quoteStyle, fmt, numInd,
      numId: numId && numId !== '0' ? numId : null, ilvl: parseInt(ilvl ?? '0', 10) || 0,
    };
  }

  const alignAttr = (a: string | null) => (a ? ` style="text-align:${a}"` : '');

  // strona tytułowa: pierwsza sekcja ma jedną kolumnę, dalsze kilka
  const colsOf=(s:Element)=>{
    const col=kid(s,'cols');
    const raw=wattr(col,'num'),n=Number(raw);
    return Math.max(1,Math.min(3,raw!=null&&Number.isInteger(n)&&n>0?n:col?kids(col,'col').length||1:1));
  };
  // Section properties inside revision history or extension elements are not
  // live sections. Use the same body-level paragraphs as the section renderer.
  const allSects: Element[] = [];
  for (const el of Array.from(body.children)) {
    if (el.namespaceURI !== W) continue;
    if (el.localName === 'sectPr') allSects.push(el);
    else if (el.localName === 'p') {
      const props = Array.from(el.children).find(c => c.namespaceURI === W && c.localName === 'pPr');
      const sect = props && Array.from(props.children).find(c => c.namespaceURI === W && c.localName === 'sectPr');
      if (sect) allSects.push(sect);
    }
  }
  const lastSect = allSects[allSects.length - 1];
  const sizeBefore = (e: Element) => allSects.slice(0, allSects.indexOf(e) + 1).reverse().map((s) => kid(s, 'pgSz')).find((sz) => sz && wattr(sz, 'w') && wattr(sz, 'h'));
  const orient = (e: Element | undefined) => {
    const sz = e ? (kid(e, 'pgSz') ?? sizeBefore(e)) : null;
    return wattr(sz, 'orient') === 'landscape' || Number(wattr(sz, 'w')) > Number(wattr(sz, 'h'));
  };
  // układ strony bierzemy z ostatniej sekcji, chyba że ma inną orientację niż pierwsza (np. pojedyncza strona pozioma na końcu) – wtedy z pierwszej
  const baseSect = lastSect && orient(lastSect) !== orient(allSects[0]) ? allSects[0]! : lastSect;
  const titleSect = allSects.length >= 2 && colsOf(allSects[0]!) === 1 && colsOf(lastSect!) > 1 && orient(allSects[0]) === orient(lastSect) &&
    allSects[0]!.parentElement?.localName === 'pPr' && wattr(kid(allSects[1]!, 'type'), 'val') !== 'continuous' ? allSects[0]! : null;
  const columnGap=(s:Element):number|undefined=>{
    const col=kid(s,'cols');
    const explicit=wattr(col,'space');
    const first=col&&kids(col,'col').slice(0,-1).map(c=>wattr(c,'space')).find(v=>v!=null&&/^\d+$/.test(v));
    const unequal=wattr(col,'equalWidth')==='0'||wattr(col,'equalWidth')==='false';
    const value=(unequal?first??explicit:explicit??first);
    return value!=null&&/^\d+$/.test(value)&&Number.isFinite(Number(value))?twipToCm(Number(value)):undefined;
  };
  /** Kartka i marginesy sekcji w centymetrach; brakujące wartości przechodzą z poprzednich sekcji. */
  const sectGeometry = (s: Element) => {
    const d = defaultPage(), sz = kid(s, 'pgSz') ?? sizeBefore(s) ?? null;
    const mar = allSects.slice(0, allSects.indexOf(s) + 1).reverse().map((x) => kid(x, 'pgMar')).find(Boolean) ?? null;
    const n = (e: Element | null, a: string) => { const v = parseInt(wattr(e, a) ?? '', 10); return Number.isFinite(v) ? Math.abs(twipToCm(v)) : undefined; };
    const edge = (a: 'top' | 'right' | 'bottom' | 'left', def: number) => (n(mar, a) ?? def) + (a === 'left' ? n(mar, 'gutter') ?? 0 : 0);
    return { w: n(sz, 'w') || d.w, h: n(sz, 'h') || d.h, landscape: orient(s), mt: edge('top', d.mt), mr: edge('right', d.mr), mb: edge('bottom', d.mb), ml: edge('left', d.ml) };
  };
  const gapOf = (s: Element) => Math.round((columnGap(s)??1.25)*1000)/1000;
  const lineOf = (s: Element) => colsOf(s) > 1 && !/^(0|false|off)$/.test(wattr(kid(s, 'cols'), 'sep') ?? '0');
  const marker = (s: Element) => `\u0001${allSects.indexOf(s)}\u0001`;

  /** Sekcje o innej liczbie kolumn niż reszta dokumentu stają się węzłami „columns”, a o innej orientacji – fragmentami „pageSection”. */
  function wrapSections(h: string, page: PageSetup): string {
    if (!h.includes('\u0001')) return h;
    // podział strony między sekcjami stoi przed fragmentem z kolumnami, nie w nim
    const parts = h.split('\u0001'); // [html, marker, html, marker, ..., html]
    const paper = (e: Element) => { const g = sectGeometry(e); return [g.w, g.h].sort((a, b) => a - b); };
    const otherPaper = (e: Element) => !!baseSect && paper(e).some((v, k) => Math.abs(v - paper(baseSect)[k]!) > 0.5);
    const pageCols = baseSect ? colsOf(baseSect) : 1, pageLand = orient(baseSect), out: { tag: string; html: string }[] = [];
    for (let i = 0; i < parts.length; i += 2) {
      let seg = parts[i] ?? '', lead = '';
      const marked = i + 1 < parts.length, sect = marked ? allSects[Number(parts[i + 1])] : lastSect;
      const turned = !!sect && (orient(sect) !== pageLand || otherPaper(sect)), tag = turned ? sectionTag(sectionSetup(page, sectGeometry(sect!))) : '';
      const last = out[out.length - 1];
      if (i && seg.startsWith(SECT_BREAK)) { lead = SECT_BREAK; seg = seg.slice(SECT_BREAK.length); }
      if (!marked && seg === '<p></p>' && last?.html.endsWith('</div>') && !turned && !last.tag) continue; // pusty akapit dodany przy zapisie
      const cols = sect ? colsOf(sect) : 1, usual = turned ? 1 : pageCols;
      const other = sect && cols > 1 && baseSect && (Math.abs(gapOf(sect) - gapOf(baseSect)) > 0.002 || lineOf(sect) !== lineOf(baseSect));
      if (seg.trim() && (cols !== usual || other)) seg = `<div data-columns data-count="${Math.min(3, cols)}" data-gap="${sect ? gapOf(sect) : 1.25}"${sect && lineOf(sect) ? ' data-line="1"' : ''}>${seg}</div>`;
      if (last && last.tag === tag) last.html += lead + seg; else out.push({ tag, html: seg });
    }
    // Zmiana ułożenia sama zaczyna stronę; pusty akapit, który trzymał tylko ustawienia sekcji, nie zostaje na końcu kartki.
    return out.map((o, i) => {
      let html = o.html;
      if (i < out.length - 1) { const less = html.replace(/<p(?: data-(?:sb|sa|lh|space|line)[^>]*)?><\/p>$/, ''); if (less) html = less; }
      return o.tag ? `${o.tag}${html || '<p></p>'}</div>` : html;
    }).join('');
  }

  const codeParagraph = (p:Element):string|null => {
    const pPr=wordKid(p,'pPr');
    if(wattr(wordKid(pPr,'pStyle'),'val')!=='PakerCodeBlock')return null;
    let text='';
    for(const run of Array.from(p.children)){
      if(run===pPr)continue;
      if(run.namespaceURI!==W || run.localName!=='r')return null;
      for(const part of Array.from(run.children)){
        if(part.namespaceURI!==W)return null;
        switch(part.localName){
          case 'rPr': break;
          case 't': text+=part.textContent??''; break;
          case 'tab': case 'ptab': text+='\t'; break;
          case 'cr': text+='\n'; break;
          case 'br': if(![null,'textWrapping'].includes(wattr(part,'type')))return null; text+='\n'; break;
          default:return null;
        }
      }
    }
    return text;
  };

  /** Numer nagłówka („1.2. ”) wstawiamy jako tekst, bo nagłówki w edytorze nie są elementami listy. */
  function headingNumber(numId: string, L: number): string {
    const defs = concreteLevels.get(numId), level = defs?.get(L);
    if (!defs || !level || level.fmt === 'none' || level.fmt === 'bullet' || !/%[1-9]/.test(level.text ?? '')) return '';
    const key = 'h' + (numToAbstract.get(numId) ?? numId), levels = counters.get(key) ?? new Map<number, number>(); counters.set(key, levels);
    for (const deeper of levels.keys()) if (deeper > L) levels.delete(deeper);
    levels.set(L, (levels.get(L) ?? level.start) + 1);
    return esc(level.text!.replace(/%([1-9])/g, (_m, k) => { const i = Number(k) - 1, d = defs.get(i); return d ? numberText((levels.get(i) ?? d.start + 1) - 1, d.fmt) : ''; })) + (level.suffix === 'nothing' ? '' : ' ');
  }

  // Nasze pliki sprzed 0.65.76 nie zapisywały pogrubienia wiersza nagłówka, choć na ekranie było widoczne.
  const oldPaker = styles.has('PakerHyperlink') && !styles.has('PakerTableHeading');
  async function blocks(container: Element): Promise<string> {
    let out = '';
    const stack: { level: number; tag: string; numId: string; ls: string }[] = [];
    const closeTop = () => { const t = stack.pop()!; out += `</li></${t.tag}>`; };
    const closeAll = () => { while (stack.length) closeTop(); };

    let pendingSect: Element | null = null;
    for (const el of kids(container)) {
      if (el.namespaceURI !== W && !(el.namespaceURI === 'http://schemas.openxmlformats.org/markup-compatibility/2006' && el.localName === 'AlternateContent')) continue;
      const name = el.localName;
      if (pendingSect) {
        closeAll(); out += marker(pendingSect);
        const following = allSects[allSects.indexOf(pendingSect) + 1], type = wattr(kid(following ?? null, 'type'), 'val') ?? 'nextPage';
        if (following && /Page$/.test(type) && !titleSect) out += SECT_BREAK;
        pendingSect = null;
      }
      if (name === 'p') {
        const sect = container.localName === 'body' ? kid(kid(el, 'pPr'), 'sectPr') : null;
        if (sect && sect !== titleSect) pendingSect = sect;
        const info = paraInfo(el, stack.map(t => t.level));
        if(!sect && !info.numId && !info.breakBefore && !openBm.size && !openComments.size && !openFields.length){
          const code=codeParagraph(el);
          if(code!==null){closeAll();out+='<pre><code>'+esc(code)+'</code></pre>';continue;}
        }
        const outerBoxes = boxes; boxes = [];
        let inner = await parHtml(el, info.base, info.heading || (info.pstyle ? 1 : 0));
        const mine = boxes; boxes = outerBoxes;
        if (blockSdt && inner && !inner.includes(PB) && !inner.includes('data-sdt=')) inner = sdtHtml(blockSdt, inner);
        if (mine.length && !info.numId && info.continuation === null) {
          closeAll();
          for (const b of mine) out += info.align === 'center' || info.align === 'right' ? b.html.replace('&quot;wrap&quot;:&quot;none&quot;', `&quot;wrap&quot;:&quot;none&quot;,&quot;align&quot;:&quot;${info.align}&quot;`) : b.html;
          // Akapit, który tylko trzymał kształt w swoim wierszu, nie zostawia pustej linii.
          if (!inner && !sect && !info.breakBefore && mine.every((b) => b.own)) continue;
        }
        const ps = info.pstyle ? ` data-pstyle="${info.pstyle}"` : '';
        if (info.breakBefore && container.localName !== 'tc') {
          if (info.numId) { closeAll(); out += '<div data-page-break></div>'; }
          else if (!inner.startsWith(PB)) inner = PB + inner;
        }
        if (titleSect && titleSect.parentElement === kid(el, 'pPr')) {
          closeAll();
          if (inner) {
            const tag = info.heading ? 'h' + info.heading : 'p';
            out += `<${tag}${ps}${alignAttr(info.align)}${info.fmt}>${inner}</${tag}>`;
          }
          out += '<div data-page-break data-title></div>';
          continue;
        }
        // podział strony dzieli akapit; w listach i komórkach go pomijamy
        if (inner.includes(PB) && !info.numId && container.localName !== 'tc') {
          closeAll();
          inner.split(PB).forEach((part, i) => {
            if (i) out += '<div data-page-break></div>';
            if (!part) return;
            if (info.heading) out += `<h${info.heading}${alignAttr(info.align)}${info.fmt}>${part}</h${info.heading}>`;
            else if (info.quote) out += `<blockquote><p${alignAttr(info.align)}${info.fmt}>${part}</p></blockquote>`;
            else out += `<p${ps}${alignAttr(info.align)}${info.fmt}>${part}</p>`;
          });
          continue;
        }
        inner = inner.split(PB).join('');
        if (info.heading && info.numId && inner) inner = headingNumber(info.numId, info.ilvl) + inner;
        const pPr=wordKid(el,'pPr'), borders=wordKid(pPr,'pBdr'), bottom=wordKid(borders,'bottom');
        const borderType=wattr(bottom,'val');
        // A textless paragraph containing just a visible bottom rule is a
        // native Word representation of a horizontal rule. Do not turn a
        // bordered paragraph with text, multiple edges or list/section
        // semantics into a non-text atom.
        if(!inner && !sect && !info.numId && info.continuation===null && !info.heading && !info.pstyle && !info.quote &&
            !info.breakBefore && bottom && borderType && !['none','nil'].includes(borderType) &&
            Array.from(borders!.children).filter(c=>c.namespaceURI===W).every(c=>c.localName==='bottom') &&
            Array.from(el.children).every(c=>c===pPr || (c.namespaceURI===W && c.localName==='r' &&
              Array.from(c.children).every(n=>n.namespaceURI===W && (n.localName==='rPr' || (n.localName==='t'&&!n.textContent)))))){
          closeAll(); out += '<hr>'; continue;
        }
        if (info.continuation !== null) {
          while (stack[stack.length - 1].level > info.continuation) closeTop();
          out += '<p' + alignAttr(info.align) + info.fmt + '>' + inner + '</p>' + mine.map((b) => b.html).join('');
          continue;
        }
        const L = info.ilvl;
        const level = info.numId ? concreteLevels.get(info.numId)?.get(L) : undefined;
        if (info.numId && !info.heading && level?.fmt !== 'none') {
          const tag = !level || level.fmt === 'bullet' ? 'ul' : 'ol';
          while (stack.length && stack[stack.length - 1].level > L) closeTop();
          const top = stack[stack.length - 1];
          // Writer can emit a one-item restart followed by the unmodified base instance.
          if (top?.level === L && top.numId !== info.numId && top.tag === tag &&
              overrideStarts.get(top.numId)?.has(L) && !overrideStarts.get(info.numId)?.has(L) &&
              numToAbstract.get(top.numId) === numToAbstract.get(info.numId) &&
              concreteLevels.get(top.numId)?.get(L)?.fmt === level?.fmt) {
            counters.set(info.numId,new Map(counters.get(top.numId)));
            top.numId = info.numId;
          }
          const levels = counters.get(info.numId) ?? new Map<number,number>();
          counters.set(info.numId,levels);
          for (const deeper of levels.keys()) if (deeper > L) levels.delete(deeper);
          const number = levels.get(L) ?? level?.start ?? 1;
          levels.set(L,number + 1);
          if (top && top.level === L && (top.numId !== info.numId || top.tag !== tag)) closeTop();
          const top2 = stack[stack.length - 1];
          if (!top2 || top2.level < L) {
            const style = tag === 'ol' && L === 0 ? listLs(info.numId) : '';
            const left = info.numInd.left ?? level?.left, first = info.numInd.first ?? level?.first;
            const text = tag === 'ul' ? bulletText(level?.text ?? '', level?.font ?? null) : level?.text ?? '';
            const look: ListLook = { text: tag === 'ul' || /%[1-9]/.test(text) ? text : `%${L + 1}.`, left: left === undefined ? defaultLeft(L) : twipToCm(left), hang: left === undefined && first === undefined ? 0.635 : Math.max(0, -twipToCm(first ?? 0)), ...(level?.bold ? { bold: true } : {}) };
            const lf = level && (level.text || left !== undefined) && !isDefaultLook(look, L, tag === 'ol', /legal/.test(style) || stack.some((t) => t.ls === 'legal') ? 'legal' : null) ? lookAttr(look) : '';
            const type = level && listTypes.get(level.fmt);
            const start = tag === 'ol' && number !== 1 ? ' start="' + number + '"' : '';
            out += '<' + tag + style + (type && !style ? ' type="' + type + '"' : '') + lf + start + '>';
            stack.push({ level: L, tag, numId: info.numId, ls: /legal/.test(style) ? 'legal' : '' });
          } else {
            out += '</li>';
          }
          out += `<li><p${alignAttr(info.align)}${info.fmt}>${inner}</p>${mine.map((b) => b.html).join('')}`;
          continue;
        }
        closeAll();
        if (info.heading) out += `<h${info.heading}${alignAttr(info.align)}${info.fmt}>${inner}</h${info.heading}>`;
        else if (info.quote) out += `<blockquote><p${alignAttr(info.align)}${info.fmt}>${inner}</p></blockquote>`;
        else out += `<p${ps}${alignAttr(info.align)}${info.fmt}>${inner}</p>`;
      } else if (name === 'bookmarkStart' || name === 'bookmarkEnd') {
        bookmark(el);
      } else if (name === 'tbl') {
        closeAll();
        out += await tableHtml(el);
      } else if (name === 'AlternateContent') {
        closeAll();
        const content = kid(el, 'Fallback') ?? kid(el, 'Choice');
        if (content) out += await blocks(content);
      } else if (name === 'sdt') {
        closeAll();
        const sc = kid(el, 'sdtContent'), pr = sdtPrOf(el), only = sc ? kids(sc) : [];
        if (sc) { const before = blockSdt; blockSdt = pr && only.length === 1 && only[0].localName === 'p' ? pr : null; out += await blocks(sc); blockSdt = before; }
      } else if (name === 'sdtContent' || name === 'ins' || name === 'moveTo' || name === 'customXml') {
        closeAll();
        out += await blocks(el);
      }
    }
    closeAll();
    return out.replace(/<\/blockquote><blockquote>/g, '');
  }

  /** Szerokość tekstu (px) na stronie, której układ dostaje cały dokument. */
  function pageRoom(): number {
    const wide = (s: Element | undefined) => { const z = kid(s ?? null, 'pgSz'); return Number(wattr(z, 'w')) > Number(wattr(z, 'h')); };
    const s = wide(lastSect) !== wide(allSects[0]) ? allSects[0] : lastSect, size = kid(s ?? null, 'pgSz'), mar = kid(s ?? null, 'pgMar');
    const w = Number(wattr(size, 'w')); return w > 0 && mar ? (w - (Number(wattr(mar, 'left')) || 0) - (Number(wattr(mar, 'right')) || 0)) / 15 : 0;
  }

  async function tableHtml(tbl: Element): Promise<string> {
    interface Cell { el: Element | null; col: number; span: number; rowspan: number; header: boolean }
    const grid = kids(kid(tbl, 'tblGrid') ?? tbl, 'gridCol').map(el => Number(wattr(el, 'w')) / 15);
    const rows: Cell[][] = [];
    const rowProps:(Element|null)[]=[];
    const mergedWidths: {col:number;span:number;width:number}[] = [];
    let gridSize = grid.length;
    const validWidth = (w: number | undefined) => Number.isFinite(w) && w! > 0;
    // Fill only absent grid entries; never change explicit gridCol or tcW.
    const fillWidths = (start:number, span:number, total:number) => {
      let missing=0, remaining=total;
      for(let i=start;i<start+span;i++) {
        if(validWidth(grid[i])) remaining-=grid[i];
        else missing++;
      }
      if(!missing || !validWidth(remaining)) return;
      const each=remaining/missing;
      if(each<1 || !Number.isSafeInteger(Math.round(each))) return;
      while(grid.length<start+span) grid.push(0);
      for(let i=start;i<start+span;i++) if(!validWidth(grid[i])) grid[i]=each;
    };
    const structural = (parent: Element, target: string): Element[] => {
      const result: Element[] = [];
      for (const child of kids(parent)) {
        if (child.namespaceURI !== W) continue;
        if (child.localName === 'sdt' && target === 'tc') { const pr = sdtPrOf(child), cell = kid(kid(child, 'sdtContent'), 'tc'); if (pr && cell) cellSdt.set(cell, pr); }
        if (child.localName === target) result.push(child);
        else if (['sdt','sdtContent','customXml','ins','moveTo'].includes(child.localName))
          result.push(...structural(child,target));
      }
      return result;
    };
    const count = (el: Element | null, fallback: number) => {
      if (!el) return fallback;
      const raw = wattr(el,'val') ?? '';
      const n = Number(raw);
      if (!/^\d+$/.test(raw) || !Number.isSafeInteger(n) || n < (fallback === 0 ? 0 : 1) || n > 16384)
        throw new Error('Niepoprawny zakres komórki tabeli DOCX.');
      return n;
    };
    let open = new Map<number, Cell>();
    for (const tr of structural(tbl,'tr')) {
      const props = kid(tr,'trPr');
      if (kid(props,'del') || kid(props,'moveFrom')) continue;
      const header = onOff(kid(props, 'tblHeader')) === true;
      const row: Cell[] = [];
      const next = new Map<number, Cell>();
      let col = 0;
      const gap = (span: number) => {
        if (!span) return;
        if (span > 16384 - col) throw new Error('Zbyt wiele kolumn w tabeli DOCX.');
        row.push({el:null,col,span,rowspan:1,header});
        col += span;
      };
      gap(count(kid(props,'gridBefore'),0));
      for (const tc of structural(tr,'tc')) {
        const tcPr = kid(tc,'tcPr');
        if (kid(tcPr,'cellDel')) continue;
        const span = count(kid(tcPr,'gridSpan'),1);
        if (span > 16384 - col) throw new Error('Zbyt wiele kolumn w tabeli DOCX.');
        const width = kid(tcPr,'tcW');
        const twips = Number(wattr(width,'w'));
        if (wattr(width,'type') === 'dxa' && validWidth(twips)) {
          if(span===1) {
            if(!validWidth(grid[col])) {
              while(grid.length<=col) grid.push(0);
              grid[col]=twips/15;
            }
          } else mergedWidths.push({col,span,width:twips/15});
        }
        const vm = kid(tcPr,'vMerge');
        const start = open.get(col);
        if (vm && wattr(vm,'val') !== 'restart' && start?.span === span) {
          start.rowspan++;
          next.set(col,start);
        } else {
          const cell: Cell = {el:tc,col,span,rowspan:1,header};
          row.push(cell);
          if (vm) next.set(col,cell);
        }
        col += span;
      }
      gap(count(kid(props,'gridAfter'),0));
      open = next;
      gridSize=Math.max(gridSize,col);
      if (col){rows.push(row);rowProps.push(props);}
    }
    // Smaller constraints generally contain more precise column information.
    // Once an explicit width or more specific merged width is known, do not
    // replace it with a wider preferred cell width from another row.
    for(const c of mergedWidths.sort((a,b)=>a.span-b.span)) fillWidths(c.col,c.span,c.width);
    const tblPr=wordKid(tbl,'tblPr');
    const preferred=wordKid(tblPr,'tblW');
    const tableWidth=Number(wattr(preferred,'w'))/15;
    if(gridSize<=16384 && wattr(preferred,'type')==='dxa' && validWidth(tableWidth))
      fillWidths(0,gridSize,tableWidth);
    // Tabela z poziomej strony wklejona na pionową musi się zmieścić, bo inaczej wydruk całego dokumentu się pomniejsza.
    if(!inCell&&grid.length&&grid.every(validWidth)){
      const total=grid.reduce((a,b)=>a+b,0),room=pageRoom();
      if(room>0&&total>room*1.06)for(let i=0;i<grid.length;i++)grid[i]=grid[i]!*room/total;
    }
    const tb=wordKid(tblPr,'tblBorders');
    const tchain=tableChain(wattr(wordKid(tblPr,'tblStyle'),'val')??defaultTableStyle);
    const look=wordKid(tblPr,'tblLook'),lookBits=parseInt(wattr(look,'val')??'04A0',16)||0;
    const flag=(name:string,bit:number)=>{const v=wattr(look,name);return v===null?!!(lookBits&bit):['1','true','on'].includes(v);};
    const on={firstRow:flag('firstRow',0x20),lastRow:flag('lastRow',0x40),firstCol:flag('firstColumn',0x80),lastCol:flag('lastColumn',0x100),hBand:!flag('noHBand',0x200),vBand:!flag('noVBand',0x400)};
    const bandSize=(name:string)=>Math.max(1,Number(tchain.map(s=>wattr(wordKid(wordKid(s,'tblPr'),name),'val')).filter(Boolean).pop())||1);
    const rowBand=bandSize('tblStyleRowBandSize'),colBand=bandSize('tblStyleColBandSize');
    /** Części stylu tabeli dotyczące komórki, od najogólniejszej do najważniejszej. */
    const cellParts=(row:number,c:Cell):{type:string;el:Element}[]=>{
      if(!tchain.length)return [];
      const last=row+c.rowspan>=rows.length,end=c.col+c.span>=gridSize,types:string[]=[];
      const first=on.firstRow&&row===0,tail=on.lastRow&&last,head=on.firstCol&&c.col===0,side=on.lastCol&&end;
      if(on.vBand&&!head&&!side)types.push(Math.floor((c.col-(on.firstCol?1:0))/colBand)%2?'band2Vert':'band1Vert');
      if(on.hBand&&!first&&!tail)types.push(Math.floor((row-(on.firstRow?1:0))/rowBand)%2?'band2Horz':'band1Horz');
      if(head)types.push('firstCol');if(side)types.push('lastCol');if(first)types.push('firstRow');if(tail)types.push('lastRow');
      if(first&&side)types.push('neCell');if(first&&head)types.push('nwCell');if(tail&&side)types.push('seCell');if(tail&&head)types.push('swCell');
      return [...tchain.map(el=>({type:'wholeTable',el})),
        ...['wholeTable',...types].flatMap(type=>tchain.flatMap(s=>kids(s,'tblStylePr').filter(e=>wattr(e,'type')===type).map(el=>({type,el}))))];
    };
    const side=(parent:Element|null,k:string)=>wordKid(parent,k)??(k==='left'?wordKid(parent,'start'):k==='right'?wordKid(parent,'end'):null);
    // Brak obramowania w pliku i w stylu tabeli oznacza tabelę bez linii.
    const absent=(el:Element|null)=>!el||['nil','none'].includes(wattr(el,'val')??'');
    const align=tableAlign(wattr(wordKid(tblPr,'jc'),'val'));
    const indent=wordKid(tblPr,'tblInd'), spacing=wordKid(tblPr,'tblCellSpacing');
    const preferredType=wattr(preferred,'type');
    const mode=preferredType==='dxa'?'fixed':preferredType==='pct'?'percent':null;
    const value=mode==='percent'?tablePreferredPercent(wattr(preferred,'w')):tableWidthValue(wattr(preferred,'w'),mode);
    const layout:TableLayout={
      tableAlign:align, tableWidthMode:mode, tableWidth:value,
      tableIndent:(wattr(indent,'type')??'dxa')==='dxa'?tableTwips(wattr(indent,'w')):null,
      tableSpacing:(wattr(spacing,'type')??'dxa')==='dxa'?tableTwips(wattr(spacing,'w')):null,
      tableAutoFit:wattr(wordKid(tblPr,'tblLayout'),'type')==='autofit',
      tableRTL:onOff(wordKid(tblPr,'bidiVisual'))===true,
    };
    let h = '<table'+tableLayoutHtml(layout)+'><tbody>';
    for (const [index,row] of rows.entries()) {
      const props=rowProps[index],height=wordKid(props,'trHeight'),ht=rowHeight(wattr(height,'val'));
      const hr=wattr(height,'hRule');
      h += '<tr'+(ht&&hr!=='auto'?' data-row-height="'+ht+'" data-row-height-mode="'+(hr==='exact'?'exact':'minimum')+'"':'')+
        (onOff(wordKid(props,'cantSplit'))===false?' data-row-split="1"':'')+'>';
      for (const c of row) {
        const tag = c.header ? 'th' : 'td';
        const tcp = kid(c.el, 'tcPr');
        const cellShade=wordKid(tcp,'shd'), tableShade=wordKid(wordKid(tbl,'tblPr'),'shd');
        const parts=cellParts(index,c);
        const styled=<T>(get:(e:Element)=>T|null|undefined):T|null=>{for(let i=parts.length-1;i>=0;i--){const v=get(parts[i]!.el);if(v)return v;}return null;};
        const shade=cellShade??tableShade??styled(e=>{const s=wordKid(wordKid(e,'tcPr'),'shd');return s&&(wattr(s,'fill')!==null)?s:null;});
        const fillV = wattr(shade,'val')==='nil' ? null : wattr(shade,'fill');
        const bdr = wordKid(tcp, 'tcBorders');
        const outerEdge=(k:string)=>k==='top'?index===0:k==='bottom'?index+c.rowspan>=rows.length:k==='left'?c.col===0:c.col+c.span>=gridSize;
        const edgeKey=(k:string,outer:boolean)=>outer?k:k==='top'||k==='bottom'?'insideH':'insideV';
        const edgeOf=(k:string):Element|null=>{
          const own=side(bdr,k)??side(tb,edgeKey(k,outerEdge(k)));if(own)return own;
          for(let i=parts.length-1;i>=0;i--){
            const {type,el}=parts[i]!,vertical=k==='top'||k==='bottom';
            // Wiersz nagłówka ma własną górę i dół na całej długości, a kolumna – lewą i prawą stronę.
            const outer=outerEdge(k)||(vertical?/Row$|Horz$|Cell$/.test(type):/Col$|Vert$|Cell$/.test(type));
            const found=side(wordKid(wordKid(el,'tcPr'),'tcBorders'),edgeKey(k,outer))??side(wordKid(wordKid(el,'tblPr'),'tblBorders'),edgeKey(k,outer));
            if(found)return found;
          }
          return null;
        };
        const noBd = CELL_SIDES.every(k => absent(edgeOf(k)));
        const va=cellVAlign(wattr(wordKid(tcp,'vAlign')??styled(e=>wordKid(wordKid(e,'tcPr'),'vAlign')),'val'));
        const direction=wattr(wordKid(tcp,'textDirection'),'val');
        const cpad:CellPadding={};
        const pad=wordKid(tcp,'tcMar'),tblPad=wordKid(tblPr,'tblCellMar');
        const edges:CellBorders={};
        for(const k of CELL_SIDES){
          const m=side(pad,k)??side(tblPad,k)??styled(e=>side(wordKid(wordKid(e,'tblPr'),'tblCellMar'),k));
          const n=m&&(wattr(m,'type')??'dxa')==='dxa'?paddingValue(wattr(m,'w')):null;
          if(n!=null)cpad[k]=n;
          const own=edgeOf(k);
          const style=wattr(own,'val');
          const val=absent(own)?'none':style==='dashSmallGap'?'dashed':style==='thick'?'single':style;
          const edge=normalBorder({style:val,size:Number(wattr(own,'sz')??4),color:wattr(own,'color')??'auto'});
          if(edge)edges[k]=edge;
        }
        const custom=noBd?null:customBorders(edges);
        const extra=(va?' data-valign="'+va+'"':'')+
          (direction==='tbRl'?' data-cell-direction="vertical-rl"':direction==='lrTb'?' data-cell-direction="horizontal-tb"':'')+
          (CELL_SIDES.some(k=>cpad[k]!=null&&cpad[k]!==DOCX_CELL_PADDING[k])?' data-cpad="'+paddingData(cpad)+'"':'')+(custom?' data-cborder="'+bordersData(custom)+'"':'');
        const attrs = widthAttr(grid, c.col, c.span) + (c.span > 1 ? ` colspan="${c.span}"` : '') + (c.rowspan > 1 ? ` rowspan="${c.rowspan}"` : '')
          + (fillV && /^[0-9a-f]{6}$/i.test(fillV) && !(c.header && fillV.toUpperCase() === 'EEEEEE') ? ` data-bg="#${fillV.toLowerCase()}"` : '') + (noBd ? ' data-bd="none"' : '')+extra;
        const before = blockSdt; blockSdt = c.el && kids(c.el, 'p').length === 1 ? cellSdt.get(c.el) ?? null : null;
        const outerCell=inCell;
        inCell={ppr:Object.assign({},...parts.map(p=>rawPara(kid(p.el,'pPr')))) as RawPara,rpr:Object.assign({},...parts.map(p=>parseRPr(kid(p.el,'rPr')))) as RunProps};
        const outerHead = inHead; inHead = c.header && !oldPaker;
        let inner = c.el ? await blocks(c.el) : ''; blockSdt = before; inCell=outerCell; inHead = outerHead;
        if (!inner) inner = '<p></p>';
        h += `<${tag}${attrs}>${inner}</${tag}>`;
      }
      h += '</tr>';
    }
    return h + '</tbody></table>';
  }

  let html = await blocks(body);
  // --- ustawienia strony (ostatnia sekcja dokumentu)
  let page: PageSetup | undefined;
  try {
    const sects = allSects;
    const hfBase=():RunProps=>{const st=Array.from(styles.values()).find(s=>/^(header|footer)$/i.test(s.name));return Object.assign({},...chain(st?.id).reverse().map(s=>s.rpr)) as RunProps;};
    const pageBorderOf=(e:Element):PageBorder|undefined=>{
      const all=kid(e,'pgBorders');if(!all)return undefined;
      const edges=['top','left','bottom','right'].map(k=>kid(all,k)),first=edges[0];
      if(!first||edges.some(x=>!x||['nil','none'].includes(wattr(x,'val')??'')))return undefined;
      const v=wattr(first,'val')??'single',style=/double|thick|thin|triple/i.test(v)?'double':/dash/i.test(v)?'dashed':/dot/i.test(v)?'dotted':'single';
      const c=wattr(first,'color'),gap=Number(wattr(first,'space')??24);
      const edge=wattr(all,'offsetFrom')==='page'?gap:Math.max(0,Number(wattr(kid(e,'pgMar'),'top')??1440)/20-gap);
      return safePageBorder({style,size:Number(wattr(first,'sz')??4),color:c&&/^[0-9a-f]{6}$/i.test(c)?c:'000000',space:edge});
    };
    // sekcje bez własnych nagłówków dziedziczą je po poprzednich
    const lastS = sects[sects.length - 1], firstS = sects[0], sp = baseSect;
    if (sp) {
      // A section may carry margins or header references without a page-size
      // element. Recover the previous known dimensions, or the document's
      // default media, instead of discarding all the other settings.
      const priorSize=sizeBefore(sp);
      const sz = kid(sp, 'pgSz')??priorSize??null; const mar = kid(sp, 'pgMar');
      const n = (e: Element | null, a: string) => { const v = wattr(e, a); return v == null ? undefined : twipToCm(parseInt(v, 10)); };
      const d=defaultPage(),w = n(sz, 'w')||n(priorSize??null,'w')||d.w, h = n(sz, 'h')||n(priorSize??null,'h')||d.h;
      if (w && h) {
        const nothing:ReturnType<typeof readHeaderFooter>={text:'',num:false,position:undefined,total:false,wm:'',align:'center',look:undefined};
        const textOf = async (kind: 'header' | 'footer', which = 'default', from: Element = lastS) => {
          // Each reference type inherits independently from the nearest previous section.
          let ref: Element | undefined;
          for (let i = sects.indexOf(from); i >= 0 && !ref; i--) {
            ref = kids(sects[i], kind + 'Reference').find(r => (wattr(r, 'type') ?? 'default') === which);
          }
          const rid = wattr(ref, 'id', R) ?? '';
          const rel = rels.get(rid);
          const target = rel && rel.mode !== 'External' ? internalPartPath('word/document.xml', rel.target) : null;
          if (!target) return nothing;
          let x = await read(target);
          if (!x) {
            // OPC part names may encode spaces; internalPartPath already
            // rejected encoded separators and encoded dot segments.
            try { x = await read(decodeURIComponent(target)); } catch { /* literal percent */ }
          }
          if (!x) return nothing;
          return readHeaderFooter(parse(x));
        };
        const hd = await textOf('header'), ft = await textOf('footer');
        const first = titleSect ?? firstS ?? sp; // pierwszą stronę dokumentu opisuje pierwsza sekcja
        const diffFirst = !!kid(first, 'titlePg') && onOff(kid(first, 'titlePg')) !== false;
        const setX = await read('word/settings.xml');
        const settings=setX?parse(setX).documentElement:null;
        const diffEven=onOff(kid(settings,'evenAndOddHeaders'))===true;
        // The editor has physical margins instead of a separate binding
        // gutter. Fold a nonnegative gutter into the correct physical edge.
        const gutter=Math.max(0,n(mar,'gutter')??0);
        const bindingTop=onOff(kid(settings,'gutterAtTop'))===true;
        const bindingRight=onOff(kid(sp,'rtlGutter'))===true;
        const margin=(edge:'top'|'bottom'|'left'|'right')=>{
          const val=n(mar,edge);
          if(!gutter||edge!==(bindingTop?'top':bindingRight?'right':'left'))return val;
          return (val??({top:d.mt,bottom:d.mb,left:d.ml,right:d.mr}[edge]))+gutter;
        };
        const none:{text:string;num:boolean;position:'left'|'center'|'right'|undefined;total:boolean}={text:'',num:false,position:undefined,total:false};
        const he = diffEven ? await textOf('header', 'even') : none, fe = diffEven ? await textOf('footer', 'even') : none;
        const hf1 = diffFirst ? await textOf('header', 'first', first) : none, ff1 = diffFirst ? await textOf('footer', 'first', first) : none;
        const position=(head:typeof none,foot:typeof none)=>safePageNum(foot.num?'footer-'+(foot.position??'center'):head.num?'header-'+(head.position??'right'):'none');
        const pn=kid(sects[0],'pgNumType');
        page = normalizePage({
          w, h, landscape:orient(sp),
          mt: margin('top'), mb: margin('bottom'), ml: margin('left'), mr: margin('right'),
          header: hd.text, footer: ft.text,
          num:position(hd,ft),
          ...(wattr(pn,'start')!=null?{numStart:safePageStart(wattr(pn,'start'))}:{}),
          ...(wattr(pn,'fmt')!=null?{numFormat:safePageFormat(wattr(pn,'fmt'))}:{}),
          ...(diffFirst?{numFirst:position(hf1,ff1)}:{}),...(diffEven?{numEven:position(he,fe)}:{}),
          ...(hd.total||ft.total||hf1.total||ff1.total||he.total||fe.total?{numTotal:true}:{}),
          headerDist:n(mar,'header'),footerDist:n(mar,'footer'),
          diffEven, headerEven: he.text, footerEven: fe.text,
          diffFirst, headerFirst: hf1.text, footerFirst: ff1.text,
          cols:colsOf(sp),colGap:columnGap(sp),colLine:lineOf(sp),
          watermark: hd.wm,
          // Wiersz bez tabulatorów ma jedno położenie; „do środka” jest naszym domyślnym.
          ...(hd.text&&!/\t/.test(hd.text)&&!hd.num&&hd.align!=='center'?{headerAlign:hd.align}:{}),
          ...(ft.text&&!/\t/.test(ft.text)&&!ft.num&&ft.align!=='center'?{footerAlign:ft.align}:{}),
          ...((hd.text||ft.text||hd.num||ft.num)&&hasDefaults?{hfSize:hd.look?.size??ft.look?.size??(parseFloat((hfBase().size??defaults.size??'10pt'))||10),hfColor:hd.look?.color??ft.look?.color??hfBase().color??'#000000'}:{}),
          ...(pageBorderOf(sp)?{border:pageBorderOf(sp)}:{}),
        });
      }
    }
  } catch { /* strona domyślna */ }
  // Global note conventions may also be overridden in the initial section.
  // Read each property independently; a later section is not the first one.
  try{
    const xml=await read('word/settings.xml');
    const root=xml?parse(xml).documentElement:null;
    const settings=root?.namespaceURI===W&&root.localName==='settings'?root:null;
    const readNotes=(kind:NoteKind)=>{
      const tag=(kind==='foot'?'footnote':'endnote')+'Pr';
      const global=wordKid(settings,tag),local=wordKid(allSects[0],tag);
      const val=(name:string)=>wattr(wordKid(local,name)??wordKid(global,name),'val');
      return normalizeNoteSettings({format:val('numFmt'),start:val('numStart'),restart:noteRestartFromWord(val('numRestart')),position:val('pos')},kind);
    };
    const footnoteSettings=readNotes('foot'),endnoteSettings=readNotes('end');
    if(footnoteSettings||endnoteSettings)page=normalizePage({...(page??defaultPage()),footnoteSettings,endnoteSettings});
  }catch{ /* Invalid optional note settings do not discard body content. */ }
  html = wrapSections(html, page ?? defaultPage()) || '<p></p>';
  return { html, page };
}






