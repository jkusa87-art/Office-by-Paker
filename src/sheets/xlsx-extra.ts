// XLSX: elementy arkusza poza komórkami – tabele, hiperłącza, układ strony, dodatkowe reguły, grupowanie,
// tabele przestawne i nazwy. Czego nie umiemy edytować, wraca do pliku w oryginalnej postaci.
import type PakerZip from '../io/paker-zip.mjs';
import type { DataTable, ExtraRule, Merge, PageSetup, RawStyle, Sheet, Style, Workbook } from './model';
import { addr, colIndex, colName, parseAddr } from './model';
import { rectsOf } from './rules';
import { shiftFormula, adjustFormula, renameReferences, xlLet } from './formula';
import { readRels, renameRefs, type ForeignPart, type ForeignRel } from './xlsx-foreign';
import { filterXml, readFilterRange, readFilterCols, writeFilterCols } from './autofilter';
import { structForFile, uniqueColumn } from './tables';

const S_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/\r/g, '&#13;').replace(/\n/g, '&#10;').replace(/\t/g, '&#9;');
const unesc = (s: string) => s.replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16))).replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(Number(d))).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
const ser = (e: Element) => new XMLSerializer().serializeToString(e);
const kids = (e: Element | null | undefined, n?: string) => (e ? Array.from(e.children).filter((c) => !n || c.localName === n) : []);
const on = (v: string | null | undefined) => v === '1' || v === 'true';
const attrs = (e: Element, skip: RegExp = /^$/) => Object.fromEntries(Array.from(e.attributes).filter((a) => !a.name.startsWith('xmlns') && !skip.test(a.name)).map((a) => [a.name, a.value]));
const attrXml = (a: Record<string, string> | undefined) => Object.entries(a ?? {}).map(([k, v]) => ` ${k}="${esc(v)}"`).join('');
const sq = (g: Merge) => addr(g.r1, g.c1) + (g.r1 === g.r2 && g.c1 === g.c2 ? '' : ':' + addr(g.r2, g.c2));
const FORMULA = /(<(?:[\w.-]+:)?(?:formula[12]?|f)(?:\s[^>]*)?>)([^<]*)(<\/)/g;
const mapXml = (xml: string, f: (s: string) => string) => xml.replace(FORMULA, (_m, a: string, t: string, b: string) => a + esc(f(unesc(t))) + b);

type Rgb = (e: Element | null) => string | undefined;

// ---------- styl komórki: szczegóły, których edytor nie zmienia
export const borderKey = (s: Style) => `${s.bd ?? ''}|${s.bw ?? ''}|${s.bc ?? ''}`;
export function readStyleExtras(st: Style, xf: Element, font: Element | undefined, border: Element | undefined, fill: Element | undefined, align: Element | null, raws: RawStyle[]) {
  const raw: RawStyle = {};
  const f = kids(font);
  if (f.some((x) => x.localName === 'strike' && !['0', 'false'].includes(x.getAttribute('val') ?? ''))) st.strike = true;
  const more = f.filter((x) => x.localName === 'vertAlign' || (x.localName === 'u' && !['single', 'none', ''].includes(x.getAttribute('val') ?? ''))).map(ser).join('');
  if (more) raw.font = more;
  if (border) {
    const sides = kids(border).filter((x) => x.getAttribute('style') && x.getAttribute('style') !== 'none');
    const looks = new Set(sides.map((x) => x.getAttribute('style') + '|' + (kids(x, 'color')[0] ? ser(kids(x, 'color')[0]) : '')));
    if (looks.size > 1 || sides.some((x) => x.localName === 'diagonal' || !/^(thin|medium|thick)$/.test(x.getAttribute('style')!) || kids(x, 'color')[0]?.hasAttribute('theme'))) { raw.border = ser(border); raw.borderKey = borderKey(st); }
  }
  const pf = kids(fill)[0];
  if (pf && (pf.localName === 'gradientFill' || !['none', 'solid', null].includes(pf.getAttribute('patternType')) || kids(pf, 'fgColor')[0]?.hasAttribute('theme'))) { raw.fill = ser(fill!); raw.fillKey = st.bg ?? ''; }
  if (align) {
    const indent = Number(align.getAttribute('indent')), rot = Number(align.getAttribute('textRotation'));
    if (indent > 0 && indent < 250) st.indent = indent;
    if (rot > 0 && rot <= 255) st.rot = rot;
    const a = attrs(align, /^(vertical|wrapText|indent|textRotation)$/);
    if (/^(left|right|center)$/.test(a.horizontal ?? '')) delete a.horizontal;
    if (a.horizontal === 'general') delete a.horizontal;
    if (Object.keys(a).length) raw.align = a;
  }
  const prot = kids(xf, 'protection')[0]; if (prot?.attributes.length) raw.prot = ser(prot);
  if (Object.keys(raw).length) { const k = JSON.stringify(raw); let i = raws.findIndex((x) => JSON.stringify(x) === k); if (i < 0) i = raws.push(raw) - 1; st.raw = i; }
}

// ---------- odczyt arkusza
export interface SheetExtras { cond: (rule: Element, ranges: Merge[], dxf: Element | undefined) => boolean; valid: (el: Element, ranges: Merge[]) => void }
const dxfStyle = (d: Element | undefined, rgb: Rgb): ExtraRule['st'] => {
  if (!d) return {};
  const font = kids(d, 'font')[0], pf = kids(kids(d, 'fill')[0], 'patternFill')[0];
  const flag = (n: string) => kids(font, n).some((x) => !['0', 'false', 'none'].includes(x.getAttribute('val') ?? ''));
  const bg = rgb(kids(pf, 'bgColor')[0] ?? null), fg = rgb(kids(pf, 'fgColor')[0] ?? null), out: NonNullable<ExtraRule['st']> = {};
  const color = rgb(kids(font, 'color')[0] ?? null); if (color) out.color = color;
  const fill = pf?.getAttribute('patternType') === 'solid' ? fg ?? bg : bg ?? fg; if (fill) out.bg = fill;
  if (flag('b')) out.b = true; if (flag('i')) out.i = true; if (flag('u')) out.u = true; if (flag('strike')) out.strike = true;
  return out;
};
/** Prosta reguła (jedna wartość, zwykły kolor) zostaje w dotychczasowym edytorze, reszta trafia tutaj. */
export function ruleTaker(sh: Sheet, sheetRoot: Element, rgb: Rgb): SheetExtras {
  const simpleDxf = (d: Element | undefined) => !d || kids(d).every((x) => (x.localName === 'font' && kids(x).every((y) => y.localName === 'b' || (y.localName === 'color' && y.hasAttribute('rgb'))))
    || (x.localName === 'fill' && kids(x).every((y) => y.localName === 'patternFill' && ['solid', null].includes(y.getAttribute('patternType')) && kids(y).every((z) => z.hasAttribute('rgb') || z.hasAttribute('indexed') || z.hasAttribute('auto')))));
  const literal = (s: string) => /^\s*(?:"(?:[^"]|"")*"|[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?)\s*$/i.test(s);
  const known = (r: Element, d: Element | undefined): boolean => {
    const type = r.getAttribute('type'), f = kids(r, 'formula').map((x) => x.textContent ?? '');
    if (on(r.getAttribute('stopIfTrue'))) return false;
    if (type === 'colorScale') {
      const cs = kids(r, 'colorScale')[0], vo = kids(cs, 'cfvo').map((x) => (x.getAttribute('type') ?? '') + (x.getAttribute('val') ?? ''));
      return ['min,max', 'min,percentile50,max'].includes(vo.map((x) => x.replace(/^(min|max).*/, '$1')).join(',')) && kids(cs, 'color').every((x) => x.hasAttribute('rgb'));
    }
    if (!simpleDxf(d)) return false;
    if (type === 'cellIs') return r.getAttribute('operator') !== 'notBetween' && f.every(literal);
    if (type === 'containsText') return !f[0] || r.hasAttribute('text');
    return type === 'containsBlanks' || type === 'notContainsBlanks';
  };
  // Kolejność reguł zapisujemy jawnie dopiero, gdy arkusz ma jakąś dodatkową regułę.
  const rules = kids(sheetRoot, 'conditionalFormatting').flatMap((cf) => kids(cf, 'cfRule'));
  return {
    cond(r, ranges, d) {
      if (known(r, d)) return false;
      const c = r.cloneNode(true) as Element; c.removeAttribute('dxfId'); c.removeAttribute('priority');
      const st = d ? dxfStyle(d, rgb) : undefined, type = r.getAttribute('type') ?? '';
      if (type === 'dataBar' || type === 'colorScale') for (const x of Array.from(c.getElementsByTagNameNS(S_NS, 'color'))) if (!x.hasAttribute('rgb')) { const v = rgb(x); if (v) { for (const a of Array.from(x.attributes)) x.removeAttribute(a.name); x.setAttribute('rgb', 'FF' + v.slice(1).toUpperCase()); } }
      (sh.cfx ??= []).push({ rects: ranges, o: { r: Math.min(...ranges.map((g) => g.r1)), c: Math.min(...ranges.map((g) => g.c1)) }, p: Number(r.getAttribute('priority')) || rules.indexOf(r) + 1, type, xml: ser(c), ...(d ? { dxf: ser(d) } : {}), ...(st && Object.keys(st).length ? { st } : {}) });
      return true;
    },
    valid(el, ranges) {
      const c = el.cloneNode(true) as Element; c.removeAttribute('sqref');
      for (const g of ranges) (sh.dvx ??= []).push({ ...g, o: { r: ranges[0].r1, c: ranges[0].c1 }, xml: ser(c) });
    },
  };
}
const span = (s: string): [number, number] | undefined => {
  const m = /^\$?([A-Za-z]+|\d+):\$?([A-Za-z]+|\d+)$/.exec(s.trim()); if (!m) return undefined;
  const v = (x: string) => /\d/.test(x) ? Number(x) - 1 : colIndex(x); return [Math.min(v(m[1]), v(m[2])), Math.max(v(m[1]), v(m[2]))];
};
export async function readSheetExtras(zip: PakerZip, path: string, root: Element, sh: Sheet, wb: Workbook, contentType: (p: string) => string) {
  const all = kids(root).filter((e) => e.namespaceURI === S_NS), one = (n: string) => all.find((e) => e.localName === n);
  const rels = await readRels(zip, path), rel = (id: string | null) => rels.find((r) => r.id === id);
  // hiperłącza
  for (const h of kids(one('hyperlinks'), 'hyperlink')) {
    const g = rectsOf(h.getAttribute('ref') ?? '')[0]; if (!g) continue;
    const to = rel(h.getAttributeNS(R_NS, 'id')), loc = h.getAttribute('location') ?? undefined, tip = h.getAttribute('tooltip') ?? undefined;
    if (to?.target || loc) (sh.links ??= []).push({ ...g, ...(to?.target ? { url: to.target } : {}), ...(loc ? { loc } : {}), ...(tip ? { tip } : {}) });
  }
  // układ strony
  const pg: PageSetup = {}, ps = one('pageSetup'), pm = one('pageMargins'), po = one('printOptions'), hf = one('headerFooter'), pr = kids(one('sheetPr'), 'pageSetUpPr')[0];
  if (ps) {
    const a = attrs(ps, /^(r:id|orientation|paperSize|scale|fitToWidth|fitToHeight)$/), n = (k: string) => { const v = ps.getAttribute(k); return v !== null && /^\d+$/.test(v) ? Number(v) : undefined; };
    if (ps.getAttribute('orientation') === 'landscape') pg.landscape = true; else if (ps.getAttribute('orientation') === 'portrait') pg.landscape = false;
    if (n('paperSize')) pg.paper = n('paperSize'); if (n('scale') && n('scale') !== 100) pg.scale = n('scale');
    if (on(pr?.getAttribute('fitToPage'))) { pg.fitW = n('fitToWidth') ?? 1; pg.fitH = n('fitToHeight') ?? 1; }
    if (Object.keys(a).length) pg.attrs = a;
  } else if (on(pr?.getAttribute('fitToPage'))) { pg.fitW = 1; pg.fitH = 1; }
  if (pm) { const n = (k: string, d: number) => { const v = Number(pm.getAttribute(k)); return pm.hasAttribute(k) && Number.isFinite(v) && v >= 0 && v < 50 ? v : d; }; pg.margins = { left: n('left', 0.7), right: n('right', 0.7), top: n('top', 0.75), bottom: n('bottom', 0.75), header: n('header', 0.3), footer: n('footer', 0.3) }; }
  if (po) { if (on(po.getAttribute('gridLines'))) pg.grid = true; if (on(po.getAttribute('headings'))) pg.headings = true; if (on(po.getAttribute('horizontalCentered'))) pg.centerH = true; if (on(po.getAttribute('verticalCentered'))) pg.centerV = true; }
  if (hf) {
    const t = (n: string) => kids(hf, n)[0]?.textContent || undefined;
    if (t('oddHeader')) pg.header = t('oddHeader'); if (t('oddFooter')) pg.footer = t('oddFooter');
    const rest = kids(hf).filter((x) => !/^odd(Header|Footer)$/.test(x.localName)).map(ser).join(''), a = attrXml(attrs(hf)); if (rest || a) pg.hf = JSON.stringify([a, rest]);
  }
  for (const [n, k] of [['rowBreaks', 'rowBreaks'], ['colBreaks', 'colBreaks']] as const) { const ids = kids(one(n), 'brk').map((b) => Number(b.getAttribute('id'))).filter((v) => Number.isSafeInteger(v) && v > 0); if (ids.length) pg[k] = ids; }
  if (Object.keys(pg).length) sh.page = pg;
  // grupowanie wierszy i kolumn, domyślne wymiary, ochrona
  for (const col of kids(one('cols'), 'col')) { const l = Number(col.getAttribute('outlineLevel')); if (l > 0 && l < 8) for (let c = Number(col.getAttribute('min')); c <= Math.min(16384, Number(col.getAttribute('max'))); c++) (sh.colO ??= {})[c - 1] = l; }
  let nr = 0;
  for (const row of kids(one('sheetData'), 'row')) { const r = Number(row.getAttribute('r') ?? nr + 1); nr = r; const l = Number(row.getAttribute('outlineLevel')); if (l > 0 && l < 8) (sh.rowO ??= {})[r - 1] = l; }
  const fp = one('sheetFormatPr'); if (fp?.hasAttribute('defaultColWidth') || fp?.hasAttribute('baseColWidth') || on(fp?.getAttribute('customHeight'))) sh.fmtA = attrs(fp!, /^(outlineLevel(Row|Col)|.*:.*)$/);
  const prot = one('sheetProtection'); if (prot && sh.protect) { const a = attrs(prot); if (Object.keys(a).some((k) => !/^(sheet|objects|scenarios)$/.test(k))) sh.protA = a; }
  // rozszerzenia Excela 2010+: reguły i poprawność danych odwołujące się do innych arkuszy, nowe paski i ikony
  for (const e of Array.from(root.getElementsByTagNameNS(X14, 'conditionalFormatting')).concat(Array.from(root.getElementsByTagNameNS(X14, 'dataValidation')))) {
    const ref = Array.from(e.children).find((x) => x.namespaceURI === XM && x.localName === 'sqref'), rects = rectsOf(ref?.textContent ?? ''); if (rects.length) (sh.cf14 ??= []).push({ rects, xml: ser(e) });
  }
  // tabele
  for (const tp of kids(one('tableParts'), 'tablePart')) {
    const to = rel(tp.getAttributeNS(R_NS, 'id')), text = to && await zip.file(to.target)?.async('string'); if (!text) continue;
    const e = new DOMParser().parseFromString(text, 'application/xml').documentElement, g = rectsOf(e.getAttribute('ref') ?? '')[0];
    const cols = kids(kids(e, 'tableColumns')[0], 'tableColumn'), name = e.getAttribute('displayName') ?? e.getAttribute('name') ?? '';
    if (!g || !name || cols.length !== g.c2 - g.c1 + 1) continue;
    const t: DataTable = { ...g, name, cols: cols.map((c) => (c.getAttribute('name') ?? '').replace(/_x([\da-f]{4})_/gi, (_, h) => String.fromCharCode(parseInt(h, 16)))) };
    const si = kids(e, 'tableStyleInfo')[0]; if (si?.getAttribute('name')) t.style = si.getAttribute('name')!;
    if (on(si?.getAttribute('showRowStripes'))) t.stripes = true; if (on(si?.getAttribute('showColumnStripes'))) t.colStripes = true;
    if (on(si?.getAttribute('showFirstColumn'))) t.firstCol = true; if (on(si?.getAttribute('showLastColumn'))) t.lastCol = true;
    if (e.getAttribute('headerRowCount') === '0') t.noHeader = true; if (Number(e.getAttribute('totalsRowCount')) > 0) t.totals = true;
    const af = kids(e, 'autoFilter')[0]; if (af) t.filter = readFilterCols(af);
    cols.forEach((c, i) => { const a = attrs(c, /^(id|name|.*DxfId|.*CellStyle|uniqueName|queryTableFieldId|.*:.*)$/), xml = kids(c).filter((x) => /^(calculatedColumnFormula|totalsRowFormula)$/.test(x.localName)).map(ser).join(''); if (Object.keys(a).length || xml) (t.colx ??= {})[i] = { attrs: a, xml }; });
    if (wb.slicers) { t.srcId = Number(e.getAttribute('id')); t.colId = Object.fromEntries(cols.map((c, i) => [i, Number(c.getAttribute('id'))])); }
    (sh.tables ??= []).push(t);
  }
  const af = one('autoFilter'), fr = af && readFilterRange(af);
  if (fr && fr.r2 > fr.r1 && !(sh.filter && fr.c1 === fr.c2)) { sh.af = fr; if (sh.filter) { delete sh.filter; } }
  // tabele przestawne: definicje i pamięć podręczna wracają do pliku bez zmian
  for (const r of rels.filter((x) => x.type.endsWith('/pivotTable'))) {
    await keepPart(zip, r.target, wb, contentType);
    const p = wb.parts?.[r.target], cache = p?.rels.find((x) => x.type.endsWith('/pivotCacheDefinition')); if (!p || !cache) continue;
    const e = new DOMParser().parseFromString(partText(p), 'application/xml').documentElement, g = rectsOf(kids(e, 'location')[0]?.getAttribute('ref') ?? '')[0];
    if (g) (sh.pivots ??= []).push({ ...g, path: r.target, cache: cache.target });
  }
  const lost = (what: string) => { wb.lost ??= []; if (!wb.lost.includes(what)) wb.lost.push(what); };
  if (rels.some((r) => r.type.endsWith('/threadedComment'))) lost('wątki komentarzy (zostają jako notatki)');
  if (rels.some((r) => r.type.endsWith('/ctrlProp'))) lost('formanty formularza');
}
const b64 = (b: Uint8Array) => { let s = ''; for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode(...b.subarray(i, i + 0x8000)); return btoa(s); };
const bytes = (p: ForeignPart) => Uint8Array.from(atob(p.data), (c) => c.charCodeAt(0));
export const partText = (p: ForeignPart) => new TextDecoder().decode(bytes(p));
export async function keepPart(zip: PakerZip, path: string, wb: Workbook, type: (p: string) => string) {
  const queue = [path];
  while (queue.length) {
    const p = queue.shift()!, file = zip.file(p); if (!file || wb.parts?.[p]) continue;
    const rels = (await readRels(zip, p)); (wb.parts ??= {})[p] = { path: p, type: type(p), data: b64(await file.async('uint8array')), rels };
    queue.push(...rels.filter((r) => !r.external).map((r) => r.target));
  }
}
/** Nazwy zdefiniowane, których nie pokazuje edytor: tytuły wydruku trafiają do układu strony, reszta wraca bez zmian. */
export function readNames(wb: Workbook, names: Element[], used: Set<string>) {
  for (const d of names) {
    const name = d.getAttribute('name') ?? '', ref = (d.textContent ?? '').trim(), id = d.getAttribute('localSheetId'), sh = id !== null ? wb.sheets[Number(id)] : undefined;
    if (!name || /^_xlnm\._FilterDatabase$/i.test(name) || /^_xlnm\.Print_Area$/i.test(name) || name.startsWith('_xlchart.')) continue;
    if (/^_xlnm\.Print_Titles$/i.test(name)) {
      if (sh) for (const part of ref.split(/,(?=(?:[^']*'[^']*')*[^']*$)/)) { const body = part.slice(part.lastIndexOf('!') + 1), s = span(body); if (s) (sh.page ??= {})[/\d/.test(body) ? 'titleRows' : 'titleCols'] = s; }
      continue;
    }
    if (id === null && used.has(name)) continue;
    (wb.kept ??= []).push({ name, ref, ...(sh ? { sheet: sh.name } : {}), ...(on(d.getAttribute('hidden')) ? { hidden: true } : {}) });
  }
}

// ---------- zapis
const move = (xml: string, o: { r: number; c: number }, g: Merge) => (g.r1 === o.r && g.c1 === o.c ? xml : mapXml(xml, (f) => shiftFormula(f, g.r1 - o.r, g.c1 - o.c)));
export function extraRulesXml(sh: Sheet, dxf: (xml: string) => number): { p: number; xml: string }[] {
  return (sh.cfx ?? []).filter((g) => g.rects.length).map((g) => {
    const tl = { r1: Math.min(...g.rects.map((x) => x.r1)), c1: Math.min(...g.rects.map((x) => x.c1)), r2: 0, c2: 0 };
    const id = g.dxf ? ` dxfId="${dxf(g.dxf)}"` : '';
    return { p: g.p, xml: `<conditionalFormatting sqref="${g.rects.map(sq).join(' ')}">${move(g.xml, g.o, tl).replace(/^<((?:\w+:)?cfRule)/, `<$1${id} priority="@P@"`)}</conditionalFormatting>` };
  });
}
export const extraValidationXml = (sh: Sheet) => (sh.dvx ?? []).map((g) => move(g.xml, g.o, g).replace(/^<((?:\w+:)?dataValidation)/, `<$1 sqref="${sq(g)}"`));
export function ext14Xml(sh: Sheet): string {
  const by = (n: string) => (sh.cf14 ?? []).filter((g) => g.rects.length && new RegExp('^<(?:\\w+:)?' + n + '\\b').test(g.xml)).map((g) => g.xml.replace(/(<(?:\w+:)?sqref(?:\s[^>]*)?>)[^<]*/, (_m, a: string) => a + g.rects.map(sq).join(' ')));
  const cf = by('conditionalFormatting'), dv = by('dataValidation');
  return (cf.length ? `<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}"><x14:conditionalFormattings>${cf.join('')}</x14:conditionalFormattings></ext>` : '')
    + (dv.length ? `<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="${X14}"><x14:dataValidations xmlns:xm="${XM}" count="${dv.length}">${dv.join('')}</x14:dataValidations></ext>` : '');
}
export function sheetPrXml(sh: Sheet, tab: string): string {
  const fit = sh.page?.fitW !== undefined || sh.page?.fitH !== undefined; return tab || fit ? `<sheetPr>${tab}${fit ? '<pageSetUpPr fitToPage="1"/>' : ''}</sheetPr>` : '';
}
/** Elementy między poprawnością danych a rysunkiem, w kolejności wymaganej przez schemat. */
export function pageXml(sh: Sheet, linkRels: string[]): string {
  let x = '';
  if (sh.links?.length) x += `<hyperlinks>${sh.links.map((h, i) => { let id = ''; if (h.url) { id = ` r:id="rIdL${i + 1}"`; linkRels.push(`<Relationship Id="rIdL${i + 1}" Type="${R_NS}/hyperlink" Target="${esc(h.url)}" TargetMode="External"/>`); } return `<hyperlink ref="${sq(h)}"${id}${h.loc ? ` location="${esc(h.loc)}"` : ''}${h.tip ? ` tooltip="${esc(h.tip)}"` : ''}/>`; }).join('')}</hyperlinks>`;
  const p = sh.page; if (!p) return x;
  if (p.grid || p.headings || p.centerH || p.centerV) x += `<printOptions${p.centerH ? ' horizontalCentered="1"' : ''}${p.centerV ? ' verticalCentered="1"' : ''}${p.headings ? ' headings="1"' : ''}${p.grid ? ' gridLines="1"' : ''}/>`;
  const m = p.margins, setup = `${p.paper ? ` paperSize="${p.paper}"` : ''}${p.scale ? ` scale="${p.scale}"` : ''}${p.fitW !== undefined ? ` fitToWidth="${p.fitW}"` : ''}${p.fitH !== undefined ? ` fitToHeight="${p.fitH}"` : ''}${p.landscape === undefined ? '' : ` orientation="${p.landscape ? 'landscape' : 'portrait'}"`}${attrXml(p.attrs)}`;
  if (m || setup) { const v = m ?? { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 }; x += `<pageMargins left="${v.left}" right="${v.right}" top="${v.top}" bottom="${v.bottom}" header="${v.header}" footer="${v.footer}"/>`; }
  if (setup) x += `<pageSetup${setup}/>`;
  if (p.header || p.footer || p.hf) { const [a, rest] = p.hf ? JSON.parse(p.hf) as [string, string] : ['', '']; x += `<headerFooter${a}>${p.header ? `<oddHeader>${esc(p.header)}</oddHeader>` : ''}${p.footer ? `<oddFooter>${esc(p.footer)}</oddFooter>` : ''}${rest}</headerFooter>`; }
  for (const [k, max] of [['rowBreaks', 16383], ['colBreaks', 1048575]] as const) if (p[k]?.length) x += `<${k} count="${p[k]!.length}" manualBreakCount="${p[k]!.length}">${p[k]!.map((b) => `<brk id="${b}" max="${max}" man="1"/>`).join('')}</${k}>`;
  return x;
}
export function tableXml(t: DataTable, id: number, sh: Sheet): string {
  const seen: string[] = [], cols = t.cols.map((c, i) => { const n = uniqueColumn(c.trim() ? c : `Kolumna${i + 1}`, seen); seen.push(n); return n; });
  const f = t.filter && !t.noHeader ? `<autoFilter ref="${addr(t.r1, t.c1)}:${addr(t.r2 - (t.totals ? 1 : 0), t.c2)}">${writeFilterCols(t.filter)}</autoFilter>` : '';
  return `${HEAD}<table xmlns="${S_NS}" id="${id}" name="${esc(t.name)}" displayName="${esc(t.name)}" ref="${sq(t)}"${t.noHeader ? ' headerRowCount="0"' : ''}${t.totals ? ' totalsRowCount="1"' : ' totalsRowShown="0"'}>${f}` +
    `<tableColumns count="${cols.length}">${cols.map((c, i) => { const n = `<tableColumn id="${i + 1}" name="${esc(c).replace(/&#10;/g, '_x000a_').replace(/&#13;/g, '')}"${attrXml(t.colx?.[i]?.attrs)}`, inner = mapXml(t.colx?.[i]?.xml ?? '', (x) => xlLet(structForFile(x, sh, t.r1, t.c1))); return inner ? `${n}>${inner}</tableColumn>` : n + '/>'; }).join('')}</tableColumns>` +
    `<tableStyleInfo${t.style ? ` name="${esc(t.style)}"` : ''} showFirstColumn="${t.firstCol ? 1 : 0}" showLastColumn="${t.lastCol ? 1 : 0}" showRowStripes="${t.stripes ? 1 : 0}" showColumnStripes="${t.colStripes ? 1 : 0}"/></table>`;
}
export const sheetFilterXml = (sh: Sheet) => (sh.af ? filterXml(sh.af.r1, sh.af.c1, sh.af.r2, sh.af.c2, sh.af.cols) : '');
/** Dopisuje tabele, hiperłącza i tabele przestawne: części archiwum, relacje arkuszy i typy zawartości. */
export async function writeSheetParts(zip: PakerZip, wb: Workbook, linkRels: string[][], sheetXmls: string[], ct: string[]) {
  let id = 0;
  for (const [si, sh] of wb.sheets.entries()) {
    const add = [...linkRels[si]], parts: string[] = [];
    for (const t of sh.tables ?? []) { id++; zip.file(`xl/tables/table${id}.xml`, tableXml(t, id, sh)); add.push(`<Relationship Id="rIdT${id}" Type="${R_NS}/table" Target="../tables/table${id}.xml"/>`); parts.push(`<tablePart r:id="rIdT${id}"/>`); ct.push(`<Override PartName="/xl/tables/table${id}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>`); }
    (sh.pivots ?? []).forEach((p, i) => { if (wb.parts?.[p.path]) add.push(`<Relationship Id="rIdP${i + 1}" Type="${R_NS}/pivotTable" Target="/${esc(p.path)}"/>`); });
    sheetXmls[si] = sheetXmls[si].replace('<!--tables-->', parts.length ? `<tableParts count="${parts.length}">${parts.join('')}</tableParts>` : '');
    if (!add.length) continue;
    const path = `xl/worksheets/_rels/sheet${si + 1}.xml.rels`, old = await zip.file(path)?.async('string');
    zip.file(path, old ? old.replace('</Relationships>', add.join('') + '</Relationships>') : `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${add.join('')}</Relationships>`);
  }
}
/** Pamięć podręczna tabel przestawnych: zwraca relacje i element pivotCaches skoroszytu. */
export function writePivotParts(zip: PakerZip, wb: Workbook, renames: Map<string, string>, ct: string[], more: string[] = []): { rels: string; xml: string; ids: Map<string, string> } {
  const live = new Set<string>(), queue = [...wb.sheets.flatMap((s) => (s.pivots ?? []).map((p) => p.path)), ...more], at = new Map(wb.sheets.flatMap((s) => (s.pivots ?? []).map((p) => [p.path, p] as const)));
  while (queue.length) { const p = queue.shift()!; if (live.has(p) || !wb.parts?.[p]) continue; live.add(p); queue.push(...wb.parts[p].rels.filter((r) => !r.external).map((r) => r.target)); }
  for (const p of live) {
    const part = wb.parts![p], pivot = at.get(p); let data: Uint8Array | string = bytes(part);
    if (pivot) data = partText(part).replace(/(<location\b[^>]*\bref=")[^"]*/, (_m, a: string) => a + sq(pivot));
    else if (/pivotCacheDefinition/.test(part.type) && renames.size) data = partText(part).replace(/(<worksheetSource\b[^>]*\bsheet=")([^"]*)/, (_m, a: string, n: string) => a + esc(renames.get(unesc(n)) ?? unesc(n)));
    zip.file(p, data); ct.push(`<Override PartName="/${esc(p)}" ContentType="${esc(part.type)}"/>`);
    if (part.rels.length) zip.file(p.replace(/([^/]+)$/, '_rels/$1.rels'), `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${part.rels.map((r: ForeignRel) => `<Relationship Id="${esc(r.id)}" Type="${esc(r.type)}" Target="${esc(r.external ? r.target : '/' + r.target)}"${r.external ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`);
  }
  const caches = (wb.caches ?? []).filter((c) => live.has(c.path));
  return { rels: caches.map((c, i) => `<Relationship Id="rIdC${i + 1}" Type="${R_NS}/pivotCacheDefinition" Target="/${esc(c.path)}"/>`).join(''), xml: caches.length ? `<pivotCaches>${caches.map((c, i) => `<pivotCache cacheId="${esc(c.id)}" r:id="rIdC${i + 1}"/>`).join('')}</pivotCaches>` : '', ids: new Map(caches.map((c, i) => [c.path, `rIdC${i + 1}`])) };
}
const q = (n: string) => "'" + n.replace(/'/g, "''") + "'!";
export function keptNamesXml(wb: Workbook, renames: Map<string, string>, clean: (n: string) => string, dead?: Set<string>): string {
  let x = '';
  wb.sheets.forEach((sh, i) => {
    const p = sh.page, parts = [p?.titleCols ? `${q(clean(sh.name))}$${colName(p.titleCols[0])}:$${colName(p.titleCols[1])}` : '', p?.titleRows ? `${q(clean(sh.name))}$${p.titleRows[0] + 1}:$${p.titleRows[1] + 1}` : ''].filter(Boolean);
    if (parts.length) x += `<definedName name="_xlnm.Print_Titles" localSheetId="${i}">${esc(parts.join(','))}</definedName>`;
    if (sh.af) x += `<definedName name="_xlnm._FilterDatabase" localSheetId="${i}" hidden="1">${esc(`${q(clean(sh.name))}$${colName(sh.af.c1)}$${sh.af.r1 + 1}:$${colName(sh.af.c2)}$${sh.af.r2 + 1}`)}</definedName>`;
  });
  for (const n of wb.kept ?? []) {
    if (dead?.has(n.name)) continue;
    const i = n.sheet === undefined ? -1 : wb.sheets.findIndex((s) => s.name === n.sheet); if (n.sheet !== undefined && i < 0) continue;
    x += `<definedName name="${esc(n.name)}"${i >= 0 ? ` localSheetId="${i}"` : ''}${n.hidden ? ' hidden="1"' : ''}>${renameRefs(`<f>${esc(n.ref)}</f>`, renames).slice(3, -4)}</definedName>`;
  }
  return x;
}

// ---------- zmiany struktury skoroszytu
/** Formuły zapisane poza komórkami: reguły, poprawność danych, nazwy i kolumny tabel. */
export function mapExtraFormulas(wb: Workbook, f: (src: string, sheet: string) => string) {
  for (const sh of wb.sheets) {
    const g = (s: string) => f(s, sh.name);
    for (const d of sh.dv ?? []) if (d.src !== undefined) d.src = g(d.src);
    for (const d of sh.dvx ?? []) d.xml = mapXml(d.xml, g);
    for (const r of sh.cfx ?? []) r.xml = mapXml(r.xml, g);
    for (const r of sh.cf14 ?? []) r.xml = mapXml(r.xml, g);
    for (const t of sh.tables ?? []) for (const c of Object.values(t.colx ?? {})) c.xml = c.xml.replace(/(<(?:calculatedColumnFormula|totalsRowFormula)[^>]*>)([^<]*)/g, (_m, a: string, b: string) => a + esc(g(unesc(b))));
  }
  for (const n of wb.kept ?? []) n.ref = f(n.ref, n.sheet ?? '');
}
export const renameSheetExtras = (wb: Workbook, old: string, next: string) => {
  mapExtraFormulas(wb, (s) => renameReferences(s, old, next));
  for (const n of wb.kept ?? []) if (n.sheet === old) n.sheet = next;
  for (const sh of wb.sheets) for (const h of sh.links ?? []) if (h.loc) h.loc = renameReferences(h.loc, old, next);
};
export const adjustExtraFormulas = (wb: Workbook, target: string, axis: 'row' | 'col', index: number, delta: number) =>
  mapExtraFormulas(wb, (s, own) => adjustFormula(s, own, target, axis, index, delta));
void parseAddr;
