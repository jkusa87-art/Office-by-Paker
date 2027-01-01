import { readAreas, writeAreas } from './printAreas';
// Import i eksport XLSX (Office Open XML SpreadsheetML) – własna implementacja.
import { writeSheetCharts, readSheetCharts } from './xlsx-chart';
import { renameRefs } from './xlsx-foreign';
import { planSlicers, readBookSlicers, readSheetSlicers } from './xlsx-slicer';
import PakerZip from '../io/paker-zip.mjs';
import { Cell, Merge, Sheet, Style, Workbook, addr, colIndex, colName, key, newSheet, parseAddr, validTabColor, rowHidden, rowHiddenMap, filterValue, MAX_ROWS, MAX_COLS } from './model';
import type { Sparkline } from './rules';
import { ARRAY_FN, Err, Evaluator, isErr, externalErrorCode, internalErrorCode, shiftFormula, xlLet } from './formula';
import { esc } from '../io/util';
import { parseOfficeXml, officeRelationships, internalPartPath } from '../io/office-xml';
import { dateToSerial, parseFmt } from './format';

const decodeString = (s:string) => s.replace(/_x([\da-f]{4})_/gi, (_,hex) => String.fromCharCode(parseInt(hex,16)));
const encodeString = (s:string) => esc(s.replace(/_(?=x[\da-f]{4}_)|[\x00-\x08\x0b-\x0d\x0e-\x1f]/gi,
  ch => '_x' + ch.charCodeAt(0).toString(16).padStart(4,'0') + '_'));
const richText = (node:Element) => {
  const direct = (el: Element, name: string) => kids(el, name).find(e => e.namespaceURI === S_NS);
  const holder = node.localName === 'c' ? direct(node,'is') : node.localName === 'comment' ? direct(node,'text') : node;
  if (!holder) return '';
  return kids(holder).filter(e=>e.namespaceURI===S_NS).map(e=>{
    const t=e.localName==='t' ? e : e.localName==='r' ? direct(e,'t') : undefined;
    return t ? decodeString(t.textContent ?? '') : '';
  }).join('');
};
import { readRules, writeRules } from './rules';
import type { RawStyle } from './model';
import { borderKey, ext14Xml, extraRulesXml, extraValidationXml, keptNamesXml, pageXml, readNames, readSheetExtras, readStyleExtras, ruleTaker, sheetFilterXml, sheetPrXml, writePivotParts, writeSheetParts } from './xlsx-extra';
import { structForFile, syncTables } from './tables';

// Frozen pane splits represent integer row/column counts even though the
// OOXML attribute type is double. Ignore malformed or out-of-grid axes.
function frozenCount(raw: string | number | null | undefined, limit:number):number {
  const value=String(raw??'').trim();
  if(!/^[+]?\d+(?:\.\d*)?(?:[eE][+-]?\d+)?$/.test(value))return 0;
  const n=Number(value);
  return Number.isSafeInteger(n)&&n>=0&&n<limit?n:0;
}
// Optional imported dimensions must be finite renderer-safe pixel sizes.
function dimensionPx(raw:string|null, scale:number, padding=0):number|undefined {
  const text=raw?.trim()??'';
  if(!/^[+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(text))return;
  const n=Number(text);
  const px=Math.round(n*scale+padding);
  return n>0&&Number.isFinite(px)&&px>0&&px<=1000000 ? px : undefined;
}

// Do not let Date.parse roll invalid dates (e.g. February 30) into another day.
function isoCellDate(text:string):Date|undefined {
  const m=/^((?:\d{4}|[+-]\d{6})-\d\d-\d\d)(T\d\d:\d\d(?::\d\d(?:\.\d+)?)?)?(Z|[+-]\d\d:\d\d)?$/i.exec(text);
  if(!m)return;
  const [,day,time,zone]=m;
  const calendar=new Date(day+'T00:00:00Z');
  if(!Number.isFinite(calendar.getTime())||!calendar.toISOString().startsWith(day+'T'))return;
  // A local time without an explicit zone is a spreadsheet wall-clock time.
  const date=new Date(day+(time??'T00:00:00')+(zone??'Z'));
  return Number.isFinite(date.getTime()) ? date : undefined;
}
const S_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const BUILTIN_FMT: Record<number, string> = {
  1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??',
  14: 'dd.mm.yyyy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'hh:mm', 21: 'hh:mm:ss', 22: 'dd.mm.yyyy hh:mm',
  45: 'mm:ss', 46: '[h]:mm:ss', 48: '##0.0E+0', 49: '@',
};

function kids(el: Element, name?: string): Element[] {
  const out: Element[] = [];
  for (let c = el.firstElementChild; c; c = c.nextElementSibling) if (!name || c.localName === name) out.push(c);
  return out;
}
const kid = (el: Element | null | undefined, name: string) => (el ? kids(el, name)[0] ?? null : null);
const indexedPalette = (
  '000000 ffffff ff0000 00ff00 0000ff ffff00 ff00ff 00ffff ' +
  '000000 ffffff ff0000 00ff00 0000ff ffff00 ff00ff 00ffff ' +
  '800000 008000 000080 808000 800080 008080 c0c0c0 808080 ' +
  '9999ff 993366 ffffcc ccffff 660066 ff8080 0066cc ccccff ' +
  '000080 ff00ff ffff00 00ffff 800080 800000 008080 0000ff ' +
  '00ccff ccffff ccffcc ffff99 99ccff ff99cc cc99ff ffcc99 ' +
  '3366ff 33cccc 99cc00 ffcc00 ff9900 ff6600 666699 969696 ' +
  '003366 339966 003300 333300 993300 993366 333399 333333'
).split(' ');

// Excel tints change HSL luminance while keeping hue and saturation.
function tinted(hex: string, tint: number) {
  const channels = [0, 2, 4].map(i => parseInt(hex.slice(i, i + 2), 16) / 255);
  const light = (Math.max(...channels) + Math.min(...channels)) / 2;
  const target = tint < 0 ? light * (1 + tint) : light + (1 - light) * tint;
  const scale = light === 0 || light === 1 ? 0 : Math.min(target, 1 - target) / Math.min(light, 1 - light);
  return channels.map(c => Math.round(255 * (target + (c - light) * scale)).toString(16).padStart(2, '0')).join('');
}

function colorReader(styles: Document | null, theme: Document | null) {
  const scheme = theme?.getElementsByTagNameNS('*', 'clrScheme')[0];
  const colors = ['lt1','dk1','lt2','dk2','accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink'].map(name => {
    const node = kid(scheme, name)?.firstElementChild;
    return node?.getAttribute(node.localName === 'sysClr' ? 'lastClr' : 'val');
  });
  const indexed = kid(kid(styles?.documentElement, 'colors'), 'indexedColors');
  const custom = indexed ? kids(indexed, 'rgbColor').map(c => c.getAttribute('rgb')) : [];
  return (e: Element | null): string | undefined => {
    if (!e) return undefined;
    let value = e.getAttribute('rgb');
    if (!value && e.hasAttribute('theme')) value = colors[Number(e.getAttribute('theme'))] ?? null;
    if (!value && e.hasAttribute('indexed')) {
      const index = Number(e.getAttribute('indexed'));
      value = custom[index] ?? indexedPalette[index];
    }
    if (!value || !/^(?:[0-9a-f]{2})?[0-9a-f]{6}$/i.test(value)) return undefined;
    const hex = value.slice(-6).toLowerCase();
    const tint = Number(e.getAttribute('tint'));
    return '#' + (tint && Math.abs(tint) <= 1 ? tinted(hex, tint) : hex);
  };
}

/** Formatowanie fragmentów tekstu w komórce – zapisujemy je bez zmian, dopóki tekst się nie zmieni. */
const richXml = (e: Element | null) => (e && kids(e).some((x) => x.namespaceURI === S_NS && kids(x, 'rPr').length)
  ? kids(e).filter((x) => x.namespaceURI === S_NS && (x.localName === 'r' || x.localName === 't')).map((x) => new XMLSerializer().serializeToString(x)).join('') : '');
export async function importXlsx(data: ArrayBuffer | Uint8Array): Promise<Workbook> {
  const zip = await PakerZip.loadAsync(data);
  const read = (p: string) => zip.file(p)?.async('string') ?? Promise.resolve(null);
  const parse = (s: string) => new DOMParser().parseFromString(s, 'application/xml');
  const wbXml = await read('xl/workbook.xml');
  if (!wbXml) throw new Error('To nie jest poprawny plik XLSX (brak xl/workbook.xml).');
  const wbDoc = parseOfficeXml(wbXml);
  const root = wbDoc.documentElement;
  const sheetLists = kids(root, 'sheets').filter(e => e.namespaceURI === S_NS);
  if (root.namespaceURI !== S_NS || root.localName !== 'workbook' || sheetLists.length !== 1)
    throw new Error('Uszkodzony plik XLSX (niepoprawna lista arkuszy).');
  const sheetEntries = kids(sheetLists[0], 'sheet').filter(e => e.namespaceURI === S_NS);
  const wbProperties = kids(root, 'workbookPr').filter(e => e.namespaceURI === S_NS);
  if (wbProperties.length > 1) throw new Error('Uszkodzony plik XLSX (powielone właściwości skoroszytu).');
  const macDates = ['1','true'].includes(wbProperties[0]?.getAttribute('date1904') ?? '');
  const rels = new Map<string, string>();
  const relXml = await read('xl/_rels/workbook.xml.rels');
  if (relXml) {
    const ids = new Set<string>();
    for (const r of officeRelationships(parseOfficeXml(relXml))) {
      const id = r.getAttribute('Id') ?? '';
      if (!id || ids.has(id)) throw new Error('Uszkodzony plik XLSX (niejednoznaczna relacja skoroszytu).');
      ids.add(id);
      if (r.getAttribute('TargetMode') === 'External') continue;
      rels.set(id, r.getAttribute('Target') ?? '');
    }
  }

  // wspólne napisy
  const shared: string[] = [], rich = new Map<number, string>();
  const ssXml = await read('xl/sharedStrings.xml');
  if (ssXml) {
    const ssRoot = parseOfficeXml(ssXml).documentElement;
    if (ssRoot.namespaceURI !== S_NS || ssRoot.localName !== 'sst')
      throw new Error('Uszkodzony plik XLSX (niepoprawna tabela tekstów).');
    for (const si of kids(ssRoot, 'si').filter(e => e.namespaceURI === S_NS)) {
      const runs = richXml(si); if (runs) rich.set(shared.length, runs);
      shared.push(richText(si));
    }
  }

  // style
  const xfs: Style[] = [], raws: RawStyle[] = [];
  const stXml = await read('xl/styles.xml');
  const sd = stXml ? parse(stXml) : null;
  const themePath = [...rels.values()].find(path => /(?:^|\/)theme\/[^/]+\.xml$/i.test(path)) ?? 'theme/theme1.xml';
  const theme = await read(themePath.startsWith('/') ? themePath.slice(1) : 'xl/' + themePath.replace(/^\.\//, ''));
  const rgb = colorReader(sd, theme ? parse(theme) : null);
  if (sd) {
    const numFmts = new Map<number, string>();
    const numberFormats = kids(sd.documentElement,'numFmts').find(e=>e.namespaceURI===S_NS);
    for (const n of numberFormats ? kids(numberFormats,'numFmt').filter(e=>e.namespaceURI===S_NS) : []) numFmts.set(parseInt(n.getAttribute('numFmtId') ?? '0', 10), n.getAttribute('formatCode') ?? '');
    const fonts = kids(kid(sd.documentElement, 'fonts') ?? sd.documentElement, 'font').map((f) => ({
      b: !!kid(f, 'b') && !['0','false','off'].includes(kid(f,'b')!.getAttribute('val') ?? ''),
      i: !!kid(f, 'i') && !['0','false','off'].includes(kid(f,'i')!.getAttribute('val') ?? ''),
      u: !!kid(f, 'u') && kid(f, 'u')!.getAttribute('val') !== 'none',
      color: rgb(kid(f, 'color')),
      name: kid(f, 'name')?.getAttribute('val') ?? undefined,
      sz: parseFloat(kid(f, 'sz')?.getAttribute('val') ?? '') || undefined,
    }));
    const borders = kids(kid(sd.documentElement, 'borders') ?? sd.documentElement, 'border').map((b) => {
      let bd = '', bw: Style['bw'], bc: string | undefined;
      for (const [ch, n] of [['l', 'left'], ['r', 'right'], ['t', 'top'], ['b', 'bottom']] as const) {
        const side = kid(b, n), st = side?.getAttribute('style');
        if (!side || !st || st === 'none') continue;
        bd += ch;
        if (st === 'thick') bw = 'thick'; else if (/^medium/.test(st)) bw ??= 'medium';
        const col = rgb(kid(side, 'color')); if (col && col !== '#000000') bc = col;
      }
      return { bd, bw, bc };
    });
    const nodes = (list: string, one: string) => kids(kid(sd.documentElement, list) ?? sd.documentElement, one);
    const fontEls = nodes('fonts', 'font'), borderEls = nodes('borders', 'border'), fillEls = nodes('fills', 'fill');
    const fills = kids(kid(sd.documentElement, 'fills') ?? sd.documentElement, 'fill').map((f) => {
      const pf = kid(f, 'patternFill');
      return pf && pf.getAttribute('patternType') === 'solid' ? rgb(kid(pf, 'fgColor')) : undefined;
    });
    const baseStyles = kid(sd.documentElement, 'cellStyleXfs');
    const bases = baseStyles ? kids(baseStyles, 'xf') : [];
    const cx = kid(sd.documentElement, 'cellXfs');
    for (const xf of kids(cx ?? sd.documentElement, 'xf')) {
      const st: Style = {};
      const base = xf.hasAttribute('xfId') ? bases[Number(xf.getAttribute('xfId'))] : undefined;
      const inherit = (name: string) => base && ['0','false'].includes(xf.getAttribute('apply' + name) ?? '');
      const component = (name: string, attr: string) =>
        Number((inherit(name) ? null : xf.getAttribute(attr)) ?? base?.getAttribute(attr) ?? 0);
      const f = fonts[component('Font', 'fontId')];
      if (f?.b) st.b = true; if (f?.i) st.i = true; if (f?.u) st.u = true;
      if (f?.color && f.color !== '#000000') st.color = f.color;
      if (f?.name && f.name !== 'Calibri') st.font = f.name;
      if (f?.sz && f.sz !== 11) st.size = f.sz;
      const bdr = borders[component('Border', 'borderId')]; if (bdr?.bd) { st.bd = bdr.bd; if (bdr.bw) st.bw = bdr.bw; if (bdr.bc) st.bc = bdr.bc; }
      const alEl = (inherit('Alignment') ? null : kid(xf, 'alignment')) ?? kid(base, 'alignment');
      const vv = alEl?.getAttribute('vertical'); if (vv === 'top') st.va = 'top'; else if (vv === 'center') st.va = 'middle'; else if (vv === 'bottom' && alEl?.hasAttribute('vertical')) st.va = 'bottom';
      if (alEl?.getAttribute('wrapText') === '1' || alEl?.getAttribute('wrapText') === 'true') st.wrap = true;
      const bg = fills[component('Fill', 'fillId')];
      if (bg) st.bg = bg;
      const id = component('NumberFormat', 'numFmtId');
      const code = numFmts.get(id) ?? BUILTIN_FMT[id];
      if (code && code !== 'General') st.fmt = code;
      const al = alEl?.getAttribute('horizontal');
      if (al === 'center') st.align = 'center'; else if (al === 'right') st.align = 'right'; else if (al === 'left') st.align = 'left';
      readStyleExtras(st, xf, fontEls[component('Font', 'fontId')], borderEls[component('Border', 'borderId')], fillEls[component('Fill', 'fillId')], alEl, raws);
      xfs.push(st);
    }
  }
  const styleOf = (idx: number): Style | undefined => {
    const s = xfs[idx];
    return s && Object.keys(s).length ? { ...s } : undefined;
  };

  const nameLists = kids(root, 'definedNames').filter(e => e.namespaceURI === S_NS);
  if (nameLists.length > 1) throw new Error('Uszkodzony plik XLSX (powielona lista nazw).');
  const names = nameLists.length ? kids(nameLists[0], 'definedName').filter(e => e.namespaceURI === S_NS) : [];
  const wb: Workbook = { sheets: [] };
  if (raws.length) wb.raws = raws;
  if (theme) {
    wb.theme = theme;
    const ac = [4, 5, 6, 7, 8, 9].map((i) => { const e = parse(`<c xmlns="${S_NS}" theme="${i}"/>`).documentElement; return rgb(e); });
    if (ac.every((c): c is string => !!c)) wb.accents = ac;
  }
  const ctDoc = parse((await read('[Content_Types].xml')) ?? '<Types/>');
  const contentType = (p: string) => Array.from(ctDoc.getElementsByTagName('Override')).find((o) => o.getAttribute('PartName') === '/' + p)?.getAttribute('ContentType') ?? 'application/xml';
  // wykresy nowego typu (cx) odwołują się do ukrytych nazw _xlchart.* ze skoroszytu
  const chartNames = names.map((d) => ({ name: d.getAttribute('name') ?? '', ref: d.textContent ?? '' })).filter((d) => d.name.startsWith('_xlchart.'));
  if (chartNames.length) wb.chartNames = chartNames;
  const userNames = names.filter((d) => !['1','true'].includes(d.getAttribute('hidden') ?? '') && !d.hasAttribute('localSheetId')).map((d) => ({ name: d.getAttribute('name') ?? '', ref: (d.textContent ?? '').trim() })).filter((d) => d.name && !/^_xlnm\./i.test(d.name) && !/^_xlchart\./i.test(d.name) && (d.ref==='#REF!' || /^((?:'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_ .]*)!)?\$?[A-Za-z]{1,3}\$?\d+(:\$?[A-Za-z]{1,3}\$?\d+)?$/u.test(d.ref)));
  const areas = new Map<number,string>();
  for (const d of names) {
    if (d.getAttribute('name')?.toLowerCase() !== '_xlnm.print_area' || !d.hasAttribute('localSheetId')) continue;
    const id = d.getAttribute('localSheetId')!;
    if (/^\d+$/.test(id)) areas.set(Number(id),d.textContent ?? '');
  }
  if (userNames.length) wb.names = userNames;
  try { await readBookSlicers(zip, root, wb, contentType); } catch { /* fragmentatory opcjonalne */ }
  const seenSheetParts = new Set<string>();
  for (const sEl of sheetEntries) {
    const name = sEl.getAttribute('name') ?? `Arkusz${wb.sheets.length + 1}`;
    const rid = sEl.getAttributeNS(R_NS, 'id') ?? sEl.getAttribute('r:id') ?? '';
    let target = internalPartPath('xl/workbook.xml', rels.get(rid) ?? '');
    if (!rid || !target) throw new Error('Uszkodzony plik XLSX (brak pliku arkusza).');
    if (!zip.file(target)) {
      try { target = decodeURIComponent(target); } catch { /* retain original path */ }
    }
    const xml = await read(target);
    if (!xml) throw new Error('Uszkodzony plik XLSX (brak pliku arkusza).');
    if (seenSheetParts.has(target)) throw new Error('Uszkodzony plik XLSX (powielony plik arkusza).');
    seenSheetParts.add(target);
    const sh = newSheet(name);
    const state = sEl.getAttribute('state');
    if (state === 'hidden' || state === 'veryHidden') sh.visibility = state;
    const ranges = areas.get(wb.sheets.length);
    if (ranges !== undefined) sh.printAreas = readAreas(ranges,name);
    sh.origName = name;
    if (wb.slicers) sh.tabId = sEl.getAttribute('sheetId') ?? undefined;
    wb.sheets.push(sh);
    const doc = parseOfficeXml(xml);
    const sheetRoot = doc.documentElement;
    // Chartsheets were previously represented as empty sheets; do not silently
    // accept a wrong root or an ambiguous/missing data section in a worksheet.
    if (sheetRoot.namespaceURI !== S_NS || !['worksheet','chartsheet'].includes(sheetRoot.localName))
      throw new Error('Uszkodzony plik XLSX (niepoprawny arkusz).');
    const sheetPr = kids(sheetRoot,'sheetPr').find(e=>e.namespaceURI===S_NS);
    const color = rgb(sheetPr && kids(sheetPr,'tabColor').find(e=>e.namespaceURI===S_NS) || null);
    if(validTabColor(color)) sh.tabColor=color.toUpperCase();
    const dataSections = kids(sheetRoot, 'sheetData').filter(e => e.namespaceURI === S_NS);
    if (sheetRoot.localName === 'worksheet' && dataSections.length !== 1)
      throw new Error('Uszkodzony plik XLSX (niepoprawne dane arkusza).');
    const columnStyles = new Map<number,string>();
    const colGroups = kids(sheetRoot,'cols').filter(e=>e.namespaceURI===S_NS);
    for (const col of colGroups.flatMap(g=>kids(g,'col').filter(e=>e.namespaceURI===S_NS))) {
      const w = dimensionPx(col.getAttribute('width'),7,5);
      const min=Number(col.getAttribute('min')), rawMax=Number(col.getAttribute('max'));
      if(!Number.isSafeInteger(min)||!Number.isSafeInteger(rawMax)||min<1||rawMax<min||min>16384)continue;
      const max=Math.min(rawMax,16384);
      const style = col.getAttribute('style');
      if (style) for (let c=min;c<=max;c++) columnStyles.set(c-1,style);
      if (col.getAttribute('hidden') === '1' || col.getAttribute('hidden') === 'true') for (let c = min; c <= max; c++) (sh.hiddenCols ??= {})[c - 1] = true;
      if (w === undefined) continue;
      for (let c = min; c <= max; c++) sh.colW[c - 1] = w;
    }
    let nextRow = 0;
    const sheetCells: Element[] = [];
    const seenCells = new Set<string>();
    for (const row of (dataSections.length === 1 ? kids(dataSections[0], 'row').filter(e => e.namespaceURI === S_NS) : [])) {
      const rawRow = row.getAttribute('r');
      const entries=kids(row,'c').filter(e=>e.namespaceURI===S_NS);
      // The row index is optional. If a cell explicitly identifies the row,
      // use that coordinate for heights, visibility and implicit cell addresses.
      const firstAddress=entries.find(cell=>cell.hasAttribute('r'))?.getAttribute('r');
      const inferred=firstAddress!=null?parseAddr(firstAddress)?.r:undefined;
      const rr = rawRow === null ? inferred??nextRow : Number(rawRow)-1;
      if ((rawRow !== null && !/^\d+$/.test(rawRow)) || !Number.isSafeInteger(rr) || rr < 0 || rr >= 1048576)
        throw new Error('Uszkodzony plik XLSX (niepoprawny numer wiersza).');
      nextRow = rr+1;
      let nextCol = 0;
      for (const cell of entries) {
        if (!cell.hasAttribute('r')) cell.setAttribute('r',addr(rr,nextCol));
        const loc = parseAddr(cell.getAttribute('r') ?? '');
        if (!loc || loc.r!==rr) throw new Error('Uszkodzony plik XLSX (niepoprawny adres komórki lub wiersza).');
        const cellKey = key(loc.r, loc.c);
        if (seenCells.has(cellKey)) throw new Error('Uszkodzony plik XLSX (powielona komórka).');
        seenCells.add(cellKey);
        nextCol = loc.c+1;
        const rowStyle = ['0','false'].includes(row.getAttribute('customFormat')??'') ? null : row.getAttribute('s');
        const style = rowStyle ?? columnStyles.get(loc.c);
        if (!cell.hasAttribute('s') && style) cell.setAttribute('s',style);
        sheetCells.push(cell);
      }
      const ht = dimensionPx(row.getAttribute('ht'),96/72);
      if (ht !== undefined && !['0', 'false'].includes(row.getAttribute('customHeight') ?? '')) (sh.rowH ??= {})[rr] = ht;
      if (row.getAttribute('hidden') === '1' || row.getAttribute('hidden') === 'true') (sh.hidden ??= {})[rr] = true;
    }
    try { readSparks(doc, sh); } catch { /* opcjonalne */ }
    const protections = kids(sheetRoot, 'sheetProtection').filter(e => e.namespaceURI === S_NS);
    if (protections.length > 1) throw new Error('Uszkodzony plik XLSX (powielona ochrona arkusza).');
    const sp = protections[0];
    if (sp && ['1', 'true'].includes(sp.getAttribute('sheet') ?? '')) sh.protect = true;
    const views = kids(sheetRoot,'sheetViews').find(e=>e.namespaceURI===S_NS);
    const primaryView = views && kids(views,'sheetView').find(e=>e.namespaceURI===S_NS);
    if(primaryView && ['0','false'].includes(primaryView.getAttribute('showGridLines')??'')) sh.showGridLines=false;
    const pane = primaryView && kids(primaryView,'pane').find(e=>e.namespaceURI===S_NS);
    if (pane && pane.getAttribute('state')?.startsWith('frozen')) {
      const fr=frozenCount(pane.getAttribute('ySplit'),MAX_ROWS), fc=frozenCount(pane.getAttribute('xSplit'),MAX_COLS);
      if (fr || fc) sh.freeze = { rows: fr, cols: fc };
    }
    try { readRules(doc, stXml ? parse(stXml) : null, sh, ruleTaker(sh, sheetRoot, rgb)); } catch { /* reguły opcjonalne */ }
    try { await readSheetCharts(zip, target, doc, sh); } catch { /* uszkodzony wykres nie blokuje otwarcia */ }
    const mergeLists = kids(sheetRoot, 'mergeCells').filter(e => e.namespaceURI === S_NS);
    if (mergeLists.length > 1) throw new Error('Uszkodzony plik XLSX (powielona lista scaleń).');
    for (const m of mergeLists.length ? kids(mergeLists[0], 'mergeCell').filter(e => e.namespaceURI === S_NS) : []) {
      const [a, b] = (m.getAttribute('ref') ?? '').split(':').map((x) => parseAddr(x));
      if (a && b) sh.merges.push({ r1: a.r, c1: a.c, r2: b.r, c2: b.c });
    }
    const sharedF = new Map<string, { f: string; r: number; c: number }>();
    const arrayRefs: {ref:string;r:number;c:number}[] = [];
    // notatki (comments)
    const cmts = new Map<string, string>();
    try {
      const dir = target.slice(0, target.lastIndexOf('/') + 1), base = target.slice(target.lastIndexOf('/') + 1);
      const rx = await read(`${dir}_rels/${base}.rels`);
      if (rx) for (const rel of Array.from(parse(rx).getElementsByTagName('Relationship'))) {
        if (!(rel.getAttribute('Type') ?? '').endsWith('/comments')) continue;
        let t = rel.getAttribute('Target') ?? ''; t = t.startsWith('/') ? t.slice(1) : (dir + t).split('/').reduce<string[]>((a, p) => { if (p === '..') a.pop(); else if (p !== '.') a.push(p); return a; }, []).join('/');
        const cx = await read(t); if (!cx) continue;
        for (const cm of Array.from(parse(cx).getElementsByTagNameNS(S_NS, 'comment'))) {
          const txt = richText(cm);
          if (txt) cmts.set(cm.getAttribute('ref') ?? '', txt);
        }
      }
    } catch { /* notatki opcjonalne */ }
    const cellPart = (el: Element, name: string) => {
      const parts = kids(el, name).filter(n => n.namespaceURI === S_NS);
      if (parts.length > 1) throw new Error('Uszkodzony plik XLSX (niejednoznaczna zawartość komórki).');
      return parts[0] ?? null;
    };
    for (const cell of sheetCells) {
      const f = cellPart(cell,'f');
      if (f?.getAttribute('t') !== 'shared' || !f.textContent) continue;
      const loc = parseAddr(cell.getAttribute('r')!);
      const si = f.getAttribute('si') ?? '';
      if (!/^\d+$/.test(si) || !loc || sharedF.has(si))
        throw new Error('Uszkodzony plik XLSX (niejednoznaczna formuła współdzielona).');
      sharedF.set(si, {f:f.textContent,...loc});
    }
    for (const cEl of sheetCells) {
      const a = parseAddr(cEl.getAttribute('r') ?? '');
      if (!a) continue;
      const t = cEl.getAttribute('t');
      const vEl = cellPart(cEl, 'v');
      const fEl = cellPart(cEl, 'f');
      const cell: Cell = {};
      const st = styleOf(parseInt(cEl.getAttribute('s') ?? '0', 10));
      if (st) cell.s = st;
      let val: Cell['v'];
      if (t === 's') {
        if (vEl) {
          const index = (vEl.textContent ?? '').trim();
          if (!/^\d+$/.test(index) || !Number.isSafeInteger(Number(index)) || Number(index) >= shared.length)
            throw new Error('Uszkodzony plik XLSX (niepoprawny indeks tekstu).');
          val = shared[Number(index)];
          const x = rich.get(Number(index)); if (x && !fEl) cell.rich = { t: val, x };
        }
      }
      else if (t === 'inlineStr') { val = richText(cEl); const x = richXml(kid(cEl, 'is')); if (x) cell.rich = { t: val, x }; }
      else if (t === 'b') {
        const raw=vEl?.textContent?.trim();
        val=raw==='1'||raw==='true'?true:raw==='0'||raw==='false'?false:raw||undefined;
      }
      else if (t === 'str') val = decodeString(vEl?.textContent ?? '');
      else if (t === 'e') {
        // A formula's cached error is recomputed; a standalone error itself is data.
        if(!fEl&&vEl?.textContent?.trim()){
          const raw=vEl.textContent.trim(),code=internalErrorCode(raw);
          val=code??raw;if(code)cell.error=true;
        }
      }
      else if (t === 'd' && vEl?.textContent) {
        const iso = vEl.textContent.trim();
        const date = isoCellDate(iso);
        if (date) {
          val = dateToSerial(date);
          cell.s = {...st,fmt:st?.fmt ?? (/T/i.test(iso) ? 'dd.mm.yyyy hh:mm:ss' : 'dd.mm.yyyy')};
        } else val = iso;
      } else if (vEl?.textContent?.trim()) {
        const raw=vEl.textContent.trim();
        const number=(t===null||t==='n')&&/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(raw)?Number(raw):NaN;
        const fmt = parseFmt(st?.fmt);
        const tokens=fmt.date.replace(/"[^"]*"|\\./g,'');
        // A month-only display is still a calendar date, unlike elapsed
        // durations or minutes paired with a time token.
        const calendar=fmt.kind==='date' && (/[dy]/i.test(tokens)||(/m/i.test(tokens)&&!/[hs]|\[(?:hh?|mm?|ss?)\]/i.test(tokens)));
        val = !Number.isFinite(number) ? vEl.textContent :
          macDates && calendar ? number + 1462 : number;
      }
      if (val !== undefined) cell.v = val;
      if (fEl) {
        let f = fEl.textContent ?? '';
        if (fEl.getAttribute('t') === 'shared') {
          const si = fEl.getAttribute('si') ?? '';
          if (!f) {
            const m = sharedF.get(si);
            if (!m) throw new Error('Uszkodzony plik XLSX (brak formuły współdzielonej).');
            f = shiftFormula(m.f, a.r - m.r, a.c - m.c);
          }
        }
        f = f.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'|[\p{L}_][\p{L}\p{N}_.]*!|_xlfn\.(?:_xlws\.)?|_xlpm\./giu,
          part => part.startsWith('"') || part.startsWith("'") || part.endsWith('!') ? part : '');
        if (f) cell.f = f;
        if (f && ARRAY_FN.test(f) && fEl.getAttribute('t') === 'array' && fEl.getAttribute('ref')) arrayRefs.push({ref:fEl.getAttribute('ref')!,r:a.r,c:a.c});
      }
      if (cell.v !== undefined || cell.f !== undefined || cell.s) sh.cells[key(a.r, a.c)] = cell;
    }
    // Distinguish an ordinary single-value AutoFilter from manual hiding.
    // Other filter types are not reinterpreted; their row visibility stays intact.
    const auto=kids(sheetRoot,'autoFilter').filter(e=>e.namespaceURI===S_NS);
    if(auto.length===1){
      const parts=(auto[0].getAttribute('ref')??'').split(':'),a=parseAddr(parts[0]),b=parts.length===2?parseAddr(parts[1]):null;
      const fields=kids(auto[0],'filterColumn').filter(e=>e.namespaceURI===S_NS);
      if(a&&b&&b.r>a.r&&b.c>=a.c&&fields.length===1){
        const id=fields[0].getAttribute('colId')??'',offset=/^\d+$/.test(id)?Number(id):NaN,c=a.c+offset;
        const fs=kids(fields[0],'filters').filter(e=>e.namespaceURI===S_NS);
        if(Number.isSafeInteger(c)&&c<=b.c&&fs.length===1){
          const entries=kids(fs[0]).filter(e=>e.namespaceURI===S_NS);
          const blank=['1','true'].includes(fs[0].getAttribute('blank')??'');
          const val=entries.length===1&&entries[0].localName==='filter'&&!blank?entries[0].getAttribute('val'):blank&&!entries.length?'':null;
          if(val!==null){
            const value=decodeString(val);
            sh.filter={r1:a.r,r2:b.r,c,value};
            for(const raw of Object.keys(sh.hidden??{})){
              const r=Number(raw);if(r<=a.r||r>b.r)continue;
              const cell=sh.cells[key(r,c)];
              if(cell?.f!==undefined&&cell.v===undefined)continue; // unknown formula cache
              if(filterValue(cell?.v).toLowerCase()!==value.toLowerCase()){
                (sh.filterHidden??={})[r]=true;delete sh.hidden![r];
              }
            }
            if(sh.hidden&&!Object.keys(sh.hidden).length)delete sh.hidden;
          }
        }
      }
    }
    try { await readSheetExtras(zip, target, sheetRoot, sh, wb, contentType); await readSheetSlicers(zip, target, sheetRoot, sh, wb, contentType); } catch (e) { if ((wb.lost ??= []).indexOf('niektóre ustawienia arkusza') < 0) wb.lost.push('niektóre ustawienia arkusza'); void e; }
    for (const [ref, txt] of cmts) { const a = parseAddr(ref); if (!a) continue; const k = key(a.r, a.c); (sh.cells[k] ??= {}).note = txt; }
    // zbuforowane wartości rozlanej tablicy usuwamy – silnik rozleje je sam
    // Only explicitly declared, correctly anchored array ranges may discard caches.
    const arrayAreas = arrayRefs.flatMap(({ref,r,c})=>{
      const pair=ref.split(':');
      if(pair.length!==2)return [];
      const [p,q]=pair.map(z=>parseAddr(z));
      return p&&q&&p.r===r&&p.c===c&&q.r>=r&&q.c>=c&&(q.r-r+1)*(q.c-c+1)<=2097152?[{p,q}]:[];
    });
    const clearCache=(k:string)=>{
      const ce=sh.cells[k];
      if(!ce||ce.f!==undefined||ce.v===undefined)return;
      if(ce.s||ce.note){delete ce.v;delete ce.error;}else delete sh.cells[k];
    };
    // Small ranges use direct lookups; large ranges scan only occupied keys.
    // Reject metadata beyond the evaluator's supported array size.
    const large=arrayAreas.filter(({p,q})=>(q.r-p.r+1)*(q.c-p.c+1)>1024);
    for(const {p,q} of arrayAreas){
      if((q.r-p.r+1)*(q.c-p.c+1)>1024)continue;
      for(let r=p.r;r<=q.r;r++)for(let c=p.c;c<=q.c;c++)
        if(r!==p.r||c!==p.c)clearCache(key(r,c));
    }
    if(large.length)for(const k of Object.keys(sh.cells)){
      const [r,c]=k.split(',').map(Number);
      if(large.some(({p,q})=>r>=p.r&&r<=q.r&&c>=p.c&&c<=q.c&&(r!==p.r||c!==p.c)))clearCache(k);
    }
  }
  if (!wb.sheets.length) wb.sheets.push(newSheet('Arkusz1'));
  const pc = kid(root, 'pivotCaches');
  for (const e of pc ? kids(pc, 'pivotCache') : []) {
    const path = internalPartPath('xl/workbook.xml', rels.get(e.getAttributeNS(R_NS, 'id') ?? '') ?? '');
    if (path && wb.parts?.[path]) (wb.caches ??= []).push({ id: e.getAttribute('cacheId') ?? '0', path });
  }
  readNames(wb, names, new Set(userNames.map((n) => n.name)));
  if ([...rels.values()].some((t) => /externalLinks\//.test(t))) (wb.lost ??= []).push('połączenia z innymi plikami');
  return wb;
}

// ======================= eksport =======================
const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
function sparkXml(sh: Sheet): string {
  if (!sh.spark?.length) return '';
  const groups = new Map<string, Sparkline[]>();
  for (const g of sh.spark) { const k = g.type + g.color; groups.set(k, [...(groups.get(k) ?? []), g]); }
  const q = "'" + sh.name.replace(/'/g, "''") + "'!";
  const body = [...groups.values()].map((gs) => `<x14:sparklineGroup${gs[0].type === 'column' ? ' type="column"' : ' lineWeight="1.25"'} displayEmptyCellsAs="gap"><x14:colorSeries rgb="FF${gs[0].color.replace('#', '').toUpperCase()}"/><x14:sparklines>` +
    gs.map((g) => `<x14:sparkline><xm:f>${esc(q + addr(g.src.r1, g.src.c1) + (g.src.r1 === g.src.r2 && g.src.c1 === g.src.c2 ? '' : ':' + addr(g.src.r2, g.src.c2)))}</xm:f><xm:sqref>${addr(g.r1, g.c1)}</xm:sqref></x14:sparkline>`).join('') + '</x14:sparklines></x14:sparklineGroup>').join('');
  return `<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="${X14}"><x14:sparklineGroups xmlns:xm="${XM}">${body}</x14:sparklineGroups></ext>`;
}
const extLst = (x: string) => (x ? `<extLst>${x}</extLst>` : '');
const formatPr = (sh: Sheet) => {
  const max = (o?: Record<number, number>) => Math.max(0, ...Object.values(o ?? {})), a: Record<string, string> = { defaultRowHeight: '15', ...sh.fmtA };
  if (max(sh.rowO)) a.outlineLevelRow = String(max(sh.rowO)); if (max(sh.colO)) a.outlineLevelCol = String(max(sh.colO));
  return `<sheetFormatPr${Object.entries(a).map(([k, v]) => ` ${k}="${esc(v)}"`).join('')}/>`;
};
function readSparks(doc: Document, sh: Sheet) {
  for (const g of Array.from(doc.getElementsByTagNameNS(X14, 'sparklineGroup'))) {
    const type = g.getAttribute('type') === 'column' ? 'column' : 'line';
    const rgb = g.getElementsByTagNameNS(X14, 'colorSeries')[0]?.getAttribute('rgb');
    const color = rgb && rgb.length === 8 ? '#' + rgb.slice(2).toLowerCase() : '#2b6cb0';
    for (const s of Array.from(g.getElementsByTagNameNS(X14, 'sparkline'))) {
      const f = s.getElementsByTagNameNS(XM, 'f')[0]?.textContent ?? '', sq = s.getElementsByTagNameNS(XM, 'sqref')[0]?.textContent ?? '';
      const m = /!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/.exec(f);
      const t = parseAddr(sq.split(':')[0]); if (!m || !t) continue;
      const a = parseAddr(m[1] + m[2]), b = parseAddr((m[3] ?? m[1]) + (m[4] ?? m[2])); if (!a || !b) continue;
      (sh.spark ??= []).push({ r1: t.r, c1: t.c, r2: t.r, c2: t.c, type, color, src: { r1: Math.min(a.r, b.r), c1: Math.min(a.c, b.c), r2: Math.max(a.r, b.r), c2: Math.max(a.c, b.c) } });
    }
  }
}

export async function exportXlsx(wb: Workbook): Promise<Uint8Array> {
  if (wb.sheets.some((s) => s.tables?.length)) { wb = JSON.parse(JSON.stringify(wb)) as Workbook; syncTables(wb); }
  const ev = new Evaluator(wb);
  // rejestry stylów
  const fonts: string[] = ['<font><sz val="11"/><name val="Calibri"/></font>'];
  const fills: string[] = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'];
  const numFmts = new Map<string, number>();
  const xfs: string[] = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
  const xfKey = new Map<string, number>([['', 0]]);
  const fontIdx = new Map<string, number>(), fillIdx = new Map<string, number>(), borderIdx = new Map<string, number>();
  const borders: string[] = ['<border><left/><right/><top/><bottom/><diagonal/></border>'];
  const BUILTIN_REV: Record<string, number> = { '0': 1, '0.00': 2, '#,##0': 3, '#,##0.00': 4, '0%': 9, '0.00%': 10, '# ?/?':12, '# ??/??':13, 'd-mmm-yy':15, 'd-mmm':16, 'mmm-yy':17, '##0.0E+0':48, '@': 49 };

  const styleId = (s?: Style): number => {
    if (!s) return 0;
    const k = JSON.stringify([s.b, s.i, s.u, s.color, s.bg, s.align, s.fmt, s.font, s.size, s.bd, s.bw, s.bc, s.va, s.wrap, s.strike, s.indent, s.rot, s.raw]);
    const raw: RawStyle = (s.raw !== undefined && wb.raws?.[s.raw]) || {};
    const hit = xfKey.get(k);
    if (hit !== undefined) return hit;
    let fid = 0;
    if (s.b || s.i || s.u || s.color || s.font || s.size || s.strike || raw.font) {
      const rf = raw.font ? (s.u ? raw.font : raw.font.replace(/<u\b[^>]*\/>/g, '')) : '', ru = /<u\b/.test(rf) ? rf.match(/<u\b[^>]*\/>/)![0] : '', rv = rf.replace(ru, '');
      const fk = `${s.b}|${s.i}|${s.u}|${s.color}|${s.font}|${s.size}|${s.strike}|${rf}`;
      if (!fontIdx.has(fk)) {
        fontIdx.set(fk, fonts.length);
        fonts.push(`<font>${s.b ? '<b/>' : ''}${s.i ? '<i/>' : ''}${s.strike ? '<strike/>' : ''}${rv}${ru || (s.u ? '<u/>' : '')}<sz val="${s.size ?? 11}"/>${s.color ? `<color rgb="FF${s.color.slice(1).toUpperCase()}"/>` : ''}<name val="${esc(s.font ?? 'Calibri')}"/></font>`);
      }
      fid = fontIdx.get(fk)!;
    }
    let fl = 0;
    if (raw.fill && raw.fillKey === (s.bg ?? '')) {
      if (!fillIdx.has(raw.fill)) { fillIdx.set(raw.fill, fills.length); fills.push(raw.fill); }
      fl = fillIdx.get(raw.fill)!;
    } else if (s.bg) {
      if (!fillIdx.has(s.bg)) { fillIdx.set(s.bg, fills.length); fills.push(`<fill><patternFill patternType="solid"><fgColor rgb="FF${s.bg.slice(1).toUpperCase()}"/><bgColor indexed="64"/></patternFill></fill>`); }
      fl = fillIdx.get(s.bg)!;
    }
    let nf = 0;
    if (s.fmt && s.fmt !== 'General') {
      nf = BUILTIN_REV[s.fmt] ?? 0;
      if (!nf) { if (!numFmts.has(s.fmt)) numFmts.set(s.fmt, 164 + numFmts.size); nf = numFmts.get(s.fmt)!; }
    }
    let bi = 0;
    if (raw.border && raw.borderKey === borderKey(s)) {
      if (!borderIdx.has(raw.border)) { borderIdx.set(raw.border, borders.length); borders.push(raw.border); }
      bi = borderIdx.get(raw.border)!;
    } else if (s.bd) {
      const bk = `${s.bd}|${s.bw ?? ''}|${s.bc ?? ''}`;
      if (!borderIdx.has(bk)) {
        const side = (ch: string, n: string) => (s.bd!.includes(ch) ? `<${n} style="${s.bw ?? 'thin'}">${s.bc ? `<color rgb="FF${s.bc.slice(1).toUpperCase()}"/>` : '<color auto="1"/>'}</${n}>` : `<${n}/>`);
        borderIdx.set(bk, borders.length); borders.push(`<border>${side('l', 'left')}${side('r', 'right')}${side('t', 'top')}${side('b', 'bottom')}<diagonal/></border>`);
      }
      bi = borderIdx.get(bk)!;
    }
    const ra = Object.entries(raw.align ?? {}).filter(([k]) => k !== 'horizontal' || !s.align).map(([k, v]) => `${k}="${esc(v)}"`);
    const av = [s.align ? `horizontal="${s.align}"` : '', s.indent ? `indent="${s.indent}"` : '', s.rot ? `textRotation="${s.rot}"` : '', ...ra, s.va ? `vertical="${s.va === 'middle' ? 'center' : s.va}"` : '', s.wrap ? 'wrapText="1"' : ''].filter(Boolean).join(' ');
    const align = av ? `<alignment ${av}/>` : '';
    xfs.push(`<xf numFmtId="${nf}" fontId="${fid}" fillId="${fl}" borderId="${bi}" xfId="0"${nf ? ' applyNumberFormat="1"' : ''}${fid ? ' applyFont="1"' : ''}${fl ? ' applyFill="1"' : ''}${bi ? ' applyBorder="1"' : ''}${align ? ' applyAlignment="1"' : ''}${raw.prot ? ' applyProtection="1"' : ''}${align || raw.prot ? '>' + align + (raw.prot ?? '') + '</xf>' : '/>'}`);
    xfKey.set(k, xfs.length - 1);
    return xfs.length - 1;
  };

  const sst: string[] = [];
  const sstIdx = new Map<string, number>();
  const richOf = (x: string) => { const k = '\u0000' + x; let i = sstIdx.get(k); if (i === undefined) { i = sst.length; sst.push(k); sstIdx.set(k, i); } return i; };
  const sstOf = (s: string) => { let i = sstIdx.get(s); if (i === undefined) { i = sst.length; sst.push(s); sstIdx.set(s, i); } return i; };

  const chartCounter = { chart: 0, drawing: 0, media: 0 }; const chartCt: string[] = []; const chartZip = new PakerZip(); const hasDrawing: boolean[] = [];
  const rules = writeRules(wb.sheets, extraRulesXml, extraValidationXml), linkRels: string[][] = wb.sheets.map(() => []);
  const keep = { n: 0 }, slicers = planSlicers(wb);
  const selectedSheet = Math.max(0,wb.sheets.findIndex(s=>!s.visibility));
  const renames = new Map(wb.sheets.filter((s) => s.origName && s.origName !== s.name).map((s) => [s.origName!, s.name]));
  const sheetXmls = wb.sheets.map((sh, si) => {
    hasDrawing[si] = writeSheetCharts(chartZip, slicers ? { ...sh, foreign: sh.foreign?.filter(slicers.shape) } : sh, si, (r, c) => ev.value(si, r, c), chartCounter, chartCt, keep, renames);
    const byRow = new Map<number, [number, Cell][]>();
    const arrRef = new Map<string, string>();
    const allCells: [string, Cell][] = Object.entries(sh.cells);
    for (const [k, cell] of Object.entries(sh.cells)) {
      if (cell.f === undefined) continue;
      const [r, c] = k.split(',').map(Number); const d = ev.arrayDims(si, r, c);
      if (d) arrRef.set(k, `${addr(r, c)}:${addr(r + d[0] - 1, c + d[1] - 1)}`);
    }
    const spill=ev.spillOf(si);
    for(const [k,v] of spill)if(!sh.cells[k])allCells.push([k,v===null||isErr(v)?{}:{v:v as Cell['v']}]);
    for (const [k, cell] of allCells) {
      const [r, c] = k.split(',').map(Number);
      if (!byRow.has(r)) byRow.set(r, []);
      byRow.get(r)!.push([c, cell]);
    }
    for (const r0 of Object.keys(sh.rowH ?? {}).concat(Object.keys(rowHiddenMap(sh) ?? {}), Object.keys(sh.rowO ?? {}))) if (!byRow.has(+r0)) byRow.set(+r0, []);
    const rows = [...byRow.keys()].sort((a, b) => a - b).map((r) => {
      const cells = byRow.get(r)!.sort((a, b) => a[0] - b[0]).map(([c, cell]) => {
        const ref = addr(r, c);
        const sAttr = cell.s ? ` s="${styleId(cell.s)}"` : '';
        if (cell.f !== undefined) {
          const v = ev.value(si, r, c);
          const aref = arrRef.get(key(r, c)); const ft = xlLet(cell.f.includes('[') ? structForFile(cell.f, sh, r, c) : cell.f).replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'|\b(PERCENTOF|CHOOSECOLS|CHOOSEROWS|HSTACK|VSTACK|TAKE|DROP|EXPAND|WRAPROWS|WRAPCOLS|TOCOL|TOROW|MUNIT|XMATCH|ARRAYTOTEXT|VALUETOTEXT|TEXTBEFORE|TEXTAFTER|TEXTSPLIT|SORTBY|FILTER|SORT|UNIQUE|SEQUENCE|RANDARRAY|ISOWEEKNUM|UNICHAR|UNICODE|ENCODEURL|ARABIC|BASE|DECIMAL|SHEET|SHEETS|ISFORMULA|FORMULATEXT|NUMBERVALUE|PERMUTATIONA|ACOTH|COTH|CSCH|SECH|BITAND|BITOR|BITXOR|BITLSHIFT|BITRSHIFT|CEILING\.MATH|FLOOR\.MATH|COVARIANCE\.S|COMBINA|BINOM\.DIST|BINOM\.DIST\.RANGE|BINOM\.INV|GAMMA|GAMMALN\.PRECISE|GAMMA\.DIST|GAMMA\.INV|CHISQ\.DIST|CHISQ\.DIST\.RT|CHISQ\.TEST|CHISQ\.INV|CHISQ\.INV\.RT|BETA\.DIST|BETA\.INV|T\.DIST|T\.DIST\.RT|T\.DIST\.2T|T\.INV|T\.INV\.2T|F\.DIST|F\.DIST\.RT|F\.INV|F\.INV\.RT|F\.TEST|T\.TEST|POISSON\.DIST|HYPGEOM\.DIST|NEGBINOM\.DIST|EXPON\.DIST|NORM\.DIST|NORM\.S\.DIST|NORM\.INV|NORM\.S\.INV|LOGNORM\.DIST|LOGNORM\.INV|WEIBULL\.DIST|CONFIDENCE\.NORM|CONFIDENCE\.T|SKEW\.P|Z\.TEST|ERF\.PRECISE|ERFC\.PRECISE|CEILING\.PRECISE|FLOOR\.PRECISE|ISO\.CEILING|RANK\.AVG|MODE\.MULT|RANK\.EQ|MODE\.SNGL|PERCENTILE\.INC|QUARTILE\.INC|COVARIANCE\.P|FORECAST\.LINEAR|PERCENTRANK\.INC|PERCENTRANK\.EXC|PERCENTILE\.EXC|QUARTILE\.EXC|IMSINH|IMCOSH|IMTAN|IMCOT|IMSEC|IMCSC|IMSECH|IMCSCH|WORKDAY\.INTL|NETWORKDAYS\.INTL)\(/gi,
            (token, fn: string | undefined) => !fn ? token : (/^(FILTER|SORT)$/i.test(fn) ? '_xlfn._xlws.' : '_xlfn.') + fn.toUpperCase() + '('); const f = aref ? `<f t="array" ref="${aref}">${esc(ft)}</f>` : `<f>${esc(ft)}</f>`;
          if (isErr(v)) return `<c r="${ref}"${sAttr} t="e">${f}<v>${esc(externalErrorCode(v.code))}</v></c>`;
          if (typeof v === 'string') return `<c r="${ref}"${sAttr} t="str">${f}<v>${encodeString(v)}</v></c>`;
          if (typeof v === 'boolean') return `<c r="${ref}"${sAttr} t="b">${f}<v>${v ? 1 : 0}</v></c>`;
          return `<c r="${ref}"${sAttr}>${f}${v === null ? '' : `<v>${v}</v>`}</c>`;
        }
        const spilled=spill.get(key(r,c));
        if(isErr(spilled))return `<c r="${ref}"${sAttr} t="e"><v>${esc(externalErrorCode(spilled.code))}</v></c>`;
        if(spill.has(key(r,c))&&spilled!==null&&spilled!==undefined)cell={...cell,v:spilled};
        if(cell.error&&typeof cell.v==='string')return `<c r="${ref}"${sAttr} t="e"><v>${esc(externalErrorCode(internalErrorCode(cell.v)??'#ARG!'))}</v></c>`;
        if (cell.v === undefined) return `<c r="${ref}"${sAttr}/>`;
        if (typeof cell.v === 'number') return `<c r="${ref}"${sAttr}><v>${cell.v}</v></c>`;
        if (typeof cell.v === 'boolean') return `<c r="${ref}"${sAttr} t="b"><v>${cell.v ? 1 : 0}</v></c>`;
        return `<c r="${ref}"${sAttr} t="s"><v>${cell.rich && cell.rich.t === cell.v ? richOf(cell.rich.x) : sstOf(cell.v)}</v></c>`;
      });
      const rowAttr = (sh.rowH?.[r] ? ` ht="${((sh.rowH[r] * 72) / 96).toFixed(2)}" customHeight="1"` : '') + (rowHidden(sh,r) ? ' hidden="1"' : '') + (sh.rowO?.[r] ? ` outlineLevel="${sh.rowO[r]}"` : '');
      return `<row r="${r + 1}"${rowAttr}>${cells.join('')}</row>`;
    });
    const colIdx = [...new Set([...Object.keys(sh.colW), ...Object.keys(sh.hiddenCols ?? {}), ...Object.keys(sh.colO ?? {})].map(Number))].sort((a, b) => a - b);
    const cols = colIdx.map((c) => `<col min="${c + 1}" max="${c + 1}" width="${(((sh.colW[c] ?? 96) - 5) / 7).toFixed(2)}" customWidth="1"${sh.hiddenCols?.[c] ? ' hidden="1"' : ''}${sh.colO?.[c] ? ` outlineLevel="${sh.colO[c]}"` : ''}/>`).join('');
    const merges = sh.merges.map((m: Merge) => `<mergeCell ref="${addr(m.r1, m.c1)}:${addr(m.r2, m.c2)}"/>`).join('');
    const freeze={rows:frozenCount(sh.freeze?.rows,MAX_ROWS),cols:frozenCount(sh.freeze?.cols,MAX_COLS)};
    const filter=sh.filter;
    const validFilter=filter&&[filter.r1,filter.r2,filter.c].every(Number.isSafeInteger)&&filter.r1>=0&&filter.r2>filter.r1&&filter.r2<1048576&&filter.c>=0&&filter.c<16384&&typeof filter.value==='string';
    const filterXml=validFilter&&filter?'<autoFilter ref="'+addr(filter.r1,filter.c)+':'+addr(filter.r2,filter.c)+'"><filterColumn colId="0">'+
      (filter.value===''?'<filters blank="1"/>':'<filters><filter val="'+encodeString(filter.value).replace(/\r/g,'&#13;').replace(/\n/g,'&#10;').replace(/\t/g,'&#9;')+'"/></filters>')+
      '</filterColumn></autoFilter>':'';
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="${S_NS}" xmlns:r="${R_NS}">` +
      sheetPrXml(sh, validTabColor(sh.tabColor) ? '<tabColor rgb="FF' + sh.tabColor.slice(1).toUpperCase() + '"/>' : '') +
      `<sheetViews><sheetView workbookViewId="0"${sh.showGridLines===false?' showGridLines="0"':''}${si === selectedSheet ? ' tabSelected="1"' : ''}>${freeze.rows || freeze.cols ? `<pane${freeze.cols ? ` xSplit="${freeze.cols}"` : ''}${freeze.rows ? ` ySplit="${freeze.rows}"` : ''} topLeftCell="${addr(freeze.rows, freeze.cols)}" activePane="${freeze.rows && freeze.cols ? 'bottomRight' : freeze.rows ? 'bottomLeft' : 'topRight'}" state="frozen"/>` : ''}</sheetView></sheetViews>${formatPr(sh)}` +
      (cols ? `<cols>${cols}</cols>` : '') + `<sheetData>${rows.join('')}</sheetData>` + (sh.protect ? (sh.protA ? `<sheetProtection${Object.entries(sh.protA).map(([k, v]) => ` ${k}="${esc(v)}"`).join('')}/>` : '<sheetProtection sheet="1" objects="1" scenarios="1"/>') : '') + (sheetFilterXml(sh) || filterXml) +
      (merges ? `<mergeCells count="${sh.merges.length}">${merges}</mergeCells>` : '') + rules.sheetXml[si] + pageXml(sh, linkRels[si]) + (hasDrawing[si] ? '<drawing r:id="rId1"/>' : '') + '<!--legacy--><!--tables-->' + extLst(sparkXml(sh) + ext14Xml(sh) + (slicers?.sheetExt(si, linkRels[si]) ?? '')) + `</worksheet>`;
  });

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="${S_NS}">` +
    (numFmts.size ? `<numFmts count="${numFmts.size}">${[...numFmts].map(([code, id]) => `<numFmt numFmtId="${id}" formatCode="${esc(code)}"/>`).join('')}</numFmts>` : '') +
    `<fonts count="${fonts.length}">${fonts.join('')}</fonts><fills count="${fills.length}">${fills.join('')}</fills>` +
    `<borders count="${borders.length}">${borders.join('')}</borders>` +
    `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
    `<cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>${rules.dxfs}</styleSheet>`;
  const sstXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="${S_NS}" count="${sst.length}" uniqueCount="${sst.length}">${sst.map((s) => s[0] === '\u0000' ? `<si>${s.slice(1)}</si>` : `<si><t xml:space="preserve">${encodeString(s)}</t></si>`).join('')}</sst>`;
  const cleanName = (n: string) => n.replace(/[\\/?*[\]:]/g, '_').slice(0, 31);
  const safeName = (n:string) => esc(cleanName(n));
  const printNames = wb.sheets.map((sh,i) => sh.printAreas?.length
    ? '<definedName name="_xlnm.Print_Area" localSheetId="' + i + '">' + esc(writeAreas(cleanName(sh.name),sh.printAreas,false)) + '</definedName>' : '').join('');
  const keptNames = keptNamesXml(wb, renames, cleanName, slicers?.deadNames), pivotCt: string[] = [], pivots = writePivotParts(chartZip, wb, renames, pivotCt, slicers?.pivotCaches);
  const bookSlicers = slicers?.book(pivots.ids); slicers?.write(chartZip, pivotCt);
  const wbXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="${S_NS}" xmlns:r="${R_NS}"><bookViews><workbookView${selectedSheet ? ` activeTab="${selectedSheet}"` : ''}/></bookViews><sheets>${wb.sheets.map((s, i) => `<sheet name="${safeName(s.name)}"${s.visibility === "hidden" || s.visibility === "veryHidden" ? ` state="${s.visibility}"` : ""} sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets>${printNames || keptNames || wb.chartNames?.length || wb.names?.length ? `<definedNames>${printNames}${keptNames}${(wb.names ?? []).map((d) => `<definedName name="${esc(d.name)}">${esc(d.ref)}</definedName>`).join('')}${(wb.chartNames ?? []).map((d) => `<definedName name="${esc(d.name)}" hidden="1">${renameRefs(`<f>${esc(d.ref)}</f>`, renames).slice(3, -4)}</definedName>`).join('')}</definedNames>` : ''}${pivots.xml}${extLst(bookSlicers?.xml ?? '')}</workbook>`;
  const n = wb.sheets.length;
  const wbRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    wb.sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${R_NS}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('') +
    `<Relationship Id="rId${n + 1}" Type="${R_NS}/styles" Target="styles.xml"/><Relationship Id="rId${n + 2}" Type="${R_NS}/sharedStrings" Target="sharedStrings.xml"/>${wb.theme ? `<Relationship Id="rId${n + 3}" Type="${R_NS}/theme" Target="theme/theme1.xml"/>` : ''}${pivots.rels}${bookSlicers?.rels ?? ''}</Relationships>`;
  const ct = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
    `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
    wb.sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('') +
    `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>${chartCt.join('')}</Types>`;

  const ctExtra: string[] = [...pivotCt]; let needVml = false;
  if (wb.theme) { chartZip.file('xl/theme/theme1.xml', wb.theme); ctExtra.push('<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'); }
  const zip = chartZip;
  for (let si = 0; si < wb.sheets.length; si++) {
    const notes = Object.entries(wb.sheets[si].cells).filter(([, c]) => c.note).map(([k, c]) => { const [r, cc] = k.split(',').map(Number); return { r, c: cc, ref: addr(r, cc), t: c.note! }; });
    if (!notes.length) continue;
    const n1 = si + 1;
    zip.file(`xl/comments${n1}.xml`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><comments xmlns="${S_NS}"><authors><author>Paker</author></authors><commentList>${notes.map((n) => `<comment ref="${n.ref}" authorId="0"><text><r><t xml:space="preserve">${encodeString(n.t)}</t></r></text></comment>`).join('')}</commentList></comments>`);
    zip.file(`xl/drawings/vmlDrawing${n1}.vml`, `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${n1}"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>${notes.map((n, i) => `<v:shape id="_x0000_s${n1 * 1000 + i + 1}" type="#_x0000_t202" style="position:absolute;margin-left:80pt;margin-top:2pt;width:140pt;height:60pt;z-index:${i + 1};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${n.c + 1}, 15, ${n.r}, 2, ${n.c + 3}, 15, ${n.r + 3}, 16</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${n.r}</x:Row><x:Column>${n.c}</x:Column></x:ClientData></v:shape>`).join('')}</xml>`);
    const relPath = `xl/worksheets/_rels/sheet${n1}.xml.rels`;
    const add = `<Relationship Id="rId90" Type="${R_NS}/comments" Target="../comments${n1}.xml"/><Relationship Id="rId91" Type="${R_NS}/vmlDrawing" Target="../drawings/vmlDrawing${n1}.vml"/>`;
    const ex = await zip.file(relPath)?.async('string');
    zip.file(relPath, ex ? ex.replace('</Relationships>', add + '</Relationships>') : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${add}</Relationships>`);
    sheetXmls[si] = sheetXmls[si].replace('<!--legacy-->', '<legacyDrawing r:id="rId91"/>');
    ctExtra.push(`<Override PartName="/xl/comments${n1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>`);
    needVml = true;
  }
  await writeSheetParts(zip, wb, linkRels, sheetXmls, ctExtra);
  zip.file('[Content_Types].xml', ct.replace('<Default Extension="xml"', (needVml ? '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>' : '') + '<Default Extension="xml"').replace('</Types>', ctExtra.join('') + '</Types>'));
  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  zip.file('xl/workbook.xml', wbXml);
  zip.file('xl/_rels/workbook.xml.rels', wbRels);
  zip.file('xl/styles.xml', stylesXml);
  zip.file('xl/sharedStrings.xml', sstXml);
  sheetXmls.forEach((x, i) => zip.file(`xl/worksheets/sheet${i + 1}.xml`, x.replace('<!--legacy-->', '')));
  void colName; void colIndex;
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
