import { textFormatParts } from './formatTokens';
// Model danych arkusza i pomocnicze funkcje adresowania komórek.
export const MAX_ROWS = 100000, MAX_COLS = 16384;
export interface Style {
  b?: boolean; i?: boolean; u?: boolean;
  color?: string; bg?: string; align?: 'left' | 'center' | 'right'; fmt?: string;
  font?: string; size?: number;            // krój i rozmiar (pt)
  bd?: string;                             // obramowania: litery t, b, l, r
  bw?: 'medium' | 'thick'; bc?: string;    // grubość i kolor linii (brak = cienka, czarna)
  va?: 'top' | 'middle' | 'bottom'; wrap?: boolean;
  strike?: boolean; indent?: number; rot?: number; // przekreślenie, wcięcie, obrót tekstu (stopnie jak w Excelu)
  raw?: number; // numer w Workbook.raws: szczegóły XLSX, których nie edytujemy
}
export interface RawStyle { font?: string; border?: string; borderKey?: string; fill?: string; fillKey?: string; align?: Record<string, string>; prot?: string }
export interface SheetImage { src: string; r: number; c: number; dx: number; dy: number; w: number; h: number }
export interface Cell { v?: number | string | boolean; f?: string; s?: Style; note?: string; error?: true; currency?: string; rich?: { t: string; x: string } }
export interface Merge { r1: number; c1: number; r2: number; c2: number }
export type FilterOp = 'eq' | 'ne' | 'gt' | 'ge' | 'lt' | 'le' | 'contains' | 'begins' | 'ends' | 'notcontains';
/** Warunek filtra jednej kolumny: lista wartości, warunki albo nierozpoznany zapis z pliku. */
export interface FilterCol { vals?: string[]; blank?: boolean; cond?: { op: FilterOp; v: string }[]; or?: boolean; xml?: string }
/** Autofiltr z przyciskami w nagłówku; klucze `cols` liczone od pierwszej kolumny zakresu. */
export interface FilterRange extends Merge { cols: Record<number, FilterCol> }
export interface DataTable extends Merge {
  name: string; cols: string[]; style?: string; stripes?: boolean; colStripes?: boolean; firstCol?: boolean; lastCol?: boolean;
  noHeader?: boolean; totals?: boolean; filter?: Record<number, FilterCol>; colx?: Record<number, { attrs: Record<string, string>; xml: string }>;
  srcId?: number; colId?: Record<number, number>; // numery z pliku, do których odwołują się fragmentatory
}
export interface Link extends Merge { url?: string; loc?: string; tip?: string }
/** Dodatkowa reguła formatowania warunkowego (paski danych, ikony, formuła, duplikaty…) z zapisem XLSX. */
export interface ExtraRule { rects: Merge[]; o: { r: number; c: number }; p: number; type: string; xml: string; dxf?: string; st?: { color?: string; bg?: string; b?: boolean; i?: boolean; u?: boolean; strike?: boolean } }
export interface PageSetup {
  landscape?: boolean; paper?: number; scale?: number; fitW?: number; fitH?: number;
  margins?: { left: number; right: number; top: number; bottom: number; header: number; footer: number }; // cale
  header?: string; footer?: string; hf?: string; grid?: boolean; headings?: boolean; centerH?: boolean; centerV?: boolean;
  titleRows?: [number, number]; titleCols?: [number, number]; rowBreaks?: number[]; colBreaks?: number[]; attrs?: Record<string, string>;
}
/** Rozszerzenie pliku z odwołaniami do fragmentatorów lub osi czasu. */
export interface SlicerExt { xml: string; rels: Record<string, { path: string; type: string }> }
export interface PivotKeep { r1: number; c1: number; r2: number; c2: number; path: string; cache: string }
export interface Sheet {
  visibility?: 'hidden' | 'veryHidden';
  tabColor?: string; // explicit #RRGGBB worksheet tab color
  showGridLines?: boolean; // default true, view setting for this sheet
  printAreas?: Merge[]; // undefined: automatic, []: excluded from print
  foreign?: import('./xlsx-foreign').ForeignObj[]; // zachowywane obiekty XLSX, których nie wyświetlamy
  origName?: string;               // nazwa w wczytanym pliku (do poprawiania odwołań)
  name: string;
  cells: Record<string, Cell>; // klucz "r,c" (0-based)
  colW: Record<number, number>; // szerokości kolumn w px
  merges: Merge[];
  charts?: import('./chart').ChartDef[];
  freeze?: { rows: number; cols: number };
  rowH?: Record<number, number>;   // wysokości wierszy w px (domyślnie 24)
  hidden?: Record<number, true>;   // ręcznie ukryte wiersze
  filterHidden?: Record<number,true>; // wiersze odrzucone przez filtr
  filter?: {r1:number;r2:number;c:number;value:string}; // prosty filtr, pierwszy wiersz = nagłówek
  hiddenCols?: Record<number, true>; // ukryte kolumny
  cf?: import('./rules').CondRule[];      // formatowanie warunkowe
  scales?: import('./rules').ColorScale[]; // skale kolorów (formatowanie warunkowe)
  dv?: import('./rules').Validation[];    // sprawdzanie poprawności danych
  spark?: import('./rules').Sparkline[];  // minigrafy w komórkach
  protect?: boolean;               // ochrona arkusza (blokada edycji)
  af?: FilterRange;                // autofiltr z przyciskami w nagłówku
  tables?: DataTable[];            // tabele Excela
  links?: Link[];                  // hiperłącza komórek
  cfx?: ExtraRule[];               // dodatkowe reguły formatowania warunkowego
  cf14?: { rects: Merge[]; xml: string }[]; // reguły z rozszerzenia Excela 2010+
  dvx?: (Merge & { o: { r: number; c: number }; xml: string })[]; // poprawność danych, której nie edytujemy
  page?: PageSetup;                // układ strony wydruku
  protA?: Record<string, string>;  // szczegóły ochrony arkusza z pliku
  rowO?: Record<number, number>; colO?: Record<number, number>; // poziomy grupowania
  fmtA?: Record<string, string>;   // domyślne wymiary z pliku
  pivots?: PivotKeep[];            // tabele przestawne z pliku
  slicers?: SlicerExt[]; tabId?: string; // fragmentatory i numer arkusza w pliku
  images?: SheetImage[];           // obrazy zakotwiczone w komórce (px)
}
export interface Workbook { sheets: Sheet[]; chartNames?: { name: string; ref: string }[]; names?: { name: string; ref: string }[];
  kept?: { name: string; ref: string; sheet?: string; hidden?: boolean }[]; // nazwy z pliku, których nie edytujemy
  raws?: RawStyle[]; theme?: string; accents?: string[]; parts?: Record<string, import('./xlsx-foreign').ForeignPart>; caches?: { id: string; path: string }[]; slicers?: SlicerExt[]; lost?: string[] }

export const key = (r: number, c: number) => `${r},${c}`;
export const validTabColor = (value: unknown): value is string => typeof value === 'string' && /^#[0-9a-f]{6}$/i.test(value);
/** Both kinds of row visibility affect rendering, but SUBTOTAL can distinguish them. */
export const rowHidden=(sh:Sheet,r:number):boolean=>sh.hidden?.[r]===true||sh.filterHidden?.[r]===true;
export const filterValue=(v:unknown):string=>v==null?'':typeof v==='boolean'?(v?'TRUE':'FALSE'):String(v);
export const rowHiddenMap=(sh:Sheet):Record<number,true>|undefined=>{
  if(!sh.hidden&&!sh.filterHidden)return undefined;
  const result:Record<number,true>={};
  for(const flags of [sh.hidden,sh.filterHidden])for(const [k,v] of Object.entries(flags??{})){
    const index=Number(k);
    if(v===true&&Number.isSafeInteger(index)&&index>=0&&index<1048576&&k===String(index))result[index]=true;
  }
  return result;
};
export const newSheet = (name: string): Sheet => ({ name, cells: {}, colW: {}, merges: [] });
export const newWorkbook = (): Workbook => ({ sheets: [newSheet('Arkusz1')] });

export function colName(c: number): string {
  if (!Number.isSafeInteger(c) || c < 0) return '';
  let s = '';
  for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}
export function colIndex(name: string): number {
  let n = 0;
  for (const ch of name.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}
export const addr = (r: number, c: number) => `${colName(c)}${r + 1}`;
export function parseAddr(a: string): { r: number; c: number } | null {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(a.trim());
  if (!m) return null;
  const r = Number(m[2]) - 1, c = colIndex(m[1]);
  return r >= 0 && r < 1048576 && c < 16384 ? { r, c } : null;
}

export function getCell(sh: Sheet, r: number, c: number): Cell | undefined { return sh.cells[key(r, c)]; }
export function setCell(sh: Sheet, r: number, c: number, cell: Cell | undefined) {
  if (!cell || (cell.v === undefined && cell.f === undefined && !cell.s && !cell.note)) delete sh.cells[key(r, c)];
  else sh.cells[key(r, c)] = cell;
}
export function usedRange(sh: Sheet): { rows: number; cols: number } {
  let rows = 0, cols = 0;
  for (const k of Object.keys(sh.cells)) {
    const [r, c] = k.split(',').map(Number);
    if(!Number.isSafeInteger(r)||!Number.isSafeInteger(c)||k!==key(r,c)||r<0||c<0||r>=1048576||c>=16384)continue;
    if (r + 1 > rows) rows = r + 1;
    if (c + 1 > cols) cols = c + 1;
  }
  return { rows, cols };
}

/** Daty kalendarzowe i czas w arkuszu są liczbami dni od 30.12.1899. */
export function calendarInput(t: string, style?: Style): Cell | undefined {
  // Explicit AM/PM disambiguates a bare hour from a number or text label.
  const shortClock=/^(\d{1,2})\s*(AM|PM)$/i.exec(t);
  if(shortClock)t=shortClock[1]+':00 '+shortClock[2];
  const slashDate=/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?=$|[ T])/.exec(t);
  if(slashDate)t=slashDate[1]+'.'+slashDate[2]+'.'+slashDate[3]+t.slice(slashDate[0].length);
  const match = /^(?:(?:(\d{1,2})\.(\d{1,2})\.(\d{4})|(\d{4})-(\d{2})-(\d{2}))(?:[ T](?=\d))?)?(-?\d{1,6}:\d{2}(?::\d{2}(?:[.,]\d{1,3})?)?)?(?:\s*(AM|PM))?$/i.exec(t);
  if (!match || !t || (match[8] && !match[7])) return;
  let v = 0, fmt = '';
  if (match[1] || match[4]) {
    const year = Number(match[3] || match[4]), month = Number(match[2] || match[5]), day = Number(match[1] || match[6]);
    const d = new Date(Date.UTC(year, month - 1, day));
    if (year < 1000 || d.getUTCMonth() !== month - 1 || d.getUTCDate() !== day) return;
    if (match[7] && !/[ T](?=\d)/.test(t)) return;
    v = d.getTime() / 86400000 + 25569;
    fmt = 'dd.mm.yyyy';
  }
  if (match[7]) {
    const negative = match[7].startsWith('-');
    const parts = match[7].replace(/^-/, '').split(':').map(part => Number(part.replace(',', '.')));
    let [hours, minutes, seconds = 0] = parts;
    const meridiem = match[8]?.toUpperCase();
    if (meridiem) {
      if (negative || hours < 1 || hours > 12) return;
      hours = hours % 12 + (meridiem === 'PM' ? 12 : 0);
    }
    const elapsed = negative || hours >= 24;
    if (minutes >= 60 || seconds >= 60 || (fmt && elapsed)) return;
    v += (negative ? -1 : 1) * (hours * 3600 + minutes * 60 + seconds) / 86400;
    const fraction = /[.,](\d{1,3})$/.exec(match[7]);
    const oldDuration = /\[(?:hh?|mm?|ss?)\]/i.test((style?.fmt ?? '').replace(/"[^"]*"/g, ''));
    // Keep an explicitly selected elapsed-time unit when editing its value.
    if (!fmt && oldDuration && !meridiem) return { v, s: { ...style, fmt: style!.fmt } };
    fmt += (fmt ? ' ' : '') + (elapsed ? '[hh]' : meridiem ? 'h' : 'hh') + (parts.length === 3 ? ':mm:ss' : ':mm') + (fraction ? '.' + '0'.repeat(fraction[1].length) : '') + (meridiem ? ' AM/PM' : '');
  }
  // A calendar date edited after applying a custom date format should not
  // reset to the automatically inferred Polish date notation.
  const oldDate=(style?.fmt??'').replace(/"[^"]*"|\\./g,'');
  if((match[1]||match[4])&&(!match[7]||/[hs]/i.test(oldDate))&&(/[dy]/i.test(oldDate)||/^m{1,5}$/i.test(oldDate.trim()))&&!/[0#]/.test(oldDate.replace(/ss?[.,]0{1,3}(?!0)/gi,'ss')))fmt=style!.fmt!;
  // Explicit clock-only display settings survive re-entry of an ordinary
  // clock value. Durations and dates must keep their own semantic formats.
  if(!match[1]&&!match[4]&&match[7]&&!match[7].startsWith('-')&&
     Number(match[7].split(':')[0])<24&&!/\[/.test(oldDate)&&/[hs]/i.test(oldDate)&&!/[dy]/i.test(oldDate)){
    const rest=oldDate.replace(/am\/pm|a\/p|hh?|mm?|ss?(?:[.,]0{1,3})?/gi,'');
    if(!/[\p{L}\d#@%]/u.test(rest))fmt=style!.fmt!;
  }
  return { v, s: { ...style, fmt } };
}

/** Tekst wpisany przez użytkownika -> komórka (liczba, wartość logiczna, formuła, tekst). */
export function parseInput(text: string, prev?: Cell): Cell | undefined {
  const s = prev?.s;
  if (text === '') return s ? { s } : undefined;
  if (text.startsWith("'")) return { v: text.slice(1), s };
  if (s?.fmt && textFormatParts(s.fmt)) return { v: text, s };
  if (text.startsWith('=') && text.length > 1) return { f: text.slice(1), s };
  const trimmed = text.trim();
  // Polish grouped numerals use ordinary, nonbreaking or narrow NB spaces.
  // Require complete three-digit groups; never coerce arbitrary text/IDs.
  const grouped = /^[+-]?[1-9]\d{0,2}(?:[ \u00a0\u202f]\d{3})+(?:[,.]\d+)?(?:\s*%)?$/.test(trimmed);
  const compact = grouped ? trimmed.replace(/[ \u00a0\u202f]/g,'') : trimmed;
  const t = grouped && /^[+-]?\d{16,}$/.test(compact) ? trimmed : compact;
  if (/^[+-]?(\d+([.,]\d*)?|[.,]\d+)(e[+-]?\d+)?$/i.test(t)) {
    const value = Number(t.replace(',', '.'));
    // A plain integer outside the exact safe range is often an identifier.
    // Preserve all typed digits; explicit scientific notation remains numeric.
    // Reopening an existing numeric value must not change its type.
    if (/^[+-]?\d+$/.test(t) && !Number.isSafeInteger(value) &&
        !(typeof prev?.v==='number' && Number.isFinite(value) && String(prev.v)===t)) return {v:text,s};
    return { v: Number.isFinite(value) ? value : text, s, ...(Number.isFinite(value)&&prev?.currency?{currency:prev.currency}:{}) };
  }
  if (/[:.\/-]/.test(t)||/^\d{1,2}\s*(?:AM|PM)$/i.test(t)) { const date = calendarInput(t, s); if (date) return date; }
  const pct = /^([+-]?(?:\d+(?:[.,]\d*)?|[.,]\d+))(?:e([+-]?\d+))?\s*%$/i.exec(t);
  if (pct) {
    // Scale before conversion when the unscaled percentage exceeds Number.MAX_VALUE.
    const normalized = pct[1].replace(',', '.');
    const v = Number(normalized + 'e' + (Number(pct[2] ?? 0) - 2));
    // A newly entered decimal percentage should show the precision the user
    // typed. Explicit non-General number formats retain their own precision.
    const exponent = Number(pct[2] ?? 0);
    const decimals = Math.min(100, Math.max(0, (normalized.split('.')[1]?.length ?? 0) - exponent));
    const inferred = '0' + (decimals > 0 ? '.' + '0'.repeat(decimals) : '') + '%';
    const fmt = s?.fmt && !/^general$/i.test(s.fmt) ? s.fmt : inferred;
    return Number.isFinite(v) ? { v, s: { ...s, fmt } } : { v: text, s };
  }
  if (/^(true|prawda)$/i.test(t)) return { v: true, s };
  if (/^(false|fałsz)$/i.test(t)) return { v: false, s };
  return { v: text, s };
}

/** Komórka z formatem procentowym (znak % poza cudzysłowem). */
export const percentFormat = (fmt?: string): boolean => !!fmt && /%/.test(fmt.replace(/"[^"]*"|\\./g, ''));
/** Jak w Excelu: 23 wpisane w komórkę procentową to 23%, a nie 2300%. */
export function typedPercent(cell: Cell | undefined, text: string): Cell | undefined {
  return cell && typeof cell.v === 'number' && cell.f === undefined && Math.abs(cell.v) >= 1 && percentFormat(cell.s?.fmt) && /^[+-]?[\d\s.,]+$/.test(text.trim())
    ? { ...cell, v: Number((cell.v / 100).toPrecision(15)) } : cell;
}
/** Preserve the text type when an imported or quoted value is reopened for editing. */
export function literalEditText(cell:Cell):string {
  const v=cell.v;
  if(typeof v!=='string')return String(v??'');
  return parseInput(v,cell)?.v===v?v:"'"+v;
}
