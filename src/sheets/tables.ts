// Tabele Excela (obiekt „Tabela”): nazwa, kolumny, styl i odwołania strukturalne typu Tab1[Razem].
import type { DataTable, Sheet, Workbook } from './model';
import { addr, colName, key } from './model';

export interface StructRef { table: string; parts: string[]; from?: string; to?: string }
const PARTS: Record<string, string> = {
  '#all': '#All', '#data': '#Data', '#headers': '#Headers', '#totals': '#Totals', '#this row': '#This Row',
  '#wszystko': '#All', '#dane': '#Data', '#nagłówki': '#Headers', '#sumy': '#Totals', '#ten wiersz': '#This Row',
};
const plain = (s: string) => s.replace(/'(['\[\]#@])/g, '$1');
const quote = (s: string) => s.replace(/['\[\]#@]/g, "'$&");

/** Koniec grupy nawiasów kwadratowych zaczynającej się w `at` (za ostatnim znakiem) albo -1. */
function groupEnd(s: string, at: number): number {
  let depth = 0;
  for (let i = at; i < s.length; i++) {
    if (s[i] === "'" && i + 1 < s.length) { i++; continue; }
    if (s[i] === '[') depth++;
    else if (s[i] === ']' && --depth === 0) return i + 1;
  }
  return -1;
}
/** Dzieli formułę na odwołania strukturalne i pozostały tekst; napisy i nazwy arkuszy zostają nietknięte. */
export function mapStruct(src: string, f: (table: string, inner: string, raw: string) => string): string {
  if (!src.includes('[')) return src;
  let out = '', i = 0;
  while (i < src.length) {
    const ch = src[i];
    if (ch === '"' || ch === "'") {
      let j = i + 1;
      while (j < src.length) { if (src[j] === ch) { if (src[j + 1] === ch) { j += 2; continue; } break; } j++; }
      out += src.slice(i, j + 1); i = j + 1; continue;
    }
    const id = /^[\p{L}_\\][\p{L}\p{N}_.\\]*/u.exec(src.slice(i))?.[0] ?? '';
    if (id && src[i + id.length] !== '[') { out += id; i += id.length; continue; }
    if (!id && ch !== '[') { out += ch; i++; continue; }
    const start = i + id.length, end = groupEnd(src, start);
    if (end < 0) { out += src.slice(i); break; }
    const inner = src.slice(start + 1, end - 1), raw = src.slice(i, end);
    // [1]Arkusz!A1 i [plik.xlsx]Arkusz!A1 to odwołania do innych plików, nie do tabel.
    out += !id && /^[\p{L}\p{N}_.' ]*!/u.test(src.slice(end)) ? raw : f(id, inner, raw);
    i = end;
  }
  return out;
}
export function parseStruct(table: string, inner: string): StructRef | null {
  let s = inner.trim(); const parts: string[] = [];
  if (s === '') return { table, parts };
  if (s[0] === '@') { parts.push('#This Row'); s = s.slice(1).trim(); if (!s) return { table, parts }; if (s[0] !== '[') return { table, parts, from: plain(s) }; }
  if (s[0] !== '[') { const p = PARTS[s.toLowerCase()]; return p ? { table, parts: [p] } : { table, parts, from: plain(s) }; }
  let from: string | undefined, to: string | undefined, i = 0, range = false;
  while (i < s.length) {
    if (/[\s,;]/.test(s[i])) { i++; continue; }
    if (s[i] === ':') { if (from === undefined) return null; range = true; i++; continue; }
    if (s[i] !== '[') return null;
    const end = groupEnd(s, i); if (end < 0) return null;
    const t = s.slice(i + 1, end - 1), p = PARTS[t.trim().toLowerCase()];
    if (p) parts.push(p); else if (from === undefined) from = plain(t); else if (range && to === undefined) to = plain(t); else return null;
    i = end;
  }
  return { table, parts, from, to };
}
export function printStruct(r: StructRef): string {
  const cols = r.from === undefined ? '' : '[' + quote(r.from) + ']' + (r.to === undefined ? '' : ':[' + quote(r.to) + ']');
  if (!r.parts.length) return r.table + (cols ? (r.to === undefined ? cols : '[' + cols + ']') : '[]');
  if (r.parts.length === 1 && !cols) return `${r.table}[${r.parts[0]}]`;
  return `${r.table}[${[...r.parts.map((p) => `[${p}]`), ...(cols ? [cols] : [])].join(',')}]`;
}
export const inTable = (t: DataTable, r: number, c: number) => r >= t.r1 && r <= t.r2 && c >= t.c1 && c <= t.c2;
export const tableAt = (sh: Sheet, r: number, c: number) => sh.tables?.find((t) => inTable(t, r, c));
export const dataTop = (t: DataTable) => t.r1 + (t.noHeader ? 0 : 1);
export const dataBottom = (t: DataTable) => t.r2 - (t.totals ? 1 : 0);
export function findTable(wb: Workbook, name: string): { t: DataTable; si: number } | undefined {
  const n = name.toLowerCase();
  for (let si = 0; si < wb.sheets.length; si++) { const t = wb.sheets[si].tables?.find((x) => x.name.toLowerCase() === n); if (t) return { t, si }; }
  return undefined;
}
const colOf = (t: DataTable, name: string) => t.cols.findIndex((x) => x.toLowerCase() === name.toLowerCase());

/** Zamienia odwołania do tabel na zwykłe adresy (dla obliczeń, ODS i zamiany tabeli na zakres). */
export function resolveStruct(src: string, wb: Workbook, si: number, r: number, c: number, only?: DataTable, abs = false): string {
  if (!src.includes('[')) return src;
  return mapStruct(src, (name, inner, raw) => {
    const own = name ? undefined : tableAt(wb.sheets[si], r, c);
    const hit = name ? findTable(wb, name) : own && { t: own, si };
    if (!hit || (only && hit.t !== only)) return raw;
    const ref = parseStruct(name, inner), t = hit.t; if (!ref) return raw;
    const a = ref.from === undefined ? 0 : colOf(t, ref.from), b = ref.to === undefined ? (ref.from === undefined ? t.cols.length - 1 : a) : colOf(t, ref.to);
    if (a < 0 || b < 0) return '#REF!';
    const p = new Set(ref.parts); let top = dataTop(t), bottom = dataBottom(t);
    if (p.has('#This Row')) { if (r < top || r > bottom || hit.si !== si) return '#VALUE!'; top = bottom = r; }
    else if (p.has('#All')) { top = t.r1; bottom = t.r2; }
    else {
      if (p.has('#Headers')) { if (t.noHeader) return '#REF!'; if (!p.has('#Data')) bottom = t.r1; top = t.r1; }
      if (p.has('#Totals')) { if (!t.totals) return '#REF!'; if (!p.has('#Data') && !p.has('#Headers')) top = t.r2; bottom = t.r2; }
    }
    if (bottom < top) return '#REF!';
    const d = abs ? '$' : '', at = (rr: number, cc: number) => d + colName(cc) + d + (rr + 1);
    const lo = t.c1 + Math.min(a, b), hi = t.c1 + Math.max(a, b);
    const pre = hit.si === si ? '' : "'" + wb.sheets[hit.si].name.replace(/'/g, "''") + "'!";
    return pre + at(top, lo) + (top === bottom && lo === hi ? '' : ':' + at(bottom, hi));
  });
}
/** Postać zapisywana w pliku: pełna nazwa tabeli i angielskie słowa kluczowe ([@Ile] -> Tab1[[#This Row],[Ile]]). */
export function structForFile(src: string, sh: Sheet, r: number, c: number): string {
  return mapStruct(src, (name, inner, raw) => {
    const table = name || tableAt(sh, r, c)?.name; if (!table) return raw;
    const ref = parseStruct(table, inner); return ref ? printStruct(ref) : raw;
  });
}
/** Zmienia w formule nazwę tabeli lub kolumny (next = null: kolumna usunięta). */
export function renameStruct(src: string, table: string, change: { name?: string; col?: string; next?: string | null }, bare = false): string {
  return mapStruct(src, (name, inner, raw) => {
    if (name ? name.toLowerCase() !== table.toLowerCase() : !bare) return raw;
    const ref = parseStruct(name, inner); if (!ref) return raw;
    if (change.name && name) ref.table = change.name;
    if (change.col !== undefined) {
      const same = (x?: string) => x !== undefined && x.toLowerCase() === change.col!.toLowerCase();
      if (!same(ref.from) && !same(ref.to) && !change.name) return raw;
      if (change.next === null && (same(ref.from) || same(ref.to))) return '#REF!';
      if (change.next) { if (same(ref.from)) ref.from = change.next; if (same(ref.to)) ref.to = change.next; }
    }
    return printStruct(ref);
  });
}
const eachFormula = (wb: Workbook, f: (src: string, sh: Sheet, r: number, c: number) => string) => {
  for (const sh of wb.sheets) for (const [k, cell] of Object.entries(sh.cells)) if (cell.f?.includes('[')) { const [r, c] = k.split(',').map(Number); cell.f = f(cell.f, sh, r, c); }
};
export function renameTableColumn(wb: Workbook, sh: Sheet, t: DataTable, i: number, next: string | null) {
  const col = t.cols[i];
  eachFormula(wb, (f, s, r, c) => renameStruct(f, t.name, { col, next }, s === sh && inTable(t, r, c)));
  if (next !== null) t.cols[i] = next;
}
export function renameTable(wb: Workbook, t: DataTable, next: string) { eachFormula(wb, (f) => renameStruct(f, t.name, { name: next })); t.name = next; }
/** Zamienia tabelę na zwykły zakres; formuły dostają zwykłe adresy. */
export function tableToRange(wb: Workbook, sh: Sheet, t: DataTable) {
  eachFormula(wb, (f, s, r, c) => resolveStruct(f, wb, wb.sheets.indexOf(s), r, c, t, true));
  sh.tables = sh.tables?.filter((x) => x !== t); if (!sh.tables?.length) delete sh.tables;
}
export function uniqueColumn(base: string, taken: Iterable<string>): string {
  const used = new Set([...taken].map((x) => x.toLowerCase())); let name = base, n = 2;
  while (used.has(name.toLowerCase())) name = base + n++;
  return name;
}
/** Nagłówki w komórkach i nazwy kolumn tabeli muszą się zgadzać – inaczej Excel naprawia plik. */
export function syncTables(wb: Workbook) {
  for (const sh of wb.sheets) for (const t of sh.tables ?? []) {
    if (t.noHeader) continue;
    t.cols.forEach((old, i) => {
      const k = key(t.r1, t.c1 + i), cell = sh.cells[k], text = cell?.f === undefined && cell?.v !== undefined ? String(cell.v) : '';
      if (text === old && typeof cell?.v === 'string') return;
      const others = t.cols.filter((_, j) => j !== i), name = text.trim() ? uniqueColumn(text, others) : old;
      if (name !== old) renameTableColumn(wb, sh, t, i, name);
      const { f: _f, error: _e, ...rest } = cell ?? {}; void _f; void _e;
      sh.cells[k] = { ...rest, v: name };
    });
  }
}
export function validTableName(name: string, wb: Workbook, self?: DataTable): boolean {
  if (!/^[\p{L}_\\][\p{L}\p{N}_.]{0,254}$/u.test(name) || /^[A-Za-z]{1,3}\d+$/.test(name) || /^[RCrc](\d*[Cc]?\d*)$/.test(name)) return false;
  const n = name.toLowerCase();
  return !wb.names?.some((x) => x.name.toLowerCase() === n) && !wb.sheets.some((s) => s.tables?.some((t) => t !== self && t.name.toLowerCase() === n));
}
export function nextTableName(wb: Workbook): string { let n = 1; while (!validTableName(`Tabela_${n}`, wb)) n++; return `Tabela_${n}`; }

const ACCENTS = ['#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47'];
const mix = (h: string, k: number) => '#' + [1, 3, 5].map((i) => { const v = parseInt(h.slice(i, i + 2), 16); return Math.round(v + (255 - v) * k).toString(16).padStart(2, '0'); }).join('');
export interface TableLook { bg?: string; color?: string; b?: boolean; line?: string }
/** Wygląd komórki tabeli wynikający ze stylu (przybliżenie stylów wbudowanych w Excela). */
export function tableLook(t: DataTable, r: number, c: number, accents?: string[]): TableLook {
  const m = /^TableStyle(Light|Medium|Dark)(\d+)$/.exec(t.style ?? ''); if (!m) return {};
  const n = Number(m[2]) - 1, kind = m[1], ai = n % 7, accent = ai ? (accents?.[ai - 1] ?? ACCENTS[ai - 1]) : '#404040';
  const out: TableLook = { line: mix(accent, kind === 'Light' ? 0.4 : 0.6) };
  const filled = kind !== 'Light' || (n >= 7 && n < 14);
  if (!t.noHeader && r === t.r1) return filled ? { bg: accent, color: '#ffffff', b: true, line: accent } : { ...out, b: true };
  if (t.totals && r === t.r2) return { ...out, b: true };
  if ((t.firstCol && c === t.c1) || (t.lastCol && c === t.c2)) out.b = true;
  const band = (t.stripes && (r - dataTop(t)) % 2 === 0) || (t.colStripes && (c - t.c1) % 2 === 0);
  if (band && !(kind === 'Light' && filled)) out.bg = mix(accent, 0.8); else if (kind === 'Medium' && n >= 7) out.bg = mix(accent, 0.9);
  return out;
}
export const tableRef = (t: DataTable) => addr(t.r1, t.c1) + ':' + addr(t.r2, t.c2);
