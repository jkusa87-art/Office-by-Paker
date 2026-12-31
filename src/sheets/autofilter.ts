// Autofiltr z przyciskami w nagłówku: warunki kolumn, ukrywanie wierszy i zapis XLSX.
import type { FilterCol, FilterOp, FilterRange, DataTable, Sheet } from './model';
import { filterValue, MAX_ROWS, parseAddr, addr } from './model';
import { dataBottom, dataTop } from './tables';

export interface FilterArea { r1: number; c1: number; c2: number; top: number; bottom: number; cols: Record<number, FilterCol>; table?: DataTable }
/** Wszystkie zakresy z przyciskami filtra: autofiltr arkusza i filtry tabel. */
export function filterAreas(sh: Sheet): FilterArea[] {
  const out: FilterArea[] = [];
  if (sh.af) out.push({ r1: sh.af.r1, c1: sh.af.c1, c2: sh.af.c2, top: sh.af.r1 + 1, bottom: sh.af.r2, cols: sh.af.cols });
  for (const t of sh.tables ?? []) if (t.filter && !t.noHeader) out.push({ r1: t.r1, c1: t.c1, c2: t.c2, top: dataTop(t), bottom: dataBottom(t), cols: t.filter, table: t });
  return out;
}
const num = (s: string) => { const t = s.trim().replace(',', '.'); return /^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i.test(t) ? Number(t) : null; };
function match(op: FilterOp, want: string, v: unknown): boolean {
  const s = filterValue(v).toLowerCase(), w = want.toLowerCase(), a = typeof v === 'number' ? v : num(s), b = num(w);
  switch (op) {
    case 'contains': return s.includes(w); case 'notcontains': return !s.includes(w); case 'begins': return s.startsWith(w); case 'ends': return s.endsWith(w);
    case 'eq': return a !== null && b !== null ? a === b : s === w; case 'ne': return a !== null && b !== null ? a !== b : s !== w;
  }
  if (s === '') return false;
  const d = a !== null && b !== null ? a - b : s < w ? -1 : s > w ? 1 : 0;
  return op === 'gt' ? d > 0 : op === 'ge' ? d >= 0 : op === 'lt' ? d < 0 : d <= 0;
}
export function passes(f: FilterCol, v: unknown): boolean {
  if (f.cond) return f.or ? f.cond.some((x) => match(x.op, x.v, v)) : f.cond.every((x) => match(x.op, x.v, v));
  if (!f.vals) return true;
  const s = filterValue(v).toLowerCase();
  return s === '' ? !!f.blank : f.vals.some((x) => x.toLowerCase() === s);
}
/** Przelicza ukryte wiersze wszystkich filtrów arkusza. Zwraca liczbę ukrytych. */
export function applyFilters(sh: Sheet, value: (r: number, c: number) => unknown): number {
  const hidden: Record<number, true> = {};
  for (const a of filterAreas(sh)) {
    const cols = Object.entries(a.cols).filter(([, f]) => !f.xml).map(([i, f]) => [a.c1 + Number(i), f] as const);
    if (!cols.length) continue;
    for (let r = a.top; r <= Math.min(a.bottom, MAX_ROWS - 1); r++) if (cols.some(([c, f]) => !passes(f, value(r, c)))) hidden[r] = true;
  }
  const n = Object.keys(hidden).length;
  if (n) sh.filterHidden = hidden; else delete sh.filterHidden;
  return n;
}
/** Przenosi warunki kolumn po wstawieniu lub usunięciu kolumn arkusza. */
export function shiftCols<T>(cols: Record<number, T>, c1: number, index: number, delta: number): Record<number, T> {
  const out: Record<number, T> = {};
  for (const [k, f] of Object.entries(cols)) {
    const c = c1 + Number(k); if (delta < 0 && c >= index && c < index - delta) continue;
    const moved = c >= index ? c + delta : c, start = delta > 0 ? (c1 >= index ? c1 + delta : c1) : c1 < index ? c1 : Math.max(index, c1 + delta);
    out[moved - start] = f;
  }
  return out;
}

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/\r/g, '&#13;').replace(/\n/g, '&#10;').replace(/\t/g, '&#9;');
const wild = (s: string) => s.replace(/[~*?]/g, '~$&'), unwild = (s: string) => s.replace(/~([~*?])/g, '$1');
const OPS: Record<string, FilterOp> = { equal: 'eq', notEqual: 'ne', greaterThan: 'gt', greaterThanOrEqual: 'ge', lessThan: 'lt', lessThanOrEqual: 'le' };
export function readFilterCols(el: Element): Record<number, FilterCol> {
  const out: Record<number, FilterCol> = {}, kids = (e: Element, n?: string) => Array.from(e.children).filter((c) => c.namespaceURI === NS && (!n || c.localName === n));
  for (const fc of kids(el, 'filterColumn')) {
    const i = Number(fc.getAttribute('colId')); if (!Number.isInteger(i) || i < 0) continue;
    const e = kids(fc)[0]; if (!e) continue;
    const raw = (): FilterCol => ({ xml: new XMLSerializer().serializeToString(e) });
    if (e.localName === 'filters' && !e.hasAttribute('calendarType') && kids(e).every((k) => k.localName === 'filter'))
      out[i] = { vals: kids(e, 'filter').map((k) => k.getAttribute('val') ?? ''), ...(['1', 'true'].includes(e.getAttribute('blank') ?? '') ? { blank: true } : {}) };
    else if (e.localName === 'customFilters') {
      const cond = kids(e, 'customFilter').map((k) => {
        const op = OPS[k.getAttribute('operator') ?? 'equal'], v = k.getAttribute('val') ?? '', body = v.replace(/~[~*?]/g, '');
        if (op && op !== 'eq' && op !== 'ne') return { op, v };
        const m = /^(\*?)((?:~[~*?]|[^~*?])*)(\*?)$/.exec(v); if (!op || !m) return null; void body;
        const t = unwild(m[2]);
        if (m[1] && m[3]) return { op: op === 'eq' ? 'contains' as const : 'notcontains' as const, v: t };
        if ((m[1] || m[3]) && op === 'ne') return null;
        return { op: m[1] ? 'ends' as const : m[3] ? 'begins' as const : op, v: t };
      });
      out[i] = cond.length && cond.every((x) => x) ? { cond: cond as { op: FilterOp; v: string }[], ...(cond.length > 1 && !['1', 'true'].includes(e.getAttribute('and') ?? '') ? { or: true } : {}) } : raw();
    } else out[i] = raw();
  }
  return out;
}
export function writeFilterCols(cols: Record<number, FilterCol>): string {
  return Object.entries(cols).sort((a, b) => Number(a[0]) - Number(b[0])).map(([i, f]) => {
    let x = f.xml ?? '';
    if (!x && f.cond) x = `<customFilters${f.cond.length > 1 && !f.or ? ' and="1"' : ''}>${f.cond.map(({ op, v }) => {
      const t = op === 'contains' || op === 'notcontains' ? `*${wild(v)}*` : op === 'begins' ? wild(v) + '*' : op === 'ends' ? '*' + wild(v) : op === 'eq' || op === 'ne' ? wild(v) : v.trim().replace(/^([+-]?\d+),(\d+)$/, '$1.$2');
      const o = op === 'notcontains' ? 'notEqual' : Object.keys(OPS).find((k) => OPS[k] === op) ?? 'equal';
      return `<customFilter${o === 'equal' ? '' : ` operator="${o}"`} val="${esc(t)}"/>`;
    }).join('')}</customFilters>`;
    else if (!x) x = `<filters${f.blank ? ' blank="1"' : ''}>${(f.vals ?? []).map((v) => `<filter val="${esc(v)}"/>`).join('')}</filters>`;
    return `<filterColumn colId="${i}">${x}</filterColumn>`;
  }).join('');
}
export function readFilterRange(el: Element): FilterRange | undefined {
  const p = (el.getAttribute('ref') ?? '').split(':'), a = parseAddr(p[0]), b = parseAddr(p[1] ?? p[0]);
  return a && b && b.r >= a.r && b.c >= a.c ? { r1: a.r, c1: a.c, r2: b.r, c2: b.c, cols: readFilterCols(el) } : undefined;
}
export const filterXml = (r1: number, c1: number, r2: number, c2: number, cols: Record<number, FilterCol>) => {
  const inner = writeFilterCols(cols), ref = `<autoFilter ref="${addr(r1, c1)}:${addr(r2, c2)}"`; return inner ? `${ref}>${inner}</autoFilter>` : ref + '/>';
};
