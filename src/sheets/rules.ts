// Formatowanie warunkowe i sprawdzanie poprawności danych (model, ocena, zapis/odczyt XLSX).
import type { Sheet } from './model';
import { addr, parseAddr } from './model';
import { esc } from '../io/util';

export type CondOp = 'gt' | 'lt' | 'ge' | 'le' | 'eq' | 'ne' | 'between' | 'contains' | 'empty' | 'notempty';
export interface Rect { r1: number; c1: number; r2: number; c2: number }
export interface CondRule extends Rect { op: CondOp; v1?: string; v2?: string; color?: string; bg?: string; b?: boolean }
export interface Validation extends Rect { kind: 'list' | 'whole' | 'decimal'; items?: string[]; min?: number; max?: number }

export const OP_LABEL: Record<CondOp, string> = {
  gt: 'większe niż', lt: 'mniejsze niż', ge: 'większe lub równe', le: 'mniejsze lub równe', eq: 'równe', ne: 'różne od',
  between: 'pomiędzy', contains: 'zawiera tekst', empty: 'puste', notempty: 'niepuste',
};
export const inRect = (g: Rect, r: number, c: number) => r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2;

const num = (s: string | undefined) => (s != null && s.trim() !== '' && isFinite(Number(s.replace(',', '.'))) ? Number(s.replace(',', '.')) : null);

export function condMatch(rule: CondRule, v: unknown): boolean {
  const empty = v === null || v === undefined || v === '';
  if (rule.op === 'empty') return empty;
  if (rule.op === 'notempty') return !empty;
  if (rule.op === 'contains') return !empty && String(v).toLowerCase().includes((rule.v1 ?? '').toLowerCase());
  if (empty) return false;
  const a = typeof v === 'number' ? v : num(String(v)); const b = num(rule.v1), b2 = num(rule.v2);
  if (rule.op === 'between') return a !== null && b !== null && b2 !== null && a >= Math.min(b, b2) && a <= Math.max(b, b2);
  if (a !== null && b !== null) {
    switch (rule.op) { case 'gt': return a > b; case 'lt': return a < b; case 'ge': return a >= b; case 'le': return a <= b; case 'eq': return a === b; case 'ne': return a !== b; }
  }
  const sa = String(v).toLowerCase(), sb = (rule.v1 ?? '').toLowerCase();
  switch (rule.op) { case 'eq': return sa === sb; case 'ne': return sa !== sb; case 'gt': return sa > sb; case 'lt': return sa < sb; case 'ge': return sa >= sb; case 'le': return sa <= sb; }
  return false;
}

/** Pierwsza pasująca reguła dla komórki (o wartości v). */
export function condFor(sh: Sheet, r: number, c: number, v: unknown): CondRule | undefined {
  return sh.cf?.find((g) => inRect(g, r, c) && condMatch(g, v));
}

export const validationAt = (sh: Sheet, r: number, c: number) => sh.dv?.find((g) => inRect(g, r, c));

/** Zwraca komunikat błędu, jeśli wpis narusza regułę; null, gdy poprawny. */
export function validateInput(g: Validation, text: string): string | null {
  const t = text.trim();
  if (t === '' || t.startsWith('=')) return null;
  if (g.kind === 'list') return (g.items ?? []).some((x) => x.toLowerCase() === t.toLowerCase()) ? null : `Dozwolone wartości: ${(g.items ?? []).join(', ')}`;
  const n = num(t);
  if (n === null) return 'Wpisz liczbę.';
  if (g.kind === 'whole' && !Number.isInteger(n)) return 'Wpisz liczbę całkowitą.';
  if (g.min != null && n < g.min) return `Wartość nie może być mniejsza niż ${g.min}.`;
  if (g.max != null && n > g.max) return `Wartość nie może być większa niż ${g.max}.`;
  return null;
}

/** Przesuwa prostokąt przy wstawianiu (delta>0) / usuwaniu (delta<0) wierszy lub kolumn; null = zniknął. */
export function shiftRect(g: Rect, axis: 'row' | 'col', index: number, delta: number): Rect | null {
  const lo = axis === 'row' ? g.r1 : g.c1, hi = axis === 'row' ? g.r2 : g.c2;
  let nlo = lo, nhi = hi;
  if (delta > 0) { if (lo >= index) nlo += delta; if (hi >= index) nhi += delta; }
  else { const n = -delta; const f = (i: number, end: boolean) => (i < index ? i : i >= index + n ? i - n : end ? index - 1 : index); nlo = f(lo, false); nhi = f(hi, true); if (nhi < nlo) return null; }
  return axis === 'row' ? { ...g, r1: nlo, r2: nhi } : { ...g, c1: nlo, c2: nhi };
}

// ---------- XLSX
const sq = (g: Rect) => (g.r1 === g.r2 && g.c1 === g.c2 ? addr(g.r1, g.c1) : `${addr(g.r1, g.c1)}:${addr(g.r2, g.c2)}`);
const lit = (s: string | undefined) => (num(s) !== null ? String(num(s)) : `"${(s ?? '').replace(/"/g, '""')}"`);
const ARGB = (h?: string) => (h ? `FF${h.slice(1).toUpperCase()}` : undefined);
const OPS: Record<string, string> = { gt: 'greaterThan', lt: 'lessThan', ge: 'greaterThanOrEqual', le: 'lessThanOrEqual', eq: 'equal', ne: 'notEqual', between: 'between' };

/** Zwraca {dxfs, perSheet}: dxfs idą do styles.xml, perSheet to XML wstawiany po mergeCells. */
export function writeRules(sheets: Sheet[]): { dxfs: string; sheetXml: string[] } {
  const dxfs: string[] = [];
  const sheetXml = sheets.map((sh) => {
    let x = '', prio = 1;
    for (const g of sh.cf ?? []) {
      const id = dxfs.length;
      dxfs.push(`<dxf>${g.color || g.b ? `<font>${g.b ? '<b/>' : ''}${g.color ? `<color rgb="${ARGB(g.color)}"/>` : ''}</font>` : ''}${g.bg ? `<fill><patternFill patternType="solid"><fgColor rgb="${ARGB(g.bg)}"/><bgColor rgb="${ARGB(g.bg)}"/></patternFill></fill>` : ''}</dxf>`);
      const tl = addr(g.r1, g.c1);
      let rule: string;
      if (g.op === 'between') rule = `<cfRule type="cellIs" dxfId="${id}" priority="${prio++}" operator="between"><formula>${esc(lit(g.v1))}</formula><formula>${esc(lit(g.v2))}</formula></cfRule>`;
      else if (g.op === 'contains') rule = `<cfRule type="containsText" dxfId="${id}" priority="${prio++}" operator="containsText" text="${esc(g.v1 ?? '')}"><formula>NOT(ISERROR(SEARCH(${esc(lit(g.v1 ?? ''))},${tl})))</formula></cfRule>`;
      else if (g.op === 'empty') rule = `<cfRule type="containsBlanks" dxfId="${id}" priority="${prio++}"><formula>LEN(TRIM(${tl}))=0</formula></cfRule>`;
      else if (g.op === 'notempty') rule = `<cfRule type="notContainsBlanks" dxfId="${id}" priority="${prio++}"><formula>LEN(TRIM(${tl}))&gt;0</formula></cfRule>`;
      else rule = `<cfRule type="cellIs" dxfId="${id}" priority="${prio++}" operator="${OPS[g.op]}"><formula>${esc(lit(g.v1))}</formula></cfRule>`;
      x += `<conditionalFormatting sqref="${sq(g)}">${rule}</conditionalFormatting>`;
    }
    if (sh.dv?.length) {
      x += `<dataValidations count="${sh.dv.length}">` + sh.dv.map((g) => {
        const base = `allowBlank="1" showErrorMessage="1" sqref="${sq(g)}"`;
        if (g.kind === 'list') return `<dataValidation type="list" ${base}><formula1>${esc('"' + (g.items ?? []).join(',').replace(/"/g, '""') + '"')}</formula1></dataValidation>`;
        const both = g.min != null && g.max != null;
        const op = both ? 'between' : g.min != null ? 'greaterThanOrEqual' : 'lessThanOrEqual';
        return `<dataValidation type="${g.kind}" operator="${op}" ${base}><formula1>${g.min ?? g.max ?? 0}</formula1>${both ? `<formula2>${g.max}</formula2>` : ''}</dataValidation>`;
      }).join('') + '</dataValidations>';
    }
    return x;
  });
  return { dxfs: dxfs.length ? `<dxfs count="${dxfs.length}">${dxfs.join('')}</dxfs>` : '', sheetXml };
}

const kidsOf = (el: Element, n: string) => Array.from(el.getElementsByTagName(n));
const rectOf = (sqref: string): Rect | null => {
  const [a, b] = sqref.split(' ')[0].split(':'); const p = parseAddr(a), q = parseAddr(b ?? a);
  return p && q ? { r1: Math.min(p.r, q.r), c1: Math.min(p.c, q.c), r2: Math.max(p.r, q.r), c2: Math.max(p.c, q.c) } : null;
};
const unlit = (f: string | null | undefined) => { const s = (f ?? '').trim(); const m = /^"(.*)"$/.exec(s); return m ? m[1].replace(/""/g, '"') : s; };
const colorOf = (e: Element | null): string | undefined => { const v = e?.getAttribute('rgb'); return v && /^[0-9a-f]{6,8}$/i.test(v) ? '#' + v.slice(-6).toLowerCase() : undefined; };

export function readRules(sheetDoc: Document, stylesDoc: Document | null, sh: Sheet) {
  const dxf = stylesDoc ? kidsOf(stylesDoc.documentElement, 'dxf') : [];
  const style = (i: number) => {
    const d = dxf[i]; if (!d) return {};
    const font = d.getElementsByTagName('font')[0]; const fill = d.getElementsByTagName('fill')[0];
    const pf = fill?.getElementsByTagName('patternFill')[0];
    return { b: !!font?.getElementsByTagName('b')[0], color: colorOf(font?.getElementsByTagName('color')[0] ?? null), bg: colorOf(pf?.getElementsByTagName('bgColor')[0] ?? null) ?? colorOf(pf?.getElementsByTagName('fgColor')[0] ?? null) };
  };
  const back: Record<string, CondOp> = { greaterThan: 'gt', lessThan: 'lt', greaterThanOrEqual: 'ge', lessThanOrEqual: 'le', equal: 'eq', notEqual: 'ne', between: 'between' };
  for (const cf of kidsOf(sheetDoc.documentElement, 'conditionalFormatting')) {
    const g = rectOf(cf.getAttribute('sqref') ?? ''); if (!g) continue;
    for (const r of kidsOf(cf, 'cfRule')) {
      const type = r.getAttribute('type'); const fs = kidsOf(r, 'formula').map((f) => f.textContent ?? '');
      const st = style(parseInt(r.getAttribute('dxfId') ?? '-1', 10));
      let rule: CondRule | null = null;
      if (type === 'cellIs' && back[r.getAttribute('operator') ?? '']) rule = { ...g, op: back[r.getAttribute('operator')!], v1: unlit(fs[0]), v2: fs[1] != null ? unlit(fs[1]) : undefined };
      else if (type === 'containsText') rule = { ...g, op: 'contains', v1: r.getAttribute('text') ?? '' };
      else if (type === 'containsBlanks') rule = { ...g, op: 'empty' };
      else if (type === 'notContainsBlanks') rule = { ...g, op: 'notempty' };
      if (rule) (sh.cf ??= []).push({ ...rule, ...st });
    }
  }
  for (const d of kidsOf(sheetDoc.documentElement, 'dataValidation')) {
    const g = rectOf(d.getAttribute('sqref') ?? ''); if (!g) continue;
    const type = d.getAttribute('type'); const f1 = d.getElementsByTagName('formula1')[0]?.textContent ?? '', f2 = d.getElementsByTagName('formula2')[0]?.textContent ?? '';
    if (type === 'list' && /^".*"$/.test(f1.trim())) (sh.dv ??= []).push({ ...g, kind: 'list', items: unlit(f1).split(',').map((x) => x.trim()).filter(Boolean) });
    else if (type === 'whole' || type === 'decimal') {
      const op = d.getAttribute('operator') ?? 'between'; const a = num(f1) ?? undefined, b = num(f2) ?? undefined;
      (sh.dv ??= []).push({ ...g, kind: type, min: op === 'between' || op === 'greaterThanOrEqual' ? a : op === 'greaterThan' && a != null ? a : undefined, max: op === 'between' ? b : op === 'lessThanOrEqual' ? a : undefined });
    }
  }
}
