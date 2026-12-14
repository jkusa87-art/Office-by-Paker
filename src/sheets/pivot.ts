// Tabela przestawna: grupuje dane z zakresu (pierwszy wiersz = nagłówki) i zwraca gotową tabelę wartości.
export type PivotFn = 'sum' | 'count' | 'avg' | 'min' | 'max';
export const PIVOT_LABEL: Record<PivotFn, string> = { sum: 'Suma', count: 'Liczba', avg: 'Średnia', min: 'Minimum', max: 'Maksimum' };
export interface PivotSpec { rowField: number; colField: number | null; valField: number; fn: PivotFn }

const label = (v: unknown) => (v === null || v === undefined || v === '' ? '(puste)' : String(v));
function agg(vals: number[], fn: PivotFn): number | null {
  if (fn === 'count') return vals.length;
  if (!vals.length) return null;
  if (fn === 'sum') return vals.reduce((a, b) => a + b, 0);
  if (fn === 'avg') return vals.reduce((a, b) => a + b, 0) / vals.length;
  return fn === 'min' ? Math.min(...vals) : Math.max(...vals);
}

/** rows: dane z nagłówkiem w rows[0]. Wynik: macierz komórek (z wierszem/kolumną sum). */
export function buildPivot(rows: unknown[][], spec: PivotSpec): (string | number | null)[][] {
  const head = rows[0] ?? []; const data = rows.slice(1);
  const rk: string[] = [], ck: string[] = [];
  const cell = new Map<string, number[]>(); const rowAll = new Map<string, number[]>(), colAll = new Map<string, number[]>(); const all: number[] = [];
  const num = (v: unknown) => (typeof v === 'number' ? v : typeof v === 'string' && v.trim() !== '' && isFinite(Number(v.replace(',', '.'))) ? Number(v.replace(',', '.')) : null);
  for (const r of data) {
    const a = label(r[spec.rowField]); const b = spec.colField === null ? '' : label(r[spec.colField]);
    if (!rk.includes(a)) rk.push(a); if (spec.colField !== null && !ck.includes(b)) ck.push(b);
    const raw = r[spec.valField]; const x = spec.fn === 'count' ? (raw === null || raw === undefined || raw === '' ? null : 1) : num(raw);
    if (x === null) continue;
    for (const [m, k] of [[cell, a + '\u0001' + b], [rowAll, a], [colAll, b]] as const) (m.get(k) ?? m.set(k, []).get(k)!).push(x);
    all.push(x);
  }
  const cmp = (p: string, q: string) => p.localeCompare(q, 'pl', { numeric: true });
  rk.sort(cmp); ck.sort(cmp);
  const title = `${PIVOT_LABEL[spec.fn]}: ${label(head[spec.valField])}`;
  const out: (string | number | null)[][] = [];
  if (spec.colField === null) {
    out.push([label(head[spec.rowField]), title]);
    for (const a of rk) out.push([a, agg(rowAll.get(a) ?? [], spec.fn)]);
    out.push(['Razem', agg(all, spec.fn)]);
  } else {
    out.push([`${title} (${label(head[spec.rowField])} \\ ${label(head[spec.colField])})`, ...ck, 'Razem']);
    for (const a of rk) out.push([a, ...ck.map((b) => agg(cell.get(a + '\u0001' + b) ?? [], spec.fn)), agg(rowAll.get(a) ?? [], spec.fn)]);
    out.push(['Razem', ...ck.map((b) => agg(colAll.get(b) ?? [], spec.fn)), agg(all, spec.fn)]);
  }
  return out;
}
