// Wygląd wykresu z pliku: kolory serii, skumulowanie i etykiety danych. Dane wykresu są osobno.
import type { ChartType } from './chart';

export interface ChartPaint {
  stack?: 'stacked' | 'percent';
  labels?: { value?: boolean; percent?: boolean; name?: boolean };
  /** kolor każdej serii; brak = kolor programu */
  colors?: (string | null)[];
  /** kolory punktów pierwszej serii (wycinki koła, pojedyncze słupki) */
  points?: (string | null)[];
}
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const hex = (v: unknown) => (typeof v === 'string' && /^#[0-9a-f]{6}$/i.test(v) ? v.toLowerCase() : null);
const trim = (list: (string | null)[]) => { let n = list.length; while (n && !list[n - 1]) n--; return list.slice(0, n); };
/** Tylko poprawne wartości; undefined, gdy nic nie zostaje. */
export function cleanPaint(value: unknown): ChartPaint | undefined {
  if (!value || typeof value !== 'object') return undefined;
  const p = value as ChartPaint, out: ChartPaint = {};
  if (p.stack === 'stacked' || p.stack === 'percent') out.stack = p.stack;
  const l = p.labels; if (l && (l.value || l.percent || l.name)) out.labels = { ...(l.value ? { value: true } : {}), ...(l.percent ? { percent: true } : {}), ...(l.name ? { name: true } : {}) };
  for (const k of ['colors', 'points'] as const) if (Array.isArray(p[k])) { const list = trim(p[k]!.slice(0, 10000).map(hex)); if (list.length) out[k] = list; }
  return Object.keys(out).length ? out : undefined;
}
export const canStack = (t: ChartType) => t === 'column' || t === 'bar' || t === 'area';
/** Od–do każdego punktu wykresu skumulowanego; wartości ujemne układają się osobno, w dół. */
export function stackRanges(series: { vals: number[]; missing?: boolean[] }[], n: number, percent: boolean): [number, number][][] {
  const up = Array<number>(n).fill(0), down = Array<number>(n).fill(0), at = (s: { vals: number[]; missing?: boolean[] }, i: number) => (s.missing?.[i] || !Number.isFinite(s.vals[i]) ? 0 : s.vals[i]);
  const sum = up.map((_, i) => series.reduce((t, s) => t + Math.abs(at(s, i)), 0));
  return series.map((s) => up.map((_, i) => {
    const raw = at(s, i), v = percent ? (sum[i] ? raw / sum[i] * 100 : 0) : raw, side = v < 0 ? down : up, from = side[i];
    side[i] += v; return [from, side[i]];
  }));
}

const kid = (e: Element | null | undefined, n: string) => (e ? Array.from(e.children).find((c) => c.localName === n) : undefined);
const val = (e: Element | null | undefined, n: string) => kid(e, n)?.getAttribute('val') ?? undefined;
/** Wygląd z chart.xml (PowerPoint, Word). `color` rozwiązuje kolor z elementu wypełnienia, `accent` daje kolor motywu. */
export function readChartPaint(doc: Document, type: ChartType, color: (fill: Element | undefined) => string | undefined, accent: (i: number) => string | undefined): ChartPaint | undefined {
  const plot = doc.getElementsByTagNameNS(C, 'plotArea')[0]; if (!plot) return undefined;
  const kinds = Array.from(plot.children).filter((c) => c.namespaceURI === C && /Chart$/.test(c.localName));
  const sers = kinds.flatMap((k) => Array.from(k.children).filter((e) => e.localName === 'ser')).slice(0, 256); if (!sers.length) return undefined;
  const ink = (pr: Element | undefined, line: boolean) => {
    if (!pr) return undefined;
    const of = (h: Element | undefined) => color(kid(h, 'solidFill')) ?? color(kid(kid(h, 'gradFill'), 'gsLst')?.children[0]);
    return line ? of(kid(pr, 'ln')) ?? of(pr) : of(pr);
  };
  const index = (e: Element, d: number) => { const n = Number(val(e, 'idx')); return Number.isInteger(n) && n >= 0 && n < 10000 ? n : d; };
  const colors = sers.map((s, i) => {
    const line = /^line/.test(s.parentElement!.localName), dots = /^scatter/.test(s.parentElement!.localName);
    return (dots ? ink(kid(kid(s, 'marker'), 'spPr'), false) : undefined) ?? ink(kid(s, 'spPr'), line || dots) ?? accent(index(s, i)) ?? null;
  });
  const one = sers[0], points: (string | null)[] = [], vary = kid(kinds[0], 'varyColors');
  const varied = type === 'pie' || (sers.length === 1 && (type === 'column' || type === 'bar') && !!vary && !/^(0|false)$/.test(vary.getAttribute('val') ?? '1'));
  if (varied) { const n = Math.min(10000, Math.max(0, ...Array.from(one.getElementsByTagNameNS(C, 'ptCount')).map((e) => Number(e.getAttribute('val')) || 0))); for (let i = 0; i < n; i++) points.push(accent(i) ?? null); }
  for (const p of Array.from(one.children).filter((e) => e.localName === 'dPt')) { const c = ink(kid(p, 'spPr'), false), i = index(p, -1); if (c && i >= 0) { while (points.length < i) points.push(null); points[i] = c; } }
  const grouping = val(kinds[0], 'grouping');
  const shown = (e: Element | undefined) => { const on = (n: string) => /^(1|true)$/.test(val(e, n) ?? ''); return e && !on('delete') ? { value: on('showVal'), percent: on('showPercent'), name: on('showCatName') } : undefined; };
  const labels = sers.map((s) => shown(kid(s, 'dLbls')) ?? (kid(s, 'dLbls') ? undefined : shown(kid(s.parentElement, 'dLbls')))).find((l) => l && (l.value || l.percent || l.name));
  return cleanPaint({ ...(canStack(type) && grouping === 'stacked' ? { stack: 'stacked' } : canStack(type) && grouping === 'percentStacked' ? { stack: 'percent' } : {}), labels, colors, points });
}
/** Etykiety danych do chart.xml. */
export const labelsXml = (p: ChartPaint | undefined) => (p?.labels ? `<c:dLbls><c:showLegendKey val="0"/><c:showVal val="${p.labels.value ? 1 : 0}"/><c:showCatName val="${p.labels.name ? 1 : 0}"/><c:showSerName val="0"/><c:showPercent val="${p.labels.percent ? 1 : 0}"/><c:showBubbleSize val="0"/></c:dLbls>` : '');
