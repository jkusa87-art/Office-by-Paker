// Dodatkowe reguły formatowania warunkowego: paski danych, ikony, formuły, duplikaty, pierwsze/ostatnie, średnia, tekst, daty.
// Oryginalny zapis XLSX zostaje w regule, więc przy zapisie nic nie ginie – także tego, czego nie umiemy pokazać.
import type { ExtraRule, Merge, Sheet } from './model';
import { key } from './model';
import { condMatch, inRect, scaleColor, type CondRule } from './rules';
import { isErr, shiftFormula, type Evaluator } from './formula';

const S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const parsed = new Map<string, Element>();
export function ruleXml(xml: string): Element {
  let e = parsed.get(xml);
  if (!e) { e = new DOMParser().parseFromString(xml, 'application/xml').documentElement; if (parsed.size > 500) parsed.clear(); parsed.set(xml, e); }
  return e;
}
const kid = (e: Element | null | undefined, n: string) => e ? Array.from(e.children).filter((c) => c.localName === n) : [];
export interface CellLook { color?: string; bg?: string; b?: boolean; i?: boolean; u?: boolean; strike?: boolean; bar?: { from: number; to: number; color: string }; icon?: { ch: string; color: string }; hide?: boolean }

const ICONS: [RegExp, [string, string][]][] = [
  [/^3ArrowsGray$/, [['↓', '#7f7f7f'], ['→', '#7f7f7f'], ['↑', '#7f7f7f']]],
  [/^3Arrows$|^3Triangles$/, [['▼', '#d13438'], ['▶', '#e6a700'], ['▲', '#2f855a']]],
  [/^3Flags$/, [['⚑', '#d13438'], ['⚑', '#e6a700'], ['⚑', '#2f855a']]],
  [/^3Symbols/, [['✖', '#d13438'], ['!', '#e6a700'], ['✔', '#2f855a']]],
  [/^3Stars$/, [['☆', '#d69e2e'], ['⯪', '#d69e2e'], ['★', '#d69e2e']]],
  [/^3/, [['●', '#d13438'], ['●', '#e6a700'], ['●', '#2f855a']]],
  [/^4ArrowsGray$/, [['↓', '#7f7f7f'], ['↘', '#7f7f7f'], ['↗', '#7f7f7f'], ['↑', '#7f7f7f']]],
  [/^4Arrows$/, [['↓', '#d13438'], ['↘', '#e6a700'], ['↗', '#e6a700'], ['↑', '#2f855a']]],
  [/^4TrafficLights$|^4RedToBlack$/, [['●', '#404040'], ['●', '#d13438'], ['●', '#e6a700'], ['●', '#2f855a']]],
  [/^4/, [['▂', '#2b6cb0'], ['▄', '#2b6cb0'], ['▆', '#2b6cb0'], ['█', '#2b6cb0']]],
  [/^5ArrowsGray$/, [['↓', '#7f7f7f'], ['↘', '#7f7f7f'], ['→', '#7f7f7f'], ['↗', '#7f7f7f'], ['↑', '#7f7f7f']]],
  [/^5Arrows$/, [['↓', '#d13438'], ['↘', '#e6a700'], ['→', '#e6a700'], ['↗', '#e6a700'], ['↑', '#2f855a']]],
  [/^5Quarters$/, [['○', '#404040'], ['◔', '#404040'], ['◑', '#404040'], ['◕', '#404040'], ['●', '#404040']]],
  [/^5/, [['▁', '#2b6cb0'], ['▂', '#2b6cb0'], ['▄', '#2b6cb0'], ['▆', '#2b6cb0'], ['█', '#2b6cb0']]],
];

/** Liczy wygląd komórek z dodatkowych reguł dla jednego rysowania arkusza (z pamięcią zakresów). */
export function extraLook(sh: Sheet, ev: Evaluator, si: number) {
  const nums = new Map<ExtraRule, number[]>(), counts = new Map<ExtraRule, Map<string, number>>();
  const cells = (g: ExtraRule): [number, number][] => {
    const out: [number, number][] = [];
    const add = (k: string) => { const [r, c] = k.split(',').map(Number); if (g.rects.some((x) => inRect(x, r, c))) out.push([r, c]); };
    for (const k of new Set([...Object.keys(sh.cells), ...ev.spillOf(si).keys()])) add(k);
    return out;
  };
  const numbers = (g: ExtraRule) => {
    let x = nums.get(g);
    if (!x) { x = cells(g).map(([r, c]) => ev.value(si, r, c)).filter((v): v is number => typeof v === 'number').sort((a, b) => a - b); nums.set(g, x); }
    return x;
  };
  const same = (v: unknown) => typeof v + ':' + String(v).toLowerCase();
  const count = (g: ExtraRule) => {
    let x = counts.get(g);
    if (!x) { x = new Map(); for (const [r, c] of cells(g)) { const v = ev.value(si, r, c); if (v === null || v === '') continue; const k = same(v); x.set(k, (x.get(k) ?? 0) + 1); } counts.set(g, x); }
    return x;
  };
  const formula = (g: ExtraRule, f: string, r: number, c: number) => {
    let v = ev.evaluate(shiftFormula(f, r - g.o.r, c - g.o.c), si, r, c);
    if (Array.isArray(v)) v = v[0]?.[0] ?? null;
    return v;
  };
  const limit = (g: ExtraRule, e: Element | undefined, low: boolean): number => {
    const xs = numbers(g), lo = xs[0], hi = xs[xs.length - 1], type = e?.getAttribute('type') ?? (low ? 'min' : 'max'), raw = e?.getAttribute('val') ?? '';
    if (type === 'min' || type === 'autoMin') return type === 'min' ? lo : Math.min(0, lo);
    if (type === 'max' || type === 'autoMax') return type === 'max' ? hi : Math.max(0, hi);
    let n = raw.trim() === '' ? NaN : Number(raw);
    if (!Number.isFinite(n)) { const v = formula(g, raw || '0', g.o.r, g.o.c); n = typeof v === 'number' ? v : 0; }
    if (type === 'percent') return lo + (hi - lo) * n / 100;
    if (type === 'percentile') { const at = (xs.length - 1) * Math.min(100, Math.max(0, n)) / 100, i = Math.floor(at); return xs[i] + ((xs[i + 1] ?? xs[i]) - xs[i]) * (at - i); }
    return n;
  };
  const hexOf = (e: Element | undefined, fallback: string) => { const v = e?.getAttribute('rgb'); return v && /^[0-9a-f]{6,8}$/i.test(v) ? '#' + v.slice(-6).toLowerCase() : fallback; };
  const test = (g: ExtraRule, e: Element, r: number, c: number, v: unknown): boolean => {
    const a = (n: string) => e.getAttribute(n), on = (n: string) => ['1', 'true'].includes(a(n) ?? '');
    const text = v === null || v === undefined ? '' : isErr(v) ? '' : String(v).toLowerCase(), want = (a('text') ?? '').toLowerCase();
    const f = kid(e, 'formula').map((x) => x.textContent ?? '');
    switch (g.type) {
      case 'expression': { const x = formula(g, f[0] ?? '', r, c); return x === true || (typeof x === 'number' && x !== 0); }
      case 'cellIs': {
        const [p, q] = [0, 1].map((i) => f[i] === undefined ? undefined : formula(g, f[i], r, c)); if (isErr(p) || isErr(q) || isErr(v)) return false;
        const back: Record<string, CondRule['op']> = { greaterThan: 'gt', lessThan: 'lt', greaterThanOrEqual: 'ge', lessThanOrEqual: 'le', equal: 'eq', notEqual: 'ne', between: 'between' };
        const op = a('operator') ?? '', s = (x: unknown) => x === null || x === undefined ? '' : String(x);
        const rule = { r1: r, c1: c, r2: r, c2: c, v1: s(p), v2: s(q) };
        return op === 'notBetween' ? v !== null && v !== '' && !condMatch({ ...rule, op: 'between' }, v) : !!back[op] && condMatch({ ...rule, op: back[op] }, v);
      }
      case 'containsText': return !!want && text.includes(want);
      case 'notContainsText': return !text.includes(want);
      case 'beginsWith': return !!want && text.startsWith(want);
      case 'endsWith': return !!want && text.endsWith(want);
      case 'containsBlanks': return text.trim() === '' && !isErr(v);
      case 'notContainsBlanks': return text.trim() !== '' || isErr(v);
      case 'containsErrors': return isErr(v);
      case 'notContainsErrors': return !isErr(v);
      case 'duplicateValues': return v !== null && v !== '' && !isErr(v) && (count(g).get(same(v)) ?? 0) > 1;
      case 'uniqueValues': return v !== null && v !== '' && !isErr(v) && count(g).get(same(v)) === 1;
      case 'top10': {
        if (typeof v !== 'number') return false;
        const xs = numbers(g), rank = Number(a('rank') ?? 10), n = Math.max(1, on('percent') ? Math.floor(xs.length * rank / 100) : rank);
        return on('bottom') ? v <= xs[Math.min(xs.length, n) - 1] : v >= xs[Math.max(0, xs.length - n)];
      }
      case 'aboveAverage': {
        if (typeof v !== 'number') return false;
        const xs = numbers(g), mean = xs.reduce((s, x) => s + x, 0) / xs.length, k = Number(a('stdDev') ?? 0);
        const dev = k ? k * Math.sqrt(xs.reduce((s, x) => s + (x - mean) ** 2, 0) / Math.max(1, xs.length - 1)) : 0, above = !['0', 'false'].includes(a('aboveAverage') ?? '1');
        return above ? v > mean + dev || (on('equalAverage') && v === mean + dev) : v < mean - dev || (on('equalAverage') && v === mean - dev);
      }
      case 'timePeriod': {
        if (typeof v !== 'number') return false;
        const now = new Date(), day = Math.floor(Date.UTC(now.getFullYear(), now.getMonth(), now.getDate()) / 86400000) + 25569, d = Math.floor(v);
        const week = day - now.getDay(), month = (n: number) => Math.floor(Date.UTC(now.getFullYear(), now.getMonth() + n, 1) / 86400000) + 25569;
        const spans: Record<string, [number, number]> = { today: [day, day + 1], yesterday: [day - 1, day], tomorrow: [day + 1, day + 2], last7Days: [day - 6, day + 1], thisWeek: [week, week + 7], lastWeek: [week - 7, week], nextWeek: [week + 7, week + 14], thisMonth: [month(0), month(1)], lastMonth: [month(-1), month(0)], nextMonth: [month(1), month(2)] };
        const z = spans[a('timePeriod') ?? '']; return !!z && d >= z[0] && d < z[1];
      }
      default: return false;
    }
  };
  return (r: number, c: number, v: unknown, base?: { p?: number; look: CellLook }): CellLook => {
    const out: CellLook = {}; let used = false;
    const put = (x: CellLook) => { for (const [k, y] of Object.entries(x)) if (y !== undefined && y !== false && (out as Record<string, unknown>)[k] === undefined) (out as Record<string, unknown>)[k] = y; };
    for (const g of [...(sh.cfx ?? [])].sort((x, y) => x.p - y.p)) {
      if (base && !used && (base.p ?? Infinity) < g.p) { put(base.look); used = true; }
      if (!g.rects.some((x) => inRect(x, r, c))) continue;
      const e = ruleXml(g.xml);
      if (g.type === 'dataBar' || g.type === 'iconSet' || g.type === 'colorScale') {
        if (typeof v !== 'number' || !numbers(g).length) continue;
        const def = kid(e, g.type)[0], vo = kid(def, 'cfvo'), show = !['0', 'false'].includes(def?.getAttribute('showValue') ?? '1');
        if (g.type === 'iconSet') {
          const set = def?.getAttribute('iconSet') ?? '3TrafficLights1', icons = ICONS.find(([re]) => re.test(set))?.[1]; if (!icons) continue;
          let i = 0;
          vo.forEach((x, k) => { if (!k) return; const t = limit(g, x, false); if (['0', 'false'].includes(x.getAttribute('gte') ?? '1') ? v > t : v >= t) i = k; });
          if (['1', 'true'].includes(def?.getAttribute('reverse') ?? '')) i = vo.length - 1 - i;
          const ic = icons[Math.min(i, icons.length - 1)]; put({ icon: { ch: ic[0], color: ic[1] }, hide: !show });
        } else if (g.type === 'dataBar') {
          const lo = limit(g, vo[0], true), hi = limit(g, vo[1], false), color = hexOf(kid(def, 'color')[0], '#638ec6');
          const a = Math.min(lo, 0), span = hi - (lo < 0 ? a : lo) || 1, start = lo < 0 ? a : lo, zero = lo < 0 ? Math.min(1, -a / (hi - a || 1)) : 0;
          const at = Math.min(1, Math.max(0, (v - start) / span)), min = lo < 0 ? 0 : 0.1;
          put({ bar: lo < 0 ? { from: Math.min(zero, at), to: Math.max(zero, at), color: v < 0 ? '#ff0000' : color } : { from: 0, to: min + (0.9 - min) * at, color }, hide: !show });
        } else {
          const colors = kid(def, 'color').map((x) => hexOf(x, '#ffffff'));
          put({ bg: scaleColor(colors, v, limit(g, vo[0], true), limit(g, vo[vo.length - 1], false), vo.length === 3 ? limit(g, vo[1], false) : undefined) });
        }
        continue;
      }
      if (!test(g, e, r, c, v)) continue;
      put(g.st ?? {});
      if (['1', 'true'].includes(e.getAttribute('stopIfTrue') ?? '')) return out;
    }
    if (base && !used) put(base.look);
    return out;
  };
}

const TYPE_LABEL: Record<string, string> = {
  dataBar: 'pasek danych', iconSet: 'zestaw ikon', colorScale: 'skala kolorów', expression: 'formuła', duplicateValues: 'powtarzające się wartości', uniqueValues: 'wartości bez powtórzeń',
  top10: 'pierwsze lub ostatnie', aboveAverage: 'powyżej lub poniżej średniej', beginsWith: 'zaczyna się od', endsWith: 'kończy się na', notContainsText: 'nie zawiera tekstu', containsText: 'zawiera tekst',
  containsErrors: 'błędy', notContainsErrors: 'bez błędów', timePeriod: 'data', cellIs: 'porównanie', containsBlanks: 'puste', notContainsBlanks: 'niepuste',
};
export function extraLabel(g: ExtraRule): string {
  const e = ruleXml(g.xml), f = kid(e, 'formula')[0]?.textContent;
  return (TYPE_LABEL[g.type] ?? g.type) + (g.type === 'expression' || g.type === 'cellIs' ? ' ' + (f ?? '') : e.hasAttribute('text') ? ' ' + e.getAttribute('text') : '');
}
const x = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
export type NewRule = { kind: 'dataBar'; color: string } | { kind: 'iconSet'; set: string } | { kind: 'expression'; formula: string } | { kind: 'duplicateValues' | 'uniqueValues' }
  | { kind: 'top10'; rank: number; bottom: boolean } | { kind: 'aboveAverage'; above: boolean };
/** Tworzy nową regułę z okna formatowania warunkowego. */
export function makeRule(sh: Sheet, rect: Merge, n: NewRule, st: { color?: string; bg?: string; b?: boolean }): ExtraRule {
  const wrap = (attrs: string, inner = '') => `<cfRule xmlns="${S}" type="${n.kind}"${attrs}>${inner}</cfRule>`;
  let xml: string;
  if (n.kind === 'dataBar') xml = wrap('', `<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF${n.color.slice(1).toUpperCase()}"/></dataBar>`);
  else if (n.kind === 'iconSet') { const k = Number(n.set[0]); xml = wrap('', `<iconSet iconSet="${x(n.set)}">${Array.from({ length: k }, (_, i) => `<cfvo type="percent" val="${Math.round(100 * i / k)}"/>`).join('')}</iconSet>`); }
  else if (n.kind === 'expression') xml = wrap('', `<formula>${x(n.formula)}</formula>`);
  else if (n.kind === 'top10') xml = wrap(` rank="${n.rank}"${n.bottom ? ' bottom="1"' : ''}`);
  else if (n.kind === 'aboveAverage') xml = wrap(n.above ? '' : ' aboveAverage="0"');
  else xml = wrap('');
  const styled = n.kind !== 'dataBar' && n.kind !== 'iconSet';
  const argb = (h: string) => 'FF' + h.slice(1).toUpperCase();
  const dxf = styled ? `<dxf xmlns="${S}">${st.color || st.b ? `<font>${st.b ? '<b/>' : ''}${st.color ? `<color rgb="${argb(st.color)}"/>` : ''}</font>` : ''}${st.bg ? `<fill><patternFill patternType="solid"><fgColor rgb="${argb(st.bg)}"/><bgColor rgb="${argb(st.bg)}"/></patternFill></fill>` : ''}</dxf>` : undefined;
  (sh.cf ?? []).forEach((g, i) => { g.p ??= i + 1; }); (sh.scales ?? []).forEach((g, i) => { g.p ??= (sh.cf?.length ?? 0) + i + 1; });
  const p = Math.max(0, ...(sh.cf ?? []).map((g) => g.p!), ...(sh.scales ?? []).map((g) => g.p!), ...(sh.cfx ?? []).map((g) => g.p)) + 1;
  return { rects: [rect], o: { r: rect.r1, c: rect.c1 }, p, type: n.kind, xml, ...(dxf ? { dxf, st } : {}) };
}
void key;
