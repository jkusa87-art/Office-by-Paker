// Formatowanie akapitu (wspólne dla edytora, DOCX i ODT): odstępy w pt, wcięcia w cm.
// Interlinia: "1.5" (wielokrotność), "14pt" (dokładnie), "min14pt" (co najmniej). null = domyślne.
export const FLOW = {keepNext:'data-keep-next', keepLines:'data-keep-lines', widowControl:'data-widow-control', contextualSpacing:'data-contextual-spacing'} as const;
export type Flow = Partial<Record<keyof typeof FLOW, boolean>>;
export function flowData(flow: Flow): string {
  return (Object.keys(FLOW) as (keyof Flow)[]).map(k =>
    typeof flow[k] !== 'boolean' || k==='widowControl'&&flow[k]===true || k==='contextualSpacing'&&flow[k]===false ? '' : ' ' + FLOW[k] + '="' + Number(flow[k]) + '"').join('');
}

export interface ParaFmt {
  spaceBefore?: number | null; spaceAfter?: number | null; lineHeight?: string | null;
  indentLeft?: number | null; indentRight?: number | null; indentFirst?: number | null;
}
export const PARA_KEYS = ['spaceBefore', 'spaceAfter', 'lineHeight', 'indentLeft', 'indentRight', 'indentFirst'] as const;

export type ParaKind = 'p' | 'title' | 'subtitle' | 'h1' | 'h2' | 'h3' | 'h4' | 'h5' | 'h6';

export function paraDefaults(kind: ParaKind): Required<{ [K in keyof ParaFmt]: NonNullable<ParaFmt[K]> }> {
  const d = { spaceBefore: 0, spaceAfter: 6, lineHeight: '1.15', indentLeft: 0, indentRight: 0, indentFirst: 0 };
  if (kind === 'h1') d.spaceBefore = 18;
  else if (kind.startsWith('h')) d.spaceBefore = 12;
  else if (kind === 'title') d.spaceAfter = 8;
  else if (kind === 'subtitle') d.spaceAfter = 10;
  return d;
}

const round = (v: number) => Math.round(v * 100) / 100;

/** Zostawia tylko to, co różni się od domyślnego wyglądu w naszym edytorze. */
export function diffPara(f: ParaFmt, def: ParaFmt): ParaFmt {
  const out: ParaFmt = {};
  for (const k of PARA_KEYS) {
    const v = f[k];
    if (v == null) continue;
    if (k === 'lineHeight') { if (v !== def[k]) out[k] = v as string; continue; }
    if (Math.abs((v as number) - ((def[k] as number) ?? 0)) > (k.startsWith('space') ? 0.3 : 0.03)) (out as any)[k] = round(v as number);
  }
  return out;
}

const DATA: Record<(typeof PARA_KEYS)[number], string> = {
  spaceBefore: 'data-sb', spaceAfter: 'data-sa', lineHeight: 'data-lh', indentLeft: 'data-il', indentRight: 'data-ir', indentFirst: 'data-fi',
};
export { DATA as PARA_DATA };

/** Atrybuty data-* do znacznika w HTML importera. */
export const paraData = (f: ParaFmt): string => PARA_KEYS.map(k => {
  const v=f[k];
  if(v==null || (k==='lineHeight' ? !parseLine(String(v)) : typeof v!=='number'||!Number.isFinite(v)))return '';
  return ` ${DATA[k]}="${v}"`;
}).join('');

export function parseLine(v: unknown): { mode: 'auto' | 'exact' | 'atLeast'; n: number } | null {
  if(typeof v!=='string')return null;
  const m = /^(min)?\s*(\d+(?:\.\d*)?|\.\d+)\s*(pt)?$/.exec(v.trim().replace(',', '.'));
  if (!m) return null;
  const n = parseFloat(m[2]);
  if (!Number.isFinite(n) || !(n > 0)) return null;
  if (!m[3]) return m[1] || n > 10 ? null : { mode: 'auto', n };
  return { mode: m[1] ? 'atLeast' : 'exact', n };
}

/** CSS dla jednego atrybutu. Pojedyncza interlinia w Wordzie to ok. 1,2 wysokości czcionki. */
export function paraCss(k: (typeof PARA_KEYS)[number], v: number | string): string {
  if (k === 'lineHeight') {
    const l = parseLine(String(v));
    if (!l) return '';
    return l.mode === 'auto' ? `line-height:${round(l.n * 1.2)}` : l.mode === 'exact' ? `line-height:${l.n}pt` : `line-height:max(1.2em, ${l.n}pt)`;
  }
  // A corrupt restored attribute must not become a zero or hex CSS length.
  if(typeof v!=='number' && !(typeof v==='string'&&/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(v.trim())))return '';
  const n = Number(v);
  if (!Number.isFinite(n)) return '';
  const prop = { spaceBefore: 'margin-top', spaceAfter: 'margin-bottom', indentLeft: 'margin-left', indentRight: 'margin-right', indentFirst: 'text-indent' }[k];
  return `${prop}:${n}${k.startsWith('space') ? 'pt' : 'cm'}`;
}
