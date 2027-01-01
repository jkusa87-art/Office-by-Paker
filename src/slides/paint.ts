// Wygląd obiektów slajdu, którego nie opisuje sam kolor: gradienty, cienie, łączniki łamane i zaokrąglone, znaki punktorów.
import type { El } from './model';

const HEX = /^#[0-9a-f]{6}$/i;
const num = (v: number) => String(Math.round(v * 1000) / 1000);
const unit = (n: unknown): n is number => typeof n === 'number' && Number.isFinite(n) && n >= 0 && n <= 1;

/** `base` to kolor, który pokazujemy jako wypełnienie. Gdy ktoś go zmieni, gradient przestaje obowiązywać. Kąt jak w PowerPoincie: 0 = w prawo, 90 = w dół. */
export interface Gradient { base: string; kind: 'linear' | 'radial'; angle: number; stops: { at: number; color: string; opacity?: number }[] }
export interface Shadow { dx: number; dy: number; blur: number; color: string; opacity: number }

export function makeGradient(kind: Gradient['kind'], angle: number, stops: Gradient['stops']): Gradient | undefined {
  const list = stops.filter((s) => unit(s.at) && HEX.test(s.color)).map((s) => ({ ...s, color: s.color.toLowerCase() })).sort((a, b) => a.at - b.at);
  if (list.length < 2 || list.length > 100 || !Number.isFinite(angle)) return undefined;
  const after = list.findIndex((s) => s.at >= 0.5), b = list[after < 0 ? list.length - 1 : after], a = list[Math.max(0, (after < 0 ? list.length : after) - 1)];
  const t = b.at > a.at ? Math.min(1, Math.max(0, (0.5 - a.at) / (b.at - a.at))) : 0;
  const base = '#' + [1, 3, 5].map((i) => Math.round(parseInt(a.color.slice(i, i + 2), 16) * (1 - t) + parseInt(b.color.slice(i, i + 2), 16) * t).toString(16).padStart(2, '0')).join('');
  return { base, kind, angle: ((angle % 360) + 360) % 360, stops: list };
}
/** Gradient, który nadal obowiązuje i ma poprawne dane (szkic albo schowek mogą być uszkodzone). */
export function gradientOf(el: Pick<El, 'fill' | 'grad'>): Gradient | undefined {
  const g = el.grad;
  return g && el.fill === g.base && Array.isArray(g.stops) && g.stops.length > 1 && g.stops.length <= 100 && Number.isFinite(g.angle) &&
    g.stops.every((s) => unit(s?.at) && HEX.test(s.color) && (s.opacity === undefined || unit(s.opacity))) ? g : undefined;
}
export function shadowOf(el: Pick<El, 'shadow'>): Shadow | undefined {
  const s = el.shadow;
  return s && [s.dx, s.dy, s.blur].every((n) => Number.isFinite(n) && Math.abs(n) <= 2000) && s.blur >= 0 && HEX.test(s.color) && unit(s.opacity) ? s : undefined;
}
const rgba = (c: string, o = 1) => `rgba(${[1, 3, 5].map((i) => parseInt(c.slice(i, i + 2), 16)).join(',')},${num(o)})`;
export function gradientCss(g: Gradient, opacity = 1): string {
  const stops = g.stops.map((s) => `${rgba(s.color, (s.opacity ?? 1) * opacity)} ${num(s.at * 100)}%`).join(', ');
  return g.kind === 'radial' ? `radial-gradient(ellipse farthest-corner at center, ${stops})` : `linear-gradient(${num(g.angle + 90)}deg, ${stops})`;
}
/** Definicja gradientu SVG w układzie kształtu (0–1). */
export function gradientSvg(g: Gradient, id: string): string {
  const stops = g.stops.map((s) => `<stop offset="${num(s.at)}" stop-color="${s.color}"${s.opacity !== undefined ? ` stop-opacity="${num(s.opacity)}"` : ''}/>`).join('');
  if (g.kind === 'radial') return `<radialGradient id="${id}" cx="0.5" cy="0.5" r="0.707">${stops}</radialGradient>`;
  const a = g.angle * Math.PI / 180, x = Math.cos(a), y = Math.sin(a), k = (Math.abs(x) + Math.abs(y)) / 2;
  return `<linearGradient id="${id}" x1="${num(0.5 - x * k)}" y1="${num(0.5 - y * k)}" x2="${num(0.5 + x * k)}" y2="${num(0.5 + y * k)}">${stops}</linearGradient>`;
}
/** Cień ma stały kierunek na slajdzie, także gdy obiekt jest obrócony. */
export function shadowCss(s: Shadow, rotation = 0): string {
  const a = -rotation * Math.PI / 180, x = s.dx * Math.cos(a) - s.dy * Math.sin(a), y = s.dx * Math.sin(a) + s.dy * Math.cos(a);
  return `drop-shadow(${num(x)}px ${num(y)}px ${num(s.blur / 2)}px ${rgba(s.color, s.opacity)})`;
}

// ---------- łączniki ----------
/** Łącznik z PowerPointa: `n` = 2–5 (liczba odcinków), `adj` = miejsca załamań (0–1), `vert` = pierwszy odcinek pionowy. */
export interface Connector { curved?: boolean; n: number; adj: number[]; vert?: boolean }
const DEFAULT_ADJ: Record<number, number[]> = { 2: [], 3: [0.5], 4: [0.5, 0.5], 5: [0.5, 0.5, 0.5] };
export function connectorOf(el: Pick<El, 'conn' | 'type'>): Connector | undefined {
  const c = el.conn;
  return c && (el.type === 'line' || el.type === 'arrow') && DEFAULT_ADJ[c.n] && Array.isArray(c.adj) && c.adj.length === c.n - 2 && c.adj.every((v) => Number.isFinite(v) && Math.abs(v) <= 1000) ? c : undefined;
}
export function makeConnector(prst: string, adj: (number | undefined)[]): Connector | undefined {
  const m = /^(bent|curved)Connector([2-5])$/.exec(prst); if (!m) return undefined;
  const n = Number(m[2]);
  return { ...(m[1] === 'curved' ? { curved: true } : {}), n, adj: DEFAULT_ADJ[n].map((d, i) => adj[i] ?? d) };
}
/** Ten sam łącznik czytany od drugiego końca. */
export const reverseConnector = (c: Connector): Connector => {
  const vert = c.n % 2 ? c.vert : !c.vert;
  return { ...(c.curved ? { curved: true } : {}), n: c.n, adj: c.adj.map((v) => 1 - v).reverse(), ...(vert ? { vert: true } : {}) };
};
/** Punkty załamań od początku do końca łącznika, w prostokącie w×h (fh/fv: początek z prawej / z dołu). */
export function connectorPoints(c: Connector, w: number, h: number, fh?: boolean, fv?: boolean): [number, number][] {
  const a = c.adj, raw: [number, number][] = c.n === 2 ? [[0, 0], [1, 0], [1, 1]] : c.n === 3 ? [[0, 0], [a[0], 0], [a[0], 1], [1, 1]] : c.n === 4 ? [[0, 0], [a[0], 0], [a[0], a[1]], [1, a[1]], [1, 1]] : [[0, 0], [a[0], 0], [a[0], a[1]], [a[2], a[1]], [a[2], 1], [1, 1]];
  return raw.map(([p, q]) => { const [x, y] = c.vert ? [q, p] : [p, q]; return [(fh ? 1 - x : x) * w, (fv ? 1 - y : y) * h]; });
}
export function connectorPath(c: Connector, w: number, h: number, fh?: boolean, fv?: boolean, k = 1): string {
  const p = connectorPoints(c, w, h, fh, fv), s = ([x, y]: [number, number]) => `${num(x * k)} ${num(y * k)}`;
  if (!c.curved) return p.map((q, i) => (i ? 'L' : 'M') + s(q)).join(' ');
  let out = 'M' + s(p[0]), from = p[0];
  for (let i = 1; i < p.length - 1; i++) {
    const to: [number, number] = i === p.length - 2 ? p[i + 1] : [(p[i][0] + p[i + 1][0]) / 2, (p[i][1] + p[i + 1][1]) / 2], m = (z: [number, number]): [number, number] => [z[0] + 2 / 3 * (p[i][0] - z[0]), z[1] + 2 / 3 * (p[i][1] - z[1])];
    out += ` C${s(m(from))} ${s(m(to))} ${s(to)}`; from = to;
  }
  return out;
}
/** Obrót i odbicia PowerPointa -> początek łącznika i kierunek pierwszego odcinka. */
export function orientConnector(quarter: number, fh: boolean, fv: boolean): { fh: boolean; fv: boolean; vert: boolean } {
  let x = fh ? 1 : -1, y = fv ? 1 : -1;
  for (let i = 0; i < quarter; i++) [x, y] = [-y, x];
  return { fh: x > 0, fv: y > 0, vert: quarter % 2 === 1 };
}

/** Wartości regulacji kształtu PowerPointa (adj, adj1…) w setkach tysięcznych. */
export function shapeAdjust(av: string | undefined, index: number, fallback: number): number {
  const m = [...(av ?? '').matchAll(/fmla="val (-?\d+)"/g)][index];
  return m ? Number(m[1]) : fallback;
}
/** Promień zaokrąglenia prostokąta względem krótszego boku. */
export const cornerShare = (el: Pick<El, 'geom'>) => Math.min(0.5, Math.max(0, shapeAdjust(el.geom?.av, 0, 16667) / 100000));

// ---------- punktory ----------
const WINGDINGS: Record<string, string> = { '§': '▪', 'ü': '✓', 'Ø': '➢', 'v': '❖', 'q': '❑', 'l': '●', 'n': '■', 'o': '□', 'u': '◆', 'à': '→', 'è': '➔', 'û': '✗', 'þ': '☑', '¨': '◻', 'ð': '⇨', 'w': '⬥', 'J': '☺', 'F': '☞', '«': '★', '²': '❧', 'Ÿ': '•', '·': '•' };
const OPEN_SYMBOL: Record<number, string> = { 0xe00a: '■', 0xe00c: '◆', 0xe006: '✓', 0xe008: '➢', 0xe003: '•', 0xe00e: '★' };
/** Znaki z czcionek symbolicznych zamieniamy na zwykłe, bo bez tej czcionki wyglądają jak litery. */
export function plainBullet(char: string | null | undefined, font?: string | null): string | undefined {
  if (!char) return undefined;
  const code = char.codePointAt(0)!;
  if (OPEN_SYMBOL[code]) return OPEN_SYMBOL[code];
  const c = code >= 0xf020 && code <= 0xf0ff ? String.fromCharCode(code - 0xf000) : char;
  if (/wingdings|webdings/i.test(font ?? '') || (c !== char && !/symbol/i.test(font ?? ''))) return WINGDINGS[c] ?? '•';
  if (/symbol/i.test(font ?? '') && (c === '·' || c !== char)) return '•';
  return char;
}

/** Proporcje kształtów zależne od krótszego boku, tak jak liczy je PowerPoint (ułamki szerokości i wysokości). */
export function shapeRatios(type: string, w: number, h: number, av?: string): number[] | undefined {
  const ss = Math.min(w, h), lim = (v: number) => Math.min(1, Math.max(0, v)), a = (i: number, d: number) => Math.max(0, shapeAdjust(av, i, d)) / 100000;
  if (!(w > 0) || !(h > 0)) return undefined;
  if (type === 'chevron') return [lim(1 - a(0, 50000) * ss / w)];
  if (type === 'rightArrow') return [lim(1 - a(1, 50000) * ss / w), lim((1 - Math.min(1, a(0, 50000))) / 2)];
  if (type === 'downArrow') return [lim(1 - a(1, 50000) * ss / h), lim((1 - Math.min(1, a(0, 50000))) / 2)];
  if (type === 'parallelogram' || type === 'hexagon') return [lim(a(0, 25000) * ss / w)];
  return undefined;
}
/** Odwrotność: regulacje PowerPointa z proporcji zapisanych w ODF. */
export function ratiosToAdjust(type: string, r: number[], w: number, h: number): number[] | undefined {
  const ss = Math.min(w, h), v = (x: number) => Math.round(x * 100000); if (!(ss > 0) || !r.every((x) => x >= 0 && x <= 1)) return undefined;
  if (type === 'chevron' && r.length === 1) return [v((1 - r[0]) * w / ss)];
  if ((type === 'rightArrow' || type === 'downArrow') && r.length === 2) return [v(1 - 2 * r[1]), v((1 - r[0]) * (type === 'rightArrow' ? w : h) / ss)];
  if ((type === 'parallelogram' || type === 'hexagon') && r.length === 1) return [v(r[0] * w / ss)];
  return undefined;
}
