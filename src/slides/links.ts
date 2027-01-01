// Łączniki przyczepione do kształtów: miejsca zaczepienia, przebieg linii i przesuwanie jej razem z kształtem.
import { canFlip, isLine, validRotation, type El } from './model';
import { connectorOf, shapeAdjust, shapeRatios, type Connector } from './paint';

/** Koniec linii przyczepiony do obiektu: `x`, `y` – miejsce w jego polu (ułamki, przed odbiciem i obrotem), `site` – numer miejsca z PowerPointa. */
export interface LineEnd { id: string; x: number; y: number; site?: number }
export type EndName = 'from' | 'to';
export type Point = [number, number];
/** Kierunek wyjścia z kształtu: 0 w prawo, 1 w dół, 2 w lewo, 3 w górę. */
type Dir = 0 | 1 | 2 | 3;

const r2 = (v: number) => Math.round(v * 100) / 100;
const SIDES: Point[] = [[0.5, 0], [0, 0.5], [0.5, 1], [1, 0.5]];
const E = 0.1464466;
const OVAL: Point[] = [[0.5, 0], [E, E], [0, 0.5], [E, 1 - E], [0.5, 1], [1 - E, 1 - E], [1, 0.5], [1 - E, E]];
/** Kształty, w których PowerPoint ma cztery miejsca: góra, lewo, dół, prawo. */
const FOUR = new Set(['rect', 'roundRect', 'flowChartProcess', 'flowChartAlternateProcess', 'flowChartDecision', 'flowChartTerminator', 'flowChartPredefinedProcess', 'wedgeRectCallout', 'wedgeRoundRectCallout']);

export const canAttach = (el: El) => !isLine(el.type) && el.w > 0 && el.h > 0;
/** Miejsca zaczepienia; `known` = numery zgadzają się z PowerPointem. */
export function sitesOf(el: El): { points: Point[]; known: boolean } {
  const prst = el.type === 'rect' ? el.geom?.prst : undefined, q = shapeRatios(el.type, el.w, el.h, el.geom?.av);
  if (prst) return prst === 'flowChartConnector' ? { points: OVAL, known: true } : prst === 'flowChartInputOutput' ? { points: [[0.5, 0], [0.1, 0.5], [0.5, 1], [0.9, 0.5]], known: false } : { points: SIDES, known: FOUR.has(prst) };
  switch (el.type) {
    case 'ellipse': return { points: OVAL, known: true };
    case 'triangle': { const a = Math.min(1, Math.max(0, shapeAdjust(el.geom?.av, 0, 50000) / 100000)); return { points: [[a, 0], [a / 2, 0.5], [0, 1], [a, 1], [1, 1], [(1 + a) / 2, 0.5]], known: true }; }
    case 'rightTriangle': return { points: [[0, 0], [0, 0.5], [0, 1], [0.5, 1], [1, 1], [0.5, 0.5]], known: true };
    case 'hexagon': { const a = q?.[0] ?? 0.25; return { points: [[1, 0.5], [1 - a, 1], [a, 1], [0, 0.5], [a, 0], [1 - a, 0]], known: true }; }
    case 'trapezoid': return { points: [[0.5, 0], [0.125, 0.5], [0.5, 1], [0.875, 0.5]], known: true };
    case 'rightArrow': { const a = q?.[0] ?? 0.5; return { points: [[a, 0], [0, 0.5], [a, 1], [1, 0.5]], known: true }; }
    case 'downArrow': { const a = q?.[0] ?? 0.5; return { points: [[0.5, 0], [0, a], [0.5, 1], [1, a]], known: true }; }
    case 'parallelogram': { const a = (q?.[0] ?? 0.25) / 2; return { points: [[0.5, 0], [a, 0.5], [0.5, 1], [1 - a, 0.5]], known: false }; }
    case 'pentagon': return { points: [[0.5, 0], [0, 0.38], [0.5, 1], [1, 0.38]], known: false };
    case 'star5': return { points: [[0.5, 0], [0, 0.38], [0.19, 1], [0.81, 1], [1, 0.38]], known: false };
    case 'octagon': case 'chevron': return { points: el.type === 'chevron' ? [[0.5, 0], [1 - (q?.[0] ?? 0.5), 0.5], [0.5, 1], [1, 0.5]] : SIDES, known: false };
    default: return { points: SIDES, known: !el.geom?.path && !el.geom?.cust };
  }
}
const mirrored = (el: El) => canFlip(el.type) || !!el.geom;
const turn = (el: El) => (validRotation(el.rotation) ? el.rotation * Math.PI / 180 : 0);
export function pointOn(el: El, x: number, y: number): Point {
  if (mirrored(el)) { if (el.fh) x = 1 - x; if (el.fv) y = 1 - y; }
  const a = turn(el), px = (x - 0.5) * el.w, py = (y - 0.5) * el.h;
  return [el.x + el.w / 2 + px * Math.cos(a) - py * Math.sin(a), el.y + el.h / 2 + px * Math.sin(a) + py * Math.cos(a)];
}
function shareOn(el: El, [x, y]: Point): Point {
  const a = -turn(el), px = x - el.x - el.w / 2, py = y - el.y - el.h / 2;
  let u = (px * Math.cos(a) - py * Math.sin(a)) / el.w + 0.5, v = (px * Math.sin(a) + py * Math.cos(a)) / el.h + 0.5;
  if (mirrored(el)) { if (el.fh) u = 1 - u; if (el.fv) v = 1 - v; }
  return [u, v];
}
function dirOf(el: El, end: LineEnd): Dir {
  let { x, y } = end;
  if (mirrored(el)) { if (el.fh) x = 1 - x; if (el.fv) y = 1 - y; }
  const gaps = [1 - x, 1 - y, x, y], side = gaps.indexOf(Math.min(...gaps));
  return ((side + Math.round((el.rotation ?? 0) / 90)) % 4) as Dir;
}
/** Początek i koniec linii. */
export const lineEnds = (l: El): [Point, Point] => [[l.fh ? l.x + l.w : l.x, l.fv ? l.y + l.h : l.y], [l.fh ? l.x : l.x + l.w, l.fv ? l.y : l.y + l.h]];

/** Łącznik z punktów załamań (pierwszy i ostatni to końce); undefined, gdy to nie jest linia łamana pod kątem prostym. */
export function connectorFrom(points: Point[], curved?: boolean): Connector | undefined {
  const n = points.length - 1; if (n < 2 || n > 5) return undefined;
  const vert = Math.abs(points[1][0] - points[0][0]) < Math.abs(points[1][1] - points[0][1]), P = points[0], Q = points[n];
  for (let i = 0; i < n; i++) { const along = (i % 2 === 0) !== vert ? 1 : 0; if (Math.abs(points[i + 1][along] - points[i][along]) > 0.5) return undefined; }
  const share = (i: number, k: 0 | 1) => { const size = Q[k] - P[k]; return Math.abs(size) < 0.05 ? 0.5 : (points[i][k] - P[k]) / size; };
  const main = vert ? 1 : 0, side = vert ? 0 : 1;
  const adj = n === 2 ? [] : n === 3 ? [share(1, main)] : n === 4 ? [share(1, main), share(2, side)] : [share(1, main), share(2, side), share(3, main)];
  return { ...(curved ? { curved: true } : {}), n, adj: adj.map((v) => Math.round(v * 1e5) / 1e5), ...(vert ? { vert: true } : {}) };
}
const GAP = 24;
/** Punkty łącznika wychodzącego z P w kierunku `a` i dochodzącego do Q od strony `b`. */
function route(P: Point, a: Dir, Q: Point, b: Dir): Point[] {
  // Liczymy tak, jakby linia wychodziła w prawo, a na końcu obracamy.
  const spin = ([x, y]: Point, k: number): Point => (k === 0 ? [x, y] : k === 1 ? [-y, x] : k === 2 ? [-x, -y] : [y, -x]);
  const [dx, dy] = spin([Q[0] - P[0], Q[1] - P[1]], (4 - a) % 4), to = (b - a + 4) % 4;
  let p: Point[];
  if (to === 2) {
    const my = Math.abs(dy) > 2 * GAP ? dy / 2 : Math.min(0, dy) - 2 * GAP;
    p = dx > 0 ? [[dx / 2, 0], [dx / 2, dy]] : [[GAP, 0], [GAP, my], [dx - GAP, my], [dx - GAP, dy]];
  } else if (to === 0) { const mx = Math.max(0, dx) + GAP; p = [[mx, 0], [mx, dy]]; }
  else {
    const up = to === 3 ? 1 : -1, d = dy * up; // kształt docelowy odwrócony tak, by linia wchodziła z góry
    if (dx > 0 && d > 0) p = [[dx, 0]];
    else { const mx = dx > 2 * GAP ? dx / 2 : Math.max(0, dx) + GAP, my = (d > 2 * GAP ? d / 2 : Math.min(0, d) - GAP) * up; p = [[mx, 0], [mx, my], [dx, my]]; }
  }
  return ([[0, 0], ...p, [dx, dy]] as Point[]).map((q) => { const [x, y] = spin(q, a); return [x + P[0], y + P[1]]; });
}
/** Ustawia końce linii; łącznik łamany dostaje nowy przebieg, gdy znane są strony kształtów. */
export function placeLine(l: El, P: Point, Q: Point, a?: Dir, b?: Dir) {
  const old = connectorOf(l);
  let [qx, qy] = Q;
  if (old && (a !== undefined || b !== undefined)) {
    const from = a ?? (((b as number) + 2) % 4) as Dir, to = b ?? ((from + 2) % 4) as Dir;
    // Regulacje są ułamkami szerokości i wysokości, więc przy bocznym obejściu pole nie może mieć zerowego boku.
    if (Math.abs(qx - P[0]) < 0.1) qx = P[0] + 0.1;
    if (Math.abs(qy - P[1]) < 0.1) qy = P[1] + 0.1;
    const next = connectorFrom(route(P, from, [qx, qy], to), old.curved);
    if (next) {
      const own = next.n === old.n && !next.vert === !old.vert && next.n === 3 && (from + 2) % 4 === to && old.adj[0] > 0 && old.adj[0] < 1;
      l.conn = own ? old : next;
    }
  }
  l.x = r2(Math.min(P[0], qx)); l.y = r2(Math.min(P[1], qy)); l.w = r2(Math.abs(qx - P[0])); l.h = r2(Math.abs(qy - P[1]));
  if (!l.w && !l.h) l.w = 1;
  if (qx < P[0]) l.fh = true; else delete l.fh;
  if (qy < P[1]) l.fv = true; else delete l.fv;
}
/** Prowadzi linię do przyczepionych kształtów. Wolny koniec zostaje na miejscu. */
export function followLine(l: El, els: El[]) {
  const [p, q] = lineEnds(l), at = (e: LineEnd | undefined) => { const t = e && els.find((x) => x.id === e.id); return t && canAttach(t) ? { point: pointOn(t, e!.x, e!.y), dir: dirOf(t, e!) } : undefined; };
  const a = at(l.ends?.from), b = at(l.ends?.to);
  placeLine(l, a?.point ?? p, b?.point ?? q, a?.dir, b?.dir);
}
export function setEnd(l: El, which: EndName, end: LineEnd | undefined) {
  const ends = { ...l.ends }; if (end) ends[which] = end; else delete ends[which];
  if (ends.from || ends.to) l.ends = ends; else delete l.ends;
}
/** Przyczepia koniec odczytany z pliku tam, gdzie linia faktycznie się kończy. */
export function attachWhereItEnds(l: El, which: EndName, target: El | undefined, site?: number) {
  if (!target || !isLine(l.type) || target === l || !canAttach(target)) return;
  const [u, v] = shareOn(target, lineEnds(l)[which === 'from' ? 0 : 1]), { points, known } = sitesOf(target);
  if (!Number.isFinite(u) || !Number.isFinite(v)) return;
  const off = Math.max(-u, u - 1, -v, v - 1);
  if (site === undefined && known) { const i = points.findIndex(([x, y]) => Math.hypot((x - u) * target.w, (y - v) * target.h) < 1.5); if (i >= 0) site = i; }
  if (off * Math.max(target.w, target.h) > 6) return; // linia kończy się daleko od kształtu
  setEnd(l, which, { id: target.id, x: Math.round(u * 1e5) / 1e5, y: Math.round(v * 1e5) / 1e5, ...(site !== undefined ? { site } : {}) });
}
/** Najbliższe miejsce zaczepienia w promieniu `radius`. */
export function nearestSite(els: El[], line: El, at: Point, radius: number): { end: LineEnd; point: Point } | undefined {
  let best: { end: LineEnd; point: Point } | undefined, dist = radius;
  for (const el of els) {
    if (el === line || !canAttach(el)) continue;
    const { points, known } = sitesOf(el);
    points.forEach(([x, y], i) => { const point = pointOn(el, x, y), d = Math.hypot(point[0] - at[0], point[1] - at[1]); if (d <= dist) { dist = d; best = { end: { id: el.id, x, y, ...(known ? { site: i } : {}) }, point }; } });
  }
  return best;
}
/** Nowa linia między dwoma kształtami: łączy najbliższe sobie boki. */
export function joinShapes(l: El, a: El, b: El) {
  let best = Infinity;
  const side = ([x, y]: Point) => Math.min(x, y, 1 - x, 1 - y) < 0.13 && (Math.abs(x - 0.5) < 0.01 || Math.abs(y - 0.5) < 0.2);
  const A = sitesOf(a), B = sitesOf(b);
  A.points.forEach((p, i) => { if (!side(p)) return; B.points.forEach((q, j) => {
    if (!side(q)) return;
    const s = pointOn(a, ...p), t = pointOn(b, ...q), d = Math.hypot(s[0] - t[0], s[1] - t[1]);
    if (d < best - 0.01) { best = d; l.ends = { from: { id: a.id, x: p[0], y: p[1], ...(A.known ? { site: i } : {}) }, to: { id: b.id, x: q[0], y: q[1], ...(B.known ? { site: j } : {}) } }; }
  }); });
  followLine(l, [a, b]);
}
/** Zmienia linię prostą w łamaną lub zaokrągloną i z powrotem. */
export function reshapeLine(l: El, kind: 'straight' | 'bent' | 'curved', els: El[]) {
  if (kind === 'straight') delete l.conn;
  else l.conn = l.conn ? { ...l.conn, curved: kind === 'curved' || undefined } : { ...(kind === 'curved' ? { curved: true } : {}), n: 3, adj: [0.5], ...(l.h > l.w ? { vert: true } : {}) };
  if (l.ends) followLine(l, els);
}
const GEOMETRY = ['x', 'y', 'w', 'h', 'rotation', 'fh', 'fv', 'geom'] as const;
const sameBox = (a: El, b: El) => GEOMETRY.every((k) => JSON.stringify(a[k] || undefined) === JSON.stringify(b[k] || undefined));
/** Po zmianie na slajdzie: linia idzie za kształtem, a przesunięta osobno odczepia się. Zwraca true, gdy coś zmieniono. */
export function settleLines(els: El[], before: (id: string) => El | undefined): boolean {
  let changed = false;
  for (const l of els) {
    if (!l.ends) continue;
    if (!isLine(l.type)) { delete l.ends; changed = true; continue; }
    const was = before(l.id), moved = !!was && !sameBox(l, was);
    let follow = false;
    for (const which of ['from', 'to'] as const) {
      const end = l.ends?.[which]; if (!end) continue;
      const target = els.find((x) => x.id === end.id);
      if (!target || !canAttach(target)) { setEnd(l, which, undefined); changed = true; continue; }
      const old = before(target.id), at = pointOn(target, end.x, end.y), own = lineEnds(l)[which === 'from' ? 0 : 1];
      if (old && !sameBox(target, old)) follow = true;
      else if (moved && Math.hypot(at[0] - own[0], at[1] - own[1]) > 1.5) { setEnd(l, which, undefined); changed = true; }
    }
    if (follow && l.ends) {
      const key = JSON.stringify(l); followLine(l, els);
      if (JSON.stringify(l) !== key) changed = true;
    }
  }
  return changed;
}
/** Kopie obiektów trzymają się kopii swoich kształtów. */
export function remapEnds(els: El[], ids: Map<string, string>) {
  for (const l of els) for (const which of ['from', 'to'] as const) { const end = l.ends?.[which]; if (end) { const id = ids.get(end.id); setEnd(l, which, id ? { ...end, id } : undefined); } }
}

/** Ścieżka łącznika z LibreOffice (svg:d) -> opis łącznika. */
export function connectorFromPath(d: string): Connector | undefined {
  const t = d.match(/[A-Za-z]|[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/g) ?? []; if (t.length > 200) return undefined;
  const p: Point[] = [], bends: Point[] = []; let i = 0, cmd = '', x = 0, y = 0, curve = false;
  while (i < t.length) {
    if (/^[A-Za-z]$/.test(t[i])) cmd = t[i++];
    const C = cmd.toUpperCase(), rel = cmd !== C, val = (o: number) => Number(t[i++]) + (rel ? o : 0);
    if (C === 'M' || C === 'L') { x = val(x); y = val(y); } else if (C === 'H') x = val(x); else if (C === 'V') y = val(y);
    else if (C === 'C') { const a = val(x), b = val(y), c = val(x), e = val(y); bends.push([a - x, b - y]); x = val(x); y = val(y); bends.push([x - c, y - e]); curve = true; }
    else return undefined;
    if (![x, y].every(Number.isFinite)) return undefined;
    const q = p[p.length - 1], o = p[p.length - 2];
    if (q && Math.hypot(q[0] - x, q[1] - y) < 0.5) continue;
    if (q && o && ((Math.abs(o[0] - q[0]) < 0.5 && Math.abs(q[0] - x) < 0.5) || (Math.abs(o[1] - q[1]) < 0.5 && Math.abs(q[1] - y) < 0.5))) p.pop();
    p.push([x, y]);
  }
  // Łącznik akurat biegnący prosto dalej jest łamany: zagnie się, gdy kształt się przesunie.
  if (!curve && p.length === 2) { const dx = Math.abs(p[1][0] - p[0][0]), dy = Math.abs(p[1][1] - p[0][1]); return Math.min(dx, dy) < 0.5 ? { n: 3, adj: [0.5], ...(dy > dx ? { vert: true } : {}) } : undefined; }
  if (!curve) return connectorFrom(p);
  const tall = ([a, b]: Point) => Math.abs(b) > Math.abs(a), first = tall(bends[0]), last = tall(bends[bends.length - 1]);
  return { curved: true, n: first === last ? 3 : 2, adj: first === last ? [0.5] : [], ...(first ? { vert: true } : {}) };
}
