// Dodatkowe kształty prezentacji. Rysujemy je ścieżką w polu 100×100 (tylko M, L, C, Z), a w PPTX zostaje oryginalna geometria.
export interface Geom { prst?: string; av?: string; cust?: string; path?: string }
const n = (v: number) => String(Math.round(v * 100) / 100);
const poly = (...p: [number, number][]) => p.map(([x, y], i) => `${i ? 'L' : 'M'}${n(x)} ${n(y)}`).join(' ') + ' Z';
const star = (k: number, inner: number, start = -90) => poly(...Array.from({ length: k * 2 }, (_, i): [number, number] => { const a = (start + i * 180 / k) * Math.PI / 180, r = i % 2 ? inner : 50; return [50 + r * Math.cos(a), 50 + r * Math.sin(a)]; }));
const regular = (k: number) => poly(...Array.from({ length: k }, (_, i): [number, number] => { const a = (-90 + i * 360 / k) * Math.PI / 180; return [50 + 50 * Math.cos(a), 50 + 50 * Math.sin(a)]; }));
/** Elipsa czterema krzywymi; ccw odwraca kierunek (otwór). */
const oval = (cx: number, cy: number, rx: number, ry: number, ccw = false) => {
  const k = 0.5523, p = ccw ? -1 : 1, y = (d: number) => n(cy + d * ry * p), x = (d: number) => n(cx + d * rx);
  return `M${x(-1)} ${y(0)} C${x(-1)} ${y(-k)} ${x(-k)} ${y(-1)} ${x(0)} ${y(-1)} C${x(k)} ${y(-1)} ${x(1)} ${y(-k)} ${x(1)} ${y(0)} C${x(1)} ${y(k)} ${x(k)} ${y(1)} ${x(0)} ${y(1)} C${x(-k)} ${y(1)} ${x(-1)} ${y(k)} ${x(-1)} ${y(0)} Z`;
};
const CLOUD = 'M20 88 C6 88 0 76 4 66 C-3 56 2 40 14 38 C14 20 32 12 43 22 C50 4 74 4 80 22 C94 22 102 38 95 50 C104 64 94 82 80 80 C74 94 56 96 48 86 C40 96 26 96 20 88 Z';
const tail = (av: string | undefined, dx: number, dy: number): [number, number] => {
  const g = (k: string) => { const m = new RegExp(`name="${k}"\\s+fmla="val (-?\\d+)"`).exec(av ?? ''); return m ? Number(m[1]) / 1000 : undefined; };
  return [50 + (g('adj1') ?? dx), 50 + (g('adj2') ?? dy)];
};
const callout = (av?: string): string => {
  const [x, y] = tail(av, -20.833, 62.5), side = Math.abs(x - 50) > Math.abs(y - 50), a = side ? (y < 50 ? 17 : 58) : x < 50 ? 17 : 58, b = a + 25;
  if (side) return x < 50 ? poly([0, 0], [100, 0], [100, 100], [0, 100], [0, b], [x, y], [0, a]) : poly([0, 0], [100, 0], [100, a], [x, y], [100, b], [100, 100], [0, 100]);
  return y < 50 ? poly([0, 0], [a, 0], [x, y], [b, 0], [100, 0], [100, 100], [0, 100]) : poly([0, 0], [100, 0], [100, 100], [b, 100], [x, y], [a, 100], [0, 100]);
};
const PATHS: Record<string, string | ((av?: string) => string)> = {
  cloud: CLOUD, heart: 'M50 100 C20 72 0 54 0 28 C0 0 40 -8 50 22 C60 -8 100 0 100 28 C100 54 80 72 50 100 Z', sun: star(12, 34), moon: 'M100 0 C40 0 0 22 0 50 C0 78 40 100 100 100 C66 84 50 68 50 50 C50 32 66 16 100 0 Z',
  lightningBolt: poly([39, 0], [60, 28], [51, 32], [76, 56], [68, 60], [100, 100], [46, 69], [56, 64], [23, 45], [35, 39], [0, 18]), plus: poly([25, 0], [75, 0], [75, 25], [100, 25], [100, 75], [75, 75], [75, 100], [25, 100], [25, 75], [0, 75], [0, 25], [25, 25]),
  star4: star(4, 19), star6: star(6, 29), star7: star(7, 34), star8: star(8, 38), star10: star(10, 42), star12: star(12, 38), star16: star(16, 38), star24: star(24, 38), star32: star(32, 38), irregularSeal1: star(11, 31, -80), irregularSeal2: star(14, 33, -70), heptagon: regular(7), decagon: regular(10), dodecagon: regular(12),
  leftRightArrow: poly([0, 50], [22, 0], [22, 25], [78, 25], [78, 0], [100, 50], [78, 100], [78, 75], [22, 75], [22, 100]), upDownArrow: poly([50, 0], [100, 22], [75, 22], [75, 78], [100, 78], [50, 100], [0, 78], [25, 78], [25, 22], [0, 22]),
  quadArrow: poly([50, 0], [66, 20], [57, 20], [57, 43], [80, 43], [80, 34], [100, 50], [80, 66], [80, 57], [57, 57], [57, 80], [66, 80], [50, 100], [34, 80], [43, 80], [43, 57], [20, 57], [20, 66], [0, 50], [20, 34], [20, 43], [43, 43], [43, 20], [34, 20]),
  homePlate: poly([0, 0], [75, 0], [100, 50], [75, 100], [0, 100]), notchedRightArrow: poly([0, 25], [68, 25], [68, 0], [100, 50], [68, 100], [68, 75], [0, 75], [14, 50]), stripedRightArrow: poly([16, 25], [68, 25], [68, 0], [100, 50], [68, 100], [68, 75], [16, 75]) + ' ' + poly([0, 25], [4, 25], [4, 75], [0, 75]) + ' ' + poly([7, 25], [13, 25], [13, 75], [7, 75]),
  bentUpArrow: poly([0, 75], [62, 75], [62, 25], [50, 25], [75, 0], [100, 25], [88, 25], [88, 100], [0, 100]), frame: poly([0, 0], [100, 0], [100, 100], [0, 100]) + ' ' + poly([12, 12], [12, 88], [88, 88], [88, 12]), halfFrame: poly([0, 0], [100, 0], [67, 33], [33, 33], [33, 67], [0, 100]), corner: poly([0, 0], [50, 0], [50, 50], [100, 50], [100, 100], [0, 100]), diagStripe: poly([0, 50], [50, 0], [100, 0], [0, 100]),
  donut: oval(50, 50, 50, 50) + ' ' + oval(50, 50, 25, 25, true), can: 'M0 12 C0 -4 100 -4 100 12 L100 88 C100 104 0 104 0 88 Z', cube: poly([0, 25], [25, 0], [100, 0], [100, 75], [75, 100], [0, 100]), teardrop: 'M100 0 L50 0 C22 0 0 22 0 50 C0 78 22 100 50 100 C78 100 100 78 100 50 Z', smileyFace: oval(50, 50, 50, 50) + ' ' + oval(34, 36, 5, 6, true) + ' ' + oval(66, 36, 5, 6, true) + ' M24 66 C36 82 64 82 76 66 L73 64 C62 77 38 77 27 64 Z',
  snip1Rect: poly([0, 0], [83, 0], [100, 17], [100, 100], [0, 100]), snip2SameRect: poly([17, 0], [83, 0], [100, 17], [100, 100], [0, 100], [0, 17]), snip2DiagRect: poly([0, 0], [83, 0], [100, 17], [100, 100], [17, 100], [0, 83]), round1Rect: 'M0 0 L83 0 C92 0 100 8 100 17 L100 100 L0 100 Z', round2SameRect: 'M17 0 L83 0 C92 0 100 8 100 17 L100 100 L0 100 L0 17 C0 8 8 0 17 0 Z', round2DiagRect: 'M17 0 L100 0 L100 83 C100 92 92 100 83 100 L0 100 L0 17 C0 8 8 0 17 0 Z',
  plaque: 'M17 0 L83 0 C83 9 91 17 100 17 L100 83 C91 83 83 91 83 100 L17 100 C17 91 9 83 0 83 L0 17 C9 17 17 9 17 0 Z', foldedCorner: poly([0, 0], [100, 0], [100, 83], [83, 100], [0, 100]), bevel: poly([0, 0], [100, 0], [100, 100], [0, 100]), nonIsoscelesTrapezoid: poly([25, 0], [75, 0], [100, 100], [0, 100]),
  mathPlus: poly([38, 13], [62, 13], [62, 38], [87, 38], [87, 62], [62, 62], [62, 87], [38, 87], [38, 62], [13, 62], [13, 38], [38, 38]), mathMinus: poly([13, 38], [87, 38], [87, 62], [13, 62]), mathMultiply: poly([30, 16], [50, 36], [70, 16], [84, 30], [64, 50], [84, 70], [70, 84], [50, 64], [30, 84], [16, 70], [36, 50], [16, 30]), mathEqual: poly([13, 21], [87, 21], [87, 44], [13, 44]) + ' ' + poly([13, 56], [87, 56], [87, 79], [13, 79]),
  wedgeRectCallout: callout, wedgeRoundRectCallout: callout,
  wedgeEllipseCallout: (av) => { const [x, y] = tail(av, -20.833, 62.5), a = Math.atan2(y - 50, x - 50), k = 48; return poly([x, y], ...Array.from({ length: k + 1 }, (_, i): [number, number] => { const t = a + 0.25 + (2 * Math.PI - 0.5) * i / k; return [50 + 50 * Math.cos(t), 50 + 50 * Math.sin(t)]; })); },
  cloudCallout: (av) => { const [x, y] = tail(av, -20.833, 62.5); return `${CLOUD} ${oval(50 + (x - 50) * 0.8, 50 + (y - 50) * 0.8, 5, 5)} ${oval(x, y, 3, 3)}`; },
  ribbon2: poly([0, 17], [38, 17], [38, 0], [62, 0], [62, 17], [100, 17], [88, 58], [100, 100], [70, 100], [70, 83], [30, 83], [30, 100], [0, 100], [12, 58]), ribbon: poly([0, 0], [30, 0], [30, 17], [70, 17], [70, 0], [100, 0], [88, 42], [100, 83], [75, 83], [75, 100], [25, 100], [25, 83], [0, 83], [12, 42]),
  flowChartProcess: poly([0, 0], [100, 0], [100, 100], [0, 100]), flowChartDecision: poly([50, 0], [100, 50], [50, 100], [0, 50]), flowChartInputOutput: poly([20, 0], [100, 0], [80, 100], [0, 100]), flowChartTerminator: 'M16 0 L84 0 C105 0 105 100 84 100 L16 100 C-5 100 -5 0 16 0 Z', flowChartDocument: 'M0 0 L100 0 L100 80 C50 80 50 112 0 93 Z', flowChartConnector: oval(50, 50, 50, 50), flowChartPreparation: poly([20, 0], [80, 0], [100, 50], [80, 100], [20, 100], [0, 50]), flowChartManualInput: poly([0, 20], [100, 0], [100, 100], [0, 100]), flowChartManualOperation: poly([0, 0], [100, 0], [80, 100], [20, 100]), flowChartMagneticDisk: 'M0 16 C0 -5 100 -5 100 16 L100 84 C100 105 0 105 0 84 Z', flowChartOffpageConnector: poly([0, 0], [100, 0], [100, 80], [50, 100], [0, 80]), flowChartDelay: 'M0 0 L50 0 C116 0 116 100 50 100 L0 100 Z', flowChartExtract: poly([50, 0], [100, 100], [0, 100]), flowChartMerge: poly([0, 0], [100, 0], [50, 100]),
};
/** Ścieżka SVG w polu 100×100 albo undefined (rysujemy wtedy prostokąt). */
export function shapePath(g: Geom): string | undefined { const p = g.prst ? PATHS[g.prst] : undefined; return g.path ?? (typeof p === 'function' ? p(g.av) : p); }
export const EXTRA_SHAPES: [string, string][] = [['cloud', 'Chmura'], ['heart', 'Serce'], ['wedgeRectCallout', 'Dymek prostokątny'], ['wedgeEllipseCallout', 'Dymek owalny'], ['cloudCallout', 'Dymek – myśl'], ['plus', 'Krzyż'], ['donut', 'Pierścień'], ['frame', 'Ramka'], ['sun', 'Słońce'], ['moon', 'Księżyc'], ['lightningBolt', 'Błyskawica'], ['smileyFace', 'Uśmiech'],
  ['star4', 'Gwiazda 4'], ['star6', 'Gwiazda 6'], ['star8', 'Gwiazda 8'], ['irregularSeal1', 'Wybuch'], ['ribbon2', 'Wstęga'], ['leftRightArrow', 'Strzałka w obie strony'], ['upDownArrow', 'Strzałka góra–dół'], ['quadArrow', 'Strzałka w cztery strony'], ['notchedRightArrow', 'Strzałka z wcięciem'], ['homePlate', 'Strzałka – pięciokąt'], ['bentUpArrow', 'Strzałka zagięta'],
  ['can', 'Walec'], ['cube', 'Sześcian'], ['teardrop', 'Kropla'], ['plaque', 'Tabliczka'], ['foldedCorner', 'Kartka'], ['corner', 'Narożnik'], ['mathMultiply', 'Znak ×'], ['mathMinus', 'Znak −'], ['mathEqual', 'Znak ='],
  ['flowChartTerminator', 'Schemat: start / koniec'], ['flowChartDecision', 'Schemat: decyzja'], ['flowChartInputOutput', 'Schemat: dane'], ['flowChartDocument', 'Schemat: dokument'], ['flowChartMagneticDisk', 'Schemat: baza danych'], ['flowChartPreparation', 'Schemat: przygotowanie'], ['flowChartDelay', 'Schemat: opóźnienie']];
/** Własna geometria PowerPointa (linie i krzywe z liczbami) -> ścieżka 100×100. */
export function customPath(cust: Element): string | undefined {
  const paths = Array.from(cust.getElementsByTagNameNS('*', 'path')); if (!paths.length) return undefined;
  let out = '';
  for (const p of paths) {
    const w = Number(p.getAttribute('w')), h = Number(p.getAttribute('h')); if (!(w > 0) || !(h > 0)) return undefined;
    let cur: [number, number] = [0, 0];
    for (const c of Array.from(p.children)) {
      if (c.localName === 'close') { out += 'Z '; continue; }
      const pts = Array.from(c.children).filter((x) => x.localName === 'pt').map((x): [number, number] => [Number(x.getAttribute('x')) / w * 100, Number(x.getAttribute('y')) / h * 100]);
      if (!pts.length || pts.some((q) => !q.every(Number.isFinite))) return undefined;
      const s = pts.map((q) => q.map(n).join(' ')).join(' ');
      if (c.localName === 'moveTo') out += `M${s} `; else if (c.localName === 'lnTo') out += `L${s} `; else if (c.localName === 'cubicBezTo' && pts.length === 3) out += `C${s} `;
      else if (c.localName === 'quadBezTo' && pts.length === 2) { const [q, e] = pts, a = [cur[0] + 2 / 3 * (q[0] - cur[0]), cur[1] + 2 / 3 * (q[1] - cur[1])], b = [e[0] + 2 / 3 * (q[0] - e[0]), e[1] + 2 / 3 * (q[1] - e[1])]; out += `C${[...a, ...b, ...e].map(n).join(' ')} `; }
      else return undefined;
      cur = pts[pts.length - 1];
    }
  }
  return out.trim() || undefined;
}
/** Ścieżka ODF (enhanced-path) w polu 21600×21600 i z powrotem. */
export const toOdf = (path: string) => path.replace(/-?\d+(?:\.\d+)?/g, (v) => String(Math.round(Number(v) * 216))).replace(/([MLCZ])/g, ' $1 ').replace(/\s+/g, ' ').trim() + ' N';
export function fromOdf(path: string, box: string): string | undefined {
  const b = box.trim().split(/[\s,]+/).map(Number); if (b.length !== 4 || !b.every(Number.isFinite) || !(b[2] > b[0]) || !(b[3] > b[1]) || !/^[MLCZN\d\s.,-]+$/.test(path)) return undefined;
  let i = 0; const s = path.replace(/([MLCZN])/g, ' $1 ').trim().split(/[\s,]+/).filter((x) => x !== 'N').map((x) => (/^[MLCZ]$/.test(x) ? x : n(i++ % 2 ? (Number(x) - b[1]) / (b[3] - b[1]) * 100 : (Number(x) - b[0]) / (b[2] - b[0]) * 100)));
  return s.some((x) => x === 'NaN') ? undefined : s.join(' ');
}
export function pathToCustom(path: string): string {
  const t = path.trim().split(/\s+/).flatMap((x) => (/^[MLCZ]./.test(x) ? [x[0], x.slice(1)] : [x])), pt = (i: number) => `<a:pt x="${Math.round(Number(t[i]) * 1000)}" y="${Math.round(Number(t[i + 1]) * 1000)}"/>`; let x = '';
  for (let i = 0; i < t.length;) {
    const c = t[i];
    if (c === 'Z') { x += '<a:close/>'; i++; } else if (c === 'M' || c === 'L') { i++; do { x += `<a:${c === 'M' ? 'moveTo' : 'lnTo'}>${pt(i)}</a:${c === 'M' ? 'moveTo' : 'lnTo'}>`; i += 2; } while (i < t.length && /^-?[\d.]/.test(t[i])); }
    else if (c === 'C') { i++; do { x += `<a:cubicBezTo>${pt(i)}${pt(i + 2)}${pt(i + 4)}</a:cubicBezTo>`; i += 6; } while (i < t.length && /^-?[\d.]/.test(t[i])); } else i++;
  }
  return `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="100000" h="100000">${x}</a:path></a:pathLst></a:custGeom>`;
}
