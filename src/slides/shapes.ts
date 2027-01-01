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
const adjust = (av: string | undefined, i: number) => { const m = [...(av ?? '').matchAll(/fmla="val (-?\d+)"/g)][i]; return m ? Number(m[1]) : undefined; };
/** Ścieżka SVG w polu 100×100 albo undefined (rysujemy wtedy prostokąt). */
export function shapePath(g: Geom, w = 100, h = 100): string | undefined {
  // Groty strzałek zależą od krótszego boku, więc w szerokim kształcie nie są rozciągnięte.
  const head = (side: number, i: number) => Math.min(50, Math.max(0, adjust(g.av, i) ?? 50000) / 1000 * Math.min(w, h) / side);
  if (w > 0 && h > 0 && !g.path) {
    if (g.prst === 'homePlate') { const x = 100 - Math.min(100, Math.max(0, adjust(g.av, 0) ?? 50000) / 1000 * Math.min(w, h) / w); return poly([0, 0], [x, 0], [100, 50], [x, 100], [0, 100]); }
    const t = 50 - Math.min(50, Math.max(0, adjust(g.av, 0) ?? 50000) / 2000);
    if (g.prst === 'leftRightArrow') { const x = head(w, 1); return poly([0, 50], [x, 0], [x, t], [100 - x, t], [100 - x, 0], [100, 50], [100 - x, 100], [100 - x, 100 - t], [x, 100 - t], [x, 100]); }
    if (g.prst === 'upDownArrow') { const y = head(h, 1); return poly([50, 0], [100, y], [100 - t, y], [100 - t, 100 - y], [100, 100 - y], [50, 100], [0, 100 - y], [t, 100 - y], [t, y], [0, y]); }
  }
  const p = g.prst ? PATHS[g.prst] : undefined; return g.path ?? (typeof p === 'function' ? p(g.av) : p); }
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

/** Nazwy kształtów LibreOffice -> PowerPoint. */
const ODF_NAMES: Record<string, string> = {
  star4: 'star4', star8: 'star8', star12: 'star12', star24: 'star24', cloud: 'cloud', heart: 'heart', sun: 'sun', moon: 'moon', lightning: 'lightningBolt', smiley: 'smileyFace', cross: 'plus', ring: 'donut', can: 'can', cube: 'cube', frame: 'frame', paper: 'foldedCorner', bang: 'irregularSeal1', teardrop: 'teardrop', 'block-arc': 'blockArc', forbidden: 'noSmoking',
  'left-right-arrow': 'leftRightArrow', 'up-down-arrow': 'upDownArrow', 'quad-arrow': 'quadArrow', 'notched-right-arrow': 'notchedRightArrow', 'striped-right-arrow': 'stripedRightArrow', 'pentagon-right': 'homePlate', 'rectangular-callout': 'wedgeRectCallout', 'round-rectangular-callout': 'wedgeRoundRectCallout', 'round-callout': 'wedgeEllipseCallout', 'cloud-callout': 'cloudCallout', 'vertical-scroll': 'verticalScroll', 'horizontal-scroll': 'horizontalScroll', 'quad-bevel': 'bevel',
  'flowchart-process': 'flowChartProcess', 'flowchart-decision': 'flowChartDecision', 'flowchart-data': 'flowChartInputOutput', 'flowchart-terminator': 'flowChartTerminator', 'flowchart-document': 'flowChartDocument', 'flowchart-connector': 'flowChartConnector', 'flowchart-preparation': 'flowChartPreparation', 'flowchart-manual-input': 'flowChartManualInput', 'flowchart-manual-operation': 'flowChartManualOperation', 'flowchart-magnetic-disk': 'flowChartMagneticDisk', 'flowchart-off-page-connector': 'flowChartOffpageConnector', 'flowchart-delay': 'flowChartDelay', 'flowchart-extract': 'flowChartExtract', 'flowchart-merge': 'flowChartMerge',
};
/** Kształt z pliku ODF: nazwa PowerPointa i regulacje. Pliki z PowerPointa zapisane w LibreOffice mają nazwy „ooxml-…”. */
export function odfPreset(type: string, modifiers: string | null): Geom | undefined {
  const values = (modifiers ?? '').trim().split(/[\s,]+/).filter(Boolean).map(Number), ooxml = /^ooxml-([A-Za-z]\w*)$/.exec(type)?.[1];
  const list = (v: number[]) => (v.length && v.every(Number.isFinite) ? `<a:avLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${v.map((x, i) => `<a:gd name="adj${v.length > 1 ? i + 1 : ''}" fmla="val ${Math.round(x)}"/>`).join('')}</a:avLst>` : undefined);
  if (ooxml) { const av = list(values); return { prst: ooxml, ...(av ? { av } : {}) }; }
  const prst = ODF_NAMES[type]; if (!prst) return undefined;
  const av = /Callout$/.test(prst) && values.length === 2 ? list(values.map((v) => (v / 21600 - 0.5) * 100000)) : undefined;
  return { prst, ...(av ? { av } : {}) };
}
/** Ścieżka ODF z równaniami (draw:equation) -> ścieżka 100×100. Łuki eliptyczne poza ćwiartkami zostawiamy. */
export function evaluateOdfPath(path: string, box: string, modifiers: string, equations: Map<string, string>, w: number, h: number): string | undefined {
  const b = box.trim().split(/[\s,]+/).map(Number), auto = b.length !== 4 || !(b[2] > b[0]) || !(b[3] > b[1]), L = auto ? 0 : b[0], T = auto ? 0 : b[1], W = auto ? w : b[2] - b[0], H = auto ? h : b[3] - b[1];
  const mods = modifiers.trim().split(/[\s,]+/).map(Number), vars: Record<string, number> = { left: L, top: T, right: L + W, bottom: T + H, width: W, height: H, logwidth: w, logheight: h, xstretch: 0, ystretch: 0, hasstroke: 1, hasfill: 1, pi: Math.PI };
  const done = new Map<string, number>(); let steps = 0;
  const calc = (src: string, depth: number): number => {
    if (depth > 40 || ++steps > 20000) throw new Error('equation');
    const t = src.match(/\d+(?:\.\d*)?(?:[eE][+-]?\d+)?|\.\d+|\?\w+|\$\d+|[A-Za-z]\w*|[-+*/(),]/g) ?? []; let i = 0;
    const atom = (): number => {
      const x = t[i++];
      if (x === '-') return -atom(); if (x === '+') return atom();
      if (x === '(') { const v = sum(); if (t[i++] !== ')') throw new Error('equation'); return v; }
      if (x === undefined) throw new Error('equation');
      if (x[0] === '?') return ref(x.slice(1), depth + 1);
      if (x[0] === '$') return mods[Number(x.slice(1))] ?? NaN;
      if (/^[\d.]/.test(x)) return Number(x);
      if (t[i] === '(') {
        i++; const args = [sum()]; while (t[i] === ',') { i++; args.push(sum()); } if (t[i++] !== ')') throw new Error('equation');
        const [p, q, r] = args;
        switch (x) { case 'min': return Math.min(p, q); case 'max': return Math.max(p, q); case 'if': return p > 0 ? q : r; case 'abs': return Math.abs(p); case 'sqrt': return Math.sqrt(p); case 'sin': return Math.sin(p); case 'cos': return Math.cos(p); case 'tan': return Math.tan(p); case 'atan': return Math.atan(p); case 'atan2': return Math.atan2(p, q); default: throw new Error('equation'); }
      }
      if (!(x in vars)) throw new Error('equation');
      return vars[x];
    };
    const product = (): number => { let v = atom(); while (t[i] === '*' || t[i] === '/') v = t[i++] === '*' ? v * atom() : v / atom(); return v; };
    function sum(): number { let v = product(); while (t[i] === '+' || t[i] === '-') v = t[i++] === '+' ? v + product() : v - product(); return v; }
    const v = sum(); if (i !== t.length) throw new Error('equation'); return v;
  };
  const ref = (name: string, depth: number): number => { const hit = done.get(name); if (hit !== undefined) return hit; const f = equations.get(name); if (f === undefined) throw new Error('equation'); const v = calc(f, depth); done.set(name, v); return v; };
  try {
    const t = path.match(/[A-Z]|[?$]?\w+(?:\.\d+)?|-(?:\d+(?:\.\d+)?|\.\d+)/g) ?? []; let out = '', cur: [number, number] = [0, 0], i = 0, cmd = '', turn = false;
    const val = () => { const v = t[i++]; const x = v === undefined ? NaN : /^[?$A-Za-z]/.test(v) ? calc(v, 0) : Number(v); if (!Number.isFinite(x)) throw new Error('path'); return x; };
    const pt = (): [number, number] => [(val() - L) / W * 100, (val() - T) / H * 100], s = (p: [number, number]) => p.map(n).join(' ');
    while (i < t.length) {
      if (/^[A-Z]$/.test(t[i])) { cmd = t[i++]; turn = cmd === 'Y'; if (cmd === 'Z') out += 'Z '; if (/^[ZNFS]$/.test(cmd)) continue; }
      if (cmd === 'M' || cmd === 'L') { cur = pt(); out += `${cmd}${s(cur)} `; if (cmd === 'M') cmd = 'L'; }
      else if (cmd === 'C') { const p = pt(), q = pt(); cur = pt(); out += `C${s(p)} ${s(q)} ${s(cur)} `; }
      else if (cmd === 'X' || cmd === 'Y') {
        const e = pt(), k = 0.5523, p: [number, number] = turn ? [cur[0], cur[1] + (e[1] - cur[1]) * k] : [cur[0] + (e[0] - cur[0]) * k, cur[1]], q: [number, number] = turn ? [e[0] - (e[0] - cur[0]) * k, e[1]] : [e[0], e[1] - (e[1] - cur[1]) * k];
        out += `C${s(p)} ${s(q)} ${s(e)} `; cur = e; turn = !turn;
      } else return undefined;
    }
    return /[LC]/.test(out) && out.length < 200000 ? out.trim() : undefined;
  } catch { return undefined; }
}
/** Ścieżka SVG (draw:path, draw:polygon, draw:polyline) -> ścieżka 100×100. */
export function fromSvgPath(d: string, box: string): string | undefined {
  const b = box.trim().split(/[\s,]+/).map(Number); if (b.length !== 4 || !b.every(Number.isFinite) || d.length > 2000000) return undefined;
  const t = d.match(/[A-Za-z]|[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/g) ?? [], w = b[2] || 1, h = b[3] || 1; let i = 0, cmd = '', x = 0, y = 0, sx = 0, sy = 0, px = 0, py = 0, last = ''; const out: string[] = [];
  const s = (...v: number[]) => v.map((q, k) => n(k % 2 ? (q - b[1]) / h * 100 : (q - b[0]) / w * 100)).join(' '), val = () => { const v = Number(t[i++]); if (!Number.isFinite(v)) throw new Error('path'); return v; };
  try {
    while (i < t.length) {
      if (/^[A-Za-z]$/.test(t[i])) { cmd = t[i++]; if (/z/i.test(cmd)) { out.push('Z'); x = sx; y = sy; last = 'Z'; continue; } }
      const C = cmd.toUpperCase(), r = cmd !== C, dx = r ? x : 0, dy = r ? y : 0;
      if (C === 'M' || C === 'L') { x = val() + dx; y = val() + dy; out.push(`${C}${s(x, y)}`); if (C === 'M') { sx = x; sy = y; cmd = r ? 'l' : 'L'; } }
      else if (C === 'H' || C === 'V') { if (C === 'H') x = val() + dx; else y = val() + dy; out.push(`L${s(x, y)}`); }
      else if (C === 'C' || C === 'S') {
        let a = x, e = y; if (C === 'C') { a = val() + dx; e = val() + dy; } else if (/[CS]/.test(last)) { a = 2 * x - px; e = 2 * y - py; }
        px = val() + dx; py = val() + dy; x = val() + dx; y = val() + dy; out.push(`C${s(a, e, px, py, x, y)}`);
      } else if (C === 'Q' || C === 'T') {
        const ox = x, oy = y; if (C === 'Q') { px = val() + dx; py = val() + dy; } else if (/[QT]/.test(last)) { px = 2 * x - px; py = 2 * y - py; } else { px = x; py = y; }
        x = val() + dx; y = val() + dy; out.push(`C${s(ox + 2 / 3 * (px - ox), oy + 2 / 3 * (py - oy), x + 2 / 3 * (px - x), y + 2 / 3 * (py - y), x, y)}`);
      } else return undefined;
      last = C;
    }
  } catch { return undefined; }
  return out.length > 1 ? out.join(' ') : undefined;
}

/** Kształty z widocznymi ściankami: LibreOffice rysuje je dokładniej pod własną nazwą niż z naszej ścieżki. */
export const ODF_NATIVE: Record<string, string> = { cube: 'cube' };

/** Pole tekstu wewnątrz kształtu (lewo, góra, prawo, dół – ułamki), jak w PowerPoincie. */
const TEXT_BOX: Record<string, [number, number, number, number]> = {
  ellipse: [.146, .146, .146, .146], diamond: [.25, .25, .25, .25], triangle: [.25, .5, .25, 0], rightTriangle: [.083, .583, .417, .083], hexagon: [.125, .125, .125, .125], octagon: [.146, .146, .146, .146], pentagon: [.19, .2, .19, 0], star5: [.31, .38, .31, .24], chevron: [.3, 0, .3, 0], parallelogram: [.17, .1, .17, .1], trapezoid: [.17, .17, .17, 0], rightArrow: [0, .25, .15, .25], downArrow: [.25, 0, .25, .15],
  cloud: [.15, .15, .15, .2], heart: [.17, .25, .17, .33], wedgeEllipseCallout: [.146, .146, .146, .146], cloudCallout: [.15, .15, .15, .2], donut: [.146, .146, .146, .146], can: [0, .2, 0, 0], cube: [0, .25, .25, 0], plus: [0, .25, 0, .25], homePlate: [0, 0, .15, 0], sun: [.28, .28, .28, .28], moon: [.3, .2, .1, .2], smileyFace: [.146, .146, .146, .146], flowChartDecision: [.25, .25, .25, .25], flowChartConnector: [.146, .146, .146, .146], flowChartInputOutput: [.2, 0, .2, 0], flowChartPreparation: [.2, 0, .2, 0], flowChartMagneticDisk: [0, .33, 0, .17], flowChartDocument: [0, 0, 0, .2], flowChartExtract: [.25, .5, .25, 0], flowChartMerge: [.25, 0, .25, .5], star4: [.36, .36, .36, .36], star6: [.25, .25, .25, .25], star8: [.2, .2, .2, .2], leftRightArrow: [.1, .25, .1, .25], upDownArrow: [.25, .1, .25, .1],
};
export function shapeTextBox(type: string, prst: string | undefined, fh?: boolean, fv?: boolean): [number, number, number, number] | undefined {
  const b = TEXT_BOX[prst ?? type]; if (!b) return undefined;
  return [fh ? b[2] : b[0], fv ? b[3] : b[1], fh ? b[0] : b[2], fv ? b[1] : b[3]];
}
