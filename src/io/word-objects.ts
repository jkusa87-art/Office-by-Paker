// Kształty, pola tekstowe, wykresy, formanty i pozostałe obiekty dokumentu: odczyt i zapis w DOCX.
import type PakerZip from './paker-zip.mjs';
import { slideChartXml } from '../sheets/xlsx-chart';
import { exportXlsx } from '../sheets/xlsx';
import { newWorkbook, setCell } from '../sheets/model';
import type { ChartType, SeriesKind } from '../sheets/chart';
import { writeForeign, type ForeignCounter, type ForeignObj } from '../sheets/xlsx-foreign';
import { customPath, pathToCustom, shapePath } from '../slides/shapes';
import { escapeXml as esc } from './util';

export interface ShapeData {
  prst: string; cust?: string; path?: string; av?: string; w: number; h: number;
  fill?: string; line?: string; lineW?: number; dash?: 'dash' | 'dot'; rot?: number; fh?: boolean; fv?: boolean;
  /** none = we własnym wierszu; left/right = tekst opływa; front/behind = nad lub pod tekstem w punkcie x,y */
  wrap: 'none' | 'left' | 'right' | 'front' | 'behind'; align?: 'center' | 'right'; x?: number; y?: number;
  anchor?: 't' | 'ctr' | 'b'; pad?: [number, number, number, number]; ink?: string; box?: boolean; grow?: boolean; alt?: string; name?: string;
  /** oryginalny zapis położenia i wyglądu, ważny do pierwszej zmiany */
  anc?: string; ancKey?: string; look?: string; lookKey?: string;
}
export interface DocChart { type: ChartType; title: string; hole?: boolean; cats: string[]; series: { name: string; vals: number[]; missing?: boolean[]; kind?: SeriesKind; sec?: boolean }[] }
export interface ChartNode { ch: DocChart; w: number; h: number; keep?: ForeignObj; key?: string }
export interface KeptNode { keep: ForeignObj; label: string; w: number; h: number; img?: string; from?: string }

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', A = 'http://schemas.openxmlformats.org/drawingml/2006/main', R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing', WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape', C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006', V = 'urn:schemas-microsoft-com:vml', O = 'urn:schemas-microsoft-com:office:office', W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const EMU = 9525;
const kid = (el: Element | null | undefined, name: string) => (el ? Array.from(el.children).find((e) => e.localName === name) ?? null : null);
const xml = (el: Element) => new XMLSerializer().serializeToString(el);
const parse = (s: string) => new DOMParser().parseFromString(s, 'application/xml');
const emu = (px: number) => Math.max(0, Math.round(px * EMU));
const posKey = (s: ShapeData) => JSON.stringify([s.wrap, s.align, s.x, s.y]);
const lookKey = (s: ShapeData) => JSON.stringify([s.prst, s.path, s.av, s.fill, s.line, s.lineW, s.dash, s.rot, s.fh, s.fv, s.anchor, s.pad, s.ink]);

// ---------- kolory motywu
export function themeColors(theme: string | null): Map<string, string> {
  const m = new Map<string, string>(); if (!theme) return m;
  for (const e of Array.from(parse(theme).getElementsByTagNameNS(A, 'clrScheme')[0]?.children ?? [])) { const c = e.firstElementChild, v = c?.getAttribute('lastClr') ?? c?.getAttribute('val'); if (v && /^[0-9a-f]{6}$/i.test(v)) m.set(e.localName, '#' + v.toLowerCase()); }
  for (const [a, b] of [['tx1', 'dk1'], ['bg1', 'lt1'], ['tx2', 'dk2'], ['bg2', 'lt2'], ['phClr', 'accent1']]) if (m.has(b)) m.set(a, m.get(b)!);
  return m;
}
export function colorIn(holder: Element | null | undefined, theme: Map<string, string>): string | undefined {
  const node = holder && Array.from(holder.children).find((e) => /^(srgb|scheme|sys|prst)Clr$/.test(e.localName)); if (!node) return undefined;
  const v = node.getAttribute('val') ?? '', named: Record<string, string> = { black: '#000000', white: '#ffffff', red: '#ff0000', green: '#008000', blue: '#0000ff', yellow: '#ffff00' };
  const base = node.localName === 'srgbClr' ? (/^[0-9a-f]{6}$/i.test(v) ? '#' + v : undefined) : node.localName === 'sysClr' ? '#' + (node.getAttribute('lastClr') ?? '000000') : node.localName === 'prstClr' ? named[v] : theme.get(v);
  if (!base) return undefined;
  let rgb = [1, 3, 5].map((i) => parseInt(base.slice(i, i + 2), 16) / 255); const lim = (x: number) => Math.min(1, Math.max(0, x));
  for (const op of Array.from(node.children)) {
    const k = Number(op.getAttribute('val')) / 100000; if (!Number.isFinite(k)) continue;
    if (op.localName === 'lumMod' || op.localName === 'lumOff') { const hi = Math.max(...rgb), lo = Math.min(...rgb), l = (hi + lo) / 2, t = lim(op.localName === 'lumMod' ? l * k : l + k), s = l === 0 || l === 1 ? 0 : Math.min(t, 1 - t) / Math.min(l, 1 - l); rgb = rgb.map((c) => lim(t + (c - l) * s)); }
    else if (op.localName === 'shade') rgb = rgb.map((c) => c * k); else if (op.localName === 'tint') rgb = rgb.map((c) => lim(1 - (1 - c) * k));
  }
  return '#' + rgb.map((c) => Math.round(c * 255).toString(16).padStart(2, '0')).join('');
}

// ---------- odczyt
/** Kształt z w:drawing (wps:wsp); null, gdy to coś innego albo ma części, których nie edytujemy. */
export function readShape(drawing: Element, theme: Map<string, string>): { data: ShapeData; content: Element | null } | null {
  const holder = Array.from(drawing.children).find((e) => e.localName === 'inline' || e.localName === 'anchor'), gd = holder?.getElementsByTagNameNS(A, 'graphicData')[0];
  const wsp = kid(gd, 'wsp'); if (!holder || !wsp || wsp.namespaceURI !== WPS) return null;
  const sp = kid(wsp, 'spPr'), style = kid(wsp, 'style'), body = kid(wsp, 'bodyPr'), content = kid(kid(wsp, 'txbx'), 'txbxContent');
  const linked = [sp, style].some((e) => e && [e, ...Array.from(e.getElementsByTagName('*'))].some((x) => Array.from(x.attributes).some((a) => a.namespaceURI === R)));
  if (linked && !content) return null; // wypełnienie obrazem zachowujemy w oryginale
  const ref = (n: string) => { const e = kid(style, n); return e && Number(e.getAttribute('idx')) > 0 ? colorIn(e, theme) : undefined; };
  const paint = (e: Element | null) => (!e || kid(e, 'noFill') ? undefined : colorIn(kid(e, 'solidFill'), theme) ?? colorIn(kid(kid(kid(e, 'gradFill'), 'gsLst'), 'gs'), theme) ?? colorIn(kid(kid(e, 'pattFill'), 'fgClr'), theme));
  const ln = kid(sp, 'ln'), ext = kid(holder, 'extent'), num = (e: Element | null, n: string) => Number(e?.getAttribute(n) ?? 0) || 0;
  const geom = kid(sp, 'prstGeom'), cust = kid(sp, 'custGeom'), av = kid(geom, 'avLst'), xf = kid(sp, 'xfrm'), dash = kid(ln, 'prstDash')?.getAttribute('val') ?? '';
  const data: ShapeData = {
    prst: geom?.getAttribute('prst') ?? 'rect', w: Math.max(1, Math.round(num(ext, 'cx') / EMU)), h: Math.max(1, Math.round(num(ext, 'cy') / EMU)), wrap: 'none',
    ...(cust ? { cust: xml(cust), path: customPath(cust) } : {}), ...(av?.children.length ? { av: xml(av) } : {}),
  };
  const fill = kid(sp, 'noFill') ? undefined : paint(sp) ?? ref('fillRef'), line = kid(ln, 'noFill') ? undefined : paint(ln) ?? ref('lnRef');
  if (fill) data.fill = fill; if (line) { data.line = line; data.lineW = ln?.hasAttribute('w') ? Math.round(num(ln, 'w') / 1270) / 10 : style ? 1 : 0.75; }
  if (dash && dash !== 'solid') data.dash = /dot/i.test(dash) && !/dash/i.test(dash) ? 'dot' : 'dash';
  const rot = ((num(xf, 'rot') / 60000) % 360 + 360) % 360; if (rot) data.rot = Math.round(rot * 100) / 100;
  if (/^(1|true)$/.test(xf?.getAttribute('flipH') ?? '')) data.fh = true; if (/^(1|true)$/.test(xf?.getAttribute('flipV') ?? '')) data.fv = true;
  const anc = body?.getAttribute('anchor'); if (anc === 'ctr' || anc === 'b') data.anchor = anc;
  if (body) { const p = (n: string, d: number) => (body.hasAttribute(n) ? Math.round(num(body, n) / EMU * 10) / 10 : d); const pad: [number, number, number, number] = [p('tIns', 4.8), p('rIns', 9.6), p('bIns', 4.8), p('lIns', 9.6)]; if (pad.join() !== '4.8,9.6,4.8,9.6') data.pad = pad; if (kid(body, 'spAutoFit')) data.grow = true; }
  const ink = ref('fontRef') ?? colorIn(kid(style, 'fontRef'), theme); if (ink && ink !== '#000000') data.ink = ink;
  if (/^(1|true)$/.test(kid(wsp, 'cNvSpPr')?.getAttribute('txBox') ?? '')) data.box = true;
  const pr = kid(holder, 'docPr'); if (pr?.getAttribute('descr')) data.alt = pr.getAttribute('descr')!; if (pr?.getAttribute('name')) data.name = pr.getAttribute('name')!;
  if (holder.localName === 'anchor') {
    const kind = Array.from(holder.children).find((e) => /^wrap/.test(e.localName))?.localName ?? 'wrapNone';
    const h = kid(holder, 'positionH'), v = kid(holder, 'positionV'), al = kid(h, 'align')?.textContent?.trim(), off = (e: Element | null) => Math.round((Number(kid(e, 'posOffset')?.textContent) || 0) / EMU);
    if (/^wrap(Square|Tight|Through)$/.test(kind)) data.wrap = al === 'right' || al === 'outside' || (!al && off(h) > 210) ? 'right' : 'left';
    else if (kind === 'wrapTopAndBottom') { if (al === 'center' || al === 'right') data.align = al; }
    else { data.wrap = /^(1|true)$/.test(holder.getAttribute('behindDoc') ?? '') ? 'behind' : 'front'; data.x = off(h); data.y = off(v); }
    const copy = holder.cloneNode(true) as Element; kid(copy, 'graphic')?.remove(); data.anc = xml(copy); data.ancKey = posKey(data);
  }
  if (!linked && sp) { data.look = JSON.stringify([xml(sp), style ? xml(style) : '', body ? xml(body) : '']); data.lookKey = lookKey(data); }
  return { data, content };
}
const cssLen = (v: string | undefined) => { const m = /^([+-]?\d*\.?\d+)(pt|px|in|cm|mm|pc)?$/i.exec(v?.trim() ?? ''); return m ? Number(m[1]) * ({ pt: 96 / 72, px: 1, in: 96, cm: 96 / 2.54, mm: 96 / 25.4, pc: 16 } as Record<string, number>)[(m[2] ?? 'px').toLowerCase()] : undefined; };
/** Starszy zapis VML (w:pict) prostego kształtu albo pola tekstowego. */
export function readVml(pict: Element): { data: ShapeData; content: Element | null } | null {
  const shapes = Array.from(pict.children).filter((e) => e.namespaceURI === V && /^(shape|rect|roundrect|oval)$/.test(e.localName)); if (shapes.length !== 1) return null;
  const s = shapes[0]; if (s.getElementsByTagNameNS(V, 'imagedata').length || s.getElementsByTagNameNS(V, 'textpath').length) return null;
  const content = s.getElementsByTagNameNS(W, 'txbxContent')[0] ?? null, type = /_x0000_t(\d+)/.exec(s.getAttribute('type') ?? '')?.[1];
  if (s.localName === 'shape' && !content && type !== '202') return null;
  const css = new Map((s.getAttribute('style') ?? '').split(';').map((d): [string, string] => { const i = d.indexOf(':'); return [d.slice(0, i).trim().toLowerCase(), d.slice(i + 1).trim()]; }));
  const w = cssLen(css.get('width')), h = cssLen(css.get('height')); if (!w || !h) return null;
  const off = (n: string) => /^(f|false|0)$/i.test(s.getAttribute(n) ?? ''), hex = (v: string | null | undefined) => { const m = /^#([0-9a-f]{6}|[0-9a-f]{3})\b/i.exec(v ?? ''); return m ? '#' + (m[1].length === 3 ? m[1].replace(/./g, '$&$&') : m[1]).toLowerCase() : /^white\b/i.test(v ?? '') ? '#ffffff' : /^black\b/i.test(v ?? '') ? '#000000' : undefined; };
  const data: ShapeData = { prst: s.localName === 'oval' ? 'ellipse' : s.localName === 'roundrect' ? 'roundRect' : 'rect', w: Math.round(w), h: Math.round(h), wrap: 'none', ...(content ? { box: true } : {}) };
  if (!off('filled')) data.fill = hex(s.getAttribute('fillcolor')) ?? '#ffffff';
  if (!off('stroked')) { data.line = hex(s.getAttribute('strokecolor')) ?? '#000000'; data.lineW = Math.round((cssLen(s.getAttribute('strokeweight') ?? '0.75pt') ?? 1) * 7.5) / 10; }
  if (css.get('position') === 'absolute') {
    const wrap = Array.from(s.children).find((e) => e.localName === 'wrap')?.getAttribute('type'), al = css.get('mso-position-horizontal'), x = Math.round(cssLen(css.get('margin-left')) ?? 0), y = Math.round(cssLen(css.get('margin-top')) ?? 0);
    if (wrap === 'square' || wrap === 'tight' || wrap === 'through') data.wrap = al === 'right' || x > 210 ? 'right' : 'left';
    else if (wrap === 'topAndBottom') { if (al === 'center' || al === 'right') data.align = al; }
    else { data.wrap = Number(css.get('z-index')) < 0 ? 'behind' : 'front'; data.x = x; data.y = y; }
  }
  if (s.getAttribute('alt')) data.alt = s.getAttribute('alt')!;
  return { data, content };
}
export { O as OFFICE_NS };

// ---------- zapis
export const shapeSvg = (s: ShapeData): string | undefined => shapePath({ prst: s.prst, path: s.path, av: s.av }) ?? ({
  triangle: 'M50 0 L100 100 L0 100 Z', rtTriangle: 'M0 0 L100 100 L0 100 Z', diamond: 'M50 0 L100 50 L50 100 L0 50 Z', rightArrow: 'M0 25 L60 25 L60 0 L100 50 L60 100 L60 75 L0 75 Z', leftArrow: 'M100 25 L40 25 L40 0 L0 50 L40 100 L40 75 L100 75 Z',
  star5: 'M50 0 L62 35 L100 38 L70 62 L81 100 L50 77 L19 100 L30 62 L0 38 L38 35 Z', hexagon: 'M25 0 L75 0 L100 50 L75 100 L25 100 L0 50 Z', pentagon: 'M50 0 L100 38 L81 100 L19 100 L0 38 Z', octagon: 'M29 0 L71 0 L100 29 L100 71 L71 100 L29 100 L0 71 L0 29 Z',
  parallelogram: 'M25 0 L100 0 L75 100 L0 100 Z', trapezoid: 'M25 0 L75 0 L100 100 L0 100 Z', chevron: 'M0 0 L60 0 L100 50 L60 100 L0 100 L40 50 Z', line: 'M0 0 L100 100', straightConnector1: 'M0 0 L100 100',
} as Record<string, string>)[s.prst];
const solid = (c: string) => `<a:solidFill><a:srgbClr val="${c.slice(1).toUpperCase()}"/></a:solidFill>`;
const hexOnly = (c?: string) => (c && /^#[0-9a-f]{6}$/i.test(c) ? c : undefined);
/** Rysunek kształtu; `content` to gotowe akapity pola tekstowego, pusty = kształt bez tekstu. */
export function shapeXml(s: ShapeData, content: string, id: number): string {
  const ext = `<wp:extent cx="${emu(s.w)}" cy="${emu(s.h)}"/>`, docPr = `<wp:docPr id="${id}" name="${esc(s.name ?? (s.box ? 'Pole tekstowe ' : 'Kształt ') + id)}"${s.alt ? ` descr="${esc(s.alt)}"` : ''}/>`;
  const fill = hexOnly(s.fill), line = hexOnly(s.line);
  let sp: string, style = '', body: string;
  const kept = s.look && s.lookKey === lookKey(s) ? JSON.parse(s.look) as string[] : null;
  if (kept) {
    const d = parse(kept[0]).documentElement, xf = kid(d, 'xfrm'), e = kid(xf, 'ext'); if (e) { e.setAttribute('cx', String(emu(s.w))); e.setAttribute('cy', String(emu(s.h))); }
    sp = xml(d); style = kept[1]; body = kept[2] || '<wps:bodyPr/>';
  } else {
    const geom = s.cust ?? (s.path && !shapePath({ prst: s.prst }) ? pathToCustom(s.path) : `<a:prstGeom prst="${esc(s.prst)}">${s.av ?? '<a:avLst/>'}</a:prstGeom>`);
    sp = `<wps:spPr><a:xfrm${s.rot ? ` rot="${Math.round(s.rot * 60000)}"` : ''}${s.fh ? ' flipH="1"' : ''}${s.fv ? ' flipV="1"' : ''}><a:off x="0" y="0"/><a:ext cx="${emu(s.w)}" cy="${emu(s.h)}"/></a:xfrm>${geom}${fill ? solid(fill) : '<a:noFill/>'}<a:ln${line ? ` w="${Math.round((s.lineW ?? 0.75) * 12700)}"` : ''}>${line ? solid(line) + (s.dash ? `<a:prstDash val="${s.dash === 'dot' ? 'sysDot' : 'dash'}"/>` : '') : '<a:noFill/>'}</a:ln></wps:spPr>`;
    if (hexOnly(s.ink)) style = `<wps:style><a:lnRef idx="0"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:srgbClr val="${s.ink!.slice(1).toUpperCase()}"/></a:fontRef></wps:style>`;
    const p = s.pad ?? [4.8, 9.6, 4.8, 9.6];
    body = `<wps:bodyPr rot="0" vert="horz" wrap="square" lIns="${emu(p[3])}" tIns="${emu(p[0])}" rIns="${emu(p[1])}" bIns="${emu(p[2])}" anchor="${s.anchor ?? 't'}" anchorCtr="0">${s.grow ? '<a:spAutoFit/>' : '<a:noAutofit/>'}</wps:bodyPr>`;
  }
  const graphic = `<a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr${s.box ? ' txBox="1"' : ''}/>${sp}${style}${content ? `<wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx>` : ''}${body}</wps:wsp></a:graphicData></a:graphic>`;
  let holder: string;
  if (s.anc && s.ancKey === posKey(s)) {
    const d = parse(s.anc).documentElement, e = kid(d, 'extent'), p = kid(d, 'docPr'); e?.setAttribute('cx', String(emu(s.w))); e?.setAttribute('cy', String(emu(s.h))); p?.setAttribute('id', String(id));
    holder = xml(d).replace(/<\/((?:\w+:)?anchor)>$/, () => `${graphic}</wp:anchor>`);
  } else if (s.wrap === 'none') holder = `<wp:inline distT="0" distB="0" distL="0" distR="0">${ext}<wp:effectExtent l="0" t="0" r="0" b="0"/>${docPr}<wp:cNvGraphicFramePr/>${graphic}</wp:inline>`;
  else {
    const free = s.wrap === 'front' || s.wrap === 'behind';
    holder = `<wp:anchor distT="45720" distB="45720" distL="114300" distR="114300" simplePos="0" relativeHeight="${251659264 + id}" behindDoc="${s.wrap === 'behind' ? 1 : 0}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>` +
      `<wp:positionH relativeFrom="column">${free ? `<wp:posOffset>${Math.round((s.x ?? 0) * EMU)}</wp:posOffset>` : `<wp:align>${s.wrap}</wp:align>`}</wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>${free ? Math.round((s.y ?? 0) * EMU) : 0}</wp:posOffset></wp:positionV>` +
      `${ext}<wp:effectExtent l="0" t="0" r="0" b="0"/>${free ? '<wp:wrapNone/>' : '<wp:wrapSquare wrapText="bothSides"/>'}${docPr}<wp:cNvGraphicFramePr/>${graphic}</wp:anchor>`;
  }
  return `<w:r><mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="wps" xmlns:wps="${WPS}"><w:drawing xmlns:wp="${WP}" xmlns:a="${A}">${holder}</w:drawing></mc:Choice></mc:AlternateContent></w:r>`;
}

export interface Parts { zip: PakerZip; rels: string[]; ct: string[]; ns: Record<string, string>; count: ForeignCounter; charts: number; id: number }
/** Zachowany obiekt: części archiwum wracają pod nowymi nazwami. */
function keptXml(o: ForeignObj, p: Parts, w?: number, h?: number): string {
  const out = writeForeign(p.zip, [o], p.count, p.ct, new Map()); p.rels.push(...out.rels); Object.assign(p.ns, out.ns);
  const root = parse(out.anchors[0]).documentElement;
  for (const e of Array.from(root.getElementsByTagNameNS(WP, 'docPr'))) e.setAttribute('id', String(++p.id));
  if (w && h) for (const e of [...Array.from(root.getElementsByTagNameNS(WP, 'extent'))]) if (Math.abs(Number(e.getAttribute('cx')) - emu(w)) > EMU || Math.abs(Number(e.getAttribute('cy')) - emu(h)) > EMU) { e.setAttribute('cx', String(emu(w))); e.setAttribute('cy', String(emu(h))); }
  return `<w:r>${xml(root)}</w:r>`;
}
export const objectXml = (n: KeptNode, p: Parts) => keptXml(n.keep, p);
export async function chartRun(n: ChartNode, p: Parts): Promise<string> {
  if (n.keep && n.key === JSON.stringify(n.ch)) return keptXml(n.keep, p, n.w, n.h);
  const k = ++p.charts, id = ++p.id, wb = newWorkbook(), sh = wb.sheets[0]; sh.name = 'Sheet1';
  n.ch.series.forEach((s, i) => { setCell(sh, 0, i + 1, { v: s.name }); s.vals.forEach((v, r) => { if (!s.missing?.[r]) setCell(sh, r + 1, i + 1, { v }); }); });
  n.ch.cats.forEach((c, r) => setCell(sh, r + 1, 0, { v: c }));
  p.zip.file(`word/embeddings/wykres${k}.xlsx`, await exportXlsx(wb)); p.zip.file(`word/charts/wykres${k}.xml`, slideChartXml(n.ch));
  p.zip.file(`word/charts/_rels/wykres${k}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/package" Target="../embeddings/wykres${k}.xlsx"/></Relationships>`);
  p.ct.push(`<Override PartName="/word/charts/wykres${k}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`, `<Override PartName="/word/embeddings/wykres${k}.xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>`);
  p.rels.push(`<Relationship Id="rIdW${k}" Type="${R}/chart" Target="charts/wykres${k}.xml"/>`);
  return `<w:r><w:drawing><wp:inline xmlns:wp="${WP}" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${emu(n.w)}" cy="${emu(n.h)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${id}" name="Wykres ${k}"${n.ch.title ? ` descr="${esc(n.ch.title)}"` : ''}/><wp:cNvGraphicFramePr/><a:graphic xmlns:a="${A}"><a:graphicData uri="${C}"><c:chart xmlns:c="${C}" xmlns:r="${R}" r:id="rIdW${k}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
}
/** Dopisuje relacje, typy zawartości i przestrzenie nazw zachowanych obiektów. */
export async function finishParts(p: Parts, doc: string): Promise<string> {
  const edit = async (path: string, end: string, add: string[]) => { const f = p.zip.file(path); if (add.length && f) p.zip.file(path, (await f.async('string')).replace(end, () => [...new Set(add)].join('') + end)); };
  await edit('word/_rels/document.xml.rels', '</Relationships>', p.rels);
  const types = (await p.zip.file('[Content_Types].xml')!.async('string'));
  await edit('[Content_Types].xml', '</Types>', p.ct.filter((x) => !types.includes(x)));
  return doc.replace(/<w:document\b[^>]*>/, (root) => {
    let out = root;
    for (const [k, v] of Object.entries(p.ns)) if (k.startsWith('xmlns:') && !out.includes(` ${k}=`)) out = out.replace(/>$/, () => ` ${k}="${esc(v)}">`);
    const want = (p.ns['mc:Ignorable'] ?? '').split(/\s+/).filter((x) => x && out.includes(` xmlns:${x}=`));
    if (want.length) { const old = / mc:Ignorable="([^"]*)"/.exec(out), all = [...new Set([...(old?.[1] ?? '').split(/\s+/), ...want])].filter(Boolean).join(' '); out = old ? out.replace(old[0], ` mc:Ignorable="${all}"`) : out.replace(/>$/, () => `${out.includes(' xmlns:mc=') ? '' : ` xmlns:mc="${MC}"`} mc:Ignorable="${all}">`); }
    return out;
  });
}

// ---------- formanty (w:sdt)
export type ControlKind = 'dropdown' | 'combo' | 'checkbox' | 'date' | 'text';
export interface ControlItem { t: string; v: string }
export interface ControlInfo { kind: ControlKind; items: ControlItem[]; title: string; on?: string; off?: string; checked?: boolean; fmt?: string }
const WNS = `xmlns:w="${W}"`;
export function controlInfo(pr: string): ControlInfo {
  const d = parse(pr).documentElement, at = (e: Element | null, n: string) => (e ? Array.from(e.attributes).find((a) => a.localName === n)?.value : undefined);
  const list = kid(d, 'dropDownList') ?? kid(d, 'comboBox'), box = kid(d, 'checkbox'), date = kid(d, 'date');
  const glyph = (n: string, def: string) => { const v = at(kid(box, n), 'val'); return v && /^[0-9a-f]{2,6}$/i.test(v) ? String.fromCodePoint(parseInt(v, 16)) : def; };
  return {
    kind: list ? (list.localName === 'comboBox' ? 'combo' : 'dropdown') : box ? 'checkbox' : date ? 'date' : 'text', title: at(kid(d, 'alias'), 'val') ?? at(kid(d, 'tag'), 'val') ?? '',
    items: list ? Array.from(list.children).filter((e) => e.localName === 'listItem').map((e) => ({ t: at(e, 'displayText') ?? at(e, 'value') ?? '', v: at(e, 'value') ?? '' })).filter((x) => x.t) : [],
    ...(box ? { on: glyph('checkedState', '☒'), off: glyph('uncheckedState', '☐'), checked: /^(1|true)$/.test(at(kid(box, 'checked'), 'val') ?? '') } : {}), ...(date ? { fmt: at(kid(date, 'dateFormat'), 'val') } : {}),
  };
}
/** Właściwości formantu bez odwołań do części, których nie przenosimy. */
export function cleanControl(pr: Element | null): string {
  if (!pr) return '';
  const c = pr.cloneNode(true) as Element;
  for (const e of Array.from(c.children)) if (/^(dataBinding|placeholder|docPartObj|docPartList)$/.test(e.localName)) e.remove();
  return xml(c);
}
export function newControl(kind: ControlKind, title: string, items: string[] = []): string {
  const alias = title ? `<w:alias w:val="${esc(title)}"/>` : '', id = `<w:id w:val="${Math.floor(Math.random() * 2e9) + 1}"/>`;
  const list = items.map((t) => `<w:listItem w:displayText="${esc(t)}" w:value="${esc(t)}"/>`).join('');
  const body = kind === 'dropdown' ? `<w:dropDownList>${list}</w:dropDownList>` : kind === 'combo' ? `<w:comboBox>${list}</w:comboBox>`
    : kind === 'checkbox' ? `<w14:checkbox xmlns:w14="${W14}"><w14:checked w14:val="0"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox>`
      : kind === 'date' ? '<w:date><w:dateFormat w:val="dd.MM.yyyy"/><w:lid w:val="pl-PL"/><w:storeMappedDataAs w:val="dateTime"/><w:calendar w:val="gregorian"/></w:date>' : '<w:text/>';
  return `<w:sdtPr ${WNS}>${alias}${id}${body}</w:sdtPr>`;
}
/** Po wybraniu wartości: usuwa oznaczenie tekstu zastępczego i zapisuje stan pola wyboru. */
export function controlWith(pr: string, o: { checked?: boolean; date?: string; items?: string[] } = {}): string {
  const d = parse(pr).documentElement; kid(d, 'showingPlcHdr')?.remove();
  if (o.checked !== undefined) { const c = kid(kid(d, 'checkbox'), 'checked'); if (c) { const a = Array.from(c.attributes).find((x) => x.localName === 'val'); if (a) a.value = o.checked ? '1' : '0'; } }
  if (o.date) kid(d, 'date')?.setAttributeNS(W, 'w:fullDate', o.date + 'T00:00:00Z');
  const list = o.items && (kid(d, 'dropDownList') ?? kid(d, 'comboBox'));
  if (list) { list.replaceChildren(); for (const t of o.items!) { const e = d.ownerDocument.createElementNS(W, 'w:listItem'); e.setAttributeNS(W, 'w:displayText', t); e.setAttributeNS(W, 'w:value', t); list.appendChild(e); } }
  return xml(d);
}
/** Numer formantu musi być w dokumencie jeden; kopie dostają nowy. */
export function controlOpen(pr: string, used: Set<string>): string {
  if (!pr) return '<w:sdt><w:sdtContent>';
  const d = parse(pr).documentElement, id = kid(d, 'id'), a = id && Array.from(id.attributes).find((x) => x.localName === 'val');
  if (a) { let v = a.value; while (used.has(v)) v = String(Math.floor(Math.random() * 2e9) + 1); used.add(v); a.value = v; }
  return `<w:sdt>${xml(d)}<w:sdtContent>`;
}

// ---------- ramki akapitu
export interface EdgeLine { style: string; size: number; color: string; space: number }
export type ParaBorder = Partial<Record<'top' | 'left' | 'bottom' | 'right' | 'between', EdgeLine>>;
export const BORDER_SIDES = ['top', 'left', 'bottom', 'right', 'between'] as const;
export function safeParaBorder(v: unknown): ParaBorder | null {
  let o = v; if (typeof v === 'string') try { o = JSON.parse(v); } catch { return null; }
  if (!o || typeof o !== 'object') return null;
  const out: ParaBorder = {};
  for (const k of BORDER_SIDES) { const e = (o as ParaBorder)[k]; if (e && /^[a-zA-Z]{1,40}$/.test(e.style) && e.size > 0 && e.size <= 96) out[k] = { style: e.style, size: Math.round(e.size), color: /^[0-9a-f]{6}$/i.test(e.color) ? e.color.toUpperCase() : 'auto', space: Math.min(31, Math.max(0, Math.round(Number(e.space) || 0))) }; }
  return Object.keys(out).length ? out : null;
}
export const borderLineCss = (e: EdgeLine) => `${Math.max(0.75, e.size / 8)}pt ${/double|triple|thick.*Gap|thin.*Gap/i.test(e.style) ? 'double' : /^dot/.test(e.style) ? 'dotted' : /dash/i.test(e.style) ? 'dashed' : 'solid'} ${e.color === 'auto' ? '#000000' : '#' + e.color}`;
export function readParaBorder(b: Element | null): ParaBorder | null | undefined {
  if (!b) return undefined;
  const at = (e: Element, n: string) => e.getAttributeNS(W, n) ?? e.getAttribute('w:' + n), out: ParaBorder = {};
  for (const k of BORDER_SIDES) { const e = kid(b, k === 'left' ? 'left' : k) ?? (k === 'left' ? kid(b, 'start') : k === 'right' ? kid(b, 'end') : null); if (!e) continue; const v = at(e, 'val') ?? 'single'; if (v !== 'nil' && v !== 'none') out[k] = { style: v, size: Number(at(e, 'sz')) || 4, color: at(e, 'color') ?? 'auto', space: Number(at(e, 'space')) || 0 }; }
  return safeParaBorder(out);
}
/** w:framePr (ramka z przeglądarki Worda): przenosimy bez zmian. */
export function readFrame(el: Element | null): string | undefined {
  return el ? Array.from(el.attributes).filter((a) => a.namespaceURI === W && /^[\w.-]{1,40}$/.test(a.value)).map((a) => `${a.localName}=${a.value}`).join(' ') || undefined : undefined;
}
export const frameXml = (v: string) => `<w:framePr${v.split(' ').flatMap((x) => { const m = /^([a-zA-Z]+)=([\w.-]+)$/.exec(x); return m ? ` w:${m[1]}="${m[2]}"` : []; }).join('')}/>`;
export { solid as solidFillXml };
