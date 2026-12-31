// Kształty, wykresy, formanty i ramki akapitu w ODT.
import { PALETTE, lookOf } from '../sheets/chart';
import { fromOdf, toOdf } from '../slides/shapes';
import { escapeXml as esc } from './util';
import { controlInfo, newControl, controlWith, safeParaBorder, shapeSvg, borderLineCss, type ChartNode, type DocChart, type ParaBorder, type ShapeData } from './word-objects';

const S = 'urn:oasis:names:tc:opendocument:xmlns:style:1.0', F = 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0', D = 'urn:oasis:names:tc:opendocument:xmlns:drawing:1.0', V = 'urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0';
const X = 'urn:oasis:names:tc:opendocument:xmlns:text:1.0', TB = 'urn:oasis:names:tc:opendocument:xmlns:table:1.0', CH = 'urn:oasis:names:tc:opendocument:xmlns:chart:1.0', OF = 'urn:oasis:names:tc:opendocument:xmlns:office:1.0', LO = 'urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0';
const cm = (px: number) => (px * 2.54 / 96).toFixed(3) + 'cm';
const hex = (c?: string) => (c && /^#[0-9a-f]{6}$/i.test(c) ? c : undefined);
export const odtLen = (v: string | null | undefined): number | undefined => { const m = /^([+-]?\d*\.?\d+)(cm|mm|in|pt|pc|px)$/.exec(v?.trim() ?? ''); return m ? Number(m[1]) * ({ cm: 96 / 2.54, mm: 96 / 25.4, in: 96, pt: 96 / 72, pc: 16, px: 1 } as Record<string, number>)[m[2]] : undefined; };

/** Styl i ramka kształtu; `content` to gotowe akapity ODF. */
export function odtShape(s: ShapeData, content: string, name: string, rich: boolean): { style: string; xml: string } {
  const st = 'obj' + name, fill = hex(s.fill), line = hex(s.line), p = s.pad ?? [4.8, 9.6, 4.8, 9.6], free = s.wrap === 'front' || s.wrap === 'behind', flow = s.wrap === 'left' || s.wrap === 'right';
  const plain = s.prst === 'rect' && !s.path && !s.rot || rich, width = Math.max(0.05, s.lineW ?? 0.75);
  const pos = s.wrap === 'none' ? 'style:vertical-pos="top" style:vertical-rel="baseline"' : `style:horizontal-pos="${free ? 'from-left' : s.wrap}" style:horizontal-rel="paragraph" style:vertical-pos="${free ? 'from-top' : 'top'}" style:vertical-rel="paragraph" style:wrap="${free ? 'run-through' : 'parallel'}" style:number-wrapped-paragraphs="no-limit" style:run-through="${s.wrap === 'behind' ? 'background' : 'foreground'}"${flow ? ' fo:margin-left="0.25cm" fo:margin-right="0.25cm" fo:margin-top="0.1cm" fo:margin-bottom="0.1cm"' : ''}`;
  const look = plain
    ? `fo:background-color="${fill ?? 'transparent'}" draw:fill="${fill ? 'solid' : 'none'}"${fill ? ` draw:fill-color="${fill}"` : ''} fo:border="${line ? `${width}pt ${s.dash === 'dot' ? 'dotted' : s.dash ? 'dashed' : 'solid'} ${line}` : 'none'}" fo:padding-top="${cm(p[0])}" fo:padding-right="${cm(p[1])}" fo:padding-bottom="${cm(p[2])}" fo:padding-left="${cm(p[3])}"`
    : `draw:fill="${fill ? 'solid' : 'none'}"${fill ? ` draw:fill-color="${fill}"` : ''} draw:stroke="${line ? 'solid' : 'none'}"${line ? ` svg:stroke-color="${line}" svg:stroke-width="${width}pt"` : ''} fo:padding-top="${cm(p[0])}" fo:padding-right="${cm(p[1])}" fo:padding-bottom="${cm(p[2])}" fo:padding-left="${cm(p[3])}" draw:auto-grow-height="false" fo:wrap-option="wrap"`;
  const style = `<style:style style:name="${st}" style:family="graphic"${plain ? ' style:parent-style-name="Frame"' : ''}><style:graphic-properties ${pos} ${look} draw:textarea-vertical-align="${s.anchor === 'ctr' ? 'middle' : s.anchor === 'b' ? 'bottom' : 'top'}"/>${hex(s.ink) ? `<style:text-properties fo:color="${s.ink}"/>` : ''}</style:style>`;
  const a = s.rot ? -s.rot * Math.PI / 180 : 0, x = free ? s.x ?? 0 : 0, y = free ? s.y ?? 0 : 0, w = s.w / 2, h = s.h / 2;
  const at = s.rot && !plain ? ` draw:transform="rotate(${a.toFixed(6)}) translate(${cm(x + w - w * Math.cos(-a) + h * Math.sin(-a))} ${cm(y + h - w * Math.sin(-a) - h * Math.cos(-a))})"` : free ? ` svg:x="${cm(x)}" svg:y="${cm(y)}"` : '';
  const head = `draw:style-name="${st}" draw:name="${esc(s.name ?? (s.box ? 'Pole tekstowe ' : 'Kształt ') + name)}" text:anchor-type="${s.wrap === 'none' ? 'as-char' : 'paragraph'}"${at} svg:width="${cm(s.w)}"`, desc = s.alt ? `<svg:desc>${esc(s.alt)}</svg:desc>` : '';
  if (plain) return { style, xml: `<draw:frame ${head}${s.grow ? '' : ` svg:height="${cm(s.h)}"`} draw:z-index="1"><draw:text-box fo:min-height="${cm(s.h)}">${content}</draw:text-box>${desc}</draw:frame>` };
  const path = shapeSvg(s), geo = s.prst === 'ellipse' ? 'ellipse' : s.prst === 'roundRect' ? 'round-rectangle' : 'non-primitive';
  const e = path ? `draw:type="non-primitive" draw:enhanced-path="${toOdf(path)}"` : geo === 'ellipse' ? 'draw:type="ellipse" draw:enhanced-path="U 10800 10800 10800 10800 0 360 Z N"' : geo === 'round-rectangle' ? 'draw:type="round-rectangle" draw:enhanced-path="M 3600 0 L 18000 0 C 20000 0 21600 1600 21600 3600 L 21600 18000 C 21600 20000 20000 21600 18000 21600 L 3600 21600 C 1600 21600 0 20000 0 18000 L 0 3600 C 0 1600 1600 0 3600 0 Z N"' : 'draw:type="rectangle" draw:enhanced-path="M 0 0 L 21600 0 21600 21600 0 21600 Z N"';
  return { style, xml: `<draw:custom-shape ${head} svg:height="${cm(s.h)}" draw:z-index="1">${desc}${content}<draw:enhanced-geometry svg:viewBox="0 0 21600 21600"${s.fh ? ' draw:mirror-horizontal="true"' : ''}${s.fv ? ' draw:mirror-vertical="true"' : ''} loext:kind="${esc(s.prst)}" ${e}/></draw:custom-shape>` };
}
/** Ramka, pole tekstowe albo kształt z ODT. `style` czyta właściwość stylu graficznego razem z dziedziczeniem. */
export function shapeFromOdt(el: Element, style: (ns: string, n: string) => string | null, textColor?: string | null): ShapeData | null {
  const kind = el.localName, box = Array.from(el.children).find((c) => c.namespaceURI === D && c.localName === 'text-box'), geo = Array.from(el.children).find((c) => c.localName === 'enhanced-geometry');
  const w = odtLen(el.getAttributeNS(V, 'width')) ?? odtLen(box?.getAttributeNS(F, 'min-width')), h = odtLen(el.getAttributeNS(V, 'height')) ?? odtLen(box?.getAttributeNS(F, 'min-height')); if (!w || !h) return null;
  const anchor = el.getAttributeNS(X, 'anchor-type'), wrap = style(S, 'wrap'), pos = style(S, 'horizontal-pos');
  const s: ShapeData = { prst: 'rect', w: Math.round(w), h: Math.round(h), wrap: 'none', ...(kind === 'frame' ? { box: true } : {}) };
  if (anchor !== 'as-char') {
    if (wrap === 'run-through') { s.wrap = style(S, 'run-through') === 'background' ? 'behind' : 'front'; s.x = Math.round(odtLen(el.getAttributeNS(V, 'x')) ?? 0); s.y = Math.round(odtLen(el.getAttributeNS(V, 'y')) ?? 0); }
    else if (/^(parallel|dynamic|left|right|biggest)$/.test(wrap ?? '')) s.wrap = pos === 'right' || wrap === 'left' ? 'right' : 'left';
    else if (pos === 'center' || pos === 'right') s.align = pos;
  }
  const fill = style(D, 'fill'), bg = style(F, 'background-color'), fc = hex((fill === 'solid' ? style(D, 'fill-color') : null) ?? (fill === 'none' ? undefined : bg ?? (kind === 'frame' ? undefined : style(D, 'fill-color'))) ?? undefined); if (fc && fill !== 'none') s.fill = fc.toLowerCase();
  const border = kind === 'frame' ? /([\d.]+(?:pt|cm|mm|in|px))\s+(\w+)\s+(#[0-9a-f]{6})/i.exec(style(F, 'border') ?? style(F, 'border-top') ?? '') : null;
  if (border) { s.line = border[3].toLowerCase(); s.lineW = Math.round((odtLen(border[1]) ?? 1) * 75) / 100; if (border[2] === 'dashed') s.dash = 'dash'; if (border[2] === 'dotted') s.dash = 'dot'; }
  else if (kind !== 'frame' && style(D, 'stroke') !== 'none') { s.line = hex(style(V, 'stroke-color') ?? undefined) ?? '#3465a4'; s.lineW = Math.round((odtLen(style(V, 'stroke-width')) ?? 1) * 75) / 100; }
  const va = style(D, 'textarea-vertical-align'); if (va === 'middle') s.anchor = 'ctr'; else if (va === 'bottom') s.anchor = 'b';
  const pad = ['top', 'right', 'bottom', 'left'].map((k) => odtLen(style(F, 'padding-' + k) ?? style(F, 'padding'))); if (pad.some((x) => x !== undefined)) { const v = pad.map((x) => Math.round((x ?? 0) * 10) / 10) as [number, number, number, number]; if (v.join() !== '4.8,9.6,4.8,9.6') s.pad = v; }
  if (kind === 'ellipse' || kind === 'circle') s.prst = 'ellipse';
  if (geo) {
    const own = geo.getAttributeNS(LO, 'kind'), type = geo.getAttributeNS(D, 'type') ?? '', path = fromOdf(geo.getAttributeNS(D, 'enhanced-path') ?? '', geo.getAttributeNS(V, 'viewBox') ?? '0 0 21600 21600');
    if (own && /^\w{2,40}$/.test(own)) { s.prst = own; if (path && !shapeSvg(s) && !/^(rect|ellipse|roundRect)$/.test(own)) s.path = path; }
    else { s.prst = type === 'ellipse' ? 'ellipse' : type === 'round-rectangle' ? 'roundRect' : ({ 'isosceles-triangle': 'triangle', 'right-triangle': 'rtTriangle', 'right-arrow': 'rightArrow', 'left-arrow': 'leftArrow', star5: 'star5', diamond: 'diamond', hexagon: 'hexagon', octagon: 'octagon', cloud: 'cloud', heart: 'heart' } as Record<string, string>)[type.replace(/^ooxml-/, '')] ?? (/^ooxml-(\w+)$/.exec(type)?.[1] ?? 'rect'); if (path && type === 'non-primitive') s.path = path; }
    if (geo.getAttributeNS(D, 'mirror-horizontal') === 'true') s.fh = true; if (geo.getAttributeNS(D, 'mirror-vertical') === 'true') s.fv = true;
  }
  const turn = /rotate\s*\(\s*(-?[\d.]+)\s*\)/.exec(el.getAttributeNS(D, 'transform') ?? ''); if (turn) { const deg = ((-Number(turn[1]) * 180 / Math.PI) % 360 + 360) % 360; if (deg > 0.01 && deg < 359.99) s.rot = Math.round(deg * 100) / 100; }
  const ink = hex(textColor ?? undefined); if (ink && ink !== '#000000') s.ink = ink;
  const alt = Array.from(el.children).find((c) => c.localName === 'desc')?.textContent?.trim(); if (alt) s.alt = alt;
  return s;
}

// ---------- wykres
const col = (i: number) => String.fromCharCode(65 + i % 26);
export function odfChart(n: ChartNode): string {
  const { ch } = n, look = ch.series.map((s, i) => lookOf(s, i, ch.series.length)), aux = ch.type === 'combo' && look.some((l) => l.sec), last = ch.cats.length + 1;
  const base = ({ pie: ch.hole ? 'chart:ring' : 'chart:circle', line: 'chart:line', area: 'chart:area', scatter: 'chart:scatter' } as Record<string, string>)[ch.type] ?? 'chart:bar', kind = (i: number) => (ch.type === 'combo' ? look[i].kind : ch.type), many = ch.series.length > 25;
  if (many) throw new Error('Wykres ma zbyt wiele serii do zapisu w ODT.');
  const styles = ch.type === 'pie' ? '' : ch.series.map((_, i) => { const c = PALETTE[i % PALETTE.length], k = kind(i); return `<style:style style:name="chs${i}" style:family="chart"><style:chart-properties${k === 'line' || k === 'scatter' ? ' chart:symbol-type="automatic"' : ''}/><style:graphic-properties draw:fill="solid" draw:fill-color="${c}" ${k === 'line' ? `draw:stroke="solid" svg:stroke-width="0.08cm" svg:stroke-color="${c}"` : 'draw:stroke="none"'}/></style:style>`; }).join('');
  const series = ch.series.map((_, i) => `<chart:series${ch.type === 'pie' ? '' : ` chart:style-name="chs${i}"`} chart:values-cell-range-address="local-table.$${col(i + 1)}$2:.$${col(i + 1)}$${last}" chart:label-cell-address="local-table.$${col(i + 1)}$1" chart:class="${ch.type === 'combo' ? { column: 'chart:bar', line: 'chart:line', area: 'chart:area' }[look[i].kind] : base}"${aux ? ` chart:attached-axis="${look[i].sec ? 'secondary-y' : 'primary-y'}"` : ''}>${ch.type === 'scatter' ? `<chart:domain table:cell-range-address="local-table.$A$2:.$A$${last}"/>` : ''}<chart:data-point chart:repeated="${ch.cats.length}"/></chart:series>`).join('');
  const text = (v: string) => `<table:table-cell office:value-type="string"><text:p>${esc(v)}</text:p></table:table-cell>`, value = (v: number) => `<table:table-cell office:value-type="float" office:value="${v}"><text:p>${v}</text:p></table:table-cell>`;
  const catCell = (c: string) => (ch.type === 'scatter' && c.trim() && Number.isFinite(Number(c.replace(',', '.'))) ? value(Number(c.replace(',', '.'))) : text(c));
  return `<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="${OF}" xmlns:style="${S}" xmlns:text="${X}" xmlns:table="${TB}" xmlns:draw="${D}" xmlns:fo="${F}" xmlns:svg="${V}" xmlns:chart="${CH}" office:version="1.3"><office:automatic-styles><style:style style:name="chp" style:family="chart"><style:chart-properties${ch.type === 'bar' ? ' chart:vertical="true"' : ''} chart:include-hidden-cells="false"/></style:style><style:style style:name="chw" style:family="chart"><style:graphic-properties draw:stroke="none" draw:fill="none"/></style:style><style:style style:name="cha" style:family="chart"><style:chart-properties chart:display-label="true" chart:tick-marks-major-outer="true"/><style:graphic-properties svg:stroke-color="#a0a0a0"/></style:style><style:style style:name="chg" style:family="chart"><style:graphic-properties svg:stroke-color="#d9d9d9"/></style:style>${styles}</office:automatic-styles><office:body><office:chart><chart:chart svg:width="${cm(n.w)}" svg:height="${cm(n.h)}" chart:class="${base}">` +
    `${ch.title ? `<chart:title><text:p>${esc(ch.title)}</text:p></chart:title>` : ''}${ch.type === 'pie' || ch.series.length > 1 ? '<chart:legend chart:style-name="chw" chart:legend-position="bottom"/>' : ''}<chart:plot-area chart:style-name="chp" chart:data-source-has-labels="both"><chart:axis chart:style-name="cha" chart:dimension="x" chart:name="primary-x"><chart:categories table:cell-range-address="local-table.$A$2:.$A$${last}"/></chart:axis><chart:axis chart:style-name="cha" chart:dimension="y" chart:name="primary-y"><chart:grid chart:style-name="chg" chart:class="major"/></chart:axis>${aux ? '<chart:axis chart:style-name="cha" chart:dimension="y" chart:name="secondary-y"/>' : ''}${series}<chart:wall chart:style-name="chw"/></chart:plot-area>` +
    `<table:table table:name="local-table"><table:table-header-columns><table:table-column/></table:table-header-columns><table:table-columns><table:table-column table:number-columns-repeated="${ch.series.length}"/></table:table-columns><table:table-header-rows><table:table-row><table:table-cell/>${ch.series.map((s) => text(s.name)).join('')}</table:table-row></table:table-header-rows><table:table-rows>${ch.cats.map((c, r) => `<table:table-row>${catCell(c)}${ch.series.map((s) => (s.missing?.[r] ? '<table:table-cell/>' : value(s.vals[r] ?? 0))).join('')}</table:table-row>`).join('')}</table:table-rows></table:table></chart:chart></office:chart></office:body></office:document-content>`;
}
/** Wykres z osadzonego obiektu ODF; dane czytamy z jego własnej tabeli. */
export function chartFromOdf(doc: Document): DocChart | null {
  const chart = doc.getElementsByTagNameNS(CH, 'chart')[0], plot = doc.getElementsByTagNameNS(CH, 'plot-area')[0], table = chart && Array.from(chart.children).find((e) => e.namespaceURI === TB && e.localName === 'table'); if (!chart || !plot || !table) return null;
  const grid: (string | number | null)[][] = [];
  for (const row of Array.from(table.getElementsByTagNameNS(TB, 'table-row'))) {
    const cells: (string | number | null)[] = [];
    for (const c of Array.from(row.children)) { if (!/table-cell$/.test(c.localName)) continue; const v = c.getAttributeNS(OF, 'value'), t = Array.from(c.getElementsByTagNameNS(X, 'p')).map((p) => p.textContent ?? '').join('\n'); const val = v !== null && v !== '' && Number.isFinite(Number(v)) ? Number(v) : t || null; for (let k = 0; k < Math.min(256, Number(c.getAttributeNS(TB, 'number-columns-repeated')) || 1); k++) cells.push(val); }
    grid.push(cells); if (grid.length > 20000) return null;
  }
  const els = Array.from(plot.getElementsByTagNameNS(CH, 'series')); if (grid.length < 2 || !els.length || els.length > 256) return null;
  const at = (a: string | null) => { const m = /\$?([A-Z]{1,2})\$?(\d+)(?::[^$A-Z]*\$?([A-Z]{1,2})\$?(\d+))?$/.exec(a ?? ''); if (!m) return null; const c = [...m[1]].reduce((n, x) => n * 26 + x.charCodeAt(0) - 64, 0) - 1; return { c, r1: Number(m[2]) - 1, r2: Number(m[4] ?? m[2]) - 1 }; };
  const cls = chart.getAttributeNS(CH, 'class') ?? '', vert = Array.from(doc.getElementsByTagNameNS(S, 'chart-properties')).some((e) => e.getAttributeNS(CH, 'vertical') === 'true');
  const kind = (e: Element) => { const k = e.getAttributeNS(CH, 'class') || cls; return /line/.test(k) ? 'line' as const : /area/.test(k) ? 'area' as const : 'column' as const; }, sec = (e: Element) => /secondary/.test(e.getAttributeNS(CH, 'attached-axis') ?? '');
  const combo = !vert && /bar|line|area/.test(cls) && els.length > 1 && (new Set(els.map(kind)).size > 1 || els.some(sec));
  const first = at(els[0].getAttributeNS(CH, 'values-cell-range-address')), r1 = first?.r1 ?? 1, r2 = Math.min(grid.length - 1, first && first.r2 > first.r1 ? first.r2 : grid.length - 1);
  const cats: string[] = []; for (let r = r1; r <= r2; r++) cats.push(String(grid[r]?.[0] ?? ''));
  const series = els.map((e, i) => {
    const v = at(e.getAttributeNS(CH, 'values-cell-range-address')), c = v?.c ?? i + 1, l = at(e.getAttributeNS(CH, 'label-cell-address')), raw = cats.map((_, k) => grid[r1 + k]?.[c]), missing = raw.map((x) => typeof x !== 'number');
    return { name: String((l ? grid[l.r1]?.[l.c] : grid[0]?.[c]) ?? `Seria ${i + 1}`), vals: raw.map((x) => (typeof x === 'number' ? x : 0)), ...(missing.some(Boolean) ? { missing } : {}), ...(combo ? { kind: kind(e), ...(sec(e) ? { sec: true } : {}) } : {}) };
  });
  const title = Array.from(chart.children).find((e) => e.namespaceURI === CH && e.localName === 'title')?.textContent?.trim() ?? '';
  return { type: combo ? 'combo' : /circle|ring/.test(cls) ? 'pie' : /area/.test(cls) ? 'area' : /scatter/.test(cls) ? 'scatter' : /line/.test(cls) ? 'line' : vert ? 'bar' : 'column', title, ...(/ring/.test(cls) ? { hole: true } : {}), cats, series };
}

// ---------- formanty (rozszerzenie LibreOffice 7.4+)
export function odtControlOpen(pr: string, text: string): string {
  const i = controlInfo(pr), name = i.title ? ` loext:alias="${esc(i.title)}"` : '', items = i.items.map((x) => `<loext:list-item loext:display-text="${esc(x.t)}" loext:value="${esc(x.v || x.t)}"/>`).join('');
  const a = i.kind === 'dropdown' ? ' loext:dropdown="true"' : i.kind === 'combo' ? ' loext:combobox="true"' : i.kind === 'checkbox' ? ` loext:checkbox="true" loext:checked="${text.includes(i.on!)}" loext:checked-state="${esc(i.on!)}" loext:unchecked-state="${esc(i.off!)}"` : i.kind === 'date' ? ` loext:date="true" loext:date-format="${esc((i.fmt ?? 'dd.MM.yyyy').toUpperCase())}" loext:date-rfc-language-tag="pl-PL"` : ' loext:plain-text="true"';
  return `<loext:content-control${a}${name}>${items}`;
}
export function controlFromOdt(el: Element): string {
  const a = (n: string) => el.getAttributeNS(LO, n), items = Array.from(el.children).filter((e) => e.localName === 'list-item').map((e) => e.getAttributeNS(LO, 'display-text') || e.getAttributeNS(LO, 'value') || '').filter(Boolean);
  const kind = a('dropdown') === 'true' ? 'dropdown' : a('combobox') === 'true' ? 'combo' : a('checkbox') === 'true' ? 'checkbox' : a('date') === 'true' ? 'date' : 'text', pr = newControl(kind, a('alias') ?? '', items);
  return kind === 'checkbox' ? controlWith(pr, { checked: a('checked') === 'true' }) : pr;
}

// ---------- ramki akapitu
export function odtParaBorder(v: unknown): string {
  const b = safeParaBorder(v); if (!b) return '';
  return (['top', 'left', 'bottom', 'right'] as const).map((k) => (b[k] ? `fo:border-${k}="${borderLineCss(b[k]!)}" fo:padding-${k}="${b[k]!.space}pt"` : `fo:border-${k}="none"`)).join(' ') + (b.between ? ' style:join-border="false"' : '');
}
export function paraBorderFrom(pp: Element): string | null | undefined {
  const any = ['border', 'border-top', 'border-left', 'border-bottom', 'border-right'].some((n) => pp.hasAttributeNS(F, n)); if (!any) return undefined;
  const out: ParaBorder = {};
  for (const k of ['top', 'left', 'bottom', 'right'] as const) {
    const m = /([\d.]+(?:pt|cm|mm|in|px))\s+(\w+)\s+(#[0-9a-f]{6})/i.exec(pp.getAttributeNS(F, 'border-' + k) || pp.getAttributeNS(F, 'border') || ''); if (!m) continue;
    out[k] = { style: ({ double: 'double', dashed: 'dashed', dotted: 'dotted' } as Record<string, string>)[m[2]] ?? 'single', size: Math.max(1, Math.round((odtLen(m[1]) ?? 1) * 6)), color: m[3].slice(1).toUpperCase(), space: Math.round((odtLen(pp.getAttributeNS(F, 'padding-' + k) || pp.getAttributeNS(F, 'padding')) ?? 0) * 0.75) };
  }
  const b = safeParaBorder(out); return b ? JSON.stringify(b) : null;
}
