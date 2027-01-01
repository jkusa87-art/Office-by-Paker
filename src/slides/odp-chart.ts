// Wykresy w ODP: prawdziwy obiekt wykresu (edytowalny w LibreOffice), a nie obrazek.
import type PakerZip from '../io/paker-zip.mjs';
import type { ChartType, SeriesKind } from '../sheets/chart';
import { lookOf, PALETTE } from '../sheets/chart';
import { canStack, cleanPaint, type ChartPaint } from '../sheets/chart-paint';
import { parseOfficeXml } from '../io/office-xml';
import { escapeXml as esc } from '../io/util';
import type { El } from './model';

const CH = 'urn:oasis:names:tc:opendocument:xmlns:chart:1.0', TB = 'urn:oasis:names:tc:opendocument:xmlns:table:1.0', OF = 'urn:oasis:names:tc:opendocument:xmlns:office:1.0', ST = 'urn:oasis:names:tc:opendocument:xmlns:style:1.0', TX = 'urn:oasis:names:tc:opendocument:xmlns:text:1.0';
const DECL = `xmlns:office="${OF}" xmlns:style="${ST}" xmlns:text="${TX}" xmlns:table="${TB}" xmlns:chart="${CH}" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"`;
export const CHART_MIME = 'application/vnd.oasis.opendocument.chart';
const colName = (i: number): string => (i >= 26 ? colName(Math.floor(i / 26) - 1) : '') + String.fromCharCode(65 + i % 26);
/** Obiekt z pliku ODP: oryginalne części odkładamy, dopóki nikt nie zmieni danych wykresu. */
export interface OdfObject { files: { name: string; data: string }[]; key: string }

export function odfChartXml(ch: NonNullable<El['ch']>, w: string, h: string, paint?: ChartPaint): string {
  const look_ = cleanPaint(paint), stack = look_?.stack && canStack(ch.type) ? look_.stack : undefined, l = look_?.labels;
  const tags = l ? ` chart:data-label-number="${l.value && l.percent ? 'value-and-percentage' : l.percent ? 'percentage' : l.value ? 'value' : 'none'}"${l.name ? ' chart:data-label-text="true"' : ''}` : '';
  const n = ch.cats.length, N = ch.series.length, look = ch.series.map((s, i) => lookOf(s, i, N)), pie = ch.type === 'pie';
  const cls = pie ? (ch.hole ? 'chart:ring' : 'chart:circle') : ch.type === 'line' ? 'chart:line' : ch.type === 'area' ? 'chart:area' : ch.type === 'scatter' ? 'chart:scatter' : 'chart:bar';
  const kind = (i: number) => (ch.type === 'combo' ? look[i].kind : ch.type), aux = ch.type === 'combo' && look.some((l) => l.sec);
  const color = (i: number) => look_?.colors?.[i] ?? PALETTE[i % PALETTE.length], dot = (i: number) => look_?.points?.[i] ?? (pie ? PALETTE[i % PALETTE.length] : color(0)), dots = pie || (N === 1 && !!look_?.points && (ch.type === 'column' || ch.type === 'bar')), ref = (c: number, a: number, b = a) => `local-table.$${colName(c)}$${a}${b === a ? '' : `:.$${colName(c)}$${b}`}`;
  const text = (size: number) => `<style:text-properties fo:font-size="${size}pt"/>`;
  const styles = ch.series.map((_, i) => { const k = kind(i); return `<style:style style:name="s${i}" style:family="chart"><style:chart-properties${k === 'line' || k === 'scatter' ? ' chart:symbol-type="automatic"' : ''}${tags}/><style:graphic-properties draw:fill="solid" draw:fill-color="${color(i)}" ${k === 'line' ? `draw:stroke="solid" svg:stroke-width="0.08cm" svg:stroke-color="${color(i)}"` : 'draw:stroke="none"'}/>${l ? text(14) : ''}</style:style>`; }).join('') +
    (dots ? ch.cats.map((_, i) => `<style:style style:name="p${i}" style:family="chart"><style:chart-properties${tags}/><style:graphic-properties draw:fill="solid" draw:fill-color="${dot(i)}"/>${l ? text(14) : ''}</style:style>`).join('') : '');
  const series = ch.series.map((_, i) => `<chart:series chart:style-name="s${i}" chart:values-cell-range-address="${ref(i + 1, 2, n + 1)}" chart:label-cell-address="${ref(i + 1, 1)}" chart:class="${ch.type === 'combo' ? { column: 'chart:bar', line: 'chart:line', area: 'chart:area' }[look[i].kind] : pie ? 'chart:circle' : cls}"${aux ? ` chart:attached-axis="${look[i].sec ? 'secondary-y' : 'primary-y'}"` : ''}>${ch.type === 'scatter' ? `<chart:domain table:cell-range-address="${ref(0, 2, n + 1)}"/>` : ''}${dots ? ch.cats.map((_c, k) => `<chart:data-point chart:style-name="p${k}"/>`).join('') : ''}</chart:series>`).join('');
  const label = (v: string) => `<table:table-cell office:value-type="string"><text:p>${esc(v)}</text:p></table:table-cell>`, value = (v: number) => `<table:table-cell office:value-type="float" office:value="${v}"><text:p>${v}</text:p></table:table-cell>`;
  const rows = ch.cats.map((c, r) => `<table:table-row>${ch.type === 'scatter' && c.trim() && Number.isFinite(Number(c)) ? value(Number(c)) : label(c)}${ch.series.map((s) => (s.missing?.[r] || !Number.isFinite(s.vals[r]) ? '<table:table-cell/>' : value(s.vals[r]))).join('')}</table:table-row>`).join('');
  return `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${DECL} office:version="1.3"><office:automatic-styles><style:style style:name="title" style:family="chart">${text(18)}</style:style><style:style style:name="legend" style:family="chart"><style:graphic-properties draw:stroke="none" draw:fill="none"/>${text(14)}</style:style><style:style style:name="axis" style:family="chart"><style:chart-properties chart:display-label="true"${pie ? ' chart:reverse-direction="true"' : ''}/><style:graphic-properties svg:stroke-width="0.03cm" svg:stroke-color="#a0aec0"/>${text(14)}</style:style><style:style style:name="grid" style:family="chart"><style:graphic-properties svg:stroke-width="0.03cm" svg:stroke-color="#e2e8f0"/></style:style><style:style style:name="wall" style:family="chart"><style:graphic-properties draw:stroke="none" draw:fill="none"/></style:style><style:style style:name="plot" style:family="chart"><style:chart-properties${ch.type === 'bar' ? ' chart:vertical="true"' : ''}${stack ? ` chart:${stack === 'percent' ? 'percentage' : 'stacked'}="true"` : ''} chart:treat-empty-cells="leave-gap"${pie ? ' chart:angle-offset="90"' : ''}/></style:style>${styles}</office:automatic-styles><office:body><office:chart><chart:chart svg:width="${w}" svg:height="${h}" chart:class="${cls}">` +
    `${ch.title ? `<chart:title chart:style-name="title"><text:p>${esc(ch.title)}</text:p></chart:title>` : ''}${pie || N > 1 ? '<chart:legend chart:legend-position="bottom" chart:style-name="legend"/>' : ''}<chart:plot-area chart:style-name="plot" chart:data-source-has-labels="both">` +
    `<chart:axis chart:dimension="x" chart:name="primary-x" chart:style-name="axis">${ch.type === 'scatter' ? '' : `<chart:categories table:cell-range-address="${ref(0, 2, n + 1)}"/>`}</chart:axis><chart:axis chart:dimension="y" chart:name="primary-y" chart:style-name="axis"><chart:grid chart:style-name="grid" chart:class="major"/></chart:axis>${aux ? '<chart:axis chart:dimension="y" chart:name="secondary-y" chart:style-name="axis"/>' : ''}${series}<chart:wall chart:style-name="wall"/></chart:plot-area>` +
    `<table:table table:name="local-table"><table:table-header-columns><table:table-column/></table:table-header-columns><table:table-columns><table:table-column table:number-columns-repeated="${N}"/></table:table-columns><table:table-header-rows><table:table-row><table:table-cell/>${ch.series.map((s) => label(s.name)).join('')}</table:table-row></table:table-header-rows><table:table-rows>${rows}</table:table-rows></table:table></chart:chart></office:chart></office:body></office:document-content>`;
}

/** Dane wykresu z obiektu ODF; undefined, gdy to nie wykres albo nie umiemy go pokazać. */
export function parseOdfChart(xml: string): El['ch'] | undefined {
  const doc = parseOfficeXml(xml), chart = doc.getElementsByTagNameNS(CH, 'chart')[0], plot = doc.getElementsByTagNameNS(CH, 'plot-area')[0], table = doc.getElementsByTagNameNS(TB, 'table')[0];
  if (!chart || !plot || !table) return undefined;
  const count = (e: Element, a: string) => { const v = Number(e.getAttributeNS(TB, a) || 1); return Number.isInteger(v) && v > 0 ? v : 1; };
  const grid: { text: string; num: number }[][] = []; let total = 0;
  for (const tr of Array.from(table.getElementsByTagNameNS(TB, 'table-row'))) {
    const row: { text: string; num: number }[] = [];
    for (const c of Array.from(tr.children)) {
      if (!/^(covered-)?table-cell$/.test(c.localName)) continue;
      const raw = c.getAttributeNS(OF, 'value'), cell = { text: Array.from(c.getElementsByTagNameNS(TX, 'p')).map((p) => p.textContent ?? '').join(' '), num: raw ? Number(raw) : NaN };
      for (let k = Math.min(count(c, 'number-columns-repeated'), 1000); k > 0; k--) row.push(cell);
    }
    for (let k = Math.min(count(tr, 'number-rows-repeated'), 10000); k > 0; k--) { total += row.length; if (total > 200000) return undefined; grid.push(row); }
  }
  const range = (a: string | null) => {
    const m = /\$?([A-Z]{1,3})\$?(\d+)(?::[^$A-Z]*?\.?\$?([A-Z]{1,3})\$?(\d+))?$/.exec((a ?? '').trim()); if (!m) return undefined;
    const col = (s: string) => [...s].reduce((v, x) => v * 26 + x.charCodeAt(0) - 64, 0) - 1, c1 = col(m[1]), r1 = Number(m[2]) - 1;
    return { c1, r1, c2: m[3] ? col(m[3]) : c1, r2: m[4] ? Number(m[4]) - 1 : r1 };
  };
  const cells = (a: string | null) => { const g = range(a); if (!g) return undefined; const out: { text: string; num: number }[] = []; for (let r = g.r1; r <= g.r2 && out.length < 10000; r++) for (let c = g.c1; c <= g.c2; c++) out.push(grid[r]?.[c] ?? { text: '', num: NaN }); return out; };
  const cls = chart.getAttributeNS(CH, 'class') ?? '', plotStyle = Array.from(doc.getElementsByTagNameNS(ST, 'style')).find((s) => s.getAttributeNS(ST, 'name') === plot.getAttributeNS(CH, 'style-name'));
  const vertical = Array.from(plotStyle?.children ?? []).some((p) => p.getAttributeNS(CH, 'vertical') === 'true');
  const els = Array.from(plot.children).filter((e) => e.namespaceURI === CH && e.localName === 'series').slice(0, 256); if (!els.length) return undefined;
  const kindOf = (e: Element): SeriesKind => { const k = e.getAttributeNS(CH, 'class') || cls; return /line/.test(k) ? 'line' : /area/.test(k) ? 'area' : 'column'; };
  const second = Array.from(plot.children).filter((e) => e.localName === 'axis' && e.getAttributeNS(CH, 'dimension') === 'y')[1]?.getAttributeNS(CH, 'name');
  const sec = (e: Element) => !!second && e.getAttributeNS(CH, 'attached-axis') === second;
  const basic = /bar|line|area/.test(cls), combo = !vertical && basic && els.length > 1 && (new Set(els.map(kindOf)).size > 1 || els.some(sec));
  const type: ChartType | undefined = combo ? 'combo' : /circle|ring/.test(cls) ? 'pie' : /area/.test(cls) ? 'area' : /scatter/.test(cls) ? 'scatter' : /line/.test(cls) ? 'line' : /bar/.test(cls) ? (vertical ? 'bar' : 'column') : undefined;
  if (!type) return undefined;
  const data = els.map((e) => ({ e, name: (cells(e.getAttributeNS(CH, 'label-cell-address')) ?? []).map((c) => c.text).filter(Boolean).join(' '), vals: cells(e.getAttributeNS(CH, 'values-cell-range-address')) ?? [] }));
  const size = Math.max(...data.map((d) => d.vals.length)); if (!size) return undefined;
  const domain = type === 'scatter' ? cells(plot.getElementsByTagNameNS(CH, 'domain')[0]?.getAttributeNS(TB, 'cell-range-address') ?? null) : undefined;
  const names = domain?.map((c) => (Number.isFinite(c.num) ? String(c.num) : c.text)) ?? cells(plot.getElementsByTagNameNS(CH, 'categories')[0]?.getAttributeNS(TB, 'cell-range-address') ?? null)?.map((c) => c.text || (Number.isFinite(c.num) ? String(c.num) : '')) ?? [];
  const cats = Array.from({ length: size }, (_, i) => names[i] ?? String(i + 1));
  const title = Array.from(chart.children).find((e) => e.namespaceURI === CH && e.localName === 'title')?.textContent?.trim() ?? '';
  return { type, title, ...(/ring/.test(cls) ? { hole: true } : {}), cats, series: data.map((d, i) => { const vals = cats.map((_, k) => d.vals[k]?.num ?? NaN), missing = vals.map((v) => !Number.isFinite(v)); return { name: d.name || `${i + 1}`, vals: vals.map((v) => (Number.isFinite(v) ? v : 0)), ...(missing.some(Boolean) ? { missing } : {}), ...(combo ? { kind: kindOf(d.e), ...(sec(d.e) ? { sec: true } : {}) } : {}) }; }) };
}
/** Kolory, etykiety i skumulowanie z obiektu ODF. */
export function parseOdfPaint(xml: string, type: ChartType): ChartPaint | undefined {
  const doc = parseOfficeXml(xml), plot = doc.getElementsByTagNameNS(CH, 'plot-area')[0]; if (!plot) return undefined;
  const DR = 'urn:oasis:names:tc:opendocument:xmlns:drawing:1.0', SV = 'urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0';
  const styles = new Map(Array.from(doc.getElementsByTagNameNS(ST, 'style')).map((s): [string, Element] => [s.getAttributeNS(ST, 'name') ?? '', s]));
  const get = (e: Element, ns: string, attr: string) => { const s = styles.get(e.getAttributeNS(CH, 'style-name') ?? ''); for (const p of Array.from(s?.children ?? [])) { const v = p.getAttributeNS(ns, attr); if (v) return v; } return undefined; };
  const sers = Array.from(plot.children).filter((e) => e.namespaceURI === CH && e.localName === 'series').slice(0, 256);
  const line = (e: Element) => /line/.test(e.getAttributeNS(CH, 'class') ?? '') || type === 'line';
  const colors = sers.map((e) => (line(e) ? get(e, SV, 'stroke-color') : undefined) ?? get(e, DR, 'fill-color') ?? null), points: (string | null)[] = [];
  for (const p of Array.from(sers[0]?.children ?? []).filter((e) => e.localName === 'data-point')) { const n = Number(p.getAttributeNS(CH, 'repeated') || 1), c = get(p, DR, 'fill-color') ?? null; for (let k = Math.min(Number.isInteger(n) ? n : 1, 10000 - points.length); k > 0; k--) points.push(c); }
  const mark = sers.map((e) => [get(e, CH, 'data-label-number') ?? '', get(e, CH, 'data-label-text') ?? '']).find(([n, t]) => /value|percentage/.test(n) || t === 'true');
  return cleanPaint({ ...(get(plot, CH, 'percentage') === 'true' ? { stack: 'percent' } : get(plot, CH, 'stacked') === 'true' ? { stack: 'stacked' } : {}), colors, points, ...(mark ? { labels: { value: /value/.test(mark[0]), percent: /percentage/.test(mark[0]), name: mark[1] === 'true' } } : {}) });
}
export async function readOdfObject(zip: PakerZip, dir: string): Promise<{ ch: NonNullable<El['ch']>; paint?: ChartPaint; keep: OdfObject } | undefined> {
  const xml = await zip.file(`${dir}/content.xml`)?.async('string'); if (!xml || xml.length > 20000000) return undefined;
  let ch: El['ch']; try { ch = parseOdfChart(xml); } catch { return undefined; }
  if (!ch) return undefined;
  const files: OdfObject['files'] = []; for (const name of ['content.xml', 'styles.xml', 'meta.xml']) { const f = zip.file(`${dir}/${name}`); if (f) files.push({ name, data: await f.async('base64') }); }
  return { ch, paint: parseOdfPaint(xml, ch.type), keep: { files, key: JSON.stringify(ch) } };
}
