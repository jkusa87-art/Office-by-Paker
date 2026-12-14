// Wykresy w pliku XLSX (DrawingML): zapis i odczyt kolumnowych, liniowych i kołowych.
import type JSZip from 'jszip';
import { ChartData, ChartDef, ChartType, PALETTE, readChartData } from './chart';
import { Sheet, addr, colName, parseAddr } from './model';

const C_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart', A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing', R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const EMU = 9525, ROW_H = 24, HEAD_H = 24, ROWHEAD_W = 48, DEF_COL_W = 96;
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const qs = (n: string) => `'${n.replace(/'/g, "''")}'`;
const abs = (r: number, c: number) => `$${colName(c)}$${r + 1}`;

const colW = (sh: Sheet, c: number) => sh.colW[c] ?? DEF_COL_W;
function pxToCell(sh: Sheet, x: number, y: number) {
  let c = 0, cx = ROWHEAD_W; while (cx + colW(sh, c) <= x && c < 300) { cx += colW(sh, c); c++; }
  const r = Math.max(0, Math.floor((y - HEAD_H) / ROW_H));
  return { c, r, co: Math.max(0, Math.round((x - cx) * EMU)), ro: Math.max(0, Math.round((y - HEAD_H - r * ROW_H) * EMU)) };
}
function cellToPx(sh: Sheet, c: number, r: number, co: number, ro: number) {
  let x = ROWHEAD_W; for (let i = 0; i < c; i++) x += colW(sh, i);
  return { x: x + co / EMU, y: HEAD_H + r * ROW_H + ro / EMU };
}

function chartXml(d: ChartDef, data: ChartData, sheetName: string): string {
  const sn = qs(sheetName), meta = data.meta!;
  const first = meta.firstData, last = d.r2;
  const catRef = meta.catCol !== null ? `${sn}!${abs(first, meta.catCol)}:${abs(last, meta.catCol)}` : null;
  const strCache = (vals: string[]) => `<c:strCache><c:ptCount val="${vals.length}"/>${vals.map((v, i) => `<c:pt idx="${i}"><c:v>${esc(v)}</c:v></c:pt>`).join('')}</c:strCache>`;
  const ser = data.series.map((s, i) => {
    const col = s.col ?? d.c1 + i;
    const tx = meta.headerRow ? `<c:tx><c:strRef><c:f>${sn}!${abs(first - 1, col)}</c:f>${strCache([s.name])}</c:strRef></c:tx>` : `<c:tx><c:v>${esc(s.name)}</c:v></c:tx>`;
    const color = PALETTE[i % PALETTE.length].slice(1).toUpperCase();
    const sp = d.type === 'line' ? `<c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="5"/></c:marker>` : d.type === 'pie' ? '' : `<c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></c:spPr><c:invertIfNegative val="0"/>`;
    const dpt = d.type === 'pie' ? data.cats.map((_, k) => `<c:dPt><c:idx val="${k}"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="${PALETTE[k % PALETTE.length].slice(1).toUpperCase()}"/></a:solidFill></c:spPr></c:dPt>`).join('') : '';
    const cat = catRef ? `<c:cat><c:strRef><c:f>${catRef}</c:f>${strCache(data.cats)}</c:strRef></c:cat>` : `<c:cat><c:strLit><c:ptCount val="${data.cats.length}"/>${data.cats.map((v, k) => `<c:pt idx="${k}"><c:v>${esc(v)}</c:v></c:pt>`).join('')}</c:strLit></c:cat>`;
    const val = `<c:val><c:numRef><c:f>${sn}!${abs(first, col)}:${abs(last, col)}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${s.vals.length}"/>${s.vals.map((v, k) => `<c:pt idx="${k}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numCache></c:numRef></c:val>`;
    return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx}${sp}${dpt}${cat}${val}${d.type === 'line' ? '<c:smooth val="0"/>' : ''}</c:ser>`;
  }).join('');
  const axes = d.type === 'pie' ? '' : `<c:catAx><c:axId val="111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="222"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx><c:valAx><c:axId val="222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="111"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`;
  const ax = '<c:axId val="111"/><c:axId val="222"/>';
  const plot = d.type === 'column' ? `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${ser}<c:gapWidth val="100"/>${ax}</c:barChart>`
    : d.type === 'line' ? `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${ser}<c:marker val="1"/>${ax}</c:lineChart>`
      : `<c:pieChart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="0"/></c:pieChart>`;
  const title = d.title ? `<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:rPr lang="pl-PL" sz="1400" b="1"/><a:t>${esc(d.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>` : '';
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="${C_NS}" xmlns:a="${A_NS}" xmlns:r="${R_NS}"><c:roundedCorners val="0"/><c:chart>${title}<c:autoTitleDeleted val="${d.title ? 0 : 1}"/><c:plotArea><c:layout/>${plot}${axes}</c:plotArea>${data.series.length > 1 || d.type === 'pie' ? '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>' : ''}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`;
}

/** Dodaje do archiwum rysunki i wykresy arkusza; zwraca id relacji `drawing` albo null. */
export function writeSheetCharts(zip: JSZip, sh: Sheet, sheetIdx: number, getVal: (r: number, c: number) => unknown, counter: { chart: number; drawing: number }, ctParts: string[]): boolean {
  const list = sh.charts ?? [];
  const usable = list.map((d) => ({ d, data: readChartData(getVal, d) })).filter((x) => x.data.series.length);
  if (!usable.length) return false;
  const dn = ++counter.drawing;
  const anchors: string[] = [], rels: string[] = [];
  usable.forEach(({ d, data }, i) => {
    const cn = ++counter.chart;
    zip.file(`xl/charts/chart${cn}.xml`, chartXml(d, data, sh.name));
    ctParts.push(`<Override PartName="/xl/charts/chart${cn}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`);
    rels.push(`<Relationship Id="rId${i + 1}" Type="${R_NS}/chart" Target="../charts/chart${cn}.xml"/>`);
    const f = pxToCell(sh, d.x, d.y);
    anchors.push(`<xdr:oneCellAnchor><xdr:from><xdr:col>${f.c}</xdr:col><xdr:colOff>${f.co}</xdr:colOff><xdr:row>${f.r}</xdr:row><xdr:rowOff>${f.ro}</xdr:rowOff></xdr:from><xdr:ext cx="${Math.round(d.w * EMU)}" cy="${Math.round(d.h * EMU)}"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${i + 2}" name="Wykres ${i + 1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${C_NS}"><c:chart xmlns:c="${C_NS}" r:id="rId${i + 1}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>`);
  });
  zip.file(`xl/drawings/drawing${dn}.xml`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A_NS}" xmlns:r="${R_NS}">${anchors.join('')}</xdr:wsDr>`);
  zip.file(`xl/drawings/_rels/drawing${dn}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`);
  ctParts.push(`<Override PartName="/xl/drawings/drawing${dn}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`);
  zip.file(`xl/worksheets/_rels/sheet${sheetIdx + 1}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R_NS}/drawing" Target="../drawings/drawing${dn}.xml"/></Relationships>`);
  return true;
}

const byLocal = (el: Element | Document, name: string) => Array.from(el.getElementsByTagName('*')).filter((e) => e.localName === name);
const refOf = (f: string | null | undefined) => {
  const m = /^(?:'((?:[^']|'')+)'|([^!]+))!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/.exec((f ?? '').trim());
  if (!m) return null;
  const a = parseAddr(`${m[3]}${m[4]}`)!, b = m[5] ? parseAddr(`${m[5]}${m[6]}`)! : a;
  return { sheet: (m[1] ?? m[2]).replace(/''/g, "'"), r1: a.r, c1: a.c, r2: b.r, c2: b.c };
};

/** Wczytuje wykresy arkusza z jego rysunku; nieobsługiwane typy są pomijane. */
export async function readSheetCharts(zip: JSZip, sheetPath: string, sheetDoc: Document, sh: Sheet): Promise<void> {
  const drawEl = byLocal(sheetDoc, 'drawing')[0];
  if (!drawEl) return;
  const rid = drawEl.getAttributeNS(R_NS, 'id') ?? drawEl.getAttribute('r:id');
  const dir = sheetPath.replace(/[^/]+$/, ''), file = sheetPath.slice(dir.length);
  const parse = (s: string) => new DOMParser().parseFromString(s, 'application/xml');
  const resolve = (base: string, target: string) => { if (target.startsWith('/')) return target.slice(1); const parts = base.split('/').filter(Boolean); for (const t of target.split('/')) { if (t === '..') parts.pop(); else if (t !== '.') parts.push(t); } return parts.join('/'); };
  const relsOf = async (path: string) => {
    const d = path.replace(/[^/]+$/, ''), f = path.slice(d.length); const x = await zip.file(`${d}_rels/${f}.rels`)?.async('string');
    const m = new Map<string, string>(); if (x) for (const r of Array.from(parse(x).getElementsByTagName('Relationship'))) m.set(r.getAttribute('Id') ?? '', resolve(d, r.getAttribute('Target') ?? ''));
    return m;
  };
  void dir; void file;
  const drawPath = (await relsOf(sheetPath)).get(rid ?? '');
  if (!drawPath) return;
  const dxml = await zip.file(drawPath)?.async('string'); if (!dxml) return;
  const drels = await relsOf(drawPath);
  for (const anc of byLocal(parse(dxml), 'oneCellAnchor').concat(byLocal(parse(dxml), 'twoCellAnchor'))) {
    const ch = byLocal(anc, 'chart')[0]; if (!ch) continue;
    const cpath = drels.get(ch.getAttributeNS(R_NS, 'id') ?? ch.getAttribute('r:id') ?? ''); if (!cpath) continue;
    const cxml = await zip.file(cpath)?.async('string'); if (!cxml) continue;
    const cd = parse(cxml);
    const kind = (['barChart', 'lineChart', 'pieChart'] as const).find((k) => byLocal(cd, k).length);
    if (!kind) continue;
    const type: ChartType = kind === 'barChart' ? 'column' : kind === 'lineChart' ? 'line' : 'pie';
    const num = (e: Element | undefined, n: string) => parseInt(byLocal(e ?? anc, n)[0]?.textContent ?? '0', 10);
    const from = byLocal(anc, 'from')[0]; const p = cellToPx(sh, num(from, 'col'), num(from, 'row'), num(from, 'colOff'), num(from, 'rowOff'));
    let w = 440, h = 300;
    const ext = byLocal(anc, 'ext')[0];
    if (ext?.getAttribute('cx')) { w = Math.round(+ext.getAttribute('cx')! / EMU); h = Math.round(+ext.getAttribute('cy')! / EMU); }
    else { const to = byLocal(anc, 'to')[0]; if (to) { const q = cellToPx(sh, num(to, 'col'), num(to, 'row'), num(to, 'colOff'), num(to, 'rowOff')); w = Math.round(q.x - p.x); h = Math.round(q.y - p.y); } }
    const sers = byLocal(cd, 'ser');
    const valRefs = sers.map((s) => refOf(byLocal(byLocal(s, 'val')[0] ?? s, 'f')[0]?.textContent)).filter((x) => !!x) as NonNullable<ReturnType<typeof refOf>>[];
    if (!valRefs.length) continue;
    const catRef = refOf(byLocal(byLocal(sers[0], 'cat')[0] ?? sers[0], 'f')[0]?.textContent);
    const hasTx = !!byLocal(sers[0], 'tx')[0] && !!refOf(byLocal(byLocal(sers[0], 'tx')[0], 'f')[0]?.textContent);
    const cols = valRefs.map((v) => v.c1);
    const c1 = catRef ? Math.min(catRef.c1, ...cols) : Math.min(...cols), c2 = Math.max(...cols);
    const r1 = Math.min(...valRefs.map((v) => v.r1)) - (hasTx ? 1 : 0), r2 = Math.max(...valRefs.map((v) => v.r2));
    const title = byLocal(byLocal(cd, 'title')[0] ?? cd, 't').map((t) => t.textContent ?? '').join('');
    (sh.charts ??= []).push({ id: 'ch' + Math.random().toString(36).slice(2, 8), type, title: byLocal(cd, 'title').length ? title : '', r1: Math.max(0, r1), c1, r2, c2, x: p.x, y: p.y, w: Math.max(200, w), h: Math.max(140, h) });
  }
}
export { addr };
