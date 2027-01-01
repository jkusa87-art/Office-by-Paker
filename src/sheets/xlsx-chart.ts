import { canStack, cleanPaint, labelsXml, type ChartPaint } from './chart-paint';
import { columns, rows } from './axisGeometry';
// Wykresy w pliku XLSX (DrawingML): zapis i odczyt kolumnowych, liniowych i kołowych.
import type PakerZip from '../io/paker-zip.mjs';
import { ChartData, ChartDef, ChartType, PALETTE, readChartData, scatterXValues, chartKey, lookOf, type SeriesKind, type SeriesLook } from './chart';
import { Sheet, addr, colName, parseAddr } from './model';
import { captureAnchor, chartLabel, readRels, writeForeign, type ForeignCounter } from './xlsx-foreign';
import { bytesToDataUri, dataUriToBytes, mimeFromName } from '../io/util';

const C_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart', A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing', R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const EMU = 9525, HEAD_H = 24, ROWHEAD_W = 48;
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const qs = (n: string) => `'${n.replace(/'/g, "''")}'`;
const abs = (r: number, c: number) => `$${colName(c)}$${r + 1}`;

export function pxToCell(sh: Sheet, x: number, y: number) {
  const c=columns(sh).locate(x-ROWHEAD_W), r=rows(sh).locate(y-HEAD_H);
  return {c:c.index,r:r.index,co:Math.round(c.delta*EMU),ro:Math.round(r.delta*EMU)};
}
function cellToPx(sh: Sheet, c: number, r: number, co: number, ro: number) {
  return {x:ROWHEAD_W+columns(sh).offset(c)+co/EMU,y:HEAD_H+rows(sh).offset(r)+ro/EMU};
}

export function chartXml(d: ChartDef, data: ChartData, sheetName: string, look?: ChartPaint): string {
  const paint = cleanPaint(look), rgb = (c: string) => c.slice(1).toUpperCase(), stack = paint?.stack && canStack(d.type) ? (paint.stack === 'percent' ? 'percentStacked' : 'stacked') : undefined;
  const sn = esc(qs(sheetName)), meta = data.meta!;
  const first = meta.firstData, last = d.r2;
  const catRef = meta.catCol !== null ? `${sn}!${abs(first, meta.catCol)}:${abs(last, meta.catCol)}` : null;
  const strCache = (vals: string[]) => `<c:strCache><c:ptCount val="${vals.length}"/>${vals.map((v, i) => `<c:pt idx="${i}"><c:v>${esc(v)}</c:v></c:pt>`).join('')}</c:strCache>`;
  const x=d.type==='scatter'?scatterXValues(data.cats):undefined;
  const xCache=(type:'numCache'|'numLit')=>`<c:${type}><c:formatCode>General</c:formatCode><c:ptCount val="${x!.values.length}"/>${x!.values.map((v,k)=>Number.isFinite(v)?`<c:pt idx="${k}"><c:v>${v}</c:v></c:pt>`:'').join('')}</c:${type}>`;
  const xVal=!x?'':catRef
    ? (x.numeric
      ? `<c:xVal><c:numRef><c:f>${catRef}</c:f>${xCache('numCache')}</c:numRef></c:xVal>`
      // An entirely text-based range has ordinal X positions. Retain the
      // source labels rather than claiming that the text cells are numeric.
      : `<c:xVal><c:strRef><c:f>${catRef}</c:f>${strCache(data.cats)}</c:strRef></c:xVal>`)
    : `<c:xVal>${xCache('numLit')}</c:xVal>`;
  const looks = data.series.map((s, i) => lookOf(s, i, data.series.length));
  const sers = data.series.map((s, i) => {
    const t = d.type === 'combo' ? looks[i].kind : d.type;
    const col = s.col ?? d.c1 + i;
    const tx = meta.headerRow ? `<c:tx><c:strRef><c:f>${sn}!${abs(first - 1, col)}</c:f>${strCache([s.name])}</c:strRef></c:tx>` : `<c:tx><c:v>${esc(s.name)}</c:v></c:tx>`;
    const color = rgb(paint?.colors?.[i] ?? PALETTE[i % PALETTE.length]);
    const sp = t === 'scatter' ? `<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="7"/><c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></c:spPr></c:marker>` : t === 'line' ? `<c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="5"/></c:marker>` : t === 'pie' ? '' : `<c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></c:spPr>${t === 'area' ? '' : '<c:invertIfNegative val="0"/>'}`;
    const dpt = t === 'pie' ? data.cats.map((_, k) => `<c:dPt><c:idx val="${k}"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="${rgb(paint?.points?.[k] ?? PALETTE[k % PALETTE.length])}"/></a:solidFill></c:spPr></c:dPt>`).join('') : data.series.length === 1 && (t === 'column' || t === 'bar') ? (paint?.points ?? []).slice(0, data.cats.length).map((c, k) => (c ? `<c:dPt><c:idx val="${k}"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="${rgb(c)}"/></a:solidFill></c:spPr></c:dPt>` : '')).join('') : '';
    const cat = catRef ? `<c:cat><c:strRef><c:f>${catRef}</c:f>${strCache(data.cats)}</c:strRef></c:cat>` : `<c:cat><c:strLit><c:ptCount val="${data.cats.length}"/>${data.cats.map((v, k) => `<c:pt idx="${k}"><c:v>${esc(v)}</c:v></c:pt>`).join('')}</c:strLit></c:cat>`;
    const val = `<c:val><c:numRef><c:f>${sn}!${abs(first, col)}:${abs(last, col)}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${s.vals.length}"/>${s.vals.map((v, k) => ((t==='line'||t==='area'||t==='scatter')&&s.missing?.[k])||(x&&!Number.isFinite(x.values[k]))?'':`<c:pt idx="${k}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numCache></c:numRef></c:val>`;
    if (t === 'scatter') return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx}${sp}${labelsXml(paint)}${xVal}${val.replace(/c:val>/g, 'c:yVal>')}<c:smooth val="0"/></c:ser>`;
    return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx}${sp}${dpt}${labelsXml(paint)}${cat}${val}${t === 'line' ? '<c:smooth val="0"/>' : ''}</c:ser>`;
  });
  const ser = sers.join('');
  const valAx2 = (id: string, cross: string, pos: string) => `<c:valAx><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${pos}"/><c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${cross}"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>`;
  const axes = d.type === 'pie' ? '' : d.type === 'scatter' ? valAx2('111', '222', 'b') + valAx2('222', '111', 'l') : d.type === 'bar' ? `<c:catAx><c:axId val="111"/><c:scaling><c:orientation val="maxMin"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="222"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx><c:valAx><c:axId val="222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="111"/><c:crosses val="max"/><c:crossBetween val="between"/></c:valAx>` : `<c:catAx><c:axId val="111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="222"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx><c:valAx><c:axId val="222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="111"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`;
  const ax = '<c:axId val="111"/><c:axId val="222"/>';
  const group = (kind: SeriesKind, sec: boolean) => {
    const own = sers.filter((_, i) => looks[i].kind === kind && !!looks[i].sec === sec).join(''); if (!own) return '';
    const ids = sec ? '<c:axId val="333"/><c:axId val="444"/>' : ax;
    return kind === 'column' ? `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${own}<c:gapWidth val="100"/>${ids}</c:barChart>`
      : kind === 'area' ? `<c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>${own}${ids}</c:areaChart>`
        : `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${own}<c:marker val="1"/>${ids}</c:lineChart>`;
  };
  const both = (sec: boolean) => group('area', sec) + group('column', sec) + group('line', sec);
  // Osie pomocnicze: ukryta oś kategorii i oś wartości po prawej stronie.
  const auxAxes = d.type === 'combo' && looks.some((l) => l.sec) ? `<c:valAx><c:axId val="444"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="r"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="333"/><c:crosses val="max"/><c:crossBetween val="between"/></c:valAx><c:catAx><c:axId val="333"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="1"/><c:axPos val="b"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="444"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>` : '';
  const plot = d.type === 'combo' ? both(false) + both(true) : d.type === 'bar' ? `<c:barChart><c:barDir val="bar"/><c:grouping val="${stack ?? 'clustered'}"/><c:varyColors val="0"/>${ser}<c:gapWidth val="100"/>${stack ? '<c:overlap val="100"/>' : ''}${ax}</c:barChart>`
    : d.type === 'area' ? `<c:areaChart><c:grouping val="${stack ?? 'standard'}"/><c:varyColors val="0"/>${ser}${ax}</c:areaChart>`
      : d.type === 'scatter' ? `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${ser}${ax}</c:scatterChart>`
        : d.type === 'column' ? `<c:barChart><c:barDir val="col"/><c:grouping val="${stack ?? 'clustered'}"/><c:varyColors val="0"/>${ser}<c:gapWidth val="100"/>${stack ? '<c:overlap val="100"/>' : ''}${ax}</c:barChart>`
    : d.type === 'line' ? `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${ser}<c:marker val="1"/>${ax}</c:lineChart>`
      : `<c:pieChart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="0"/></c:pieChart>`;
  const title = d.title ? `<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:rPr lang="pl-PL" sz="1400" b="1"/><a:t>${esc(d.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>` : '';
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="${C_NS}" xmlns:a="${A_NS}" xmlns:r="${R_NS}"><c:roundedCorners val="0"/><c:chart>${title}<c:autoTitleDeleted val="${d.title ? 0 : 1}"/><c:plotArea><c:layout/>${plot}${d.type === 'combo' && looks.every((l) => l.sec) ? '' : axes}${auxAxes}</c:plotArea>${data.series.length > 1 || d.type === 'pie' ? '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>' : ''}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`;
}

/** Wykres prezentacji (dane własne) -> XML wykresu z odwołaniami do osadzonego arkusza „Sheet1”. */
export function slideChartXml(ch: { type: ChartDef['type']; title: string; hole?: boolean; cats: string[]; series: { name: string; vals: number[]; missing?: boolean[]; kind?: SeriesKind; sec?: boolean }[] }, look?: ChartPaint): string {
  const n = ch.cats.length;
  const d = { id: 'x', type: ch.type, title: ch.title, r1: 0, c1: 0, r2: n, c2: ch.series.length, x: 0, y: 0, w: 0, h: 0 } as ChartDef;
  const data: ChartData = { cats: ch.cats, series: ch.series.map((s, i) => ({ ...s, col: i + 1 })), meta: { catCol: 0, headerRow: true, firstData: 1 } };
  const xml = chartXml(d, data, 'Sheet1', look);
  return (ch.hole && ch.type === 'pie' ? xml.replace('<c:pieChart>', '<c:doughnutChart>').replace('</c:pieChart>', '<c:holeSize val="50"/></c:doughnutChart>') : xml).replace('</c:chartSpace>', '<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>');
}

function anchorOf(sh: Sheet, d: ChartDef, i: number, rid: string): string {
    const f = pxToCell(sh, d.x, d.y);
    return `<xdr:oneCellAnchor><xdr:from><xdr:col>${f.c}</xdr:col><xdr:colOff>${f.co}</xdr:colOff><xdr:row>${f.r}</xdr:row><xdr:rowOff>${f.ro}</xdr:rowOff></xdr:from><xdr:ext cx="${Math.round(d.w * EMU)}" cy="${Math.round(d.h * EMU)}"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${i + 2}" name="Wykres ${i + 1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${C_NS}"><c:chart xmlns:c="${C_NS}" r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>`;
}
/** Dodaje do archiwum rysunki i wykresy arkusza; zwraca id relacji `drawing` albo null. */
export function writeSheetCharts(zip: PakerZip, sh: Sheet, sheetIdx: number, getVal: (r: number, c: number) => unknown, counter: { chart: number; drawing: number; media: number }, ctParts: string[], keep: ForeignCounter = { n: 0 }, renames: Map<string, string> = new Map()): boolean {
  const list = sh.charts ?? [];
  const usable = list.map((d) => ({ d, data: readChartData(getVal, d) })).filter((x) => x.data.series.length);
  const pics = (sh.images ?? []).map((im) => ({ im, d: dataUriToBytes(im.src) })).filter((x) => !!x.d) as { im: NonNullable<Sheet['images']>[number]; d: { bytes: Uint8Array; mime: string } }[];
  const foreign = [...(sh.foreign ?? [])];
  if (!usable.length && !pics.length && !foreign.length) return false;
  const dn = ++counter.drawing;
  const anchors: string[] = [], rels: string[] = [];
  usable.forEach(({ d, data }, i) => {
    const rel = d.src && d.srcKey === chartKey(d) ? d.src.rels.find((r) => r.type.endsWith('/chart')) : undefined;
    if (rel) { foreign.push({ ...d.src!, xml: anchorOf(sh, d, i, rel.id).replace('<xdr:oneCellAnchor>', `<xdr:oneCellAnchor xmlns:xdr="${XDR}" xmlns:a="${A_NS}" xmlns:r="${R_NS}">`) }); return; }
    const cn = ++counter.chart;
    zip.file(`xl/charts/chart${cn}.xml`, chartXml(d, data, sh.name));
    ctParts.push(`<Override PartName="/xl/charts/chart${cn}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`);
    rels.push(`<Relationship Id="rId${i + 1}" Type="${R_NS}/chart" Target="../charts/chart${cn}.xml"/>`);
    anchors.push(anchorOf(sh, d, i, `rId${i + 1}`));
  });
  pics.forEach(({ im, d }, k) => {
    const mn = ++counter.media; const ext = d.mime.split('/')[1].replace('jpeg', 'jpg');
    zip.file(`xl/media/image${mn}.${ext}`, d.bytes);
    const ctd = `<Default Extension="${ext}" ContentType="${d.mime}"/>`; if (!ctParts.includes(ctd)) ctParts.push(ctd);
    const rid = `rId${usable.length + k + 1}`;
    rels.push(`<Relationship Id="${rid}" Type="${R_NS}/image" Target="../media/image${mn}.${ext}"/>`);
    anchors.push(`<xdr:oneCellAnchor><xdr:from><xdr:col>${im.c}</xdr:col><xdr:colOff>${Math.round(im.dx * EMU)}</xdr:colOff><xdr:row>${im.r}</xdr:row><xdr:rowOff>${Math.round(im.dy * EMU)}</xdr:rowOff></xdr:from><xdr:ext cx="${Math.round(im.w * EMU)}" cy="${Math.round(im.h * EMU)}"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${usable.length + k + 2}" name="Obraz ${k + 1}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${Math.round(im.w * EMU)}" cy="${Math.round(im.h * EMU)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>`);
  });
  const kept = writeForeign(zip, foreign, keep, ctParts, renames);
  anchors.push(...kept.anchors); rels.push(...kept.rels);
  const extraNs = Object.entries(kept.ns).filter(([k]) => !['xmlns:xdr', 'xmlns:a', 'xmlns:r'].includes(k)).map(([k, v]) => ` ${k}="${esc(v)}"`).join('');
  zip.file(`xl/drawings/drawing${dn}.xml`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A_NS}" xmlns:r="${R_NS}"${extraNs}>${anchors.join('')}</xdr:wsDr>`);
  zip.file(`xl/drawings/_rels/drawing${dn}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`);
  ctParts.push(`<Override PartName="/xl/drawings/drawing${dn}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`);
  zip.file(`xl/worksheets/_rels/sheet${sheetIdx + 1}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R_NS}/drawing" Target="../drawings/drawing${dn}.xml"/></Relationships>`);
  return true;
}

const shapeLabel = (anc: Element) => { const s = byLocal(anc, 'slicer').concat(byLocal(anc, 'timeslicer'))[0], n = s?.getAttribute('name'); return !n ? 'Kształt lub pole tekstowe' : `${s.localName === 'slicer' ? 'Fragmentator' : 'Oś czasu'}: ${n}`; };
const byLocal = (el: Element | Document, name: string) => Array.from(el.getElementsByTagName('*')).filter((e) => e.localName === name);
const refOf = (f: string | null | undefined) => {
  const m = /^(?:'((?:[^']|'')+)'|([^!]+))!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/.exec((f ?? '').trim());
  if (!m) return null;
  const a = parseAddr(`${m[3]}${m[4]}`)!, b = m[5] ? parseAddr(`${m[5]}${m[6]}`)! : a;
  return { sheet: (m[1] ?? m[2]).replace(/''/g, "'"), r1: a.r, c1: a.c, r2: b.r, c2: b.c };
};

/** Wczytuje wykresy i obrazy z rysunku arkusza; czego nie umiemy wyświetlić, zachowuje do zapisu. */
export async function readSheetCharts(zip: PakerZip, sheetPath: string, sheetDoc: Document, sh: Sheet): Promise<void> {
  const drawEl = byLocal(sheetDoc, 'drawing')[0];
  if (!drawEl) return;
  const rid = drawEl.getAttributeNS(R_NS, 'id') ?? drawEl.getAttribute('r:id');
  const parse = (s: string) => new DOMParser().parseFromString(s, 'application/xml');
  const drawPath = (await readRels(zip, sheetPath)).find((r) => r.id === rid)?.target;
  if (!drawPath) return;
  const dxml = await zip.file(drawPath)?.async('string'); if (!dxml) return;
  const rels = await readRels(zip, drawPath);
  const drels = new Map(rels.map((r) => [r.id, r.target]));
  const anchors = Array.from(parse(dxml).getElementsByTagName('*')).filter((e) => /^(oneCell|twoCell|absolute)Anchor$/.test(e.localName));
  for (const anc of anchors) {
    if (byLocal(anc, 'compatExt').length) continue; // formanty formularza
    const n1 = (e: Element | undefined, n: string) => parseInt(byLocal(e ?? anc, n)[0]?.textContent ?? '0', 10);
    const boxOf = () => {
      const direct = (n: string) => Array.from(anc.children).find((e) => e.localName === n);
      const fr = direct('from'), to = direct('to'), ex = direct('ext'), pos = direct('pos');
      const p = pos ? { x: ROWHEAD_W + +(pos.getAttribute('x') ?? 0) / EMU, y: HEAD_H + +(pos.getAttribute('y') ?? 0) / EMU } : cellToPx(sh, n1(fr, 'col'), n1(fr, 'row'), n1(fr, 'colOff'), n1(fr, 'rowOff'));
      let w = 440, h = 300;
      if (ex?.getAttribute('cx')) { w = Math.round(+ex.getAttribute('cx')! / EMU); h = Math.round(+ex.getAttribute('cy')! / EMU); }
      else if (to) { const q = cellToPx(sh, n1(to, 'col'), n1(to, 'row'), n1(to, 'colOff'), n1(to, 'rowOff')); w = Math.round(q.x - p.x); h = Math.round(q.y - p.y); }
      return { x: p.x, y: p.y, w, h };
    };
    const keep = async (label: string) => { (sh.foreign ??= []).push(await captureAnchor(zip, anc, rels, label, boxOf())); };
    const pic = Array.from(anc.children).find((e) => e.localName === 'pic');
    if (pic) {
      const blip = byLocal(pic, 'blip')[0]; const mpath = drels.get(blip?.getAttributeNS(R_NS, 'embed') ?? blip?.getAttribute('r:embed') ?? '');
      const mime = mpath ? mimeFromName(mpath) : null; const bytes = mpath && mime ? await zip.file(mpath)?.async('uint8array') : null;
      if (bytes && mime) {
        const fr = byLocal(anc, 'from')[0], { x,y,w,h } = boxOf();
        const point = fr ? {r:n1(fr,'row'), c:n1(fr,'col'), ro:n1(fr,'rowOff'), co:n1(fr,'colOff')} : pxToCell(sh,x,y);
        if (w > 0 && h > 0) (sh.images ??= []).push({ src: bytesToDataUri(bytes, mime), r:point.r, c:point.c, dx:Math.round(point.co / EMU), dy:Math.round(point.ro / EMU), w, h });
      } else await keep('Obraz (nieobsługiwany format)');
      continue;
    }
    const ch = byLocal(anc, 'chart')[0];
    if (!ch) { await keep(shapeLabel(anc)); continue; }
    const cpath = drels.get(ch.getAttributeNS(R_NS, 'id') ?? ch.getAttribute('r:id') ?? ''); if (!cpath) continue;
    const cxml = await zip.file(cpath)?.async('string'); if (!cxml) continue;
    const cd = parse(cxml);
    const plots = Array.from(byLocal(cd, 'plotArea')[0]?.children ?? []).filter((e) => /Chart$/.test(e.localName));
    const val = (n: string) => byLocal(plots[0] ?? cd, n)[0]?.getAttribute('val') ?? '';
    const k = plots.length === 1 ? plots[0]!.localName : '';
    const kindOf = (e: Element): SeriesKind | null => {
      const g = byLocal(e, 'grouping')[0]?.getAttribute('val') ?? '';
      if (!['', 'clustered', 'standard'].includes(g)) return null;
      return e.localName === 'barChart' ? (byLocal(e, 'barDir')[0]?.getAttribute('val') === 'bar' ? null : 'column') : e.localName === 'lineChart' ? 'line' : e.localName === 'areaChart' ? 'area' : null;
    };
    const combo = plots.length > 1 && plots.every((e) => kindOf(e));
    const type: ChartType | null = combo ? 'combo' : k === 'barChart' && ['', 'clustered', 'standard'].includes(val('grouping')) ? (val('barDir') === 'bar' ? 'bar' : 'column')
      : k === 'areaChart' && ['', 'standard'].includes(val('grouping')) ? 'area' : k === 'scatterChart' ? 'scatter'
      : k === 'lineChart' && ['', 'standard'].includes(val('grouping')) ? 'line' : k === 'pieChart' ? 'pie' : null;
    const hasRefs = byLocal(cd, 'ser').some((s) => refOf(byLocal(byLocal(s, 'val')[0] ?? byLocal(s, 'yVal')[0] ?? s, 'f')[0]?.textContent));
    if (!type || !hasRefs) { await keep(chartLabel(cd)); continue; }
    const p = boxOf(), {w,h} = p;
    const sers = byLocal(cd, 'ser');
    const dataRef=(ser:Element,name:string)=>{
      const container=byLocal(ser,name)[0];
      return container?refOf(byLocal(container,'f')[0]?.textContent):null;
    };
    const valRefs = sers.map(s=>dataRef(s,type==='scatter'?'yVal':'val')).filter((x) => !!x) as NonNullable<ReturnType<typeof refOf>>[];
    if (!valRefs.length) continue;
    const catRef = dataRef(sers[0],type==='scatter'?'xVal':'cat');
    const hasTx = !!byLocal(sers[0], 'tx')[0] && !!refOf(byLocal(byLocal(sers[0], 'tx')[0], 'f')[0]?.textContent);
    const cols = valRefs.map((v) => v.c1);
    const look: Record<number, SeriesLook> = {};
    if (combo) {
      const v0 = valRefs[0];
      // Osobne arkusze, wiersze albo powtórzona kolumna nie mieszczą się w jednym zakresie – zostaje oryginał.
      if (valRefs.length !== sers.length || new Set(cols).size !== cols.length || Math.max(...cols) - Math.min(...cols) + 1 !== cols.length || valRefs.some((v) => v.c1 !== v.c2 || v.r1 !== v0.r1 || v.r2 !== v0.r2 || v.sheet.toLowerCase() !== v0.sheet.toLowerCase())) { await keep(chartLabel(cd)); continue; }
      // Oś pomocnicza to ta, której oś wartości przecina się po przeciwnej stronie.
      const right = new Set(byLocal(cd, 'valAx').filter((x) => byLocal(x, 'axPos')[0]?.getAttribute('val') === 'r' || byLocal(x, 'crosses')[0]?.getAttribute('val') === 'max').map((x) => byLocal(x, 'axId')[0]?.getAttribute('val') ?? ''));
      for (const p of plots) { const sec = Array.from(p.children).some((e) => e.localName === 'axId' && right.has(e.getAttribute('val') ?? '')); for (const s of byLocal(p, 'ser')) look[dataRef(s, 'val')!.c1] = { kind: kindOf(p)!, ...(sec ? { sec } : {}) }; }
    }
    const c1 = catRef ? Math.min(catRef.c1, ...cols) : Math.min(...cols), c2 = Math.max(...cols);
    const r1 = Math.min(...valRefs.map((v) => v.r1)) - (hasTx ? 1 : 0), r2 = Math.max(...valRefs.map((v) => v.r2));
    const title = byLocal(byLocal(cd, 'title')[0] ?? cd, 't').map((t) => t.textContent ?? '').join('');
    const src = await captureAnchor(zip, anc, rels, '', boxOf()), made: ChartDef = { id: 'ch' + Math.random().toString(36).slice(2, 8), type, title: byLocal(cd, 'title').length ? title : '', r1: Math.max(0, r1), c1, r2, c2, x: p.x, y: p.y, w: Math.max(200, w), h: Math.max(140, h) };
    if (combo) made.look = Object.fromEntries(Object.entries(look).map(([c, l]) => [Number(c) - c1, l]));
    made.src = src; made.srcKey = chartKey(made); (sh.charts ??= []).push(made);
  }
}
export { addr };
