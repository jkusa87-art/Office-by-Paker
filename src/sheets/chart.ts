// Wykresy arkusza: dane z zakresu komórek → SVG (kolumnowy, liniowy, kołowy).
export type ChartType = 'column' | 'line' | 'pie' | 'bar' | 'area' | 'scatter' | 'combo';
/** Rodzaj serii w wykresie złożonym i oś, do której należy (sec = pomocnicza, po prawej). */
export type SeriesKind = 'column' | 'line' | 'area';
export interface SeriesLook { kind: SeriesKind; sec?: boolean }
export interface ChartDef { src?: import('./xlsx-foreign').ForeignObj; srcKey?: string; sourceDeleted?: boolean; /** wykres złożony: wygląd serii według kolumny liczonej od c1 */ look?: Record<number, SeriesLook>; id: string; type: ChartType; title: string; r1: number; c1: number; r2: number; c2: number; x: number; y: number; w: number; h: number }
/** Wykres z pliku zachowuje pełny wygląd, dopóki nie zmieni się jego rodzaj, tytuł ani zakres danych. */
export const chartKey = (d: ChartDef) => JSON.stringify([d.type, d.title, d.r1, d.c1, d.r2, d.c2, !!d.sourceDeleted, ...(d.type === 'combo' ? [d.look ?? null] : [])]);
/** Domyślnie ostatnia seria jest linią, a pozostałe kolumnami. */
export const lookOf = (s: { kind?: SeriesKind; sec?: boolean }, i: number, n: number): SeriesLook => ({ kind: s.kind ?? (n > 1 && i === n - 1 ? 'line' : 'column'), ...(s.sec ? { sec: true } : {}) });
export interface ChartData { cats: string[]; series: { name: string; vals: number[]; col?: number; missing?: boolean[]; kind?: SeriesKind; sec?: boolean }[]; meta?: { catCol: number | null; headerRow: boolean; firstData: number } }

export const PALETTE = ['#2b6cb0', '#dd6b20', '#2f855a', '#b83280', '#805ad5', '#d69e2e', '#319795', '#e53e3e'];
import { escapeXml as esc } from '../io/util';
import { canStack, cleanPaint, stackRanges, type ChartPaint } from './chart-paint';
/** Kolor napisu czytelny na podanym tle. */
const inkOn = (c: string) => { const v = [1, 3, 5].map((i) => parseInt(c.slice(i, i + 2), 16)); return v[0] * 0.299 + v[1] * 0.587 + v[2] * 0.114 > 150 ? '#1a202c' : '#ffffff'; };
const tag = (x: number, y: number, text: string, color = '#2d3748', anchor = 'middle') => `<text class="chart-label" x="${x.toFixed(1)}" y="${y.toFixed(1)}" text-anchor="${anchor}" font-size="10" fill="${color}">${esc(text)}</text>`;
// A label budget is in Unicode code points, not UTF-16 halves.
const shortLabel=(s:string,n:number)=>Array.from(s).slice(0,n).join('');

/** Z zakresu wyciąga kategorie (pierwsza kolumna tekstowa) i serie (kolumny liczbowe; nagłówek, jeśli tekst). */
export function readChartData(get: (r: number, c: number) => unknown, d: Pick<ChartDef, 'r1' | 'c1' | 'r2' | 'c2'> & { type?: ChartType; sourceDeleted?: boolean; look?: Record<number, SeriesLook> }): ChartData {
  if (d.sourceDeleted) return {cats:[],series:[]};
  const isNum = (v: unknown) => typeof v === 'number' && Number.isFinite(v);
  const txt = (v: unknown) => (v === null || v === undefined ? '' : String(v));
  let { r1, c1 } = d; const { r2, c2 } = d;
  // Reject malformed or excessively large imported chart ranges before visiting cells.
  if (![r1,c1,r2,c2].every(Number.isSafeInteger) || r1<0 || c1<0 || r2<r1 || c2<c1 || r2>=1048576 || c2>=16384 || (r2-r1+1)*(c2-c1+1)>2097152) return {cats:[],series:[]};
  const rowsN = r2 - r1 + 1;
  // pierwsza kolumna jako kategorie, jeśli większość to tekst
  let textCells = 0, total = 0;
  for (let r = r1; r <= r2; r++) { const v = get(r, c1); if (v !== null && v !== undefined && v !== '') { total++; if (!isNum(v)) textCells++; } }
  const catCol = (total > 0 && textCells * 2 >= total && c2 > c1) || (d.type === 'scatter' && c2 > c1);
  if (catCol) c1++;
  // pierwszy wiersz jako nagłówki, jeśli w kolumnach danych jest tekst
  let headerRow = false;
  if (rowsN > 1) for (let c = c1; c <= c2; c++) { const v = get(r1, c); if (typeof v==='string' && v!=='') headerRow = true; }
  const firstData = headerRow ? r1 + 1 : r1;
  const cats: string[] = [];
  for (let r = firstData; r <= r2; r++) cats.push(catCol ? txt(get(r, d.c1)) : String(r - firstData + 1));
  const series: ChartData['series'] = [];
  for (let c = c1; c <= c2; c++) {
    const vals: number[] = [], missing: boolean[] = []; let any = false;
    for (let r = firstData; r <= r2; r++) { const v = get(r, c); if (isNum(v)) { vals.push(v as number); missing.push(false); any = true; } else {vals.push(0);missing.push(true);} }
    if (any) series.push({ col: c, name: headerRow ? txt(get(r1, c)) || `Seria ${series.length + 1}` : `Seria ${series.length + 1}`, vals, ...(missing.some(Boolean)?{missing}:{}) });
  }
  void r1;
  if (d.type === 'combo') series.forEach((s, i) => Object.assign(s, lookOf(d.look?.[s.col! - d.c1] ?? {}, i, series.length)));
  return { cats, series, meta: { catCol: catCol ? d.c1 : null, headerRow, firstData } };
}

function chartAxis(series: ChartData['series']) {
  let lo=0,hi=0;
  for(const s of series) s.vals.forEach((v,i)=>{if(!s.missing?.[i]&&Number.isFinite(v)){lo=Math.min(lo,v);hi=Math.max(hi,v);}});
  const magnitude=Math.max(-lo,hi) || 1;
  const min=lo/magnitude,max=hi/magnitude;
  const span=max-min || 1;
  // Okrągła podziałka w prawdziwych jednostkach (5, 10, 15), a nie w ułamkach największej wartości.
  const unit=magnitude>1e-200&&magnitude<1e200?magnitude:1;
  const raw=span/5*unit,p=Math.pow(10,Math.floor(Math.log10(raw)));
  const real=([1,2,2.5,5,10].find(m=>m*p>=raw*(1-1e-9)) ?? 10)*p,step=real/unit;
  const first=Math.floor(min/step+1e-9),last=Math.max(first+1,Math.ceil(max/step-1e-9));
  const lower=first*step,upper=last*step;
  const ratio=(v:number)=>((v/magnitude)-lower)/(upper-lower);
  const ticks=Array.from({length:last-first+1},(_,i)=>(first+i)*step).map(v=>({ratio:(v-lower)/(upper-lower),value:Math.max(-Number.MAX_VALUE,Math.min(Number.MAX_VALUE,Number((v*magnitude).toPrecision(12))))}));
  return {ratio,ticks};
}

const fmt = (n: number) => (Math.abs(n) >= 1e12 || (n !== 0 && Math.abs(n) < 0.01) ? n.toExponential(2).replace('.', ',') : Math.abs(n) >= 1e6 ? (n / 1e6).toFixed(1) + ' mln' : Math.abs(n) >= 1e4 ? Math.round(n).toLocaleString('pl-PL') : String(Math.round(n * 100) / 100).replace('.', ','));

/** Use the same numeric/ordinal X coordinate policy in display and export. */
export function scatterXValues(cats:readonly string[]) {
  let numeric=false;
  const xs=cats.map(c=>{
    const t=c.trim();
    // Labels such as 0x10 are identifiers, not decimal X coordinates.
    if(!/^[+-]?(?:\d+(?:[.,]\d*)?|[.,]\d+)(?:e[+-]?\d+)?$/i.test(t))return NaN;
    // An overflowing decimal is an invalid numerical coordinate, not a
    // reason to invent ordinal coordinates for the entire numeric series.
    numeric=true;
    const value=Number(t.replace(',','.'));
    return Number.isFinite(value)?value:NaN;
  });
  return {numeric,values:numeric?xs:cats.map((_,i)=>i+1)};
}

/** Fit the legend to its real width, preserving full labels in tooltips. */
function seriesLegend(series:ChartData['series'],left:number,width:number,y:number,tone:(k:number)=>string):string {
  const end=width-10;
  let x=left,out='';
  for(let i=0;i<series.length;i++){
    const name=series[i].name;
    const remaining=series.length-i-1;
    const countLabel=remaining?'+'+remaining:'';
    const reserve=remaining?16+countLabel.length*7:0;
    const maxChars=Math.min(16,Math.floor((end-x-24-reserve)/6.2));
    if(maxChars<1){
      const omitted=series.length-i;
      const label='+'+omitted;
      if(x+label.length*7<=end)out+=`<text x="${x}" y="${y}" font-size="11" fill="#4a5568"><title>${esc(series.slice(i).map(s=>s.name).join(', '))}</title>${label}</text>`;
      break;
    }
    const length=Array.from(name).length;
    const label=length>maxChars?shortLabel(name,Math.max(0,maxChars-1))+'…':name;
    out+=`<rect x="${x}" y="${y-9}" width="10" height="10" fill="${tone(i)}"/><text x="${x+14}" y="${y}" font-size="11" fill="#2d3748"><title>${esc(name)}</title>${esc(label)}</text>`;
    x+=24+Array.from(label).length*6.2;
  }
  return out;
}

/** Wykres złożony: warstwy, potem kolumny, na wierzchu linie; druga oś po prawej, gdy ktoś jej używa. */
function comboBody(series: (ChartData['series'][number] & { missing: boolean[] })[], cats: string[], w: number, h: number, top: number, bottom: number, color: (k: number) => string, note: (k: number, i: number) => string): string {
  const looks = series.map((s, i) => lookOf(s, i, series.length));
  const second = looks.some((l) => l.sec), first = looks.some((l) => !l.sec);
  const left = 46, right = second ? 46 : 12, pw = w - left - right, ph = h - top - bottom;
  const main = chartAxis(series.filter((_, i) => !looks[i].sec)), aux = chartAxis(series.filter((_, i) => looks[i].sec));
  const y = (v: number, sec?: boolean) => top + ph - (sec ? aux : main).ratio(v) * ph;
  let out = '';
  if (first) for (const t of main.ticks) { const py = top + ph - t.ratio * ph; out += `<line x1="${left}" x2="${w - right}" y1="${py}" y2="${py}" stroke="#e2e8f0"/><text x="${left - 6}" y="${py + 4}" text-anchor="end" font-size="10" fill="#718096">${fmt(t.value)}</text>`; }
  if (second) for (const t of aux.ticks) out += `<text x="${w - right + 6}" y="${top + ph - t.ratio * ph + 4}" font-size="10" fill="#718096">${fmt(t.value)}</text>`;
  const zero = y(0, !first);
  out += `<line x1="${left}" x2="${w - right}" y1="${zero}" y2="${zero}" stroke="#a0aec0"/>`;
  const band = pw / cats.length, every = Math.ceil(cats.length / Math.max(1, Math.floor(pw / 46)));
  cats.forEach((c, i) => { if (i % every === 0) out += `<text x="${left + band * (i + 0.5)}" y="${top + ph + 14}" text-anchor="middle" font-size="10" fill="#4a5568">${esc(shortLabel(c, 12))}</text>`; });
  const tip = (k: number, i: number) => `<title>${esc(series[k].name)}: ${esc(cats[i])} = ${series[k].vals[i]}</title>`;
  const px = (i: number) => (left + band * (i + 0.5)).toFixed(1);
  const runs = (k: number) => { const all: number[][] = []; let run: number[] = []; series[k].vals.forEach((_, i) => { if (series[k].missing[i]) { if (run.length) all.push(run); run = []; } else run.push(i); }); if (run.length) all.push(run); return all; };
  const points = (k: number, run: number[]) => run.map((i) => px(i) + ',' + y(series[k].vals[i], looks[k].sec).toFixed(1));
  looks.forEach((l, k) => { if (l.kind === 'area') for (const run of runs(k)) if (run.length > 1) out += `<polygon points="${px(run[0])},${y(0, l.sec).toFixed(1)} ${points(k, run).join(' ')} ${px(run[run.length - 1])},${y(0, l.sec).toFixed(1)}" fill="${color(k)}" fill-opacity=".4"/>`; });
  const cols = looks.flatMap((l, k) => (l.kind === 'column' ? [k] : [])), gw = band * 0.76, bw = gw / Math.max(1, cols.length);
  cols.forEach((k, n) => series[k].vals.forEach((v, i) => {
    if (series[k].missing[i]) return;
    const y0 = y(0, looks[k].sec), y1 = y(v, looks[k].sec);
    out += `<rect x="${(left + band * i + (band - gw) / 2 + bw * n).toFixed(1)}" y="${Math.min(y0, y1).toFixed(1)}" width="${Math.max(1, bw - 1).toFixed(1)}" height="${Math.abs(y0 - y1).toFixed(1)}" fill="${color(k)}">${tip(k, i)}</rect>`; if (note(k, i)) out += tag(left + band * i + (band - gw) / 2 + bw * (n + 0.5), Math.min(y0, y1) - 4, note(k, i));
  }));
  looks.forEach((l, k) => { if (l.kind === 'line') for (const run of runs(k)) {
    if (run.length > 1) out += `<polyline points="${points(k, run).join(' ')}" fill="none" stroke="${color(k)}" stroke-width="2.2" stroke-linejoin="round"/>`;
    for (const i of run) out += `<circle cx="${px(i)}" cy="${y(series[k].vals[i], l.sec).toFixed(1)}" r="3" fill="${color(k)}">${tip(k, i)}</circle>` + (note(k, i) ? tag(Number(px(i)), y(series[k].vals[i], l.sec) - 7, note(k, i)) : '');
  } });
  return out + (series.length > 1 ? seriesLegend(series, left, w, h - 12, color) : '');
}

export function chartSvg(def: Pick<ChartDef, 'type' | 'title'> & { hole?: boolean; paint?: ChartPaint }, data: ChartData, w: number, h: number): string {
  // A tiny imported or resized chart still needs positive plot dimensions.
  // Keep the requested output size and draw in a minimum logical viewport.
  const width=Number.isFinite(w)&&w>0?w:1,height=Number.isFinite(h)&&h>0?h:1;
  w=Math.max(width,240);h=Math.max(height,160);
  const { cats } = data;
  // Imported and recovered charts may have incomplete or excess cached series values.
  // Keep the category alignment, retaining the existing zero-for-missing convention.
  const series = data.series.map(s=>({...s, vals:cats.map((_,i)=>Number.isFinite(s.vals[i])?s.vals[i]:0),
    missing:cats.map((_,i)=>s.missing?.[i]===true||!Number.isFinite(s.vals[i]))}));
  const paint = cleanPaint(def.paint), tone = (k: number) => paint?.colors?.[k] ?? PALETTE[k % PALETTE.length], dot = (i: number) => paint?.points?.[i] ?? PALETTE[i % PALETTE.length];
  const fillOf = (k: number, i: number) => (series.length === 1 && paint?.points?.[i]) || tone(k);
  const stack = paint?.stack && canStack(def.type) ? stackRanges(series, cats.length, paint.stack === 'percent') : undefined, unit = paint?.stack === 'percent' && stack ? '%' : '';
  const scaled = stack ? stack.map((s, k) => ({ ...series[k], vals: s.map((v) => v[1]), missing: [] as boolean[] })) : series;
  const note = (k: number, i: number) => (paint?.labels && def.type !== 'pie' && !series[k].missing[i] ? [paint.labels.name ? cats[i] : '', paint.labels.value ? fmt(series[k].vals[i]) : ''].filter(Boolean).join('; ') : '');
  const head = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${w} ${h}" width="${width}" height="${height}" font-family="Segoe UI, Arial, sans-serif"><rect width="${w}" height="${h}" fill="#fff"/>`;
  const title = def.title ? `<text x="${w / 2}" y="20" text-anchor="middle" font-size="14" font-weight="600" fill="#2d3748">${esc(def.title)}</text>` : '';
  if (!series.length || !cats.length || !series.some(s=>s.missing.some(m=>!m))) return head + title + `<text x="${w / 2}" y="${h / 2}" text-anchor="middle" font-size="12" fill="#718096">Brak danych liczbowych w zakresie</text></svg>`;
  const legendH = series.length > 1 || def.type === 'pie' ? 22 : 0;
  const top = (def.title ? 32 : 12) + (paint?.labels && def.type !== 'pie' ? 8 : 0), bottom = 28 + legendH;
  let body = '';
  if (def.type === 'pie') {
    const raw = cats.map((_,i)=>series[0].missing[i]?0:Math.max(0,series[0].vals[i]));
    const largest=raw.reduce((max,v)=>Math.max(max,v),0);
    if(!largest)return head + title + '<text x="50%" y="50%" text-anchor="middle" fill="#718096">Brak dodatnich danych</text></svg>';
    const vals=raw.map(v=>v/largest),sum=vals.reduce((a,b)=>a+b,0);
    const positive=vals.filter(v=>v>0).length;
    const cx = w * 0.36, cy = top + (h - top - 12) / 2, rad = Math.max(20, Math.min(cx - 14, (h - top - 16) / 2));
    let a0 = -Math.PI / 2, names = ''; const c = (i: number) => shortLabel(cats[i], 14);
    vals.forEach((v, i) => {
      const a1 = a0 + (v / sum) * Math.PI * 2, large = a1 - a0 > Math.PI ? 1 : 0;
      const p = [cx + rad * Math.cos(a0), cy + rad * Math.sin(a0), cx + rad * Math.cos(a1), cy + rad * Math.sin(a1)];
      if (v > 0 && positive === 1) body += `<circle cx="${cx}" cy="${cy}" r="${rad}" fill="${dot(i)}"/>`;
      else if (v > 0) body += `<path d="M${cx},${cy} L${p[0]},${p[1]} A${rad},${rad} 0 ${large} 1 ${p[2]},${p[3]} Z" fill="${dot(i)}" stroke="#fff" stroke-width="1.5"/>`;
      if (v > 0 && paint?.labels) { const mid = (a0 + a1) / 2, r = rad * (def.hole ? 0.75 : 0.68), l = paint.labels; names += tag(cx + r * Math.cos(mid), cy + r * Math.sin(mid) + 4, [l.name ? c(i) : '', l.value ? fmt(raw[i]) : '', l.percent ? Math.round(v / sum * 100) + '%' : ''].filter(Boolean).join('; '), inkOn(dot(i))); }
      a0 = a1;
    });
    if (def.hole) body += `<circle cx="${cx}" cy="${cy}" r="${rad * 0.5}" fill="#fff"/>`;
    body += names;
    const lx = w * 0.36 + rad + 20; let ly = top + 10;
    const slots=Math.max(1,Math.floor((h-8-ly)/16)+1);
    const visible=cats.length>slots?Math.max(0,slots-1):cats.length;
    cats.slice(0,visible).forEach((c,i)=>{
      const percent=series[0].missing[i]?"—":Math.round(vals[i]/sum*100)+"%";
      const tail=' ('+percent+')';
      const maxChars=Math.max(0,Math.min(18,Math.floor((w-lx-20)/6.2)-tail.length));
      const label=Array.from(c).length>maxChars?maxChars?shortLabel(c,maxChars-1)+'…':'':c;
      body+=`<rect x="${lx}" y="${ly-9}" width="10" height="10" fill="${dot(i)}"/><text x="${lx+15}" y="${ly}" font-size="11" fill="#2d3748"><title>${esc(c)}${tail}</title>${esc(label)}${tail}</text>`;
      ly+=16;
    });
    if(visible<cats.length)body+=`<text x="${lx}" y="${ly}" font-size="11" fill="#4a5568"><title>${esc(cats.slice(visible).join(', '))}</title>+${cats.length-visible}</text>`;
    return head + title + body + '</svg>';
  }
  if (def.type === 'bar') {
    const labW = Math.min(110, 12 + cats.reduce((n,c) => Math.max(n, Math.min(c.length, 14)), 0) * 6);
    const l2 = labW, r2 = 16, pw2 = w - l2 - r2, ph2 = h - top - bottom;
    const axis=chartAxis(scaled);
    const xv = (v: number) => l2 + axis.ratio(v)*pw2;
    for (const tick of axis.ticks) { const v=tick.value,x=l2+tick.ratio*pw2; body += `<line y1="${top}" y2="${top + ph2}" x1="${x}" x2="${x}" stroke="#e2e8f0"/><text y="${top + ph2 + 14}" x="${x}" text-anchor="middle" font-size="10" fill="#718096">${fmt(v)}${unit}</text>`; }
    body += `<line y1="${top}" y2="${top + ph2}" x1="${xv(0)}" x2="${xv(0)}" stroke="#a0aec0"/>`;
    const n2 = cats.length, band2 = ph2 / n2, gh = band2 * 0.76, bh = stack ? gh : gh / series.length;
    const every=Math.max(1,Math.ceil(14/band2));
    cats.forEach((c, i) => { if(i%every===0)body += `<text x="${l2 - 6}" y="${top + band2 * (i + 0.5) + 4}" text-anchor="end" font-size="10" fill="#4a5568"><title>${esc(c)}</title>${esc(shortLabel(c,14))}</text>`; });
    series.forEach((s, k) => s.vals.forEach((v, i) => {
      if(s.missing[i])return;
      const y0 = top + band2 * i + (band2 - gh) / 2 + (stack ? 0 : bh * k), xa = xv(stack ? stack[k][i][0] : 0), xb = xv(stack ? stack[k][i][1] : v);
      body += `<rect y="${y0.toFixed(1)}" x="${Math.min(xa, xb).toFixed(1)}" height="${Math.max(1, bh - 1).toFixed(1)}" width="${Math.abs(xa - xb).toFixed(1)}" fill="${fillOf(k, i)}"><title>${esc(s.name)}: ${esc(cats[i])} = ${v}</title></rect>`;
      if (note(k, i)) body += stack ? tag((xa + xb) / 2, y0 + bh / 2 + 4, note(k, i), inkOn(fillOf(k, i))) : tag(v < 0 ? xb - 4 : xb + 4, y0 + bh / 2 + 4, note(k, i), '#2d3748', v < 0 ? 'end' : 'start');
    }));
    if (series.length > 1) body+=seriesLegend(series,l2,w,h-12,tone);
    return head + title + body + '</svg>';
  }
  if (def.type === 'combo') return head + title + comboBody(series, cats, w, h, top, bottom, tone, note) + '</svg>';
  const left = 46, right = 12, pw = w - left - right, ph = h - top - bottom;
  const scatterX=def.type==='scatter'?scatterXValues(cats).values:undefined;
  const paired=scatterX?series.map(s=>({...s,missing:s.missing.map((missing,i)=>missing||!Number.isFinite(scatterX[i]))})):scaled;
  const axis=chartAxis(paired);
  const y = (v: number) => top + ph - axis.ratio(v)*ph;
  for (const tick of axis.ticks) { const v=tick.value,py=top+ph-tick.ratio*ph; body += `<line x1="${left}" x2="${w - right}" y1="${py}" y2="${py}" stroke="#e2e8f0"/><text x="${left - 6}" y="${py + 4}" text-anchor="end" font-size="10" fill="#718096">${fmt(v)}${unit}</text>`; }
  body += `<line x1="${left}" x2="${w - right}" y1="${y(0)}" y2="${y(0)}" stroke="#a0aec0"/>`;
  const n = cats.length, band = pw / n;
  const every = Math.ceil(n / Math.max(1, Math.floor(pw / 46)));
  if (def.type !== 'scatter') cats.forEach((c, i) => { if (i % every === 0) body += `<text x="${left + band * (i + 0.5)}" y="${top + ph + 14}" text-anchor="middle" font-size="10" fill="#4a5568">${esc(shortLabel(c,12))}</text>`; });
  if (def.type === 'column') {
    const gw = band * 0.76, bw = stack ? gw : gw / series.length;
    series.forEach((s, k) => s.vals.forEach((v, i) => {
      if(s.missing[i])return;
      const x = left + band * i + (band - gw) / 2 + (stack ? 0 : bw * k), y0 = y(stack ? stack[k][i][0] : 0), y1 = y(stack ? stack[k][i][1] : v);
      body += `<rect x="${x.toFixed(1)}" y="${Math.min(y0, y1).toFixed(1)}" width="${Math.max(1, bw - 1).toFixed(1)}" height="${Math.abs(y0 - y1).toFixed(1)}" fill="${fillOf(k, i)}"><title>${esc(s.name)}: ${esc(cats[i])} = ${v}</title></rect>`;
      if (note(k, i)) body += stack ? tag(x + bw / 2, (y0 + y1) / 2 + 4, note(k, i), inkOn(fillOf(k, i))) : tag(x + bw / 2, v < 0 ? Math.max(y0, y1) + 11 : Math.min(y0, y1) - 4, note(k, i));
    }));
  } else if (def.type === 'scatter') {
    const xv = scatterX!;
    // Mixed numerical/invalid X values must not silently replace the whole X
    // axis with ordinal positions, or plot an empty cell at X=0.
    const finiteX=xv.filter((x,i)=>Number.isFinite(x)&&paired.some(s=>!s.missing[i]));
    if(!finiteX.length)return head+title+'<text x="50%" y="50%" text-anchor="middle" fill="#718096">Brak par danych liczbowych</text></svg>';
    const xmin = finiteX.reduce((a,b) => Math.min(a,b), Infinity), xmax = finiteX.reduce((a,b) => Math.max(a,b), -Infinity);
    // Scale before subtracting: opposite large finite values may have an infinite difference.
    const rawSpan=xmax-xmin, useRaw=Number.isFinite(rawSpan);
    const magnitude = Math.max(Math.abs(xmin), Math.abs(xmax)) || 1;
    const lo = xmin / magnitude, hi = xmax / magnitude, span = useRaw?rawSpan:hi-lo;
    const at = (fraction: number) => left + 10 + fraction * (pw - 20);
    // Subtract before scaling for tightly spaced nonzero coordinates.
    const px = (v: number) => at(span ? (useRaw?v-xmin:v/magnitude-lo)/span : 0.5);
    for (let t = 0; t <= (span ? 4 : 0); t++) {
      const fraction = span ? t / 4 : 0.5;
      const v = span ? (useRaw?xmin+rawSpan*fraction:(lo * (1-fraction) + hi * fraction) * magnitude) : xmin;
      const x = at(fraction);
      body += `<line x1="${x}" x2="${x}" y1="${top}" y2="${top + ph}" stroke="#f0f4f8"/><text x="${x}" y="${top + ph + 14}" text-anchor="middle" font-size="10" fill="#4a5568">${fmt(v)}</text>`;
    }
    series.forEach((s, k) => s.vals.forEach((v, i) => { if(!Number.isFinite(xv[i])||s.missing[i])return; body += `<circle cx="${px(xv[i]).toFixed(1)}" cy="${y(v).toFixed(1)}" r="4" fill="${tone(k)}" fill-opacity=".85"><title>${esc(s.name)}: ${xv[i]} ; ${v}</title></circle>`; }));
  } else {
    series.forEach((s, k) => {
      const px=(i:number)=>(left + band * (i + 0.5)).toFixed(1);
      const point=(i:number)=>px(i)+','+y(stack?stack[k][i][1]:s.vals[i]).toFixed(1);
      // A missing measurement breaks the line/area instead of inventing a zero.
      // Keep genuine zeroes as valid points; isolated points remain visible.
      let segment:number[]=[];
      const flush=()=>{
        if(!segment.length)return;
        const pts=segment.map(point);
        if(def.type==='area'&&segment.length>1){
          const floor=stack?[...segment].reverse().map(i=>px(i)+','+y(stack[k][i][0]).toFixed(1)).join(' '):`${px(segment[segment.length-1])},${y(0).toFixed(1)} ${px(segment[0])},${y(0).toFixed(1)}`;
          body += `<polygon points="${pts.join(' ')} ${floor}" fill="${tone(k)}" fill-opacity="${paint?.colors?'1':'.4'}"/>`;
        }
        if(segment.length>1)body += `<polyline points="${pts.join(' ')}" fill="none" stroke="${tone(k)}" stroke-width="2.2" stroke-linejoin="round"/>`;
        if(def.type!=='area'||segment.length===1)for(const i of segment){
          body += `<circle cx="${px(i)}" cy="${y(stack?stack[k][i][1]:s.vals[i]).toFixed(1)}" r="3" fill="${tone(k)}"><title>${esc(s.name)}: ${esc(cats[i])} = ${s.vals[i]}</title></circle>`;
        }
        for(const i of segment)if(note(k,i))body+=tag(Number(px(i)),y(stack?stack[k][i][1]:s.vals[i])-7,note(k,i));
        segment=[];
      };
      s.vals.forEach((_,i)=>{if(s.missing[i]&&!stack)flush();else segment.push(i);});flush();
    });
  }
  if (series.length > 1) body+=seriesLegend(series,left,w,h-12,tone);
  return head + title + body + '</svg>';
}
