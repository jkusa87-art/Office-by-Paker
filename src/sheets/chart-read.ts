// Dane wykresu z części chart.xml (PowerPoint i Word).
import type { ChartType, SeriesKind } from './chart';
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart', A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
export interface ChartContent { type: ChartType; title: string; hole?: boolean; cats: string[]; series: { name: string; vals: number[]; missing?: boolean[]; kind?: SeriesKind; sec?: boolean }[] }

/** Wykres PowerPointa (c:chart) -> dane wykresu. */
export function parseChartXml(doc: Document): ChartContent | null {
   const plot = doc.getElementsByTagNameNS(C, 'plotArea')[0]; if (!plot) return null;
  const chartKinds=Array.from(plot.children).filter(c=>c.namespaceURI===C&&/Chart$/.test(c.localName));
  const supported=chartKinds.filter(c=>/^(bar|line|pie|doughnut|area|scatter)Chart$/.test(c.localName));
  const comboKind=(e:Element):SeriesKind|null=>{
    const v=(n:string)=>Array.from(e.children).find(c=>c.localName===n)?.getAttribute('val')??'';
    if(!['','clustered','standard'].includes(v('grouping')))return null;
    return e.localName==='barChart'?(v('barDir')==='bar'?null:'column'):e.localName==='lineChart'?'line':e.localName==='areaChart'?'area':null;
  };
  if(chartKinds.length>1&&!chartKinds.every(comboKind))throw new Error('Nieobsługiwany wykres kombinowany PPTX.');
  const combo=chartKinds.length>1;
  const rightAxes=new Set(Array.from(plot.getElementsByTagNameNS(C,'valAx')).filter(x=>Array.from(x.children).some(c=>(c.localName==='axPos'&&c.getAttribute('val')==='r')||(c.localName==='crosses'&&c.getAttribute('val')==='max'))).map(x=>Array.from(x.children).find(c=>c.localName==='axId')?.getAttribute('val')));
  const kind=supported[0];
  if (!kind) return null;
  const nm = kind.localName.replace(/Chart$/, '');
  const type: ChartType = combo ? 'combo' : nm === 'bar' ? (Array.from(kind.children).find((e) => e.localName === 'barDir')?.getAttribute('val') === 'bar' ? 'bar' : 'column') : nm === 'doughnut' ? 'pie' : (nm as 'line' | 'pie' | 'area' | 'scatter');
  const pts = (el: Element | undefined): string[] => {
    if (!el) return [];
    const out: string[] = [];
    const nodes = el.getElementsByTagNameNS(C, 'pt');
    if (nodes.length > 100000) throw new Error('Zbyt duży wykres w pliku PPTX.');
    for (const pt of Array.from(nodes)) {
      const raw = pt.getAttribute('idx') ?? '';
      const i = Number(raw);
      if (!/^\d+$/.test(raw) || !Number.isSafeInteger(i) || i >= 100000 || Object.prototype.hasOwnProperty.call(out,i))
        throw new Error('Niepoprawny lub zbyt duży indeks danych wykresu PPTX.');
      out[i] = pt.getElementsByTagNameNS(C, 'v')[0]?.textContent ?? '';
    }
    const count=el.getElementsByTagNameNS(C,'ptCount')[0]?.getAttribute('val');
    if(count!==undefined&&count!==null){
      const size=Number(count);
      if(!/^\d+$/.test(count)||!Number.isSafeInteger(size)||size>100000)
        throw new Error('Zbyt duży wykres w pliku PPTX.');
      out.length=Math.max(out.length,size);
    }
    return Array.from(out, (v) => v ?? '');
  };
  const first = (el: Element, n: string) => Array.from(el.children).find((e) => e.localName === n);
  const sers = chartKinds.flatMap(k => Array.from(k.children).filter((e) => e.localName === 'ser'));
  if (!sers.length) return null;
  if (sers.length > 256) throw new Error('Zbyt wiele serii wykresu PPTX.');
  const category = first(sers[0], nm === 'scatter' ? 'xVal' : 'cat');
  const multi = category?.getElementsByTagNameNS(C,'multiLvlStrCache')[0];
  let cats: string[];
  if (multi) {
    const levels = Array.from(multi.children).filter(el => el.namespaceURI === C && el.localName === 'lvl');
    if (levels.length > 32) throw new Error('Zbyt wiele poziomów kategorii wykresu PPTX.');
    const parsed:string[][] = [];
    let max = 0;
    for (const level of levels) {
      const labels = pts(level);
      max = Math.max(max, labels.length);
      if (max * levels.length > 100000) throw new Error('Zbyt duży wykres w pliku PPTX.');
      parsed.push(labels);
    }
    // The OOXML cache starts with the innermost category level. An outer
    // label is often emitted only at the beginning of its category group.
    const previous = parsed.map(()=>'');
    cats = Array.from({length:max},(_,i) => parsed.map((labels,level) => {
      const label = labels[i] || (level > 0 ? previous[level] : '');
      previous[level] = label;
      return label;
    }).reverse().filter(Boolean).join(' / '));
  } else cats = pts(category);
  let maxPoints = cats.length;
  const series = sers.map((sr, i) => {
    if (nm === 'scatter' && i > 0) {
      // The presentation model shares the X coordinates across all series.
      // Refuse series with independent X coordinates instead of silently shifting points.
      const xs = pts(first(sr,'xVal'));
      const same = (v:string,w:string) => v === w ||
        (!!v.trim() && !!w.trim() && Number.isFinite(Number(v)) && Number(v) === Number(w));
      if(xs.length !== cats.length || xs.some((x,j)=>!same(x,cats[j])))
        throw new Error('Nieobsługiwane różne współrzędne X serii wykresu PPTX.');
    }
    const name = first(sr, 'tx')?.getElementsByTagNameNS(C, 'v')[0]?.textContent ?? `Seria ${i + 1}`;
    const values = pts(first(sr, nm === 'scatter' ? 'yVal' : 'val'));
    maxPoints = Math.max(maxPoints, values.length);
    if (maxPoints * sers.length > 100000) throw new Error('Zbyt duży wykres w pliku PPTX.');
    const vals = values.map(v => {
      const n = Number(v);
      if (!Number.isFinite(n)) throw new Error('Niepoprawna wartość liczbowa wykresu PPTX.');
      return n;
    });
    const missing=values.map(v=>!v.trim());
    const own=sr.parentElement!,sec=combo&&Array.from(own.children).some(c=>c.localName==='axId'&&rightAxes.has(c.getAttribute('val')));
    return { name, vals, missing, ...(combo?{kind:comboKind(own)!}:{}), ...(sec?{sec}:{}) };
  });
  const n = Math.max(cats.length, ...series.map((x) => x.vals.length));
  for (let i = 0; i < n; i++) if (cats[i] === undefined) cats[i] = String(i + 1);
  for(const s of series)while(s.vals.length<n){s.vals.push(0);s.missing.push(true);}
  const normalized=series.map(({name,vals,missing,...look})=>({name,vals,...(missing.some(Boolean)?{missing}:{}),...look}));
  const titleEl = Array.from(doc.getElementsByTagNameNS(C, 'chart')[0]?.children ?? []).find((e) => e.localName === 'title');
  const tx = titleEl && first(titleEl,'tx');
  const rich = tx && first(tx,'rich');
  const ref = tx && first(tx,'strRef');
  // A linked title contains a formula as well as a cached display value.
  // Read only display text; preserve multiple paragraphs in rich titles.
  const title = rich
    ? Array.from(rich.getElementsByTagNameNS(A,'p')).map(para=>Array.from(para.getElementsByTagNameNS(A,'t')).map(t=>t.textContent ?? '').join('')).join('\n').trim()
    : ref ? (pts(first(ref,'strCache'))[0] ?? '').trim() : '';
  return { type, title, ...(nm === 'doughnut' ? { hole: true } : {}), cats, series:normalized };
}
