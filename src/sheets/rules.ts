// Formatowanie warunkowe i sprawdzanie poprawności danych (model, ocena, zapis/odczyt XLSX).
import type { Sheet } from './model';
import { addr, parseAddr, parseInput, MAX_ROWS, MAX_COLS, calendarInput } from './model';
import { shiftFormula } from './formula';
import { esc, colorToHex } from '../io/util';

export type CondOp = 'gt' | 'lt' | 'ge' | 'le' | 'eq' | 'ne' | 'between' | 'contains' | 'empty' | 'notempty';
export interface Rect { r1: number; c1: number; r2: number; c2: number }
export interface CondRule extends Rect { op: CondOp; v1?: string; v2?: string; color?: string; bg?: string; b?: boolean; p?: number }
/** Skala kolorów: 2 lub 3 kolory (od najmniejszej do największej wartości w zakresie). */
export interface ColorScale extends Rect { colors: string[]; p?: number }
/** Minigraf: komórka docelowa (r1,c1=r2,c2) pokazuje dane z zakresu src. */
export interface Sparkline extends Rect { src: Rect; type: 'line' | 'column'; color: string }
/** Use the same source limit as the sparkline dialog, including on imported data. */
export function sparkValues(src: Rect, read: (r: number, c: number) => unknown): (number | null)[] {
  const {r1,r2,c1,c2} = src;
  if (![r1,r2,c1,c2].every(Number.isInteger) || r1<0 || c1<0 || r2<r1 || c2<c1 ||
      r2>=MAX_ROWS || c2>=MAX_COLS || (r2-r1+1)*(c2-c1+1)>100000) return [];
  const vals: (number | null)[] = [];
  for (let r=r1; r<=r2; r++) for (let c=c1; c<=c2; c++) {
    const v=read(r,c); vals.push(typeof v==='number' && Number.isFinite(v) ? v : null);
  }
  return vals;
}
export function sparkSvg(vals: (number | null)[], type: 'line' | 'column', color: string): string {
  const finite = (x:number|null): x is number => typeof x==='number' && Number.isFinite(x);
  const nums=vals.filter(finite); if(!nums.length)return '';
  color = '#' + (colorToHex(color) ?? '2B6CB0');
  const hi = nums.reduce((a,b) => Math.max(a,b), type === 'column' ? 0 : -Infinity);
  const mn = nums.reduce((a,b) => Math.min(a,b), type === 'column' ? 0 : Infinity);
  const W=100,H=24,n=vals.length;
  const y=(v:number)=>(H-2-valueFraction(v,mn,hi)*(H-4)).toFixed(1);
  let body = '';
  if (type === 'column') {
    const bw = W / n; const y0 = y(0);
    vals.forEach((v, i) => { if (!finite(v)) return; const yy = y(v); const top = Math.min(+yy, +y0), h = Math.max(1, Math.abs(+yy - +y0)); body += `<rect x="${(i * bw + bw * 0.15).toFixed(6)}" y="${top}" width="${(bw * 0.7).toFixed(6)}" height="${h}" fill="${color}"/>`; });
  } else {
    // Empty samples are gaps, not interpolated measurements. Isolated
    // samples (including those separated by gaps) still get a visible dot.
    let points:string[]=[];
    const segments:string[]=[];
    const flush=()=>{
      if(points.length===1){
        const [x,yy]=points[0].split(',');
        segments.push(`<circle cx="${x}" cy="${yy}" r="2" fill="${color}"/>`);
      }else if(points.length>1){
        segments.push(`<polyline points="${points.join(' ')}" fill="none" stroke="${color}" stroke-width="1.5" vector-effect="non-scaling-stroke"/>`);
      }
      points=[];
    };
    vals.forEach((v,i)=>{
      if(!finite(v)){flush();return;}
      points.push(`${(n===1?W/2:(i/(n-1))*(W-4)+2).toFixed(1)},${y(v)}`);
    });
    flush();
    body=segments.join('');
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${W} ${H}" preserveAspectRatio="none">${body}</svg>`;
}

export type ValidationKind = 'list' | 'whole' | 'decimal' | 'textLength' | 'date' | 'time';
export interface Validation extends Rect { kind: ValidationKind; items?: string[]; min?: number; max?: number; minExclusive?: boolean; maxExclusive?: boolean; exclude?: 'equal' | 'between'; src?: string; a?: Record<string, string> }
export const validationBoundKind = (kind: string): kind is Exclude<ValidationKind,'list'> =>
  ['whole','decimal','textLength','date','time'].includes(kind);

/** Parse a bound without JavaScript's hexadecimal/empty-to-zero coercions. */
export function parseValidationBound(kind: ValidationKind, text: string): number | undefined | null {
  const t = text.trim();
  if (!t) return undefined;
  let n = num(t);
  if (n === null && (kind === 'date' || kind === 'time')) {
    const cell = calendarInput(t), fmt = cell?.s?.fmt ?? '';
    if (typeof cell?.v === 'number' && (kind==='date' ? /[dy]/i.test(fmt) : /^[h]/i.test(fmt))) n=cell.v;
  }
  if (n===null) return null;
  if (kind==='textLength' && (!Number.isSafeInteger(n)||n<0)) return null;
  if (kind==='date' && (n<0||n>=2958466)) return null;
  if (kind==='time' && (n<0||n>=1)) return null;
  return n;
}
/** Form edits preserve strict boundaries and do not invent absent operands. */
export function validationBounds(kind: Exclude<ValidationKind,'list'>,first:string,second:string,
  exclude:Validation['exclude'],minExclusive=false,maxExclusive=false): Omit<Validation,'r1'|'c1'|'r2'|'c2'> | null {
  const min=parseValidationBound(kind,first),max=exclude==='equal'?undefined:parseValidationBound(kind,second);
  if(min===null||max===null||(min!==undefined&&max!==undefined&&min>max))return null;
  if(exclude){
    if(min===undefined||(exclude==='between'&&max===undefined))return null;
    return {kind,min,max,exclude};
  }
  if(min!==undefined&&max!==undefined&&min===max&&(minExclusive||maxExclusive))return null;
  return {kind,min,max,...(min!==undefined&&minExclusive?{minExclusive:true}:{}),...(max!==undefined&&maxExclusive?{maxExclusive:true}:{})};
}


// A recovered workbook may contain unexpected CSS. Never insert an
// untrusted conditional color directly into the dialog's HTML or cell style.
export function conditionalColor(input:unknown):string|undefined {
  const rgb=typeof input==='string'?colorToHex(input):null;
  return rgb?'#'+rgb.toLowerCase():undefined;
}

export const OP_LABEL: Record<CondOp, string> = {
  gt: 'większe niż', lt: 'mniejsze niż', ge: 'większe lub równe', le: 'mniejsze lub równe', eq: 'równe', ne: 'różne od',
  between: 'pomiędzy', contains: 'zawiera tekst', empty: 'puste', notempty: 'niepuste',
};
export const inRect = (g: Rect, r: number, c: number) => r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2;

const num = (s: string | undefined) => {
  const t = s?.trim() ?? '';
  if (!/^[+-]?(?:\d+(?:[.,]\d*)?|[.,]\d+)(?:e[+-]?\d+)?$/i.test(t)) return null;
  const n = Number(t.replace(',', '.'));
  return Number.isFinite(n) ? n : null;
};

export function condMatch(rule: CondRule, v: unknown): boolean {
  const empty = v === null || v === undefined || v === '';
  // Match the LEN(TRIM(...)) condition written to XLSX and ODS:
  // TRIM removes ordinary spaces, not tabs or nonbreaking spaces.
  const blank = empty || (typeof v === 'string' && /^ *$/.test(v));
  if (rule.op === 'empty') return blank;
  if (rule.op === 'notempty') return !blank;
  if (rule.op === 'contains') return !empty && String(v).toLowerCase().includes((rule.v1 ?? '').toLowerCase());
  if (empty) return false;
  const a = typeof v === 'number' ? v : num(String(v)); const b = num(rule.v1), b2 = num(rule.v2);
  if (rule.op === 'between') return a !== null && b !== null && b2 !== null && a >= Math.min(b, b2) && a <= Math.max(b, b2);
  if (a !== null && b !== null) {
    switch (rule.op) { case 'gt': return a > b; case 'lt': return a < b; case 'ge': return a >= b; case 'le': return a <= b; case 'eq': return a === b; case 'ne': return a !== b; }
  }
  const sa = String(v).toLowerCase(), sb = (rule.v1 ?? '').toLowerCase();
  switch (rule.op) { case 'eq': return sa === sb; case 'ne': return sa !== sb; case 'gt': return sa > sb; case 'lt': return sa < sb; case 'ge': return sa >= sb; case 'le': return sa <= sb; }
  return false;
}

/** Pierwsza pasująca reguła dla komórki (o wartości v). */
export function condFor(sh: Sheet, r: number, c: number, v: unknown): CondRule | undefined {
  return sh.cf?.find((g) => inRect(g, r, c) && condMatch(g, v));
}

const hex = (h: string) => [1, 3, 5].map((i) => parseInt(h.slice(i, i + 2), 16));
function valueFraction(v:number,lo:number,hi:number):number{
  if(!Number.isFinite(v)||!Number.isFinite(lo)||!Number.isFinite(hi)||hi<=lo)return 0;
  if(v<=lo)return 0;if(v>=hi)return 1;
  const span=hi-lo;
  if(Number.isFinite(span))return (v-lo)/span;
  const magnitude=Math.max(Math.abs(lo),Math.abs(hi));
  return (v/magnitude-lo/magnitude)/(hi/magnitude-lo/magnitude);
}
/** Bounds for the existing percentile-50 three-color XLSX/ODS rule.
 * Do not substitute the arithmetic range midpoint for the actual median. */
export function scaleBounds(values:readonly number[],three:boolean):[number,number,number?]{
  const nums=values.filter(Number.isFinite);
  let min=Infinity,max=-Infinity;
  for(const v of nums){min=Math.min(min,v);max=Math.max(max,v);}
  if(!three||!nums.length)return [min,max];
  nums.sort((a,b)=>a-b);
  const mid=nums.length>>1;
  const a=nums[mid-1],b=nums[mid];
  const median=nums.length%2?b:Number.isFinite(a+b)?(a+b)/2:a/2+b/2;
  return [min,max,median];
}
/** Read occupied cells (including array results) only, rather than evaluating
 * every blank in an imported full-column/worksheet conditional range. */
export function sparseScaleBounds(sh:Sheet,g:ColorScale,read:(r:number,c:number)=>unknown,spill?:Iterable<string>):[number,number,number?] {
  const values:number[]=[];
  const visit=(r:number,c:number)=>{
    const n=read(r,c);if(typeof n==='number'&&Number.isFinite(n))values.push(n);
  };
  if([g.r1,g.r2,g.c1,g.c2].every(Number.isSafeInteger)&&g.r1>=0&&g.c1>=0&&g.r2<1048576&&g.c2<16384&&
     g.r2>=g.r1&&g.c2>=g.c1&&(g.r2-g.r1+1)*(g.c2-g.c1+1)<=1024){
    for(let r=g.r1;r<=g.r2;r++)for(let c=g.c1;c<=g.c2;c++)visit(r,c);
    return scaleBounds(values,g.colors.length===3);
  }
  for(const k of new Set([...Object.keys(sh.cells),...(spill??[])])){
    const [r,c]=k.split(',').map(Number);
    if(!Number.isSafeInteger(r)||!Number.isSafeInteger(c)||k!==r+','+c||r<0||c<0||r>=1048576||c>=16384||!inRect(g,r,c))continue;
    visit(r,c);
  }
  return scaleBounds(values,g.colors.length===3);
}
/** Kolor skali dla wartości v z zakresu [lo, hi]. */
export function scaleColor(colors: string[], v: number, lo: number, hi: number, midpoint?:number): string {
  const valid = colors.map(colorToHex).filter((color): color is string => color !== null).map(color => '#' + color.toLowerCase());
  if (!valid.length) return '#2b6cb0';
  if (valid.length === 1) return valid[0];
  colors = valid;
  const t=valueFraction(v,lo,hi);
  const middle=typeof midpoint==='number'&&Number.isFinite(midpoint)&&hi>lo&&midpoint>=lo&&midpoint<=hi?midpoint:undefined;
  const seg = colors.length === 3 ? (middle!==undefined
    ? (v<middle?[colors[0],colors[1],valueFraction(v,lo,middle)]:[colors[1],colors[2],valueFraction(v,middle,hi)])
    : (t < 0.5 ? [colors[0], colors[1], t * 2] : [colors[1], colors[2], (t - 0.5) * 2]))
    : [colors[0], colors[colors.length - 1], t];
  const a = hex(seg[0] as string), b = hex(seg[1] as string), k = seg[2] as number;
  return '#' + a.map((x, i) => Math.round(x + (b[i] - x) * k).toString(16).padStart(2, '0')).join('');
}
export const validationAt = (sh: Sheet, r: number, c: number) => sh.dv?.find((g) => inRect(g, r, c));

/** Replace or clear validation only inside the selected rectangle. Preserve the
 * order and properties of all remaining pieces, including partially overlapping rules. */
export function replaceValidation(rules: readonly Validation[], target: Rect, rule?: Validation): Validation[] {
  const rest = rules.flatMap(g => {
    const r1=Math.max(g.r1,target.r1), r2=Math.min(g.r2,target.r2);
    const c1=Math.max(g.c1,target.c1), c2=Math.min(g.c2,target.c2);
    if(r1>r2||c1>c2)return [g];
    const pieces:Validation[]=[];
    if(g.r1<r1)pieces.push({...g,r2:r1-1});
    if(g.r2>r2)pieces.push({...g,r1:r2+1});
    if(g.c1<c1)pieces.push({...g,r1,r2,c2:c1-1});
    if(g.c2>c2)pieces.push({...g,r1,r2,c1:c2+1});
    return pieces;
  });
  return rule ? [...rest,{...rule,...target}] : rest;
}

/** Zwraca komunikat błędu, jeśli wpis narusza regułę; null, gdy poprawny. */
export function validateInput(g: Validation, text: string, allowFormula = true): string | null {
  const t = text.trim();
  if (text === '' || (allowFormula && text.startsWith('=') && text.length > 1)) return null;
  // List items are exact cell strings, including their leading/trailing
  // spaces. Match case-insensitively without trimming either side.
  // Pozycja „23%” pasuje też do liczby 0,23, którą daje jej wpisanie.
  if (g.kind === 'list') return (g.items ?? []).some((x) => x.toLowerCase() === text.toLowerCase() || (/^-?\d+(\.\d+)?$/.test(text) && parseInput(x)?.v === Number(text))) ? null : `Dozwolone wartości: ${(g.items ?? []).join(', ')}`;
  if (t === '' && g.kind !== 'textLength') return null;
  const n = g.kind==='textLength' ? Array.from(text).length : parseValidationBound(g.kind,t);
  if (n === null || n === undefined) return g.kind==='date'?'Wpisz poprawną datę.':g.kind==='time'?'Wpisz poprawną godzinę.':'Wpisz liczbę.';
  if (g.kind === 'whole' && !Number.isInteger(n)) return 'Wpisz liczbę całkowitą.';
  if(g.exclude==='equal')return g.min===undefined||n===g.min?'Wpisana wartość jest niedozwolona.':null;
  if(g.exclude==='between')return g.min===undefined||g.max===undefined||(n>=g.min&&n<=g.max)?'Wpisana wartość należy do niedozwolonego zakresu.':null;
  if (g.min != null && g.minExclusive && n <= g.min) return `Wartość musi być większa niż ${g.min}.`;
  if (g.max != null && g.maxExclusive && n >= g.max) return `Wartość musi być mniejsza niż ${g.max}.`;
  if (g.min != null && n < g.min) return `Wartość nie może być mniejsza niż ${g.min}.`;
  if (g.max != null && n > g.max) return `Wartość nie może być większa niż ${g.max}.`;
  return null;
}

// Excel/Calc store dates and times as serial numbers, not text that merely
// resembles a date. Apply this distinction after formulas have evaluated.
export function validateCellValue(g:Validation,value:unknown):string|null {
  if(value===null||value===undefined||value==='')return null;
  if((g.kind==='date'||g.kind==='time')&&typeof value!=='number')return g.kind==='date'?'Wpisz poprawną datę.':'Wpisz poprawną godzinę.';
  return validateInput(g,String(value),false);
}

/** Przesuwa prostokąt przy wstawianiu (delta>0) / usuwaniu (delta<0) wierszy lub kolumn; null = zniknął. */
export function shiftRect(g: Rect, axis: 'row' | 'col', index: number, delta: number): Rect | null {
  const lo = axis === 'row' ? g.r1 : g.c1, hi = axis === 'row' ? g.r2 : g.c2;
  let nlo = lo, nhi = hi;
  if (delta > 0) { if (lo >= index) nlo += delta; if (hi >= index) nhi += delta; }
  else { const n = -delta; const f = (i: number, end: boolean) => (i < index ? i : i >= index + n ? i - n : end ? index - 1 : index); nlo = f(lo, false); nhi = f(hi, true); if (nhi < nlo) return null; }
  return axis === 'row' ? { ...g, r1: nlo, r2: nhi } : { ...g, c1: nlo, c2: nhi };
}

// ---------- XLSX
const sq = (g: Rect) => (g.r1 === g.r2 && g.c1 === g.c2 ? addr(g.r1, g.c1) : `${addr(g.r1, g.c1)}:${addr(g.r2, g.c2)}`);
const lit = (s: string | undefined) => (num(s) !== null ? String(num(s)) : `"${(s ?? '').replace(/"/g, '""')}"`);
const orderedBounds = (g: CondRule): [string|undefined,string|undefined] => {
  const a=num(g.v1), b=num(g.v2);
  return a!==null && b!==null && a>b ? [g.v2,g.v1] : [g.v1,g.v2];
};
// SEARCH interprets wildcard characters; the editor's contains rule is literal.
const containsLiteral = (s:string) => '"' + s.replace(/[~*?]/g,'~$&').replace(/"/g,'""') + '"';
const ARGB = (h?: string): string | undefined => {
  const rgb = typeof h === 'string' ? colorToHex(h) : null;
  return rgb ? 'FF' + rgb : undefined;
};
const OPS: Record<string, string> = { gt: 'greaterThan', lt: 'lessThan', ge: 'greaterThanOrEqual', le: 'lessThanOrEqual', eq: 'equal', ne: 'notEqual', between: 'between' };

/** Zwraca {dxfs, perSheet}: dxfs idą do styles.xml, perSheet to XML wstawiany po mergeCells. */
export function writeRules(sheets: Sheet[], extras?: (sh: Sheet, dxf: (xml: string) => number) => { p: number; xml: string }[], dvTail?: (sh: Sheet) => string[]): { dxfs: string; sheetXml: string[] } {
  const dxfs: string[] = [];
  const sheetXml = sheets.map((sh) => {
    let x = '';
    const prio = '@P@', all: { p: number; xml: string }[] = [];
    (sh.cf ?? []).forEach((g, order) => {
      const id = dxfs.length;
      const fg = ARGB(g.color), bg = ARGB(g.bg);
      dxfs.push(`<dxf>${fg || g.b ? `<font>${g.b ? '<b/>' : ''}${fg ? `<color rgb="${fg}"/>` : ''}</font>` : ''}${bg ? `<fill><patternFill patternType="solid"><fgColor rgb="${bg}"/><bgColor rgb="${bg}"/></patternFill></fill>` : ''}</dxf>`);
      const tl = addr(g.r1, g.c1);
      let rule: string;
      if (g.op === 'between') {
        const [lo,hi]=orderedBounds(g);
        rule = `<cfRule type="cellIs" dxfId="${id}" priority="${prio}" operator="between"><formula>${esc(lit(lo))}</formula><formula>${esc(lit(hi))}</formula></cfRule>`;
      }
      else if (g.op === 'contains') rule = `<cfRule type="containsText" dxfId="${id}" priority="${prio}" operator="containsText" text="${esc(g.v1 ?? '')}"><formula>NOT(ISERROR(SEARCH(${esc(containsLiteral(g.v1 ?? ''))},${tl})))</formula></cfRule>`;
      else if (g.op === 'empty') rule = `<cfRule type="containsBlanks" dxfId="${id}" priority="${prio}"><formula>LEN(TRIM(${tl}))=0</formula></cfRule>`;
      else if (g.op === 'notempty') rule = `<cfRule type="notContainsBlanks" dxfId="${id}" priority="${prio}"><formula>LEN(TRIM(${tl}))&gt;0</formula></cfRule>`;
      else rule = `<cfRule type="cellIs" dxfId="${id}" priority="${prio}" operator="${OPS[g.op]}"><formula>${esc(lit(g.v1))}</formula></cfRule>`;
      all.push({ p: g.p ?? order + 1, xml: `<conditionalFormatting sqref="${sq(g)}">${rule}</conditionalFormatting>` });
    });
    (sh.scales ?? []).forEach((g, order) => {
      const valid = g.colors.map(ARGB).filter((c): c is string => !!c);
      // Match the displayed fallback/interpolation when imported palette entries are invalid.
      const colors = valid.length === 3 ? valid : [valid[0] ?? 'FF2B6CB0', valid[valid.length - 1] ?? 'FF2B6CB0'];
      const three = colors.length === 3;
      const cfvo = three ? '<cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/>' : '<cfvo type="min"/><cfvo type="max"/>';
      all.push({ p: g.p ?? 1e6 + order, xml: `<conditionalFormatting sqref="${sq(g)}"><cfRule type="colorScale" priority="${prio}"><colorScale>${cfvo}${colors.map((c) => `<color rgb="${c}"/>`).join('')}</colorScale></cfRule></conditionalFormatting>` });
    });
    if (extras) all.push(...extras(sh, (d) => dxfs.push(d) - 1));
    all.sort((a, b) => a.p - b.p);
    all.forEach((g, i) => { x += g.xml.replace(prio, String(i + 1)); });
    const tail = dvTail?.(sh) ?? [];
    if (sh.dv?.length || tail.length) {
      x += `<dataValidations count="${(sh.dv?.length ?? 0) + tail.length}">` + (sh.dv ?? []).map((g) => {
        const base = `${g.a ? Object.entries(g.a).map(([k, v]) => `${k}="${esc(v).replace(/\n/g, '&#10;')}"`).join(' ') : 'allowBlank="1" showErrorMessage="1"'} sqref="${sq(g)}"`;
        if (g.src !== undefined) return `<dataValidation type="list" ${base}><formula1>${esc(g.src)}</formula1></dataValidation>`;
        if (g.kind === 'list') return `<dataValidation type="list" ${base}><formula1>${esc('"' + (g.items ?? []).join(',').replace(/"/g, '""') + '"')}</formula1></dataValidation>`;
        const both = g.min != null && g.max != null;
        if(g.exclude && g.min!=null && (g.exclude==='equal'||g.max!=null)){
          const op=g.exclude==='equal'?'notEqual':'notBetween';
          return `<dataValidation type="${g.kind}" operator="${op}" ${base}><formula1>${g.min}</formula1>${g.exclude==='between'?`<formula2>${g.max}</formula2>`:''}</dataValidation>`;
        }
        if ((g.min == null && g.max == null) || (both && (g.minExclusive || g.maxExclusive))) {
          // A boundless numeric rule is not an implicit <= 0 rule. A custom
          // formula can also represent mixed strict/inclusive bounds.
          const cell = addr(g.r1,g.c1);
          const operand=g.kind==='textLength'?`LEN(${cell})`:cell;
          const parts = [g.kind==='textLength'?`${operand}>=0`:`ISNUMBER(${cell})`];
          if (g.kind==='whole') parts.push(`${cell}=TRUNC(${cell})`);
          if (g.kind==='date'||g.kind==='time') parts.push(`0<=${cell}`,`${g.kind==='date'?2958466:1}>${cell}`);
          if (g.min != null) parts.push(`${operand}${g.minExclusive?'>':'>='}${g.min}`);
          if (g.max != null) parts.push(`${operand}${g.maxExclusive?'<':'<='}${g.max}`);
          const formula=parts.length===1 ? parts[0] : 'AND('+parts.join(',')+')';
          return `<dataValidation type="custom" ${base}><formula1>${esc(formula)}</formula1></dataValidation>`;
        }
        const op = both ? 'between' : g.min != null ? (g.minExclusive?'greaterThan':'greaterThanOrEqual') : (g.maxExclusive?'lessThan':'lessThanOrEqual');
        return `<dataValidation type="${g.kind}" operator="${op}" ${base}><formula1>${g.min ?? g.max}</formula1>${both ? `<formula2>${g.max}</formula2>` : ''}</dataValidation>`;
      }).join('') + tail.join('') + '</dataValidations>';
    }
    return x;
  });
  return { dxfs: dxfs.length ? `<dxfs count="${dxfs.length}">${dxfs.join('')}</dxfs>` : '', sheetXml };
}

const kidsOf = (el: Element | null | undefined, n: string): Element[] => el ? Array.from(el.getElementsByTagNameNS(el.namespaceURI, n)) : [];
export const rectsOf = (sqref: string): Rect[] => sqref.trim().split(/\s+/).flatMap(ref => {
  const parts = ref.split(':');
  if (parts.length > 2) return [];
  const [a,b] = parts; const p = parseAddr(a), q = parseAddr(b ?? a);
  return p && q ? [{r1:Math.min(p.r,q.r),c1:Math.min(p.c,q.c),r2:Math.max(p.r,q.r),c2:Math.max(p.c,q.c)}] : [];
});
const unlit = (f: string | null | undefined) => { const s = (f ?? '').trim(); const m = /^"(.*)"$/.exec(s); return m ? m[1].replace(/""/g, '"') : s; };
const colorOf = (e: Element | null): string | undefined => { const v = e?.getAttribute('rgb'); return v && /^[0-9a-f]{6,8}$/i.test(v) ? '#' + v.slice(-6).toLowerCase() : undefined; };

export function readRules(sheetDoc: Document, stylesDoc: Document | null, sh: Sheet, take?: { cond: (rule: Element, ranges: Rect[], dxf: Element | undefined) => boolean; valid: (el: Element, ranges: Rect[]) => void }) {
  const dxf = stylesDoc ? kidsOf(stylesDoc.documentElement, 'dxf') : [];
  const style = (i: number) => {
    const d = dxf[i]; if (!d) return {};
    const font = kidsOf(d, 'font')[0]; const fill = kidsOf(d, 'fill')[0];
    const pf = kidsOf(fill, 'patternFill')[0];
    const bold = kidsOf(font, 'b')[0];
    const fg = colorOf(kidsOf(pf, 'fgColor')[0] ?? null);
    const bg = colorOf(kidsOf(pf, 'bgColor')[0] ?? null);
    return { b: !!bold && !/^(?:0|false|off)$/i.test(bold.getAttribute('val') ?? ''), color: colorOf(kidsOf(font, 'color')[0] ?? null), bg: pf?.getAttribute('patternType') === 'solid' ? fg ?? bg : bg ?? fg };
  };
  const back: Record<string, CondOp> = { greaterThan: 'gt', lessThan: 'lt', greaterThanOrEqual: 'ge', lessThanOrEqual: 'le', equal: 'eq', notEqual: 'ne', between: 'between' };
  const conditional: {priority:number;rule:CondRule}[] = [];
  for (const cf of kidsOf(sheetDoc.documentElement, 'conditionalFormatting')) {
    const ranges = rectsOf(cf.getAttribute('sqref') ?? ''); if (!ranges.length) continue;
    const g = ranges[0];
    for (const r of kidsOf(cf, 'cfRule')) {
      if (take?.cond(r, ranges, dxf[parseInt(r.getAttribute('dxfId') ?? '-1', 10)])) continue;
      const type = r.getAttribute('type'); const fs = kidsOf(r, 'formula').map((f) => f.textContent ?? '');
      const st = style(parseInt(r.getAttribute('dxfId') ?? '-1', 10));
      if (type === 'colorScale') {
        const cols = kidsOf(r, 'color').map((c) => colorOf(c)).filter((c): c is string => !!c);
        if (cols.length === 2 || cols.length === 3)
          for (const range of ranges) (sh.scales ??= []).push({ ...range, colors: [...cols], ...(sh.cfx ? { p: Number(r.getAttribute('priority')) || 1 } : {}) });
        continue;
      }
      let rule: CondRule | null = null;
      if (type === 'cellIs' && Object.prototype.hasOwnProperty.call(back, r.getAttribute('operator') ?? '')) rule = { ...g, op: back[r.getAttribute('operator')!], v1: unlit(fs[0]), v2: fs[1] != null ? unlit(fs[1]) : undefined };
      else if (type === 'containsText') rule = { ...g, op: 'contains', v1: r.getAttribute('text') ?? '' };
      else if (type === 'containsBlanks') rule = { ...g, op: 'empty' };
      else if (type === 'notContainsBlanks') rule = { ...g, op: 'notempty' };
      if (rule) {
        const p = Number(r.getAttribute('priority'));
        const priority = Number.isSafeInteger(p) && p > 0 ? p : Number.MAX_SAFE_INTEGER;
        for (const range of ranges) conditional.push({priority,rule:{...rule,...st,...range}});
      }
    }
  }
  conditional.sort((a,b)=>a.priority-b.priority);
  if (conditional.length) (sh.cf ??= []).push(...conditional.map(entry=>sh.cfx?{...entry.rule,p:entry.priority}:entry.rule));
  for (const d of kidsOf(sheetDoc.documentElement, 'dataValidation')) {
    const ranges = rectsOf(d.getAttribute('sqref') ?? ''); if (!ranges.length) continue;
    const before = sh.dv?.length ?? 0;
    for (const g of ranges) {
    const type = d.getAttribute('type'); const f1 = kidsOf(d, 'formula1')[0]?.textContent ?? '', f2 = kidsOf(d, 'formula2')[0]?.textContent ?? '';
    if (type === 'list' && /^".*"$/.test(f1.trim())) (sh.dv ??= []).push({ ...g, kind: 'list', items: unlit(f1).split(',').filter(x=>x!=='') });
    else if (take && type === 'list' && f1.trim()) (sh.dv ??= []).push({ ...g, kind: 'list', items: [], src: g === ranges[0] ? f1.trim() : shiftFormula(f1.trim(), g.r1 - ranges[0].r1, g.c1 - ranges[0].c1) });
    else if (type && validationBoundKind(type)) {
      const op = d.getAttribute('operator') ?? 'between';
      const ops=['between','notBetween','greaterThanOrEqual','greaterThan','equal','notEqual','lessThanOrEqual','lessThan'];
      const a = num(f1), b = num(f2), both=op==='between'||op==='notBetween';
      // A formula reference cannot be represented as a constant bound. Do not
      // turn unsupported, missing or malformed operands into a broad rule.
      if(!ops.includes(op)||a===null||(both&&(b===null||a>b)))continue;
      if(parseValidationBound(type,String(a))===null||(both&&parseValidationBound(type,String(b))===null))continue;
      const min = ['between','notBetween','greaterThanOrEqual','greaterThan','equal','notEqual'].includes(op) ? a : undefined;
      const max = both ? b! : ['lessThanOrEqual','lessThan','equal'].includes(op) ? a : undefined;
      (sh.dv ??= []).push({ ...g, kind: type, min, max,
        ...(op==='notEqual'?{exclude:'equal' as const}:op==='notBetween'?{exclude:'between' as const}:{}),
        ...(op==='greaterThan'?{minExclusive:true}:{}), ...(op==='lessThan'?{maxExclusive:true}:{}) });
    } else if (type==='custom') {
      // Read only the recognizable numeric expressions emitted by our exporter,
      // not arbitrary custom validation formulas.
      const cell=addr(ranges[0].r1,ranges[0].c1);
      const raw=f1.trim().replace(/^=/,'').toUpperCase();
      const whole=cell+'=TRUNC('+cell+')';
      const start='ISNUMBER('+cell+')';
      const parts=raw.startsWith('AND(')&&raw.endsWith(')') ? raw.slice(4,-1).split(',') : [raw];
      const lead=parts.shift();
      let kind:Exclude<ValidationKind,'list'>,operand=cell;
      if(lead==='LEN('+cell+')>=0'){kind='textLength';operand='LEN('+cell+')';}
      else if(lead===start){
        if(parts[0]===whole){parts.shift();kind='whole';}
        else if(parts[0]==='0<='+cell && (parts[1]==='2958466>'+cell || parts[1]==='1>'+cell)){
          kind=parts[1]==='1>'+cell?'time':'date';parts.splice(0,2);
        }else kind='decimal';
      }else continue;
      const rule:Validation={...g,kind};
      let valid=true;
      for(const part of parts){
        if(!part.startsWith(operand)){valid=false;break;}
        const bound=/^(>=|<=|>|<)(.+)$/.exec(part.slice(operand.length));
        const value=bound?num(bound[2]):null;
        if(!bound||value===null||parseValidationBound(kind,String(value))===null){valid=false;break;}
        if(bound[1][0]==='>'&&rule.min===undefined){rule.min=value;if(bound[1]==='>')rule.minExclusive=true;}
        else if(bound[1][0]==='<'&&rule.max===undefined){rule.max=value;if(bound[1]==='<')rule.maxExclusive=true;}
        else {valid=false;break;}
      }
      if(rule.min!==undefined&&rule.max!==undefined&&(rule.min>rule.max||(rule.min===rule.max&&(rule.minExclusive||rule.maxExclusive))))valid=false;
      if(valid)(sh.dv??=[]).push(rule);
    }
    }
    const added = (sh.dv ?? []).slice(before);
    if (added.length !== ranges.length) { if (sh.dv) sh.dv.length = before; if (sh.dv && !sh.dv.length) delete sh.dv; take?.valid(d, ranges); }
    else {
      const a = Object.fromEntries(Array.from(d.attributes).filter((x) => /^(allowBlank|showErrorMessage|showInputMessage|showDropDown|errorStyle|errorTitle|error|promptTitle|prompt|imeMode)$/.test(x.name)).map((x) => [x.name, x.value]));
      if (['prompt', 'promptTitle', 'error', 'errorTitle', 'errorStyle', 'showDropDown', 'imeMode'].some((k) => a[k] && a[k] !== '0')) for (const g of added) g.a = { ...a };
    }
  }
}

// ---------- ODS
const odsLit = (s: string | undefined) => (num(s) !== null ? String(num(s)) : `"${(s ?? '').replace(/"/g, '""')}"`);
const ODS_OPS: Record<string, string> = { gt: '>', lt: '<', ge: '>=', le: '<=', eq: '=', ne: '!=' };
const ODS_BACK: Record<string, CondOp> = { '>': 'gt', '<': 'lt', '>=': 'ge', '<=': 'le', '=': 'eq', '!=': 'ne' };

export function condToOds(g: CondRule): string {
  const tl = addr(g.r1, g.c1);
  switch (g.op) {
    case 'between': { const [lo,hi]=orderedBounds(g); return `between(${odsLit(lo)},${odsLit(hi)})`; }
    case 'contains': return `contains-text(${odsLit(g.v1 ?? '').startsWith('"') ? odsLit(g.v1) : `"${g.v1}"`})`;
    case 'empty': return `formula-is(LEN(TRIM([.${tl}]))=0)`;
    case 'notempty': return `formula-is(LEN(TRIM([.${tl}]))>0)`;
    default: return `cell-content()${ODS_OPS[g.op]}${odsLit(g.v1)}`;
  }
}
export function condFromOds(v: string): Pick<CondRule, 'op' | 'v1' | 'v2'> | null {
  let m = /^between\((.+?),(.+)\)$/.exec(v); if (m) return { op: 'between', v1: unlit(m[1]), v2: unlit(m[2]) };
  m = /^contains-text\((.*)\)$/.exec(v); if (m) return { op: 'contains', v1: unlit(m[1]) };
  m = /^formula-is\(LEN\(TRIM\(\[\.[A-Za-z$0-9]+\]\)\)=0\)$/.exec(v); if (m) return { op: 'empty' };
  m = /^formula-is\(LEN\(TRIM\(\[\.[A-Za-z$0-9]+\]\)\)>0\)$/.exec(v); if (m) return { op: 'notempty' };
  m = /^cell-content\(\)(>=|<=|!=|>|<|=)(.+)$/.exec(v); if (m) return { op: ODS_BACK[m[1]], v1: unlit(m[2]) };
  return null;
}
export function dvToOds(g: Validation): string {
  if (g.kind === 'list') return `of:cell-content-is-in-list(${(g.items ?? []).map((x) => `"${x.replace(/"/g, '""')}"`).join(';')})`;
  const t = g.kind==='whole'?'cell-content-is-whole-number()':g.kind==='decimal'?'cell-content-is-decimal-number()':
    g.kind==='date'?'cell-content-is-date()':g.kind==='time'?'cell-content-is-time()':'';
  const base=g.kind==='textLength'?'cell-content-text-length':'cell-content';
  if(g.exclude){
    const c=g.exclude==='equal'?`${base}()!=${g.min}`:`${base}-is-not-between(${g.min},${g.max})`;
    return 'of:'+(t?t+' and ':'')+c;
  }
  if(g.kind==='textLength'||g.kind==='date'||g.kind==='time'){
    const c=g.min!=null&&g.max!=null&&!g.minExclusive&&!g.maxExclusive?`${base}-is-between(${g.min},${g.max})`:
      [g.min!=null?`${base}()${g.minExclusive?'>':'>='}${g.min}`:'',
       g.max!=null?`${base}()${g.maxExclusive?'<':'<='}${g.max}`:''].filter(Boolean).join(' and ');
    return 'of:'+[t,c||(!t?'cell-content-text-length()>=0':'')].filter(Boolean).join(' and ');
  }
  const c = g.min != null && g.max != null && !g.minExclusive && !g.maxExclusive ? `cell-content-is-between(${g.min},${g.max})` : [
    g.min != null ? `cell-content-is-greater-than${g.minExclusive?'':'-or-equal-to'}(${g.min})` : '',
    g.max != null ? `cell-content-is-less-than${g.maxExclusive?'':'-or-equal-to'}(${g.max})` : ''
  ].filter(Boolean).join(' and ');
  return `of:${t}${c ? ' and ' + c : ''}`;
}
export function dvFromOds(cond: string): Omit<Validation, 'r1' | 'c1' | 'r2' | 'c2'> | null {
  let m = /cell-content-is-in-list\((.*)\)/.exec(cond);
  if (m) return { kind: 'list', items: Array.from(m[1].matchAll(/"((?:[^"]|"")*)"/g)).map((x) => x[1].replace(/""/g, '"')) };
  const kind:Exclude<ValidationKind,'list'>|null =
    /cell-content-is-whole-number\(\)/.test(cond)?'whole':
    /cell-content-is-decimal-number\(\)/.test(cond)?'decimal':
    /cell-content-is-date\(\)/.test(cond)?'date':
    /cell-content-is-time\(\)/.test(cond)?'time':
    /cell-content-text-length(?:\(\)|-is-(?:not-)?between\()/.test(cond)?'textLength':null;
  if (!kind) return null;
  const out: Omit<Validation, 'r1' | 'c1' | 'r2' | 'c2'> = { kind };
  const clauses=cond.replace(/^[A-Za-z_][\w.-]*:/,'').split(/\s+and\s+/);
  const base=kind==='textLength'?'cell-content-text-length':'cell-content';
  const typed=kind==='whole'?'cell-content-is-whole-number()':kind==='decimal'?'cell-content-is-decimal-number()':
    kind==='date'?'cell-content-is-date()':kind==='time'?'cell-content-is-time()':'';
  for(const clause of clauses){
    if(clause===typed)continue;
    const range=new RegExp('^'+base+'-is-(not-)?between\\(([^,;)]+)[,;]([^)]+)\\)$').exec(clause);
    if(range){
      const min=num(range[2]),max=num(range[3]);
      if(min===null||max===null||min>max||out.min!==undefined||out.max!==undefined)return null;
      out.min=min;out.max=max;if(range[1])out.exclude='between';continue;
    }
    const legacy=/^cell-content-is-(greater-than(?:-or-equal-to)?|less-than(?:-or-equal-to)?)\(([^)]+)\)$/.exec(clause);
    const native=new RegExp('^'+base+'\\(\\)(>=|<=|!=|>|<|=)(.+)$').exec(clause);
    const op=legacy?({'greater-than':'>','greater-than-or-equal-to':'>=','less-than':'<','less-than-or-equal-to':'<='} as Record<string,string>)[legacy[1]]:native?.[1];
    const v=num(legacy?.[2]??native?.[2]); 
    if(!op||v===null||out.exclude)return null;
    if(op==='!='||op==='='){
      if(out.min!==undefined||out.max!==undefined)return null;
      out.min=v;if(op==='!=')out.exclude='equal';else out.max=v;
    }else if(op[0]==='>'&&out.min===undefined){out.min=v;if(op==='>')out.minExclusive=true;}
    else if(op[0]==='<'&&out.max===undefined){out.max=v;if(op==='<')out.maxExclusive=true;}
    else return null;
  }
  if([out.min,out.max].some(v=>v!==undefined&&parseValidationBound(kind,String(v))===null))return null;
  if(out.min!==undefined&&out.max!==undefined&&(out.min>out.max||(out.min===out.max&&(out.minExclusive||out.maxExclusive))))return null;
  return out;
}
/** Compact disjoint cells into exact row runs, extending equal runs over
 * neighboring rows. No hole may receive a new validation rule. */
export function cellsToRects(cells: [number, number][]): Rect[] {
  const rows=new Map<number,Set<number>>();
  for(const [r,c] of cells){
    if(!Number.isSafeInteger(r)||!Number.isSafeInteger(c)||r<0||c<0||r>=1048576||c>=16384)continue;
    let cols=rows.get(r);if(!cols){cols=new Set();rows.set(r,cols);}cols.add(c);
  }
  const rects:Rect[]=[];
  let active=new Map<string,Rect>(),previous=-2;
  for(const r of [...rows.keys()].sort((a,b)=>a-b)){
    if(r!==previous+1)active.clear();
    const next=new Map<string,Rect>(),cols=[...rows.get(r)!].sort((a,b)=>a-b);
    for(let i=0;i<cols.length;){
      const c1=cols[i];let c2=c1;i++;
      while(i<cols.length&&cols[i]===c2+1)c2=cols[i++];
      const k=c1+','+c2;
      let rect=active.get(k);
      if(rect)rect.r2=r;
      else {rect={r1:r,c1,r2:r,c2};rects.push(rect);}
      next.set(k,rect);
    }
    active=next;previous=r;
  }
  return rects;
}
export const parseOdsRange = (s: string): Rect | null => {
  const m = /^(?:\$?(?:'(?:[^']|'')+'|[^.\s]+))?\.(\$?[A-Za-z]+\$?\d+)(?::(?:\$?(?:'(?:[^']|'')+'|[^.\s]+)?)?\.?(\$?[A-Za-z]+\$?\d+))?$/.exec(s);
  if (!m) return null; const a = parseAddr(m[1]), b = parseAddr(m[2] ?? m[1]);
  return a && b ? { r1: Math.min(a.r, b.r), c1: Math.min(a.c, b.c), r2: Math.max(a.r, b.r), c2: Math.max(a.c, b.c) } : null;
};
