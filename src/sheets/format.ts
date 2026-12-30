// Formatowanie wartości komórek wg kodów w stylu Excela (ogólny, 0,00, #,##0, 0%, daty, teksty w cudzysłowie).
import { Err, Val, isErr, roundDecimal } from './formula';

export interface Fmt {
  kind: 'general' | 'num' | 'date';
  dec: number; minInt?: number; minDec?: number; thousands: boolean; pct: boolean; pctCount?: number; scaleCommas?: number; prefix: string; suffix: string; displayPrefix?: string; displaySuffix?: string; date: string;
}

export function parseFmt(code: string | undefined): Fmt {
  const base: Fmt = { kind: 'general', dec: 0, thousands: false, pct: false, prefix: '', suffix: '', date: '' };
  if (!code || /^general$/i.test(code) || code === '@') return base;
  // wytnij cytowane teksty
  const plain = code.replace(/"([^"]*)"|\\(.)/g, '\u0001').replace(/\[[^\]]*\]/g, token => /^\[(?:hh?|mm?|ss?)\]$/i.test(token) ? token : '');
  if (/\[(?:hh?|mm?|ss?)\]/i.test(plain) || /[dmyhs]/i.test(plain.replace(/\u0001/g, '')) && !/[0#]/.test(plain.replace(/ss?[.,]0{1,3}(?!0)/gi, 'ss'))) {
    return { ...base, kind: 'date', date: code.replace(/"[^"]*"|\\.|\[[^\]]*\]/g, token => token[0]!=='[' || /^\[(?:hh?|mm?|ss?)\]$/i.test(token) ? token : '') };
  }
  // A format such as .00 has no integer placeholders, not a literal
  // dot prefix followed by two integer zeros.
  const fractional = /^([^0#]*?)\.([0#]+)([^0#]*)$/.exec(plain);
  const decimalOnly = fractional && !fractional[1].endsWith('.');
  const m = decimalOnly ? [fractional[0],fractional[1],'',fractional[2],fractional[3]]
    : /^([^0#]*)([0#][0#,]*)(?:\.([0#]+))?([^0#]*)$/.exec(plain);
  if (!m) return base;
  // Quoted/escaped digits and percent signs are literal text, not placeholders.
  const placeholders = [...code.matchAll(/"[^"]*"|\\.|\[[^\]]*\]|[0#]/g)].filter(t => t[0] === '0' || t[0] === '#');
  const first = placeholders[0].index! - (decimalOnly ? 1 : 0);
  const lastNum = placeholders[placeholders.length - 1].index!;
  const strip = (s: string) => s.replace(/"([^"]*)"|\\(.)|\[[^\]]*\]|%/g, (_match, quoted: string | undefined, escaped: string | undefined) => quoted ?? escaped ?? '');
  // A percent token has a position, unlike a quoted or escaped literal percent.
  // Keep the unscaled prefix/suffix fields for format metadata consumers.
  const display = (s: string) => s.replace(/"([^"]*)"|\\(.)|\[[^\]]*\]/g, (_match, quoted: string | undefined, escaped: string | undefined) => quoted ?? escaped ?? '');
  const pctCount = (plain.match(/%/g) ?? []).length;
  // Commas after the integer/fraction placeholders scale by thousands.
  // Quoted and escaped commas remain literal text.
  const scaleCommas = (m[2].match(/,+$/)?.[0].length ?? 0) + (m[3] ? (m[4].match(/^,+/)?.[0].length ?? 0) : 0);
  if(scaleCommas>102)return base;
  const suffixRaw=code.slice(lastNum+1).replace(/^,+/,'');
  return {
    kind: 'num', dec: (m[3] ?? '').length, minInt: (m[2].match(/0/g) ?? []).length, minDec: (m[3] ?? '').lastIndexOf('0') + 1, thousands: m[2].replace(/,+$/,'').includes(','), pct: pctCount > 0, ...(pctCount > 1 ? {pctCount} : {}), ...(scaleCommas ? {scaleCommas} : {}),
    prefix: strip(code.slice(0, first)), suffix: strip(suffixRaw),
    ...(pctCount > 0 ? {displayPrefix: display(code.slice(0, first)), displaySuffix: display(suffixRaw)} : {}), date: '',
  };
}

const pad = (n: number, w = 2) => String(n).padStart(w, '0');
export function serialToDate(n: number): Date { return new Date(Math.round((n - 25569) * 86400000)); }
export function dateToSerial(d: Date): number { return d.getTime() / 86400000 + 25569; }

const months = 'styczeń luty marzec kwiecień maj czerwiec lipiec sierpień wrzesień październik listopad grudzień'.split(' ');
const monthsWithDay = 'stycznia lutego marca kwietnia maja czerwca lipca sierpnia września października listopada grudnia'.split(' ');
const shortMonths = 'I II III IV V VI VII VIII IX X XI XII'.split(' ');
const weekdays = 'niedziela poniedziałek wtorek środa czwartek piątek sobota'.split(' ');
const shortWeekdays = 'niedz. pon. wt. śr. czw. pt. sob.'.split(' ');

function fmtDate(v: number, code: string): string {
  const tokens = code.replace(/"[^"]*"|\\./g, ' ');
  const elapsed = /\[(?:hh?|mm?|ss?)\]/i.test(tokens);
  if (elapsed && v < 0) return '-' + fmtDate(-v, code);
  const fraction = /(?:ss?|\[ss?\])[.,](0{1,3})(?!0)/i.exec(tokens);
  if (fraction) {
    const units = 86400 * 10 ** fraction[1].length;
    v = Math.round(v * units) / units;
  }
  const clock12 = /am\/pm|a\/p/i.test(tokens);
  const d = serialToDate(v);
  if (!Number.isFinite(d.getTime())) return '#LICZBA!';
  const Y = d.getUTCFullYear(), M = d.getUTCMonth() + 1, D = d.getUTCDate(), h = d.getUTCHours(), mi = d.getUTCMinutes(), s = d.getUTCSeconds();
  const hasDay = /(?:^|[^d])d{1,2}(?!d)/i.test(tokens);
  // Excel m/mm means minutes after h/hh (including elapsed hours), or before s/ss.
  // Literal punctuation or quoted words do not by themselves change month tokens.
  const dateToken = /"([^"]*)"|\\(.)|\[(?:hh?|mm?|ss?)\](?:[.,]0{1,3})?|yyyy|yy|m{1,5}|d{1,4}|am\/pm|a\/p|hh|h|ss?(?:[.,]0{1,3})?/gi;
  const parts = [...code.matchAll(dateToken)].filter(m => !m[0].startsWith('"') && !m[0].startsWith('\\'));
  const minuteOffsets = new Set<number>();
  parts.forEach((m,i)=>{
    if (!/^mm?$/i.test(m[0])) return;
    if (/^(?:hh?|\[hh?\])$/i.test(parts[i-1]?.[0] ?? '') || /^(?:ss?|\[ss?\])(?:[.,]0{1,3})?$/i.test(parts[i+1]?.[0] ?? '')) minuteOffsets.add(m.index!);
  });
  return code.replace(dateToken, (tok: string, lit: string | undefined, escaped: string | undefined, off: number) => {
    if (lit !== undefined) return lit;
    if (escaped !== undefined) return escaped;
    const t = tok.toLowerCase();
    const duration = /^\[(hh?|mm?|ss?)\](?:[.,](0{1,3}))?$/.exec(t);
    if (duration) {
      const [unit, digits] = duration.slice(1);
      const divisor = unit[0] === 'h' ? 3600000 : unit[0] === 'm' ? 60000 : 1000;
      const ms = Math.round(v * 86400000);
      return pad(Math.floor(ms / divisor), unit.length) + (digits && unit[0] === 's' ? ',' + pad(ms % 1000, 3).slice(0, digits.length) : '');
    }
    if (/^ss?[.,]/.test(t)) {
      const [seconds, digits] = t.split(/[.,]/);
      return pad(s, seconds.length) + ',' + pad(d.getUTCMilliseconds(),3).slice(0,digits.length);
    }
    switch (t) {
      case 'yyyy': return String(Y);
      case 'yy': return pad(Y % 100);
      case 'dddd': return weekdays[d.getUTCDay()];
      case 'ddd': return shortWeekdays[d.getUTCDay()];
      case 'mmmmm': return months[M - 1][0];
      case 'mmmm': return (hasDay ? monthsWithDay : months)[M - 1];
      case 'mmm': return shortMonths[M - 1];
      case 'dd': return pad(D);
      case 'd': return String(D);
      case 'am/pm': return h < 12 ? 'AM' : 'PM';
      case 'a/p': return h < 12 ? tok[0] : tok[tok.length - 1];
      case 'hh': case 'h': return pad(clock12 ? h % 12 || 12 : h, t.length);
      case 'ss': return pad(s);
      case 's': return String(s);
      default: { // m / mm: minuty w kontekście godzin/sekund, inaczej miesiąc
        const v = minuteOffsets.has(off) ? mi : M;
        return t === 'mm' ? pad(v) : String(v);
      }
    }
  });
}

/** Common Excel fraction patterns (bounded to three denominator digits). */
export function fractionFormat(code:string|undefined){
  const m=/^(?:(#|0) )?([?]{1,3})\/([?]{1,3}|[1-9]\d{0,2})$/.exec(code??'');
  if(!m)return undefined;
  const fixed=/^\d/.test(m[3])?Number(m[3]):undefined;
  return {mixed:!!m[1],requiredInteger:m[1]==='0',numeratorDigits:m[2].length,denominatorDigits:m[3].length,
    ...(fixed!==undefined?{fixed}:{})};
}
function fractionValue(v:number,f:NonNullable<ReturnType<typeof fractionFormat>>):string{
  const x=Math.abs(v),whole=f.mixed?Math.floor(x):0;
  if(x>=Number.MAX_SAFE_INTEGER)return general(v);
  const target=x-whole;
  let p=0,q=1,best=Infinity;
  const max=f.fixed??10**f.denominatorDigits-1;
  for(let d=f.fixed??1;d<=max;d++){
    const n=Math.round(target*d);
    if(!Number.isSafeInteger(n))continue;
    const err=Math.abs(target-n/d);
    if(err<best){best=err;p=n;q=d;if(!err)break;}
  }
  if(best===Infinity)return general(v);
  let integer=whole;
  if(f.mixed&&p>=q){integer+=Math.floor(p/q);p%=q;}
  const sign=v<0&&(integer!==0||p!==0)?'-':'';
  if(!f.mixed)return sign+p+'/'+q;
  if(!p)return sign+String(integer);
  return sign+(integer||f.requiredInteger?integer+' ':'')+p+'/'+q;
}

function general(n: number): string {
  if (!Number.isFinite(n)) return '#LICZBA!';
  if (n === 0) return '0';
  const abs = Math.abs(n);
  if (abs >= 1e11 || abs < 1e-9) return n.toExponential(5).replace(/\.?0+e/, 'E').replace('e', 'E').replace('.', ',');
  return String(parseFloat(n.toPrecision(10))).replace('.', ',');
}

import { fmtSections, textFormatParts } from './formatTokens';
export { fmtSections, textFormatParts } from './formatTokens';
function literalFmt(code:string,value:string):string {
  return code.replace(/"([^"]*)"|\\(.)|\[[^\]]*\]|@/g,(_match,quoted:string|undefined,escaped:string|undefined)=>quoted??escaped??(_match==='@'?value:''));
}
export function formatValue(v: Val, code?: string): string {
  if (v === null || v === undefined) return '';
  if (isErr(v)) return (v as Err).code;
  if (typeof v === 'boolean') return v ? 'PRAWDA' : 'FAŁSZ';
  if(code){
    const sections=fmtSections(code);
    const conditions=sections.map(part=>{
      const token=/\[([<>=]{1,2})([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?)\]/i.exec(part.replace(/"[^"]*"|\\./g,''));
      if(!token||!['<','<=','>','>=','=','<>'].includes(token[1])||!Number.isFinite(Number(token[2])))return null;
      return {op:token[1],limit:Number(token[2])};
    });
    const conditioned=sections.some(part=>/\[(?:[<>=])/.test(part.replace(/"[^"]*"|\\./g,'')));
    if(conditioned){
      if(typeof v==='string')return sections.length===4?literalFmt(sections[3],v):v;
      if(sections.length>4 || conditions.slice(2).some(Boolean) ||
         sections.some((part,i)=>/\[(?:[<>=])/.test(part.replace(/"[^"]*"|\\./g,''))&&!conditions[i]))return general(v);
      const number=v;
      const matches=(q:NonNullable<typeof conditions[number]>)=>{
        switch(q.op){case '<':return number<q.limit;case '<=':return number<=q.limit;
          case '>':return number>q.limit;case '>=':return number>=q.limit;
          case '=':return number===q.limit;case '<>':return number!==q.limit;default:return false;}
      };
      // The first matching condition wins; the first unconditioned numeric
      // section is the fallback when no explicit test matches.
      const idx=conditions.slice(0,3).findIndex(q=>q!==null&&matches(q));
      const fallback=conditions.slice(0,3).findIndex(q=>q===null);
      const selected=idx>=0?idx:fallback;
      if(selected<0)return '########';
      code=sections[selected].replace(/"[^"]*"|\\.|\[[^\]]*\]/g,t=>/^\[(?:[<>=])/.test(t)?'':t);
      if(!code)return '';
      const plain=code.replace(/"[^"]*"|\\.|\[[^\]]*\]/g,'');
      if(!/[0#?dmyhs@]/i.test(plain)&&!/^general$/i.test(plain))return literalFmt(code,'');
    }else if(sections.length>1&&sections.length<=4){
      if(typeof v==='string')return sections.length===4?literalFmt(sections[3],v):v;
      const negative=v<0;
      code=negative?sections[1]:v===0&&sections.length>=3?sections[2]:sections[0];
      if(negative)v=-v;
      // An empty section explicitly hides that category. Quoted and escaped
      // characters alone form a literal label (e.g. zero shown as a dash).
      if(code==='')return '';
      const plain=code.replace(/"[^"]*"|\\.|\[[^\]]*\]/g,'');
      if(!/[0#?dmyhs@]/i.test(plain)&&!/^general$/i.test(plain))return literalFmt(code,'');
    }else if(typeof v==='string'&&sections.length===1&&/@/.test(code.replace(/"[^"]*"|\\./g,''))){
      return literalFmt(code,v);
    }else if(typeof v==='number'&&sections.length===1&&/["\\]/.test(code)&&textFormatParts(code,false)){
      return literalFmt(code,'');
    }
  }
  if (typeof v === 'string') return v;
  if (!Number.isFinite(v)) return '#LICZBA!';
  const fraction=fractionFormat(code);
  if(fraction)return fractionValue(v,fraction);
  // Engineering scientific patterns use a power-of-three exponent for a
  // three-digit integer mantissa. Scale the string exponent, not the value
  // itself, to handle very small and very large finite numbers.
  const engineering=code&&/^(#{1,2})0(?:\.(0{1,15}))?E([+-])(0{1,8})$/i.exec(code);
  if(engineering){
    const digits=engineering[2]?.length??0,step=engineering[1].length+1;
    const [mantissa,exponentText]=Math.abs(v).toExponential().split('e');
    const original=Number(exponentText);
    let exponent=Math.floor(original/step)*step;
    const rounded=roundDecimal(Number(mantissa)*10**(original-exponent),digits,'ROUND');
    if(isErr(rounded))return rounded.code;
    let scaled=rounded;
    if(scaled>=10**step){scaled/=10**step;exponent+=step;}
    return (v<0?'-':'')+scaled.toFixed(digits).replace('.',',')+'E'+
      (exponent<0?'-':engineering[3]==='+'?'+':'')+String(Math.abs(exponent)).padStart(engineering[4].length,'0');
  }
  // Common Excel scientific pattern: one leading digit, required decimal
  // places and a padded exponent. More complex engineering formats remain general.
  const sci = code && /^0(?:\.(0{1,15}))?E([+-])(0{1,8})$/i.exec(code);
  if (sci) {
    const [mantissa, rawExponent] = v.toExponential(sci[1]?.length ?? 0).split('e');
    const exponent = Number(rawExponent);
    return mantissa.replace('.', ',') + 'E' +
      (exponent < 0 ? '-' : sci[2] === '+' ? '+' : '') +
      String(Math.abs(exponent)).padStart(sci[3].length, '0');
  }
  const f = parseFmt(code);
  if (f.kind === 'general') return general(v);
  if (f.kind === 'date') return fmtDate(v, f.date);
  // A malformed imported format must not throw RangeError in the grid renderer.
  if (f.dec > 100 || (f.minInt ?? 0) > 100) return general(v);
  const prefix = f.displayPrefix ?? f.prefix;
  const suffix = f.displaySuffix ?? ((f.pct ? '%' : '') + f.suffix);
  const pctShift = (f.pct ? 2 * (f.pctCount ?? 1) : 0) - 3*(f.scaleCommas ?? 0);
  let x = f.pct ? v * 100 : v;
  if (f.scaleCommas || (f.pctCount && f.pctCount > 1)) {
    // Scale each unquoted percent token without overflowing an intermediate factor.
    const [mantissa, exponent] = v.toExponential().split('e');
    x = Number(mantissa + 'e' + (Number(exponent) + pctShift));
  }
  if (!Number.isFinite(x) && f.pct) {
    const [mantissa, exponent] = Math.abs(v).toExponential(5).split('e');
    return (v < 0 ? '-' : '') + prefix + mantissa.replace('.', ',') + 'E+' + (Number(exponent) + pctShift) + suffix;
  }
  const neg = x < 0;
  x = Math.abs(x);
  const rounded=roundDecimal(x,f.dec,'ROUND');
  if(isErr(rounded))return rounded.code;
  let s = rounded.toFixed(f.dec);
  if (!/[eE]/.test(s)) {
    let [integer, decimal = ''] = s.split('.');
    if(integer==='0' && f.minInt===0)integer='';
    integer = integer.padStart(f.minInt ?? 0, '0');
    while (decimal.length > (f.minDec ?? f.dec) && decimal.endsWith('0')) decimal = decimal.slice(0, -1);
    if (f.thousands) integer = integer.replace(/\B(?=(\d{3})+(?!\d))/g, ' ');
    s = integer + (decimal ? '.' + decimal : '');
  }
  s = s.replace('.', ',');
  return (neg && rounded !== 0 ? '-' : '') + prefix + s + suffix;
}
