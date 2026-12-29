// Silnik formuł: tokenizer -> parser -> ewaluator. Przechowujemy formuły w angielskich nazwach
// (jak w XLSX/ODS); polskie nazwy funkcji są tłumaczone przy wpisywaniu.
import { Workbook, colIndex, colName, getCell } from './model';
import { formatValue } from './format';

export class Err { constructor(public code: string) {} toString() { return this.code; } }
export type Val = number | string | boolean | null | Err;
// Correct binary noise at the scale of the value, without adding a fixed
// epsilon that can swallow small nonzero amounts or cross a half boundary.
function roundDecimal(x: number, digits: number, mode: string): number | Err {
  if (!x) return 0;
  const places = Math.trunc(digits);
  const [mantissa, exponent] = Math.abs(x).toExponential().split('e');
  const power = Number(exponent) + places;
  if (power >= 16) return x;
  const shifted = Number(mantissa + 'e' + power);
  const scaled = power >= 14 || Number.isInteger(shifted) ? shifted : Number(shifted.toPrecision(15));
  const integer = mode === 'ROUNDUP' ? Math.ceil(scaled) || 1
    : mode === 'ROUND' ? Math.round(scaled) : Math.floor(scaled);
  if (!integer) return 0;
  const result = Math.sign(x) * Number(integer + 'e' + (-places));
  return Number.isFinite(result) ? result : new Err('#LICZBA!');
}

// Lower normal tail for nonnegative z. A central series avoids cancellation
// near zero; the continued fraction evaluates the small tail directly.
function normalTail(z:number):number {
  if(z===Infinity)return 0;
  if(z<1){
    let term=z,sum=z;
    for(let k=3;k<101;k+=2){
      term*=z*z/k;
      const next=sum+term;
      if(next===sum)break;
      sum=next;
    }
    return 0.5-Math.exp(-z*z/2)*sum/Math.sqrt(2*Math.PI);
  }
  let fraction=0;
  for(let k=256;k>=1;k--)fraction=k/(z+fraction);
  return Math.exp(-z*z/2-Math.log(2*Math.PI)/2-Math.log(z+fraction));
}
// Odd error function; avoid cancellation for small x and preserve the
// complementary tail for large positive x.
function erfValue(x:number):number {
  if(Math.abs(x)<0.5){
    let term=x,sum=x;
    for(let k=1;k<80;k++){
      term*=-x*x/k;
      const next=sum+term/(2*k+1);
      if(next===sum)break;
      sum=next;
    }
    return 2*sum/Math.sqrt(Math.PI);
  }
  return Math.sign(x)*(1-2*normalTail(Math.abs(x)*Math.SQRT2));
}
function erfcValue(x:number):number {
  const tail=2*normalTail(Math.abs(x)*Math.SQRT2);
  return x<0?2-tail:tail;
}
function normalQuantile(p:number):number {
  if(p===0.5)return 0;
  const target=p<0.5?p:1-p;
  let lo=0,hi=40;
  for(let i=0;i<80;i++){
    const mid=(lo+hi)/2;
    if(normalTail(mid)>target)lo=mid;else hi=mid;
  }
  return (p<0.5?-1:1)*(lo+hi)/2;
}

export class Lambda { constructor(public params: string[], public body: Node) {} }
export const isErr = (v: unknown): v is Err => v instanceof Err;
const finiteResult = (v: number): number | Err => Number.isFinite(v) ? v : new Err('#LICZBA!');

type ComplexValue={re:number;im:number;suffix:'i'|'j'};
function parseComplex(v:Val):ComplexValue|Err {
  if(isErr(v))return v;
  if(v===null)return {re:0,im:0,suffix:'i'};
  if(typeof v==='number')return Number.isFinite(v)?{re:v,im:0,suffix:'i'}:new Err('#LICZBA!');
  if(typeof v!=='string')return new Err('#ARG!');
  const t=v.trim();
  if(!t||t.length>1024)return new Err('#LICZBA!');
  const decimal='(?:\\d+(?:\\.\\d*)?|\\.\\d+)(?:[eE][+-]?\\d+)?';
  const real=new RegExp('^[+-]?'+decimal+'$');
  const checked=(re:number,im:number,suffix:'i'|'j'):ComplexValue|Err=>
    Number.isFinite(re)&&Number.isFinite(im)?{re:re||0,im:im||0,suffix}:new Err('#LICZBA!');
  if(real.test(t))return checked(Number(t),0,'i');
  const suffix=t.endsWith('j')?'j':t.endsWith('i')?'i':null;
  if(!suffix)return new Err(/[IJ]$/.test(t)?'#ARG!':'#LICZBA!');
  const body=t.slice(0,-1);
  const both=new RegExp('^([+-]?'+decimal+')([+-])('+decimal+')?$').exec(body);
  if(both)return checked(Number(both[1]),(both[2]==='-'?-1:1)*Number(both[3]??1),suffix);
  const imag=new RegExp('^([+-]?)('+decimal+')?$').exec(body);
  if(imag)return checked(0,(imag[1]==='-'?-1:1)*Number(imag[2]??1),suffix);
  return new Err('#LICZBA!');
}
function complexText(re:number,im:number,suffix:'i'|'j'):string|Err {
  if(!Number.isFinite(re)||!Number.isFinite(im))return new Err('#LICZBA!');
  if(!im)return String(re||0);
  return (re?String(re):'')+(im<0?'-':re?'+':'')+(Math.abs(im)===1?'':String(Math.abs(im)))+suffix;
}

const PL: Record<string, string> = {
  'ADRES': 'ADDRESS', 'RZYMSKIE': 'ROMAN', 'ARABSKIE': 'ARABIC', 'ZAOKR.DO.TEKSTU': 'FIXED',
  'ROZKŁ.LOG':'LOGNORM.DIST', 'ROZKŁAD.LOG':'LOGNORMDIST', 'UFNOŚĆ.NORM':'CONFIDENCE.NORM', 'UFNOŚĆ':'CONFIDENCE',
  'WYBIERZ.KOLUMNY': 'CHOOSECOLS', 'WYBIERZ.WIERSZE': 'CHOOSEROWS', 'X.DOPASUJ': 'XMATCH', 'TEKST.PRZED': 'TEXTBEFORE', 'TEKST.PO': 'TEXTAFTER', 'PODZIEL.TEKST': 'TEXTSPLIT', 'SORTUJ.WEDŁUG': 'SORTBY',
  'TYP': 'TYPE', 'NR.BŁĘDU': 'ERROR.TYPE', 'KOMBINACJE': 'COMBIN', 'SILNIA.DWUKR': 'FACTDOUBLE',
  'SUMA': 'SUM', 'ŚREDNIA': 'AVERAGE', 'ILE.LICZB': 'COUNT', 'ILE.NIEPUSTYCH': 'COUNTA', 'JEŻELI': 'IF',
  'JEŻELI.BŁĄD': 'IFERROR', 'ZAOKR': 'ROUND', 'PIERWIASTEK': 'SQRT', 'DŁ': 'LEN', 'LITERY.WIELKIE': 'UPPER',
  'LITERY.MAŁE': 'LOWER', 'DZIŚ': 'TODAY', 'TERAZ': 'NOW', 'LUB': 'OR', 'ORAZ': 'AND', 'NIE': 'NOT',
  'SUMA.JEŻELI': 'SUMIF', 'ILE.JEŻELI': 'COUNTIF', 'ZŁĄCZ.TEKSTY': 'CONCATENATE', 'MEDIANA': 'MEDIAN', 'FILTRUJ': 'FILTER', 'SORTUJ': 'SORT', 'UNIKATOWE': 'UNIQUE', 'SEKWENCJA': 'SEQUENCE',
  'WYSZUKAJ.PIONOWO': 'VLOOKUP', 'LEWY': 'LEFT', 'PRAWY': 'RIGHT', 'FRAGMENT.TEKSTU': 'MID',
  'TRANSPONUJ': 'TRANSPOSE', 'DNI.ROBOCZE': 'NETWORKDAYS', 'DZIEŃ.ROBOCZY': 'WORKDAY',
  'ŚREDNIA.GEOMETRYCZNA': 'GEOMEAN', 'ŚREDNIA.HARMONICZNA': 'HARMEAN',
  'OCZYŚĆ': 'CLEAN', 'ILORAZ': 'QUOTIENT', 'USUŃ.ZBĘDNE.ODSTĘPY': 'TRIM', 'MOD': 'MOD', 'ZAOKR.W.GÓRĘ': 'ROUNDUP', 'ZAOKR.W.DÓŁ': 'ROUNDDOWN',
  'SUMA.ILOCZYNÓW': 'SUMPRODUCT', 'SUMA.WARUNKÓW': 'SUMIFS', 'ILE.WARUNKÓW': 'COUNTIFS', 'ŚREDNIA.WARUNKÓW': 'AVERAGEIFS', 'ŚREDNIA.JEŻELI': 'AVERAGEIF',
  'WYSZUKAJ.POZIOMO': 'HLOOKUP', 'INDEKS': 'INDEX', 'PODAJ.POZYCJĘ': 'MATCH', 'WYBIERZ': 'CHOOSE', 'WARUNKI': 'IFS', 'PRZEŁĄCZ': 'SWITCH', 'JEŻELI.ND': 'IFNA',
  'TEKST': 'TEXT', 'WARTOŚĆ': 'VALUE', 'ZNAJDŹ': 'FIND', 'SZUKAJ.TEKSTU': 'SEARCH', 'PODSTAW': 'SUBSTITUTE', 'ZASTĄP': 'REPLACE', 'POWT': 'REPT',
  'Z.WIELKIEJ.LITERY': 'PROPER', 'PORÓWNAJ': 'EXACT', 'POŁĄCZ.TEKSTY': 'TEXTJOIN', 'ZNAK': 'CHAR', 'KOD': 'CODE', 'ZŁĄCZ.TEKST': 'CONCAT',
  'CZY.LICZBA': 'ISNUMBER', 'CZY.TEKST': 'ISTEXT', 'CZY.PUSTA': 'ISBLANK', 'FORMUŁA.TEKST': 'FORMULATEXT', 'CZĘSTOŚĆ': 'FREQUENCY', 'CZY.BŁĄD': 'ISERROR', 'CZY.BRAK': 'ISNA', 'CZY.LOGICZNA': 'ISLOGICAL', 'CZY.PARZYSTE': 'ISEVEN', 'CZY.NIEPARZYSTE': 'ISODD',
  'NAJWIĘKSZY': 'LARGE', 'NAJMNIEJSZY': 'SMALL', 'POZYCJA': 'RANK', 'ODCH.STANDARD': 'STDEV', 'ODCH.STANDARDOWE': 'STDEV', 'WARIANCJA': 'VAR', 'ILOCZYN': 'PRODUCT', 'SUMA.KWADRATÓW': 'SUMSQ',
  'WYST.NAJCZĘŚCIEJ': 'MODE', 'PERCENTYL': 'PERCENTILE', 'KWARTYL': 'QUARTILE', 'WSP.KORELACJI': 'CORREL', 'NACHYLENIE': 'SLOPE', 'ODCIĘTA': 'INTERCEPT',
  'LOS': 'RAND', 'LOS.ZAKR': 'RANDBETWEEN', 'DATA': 'DATE', 'ROK': 'YEAR', 'MIESIĄC': 'MONTH', 'DZIEŃ': 'DAY', 'DZIEŃ.TYG': 'WEEKDAY', 'NR.SER.DATY': 'EDATE', 'EOMONTH': 'EOMONTH', 'DNI': 'DAYS',
  'DATA.RÓŻNICA': 'DATEDIF', 'GODZINA': 'HOUR', 'MINUTA': 'MINUTE', 'SEKUNDA': 'SECOND', 'CZAS': 'TIME', 'WIERSZ': 'ROW', 'NR.KOLUMNY': 'COLUMN', 'ILE.WIERSZY': 'ROWS', 'ILE.KOLUMN': 'COLUMNS',
  'ZNAK.LICZBY': 'SIGN', 'LICZBA.CAŁK': 'TRUNC', 'SILNIA': 'FACT', 'NWD': 'GCD', 'NWW': 'LCM', 'ZAOKR.DO.WIELOKR': 'MROUND', 'PARZYSTE': 'EVEN', 'NIEPARZYSTE': 'ODD', 'STOPNIE': 'DEGREES', 'RADIANY': 'RADIANS',
  'ARCSIN': 'ASIN', 'ARCCOS': 'ACOS', 'ARCTG': 'ATAN', 'TG': 'TAN', 'PRAWDA': 'TRUE', 'FAŁSZ': 'FALSE', 'XLOOKUP': 'XLOOKUP', 'WYSZUKAJ.X': 'XLOOKUP', 'MAKS.WARUNKÓW': 'MAXIFS', 'MIN.WARUNKÓW': 'MINIFS',
  'MIN': 'MIN', 'MAX': 'MAX', 'ZAOKR.W.GÓRĘ.DO.WIELOKR': 'CEILING', 'ZAOKR.W.DÓŁ.DO.WIELOKR': 'FLOOR', 'STDEV.S': 'STDEV', 'STDEV.P': 'STDEVP', 'VAR.S': 'VAR', 'VAR.P': 'VARP',
  'CAŁKOWITA': 'INT', 'POTĘGA': 'POWER', 'ILE.PUSTYCH': 'COUNTBLANK', 'ZMIENNA': 'LET', 'MAPUJ': 'MAP', 'REDUKUJ': 'REDUCE', 'SKANUJ': 'SCAN', 'PRZEZWIERSZ': 'BYROW', 'PRZEZKOL': 'BYCOL', 'TWÓRZTABLICĘ': 'MAKEARRAY',
};

// ---------------- tokenizer ----------------
type Tok = { t: 'badref' | 'num' | 'str' | 'ref' | 'id' | 'op' | 'sep' | 'lp' | 'rp'; v: string };
function tokenize(src: string): Tok[] {
  const out: Tok[] = [];
  let i = 0;
  while (i < src.length) {
    const ch = src[i];
    if (/\s/.test(ch)) { i++; continue; }
    if (ch === '"') {
      let j = i + 1, s = '';
      while (j < src.length) {
        if (src[j] === '"') { if (src[j + 1] === '"') { s += '"'; j += 2; continue; } break; }
        s += src[j++];
      }
      if (j >= src.length) throw new Err('#BŁĄD!');
      out.push({ t: 'str', v: s }); i = j + 1; continue;
    }
    const rest = src.slice(i);
    const bad = /^#(?:REF|ADR)!/i.exec(rest);
    if (bad) { out.push({t:'badref',v:'#REF!'}); i += bad[0].length; continue; }
    let m = /^(\d+([.]\d*)?|[.]\d+)([eE][+-]?\d+)?/.exec(rest);
    if (m) { out.push({ t: 'num', v: m[0] }); i += m[0].length; continue; }
    // referencja (opcjonalnie z arkuszem) lub zakres
    m = /^((?:'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_]*)!)?\$?[A-Za-z]{1,3}\$?\d+(:\$?[A-Za-z]{1,3}\$?\d+)?(?![\p{L}\p{N}_(])/u.exec(rest);
    if (m) { out.push({ t: 'ref', v: m[0] }); i += m[0].length; continue; }
    m = /^[\p{L}_][\p{L}\p{N}_.]*/u.exec(rest);
    if (m) { out.push({ t: 'id', v: m[0] }); i += m[0].length; continue; }
    m = /^(<>|<=|>=|[-+*/^&=<>%])/.exec(rest);
    if (m) { out.push({ t: 'op', v: m[0] }); i += m[0].length; continue; }
    if (ch === '(') { out.push({ t: 'lp', v: ch }); i++; continue; }
    if (ch === ')') { out.push({ t: 'rp', v: ch }); i++; continue; }
    if (ch === ',' || ch === ';') { out.push({ t: 'sep', v: ',' }); i++; continue; }
    throw new Err('#NAZWA?');
  }
  return out;
}

// ---------------- parser ----------------
export type Node =
  | { t: 'badref' } | { t: 'omitted' }
  | { t: 'num'; v: number } | { t: 'str'; v: string } | { t: 'bool'; v: boolean }
  | { t: 'ref'; sheet?: string; r: number; c: number }
  | { t: 'range'; sheet?: string; r1: number; c1: number; r2: number; c2: number }
  | { t: 'bin'; op: string; a: Node; b: Node } | { t: 'un'; op: string; a: Node }
  | { t: 'pct'; a: Node } | { t: 'fn'; name: string; args: Node[] } | { t: 'name'; name: string };


export function sheetPrefix(name?:string):string {
  if (!name) return '';
  return /^[\p{L}_][\p{L}\p{N}_]*$/u.test(name) ? name+'!' : "'"+name.replace(/'/g,"''")+"'!";
}

export function invalidateSheet(src:string, name:string):string {
  return mapRefs(src,(sheet,_c,_r,_c2,_r2,raw)=>
    sheet?.toLowerCase()===name.toLowerCase() ? '#REF!' : raw);
}

export function renameReferences(src:string, oldName:string, newName:string):string {
  return src.replace(/"(?:[^"]|"")*"|('(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_]*)!/gu,
    (match, token:string|undefined, offset:number)=>{
      if (!token || (offset && /[\p{L}\p{N}_.\]]/u.test(src[offset-1]))) return match;
      const name=token.replace(/^'|'$/g,'').replace(/''/g,"'");
      return name.toLowerCase()===oldName.toLowerCase() ? sheetPrefix(newName) : match;
    });
}

function parseRef(v: string): Node {
  let sheet: string | undefined;
  const bang = v.lastIndexOf('!');
  if (bang >= 0) { sheet = v.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'"); v = v.slice(bang + 1); }
  const one = (s: string) => { const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(s)!; return { c: colIndex(m[1]), r: parseInt(m[2], 10) - 1 }; };
  const valid = ({r,c}: {r:number;c:number}) => Number.isInteger(r) && r >= 0 && r < 1048576 && Number.isInteger(c) && c >= 0 && c < 16384;
  if (v.includes(':')) {
    const [a, b] = v.split(':').map(one);
    if (!valid(a) || !valid(b)) return { t: 'badref' };
    return { t: 'range', sheet, r1: Math.min(a.r, b.r), c1: Math.min(a.c, b.c), r2: Math.max(a.r, b.r), c2: Math.max(a.c, b.c) };
  }
  const a = one(v);
  return valid(a) ? { t: 'ref', sheet, r: a.r, c: a.c } : { t: 'badref' };
}

export function parseFormula(src: string): Node {
  const toks = tokenize(src);
  let p = 0;
  const peek = () => toks[p];
  const next = () => toks[p++];
  const prec: Record<string, number> = { '=': 1, '<>': 1, '<': 1, '>': 1, '<=': 1, '>=': 1, '&': 2, '+': 3, '-': 3, '*': 4, '/': 4, '^': 5 };
  function primary(): Node {
    const tk = next();
    if (!tk) throw new Err('#BŁĄD!');
    switch (tk.t) {
      case 'num': return { t: 'num', v: parseFloat(tk.v) };
      case 'str': return { t: 'str', v: tk.v };
      case 'badref': return {t:'badref'};
      case 'ref': return parseRef(tk.v);
      case 'lp': { const e = expr(1); if (next()?.t !== 'rp') throw new Err('#BŁĄD!'); return e; }
      case 'id': {
        const up = tk.v.toUpperCase();
        if (peek()?.t === 'lp') {
          next();
          const args: Node[] = [];
          if (peek()?.t === 'rp') next();
          else {
            for (;;) {
              // Selected dynamic-array functions accept omitted optional arguments.
              const omitAt:Record<string,number>={TAKE:1,DROP:1,EXPAND:1,TOCOL:1,TOROW:1,XMATCH:2,TEXTBEFORE:2,TEXTAFTER:2,TEXTSPLIT:1,SORTBY:2};
              const firstOptional=omitAt[PL[up]??up];
              if (firstOptional!==undefined && args.length>=firstOptional && (peek()?.t==='sep'||peek()?.t==='rp')) args.push({t:'omitted'});
              else args.push(expr(1));
              const n = next();
              if (n?.t === 'rp') break;
              if (n?.t !== 'sep') throw new Err('#BŁĄD!');
            }
          }
          let fnNode: Node = { t: 'fn', name: PL[up] ?? up, args };
          while (peek()?.t === 'lp') { // wywołanie wyniku: LAMBDA(x,x+1)(5)
            next(); const a2: Node[] = [];
            if (peek()?.t === 'rp') next();
            else for (;;) { a2.push(expr(1)); const n2 = next(); if (n2?.t === 'rp') break; if (n2?.t !== 'sep') throw new Err('#BŁĄD!'); }
            fnNode = { t: 'fn', name: '@CALL', args: [fnNode, ...a2] };
          }
          return fnNode;
        }
        if (up === 'TRUE' || up === 'PRAWDA') return { t: 'bool', v: true };
        if (up === 'FALSE' || up === 'FAŁSZ') return { t: 'bool', v: false };
        return { t: 'name', name: tk.v };
      }
      case 'op':
        if (tk.v === '-' || tk.v === '+') { const a = unaryOperand(); return tk.v === '-' ? { t: 'un', op: '-', a } : a; }
        throw new Err('#BŁĄD!');
      default: throw new Err('#BŁĄD!');
    }
  }
  function unaryOperand(): Node { return postfix(primary()); }
  function postfix(n: Node): Node {
    while (peek()?.t === 'op' && peek().v === '%') { next(); n = { t: 'pct', a: n }; }
    return n;
  }
  function expr(minPrec: number): Node {
    let left = postfix(primary());
    for (;;) {
      const tk = peek();
      if (!tk || tk.t !== 'op' || tk.v === '%') break;
      const pr = prec[tk.v];
      if (pr === undefined || pr < minPrec) break;
      next();
      const right = expr(pr + 1);
      left = { t: 'bin', op: tk.v, a: left, b: right };
    }
    return left;
  }
  const ast = expr(1);
  if (p < toks.length) throw new Err('#BŁĄD!');
  return ast;
}

// ---------------- ewaluator ----------------
export const ARRAY_FN = /^\s*(XLOOKUP|WYSZUKAJ\.X|FILTER|SORT|UNIQUE|SEQUENCE|FILTRUJ|SORTUJ|UNIKATOWE|SEKWENCJA|MAP|SCAN|BYROW|BYCOL|MAKEARRAY|TRANSPOSE|TRANSPONUJ|CHOOSECOLS|CHOOSEROWS|HSTACK|VSTACK|TAKE|DROP|EXPAND|WRAPROWS|WRAPCOLS|TOCOL|TOROW|MUNIT|MMULT|MINVERSE|FREQUENCY|CZĘSTOŚĆ|TEXTSPLIT|SORTBY|PODZIEL\.TEKST|SORTUJ\.WEDŁUG|WYBIERZ\.KOLUMNY|WYBIERZ\.WIERSZE)\s*\(/i;

export class Evaluator {
  private memo = new Map<string, Val>();
  private stack = new Set<string>();
  private asts = new Map<string, Node | Err>();
  private spills = new Map<number, Map<string, Val>>();
  private building = new Set<number>();
  private arrayAnchors = new Map<number, Map<string, {blocked:boolean; dims:[number,number] | null; first?:Val}>>();
  private spillFallback = new Map<number, Map<string, Val>>();
  private spillTrace = new Map<number, {
    anchor:string;
    provisional:Map<string,Map<string,Val>>;
    dependencies:Map<string,Set<string>>;
  }>();
  private nameAsts = new Map<string, Node>();
  private activeNames = new Set<string>();
  private scope: Map<string, Val | Val[][]>[] = [];
  constructor(private wb: Workbook) {}

  /** Wyniki tablicowe rozlewane atomowo; ponawiamy tylko odczyty zależne od
   * dzieci, których wynik nie był jeszcze dostępny w bieżącym przebiegu. */
  spillOf(si: number): Map<string, Val> {
    const existing = this.spills.get(si);
    if (existing) return existing;
    const sh = this.wb.sheets[si];
    const keys = Object.keys(sh.cells).filter(k=>ARRAY_FN.test(sh.cells[k].f ?? ''));
    keys.sort((a,b)=>{const [ar,ac]=a.split(',').map(Number),[br,bc]=b.split(',').map(Number);return ar-br||ac-bc;});
    const same=(a:Val,b:Val)=>a===b||(isErr(a)&&isErr(b)&&a.code===b.code);
    let m = new Map<string,Val>();
    let prior = new Map<string,Val>();
    this.building.add(si);
    try {
      // A forward dependency may require another pass. Most sheets need just
      // one; bound the work and report an error rather than keep stale numbers.
      const limit=Math.min(keys.length+1,16);
      for(let pass=0;pass<limit;pass++){
        m=new Map();this.spills.set(si,m);
        const anchors=new Map<string,{blocked:boolean;dims:[number,number]|null;first?:Val}>();
        this.arrayAnchors.set(si,anchors);
        this.spillFallback.set(si,prior);
        const trace={anchor:'',provisional:new Map<string,Map<string,Val>>(),dependencies:new Map<string,Set<string>>()};
        this.spillTrace.set(si,trace);
        const owners=new Map<string,string>();
        for(const k of keys){
          trace.anchor=k;
          trace.provisional.set(k,new Map());
          trace.dependencies.set(k,new Set());
          const cell=sh.cells[k],[r0,c0]=k.split(',').map(Number);
          try{
            const out=this.ev(parseFormula(cell.f!),si);
            if(!Array.isArray(out)||!out.length||!out[0]?.length)continue;
            const h=out.length,w=out[0].length;
            if(h===1&&w===1){anchors.set(k,{blocked:false,dims:null,first:out[0][0]});continue;}
            const r2=r0+h-1,c2=c0+w-1;
            let blocked=r0<0||c0<0||r2>=1048576||c2>=16384||
              sh.merges.some(x=>x.r1<=r2&&x.r2>=r0&&x.c1<=c2&&x.c2>=c0);
            for(let i=0;!blocked&&i<h;i++)for(let j=0;j<w;j++){
              if(!i&&!j)continue;
              const dest=`${r0+i},${c0+j}`,other=sh.cells[dest];
              if(m.has(dest)||other?.v!==undefined||other?.f!==undefined){blocked=true;break;}
            }
            if(blocked){anchors.set(k,{blocked:true,dims:null});continue;}
            anchors.set(k,{blocked:false,dims:[h,w],first:out[0][0]});
            out.forEach((row,i)=>row.forEach((v,j)=>{if(i||j){const dest=`${r0+i},${c0+j}`;m.set(dest,v);owners.set(dest,k);}}));
          }catch{ /* scalar evaluation reports the formula error */ }
        }
        trace.anchor='';
        const unstable=new Set<string>();
        for(const [anchor,reads] of trace.provisional){
          for(const [coord,value] of reads){
            if(!same(value,m.get(coord)??null)){unstable.add(anchor);break;}
          }
        }
        if(!unstable.size)break;
        if(pass+1===limit){
          // Do not export inconsistent caches after exhausting the bound.
          // Preserve unrelated arrays; propagate the failure through actual
          // references to affected anchors and their spill children.
          let changed=true;
          while(changed){
            changed=false;
            for(const [anchor,deps] of trace.dependencies){
              if(unstable.has(anchor))continue;
              for(const coord of deps){
                if(unstable.has(owners.get(coord)??coord)){unstable.add(anchor);changed=true;break;}
              }
            }
          }
          for(const [coord,owner] of owners)if(unstable.has(owner))m.delete(coord);
          for(const anchor of unstable)anchors.set(anchor,{blocked:false,dims:null,first:new Err('#BŁĄD!')});
          break;
        }
        prior=m;
      }
    } finally {
      this.spillTrace.delete(si);
      this.spillFallback.delete(si);
      this.building.delete(si);
    }
    return m;
  }

  private sheetIdx(name: string | undefined, cur: number): number {
    if (!name) return cur;
    const i = this.wb.sheets.findIndex((s) => s.name.toLowerCase() === name.toLowerCase());
    return i;
  }

  value(si: number, r: number, c: number): Val {
    const k = `${si}:${r},${c}`;
    if (this.memo.has(k)) return this.memo.get(k)!;
    const cell = getCell(this.wb.sheets[si], r, c);
    const coord=`${r},${c}`,trace=this.spillTrace.get(si);
    const deps=trace?.dependencies.get(trace.anchor);
    if(cell?.f!==undefined&&ARRAY_FN.test(cell.f)){
      deps?.add(coord);
      if(!this.building.has(si))this.spillOf(si);
      const result=this.arrayAnchors.get(si)?.get(coord);
      if(result?.blocked)return new Err('#ROZLANIE!');
      if(result?.first!==undefined){
        const first=result.first;
        if((first as unknown) instanceof Lambda)return new Err('#ARG!');
        if(isErr(first)&&first.code==='#NAZWA?'&&cell.v!==undefined)return cell.v;
        return typeof first==='number'?finiteResult(first):first;
      }
    }
    let v: Val;
    if (!cell || (cell.f === undefined && cell.v === undefined)) {
      const current=this.spillOf(si);
      const present=current.has(coord);
      v=present?current.get(coord)!:(this.spillFallback.get(si)?.get(coord)??null);
      deps?.add(coord);
      if(!present){
        const reads=trace?.provisional.get(trace.anchor);
        if(reads&&!reads.has(coord))reads.set(coord,v);
      }
    }
    else if (cell.f !== undefined) {
      if (this.stack.has(k)) return new Err('#CYKL!');
      this.stack.add(k);
      const savedScope = this.scope; this.scope = [];
      try {
        let ast = this.asts.get(cell.f);
        if (!ast) { try { ast = parseFormula(cell.f); } catch (e) { ast = e instanceof Err ? e : new Err('#BŁĄD!'); } this.asts.set(cell.f, ast); }
        v = isErr(ast) ? ast : this.scalar(this.ev(ast, si));
        if ((v as unknown) instanceof Lambda) v = new Err('#ARG!');
      } catch (e) { v = e instanceof Err ? e : new Err('#BŁĄD!'); }
      this.scope = savedScope;
      // nieobsługiwana funkcja z pliku: pokaż wartość zapisaną w pliku (cache)
      if (isErr(v) && v.code === '#NAZWA?' && cell.v !== undefined) v = cell.v;
      this.stack.delete(k);
    } else v = cell.v ?? null;
    if (typeof v === 'number') v = finiteResult(v);
    // Values evaluated while a spill map is incomplete are provisional.
    if(!this.building.size)this.memo.set(k, v);
    return v;
  }

  /** Rozmiar [wiersze, kolumny] wyniku tablicowego formuły w komórce (lub null). */
  arrayDims(si: number, r: number, c: number): [number, number] | null {
    this.spillOf(si);
    return this.arrayAnchors.get(si)?.get(`${r},${c}`)?.dims ?? null;
  }

  private lookup(k: string): Val | Val[][] | undefined {
    for (let i = this.scope.length - 1; i >= 0; i--) { const v = this.scope[i].get(k); if (v !== undefined) return v; }
    return undefined;
  }
  private invoke(lam: Lambda, vals: (Val | Val[][])[], si: number): Val | Val[][] {
    if (vals.length !== lam.params.length) return new Err('#ARG!');
    if (this.scope.length > 200) return new Err('#CYKL!');
    const frame = new Map<string, Val | Val[][]>();
    lam.params.forEach((p, i) => frame.set(p, vals[i]));
    this.scope.push(frame);
    try { return this.ev(lam.body, si); } finally { this.scope.pop(); }
  }

  private scalar(v: Val | Val[][]): Val {
    if (Array.isArray(v)) return v[0]?.[0] ?? null;
    return v;
  }

  private ev(n: Node, si: number): Val | Val[][] {
    switch (n.t) {
      case 'badref': return new Err('#ADR!');
      case 'omitted': return null;
      case 'num': return finiteResult(n.v);
      case 'str': case 'bool': return n.v;
      case 'val' as never: return (n as unknown as { v: Val }).v;
      case 'name': {
        for (let i = this.scope.length - 1; i >= 0; i--) { const sv = this.scope[i].get(n.name.toLowerCase()); if (sv !== undefined) return sv; }
        const d = this.wb.names?.find((x) => x.name.toLowerCase() === n.name.toLowerCase());
        if (!d) return new Err('#NAZWA?');
        let nd = this.nameAsts.get(d.ref);
        if (!nd) { try { nd = parseFormula(d.ref); } catch { nd = new Err('#ADR!') as unknown as Node; } this.nameAsts.set(d.ref, nd); }
        if (nd instanceof Err) return nd;
        const key = si + ':' + d.name.toLowerCase();
        if (this.activeNames.has(key) || this.activeNames.size >= 256) return new Err('#CYKL!');
        this.activeNames.add(key);
        try { return this.ev(nd, si); }
        finally { this.activeNames.delete(key); }
      }
      case 'ref': {
        const s = this.sheetIdx(n.sheet, si);
        if (s < 0) return new Err('#ADR!');
        return this.value(s, n.r, n.c);
      }
      case 'range': {
        const s = this.sheetIdx(n.sheet, si);
        if (s < 0) return new Err('#ADR!');
        const size = (n.r2 - n.r1 + 1) * (n.c2 - n.c1 + 1);
        if (!Number.isSafeInteger(size) || size > 2097152 || ![n.r1,n.r2,n.c1,n.c2].every(Number.isSafeInteger)) return new Err('#ADR!');
        const rows: Val[][] = [];
        for (let r = n.r1; r <= n.r2; r++) {
          const row: Val[] = [];
          for (let c = n.c1; c <= n.c2; c++) row.push(this.value(s, r, c));
          rows.push(row);
        }
        return rows;
      }
      case 'un': { const a = this.num(this.ev(n.a, si)); return isErr(a) ? a : -a; }
      case 'pct': { const a = this.num(this.ev(n.a, si)); return isErr(a) ? a : a / 100; }
      case 'bin': {
        const ra = this.ev(n.a, si), rb = this.ev(n.b, si);
        if ((Array.isArray(ra) && (ra.length > 1 || ra[0].length > 1)) || (Array.isArray(rb) && (rb.length > 1 || rb[0].length > 1))) {
          const A = Array.isArray(ra) ? ra : [[ra]], B = Array.isArray(rb) ? rb : [[rb]];
          const R = Math.max(A.length, B.length), C = Math.max(A[0].length, B[0].length);
          if (R * C > 2097152) return new Err('#LICZBA!');
          const at = (M: Val[][], i: number, j: number) => M[M.length === 1 ? 0 : i]?.[M[0].length === 1 ? 0 : j] ?? null;
          return Array.from({ length: R }, (_, i) => Array.from({ length: C }, (_, j) => this.scalar(this.ev({ t: 'bin', op: n.op, a: { t: 'val', v: at(A, i, j) }, b: { t: 'val', v: at(B, i, j) } } as unknown as Node, si))));
        }
        const a = this.scalar(ra), b = this.scalar(rb);
        if (isErr(a)) return a;
        if (isErr(b)) return b;
        if (n.op === '&') return this.str(a) + this.str(b);
        if (['=', '<>', '<', '>', '<=', '>='].includes(n.op)) return compare(a, b, n.op);
        const x = this.num(a), y = this.num(b);
        if (isErr(x)) return x;
        if (isErr(y)) return y;
        switch (n.op) {
          case '+': return finiteResult(x + y);
          case '-': return finiteResult(x - y);
          case '*': return finiteResult(x * y);
          case '/': return y === 0 ? new Err('#DZIEL/0!') : finiteResult(x / y);
          case '^': { const r = Math.pow(x, y); return Number.isFinite(r) ? r : new Err('#LICZBA!'); }
        }
        return new Err('#BŁĄD!');
      }
      case 'fn': {
        const result = this.call(n.name, n.args, si);
        return typeof result === 'number' ? finiteResult(result) : result;
      }
    }
  }

  num(v: Val | Val[][]): number | Err {
    const s = this.scalar(v);
    if (isErr(s)) return s;
    if (s === null || s === '') return 0;
    if (typeof s === 'number') return finiteResult(s);
    if (typeof s === 'boolean') return s ? 1 : 0;
    const n = Number(String(s).replace(',', '.'));
    return Number.isNaN(n) ? new Err('#ARG!') : finiteResult(n);
  }
  str(v: Val): string {
    if (v === null) return '';
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    return String(v);
  }
  private flat(args: Node[], si: number, onlyNumbers: boolean): (number | Err)[] {
    const out: (number | Err)[] = [];
    for (const a of args) {
      const v = this.ev(a, si);
      if (Array.isArray(v)) {
        for (const row of v) for (const x of row) {
          if (isErr(x)) out.push(x);
          else if (typeof x === 'number') out.push(x);
          else if (!onlyNumbers && typeof x === 'boolean') out.push(x ? 1 : 0);
        }
      } else if (isErr(v)) out.push(v);
      else if (v !== null && v !== '') { const n = this.num(v); if (!isErr(n) || !onlyNumbers) out.push(n); }
    }
    return out;
  }
  /** Resolve workbook names that denote real rectangular references. LET
   * variables and computed names must retain their normal evaluation semantics. */
  private conditionalRef(node:Node):Node {
    const seen=new Set<string>();
    while(node.t==='name'){
      const key=node.name.toLowerCase();
      if(this.lookup(key)!==undefined)return node;
      const def=this.wb.names?.find(x=>x.name.toLowerCase()===key);
      if(!def||seen.has(key)||seen.size>=256)return node;
      seen.add(key);
      try{node=parseFormula(def.ref);}catch{return node;}
    }
    return node;
  }
  private invalidConditionalRef(node:Node,si:number):boolean {
    const a=this.conditionalRef(node);
    return a.t==='badref'||((a.t==='ref'||a.t==='range')&&
      (this.sheetIdx(a.sheet,si)<0||(a.t==='range'&&(a.r2-a.r1+1)*(a.c2-a.c1+1)>2097152)));
  }
  private cells(a: Node, si: number): Val[] {
    const v = this.ev(a, si);
    return Array.isArray(v) ? v.flat() : [v];
  }

  private joinText(nodes: Node[], si: number, separator = '', skip = false): Val {
    let output = '', first = true;
    for (const node of nodes) for (const value of this.cells(node, si)) {
      if (isErr(value)) return value;
      if (skip && (value === null || value === '')) continue;
      const text = this.str(value);
      if (output.length + text.length + (first ? 0 : separator.length) > 32767) return new Err('#ARG!');
      output += (first ? '' : separator) + text;
      first = false;
    }
    return output;
  }
  private call(name: string, args: Node[], si: number): Val | Val[][] {
    const nums = () => this.flat(args, si, true);
    const firstErr = (xs: (number | Err)[]) => xs.find(isErr) as Err | undefined;
    const arg = (i: number): Val => this.scalar(this.ev(args[i], si));
    const n = (i: number, d = 0): number | Err => (args[i] ? this.num(this.ev(args[i], si)) : d);
    if (this.scope.length) {
      const lam = this.lookup(name.toLowerCase());
      if (lam instanceof Lambda) return this.invoke(lam, args.map((a) => this.ev(a, si)), si);
    }
    switch (name) {
      case 'LAMBDA': {
        if (!args.length) return new Err('#ARG!');
        const ps: string[] = [];
        for (const a of args.slice(0, -1)) {
          if (a.t !== 'name') return new Err('#ARG!');
          const param = a.name.toLowerCase();
          if (ps.includes(param)) return new Err('#ARG!');
          ps.push(param);
        }
        return new Lambda(ps, args[args.length - 1]) as unknown as Val;
      }
      case '@CALL': {
        const lam = this.ev(args[0], si);
        if (isErr(lam)) return lam;
        if (!(lam instanceof Lambda)) return new Err('#NAZWA?');
        return this.invoke(lam, args.slice(1).map((a) => this.ev(a, si)), si);
      }
      case 'MAP': case 'SCAN': case 'BYROW': case 'BYCOL': case 'REDUCE': case 'MAKEARRAY': {
        const lam = this.ev(args[args.length - 1], si);
        if (isErr(lam)) return lam;
        if (!(lam instanceof Lambda)) return new Err('#ARG!');
        if ((name === 'BYROW' || name === 'BYCOL') && (args.length !== 2 || lam.params.length !== 1)) return new Err('#ARG!');
        const M = (a: Node): Val[][] => { const v = this.ev(a, si); return Array.isArray(v) ? v : [[v]]; };
        const sc = (v: Val | Val[][]): Val => this.scalar(v);
        if (name === 'MAP') {
          const arrs = args.slice(0, -1).map(M); if (!arrs.length) return new Err('#ARG!');
          return arrs[0].map((row, i) => row.map((_, j) => sc(this.invoke(lam, arrs.map((m) => m[i]?.[j] ?? null), si))));
        }
        if (name === 'BYROW') return M(args[0]).map((row) => [sc(this.invoke(lam, [[row]], si))]);
        if (name === 'BYCOL') { const m = M(args[0]); return [m[0].map((_, j) => sc(this.invoke(lam, [m.map((r) => [r[j]])], si)))]; }
        if (name === 'MAKEARRAY') {
          if (args.length !== 3 || lam.params.length !== 2) return new Err('#ARG!');
          const R = this.num(this.ev(args[0], si)), C = this.num(this.ev(args[1], si));
          if (isErr(R)) return R;
          if (isErr(C)) return C;
          if (!Number.isInteger(R) || !Number.isInteger(C) || R < 1 || C < 1 || R * C > 100000) return new Err('#ARG!');
          return Array.from({ length: R }, (_, i) => Array.from({ length: C }, (_, j) => sc(this.invoke(lam, [i + 1, j + 1], si))));
        }
        // REDUCE / SCAN: (początek; tablica; funkcja)
        if (args.length !== 3) return new Err('#ARG!');
        let acc = sc(this.ev(args[0], si));
        const m = M(args[1]);
        if (name === 'REDUCE') { for (const v of m.flat()) { acc = sc(this.invoke(lam, [acc, v], si)); if (isErr(acc)) return acc; } return acc; }
        return m.map((row) => row.map((v) => (acc = sc(this.invoke(lam, [acc, v], si)))));
      }
      case 'LET': {
        if (args.length < 3 || args.length % 2 === 0) return new Err('#ARG!');
        const frame = new Map<string, Val | Val[][]>();
        this.scope.push(frame);
        try {
          for (let i = 0; i + 1 < args.length; i += 2) {
            const nm = args[i];
            if (nm.t !== 'name') return new Err('#ARG!');
            frame.set(nm.name.toLowerCase(), this.ev(args[i + 1], si));
          }
          return this.ev(args[args.length - 1], si);
        } finally { this.scope.pop(); }
      }
      case 'SUM': { const x = nums(); return firstErr(x) ?? (x as number[]).reduce((a, b) => a + b, 0); }
      case 'AVERAGE': { const x = nums(); return firstErr(x) ?? (x.length ? (x as number[]).reduce((a, b) => a + b, 0) / x.length : new Err('#DZIEL/0!')); }
      case 'MIN': { const x = nums(); return firstErr(x) ?? (x.length ? (x as number[]).reduce((a,b) => Math.min(a,b)) : 0); }
      case 'MAX': { const x = nums(); return firstErr(x) ?? (x.length ? (x as number[]).reduce((a,b) => Math.max(a,b)) : 0); }
      case 'MEDIAN': {
        const x = nums(); const e = firstErr(x); if (e) return e;
        if (!x.length) return new Err('#LICZBA!');
        const s = [...(x as number[])].sort((a, b) => a - b), m = s.length >> 1;
        return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
      }
      case 'COUNT': {
        let count = 0;
        for (const a of args) {
          const value = this.ev(a, si);
          if (Array.isArray(value)) {
            for (const row of value) for (const v of row) if (typeof v === 'number') count++;
          } else if (typeof value === 'number') count++;
          else if (a.t !== 'ref' && a.t !== 'range' && a.t !== 'name' && value !== null && value !== '' && !isErr(value) && !isErr(this.num(value))) count++;
        }
        return count;
      }
      case 'COUNTA': { let k = 0; for (const a of args) for (const v of this.cells(a, si)) if (v !== null) k++; return k; }
      case 'COUNTBLANK': { let k = 0; for (const a of args) for (const v of this.cells(a, si)) if (v === null || v === '') k++; return k; }
      case 'IF': {
        const c = arg(0); if (isErr(c)) return c;
        const t = this.truthy(c);
        const pick = t ? args[1] : args[2];
        return pick ? this.scalar(this.ev(pick, si)) : t;
      }
      case 'IFERROR': { const v = arg(0); return isErr(v) ? arg(1) : v; }
      case 'AND': case 'OR': {
        const vs = args.flatMap((a) => this.cells(a, si)).filter((v) => v !== null && v !== '');
        const e = vs.find(isErr); if (e) return e as Err;
        const bs = vs.map((v) => this.truthy(v));
        return name === 'AND' ? bs.every(Boolean) : bs.some(Boolean);
      }
      case 'NOT': { const v = arg(0); return isErr(v) ? v : !this.truthy(v); }
      case 'ROUND': case 'ROUNDUP': case 'ROUNDDOWN': {
        const x = n(0), d = n(1, 0);
        if (isErr(x)) return x; if (isErr(d)) return d;
        return roundDecimal(x, d, name);
      }
      case 'ABS': { const x = n(0); return isErr(x) ? x : Math.abs(x); }
      case 'INT': { const x = n(0); return isErr(x) ? x : Math.floor(x); }
      case 'SQRT': { const x = n(0); return isErr(x) ? x : x < 0 ? new Err('#LICZBA!') : Math.sqrt(x); }
      case 'POWER': { if (args.length !== 2) return new Err('#ARG!'); const x = n(0), y = n(1); return isErr(x) ? x : isErr(y) ? y : finiteResult(Math.pow(x, y)); }
      case 'QUOTIENT': {
        const x = n(0), y = n(1);
        if (isErr(x)) return x;
        if (isErr(y)) return y;
        return y === 0 ? new Err('#DZIEL/0!') : finiteResult(Math.trunc(x / y) || 0);
      }
      case 'MOD': {
        const x = n(0), y = n(1);
        if (isErr(x)) return x;
        if (isErr(y)) return y;
        if (y === 0) return new Err('#DZIEL/0!');
        // IEEE remainder avoids overflowing the intermediate quotient or product.
        const rem = x % y;
        return finiteResult(rem === 0 ? 0 : (rem < 0) !== (y < 0) ? rem + y : rem);
      }
      case 'PI': return Math.PI;
      case 'TODAY': { const d = new Date(); return Math.floor((Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) / 86400000) + 25569); }
      case 'NOW': return Date.now() / 86400000 + 25569;
      case 'LEN': case 'UPPER': case 'LOWER': case 'TRIM':
      case 'LEFT': case 'RIGHT': case 'MID': {
        if (!args.length || (name === 'MID' && args.length < 3)) return new Err('#ARG!');
        const value = arg(0);
        if (isErr(value)) return value;
        const text = this.str(value);
        if (name === 'LEN') return text.length;
        if (name === 'UPPER') return text.toUpperCase();
        if (name === 'LOWER') return text.toLowerCase();
        if (name === 'TRIM') return text.replace(/ +/g, ' ').replace(/^ | $/g, '');
        const start = name === 'MID' ? n(1) : 1, count = n(name === 'MID' ? 2 : 1, 1);
        if (isErr(start)) return start;
        if (isErr(count)) return count;
        if (start < 1 || count < 0) return new Err('#ARG!');
        const size = Math.trunc(count);
        if (name === 'RIGHT') return size ? text.slice(-size) : '';
        const offset = Math.trunc(start) - 1;
        return text.slice(offset, offset + size);
      }
      case 'CONCAT': case 'CONCATENATE': return this.joinText(args, si);
      case 'SUMIF': case 'COUNTIF': case 'AVERAGEIF': {
        if (args.length<2||args.length>(name==='COUNTIF'?2:3))return new Err('#ARG!');
        if(this.invalidConditionalRef(args[0],si)||(args[2]&&this.invalidConditionalRef(args[2],si)))return new Err('#ADR!');
        const rng = this.cells(args[0], si);
        const condition = arg(1);
        if (isErr(condition)) return condition;
        const test = criterion(condition);
        let sumRng = rng;
        if (name !== 'COUNTIF' && args[2]) {
          const a = this.conditionalRef(args[0]), b = this.conditionalRef(args[2]);
          if ((a.t === 'ref' || a.t === 'range') && (b.t === 'ref' || b.t === 'range')) {
            const rows = a.t === 'range' ? a.r2-a.r1+1 : 1, cols = a.t === 'range' ? a.c2-a.c1+1 : 1;
            const r1 = b.t === 'range' ? b.r1 : b.r, c1 = b.t === 'range' ? b.c1 : b.c;
            const r2 = r1+rows-1, c2 = c1+cols-1;
            if (r2 >= 1048576 || c2 >= 16384 || this.sheetIdx(a.sheet,si)<0 || this.sheetIdx(b.sheet,si)<0) return new Err('#ADR!');
            sumRng = this.cells({t:'range',sheet:b.sheet,r1,c1,r2,c2},si);
          } else sumRng = this.cells(b,si);
        }
        let s = 0, k = 0;
        for (let i = 0; i < rng.length; i++) {
          if (!test(rng[i])) continue;
          if (name === 'COUNTIF') { k++; continue; }
          const x = sumRng[i];
          if (isErr(x)) return x;
          if (typeof x === 'number') { s += x; k++; }
        }
        return name === 'COUNTIF' ? k : name === 'SUMIF' ? s : k ? s / k : new Err('#DZIEL/0!');
      }
      case 'VLOOKUP': case 'HLOOKUP': {
        if (args.length < 3 || args.length > 4) return new Err('#ARG!');
        const key = arg(0), table = this.ev(args[1], si), index = n(2), approximate = args[3] ? arg(3) : true;
        if (isErr(key)) return key;
        if (isErr(table)) return table;
        if (isErr(index)) return index;
        if (isErr(approximate)) return approximate;
        if (index < 1) return new Err('#ARG!');
        const grid = Array.isArray(table) ? table : [[table]];
        const vertical = name === 'VLOOKUP', offset = Math.trunc(index) - 1;
        if (offset >= (vertical ? grid[0]?.length ?? 0 : grid.length)) return new Err('#ADR!');
        const keys = vertical ? grid.map(row => row[0]) : grid[0] ?? [];
        const exact = !this.truthy(approximate);
        const matches = typeof key === 'string' && /[*?]|~~/.test(key) ? exactLookup(key) : (v: Val) => compare(v,key,'=');
        let at = -1;
        for (const [i,v] of keys.entries()) {
          if (isErr(v)) continue;
          if (exact) { if (matches(v)) { at = i; break; } }
          else if (typeof v === typeof key && compare(v,key,'<=')) at = i;
        }
        if (at < 0) return new Err('#N/D!');
        return (vertical ? grid[at][offset] : grid[offset][at]) ?? 0;
      }
      default: return this.call2(name, args, si);
    }
  }

  private call2(name: string, args: Node[], si: number): Val | Val[][] {
    const rng = (i: number): Val[][] => { const v = this.ev(args[i], si); return Array.isArray(v) ? v : [[v]]; };
    const flatNums = (i: number): number[] => rng(i).flat().filter((x): x is number => typeof x === 'number');
    const arg = (i: number): Val => this.scalar(this.ev(args[i], si));
    const n = (i: number, d = 0): number | Err => (args[i] ? this.num(this.ev(args[i], si)) : d);
    const bad = (...xs: (number | Err)[]) => xs.find(isErr) as Err | undefined;
    const NUM = (v: number) => (Number.isFinite(v) ? v : new Err('#LICZBA!'));
    const transpose = (matrix: Val[][]): Val[][] => (matrix[0] ?? []).map((_, j) => matrix.map(row => row[j]));
    const serialDate = (s: number) => new Date(Math.round((s - 25569) * 86400000));
    const toSerial = (y: number, m: number, d: number) => Math.round(Date.UTC(y, m - 1, d) / 86400000 + 25569);
    const matchAll = (start: number, target?: Val[][]): number[] | Err => {
      if (args.length < start + 2 || (args.length - start) % 2) return new Err('#ARG!');
      const ranges: Val[][] = [], tests: ((v: Val) => boolean)[] = [];
      for (let i = start; i < args.length; i += 2) {
        if(this.invalidConditionalRef(args[i],si))return new Err('#ADR!');
        const range = rng(i), condition = arg(i + 1);
        if (isErr(condition)) return condition;
        target ??= range;
        if (range.length !== target.length || range[0]?.length !== target[0]?.length) return new Err('#ARG!');
        ranges.push(range.flat());
        tests.push(criterion(condition));
      }
      const ok: number[] = [];
      for (let i = 0; i < ranges[0].length; i++) if (ranges.every((r,k) => tests[k](r[i]))) ok.push(i);
      return ok;
    };
    const isNa = (v: Val) => isErr(v) && v.code === '#N/D!';
    const sorted = (i: number): number[] | Err => { const values = rng(i).flat(); const error = values.find(isErr); return error ?? values.filter((v): v is number => typeof v === 'number').sort((a,b) => a-b); };
    const percentile = (xs: number[], p: number) => { if (!xs.length || p < 0 || p > 1) return new Err('#LICZBA!'); const k = (xs.length - 1) * p, f = Math.floor(k), c = Math.ceil(k); return xs[f] + (xs[c] - xs[f]) * (k - f); };
    const mean = (x: number[]) => x.reduce((a, b) => a + b, 0) / x.length;
    switch (name) {
      // ---- matematyczne
      case 'EXP': { const x = n(0); return isErr(x) ? x : NUM(Math.exp(x)); }
      case 'LN': { const x = n(0); return isErr(x) ? x : x <= 0 ? new Err('#LICZBA!') : Math.log(x); }
      case 'LOG': { const x = n(0), b = n(1, 10); return bad(x, b) ?? ((x as number) <= 0 || (b as number) <= 0 || b === 1 ? new Err('#LICZBA!') : Math.log(x as number) / Math.log(b as number)); }
      case 'LOG10': { const x = n(0); return isErr(x) ? x : x <= 0 ? new Err('#LICZBA!') : Math.log10(x); }
      case 'SINH': case 'COSH': case 'TANH': case 'ASINH': case 'ACOSH': case 'ATANH': case 'COT': case 'SEC': case 'CSC': case 'ACOT': case 'SQRTPI': {
        const x = n(0); if (isErr(x)) return x;
        if ((name === 'COT' || name === 'CSC') && !x) return new Err('#DZIEL/0!');
        const fn: Record<string, (v: number) => number> = {
          SINH: Math.sinh, COSH: Math.cosh, TANH: Math.tanh,
          ASINH: Math.asinh, ACOSH: Math.acosh, ATANH: Math.atanh,
          COT: v => 1 / Math.tan(v), SEC: v => 1 / Math.cos(v), CSC: v => 1 / Math.sin(v),
          ACOT: v => Math.atan2(1, v), SQRTPI: v => Math.sqrt(v) * Math.sqrt(Math.PI)
        };
        return NUM(fn[name](x));
      }
      case 'BITAND': case 'BITOR': case 'BITXOR': case 'BITLSHIFT': case 'BITRSHIFT': {
        if (args.length !== 2) return new Err('#ARG!');
        const a = n(0), b = n(1);
        if (isErr(a)) return a;
        if (isErr(b)) return b;
        const max = 2 ** 48 - 1;
        if (!Number.isInteger(a) || a < 0 || a > max || !Number.isInteger(b)) return new Err('#LICZBA!');
        const lhs = BigInt(a);
        if (name === 'BITLSHIFT' || name === 'BITRSHIFT') {
          if (Math.abs(b) > 53) return new Err('#LICZBA!');
          const shift = BigInt(name === 'BITLSHIFT' ? b : -b);
          const result = shift >= 0n ? lhs << shift : lhs >> -shift;
          return result > BigInt(max) ? new Err('#LICZBA!') : Number(result);
        }
        if (b < 0 || b > max) return new Err('#LICZBA!');
        const rhs = BigInt(b);
        return Number(name === 'BITAND' ? lhs & rhs : name === 'BITOR' ? lhs | rhs : lhs ^ rhs);
      }
      case 'ACOTH': case 'COTH': case 'CSCH': case 'SECH': {
        if (args.length !== 1) return new Err('#ARG!');
        const x = n(0); if (isErr(x)) return x;
        if (name === 'ACOTH') return Math.abs(x) <= 1 ? new Err('#LICZBA!') : NUM(Math.atanh(1/x));
        const a = Math.abs(x);
        if (a >= 2**27) return new Err('#LICZBA!');
        if (name === 'COTH' || name === 'CSCH') {
          if (x === 0) return new Err('#DZIEL/0!');
          if (name === 'COTH') return NUM(1/Math.tanh(x));
          // expm1 avoids cancellation near zero; negative exponent avoids overflow.
          return NUM(Math.sign(x)*2*Math.exp(-a)/(-Math.expm1(-2*a)));
        }
        const t = Math.exp(-a);
        return NUM(2*t/(1+t*t));
      }
      case 'DELTA': case 'GESTEP': {
        const x = n(0), y = n(1);
        if (isErr(x)) return x;
        if (isErr(y)) return y;
        return Number(name === 'DELTA' ? x === y : x >= y);
      }
      case 'EFFECT': case 'NOMINAL': {
        const rate = n(0), periods = n(1);
        if (isErr(rate)) return rate;
        if (isErr(periods)) return periods;
        const k = Math.trunc(periods);
        if (rate <= 0 || k < 1) return new Err('#LICZBA!');
        return NUM(name === 'EFFECT' ? Math.expm1(k * Math.log1p(rate / k)) : k * Math.expm1(Math.log1p(rate) / k));
      }
      case 'SLN': case 'SYD': {
        const cost = n(0), residual = n(1), life = n(2);
        if (isErr(cost)) return cost;
        if (isErr(residual)) return residual;
        if (isErr(life)) return life;
        if (name === 'SLN') return life === 0 ? new Err('#DZIEL/0!') : NUM((cost - residual) / life);
        const period = n(3);
        if (isErr(period)) return period;
        if (period <= 0 || period > life) return new Err('#LICZBA!');
        return NUM((cost - residual) * 2 * (life - period + 1) / (life * (life + 1)));
      }
      case 'ISERR': { const v = arg(0); return isErr(v) && !isNa(v); }
      case 'ISNONTEXT': return typeof arg(0) !== 'string';
      case 'SIN': case 'COS': case 'TAN': case 'ASIN': case 'ACOS': case 'ATAN': case 'DEGREES': case 'RADIANS': {
        const x = n(0); if (isErr(x)) return x;
        const f: Record<string, (v: number) => number> = { SIN: Math.sin, COS: Math.cos, TAN: Math.tan, ASIN: Math.asin, ACOS: Math.acos, ATAN: Math.atan, DEGREES: (v) => v * (180 / Math.PI), RADIANS: (v) => v * (Math.PI / 180) };
        return NUM(f[name](x));
      }
      case 'ATAN2': { const x = n(0), y = n(1); if (isErr(x)) return x; if (isErr(y)) return y; return x === 0 && y === 0 ? new Err('#DZIEL/0!') : Math.atan2(y, x); }
      case 'SIGN': { const x = n(0); return isErr(x) ? x : Math.sign(x); }
      case 'TRUNC': { const x = n(0), d = n(1, 0); if (bad(x, d)) return bad(x, d)!; return roundDecimal(x as number, d as number, name); }
      case 'CEILING.MATH': case 'FLOOR.MATH': case 'CEILING.PRECISE': case 'ISO.CEILING': case 'FLOOR.PRECISE': {
        const mathVariant = name.endsWith('.MATH');
        if (args.length < 1 || args.length > (mathVariant ? 3 : 2)) return new Err('#ARG!');
        const x = n(0), significance = n(1,1), mode = n(2,0);
        if (isErr(x)) return x;
        if (isErr(significance)) return significance;
        if (isErr(mode)) return mode;
        const step = Math.abs(significance);
        if (!x || !step) return 0;
        const up = (!name.startsWith('FLOOR')) !== (mathVariant && x < 0 && mode !== 0);
        const ratio = x / step;
        // A step too small to represent at this magnitude cannot change x.
        if (!Number.isFinite(ratio) || Math.abs(ratio) >= 2**53) return x;
        if (ratio === 0) return up ? (x > 0 ? step : 0) : (x < 0 ? -step : 0);
        // Correct a near-integer binary division without swallowing tiny nonzero ratios.
        const nearest = Math.round(ratio);
        const q = nearest !== 0 && Math.abs(ratio-nearest) <= Math.min(0.125,2*Number.EPSILON*Math.abs(ratio)) ? nearest : ratio;
        const result = (up ? Math.ceil(q) : Math.floor(q))*step;
        return NUM(result || 0);
      }
      case 'CEILING': case 'FLOOR': case 'MROUND': {
        const x = n(0), sg = n(1, 1); if (bad(x, sg)) return bad(x, sg)!; if (sg === 0) return 0;
        const q = (x as number) / (sg as number);
        return (name === 'CEILING' ? Math.ceil(q - 1e-12) : name === 'FLOOR' ? Math.floor(q + 1e-12) : Math.round(q)) * (sg as number);
      }
      case 'EVEN': case 'ODD': { const x = n(0); if (isErr(x)) return x; const a = Math.ceil(Math.abs(x)); const r = name === 'EVEN' ? (a % 2 ? a + 1 : a) : (a % 2 ? a : a + 1); return Math.sign(x) * r || (name === 'EVEN' ? 0 : 1); }
      case 'FACT': { const x = n(0); if (isErr(x)) return x; if (x < 0 || x > 170) return new Err('#LICZBA!'); let r = 1; for (let i = 2; i <= Math.floor(x); i++) r *= i; return r; }
      case 'PERMUT': case 'PERMUTATIONA': {
        if (args.length !== 2) return new Err('#ARG!');
        const a = n(0), b = n(1);
        if (isErr(a)) return a;
        if (isErr(b)) return b;
        const total = Math.trunc(a), chosen = Math.trunc(b);
        if (a < 0 || b < 0 || !Number.isSafeInteger(total) || !Number.isSafeInteger(chosen)) return new Err('#LICZBA!');
        if (name === 'PERMUTATIONA') {
          if (total === 0 && chosen > 0) return new Err('#LICZBA!');
          return NUM(total ** chosen);
        }
        if (total <= 0 || chosen > total) return new Err('#LICZBA!');
        let result = 1;
        for (let i=0;i<chosen;i++) {
          result *= total-i;
          if (!Number.isFinite(result)) return new Err('#LICZBA!');
        }
        return result;
      }
      case 'MULTINOMIAL': {
        if (!args.length) return new Err('#ARG!');
        const values: (number|Err)[] = [];
        for (const a of args) {
          const v=this.ev(a,si);
          if(Array.isArray(v)){
            for(const cell of v.flat())if(typeof cell==='number'||isErr(cell))values.push(cell);
          }else values.push(this.num(v));
        }
        const error = values.find(isErr); if (error) return error;
        if (!values.length) return new Err('#ARG!');
        let sum = 0, result = 1;
        for (const raw of values as number[]) {
          const value = Math.trunc(raw);
          if (raw < 0 || !Number.isSafeInteger(value) || !Number.isSafeInteger(sum+value)) return new Err('#LICZBA!');
          const k=Math.min(sum,value), total=sum+value;
          for(let i=1;i<=k;i++){
            result *= (total-k+i)/i;
            if(!Number.isFinite(result))return new Err('#LICZBA!');
          }
          sum=total;
        }
        return Math.round(result);
      }
      case 'COMBINA': {
        if (args.length !== 2) return new Err('#ARG!');
        const a = n(0), b = n(1);
        if (isErr(a)) return a;
        if (isErr(b)) return b;
        const total = Math.trunc(a), chosen = Math.trunc(b);
        if (a < 0 || b < 0 || !Number.isSafeInteger(total) || !Number.isSafeInteger(chosen) || chosen > total) return new Err('#LICZBA!');
        if (!chosen) return 1;
        const top = total + chosen - 1;
        if (!Number.isSafeInteger(top)) return new Err('#LICZBA!');
        const k = Math.min(chosen,total-1);
        let result=1;
        for (let i=1;i<=k;i++) {
          result *= (top-k+i)/i;
          if (!Number.isFinite(result)) return new Err('#LICZBA!');
        }
        return Math.round(result);
      }
      case 'COMBIN': {
        if (args.length !== 2) return new Err('#ARG!');
        const a = n(0), b = n(1);
        if (isErr(a)) return a;
        if (isErr(b)) return b;
        const total = Math.trunc(a), chosen = Math.trunc(b);
        if (a < 0 || b < 0 || !Number.isSafeInteger(total) || !Number.isSafeInteger(chosen) || chosen > total) return new Err('#LICZBA!');
        const k = Math.min(chosen,total-chosen);
        let result = 1;
        for (let i=1;i<=k;i++) {
          result *= (total-k+i)/i;
          if (!Number.isFinite(result)) return new Err('#LICZBA!');
        }
        return Math.round(result);
      }
      case 'FACTDOUBLE': {
        if (args.length !== 1) return new Err('#ARG!');
        const x = n(0);
        if (isErr(x)) return x;
        if (x < 0 || x > 400) return new Err('#LICZBA!');
        let result = 1;
        for (let i=Math.trunc(x);i>1;i-=2) {
          result *= i;
          if (!Number.isFinite(result)) return new Err('#LICZBA!');
        }
        return result;
      }
      case 'GCD': case 'LCM': {
        const values = args.flatMap((_, i) => rng(i).flat()); const error = values.find(isErr); if (error) return error;
        const xs = values.filter((v): v is number => typeof v === 'number').map(Math.floor);
        if (!xs.length || xs.some(v => v < 0 || !Number.isSafeInteger(v))) return new Err('#LICZBA!');
        const g = (a: number, b: number): number => (b ? g(b, a % b) : a);
        if(name==='GCD')return xs.reduce(g);
        if(xs.includes(0))return 0;
        let result=1;
        for(const v of xs){result=(result/g(result,v))*v;if(!Number.isSafeInteger(result))return new Err('#LICZBA!');}
        return result;
      }
      case 'PRODUCT': { const x = this.flat(args, si, true); return x.find(isErr) ?? (x as number[]).reduce((a, b) => a * b, 1); }
      case 'GEOMEAN': case 'HARMEAN': case 'AVEDEV': {
        const raw = this.flat(args, si, true);
        const error = raw.find(isErr); if (error) return error;
        const values = raw as number[];
        if (!values.length) return new Err('#DZIEL/0!');
        if (name === 'AVEDEV') {
          const avg = mean(values);
          return NUM(mean(values.map(v => Math.abs(v-avg))));
        }
        if (values.some(v => v <= 0)) return new Err('#LICZBA!');
        return NUM(name === 'GEOMEAN' ? Math.exp(mean(values.map(Math.log))) : 1/mean(values.map(v => 1/v)));
      }
      case 'SUMSQ': { const x = this.flat(args, si, true); return x.find(isErr) ?? (x as number[]).reduce((a, b) => a + b * b, 0); }
      case 'SERIESSUM': {
        if (args.length !== 4) return new Err('#ARG!');
        const x = arg(0), initial = arg(1), step = arg(2);
        if (isErr(x)) return x;
        if (isErr(initial)) return initial;
        if (isErr(step)) return step;
        if (typeof x !== 'number' || typeof initial !== 'number' || typeof step !== 'number') return new Err('#ARG!');
        const coefficients = rng(3).flat();
        const error = coefficients.find(isErr); if (error) return error;
        if (!coefficients.length || coefficients.some(c => typeof c !== 'number')) return new Err('#ARG!');
        let sum = 0;
        for (let i=0;i<coefficients.length;i++) {
          const term = (coefficients[i] as number)*Math.pow(x,initial+i*step);
          if (!Number.isFinite(term)) return new Err('#LICZBA!');
          sum += term;
          if (!Number.isFinite(sum)) return new Err('#LICZBA!');
        }
        return sum;
      }
      case 'SUMPRODUCT': {
        const grids = args.map((_, i) => rng(i));
        if (!grids.length || grids.some(g => g.length !== grids[0].length || g[0]?.length !== grids[0][0]?.length)) return new Err('#ARG!');
        const arrs = grids.map(g => g.flat()); const len = arrs[0].length;
        let s = 0; for (let i = 0; i < len; i++) { let p = 1; for (const a of arrs) { const v = a[i]; if (isErr(v)) return v; p *= typeof v === 'number' ? v : 0; } s += p; } return s;
      }
      case 'RAND': return Math.random();
      case 'RANDBETWEEN': { const a = n(0), b = n(1); if (isErr(a)) return a; if (isErr(b)) return b; const lo = Math.ceil(a), hi = Math.floor(b); if (!Number.isSafeInteger(lo) || !Number.isSafeInteger(hi) || lo > hi || !Number.isSafeInteger(hi - lo + 1)) return new Err('#LICZBA!'); return lo + Math.floor(Math.random() * (hi - lo + 1)); }
      // ---- statystyka
      case 'FREQUENCY': {
        if(args.length!==2)return new Err('#ARG!');
        const data=this.cells(args[0],si), rawBins=this.cells(args[1],si);
        const error=[data.find(isErr),rawBins.find(isErr)].find(isErr);if(error)return error;
        const bins=rawBins.filter((v):v is number=>typeof v==='number');
        if(bins.length>=1048576)return new Err('#LICZBA!');
        const sorted=bins.map((value,index)=>({value,index})).sort((a,b)=>a.value-b.value||a.index-b.index);
        const counts=Array(bins.length+1).fill(0) as number[];
        for(const v of data){
          if(typeof v!=='number')continue;
          let lo=0,hi=sorted.length;
          while(lo<hi){const mid=(lo+hi)>>>1;if(sorted[mid].value<v)lo=mid+1;else hi=mid;}
          counts[lo===sorted.length?bins.length:sorted[lo].index]++;
        }
        return counts.map(v=>[v]);
      }
      case 'LARGE': case 'SMALL': { const rank = n(1); if (isErr(rank)) return rank; const x = sorted(0); if (isErr(x)) return x; const k = Math.trunc(rank); if (k < 1 || k > x.length) return new Err('#LICZBA!'); return name === 'LARGE' ? x[x.length - k] : x[k - 1]; }
      case 'RANK.AVG': {
        if(args.length<2||args.length>3)return new Err('#ARG!');
        const v=n(0);if(isErr(v))return v;
        const x=sorted(1);if(isErr(x))return x;
        const order=n(2,0);if(isErr(order))return order;
        const ties=x.filter(y=>y===v).length;if(!ties)return new Err('#N/D!');
        const ahead=x.filter(y=>order!==0?y<v:y>v).length;
        return ahead+(ties+1)/2;
      }
      case 'RANK': { const v = n(0); if (isErr(v)) return v; const x = sorted(1); if (isErr(x)) return x; const order = args[2] ? arg(2) : false; if (isErr(order)) return order; const asc = this.truthy(order); if (!x.includes(v)) return new Err('#N/D!'); return (asc ? x.filter((y) => y < v) : x.filter((y) => y > v)).length + 1; }
      case 'STDEV': case 'STDEVP': case 'VAR': case 'VARP': {
        const x = this.flat(args, si, true); const error = x.find(isErr); if (error) return error; const xs = x as number[];
        const pop = name.endsWith('P'); if (xs.length < (pop ? 1 : 2)) return new Err('#DZIEL/0!');
        const m = mean(xs); const v = xs.reduce((a, b) => a + (b - m) ** 2, 0) / (xs.length - (pop ? 0 : 1));
        return name.startsWith('STDEV') ? Math.sqrt(v) : v;
      }
      case 'MODE': { const values = args.flatMap((_, i) => rng(i).flat()); const error = values.find(isErr); if (error) return error; const x = values.filter((v): v is number => typeof v === 'number'); const c = new Map<number, number>(); for (const v of x) c.set(v, (c.get(v) ?? 0) + 1); let best: number | null = null, bc = 1; for (const [v, k] of c) if (k > bc) { best = v; bc = k; } return best ?? new Err('#N/D!'); }
      case 'PERCENTILE.EXC': case 'QUARTILE.EXC': {
        if(args.length!==2)return new Err('#ARG!');
        const raw=n(1);if(isErr(raw))return raw;
        const p=name==='QUARTILE.EXC'?Math.trunc(raw)/4:raw;
        const x=sorted(0);if(isErr(x))return x;
        if(!x.length||p<=0||p>=1)return new Err('#LICZBA!');
        const rank=(x.length+1)*p;
        if(rank<1||rank>x.length)return new Err('#LICZBA!');
        const index=rank-1,lo=Math.floor(index),hi=Math.ceil(index);
        if(lo===hi)return x[lo];
        const fraction=index-lo;
        return NUM(x[lo]*(1-fraction)+x[hi]*fraction);
      }
      case 'PERCENTILE': { const p = n(1); if (isErr(p)) return p; const x = sorted(0); return isErr(x) ? x : percentile(x, p); }
      case 'QUARTILE': { const q = n(1); if (isErr(q)) return q; const x = sorted(0); return isErr(x) ? x : q < 0 || q > 4 ? new Err('#LICZBA!') : percentile(x, Math.floor(q) / 4); }
      case 'DEVSQ': case 'SKEW': case 'KURT': case 'TRIMMEAN': {
        const raw = this.flat(name === 'TRIMMEAN' ? args.slice(0,1) : args,si,true);
        const err = raw.find(isErr); if (err) return err;
        const values = raw as number[], count = values.length;
        if (!count) return new Err('#DZIEL/0!');
        if (name === 'TRIMMEAN') {
          const fraction = n(1); if (isErr(fraction)) return fraction;
          if (fraction < 0 || fraction >= 1) return new Err('#LICZBA!');
          const trim = Math.floor(count*fraction/2);
          return mean(values.sort((a,b)=>a-b).slice(trim,count-trim));
        }
        const avg = mean(values);
        const ss = values.reduce((s,x)=>s+(x-avg)**2,0);
        if (name === 'DEVSQ') return NUM(ss);
        if (!ss || count < (name === 'SKEW' ? 3 : 4)) return new Err('#DZIEL/0!');
        const sd = Math.sqrt(ss/(count-1));
        const moment = values.reduce((s,x)=>s+((x-avg)/sd)**(name === 'SKEW' ? 3 : 4),0);
        if (name === 'SKEW') return NUM(count*moment/((count-1)*(count-2)));
        return NUM((count*(count+1)*moment/(count-1)-3*(count-1)**2)/((count-2)*(count-3)));
      }
      case 'STANDARDIZE': {
        const value=n(0), average=n(1), sd=n(2);
        if (isErr(value)) return value;
        if (isErr(average)) return average;
        if (isErr(sd)) return sd;
        return sd <= 0 ? new Err('#LICZBA!') : NUM((value-average)/sd);
      }
      case 'ERF': case 'ERF.PRECISE': {
        if(args.length<1||args.length>(name==='ERF'?2:1))return new Err('#ARG!');
        const a=n(0);if(isErr(a))return a;
        if(args.length===1)return erfValue(a);
        const b=n(1);if(isErr(b))return b;
        // For same-sign tails use the complementary function to avoid
        // subtracting two rounded values close to one.
        if(a>=0.5&&b>=0.5)return erfcValue(a)-erfcValue(b);
        if(a<=-0.5&&b<=-0.5)return erfcValue(-b)-erfcValue(-a);
        return erfValue(b)-erfValue(a);
      }
      case 'ERFC': case 'ERFC.PRECISE': {
        if(args.length!==1)return new Err('#ARG!');
        const a=n(0);return isErr(a)?a:erfcValue(a);
      }
      // A-aggregates include logical values and text held in cells; empty
      // cells do not contribute. Direct text arguments must be numeric.
      case 'AVERAGEA': case 'MINA': case 'MAXA':
      case 'STDEVA': case 'STDEVPA': case 'VARA': case 'VARPA': {
        if(!args.length||args.length>255)return new Err('#ARG!');
        const values:number[]=[];
        for(const node of args){
          const value=this.ev(node,si), ref=this.conditionalRef(node);
          const referenced=Array.isArray(value)||ref.t==='ref'||ref.t==='range';
          for(const v of (Array.isArray(value)?value.flat():[value])){
            if(isErr(v))return v;
            if(v===null)continue;
            if(typeof v==='number'){values.push(v);continue;}
            if(typeof v==='boolean'){values.push(v?1:0);continue;}
            if(typeof v!=='string')return new Err('#ARG!');
            if(referenced){values.push(0);continue;}
            if(!/^[+-]?(?:\d+(?:[.,]\d*)?|[.,]\d+)(?:[eE][+-]?\d+)?$/.test(v.trim())&&v!=='')return new Err('#ARG!');
            const number=this.num(v);if(isErr(number))return number;values.push(number);
          }
        }
        if(name==='MINA'||name==='MAXA')return values.length?values.reduce((a,b)=>name==='MINA'?Math.min(a,b):Math.max(a,b)):0;
        const sample=name==='VARA'||name==='STDEVA';
        if(values.length<(sample?2:1))return new Err('#DZIEL/0!');
        const scale=values.reduce((m,v)=>Math.max(m,Math.abs(v)),0);
        if(!scale)return 0;
        const scaled=values.map(v=>v/scale), avg=mean(scaled);
        if(name==='AVERAGEA')return NUM(avg*scale);
        const variance=scaled.reduce((sum,v)=>sum+(v-avg)**2,0)/(values.length-(sample?1:0));
        const sd=Math.sqrt(variance)*scale;
        return NUM(name.startsWith('STDEV')?sd:sd*sd);
      }
      case 'SKEW.P': {
        if(!args.length||args.length>254)return new Err('#ARG!');
        const values:number[]=[];
        for(const node of args){
          const value=this.ev(node,si);
          const ref=this.conditionalRef(node);
          if(Array.isArray(value)||ref.t==='ref'||ref.t==='range'){
            for(const v of (Array.isArray(value)?value.flat():[value])){
              if(isErr(v))return v;
              if(typeof v==='number')values.push(v);
            }
          }else if(value!==null&&value!==''){
            const v=this.num(value);if(isErr(v))return v;values.push(v);
          }
        }
        if(values.length<3)return new Err('#DZIEL/0!');
        const scale=values.reduce((m,v)=>Math.max(m,Math.abs(v)),0);
        if(!scale)return new Err('#DZIEL/0!');
        const scaled=values.map(v=>v/scale), avg=mean(scaled);
        const variance=mean(scaled.map(v=>(v-avg)**2));
        if(!variance)return new Err('#DZIEL/0!');
        const sd=Math.sqrt(variance);
        return NUM(mean(scaled.map(v=>((v-avg)/sd)**3)));
      }
      case 'Z.TEST': case 'ZTEST': {
        if(args.length<2||args.length>3)return new Err('#ARG!');
        const raw=this.cells(args[0],si),error=raw.find(isErr);if(error)return error;
        const values=raw.filter((v):v is number=>typeof v==='number');
        if(!values.length)return new Err('#N/D!');
        const target=n(1);if(isErr(target))return target;
        const sigma=args[2]?n(2):null;
        if(isErr(sigma))return sigma;
        if(sigma!==null&&sigma<0)return new Err('#LICZBA!');
        if(sigma===0||(sigma===null&&values.length<2))return new Err('#DZIEL/0!');
        const scale=values.reduce((m,v)=>Math.max(m,Math.abs(v)),Math.max(Math.abs(target),sigma??0))||1;
        const scaled=values.map(v=>v/scale), avg=mean(scaled);
        const sd=sigma===null?Math.sqrt(scaled.reduce((sum,v)=>sum+(v-avg)**2,0)/(values.length-1)):sigma/scale;
        if(!sd)return new Err('#DZIEL/0!');
        const z=(avg-target/scale)/sd*Math.sqrt(values.length);
        const tail=normalTail(Math.abs(z));
        return NUM(z<0?1-tail:tail);
      }
      case 'EXPON.DIST': case 'EXPONDIST': {
        if (args.length !== 3) return new Err('#ARG!');
        const x = n(0), rate = n(1), cumulative = arg(2);
        if (isErr(x)) return x;
        if (isErr(rate)) return rate;
        if (isErr(cumulative)) return cumulative;
        if (x < 0 || rate <= 0) return new Err('#LICZBA!');
        return this.truthy(cumulative) ? -Math.expm1(-rate*x) || 0 : rate*Math.exp(-rate*x);
      }
      case 'NORM.DIST': case 'NORMDIST': case 'NORM.S.DIST': case 'NORMSDIST': {
        const standard=name==='NORM.S.DIST'||name==='NORMSDIST';
        const legacyStandard=name==='NORMSDIST';
        if(args.length!==(legacyStandard?1:standard?2:4))return new Err('#ARG!');
        const value=n(0),mean=standard?0:n(1),sd=standard?1:n(2);
        if(isErr(value))return value;
        if(isErr(mean))return mean;
        if(isErr(sd))return sd;
        if(sd<=0)return new Err('#LICZBA!');
        const cumulative=legacyStandard?true:arg(standard?1:3);
        if(isErr(cumulative))return cumulative;
        if(typeof cumulative!=='boolean'&&typeof cumulative!=='number'&&
           !(typeof cumulative==='string'&&/^(true|false|prawda|fałsz)$/i.test(cumulative)))return new Err('#ARG!');
        const diff=value-mean;
        const z=Number.isFinite(diff)?diff/sd:value/sd-mean/sd;
        if(this.truthy(cumulative)){
          const tail=normalTail(Math.abs(z));
          return NUM(z<0?tail:1-tail);
        }
        return NUM(Math.exp(-z*z/2-Math.log(2*Math.PI)/2-Math.log(sd)));
      }
      case 'NORM.INV': case 'NORMINV': case 'NORM.S.INV': case 'NORMSINV': {
        const standard=name==='NORM.S.INV'||name==='NORMSINV';
        if(args.length!==(standard?1:3))return new Err('#ARG!');
        const p=n(0),mean=standard?0:n(1),sd=standard?1:n(2);
        if(isErr(p))return p;
        if(isErr(mean))return mean;
        if(isErr(sd))return sd;
        if(p<=0||p>=1||sd<=0)return new Err('#LICZBA!');
        return NUM(mean+sd*normalQuantile(p));
      }
      case 'LOGNORM.DIST': case 'LOGNORMDIST': {
        const legacy=name==='LOGNORMDIST';
        if(args.length!==(legacy?3:4))return new Err('#ARG!');
        const x=n(0),mean=n(1),sd=n(2);
        if(isErr(x))return x;
        if(isErr(mean))return mean;
        if(isErr(sd))return sd;
        if(x<=0||sd<=0)return new Err('#LICZBA!');
        const cumulative=legacy?true:arg(3);
        if(isErr(cumulative))return cumulative;
        if(typeof cumulative!=='boolean'&&typeof cumulative!=='number'&&
           !(typeof cumulative==='string'&&/^(true|false|prawda|fałsz)$/i.test(cumulative)))return new Err('#ARG!');
        const lx=Math.log(x), z=(lx-mean)/sd;
        if(this.truthy(cumulative)){
          const tail=normalTail(Math.abs(z));
          return NUM(z<0?tail:1-tail);
        }
        return NUM(Math.exp(-z*z/2-Math.log(2*Math.PI)/2-Math.log(sd)-lx));
      }
      case 'LOGNORM.INV': case 'LOGINV': {
        if(args.length!==3)return new Err('#ARG!');
        const p=n(0),mean=n(1),sd=n(2);
        if(isErr(p))return p;
        if(isErr(mean))return mean;
        if(isErr(sd))return sd;
        if(p<=0||p>=1||sd<=0)return new Err('#LICZBA!');
        return NUM(Math.exp(mean+sd*normalQuantile(p)));
      }
      case 'WEIBULL.DIST': case 'WEIBULL': {
        if(args.length!==4)return new Err('#ARG!');
        const x=n(0),a=n(1),b=n(2);
        if(isErr(x))return x;
        if(isErr(a))return a;
        if(isErr(b))return b;
        if(x<0||a<=0||b<=0)return new Err('#LICZBA!');
        const cumulative=arg(3);
        if(isErr(cumulative))return cumulative;
        if(typeof cumulative!=='boolean'&&typeof cumulative!=='number'&&
           !(typeof cumulative==='string'&&/^(true|false|prawda|fałsz)$/i.test(cumulative)))return new Err('#ARG!');
        if(x===0)return this.truthy(cumulative)?0:a===1?NUM(1/b):a>1?0:new Err('#LICZBA!');
        const ratio=Math.log(x)-Math.log(b), power=Math.exp(a*ratio);
        if(this.truthy(cumulative))return -Math.expm1(-power)||0;
        if(power===Infinity)return 0;
        return NUM(Math.exp(Math.log(a)-Math.log(b)+(a-1)*ratio-power));
      }
      case 'CONFIDENCE.NORM': case 'CONFIDENCE': {
        if(args.length!==3)return new Err('#ARG!');
        const alpha=n(0),sd=n(1),size=n(2);
        if(isErr(alpha))return alpha;
        if(isErr(sd))return sd;
        if(isErr(size))return size;
        if(alpha<=0||alpha>=1||sd<=0||size<1||alpha/2===0)return new Err('#LICZBA!');
        return NUM(sd/Math.sqrt(Math.trunc(size))*(-normalQuantile(alpha/2)));
      }
      case 'FISHER': case 'FISHERINV': case 'PHI': case 'GAUSS': {
        const x=n(0); if (isErr(x)) return x;
        if (name==='FISHER') return NUM(Math.atanh(x));
        if (name==='FISHERINV') return Math.tanh(x);
        const density = Math.exp(-x*x/2)/Math.sqrt(2*Math.PI);
        if (name==='PHI') return density;
        if (Math.abs(x)>9) return Math.sign(x)/2;
        let term=x, sum=x;
        for (let k=3;k<501;k+=2) {
          term *= x*x/k;
          if (sum+term===sum) break;
          sum += term;
        }
        return sum*density;
      }
      case 'CORREL': case 'PEARSON': case 'SLOPE': case 'INTERCEPT': case 'RSQ':
      case 'COVAR': case 'COVARIANCE.S': case 'STEYX': case 'FORECAST': case 'SUMX2MY2': case 'SUMX2PY2': case 'SUMXMY2': {
        const offset = name === 'FORECAST' ? 1 : 0;
        if (args.length !== offset+2) return new Err('#ARG!');
        const a = rng(offset).flat(), b = rng(offset+1).flat();
        if (a.length !== b.length) return new Err('#N/D!');
        const error = a.find(isErr) ?? b.find(isErr); if (error) return error;
        const xs:number[] = [], ys:number[] = [];
        for (let i=0;i<a.length;i++) {
          const x=b[i],y=a[i];
          if (typeof x==='number' && typeof y==='number') {xs.push(x); ys.push(y);}
        }
        if (name.startsWith('SUMX')) return NUM(xs.reduce((s,x,i)=>{
          const y=ys[i];
          return s + (name==='SUMXMY2' ? (y-x)**2 : name==='SUMX2MY2' ? y*y-x*x : y*y+x*x);
        },0));
        if (!xs.length) return new Err('#DZIEL/0!');
        const mx = mean(xs), my = mean(ys); let sxy = 0, sxx = 0, syy = 0;
        xs.forEach((x,i)=>{ sxy+=(x-mx)*(ys[i]-my);sxx+=(x-mx)**2;syy+=(ys[i]-my)**2; });
        if (name==='COVAR') return NUM(sxy/xs.length);
        if (name==='COVARIANCE.S') return xs.length<2 ? new Err('#DZIEL/0!') : NUM(sxy/(xs.length-1));
        if (!sxx) return new Err('#DZIEL/0!');
        if (name==='CORREL'||name==='PEARSON'||name==='RSQ') {
          if (!syy) return new Err('#DZIEL/0!');
          const r=sxy/Math.sqrt(sxx)/Math.sqrt(syy);
          return NUM(name==='RSQ' ? r*r : r);
        }
        const slope=sxy/sxx;
        if (name==='FORECAST') {
          const x=n(0); return isErr(x) ? x : NUM(my+slope*(x-mx));
        }
        if (name==='STEYX') {
          if (xs.length<3) return new Err('#DZIEL/0!');
          return NUM(Math.sqrt(xs.reduce((s,x,i)=>s+(ys[i]-my-slope*(x-mx))**2,0)/(xs.length-2)));
        }
        return NUM(name==='SLOPE' ? slope : my-slope*mx);
      }
      case 'COUNTIFS': { const ok = matchAll(0); return isErr(ok) ? ok : ok.length; }
      case 'SUMIFS': case 'AVERAGEIFS': case 'MAXIFS': case 'MINIFS': {
        if(!args[0])return new Err('#ARG!');
        if(this.invalidConditionalRef(args[0],si))return new Err('#ADR!');
        const target = rng(0), ok = matchAll(1, target);
        if (isErr(ok)) return ok;
        const sum = target.flat(), matches = ok.map(i => sum[i]);
        const error = matches.find(isErr);
        if (error) return error;
        const xs = matches.filter((v): v is number => typeof v === 'number');
        if (name === 'SUMIFS') return xs.reduce((a, b) => a + b, 0);
        if (name === 'AVERAGEIFS') return xs.length ? mean(xs) : new Err('#DZIEL/0!');
        return xs.length ? (name === 'MAXIFS' ? xs.reduce((a,b) => Math.max(a,b)) : xs.reduce((a,b) => Math.min(a,b))) : 0;
      }
      // ---- logika i informacja
      case 'IFS': { if (args.length < 2 || args.length % 2 !== 0 || args.length > 254) return new Err('#ARG!'); for (let i = 0; i + 1 < args.length; i += 2) { const c = arg(i); if (isErr(c)) return c; if (this.truthy(c)) return arg(i + 1); } return new Err('#N/D!'); }
      case 'SWITCH': {
        if (args.length < 3 || args.length > 254) return new Err('#ARG!');
        const v = arg(0); if (isErr(v)) return v;
        let i = 1;
        for (; i + 1 < args.length; i += 2) {
          const candidate = arg(i);
          if (isErr(candidate)) return candidate;
          if (compare(v, candidate, '=')) return arg(i + 1);
        }
        return i < args.length ? arg(i) : new Err('#N/D!');
      }
      case 'XOR': { const vs = args.flatMap((a) => this.cells(a, si)).filter((v) => v !== null && v !== ''); const error = vs.find(isErr); if (error) return error; return vs.filter(v => this.truthy(v)).length % 2 === 1; }
      case 'IFNA': { const v = arg(0); return isNa(v) ? arg(1) : v; }
      case 'TRUE': return true;
      case 'FALSE': return false;
      case 'NA': return new Err('#N/D!');
      case 'ISNUMBER': return typeof arg(0) === 'number';
      case 'ISTEXT': return typeof arg(0) === 'string';
      case 'ISBLANK': {
        if (args.length !== 1) return new Err('#ARG!');
        const a = this.conditionalRef(args[0]);
        if (a.t === 'ref') { const index = this.sheetIdx(a.sheet,si); if (index < 0) return false; const cell = getCell(this.wb.sheets[index],a.r,a.c); if (cell?.f !== undefined || cell?.v !== undefined) return false; if (this.spillOf(index).has(`${a.r},${a.c}`)) return false; }
        return arg(0) === null;
      }
      case 'FORMULATEXT': {
        if(args.length!==1)return new Err('#ARG!');
        const a=this.conditionalRef(args[0]);
        if(a.t!=='ref'&&a.t!=='range')return new Err('#N/D!');
        const index=this.sheetIdx(a.sheet,si);
        if(index<0)return new Err('#N/D!');
        const formula=getCell(this.wb.sheets[index],a.t==='ref'?a.r:a.r1,a.t==='ref'?a.c:a.c1)?.f;
        return formula===undefined||formula.length>8192?new Err('#N/D!'):'='+formula;
      }
      case 'ISREF': {
        if (args.length !== 1) return new Err('#ARG!');
        const a = this.conditionalRef(args[0]);
        return (a.t === 'ref' || a.t === 'range') && this.sheetIdx(a.sheet,si) >= 0;
      }
      case 'ISFORMULA': {
        if (args.length !== 1) return new Err('#ARG!');
        const a = this.conditionalRef(args[0]);
        if (a.t === 'badref') return new Err('#ADR!');
        if (a.t !== 'ref' && a.t !== 'range') return new Err('#ARG!');
        const index = this.sheetIdx(a.sheet,si);
        if (index < 0) return new Err('#ADR!');
        return getCell(this.wb.sheets[index],a.t === 'ref' ? a.r : a.r1,a.t === 'ref' ? a.c : a.c1)?.f !== undefined;
      }
      case 'TYPE': {
        if (args.length !== 1) return new Err('#ARG!');
        const value = this.ev(args[0], si);
        if (Array.isArray(value)) return 64;
        if (isErr(value) || (value as unknown) instanceof Lambda) return 16;
        return typeof value === 'string' ? 2 : typeof value === 'boolean' ? 4 : 1;
      }
      case 'ERROR.TYPE': {
        if (args.length !== 1) return new Err('#ARG!');
        const value = arg(0);
        if (!isErr(value)) return new Err('#N/D!');
        switch (value.code) {
          case '#DZIEL/0!': return 2;
          case '#ARG!': case '#WARTOŚĆ!': return 3;
          case '#ADR!': case '#REF!': return 4;
          case '#NAZWA?': return 5;
          case '#LICZBA!': return 6;
          case '#N/D!': return 7;
          default: return new Err('#N/D!');
        }
      }
      case 'N': case 'T': {
        if (args.length !== 1) return new Err('#ARG!');
        const v = arg(0);
        if (isErr(v)) return v;
        if (name === 'T') return typeof v === 'string' ? v : '';
        return typeof v === 'number' ? v : typeof v === 'boolean' ? Number(v) : 0;
      }
      case 'ISERROR': return isErr(arg(0));
      case 'ISNA': return isNa(arg(0));
      case 'ISLOGICAL': return typeof arg(0) === 'boolean';
      case 'ISEVEN': case 'ISODD': { const x = n(0); return isErr(x) ? x : (Math.floor(Math.abs(x)) % 2 === 0) === (name === 'ISEVEN'); }
      // ---- tekst
      case 'FIND': case 'SEARCH': {
        if (args.length < 2) return new Err('#ARG!');
        const needle = arg(0), value = arg(1), from = n(2, 1);
        if (isErr(needle)) return needle;
        if (isErr(value)) return value;
        if (isErr(from)) return from;
        const f = this.str(needle), t = this.str(value), start = Math.trunc(from) - 1;
        if (start < 0 || start > t.length) return new Err('#ARG!');
        const index = name === 'FIND' ? t.indexOf(f,start) : searchWildcard(f,t,start);
        if (isErr(index)) return index;
        return index < 0 ? new Err('#ARG!') : index + 1;
      }
      case 'SUBSTITUTE': case 'REPLACE': {
        if (args.length < (name === 'REPLACE' ? 4 : 3)) return new Err('#ARG!');
        const value = arg(0);
        if (isErr(value)) return value;
        const text = this.str(value);
        if (name === 'REPLACE') {
          const start = n(1), count = n(2), replacement = arg(3);
          if (isErr(start)) return start;
          if (isErr(count)) return count;
          if (isErr(replacement)) return replacement;
          if (start < 1 || count < 0) return new Err('#ARG!');
          const offset = Math.trunc(start) - 1;
          const prefix = text.slice(0,offset), suffix = text.slice(offset + Math.trunc(count)), inserted = this.str(replacement);
          if (prefix.length + suffix.length + inserted.length > 32767) return new Err('#ARG!');
          return prefix + inserted + suffix;
        }
        const source = arg(1), replacement = arg(2), which = n(3,1);
        if (isErr(source)) return source;
        if (isErr(replacement)) return replacement;
        if (isErr(which)) return which;
        if (which < 1) return new Err('#ARG!');
        const a = this.str(source), b = this.str(replacement);
        if (!a) return text;
        let offset = 0, output = '', occurrence = 0;
        for (;;) {
          const index = text.indexOf(a, offset);
          if (index < 0) break;
          const replace = !args[3] || ++occurrence === Math.trunc(which);
          output += text.slice(offset,index) + (replace ? b : a);
          if (output.length > 32767) return new Err('#ARG!');
          offset = index + a.length;
          if (replace && args[3]) break;
        }
        return output.length + text.length - offset > 32767 ? new Err('#ARG!') : output + text.slice(offset);
      }
      case 'CLEAN': {
        const value = arg(0);
        return isErr(value) ? value : this.str(value).replace(/[\x00-\x1f]/g, '');
      }
      case 'REPT': {
        const k = n(1), value = arg(0);
        if (isErr(k)) return k;
        if (isErr(value)) return value;
        const text = this.str(value);
        if (k < 0 || !Number.isFinite(k) || text.length * Math.trunc(k) > 32767) return new Err('#ARG!');
        return text ? text.repeat(Math.trunc(k)) : '';
      }
      case 'PROPER': case 'EXACT': {
        if (!args.length || (name === 'EXACT' && !args[1])) return new Err('#ARG!');
        const value = arg(0);
        if (isErr(value)) return value;
        if (name === 'PROPER') return this.str(value).toLowerCase().replace(/(^|[^\p{L}])(\p{L})/gu, (_, a, b) => a + b.toUpperCase());
        const other = arg(1);
        return isErr(other) ? other : this.str(value) === this.str(other);
      }
      case 'TEXTJOIN': {
        if (args.length < 3) return new Err('#ARG!');
        const separator = arg(0), skip = arg(1);
        if (isErr(separator)) return separator;
        if (isErr(skip)) return skip;
        return this.joinText(args.slice(2),si,this.str(separator),this.truthy(skip));
      }
      case 'COMPLEX': {
        if(args.length<2||args.length>3)return new Err('#ARG!');
        const re=n(0),im=n(1);if(isErr(re))return re;if(isErr(im))return im;
        const suffix=args[2]?arg(2):'i';
        if(isErr(suffix))return suffix;
        if(suffix!=='i'&&suffix!=='j')return new Err('#ARG!');
        return complexText(re,im,suffix);
      }
      case 'IMREAL': case 'IMAGINARY': case 'IMABS': case 'IMARGUMENT': case 'IMCONJUGATE': {
        if(args.length!==1)return new Err('#ARG!');
        const z=parseComplex(arg(0));if(isErr(z))return z;
        if(name==='IMREAL')return z.re;
        if(name==='IMAGINARY')return z.im;
        if(name==='IMABS')return NUM(Math.hypot(z.re,z.im));
        if(name==='IMARGUMENT')return !z.re&&!z.im?new Err('#DZIEL/0!'):Math.atan2(z.im,z.re);
        return complexText(z.re,-z.im,z.suffix);
      }
      case 'IMSUM': case 'IMPRODUCT': case 'IMSUB': case 'IMDIV': {
        const variadic=name==='IMSUM'||name==='IMPRODUCT';
        if(variadic?(args.length<1||args.length>255):args.length!==2)return new Err('#ARG!');
        let suffix:'i'|'j'|undefined;
        let re=name==='IMPRODUCT'?1:0, im=0, first=true;
        for(let i=0;i<args.length;i++) for(const raw of variadic?this.cells(args[i],si):[arg(i)]){
          const z=parseComplex(raw);if(isErr(z))return z;
          if(typeof raw==='string'&&/[ij]$/.test(raw.trim())){
            if(suffix&&suffix!==z.suffix)return new Err('#ARG!');
            suffix=z.suffix;
          }
          if(name==='IMSUM'){re+=z.re;im+=z.im;}
          else if(name==='IMPRODUCT'){const r=re*z.re-im*z.im;im=re*z.im+im*z.re;re=r;}
          else if(first){re=z.re;im=z.im;}
          else if(name==='IMSUB'){re-=z.re;im-=z.im;}
          else {
            const scale=Math.max(Math.abs(z.re),Math.abs(z.im));
            if(!scale)return new Err('#LICZBA!');
            const a=z.re/scale,b=z.im/scale,d=a*a+b*b,x=re/scale,y=im/scale;
            re=(x*a+y*b)/d;im=(y*a-x*b)/d;
          }
          first=false;
          if(!Number.isFinite(re)||!Number.isFinite(im))return new Err('#LICZBA!');
        }
        return complexText(re,im,suffix??'i');
      }
      case 'IMLN': case 'IMLOG10': case 'IMLOG2': case 'IMEXP': {
        if(args.length!==1)return new Err('#ARG!');
        const z=parseComplex(arg(0));if(isErr(z))return z;
        if(name==='IMEXP'){const m=Math.exp(z.re);return complexText(m*Math.cos(z.im),m*Math.sin(z.im),z.suffix);}
        const m=Math.max(Math.abs(z.re),Math.abs(z.im));
        if(!m)return new Err('#LICZBA!');
        const divisor=name==='IMLOG10'?Math.LN10:name==='IMLOG2'?Math.LN2:1;
        return complexText((Math.log(m)+Math.log(Math.hypot(z.re/m,z.im/m)))/divisor,Math.atan2(z.im,z.re)/divisor,z.suffix);
      }
      case 'IMSQRT': case 'IMPOWER': case 'IMSIN': case 'IMCOS': case 'IMSINH': case 'IMCOSH': case 'IMTAN': {
        if(args.length!==(name==='IMPOWER'?2:1))return new Err('#ARG!');
        const z=parseComplex(arg(0));if(isErr(z))return z;
        const {re:a,im:b,suffix}=z;
        if(name==='IMSQRT'){
          if(!b)return a<0?complexText(0,Math.sqrt(-a),suffix):complexText(Math.sqrt(a),0,suffix);
          const m=Math.max(Math.abs(a),Math.abs(b)), h=Math.hypot(a/m,b/m);
          const t=Math.sqrt(m)*Math.sqrt((h+Math.abs(a)/m)/2);
          return a>=0?complexText(t,b/(2*t),suffix):complexText(Math.abs(b)/(2*t),Math.sign(b)*t,suffix);
        }
        if(name==='IMPOWER'){
          const p=n(1);if(isErr(p))return p;
          if(!a&&!b)return p>0?'0':new Err('#LICZBA!');
          if(p===0)return '1';if(p===1)return complexText(a,b,suffix);
          if(!b&&a>0)return complexText(Math.pow(a,p),0,suffix);
          const m=Math.max(Math.abs(a),Math.abs(b));
          const radius=Math.exp(p*(Math.log(m)+Math.log(Math.hypot(a/m,b/m)))), angle=p*Math.atan2(b,a);
          return complexText(radius*Math.cos(angle),radius*Math.sin(angle),suffix);
        }
        if(name==='IMSIN')return complexText(Math.sin(a)*Math.cosh(b),Math.cos(a)*Math.sinh(b),suffix);
        if(name==='IMCOS')return complexText(Math.cos(a)*Math.cosh(b),-Math.sin(a)*Math.sinh(b),suffix);
        if(name==='IMSINH')return complexText(Math.sinh(a)*Math.cos(b),Math.cosh(a)*Math.sin(b),suffix);
        if(name==='IMCOSH')return complexText(Math.cosh(a)*Math.cos(b),Math.sinh(a)*Math.sin(b),suffix);
        if(!b)return complexText(Math.tan(a),0,suffix);
        // Divide numerator and denominator by exp(2|b|) to avoid cosh overflow.
        const t=Math.exp(-2*Math.abs(b)),den=1+t*t+2*t*Math.cos(2*a);
        if(!den)return new Err('#LICZBA!');
        return complexText(2*t*Math.sin(2*a)/den,Math.sign(b)*(-Math.expm1(-4*Math.abs(b)))/den,suffix);
      }
      case 'IMCOT': case 'IMSEC': case 'IMCSC': case 'IMSECH': case 'IMCSCH': {
        if(args.length!==1)return new Err('#ARG!');
        const z=parseComplex(arg(0));if(isErr(z))return z;
        const {re:a,im:b,suffix}=z;
        if(name==='IMCOT'){
          if(!b){const t=Math.tan(a);return t?complexText(1/t,0,suffix):new Err('#LICZBA!');}
          const t=Math.exp(-2*Math.abs(b)),s=-Math.expm1(-2*Math.abs(b));
          const den=s*s+4*t*Math.sin(a)**2;
          if(!den)return new Err('#LICZBA!');
          return complexText(2*t*Math.sin(2*a)/den,-Math.sign(b)*(-Math.expm1(-4*Math.abs(b)))/den,suffix);
        }
        const hyp=name==='IMSECH'||name==='IMCSCH',sine=name==='IMCSC'||name==='IMCSCH';
        const x=hyp?b:a,y=hyp?a:b,t=Math.exp(-Math.abs(y));
        const sum=1+t*t,diff=-Math.sign(y)*Math.expm1(-2*Math.abs(y));
        const re=sine?(hyp?Math.cos(x)*diff:Math.sin(x)*sum):Math.cos(x)*sum;
        const im=sine?(hyp?Math.sin(x)*sum:Math.cos(x)*diff):(hyp?1:-1)*Math.sin(x)*diff;
        const m=Math.max(Math.abs(re),Math.abs(im));
        if(!m)return new Err('#LICZBA!');
        const r=re/m,i=im/m,k=(2*t/m)/(r*r+i*i);
        return complexText(k*r,-k*i,suffix);
      }
      case 'DEC2BIN': case 'DEC2OCT': case 'DEC2HEX': {
        if(args.length<1||args.length>2)return new Err('#ARG!');
        const raw=n(0);if(isErr(raw))return raw;
        const radix=name==='DEC2BIN'?2:name==='DEC2OCT'?8:16;
        const modulus=radix**10, limit=modulus/2;
        if(raw < -limit || raw >= limit)return new Err('#LICZBA!');
        const value=Math.trunc(raw);
        const places=args[1]?n(1):undefined;
        if(isErr(places))return places;
        const width=places===undefined?undefined:Math.trunc(places);
        if(width!==undefined&&(width<1||width>10))return new Err('#LICZBA!');
        if(value<0)return (modulus+value).toString(radix).toUpperCase().padStart(10,'0');
        const text=value.toString(radix).toUpperCase();
        if(width!==undefined&&width<text.length)return new Err('#LICZBA!');
        return text.padStart(width??text.length,'0');
      }
      case 'BIN2DEC': case 'OCT2DEC': case 'HEX2DEC': {
        if(args.length!==1)return new Err('#ARG!');
        const value=arg(0);if(isErr(value))return value;
        const radix=name==='BIN2DEC'?2:name==='OCT2DEC'?8:16;
        const text=this.str(value);
        const pattern=radix===2?/^[01]{1,10}$/:radix===8?/^[0-7]{1,10}$/:/^[0-9a-f]{1,10}$/i;
        if(!pattern.test(text))return new Err('#LICZBA!');
        const unsigned=parseInt(text,radix), modulus=radix**10;
        return text.length===10&&unsigned>=modulus/2?unsigned-modulus:unsigned;
      }
      case 'BIN2HEX': case 'BIN2OCT': case 'HEX2BIN': case 'HEX2OCT': case 'OCT2BIN': case 'OCT2HEX': {
        if(args.length<1||args.length>2)return new Err('#ARG!');
        const raw=arg(0);if(isErr(raw))return raw;
        const radix=(s:string)=>s==='BIN'?2:s==='OCT'?8:16;
        const from=radix(name.slice(0,3)), to=radix(name.slice(4));
        const text=this.str(raw);
        const pattern=from===2?/^[01]{1,10}$/:from===8?/^[0-7]{1,10}$/:/^[0-9a-f]{1,10}$/i;
        if(!pattern.test(text))return new Err('#LICZBA!');
        const unsigned=parseInt(text,from), sourceModulus=from**10;
        const value=text.length===10&&unsigned>=sourceModulus/2?unsigned-sourceModulus:unsigned;
        const modulus=to**10, limit=modulus/2;
        if(value < -limit || value >= limit)return new Err('#LICZBA!');
        // A negative input is represented at full target width, irrespective of places.
        if(value<0)return (modulus+value).toString(to).toUpperCase().padStart(10,'0');
        const result=value.toString(to).toUpperCase();
        if(!args[1])return result;
        const places=n(1);if(isErr(places))return places;
        const width=Math.trunc(places);
        if(width<result.length||width>10)return new Err('#LICZBA!');
        return result.padStart(width,'0');
      }
      case 'ADDRESS': {
        if(args.length<2||args.length>5)return new Err('#ARG!');
        const row=n(0),col=n(1),kind=n(2,1),a1=args[3]?arg(3):true, sheet=args[4]?arg(4):'';
        if(isErr(row))return row;if(isErr(col))return col;if(isErr(kind))return kind;
        if(isErr(a1))return a1;if(isErr(sheet))return sheet;
        const r=Math.trunc(row),c=Math.trunc(col),k=Math.trunc(kind);
        if(k<1||k>4)return new Err('#ARG!');
        const absR=k===1||k===2,absC=k===1||k===3;
        const normal=this.truthy(a1);
        if(r<(normal||absR?1:0)||r>1048576||c<(normal||absC?1:0)||c>16384)return new Err('#ARG!');
        const address=normal?(absC?'
        if (args.length < 2) return new Err('#ARG!');
        const r = n(1); if (isErr(r)) return r;
        const radix = Math.trunc(r);
        if (radix < 2 || radix > 36) return new Err('#LICZBA!');
        if (name === 'DECIMAL') {
          const value = arg(0); if (isErr(value)) return value;
          const digits = this.str(value).trim();
          if (!digits || digits.length > 255 || !/^[a-z0-9]+$/i.test(digits)) return new Err('#LICZBA!');
          let result = 0;
          for (const c of digits) {
            const digit = parseInt(c,36);
            if (digit >= radix) return new Err('#LICZBA!');
            result = result * radix + digit;
          }
          return NUM(result);
        }
        const value = n(0), width = n(2,0);
        if (isErr(value)) return value;
        if (isErr(width)) return width;
        if (value < 0 || value > Number.MAX_SAFE_INTEGER || width < 0 || width > 255) return new Err('#LICZBA!');
        return Math.trunc(value).toString(radix).toUpperCase().padStart(Math.trunc(width),'0');
      }
      case 'UNICODE': case 'UNICHAR': {
        if (!args.length) return new Err('#ARG!');
        if (name === 'UNICODE') {
          const text = arg(0); if (isErr(text)) return text;
          return this.str(text).codePointAt(0) ?? new Err('#ARG!');
        }
        const code = n(0); if (isErr(code)) return code;
        const k = Math.trunc(code);
        return k < 1 || k > 0x10ffff || (k >= 0xd800 && k <= 0xdfff) ? new Err('#ARG!') : String.fromCodePoint(k);
      }
      case 'CHAR': {
        if (!args.length) return new Err('#ARG!');
        const value = n(0); if (isErr(value)) return value;
        const k = Math.trunc(value);
        return !Number.isFinite(k) || k < 1 || k > 255 ? new Err('#ARG!') : String.fromCodePoint(k);
      }
      case 'CODE': { const v = arg(0); return isErr(v) ? v : this.str(v).codePointAt(0) ?? new Err('#ARG!'); }
      case 'NUMBERVALUE': {
        if(args.length<1||args.length>3)return new Err('#ARG!');
        const value=arg(0);if(isErr(value))return value;
        const locale=new Intl.NumberFormat().formatToParts(1234.5);
        const defaultDecimal=locale.find(p=>p.type==='decimal')?.value??'.';
        const defaultGroup=locale.find(p=>p.type==='group')?.value??',';
        const sep=(i:number,d:string):string|Err=>{
          if(!args[i]||args[i].t==='omitted')return d;
          const v=arg(i);if(isErr(v))return v;
          return Array.from(this.str(v))[0]??new Err('#ARG!');
        };
        const decimal=sep(1,defaultDecimal),group=sep(2,defaultGroup);
        if(isErr(decimal))return decimal;if(isErr(group))return group;
        if(decimal===group||/[\d+%\-]/.test(decimal)||/[\d+%\-]/.test(group))return new Err('#ARG!');
        let raw=this.str(value).replace(/\s/g,'');
        if(!raw)return 0;
        let percents=0;while(raw.endsWith('%')){percents++;raw=raw.slice(0,-1);}
        const parts=raw.split(decimal);
        if(parts.length>2||(parts.length===2&&parts[1].includes(group)))return new Err('#ARG!');
        const left=parts[0].split(group).join('');
        const numeric=left+(parts.length===2?'.'+parts[1]:'');
        if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(numeric))return new Err('#ARG!');
        const number=Number(numeric);
        if(!Number.isFinite(number))return new Err('#LICZBA!');
        return number*100**(-percents);
      }
      case 'VALUE': {
        if (args.length !== 1) return new Err('#ARG!');
        const v = arg(0); if (isErr(v) || typeof v === 'number') return v;
        const raw = this.str(v).replace(/\s/g, '').replace(',', '.');
        const percent = raw.endsWith('%'), numeric = percent ? raw.slice(0,-1) : raw;
        if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(numeric)) return new Err('#ARG!');
        const value = Number(numeric);
        if (!Number.isFinite(value)) return new Err('#LICZBA!');
        return percent ? value / 100 : value;
      }
      case 'TEXTBEFORE': case 'TEXTAFTER': {
        if(args.length<2||args.length>6)return new Err('#ARG!');
        const value=arg(0),delimiter=arg(1);
        if(isErr(value))return value;if(isErr(delimiter))return delimiter;
        const optional=(i:number,d:number)=>args[i]?.t==='omitted'?d:n(i,d);
        const count=optional(2,1),mode=optional(3,0),end=optional(4,0);
        if(isErr(count))return count;if(isErr(mode))return mode;if(isErr(end))return end;
        const instance=Math.trunc(count),text=this.str(value),delim=this.str(delimiter);
        if(!instance||![0,1].includes(mode)||![0,1].includes(end))return new Err('#ARG!');
        if(!text)return '';
        if(!delim)return name==='TEXTBEFORE'?(instance>0?'':text):(instance>0?text:'');
        if(Math.abs(instance)>text.length)return new Err('#ARG!');
        if(text.length>32767||delim.length>32767)return new Err('#ARG!');
        const escaped=delim.replace(/[.*+?^$\{\}()|[\]\\]/g,'\\$&');
        // A lookahead enumerates overlapping candidates without losing original Unicode offsets.
        const positions=Array.from(text.matchAll(new RegExp('(?=('+escaped+'))',mode?'giu':'gu')),
          m=>({at:m.index!,len:m[1].length}));
        let remaining=Math.abs(instance),cursor=instance>0?0:text.length;
        const ordered=instance>0?positions:positions.reverse();
        for(const hit of ordered){
          if(instance>0?hit.at<cursor:hit.at+hit.len>cursor)continue;
          if(--remaining===0)return name==='TEXTBEFORE'?text.slice(0,hit.at):text.slice(hit.at+hit.len);
          cursor=instance>0?hit.at+hit.len:hit.at;
        }
        if(end&&remaining===1)return name==='TEXTBEFORE'?(instance>0?text:''):(instance>0?'':text);
        return args[5]&&args[5].t!=='omitted'?arg(5):new Err('#N/D!');
      }
      case 'TEXTSPLIT': {
        if(args.length<2||args.length>6)return new Err('#ARG!');
        const value=arg(0);if(isErr(value))return value;
        const delimit=(i:number):string|Err|undefined=>{
          if(!args[i]||args[i].t==='omitted')return undefined;
          const v=this.ev(args[i],si);if(isErr(v))return v;
          if(Array.isArray(v))return new Err('#ARG!');
          return this.str(v);
        };
        const col=delimit(1),row=delimit(2);
        if(isErr(col))return col;if(isErr(row))return row;
        if(!col&&!row)return new Err('#ARG!');
        const ignore=args[3]&&args[3].t!=='omitted'?arg(3):false;
        const mode=args[4]?.t==='omitted'?0:n(4,0);
        if(isErr(ignore))return ignore;if(isErr(mode))return mode;
        if(mode!==0&&mode!==1)return new Err('#ARG!');
        const skip=this.truthy(ignore),text=this.str(value);
        if(text.length>32767||(col?.length??0)>32767||(row?.length??0)>32767)return new Err('#ARG!');
        const split=(v:string,sep:string|undefined)=>sep?v.split(new RegExp(sep.replace(/[.*+?^$\{\}()|[\]\\]/g,'\\$&'),mode?'giu':'gu')):[v];
        const rows=split(text,row).filter(v=>!skip||v!=='').map(v=>split(v,col).filter(c=>!skip||c!=='')).filter(v=>v.length);
        const width=rows.reduce((m,r)=>Math.max(m,r.length),0);
        if(!width||!rows.length)return new Err('#N/D!');
        if(width>16384||rows.length>1048576||width*rows.length>2097152)return new Err('#LICZBA!');
        const pad=args[5]&&args[5].t!=='omitted'?arg(5):new Err('#N/D!');
        return rows.map(r=>Array.from({length:width},(_,i)=>i<r.length?r[i]:pad));
      }
      case 'TEXT': { const v = arg(0); if (isErr(v)) return v; const fmt = arg(1); return isErr(fmt) ? fmt : formatValue(v, this.str(fmt)); }
      // ---- wyszukiwanie
      case 'INDEX': {
        const t = rng(0); const r = n(1, 0), c = n(2, 0); if (bad(r, c)) return bad(r, c)!;
        const rr = (r as number) || (t.length === 1 ? 1 : 0), cc = (c as number) || (t[0]?.length === 1 ? 1 : 0);
        if (rr < 0 || cc < 0 || !Number.isInteger(rr) || !Number.isInteger(cc)) return new Err('#ADR!');
        const selected = t[Math.max(rr, 1) - 1]?.[Math.max(cc, 1) - 1];
        return selected === undefined ? new Err('#ADR!') : selected ?? 0;
      }
      case 'XMATCH': {
        if(args.length<2||args.length>4)return new Err('#ARG!');
        const key=arg(0),mode=args[2]?.t==='omitted'?0:n(2,0),search=args[3]?.t==='omitted'?1:n(3,1);
        if(isErr(key))return key;if(isErr(mode))return mode;if(isErr(search))return search;
        if(![0,-1,1,2].includes(mode)||![1,-1,2,-2].includes(search))return new Err('#ARG!');
        if(this.invalidConditionalRef(args[1],si))return new Err('#ADR!');
        const grid=rng(1);
        if(grid.length>1&&(grid[0]?.length??0)>1)return new Err('#N/D!');
        const values=grid.flat();
        const matches=mode===2?exactLookup(key):(v:Val)=>!isErr(v)&&compare(v,key,'=');
        // Binary wildcard matching is not ordered: use a bounded linear scan.
        // For binary modes validate ordering rather than return a wrong position.
        if(Math.abs(search)===2&&mode!==2){
          const error=values.find(isErr);if(error)return error;
          const order=(a:Val,b:Val)=>compare(a,b,'=')?0:compare(a,b,'<')?-1:1;
          const direction=Math.sign(search);
          for(let i=1;i<values.length;i++)if(order(values[i-1],values[i])*direction>0)return new Err('#N/D!');
          let lo=0,hi=values.length;
          while(lo<hi){const mid=lo+Math.floor((hi-lo)/2);if(order(values[mid],key)*direction<0)lo=mid+1;else hi=mid;}
          if(lo<values.length&&matches(values[lo]))return lo+1;
          if(mode===0)return new Err('#N/D!');
          const index=mode===direction?lo:lo-1;
          return index>=0&&index<values.length&&typeof values[index]===typeof key?index+1:new Err('#N/D!');
        }
        let best=-1;
        for(let j=0;j<values.length;j++){
          const i=search<0?values.length-1-j:j,v=values[i];
          if(isErr(v))return v;
          if(matches(v))return i+1;
          if(Math.abs(mode)!==1||typeof v!==typeof key)continue;
          if(compare(v,key,mode<0?'<':'>')&&(best<0||compare(v,values[best],mode<0?'>':'<')))best=i;
        }
        return best<0?new Err('#N/D!'):best+1;
      }
      case 'MATCH': {
        if (args.length < 2 || args.length > 3) return new Err('#ARG!'); const key = arg(0); if (isErr(key)) return key; const grid = rng(1); const type = args[2] ? n(2) : 1; if (isErr(type)) return type;
        if (![0,1,-1].includes(type)) return new Err('#ARG!');
        if (grid.length > 1 && (grid[0]?.length ?? 0) > 1) return new Err('#N/D!');
        const t = grid.flat();
        if (type === 0) { const matches = exactLookup(key); const i = t.findIndex(matches); return i < 0 ? new Err('#N/D!') : i + 1; }
        let at = -1; for (let i = 0; i < t.length; i++) { const v = t[i]; if (typeof v !== typeof key) continue; if (type > 0 ? (v as number) <= (key as number) : (v as number) >= (key as number)) at = i; else if (type > 0) break; }
        return at < 0 ? new Err('#N/D!') : at + 1;
      }
      case 'SEQUENCE': {
        const R = n(0, 1), C = n(1, 1), st = n(2, 1), sp = n(3, 1); const e = bad(R, C, st, sp); if (e) return e;
        if (typeof R !== 'number' || typeof C !== 'number' || typeof st !== 'number' || typeof sp !== 'number') return new Err('#WARTOŚĆ!');
        if (R < 1 || C < 1) return new Err('#WARTOŚĆ!');
        const rows = Math.trunc(R), cols = Math.trunc(C);
        if (!Number.isSafeInteger(rows) || !Number.isSafeInteger(cols) ||
          rows > 1048576 || cols > 16384 || rows * cols > 2097152) return new Err('#LICZBA!');
        return Array.from({ length: rows }, (_, i) => Array.from({ length: cols }, (_, j) => finiteResult(st + (i * cols + j) * sp)));
      }
      case 'MDETERM': case 'MINVERSE': {
        if(args.length!==1)return new Err('#ARG!');
        const raw=rng(0),size=raw.length;
        if(!size||raw.some(row=>row.length!==size))return new Err('#ARG!');
        // Partial-pivot elimination is cubic. Bound work before allocation.
        if(size>200)return new Err('#LICZBA!');
        for(const row of raw)for(const v of row){
          if(isErr(v))return v;
          if(typeof v!=='number'||!Number.isFinite(v))return new Err('#ARG!');
        }
        const inverse=name==='MINVERSE',width=inverse?size*2:size;
        const a=(raw as number[][]).map((row,r)=>inverse?[...row,...Array.from({length:size},(_,c)=>Number(r===c))]:[...row]);
        let determinant=1;
        for(let i=0;i<size;i++){
          let pivot=i;
          for(let r=i+1;r<size;r++)if(Math.abs(a[r][i])>Math.abs(a[pivot][i]))pivot=r;
          if(a[pivot][i]===0)return inverse?new Err('#LICZBA!'):0;
          if(pivot!==i){[a[i],a[pivot]]=[a[pivot],a[i]];determinant=-determinant;}
          const d=a[i][i];
          if(!inverse){determinant*=d;if(!Number.isFinite(determinant))return new Err('#LICZBA!');}
          else for(let c=0;c<width;c++){a[i][c]/=d;if(!Number.isFinite(a[i][c]))return new Err('#LICZBA!');}
          for(let r=inverse?0:i+1;r<size;r++){
            if(r===i)continue;
            const factor=inverse?a[r][i]:a[r][i]/d;
            if(factor===0)continue;
            for(let c=inverse?0:i+1;c<width;c++){
              a[r][c]-=factor*a[i][c];
              if(!Number.isFinite(a[r][c]))return new Err('#LICZBA!');
            }
            a[r][i]=0;
          }
        }
        return inverse?a.map(row=>row.slice(size)):determinant;
      }
      case 'MUNIT': {
        if(args.length!==1)return new Err('#ARG!');
        const dim=n(0);if(isErr(dim))return dim;
        const size=Math.trunc(dim);
        if(size<1)return new Err('#ARG!');
        if(!Number.isSafeInteger(size)||size*size>2097152)return new Err('#LICZBA!');
        return Array.from({length:size},(_,r)=>Array.from({length:size},(_,c)=>Number(r===c)));
      }
      case 'MMULT': {
        if(args.length!==2)return new Err('#ARG!');
        const a=rng(0),b=rng(1);
        const h=a.length,k=a[0]?.length??0,w=b[0]?.length??0;
        if(!h||!k||!w||k!==b.length||a.some(row=>row.length!==k)||b.some(row=>row.length!==w))return new Err('#ARG!');
        if(h*w>2097152||h*k*w>10000000)return new Err('#LICZBA!');
        for(const matrix of [a,b])for(const row of matrix)for(const v of row){
          if(isErr(v))return v;
          if(typeof v!=='number'||!Number.isFinite(v))return new Err('#ARG!');
        }
        const aa=a as number[][],bb=b as number[][];
        return Array.from({length:h},(_,r)=>Array.from({length:w},(_,c)=>{
          let sum=0;
          for(let i=0;i<k;i++){sum+=aa[r][i]*bb[i][c];if(!Number.isFinite(sum))return new Err('#LICZBA!');}
          return sum;
        }));
      }
      case 'TRANSPOSE': return args.length ? transpose(rng(0)) : new Err('#ARG!');
      case 'TOCOL': case 'TOROW': {
        if(args.length<1||args.length>3)return new Err('#ARG!');
        const raw=this.ev(args[0],si),matrix=Array.isArray(raw)?raw:[[raw]];
        if(!matrix.length||!matrix[0]?.length)return new Err('#ARG!');
        const optional=(i:number)=>args[i]&&args[i].t!=='omitted'?this.num(this.ev(args[i],si)):0;
        const ignore=optional(1),scan=optional(2);
        if(isErr(ignore))return ignore;if(isErr(scan))return scan;
        if(![0,1,2,3].includes(ignore))return new Err('#ARG!');
        const flat:Val[]=[];
        const h=matrix.length,w=matrix[0].length,limit=name==='TOCOL'?1048576:16384;
        for(let i=0;i<h*w;i++){
          const r=scan?i%h:Math.floor(i/w),c=scan?Math.floor(i/h):i%w;
          const v=matrix[r][c];
          if((ignore&1)&&v===null||(ignore&2)&&isErr(v))continue;
          if(flat.length>=limit)return new Err('#LICZBA!');
          flat.push(v??0);
        }
        if(!flat.length)return new Err('#ARG!');
        return name==='TOCOL'?flat.map(v=>[v]):[flat];
      }
      case 'WRAPROWS': case 'WRAPCOLS': {
        if(args.length<2||args.length>3)return new Err('#ARG!');
        const raw=this.ev(args[0],si);
        if(isErr(raw))return raw;
        const source=Array.isArray(raw)?raw:[[raw]];
        if(!source.length||!source[0]?.length||(source.length>1&&source[0].length>1))return new Err('#ARG!');
        const count=this.num(this.ev(args[1],si));if(isErr(count))return count;
        const vector=source.flat(),k=Math.min(Math.trunc(count),vector.length);
        if(k<1)return new Err('#LICZBA!');
        const byRows=name==='WRAPROWS', groups=Math.ceil(vector.length/k);
        const height=byRows?groups:k,width=byRows?k:groups;
        if(height>1048576||width>16384||height*width>2097152)return new Err('#LICZBA!');
        const pad=args[2]?this.scalar(this.ev(args[2],si)):new Err('#N/D!');
        return Array.from({length:height},(_,r)=>Array.from({length:width},(_,c)=>{
          const index=byRows?r*k+c:c*k+r;
          return index<vector.length?vector[index]:pad;
        }));
      }
      case 'EXPAND': {
        if(args.length<2||args.length>4)return new Err('#ARG!');
        const raw=this.ev(args[0],si);
        if(isErr(raw))return raw;
        const source=Array.isArray(raw)?raw:[[raw]];
        if(!source.length||!source[0]?.length)return new Err('#ARG!');
        const size=(n:Node|undefined,original:number):number|Err=>{
          if(!n||n.t==='omitted')return original;
          const raw=this.scalar(this.ev(n,si));if(raw===null||raw==='')return original;
          const v=this.num(raw);if(isErr(v))return v;
          const k=Math.trunc(v);return k<original?new Err('#ARG!'):k;
        };
        const height=size(args[1],source.length),width=size(args[2],source[0].length);
        if(isErr(height))return height;if(isErr(width))return width;
        if(height>1048576||width>16384||height*width>2097152)return new Err('#LICZBA!');
        const pad=args[3]&&args[3].t!=='omitted'?this.scalar(this.ev(args[3],si)):new Err('#N/D!');
        return Array.from({length:height},(_,r)=>Array.from({length:width},(_,c)=>
          r<source.length&&c<source[0].length?source[r][c]:pad));
      }
      case 'TAKE': case 'DROP': {
        if(args.length<2||args.length>3)return new Err('#ARG!');
        const raw=this.ev(args[0],si);
        if(isErr(raw))return raw;
        const source=Array.isArray(raw)?raw:[[raw]];
        if(!source.length||!source[0]?.length)return new Err('#ARG!');
        const slice=(size:number,axis:Node|undefined):[number,number]|Err=>{
          if(!axis||axis.t==='omitted')return [0,size];
          const n=this.num(this.ev(axis,si));if(isErr(n))return n;
          const k=Math.trunc(n);
          if(!k)return new Err('#ARG!'); // empty array is not representable in this evaluator
          const amount=Math.min(Math.abs(k),size);
          if(name==='TAKE')return k>0?[0,amount]:[size-amount,size];
          return k>0?[amount,size]:[0,size-amount];
        };
        if(args.slice(1).every(a=>a.t==='omitted'))return new Err('#ARG!');
        const rows=slice(source.length,args[1]),cols=slice(source[0].length,args[2]);
        if(isErr(rows))return rows;if(isErr(cols))return cols;
        if(rows[0]===rows[1]||cols[0]===cols[1])return new Err('#ARG!');
        return source.slice(...rows).map(row=>row.slice(...cols));
      }
      case 'CHOOSECOLS': case 'CHOOSEROWS': {
        if(args.length<2)return new Err('#ARG!');
        const raw=this.ev(args[0],si);
        if(isErr(raw))return raw;
        const source=Array.isArray(raw)?raw:[[raw]];
        if(!source.length||!source[0]?.length)return new Err('#ARG!');
        const rows=name==='CHOOSEROWS',limit=rows?source.length:source[0].length;
        const picks:number[]=[];
        for(const a of args.slice(1))for(const v of this.cells(a,si)){
          const n=this.num(v);
          if(isErr(n))return n;
          const i=Math.trunc(n);
          if(!i||Math.abs(i)>limit)return new Err('#ARG!');
          picks.push(i<0?limit+i:i-1);
          const height=rows?picks.length:source.length,width=rows?source[0].length:picks.length;
          if(height>1048576||width>16384||height*width>2097152)return new Err('#LICZBA!');
        }
        if(!picks.length)return new Err('#ARG!');
        return rows?picks.map(i=>source[i].slice()):source.map(row=>picks.map(i=>row[i]));
      }
      case 'HSTACK': case 'VSTACK': {
        if(!args.length)return new Err('#ARG!');
        const horizontal=name==='HSTACK';
        const inputs:Val[][][]=[];
        let height=0,width=0;
        for(const a of args){
          const value=this.ev(a,si),matrix=Array.isArray(value)?value:[[value]];
          if(!matrix.length||!matrix[0]?.length)return new Err('#ARG!');
          const h=matrix.length,w=matrix[0].length;
          height=horizontal?Math.max(height,h):height+h;
          width=horizontal?width+w:Math.max(width,w);
          if(height>1048576||width>16384||height*width>2097152)return new Err('#LICZBA!');
          inputs.push(matrix);
        }
        const pad=()=>new Err('#N/D!');
        if(horizontal)return Array.from({length:height},(_,i)=>
          inputs.flatMap(m=>i<m.length?m[i]:Array.from({length:m[0].length},pad)));
        return inputs.flatMap(m=>m.map(row=>[...row,...Array.from({length:width-row.length},pad)]));
      }
      case 'UNIQUE': {
        if (!args.length) return new Err('#ARG!');
        const horizontal = n(1), single = n(2);
        if (isErr(horizontal)) return horizontal;
        if (isErr(single)) return single;
        const rows = horizontal ? transpose(rng(0)) : rng(0);
        const distinct = new Map<string,{row:Val[];count:number}>();
        for (const row of rows) {
          const key = JSON.stringify(row);
          const found = distinct.get(key);
          if (found) found.count++;
          else distinct.set(key,{row,count:1});
        }
        const out = Array.from(distinct.values()).filter(v => !single || v.count === 1).map(v => v.row);
        if (!out.length) return new Err('#N/D!');
        return horizontal ? transpose(out) : out;
      }
      case 'FILTER': {
        if (args.length < 2 || args.length > 3) return new Err('#ARG!');
        const a = rng(0), inc = rng(1);
        const byRow = inc.length === a.length && inc[0]?.length === 1;
        if (!byRow && !(inc.length === 1 && inc[0]?.length === a[0]?.length)) return new Err('#ARG!');
        const error = inc.flat().find(isErr); if (error) return error;
        // Reject non-coercible text rather than treating every nonempty string as true.
        const flags:boolean[]=[];
        for(const v of inc.flat()){
          if(v===null || v===''){flags.push(false);continue;}
          if(typeof v==='boolean'){flags.push(v);continue;}
          if(typeof v==='string' && /^(true|false)$/i.test(v.trim())){flags.push(/^true$/i.test(v.trim()));continue;}
          if(typeof v==='string' && !/^[+-]?(?:\d+(?:[.,]\d*)?|[.,]\d+)(?:e[+-]?\d+)?$/i.test(v.trim()))return new Err('#ARG!');
          const number=this.num(v);if(isErr(number))return number;flags.push(number!==0);
        }
        let out: Val[][];
        if (byRow) { out = a.filter((_, i) => flags[i]); }
        else { const cols = flags.map((include, j) => include ? j : -1).filter(j => j >= 0); out = a.map(row => cols.map(j => row[j])); }
        if (!out.length || !out[0].length) return args[2] ? this.scalar(this.ev(args[2], si)) : new Err('#N/D!');
        return out;
      }
      case 'SORTBY': {
        if(args.length<2)return new Err('#ARG!');
        if(this.invalidConditionalRef(args[0],si))return new Err('#ADR!');
        const data=rng(0),height=data.length,width=data[0]?.length??0;
        if(!height||!width||height*width>2097152)return new Err('#ARG!');
        if(height===1&&width===1){const err=data[0][0];if(isErr(err))return err;}
        const keys:{values:Val[];order:number}[]=[];
        let horizontal:boolean|undefined;
        for(let i=1;i<args.length;i+=2){
          if(args[i].t==='omitted')return new Err('#ARG!');
          if(this.invalidConditionalRef(args[i],si))return new Err('#ADR!');
          const grid=rng(i),cols=grid[0]?.length??0;
          const vertical=grid.length===height&&cols===1;
          const horiz=grid.length===1&&cols===width;
          if(!vertical&&!horiz)return new Err('#ARG!');
          const axis=horizontal??(!vertical&&horiz);
          if(axis?!horiz:!vertical)return new Err('#ARG!');
          horizontal=axis;
          const values=grid.flat(),err=values.find(isErr);if(err)return err;
          const order=args[i+1]?.t==='omitted'?1:n(i+1,1);
          if(isErr(order))return order;if(order!==1&&order!==-1)return new Err('#ARG!');
          keys.push({values,order});
        }
        const indices=Array.from({length:horizontal?width:height},(_,i)=>i);
        if(indices.length*keys.length>2097152)return new Err('#LICZBA!');
        const cmp=(a:Val,b:Val)=>{
          if(a===null||b===null)return a===b?0:a===null?1:-1;
          return compare(a,b,'=')?0:compare(a,b,'<')?-1:1;
        };
        indices.sort((a,b)=>{for(const k of keys){const c=cmp(k.values[a],k.values[b]);if(c)return c*k.order;}return a-b;});
        return horizontal?data.map(row=>indices.map(i=>row[i])):indices.map(i=>data[i]);
      }
      case 'SORT': {
        if (!args.length) return new Err('#ARG!');
        const index = n(1,1), order = n(2,1), horizontal = n(3);
        if (isErr(index)) return index;
        if (isErr(order)) return order;
        if (isErr(horizontal)) return horizontal;
        const a = horizontal ? transpose(rng(0)) : rng(0);
        const col = index - 1, desc = order === -1;
        if (!Number.isInteger(col) || col < 0 || col >= (a[0]?.length ?? 0) || Math.abs(order) !== 1) return new Err('#ARG!');
        const cmp = (x: Val, y: Val) => (typeof x === 'number' && typeof y === 'number' ? x - y : String(x ?? '').localeCompare(String(y ?? ''), 'pl'));
        const result = [...a].sort((r1, r2) => (desc ? -1 : 1) * cmp(r1[col], r2[col]));
        return horizontal ? transpose(result) : result;
      }
      case 'XLOOKUP': {
        if (args.length < 3 || args.length > 6) return new Err('#ARG!');
        const key = arg(0), mode = n(4), search = n(5, 1);
        if (isErr(key)) return key;
        if (isErr(mode)) return mode;
        if (isErr(search)) return search;
        if (![0, -1, 1, 2].includes(mode) || ![1, -1, 2, -2].includes(search)) return new Err('#ARG!');
        const range = rng(1), ret = rng(2), horizontal = range.length === 1;
        if (!horizontal && range[0]?.length !== 1) return new Err('#ARG!');
        const look = range.flat();
        if (look.length !== (horizontal ? ret[0]?.length : ret.length)) return new Err('#ARG!');
        const exact = mode === 2 ? exactLookup(key) : (v: Val) => compare(v, key, '=');
        let best = -1;
        for (let j = 0; j < look.length; j++) {
          const i = search < 0 ? look.length - 1 - j : j;
          const v = look[i];
          if (isErr(v)) return v;
          if (exact(v)) { best = i; break; }
          if (Math.abs(mode) !== 1 || typeof v !== typeof key) continue;
          if (compare(v, key, mode < 0 ? '<' : '>') &&
              (best < 0 || compare(v, look[best], mode < 0 ? '>' : '<'))) best = i;
        }
        if (best < 0) return args[3] ? arg(3) : new Err('#N/D!');
        const result = horizontal ? ret.map(row => [row[best] ?? 0]) : [ret[best].map(v => v ?? 0)];
        return result.length === 1 && result[0].length === 1 ? result[0][0] : result;
      }
      case 'CHOOSE': {
        const k = n(0); if (isErr(k)) return k;
        const index = Math.trunc(k);
        return index >= 1 && index <= 254 && args[index] ? this.ev(args[index], si) : new Err('#ARG!');
      }
      case 'ROW': case 'COLUMN': {
        if (args.length !== 1) return new Err('#ARG!');
        const a = this.conditionalRef(args[0]);
        if (a.t === 'badref') return new Err('#ADR!');
        if (a.t !== 'ref' && a.t !== 'range') return new Err('#ARG!');
        if (this.sheetIdx(a.sheet, si) < 0) return new Err('#ADR!');
        // Scalar evaluation returns the first row/column of a reference.
        return name === 'ROW' ? (a.t === 'ref' ? a.r : a.r1) + 1 : (a.t === 'ref' ? a.c : a.c1) + 1;
      }
      case 'SHEET': case 'SHEETS': {
        if(args.length>1)return new Err('#ARG!');
        if(!args.length)return name==='SHEET'?si+1:this.wb.sheets.length;
        const a=this.conditionalRef(args[0]);
        if(a.t==='badref')return new Err('#ADR!');
        if(a.t==='ref'||a.t==='range'){
          const i=this.sheetIdx(a.sheet,si);
          return i<0?new Err('#ADR!'):name==='SHEET'?i+1:1;
        }
        if(name==='SHEETS')return new Err('#ADR!');
        const v=arg(0);
        if(isErr(v))return v;
        if(typeof v!=='string'||!v)return new Err('#N/D!');
        const i=this.sheetIdx(v,si);
        return i<0?new Err('#N/D!'):i+1;
      }
      case 'ROWS': case 'COLUMNS': {
        if (args.length !== 1) return new Err('#ARG!');
        // Dimensions depend on the reference, not on the values inside its cells.
        const a = this.conditionalRef(args[0]);
        if (a.t === 'badref') return new Err('#ADR!');
        if (a.t === 'ref' || a.t === 'range') {
          if (this.sheetIdx(a.sheet,si)<0) return new Err('#ADR!');
          if (a.t === 'ref') return 1;
          return name === 'ROWS' ? a.r2-a.r1+1 : a.c2-a.c1+1;
        }
        const v = this.ev(args[0],si);
        if (isErr(v)) return v;
        if (!Array.isArray(v)) return 1;
        return name === 'ROWS' ? v.length : v[0]?.length ?? 0;
      }
      // ---- daty
      case 'WORKDAY.INTL': case 'NETWORKDAYS.INTL': {
        if(args.length<2||args.length>4)return new Err('#ARG!');
        const av=n(0),bv=n(1);if(isErr(av))return av;if(isErr(bv))return bv;
        const a=Math.trunc(av),b=Math.trunc(bv),max=2958465;
        if(a<0||a>max||(name==='NETWORKDAYS.INTL'&&(b<0||b>max)))return new Err('#LICZBA!');
        const weekend=args[2]?arg(2):1;if(isErr(weekend))return weekend;
        let mask:string;
        if(typeof weekend==='string'){
          if(!/^[01]{7}$/.test(weekend))return new Err('#ARG!');
          mask=weekend;
        }else if(typeof weekend==='number'&&Number.isInteger(weekend)){
          const starts:Record<number,number>={1:5,2:6,3:0,4:1,5:2,6:3,7:4,11:6,12:0,13:1,14:2,15:3,16:4,17:5};
          const start=starts[weekend];if(start===undefined)return new Err('#LICZBA!');
          mask=Array.from({length:7},(_,i)=>i===start||(weekend<8&&i===(start+1)%7)?'1':'0').join('');
        }else return new Err('#ARG!');
        const perWeek=mask.split('0').length-1;
        const work=(day:number)=>mask[((day+5)%7+7)%7]==='0';
        const holidays=new Set<number>();
        if(args[3])for(const v of this.cells(args[3],si)){
          if(isErr(v))return v;
          if(v===null||v==='')continue;
          if(typeof v!=='number'||v<0||v>max)return new Err('#ARG!');
          const d=Math.floor(v);if(work(d))holidays.add(d);
        }
        const count=(lo:number,hi:number)=>{
          if(hi<lo)return 0;
          const weeks=Math.floor((hi-lo+1)/7);
          let total=weeks*perWeek;
          for(let d=lo+weeks*7;d<=hi;d++)if(work(d))total++;
          for(const d of holidays)if(d>=lo&&d<=hi)total--;
          return total;
        };
        if(name==='NETWORKDAYS.INTL')return a<=b?count(a,b):-count(b,a)||0;
        if(!perWeek)return new Err('#ARG!');
        if(!b)return a;
        const dir=Math.sign(b),need=Math.abs(b),limit=dir>0?max-a:a;
        const reached=(distance:number)=>dir>0?count(a+1,a+distance):count(a-distance,a-1);
        if(need>reached(limit))return new Err('#LICZBA!');
        let lo=1,hi=limit;
        while(lo<hi){const mid=Math.floor((lo+hi)/2);if(reached(mid)>=need)hi=mid;else lo=mid+1;}
        return a+dir*lo;
      }
      case 'DAYS360': {
        if(args.length<2||args.length>3)return new Err('#ARG!');
        const a=n(0),b=n(1),method=args[2]?arg(2):false;
        if(isErr(a))return a;if(isErr(b))return b;if(isErr(method))return method;
        if(a<0||b<0||a>=2958466||b>=2958466)return new Err('#LICZBA!');
        const d1=serialDate(Math.floor(a)),d2=serialDate(Math.floor(b));
        const last=(d:Date)=>d.getUTCDate()===new Date(Date.UTC(d.getUTCFullYear(),d.getUTCMonth()+1,0)).getUTCDate();
        let x=d1.getUTCDate(),y=d2.getUTCDate(),months=(d2.getUTCFullYear()-d1.getUTCFullYear())*12+d2.getUTCMonth()-d1.getUTCMonth();
        if(this.truthy(method)){x=Math.min(x,30);y=Math.min(y,30);}
        else {if(last(d1))x=30;if(last(d2)){if(x<30){months++;y=1;}else y=30;}}
        return 30*months+y-x;
      }
      case 'WORKDAY': case 'NETWORKDAYS': {
        if (args.length < 2) return new Err('#ARG!');
        const a = n(0), b = n(1);
        if (isErr(a)) return a;
        if (isErr(b)) return b;
        const start = Math.floor(a), end = Math.trunc(b);
        if (!Number.isFinite(start) || !Number.isFinite(end) || Math.abs(start) > 1e8 || Math.abs(end) > 1e8) return new Err('#LICZBA!');
        const holidays = new Set<number>();
        const weekday = (day: number) => ((day + 5) % 7 + 7) % 7 < 5;
        if (args[2]) for (const value of rng(2).flat()) {
          if (isErr(value)) return value;
          if (typeof value === 'number' && weekday(Math.floor(value))) holidays.add(Math.floor(value));
        }
        if (name === 'NETWORKDAYS') {
          const lo = Math.min(start,end), hi = Math.max(start,end);
          const weeks = Math.floor((hi-lo+1)/7);
          let total = weeks*5;
          for (let day = lo+weeks*7; day <= hi; day++) if (weekday(day)) total++;
          for (const day of holidays) if (day >= lo && day <= hi) total--;
          return start > end && total ? -total : total;
        }
        if (!end) return start;
        const direction = Math.sign(end);
        const weeks = Math.floor((Math.abs(end)-1)/5);
        let day = start + direction*weeks*7, left = Math.abs(end)-weeks*5;
        for (const h of holidays) if ((h-start)*direction > 0 && (day-h)*direction >= 0) left++;
        while (left) {
          day += direction;
          if (weekday(day) && !holidays.has(day)) left--;
        }
        return day;
      }
      case 'WEEKNUM': {
        if(args.length<1||args.length>2)return new Err('#ARG!');
        const value=n(0),mode=n(1,1);
        if(isErr(value))return value;if(isErr(mode))return mode;
        if(value<1||value>=2958466)return new Err('#LICZBA!');
        const d=serialDate(Math.floor(value));
        if(!Number.isFinite(d.getTime()))return new Err('#LICZBA!');
        if(mode===21){
          d.setUTCDate(d.getUTCDate()+4-(d.getUTCDay()||7));
          return NUM(Math.floor((d.getTime()-Date.UTC(d.getUTCFullYear(),0,1))/604800000)+1);
        }
        const start=mode===1?0:mode===2?1:Number.isInteger(mode)&&mode>=11&&mode<=17?(mode-10)%7:-1;
        if(start<0)return new Err('#LICZBA!');
        const jan=new Date(Date.UTC(d.getUTCFullYear(),0,1));
        const offset=(jan.getUTCDay()-start+7)%7;
        return Math.floor(((d.getTime()-jan.getTime())/86400000+offset)/7)+1;
      }
      case 'ISOWEEKNUM': {
        const value = n(0); if (isErr(value)) return value;
        const d = serialDate(Math.floor(value));
        d.setUTCDate(d.getUTCDate() + 4 - (d.getUTCDay() || 7));
        return NUM(Math.floor((d.getTime() - Date.UTC(d.getUTCFullYear(),0,1))/604800000)+1);
      }
      case 'DATE': {
        if (args.length !== 3) return new Err('#ARG!');
        const y = n(0), m = n(1), d = n(2); if (bad(y,m,d)) return bad(y,m,d)!;
        const year = Math.trunc(y as number);
        if (year < 0 || year >= 10000) return new Err('#LICZBA!');
        const serial = toSerial(year < 1900 ? year + 1900 : year, Math.trunc(m as number), Math.trunc(d as number));
        return NUM(serial);
      }
      case 'YEAR': case 'MONTH': case 'DAY': { const x = n(0); if (isErr(x)) return x; const d = serialDate(x); return name === 'YEAR' ? d.getUTCFullYear() : name === 'MONTH' ? d.getUTCMonth() + 1 : d.getUTCDate(); }
      case 'WEEKDAY': { const x = n(0), t = n(1, 1); if (bad(x, t)) return bad(x, t)!; const wd = serialDate(x as number).getUTCDay(); if (t === 3) return (wd + 6) % 7;
        if (t === 1) return wd + 1;
        if (t === 2) return (wd + 6) % 7 + 1;
        if (typeof t === 'number' && Number.isInteger(t) && t >= 11 && t <= 17) return (wd + 17 - t) % 7 + 1;
        return new Err('#LICZBA!'); }
      case 'EDATE': case 'EOMONTH': {
        const x = n(0), k = n(1); if (bad(x, k)) return bad(x, k)!; const d = serialDate(x as number);
        const base = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + Math.trunc(k as number), 1));
        if (name === 'EOMONTH') return toSerial(base.getUTCFullYear(), base.getUTCMonth() + 2, 0);
        const last = new Date(Date.UTC(base.getUTCFullYear(), base.getUTCMonth() + 1, 0)).getUTCDate();
        return toSerial(base.getUTCFullYear(), base.getUTCMonth() + 1, Math.min(d.getUTCDate(), last));
      }
      case 'DAYS': { const a = n(0), b = n(1); return bad(a, b) ?? Math.floor(a as number) - Math.floor(b as number); }
      case 'DATEDIF': {
        if (args.length !== 3) return new Err('#ARG!');
        const a = n(0), b = n(1); if (bad(a, b)) return bad(a, b)!;
        const unit = arg(2); if (isErr(unit)) return unit;
        const u = this.str(unit).toUpperCase();
        if ((a as number) > (b as number)) return new Err('#LICZBA!');
        const d1 = serialDate(a as number), d2 = serialDate(b as number);
        let months = (d2.getUTCFullYear() - d1.getUTCFullYear()) * 12 + d2.getUTCMonth() - d1.getUTCMonth(); if (d2.getUTCDate() < d1.getUTCDate()) months--;
        if (u === 'YM') return months % 12;
        if (u === 'YD') {
          const base = (year: number) => toSerial(year,d1.getUTCMonth()+1,d1.getUTCDate());
          const year = d2.getUTCFullYear();
          return Math.floor(b as number) - base(base(year) > (b as number) ? year-1 : year);
        }
        if (u === 'D') return Math.floor(b as number) - Math.floor(a as number); if (u === 'M') return months; if (u === 'Y') return Math.floor(months / 12);
        return new Err('#LICZBA!');
      }
      case 'HOUR': case 'MINUTE': case 'SECOND': { const x = n(0); if (isErr(x)) return x; const t = Math.round((x - Math.floor(x)) * 86400) % 86400; return name === 'HOUR' ? Math.floor(t / 3600) : name === 'MINUTE' ? Math.floor(t / 60) % 60 : t % 60; }
      case 'TIME': {
        if (args.length !== 3) return new Err('#ARG!');
        const h = n(0), m = n(1), s = n(2); if (bad(h,m,s)) return bad(h,m,s)!;
        const parts = [h,m,s].map(v=>Math.trunc(v as number));
        const total = parts[0]*3600 + parts[1]*60 + parts[2];
        if (parts.some(v=>Math.abs(v)>32767) || total < 0) return new Err('#LICZBA!');
        return (total % 86400) / 86400;
      }
      // ---- finanse
      case 'DOLLARDE': case 'DOLLARFR': {
        if(args.length!==2)return new Err('#ARG!');
        const amount=n(0),fraction=n(1);
        if(isErr(amount))return amount;
        if(isErr(fraction))return fraction;
        if(fraction<0)return new Err('#LICZBA!');
        const denom=Math.trunc(fraction);
        if(!denom)return new Err('#DZIEL/0!');
        if(!Number.isSafeInteger(denom))return new Err('#LICZBA!');
        const whole=Math.trunc(amount),part=amount-whole;
        const scale=10**Math.ceil(Math.log10(denom));
        return NUM(whole+part*(name==='DOLLARDE'?scale/denom:denom/scale));
      }
      case 'FVSCHEDULE': {
        if (args.length!==2) return new Err('#ARG!');
        const principal=n(0); if (isErr(principal)) return principal;
        let result=principal;
        for (const rate of this.cells(args[1],si)) {
          if (isErr(rate)) return rate;
          if (rate===null) continue;
          if (typeof rate!=='number') return new Err('#ARG!');
          result *= 1+rate;
        }
        return NUM(result);
      }
      case 'MIRR': {
        if (args.length!==3) return new Err('#ARG!');
        const finance=n(1), reinvest=n(2);
        if (isErr(finance)) return finance;
        if (isErr(reinvest)) return reinvest;
        const values=this.cells(args[0],si);
        const err=values.find(isErr); if (err) return err;
        let costs=0, proceeds=0, periods=0;
        for (const v of values) {
          if (typeof v!=='number') continue;
          proceeds=proceeds*(1+reinvest)+Math.max(0,v);
          if (v<0) costs-=v/(1+finance)**periods;
          periods++;
        }
        if (!costs || !proceeds || periods<2) return new Err('#DZIEL/0!');
        return NUM((proceeds/costs)**(1/(periods-1))-1);
      }
      case 'RRI': case 'PDURATION': case 'ISPMT': case 'DDB': case 'NPER':
      case 'IPMT': case 'PPMT': case 'CUMIPMT': case 'CUMPRINC': {
        const cumulative = name==='CUMIPMT' || name==='CUMPRINC';
        const minArgs = cumulative ? 6 : ['NPER','RRI','PDURATION'].includes(name) ? 3 : 4;
        const maxArgs = ['NPER','DDB'].includes(name) ? 5 : ['IPMT','PPMT'].includes(name) ? 6 : minArgs;
        if (args.length<minArgs || args.length>maxArgs) return new Err('#ARG!');
        const v:number[]=[];
        for (let i=0;i<6;i++) {
          const value=n(i,name==='DDB' && i===4 ? 2 : 0);
          if (isErr(value)) return value;
          v.push(value);
        }
        const [a,b,c,d,e,f]=v;
        const invalid = new Err('#LICZBA!');
        if (name==='RRI') return a<=0 || b===0 || c/b<0 ? invalid : NUM((c/b)**(1/a)-1);
        if (name==='PDURATION') return a<=0 || b<=0 || c<=0 ? invalid : NUM((Math.log(c)-Math.log(b))/Math.log1p(a));
        if (name==='ISPMT') return c===0 ? new Err('#DZIEL/0!') : NUM(-d*a*(1-b/c));
        if (name==='DDB') {
          if (a<0 || b<0 || c<=0 || d<1 || d>c || e<=0) return invalid;
          const rate=Math.min(1,e/c), opening=a*(1-rate)**(d-1);
          return NUM(Math.max(0,Math.min(opening*rate,opening-b)));
        }
        if (name==='NPER') {
          if (a===0) return b===0 ? new Err('#DZIEL/0!') : NUM(-(c+d)/b);
          if (a<=-1) return invalid;
          const payment=b*(1+(e ? a : 0));
          return NUM(Math.log((payment-a*d)/(payment+a*c))/Math.log1p(a));
        }
        const rate=a, periods=cumulative ? b : c, principal=cumulative ? c : d;
        const first=cumulative ? Math.trunc(d) : b, last=cumulative ? Math.trunc(e) : b;
        const future=cumulative ? 0 : e;
        if (periods<=0 || first<1 || last>periods || last<first || rate<=-1) return invalid;
        if (cumulative && (rate<=0 || principal<=0 || (f!==0 && f!==1))) return invalid;
        const due=f!==0, factor=due ? 1+rate : 1;
        const growth=(k:number)=>Math.expm1(k*Math.log1p(rate));
        const payment=rate===0 ? -(principal+future)/periods :
          -rate*(principal*(1+growth(periods))+future)/(factor*growth(periods));
        const interest=(period:number) => {
          if (rate===0 || (due && period===1)) return 0;
          const g=growth(period-1);
          return -(principal*rate*(1+g)+payment*factor*g)/factor;
        };
        if (!cumulative) return NUM(name==='IPMT' ? interest(first) : payment-interest(first));
        // Principal installments after the initial payment form a geometric series.
        const start = due && first===1 ? 2 : first;
        const paid = (start>first ? payment : 0) +
          (start>last ? 0 : (payment-interest(start))*growth(last-start+1)/rate);
        return NUM(name==='CUMPRINC' ? paid : payment*(last-first+1)-paid);
      }
      case 'PMT': case 'FV': case 'PV': {
        const r = n(0), np = n(1), a = n(2), b = n(3, 0), ty = n(4, 0); if (bad(r, np, a, b, ty)) return bad(r, np, a, b, ty)!;
        const R = r as number, N = np as number, A = a as number, B = b as number, T = ty as number;
        const growth = R > -1 ? Math.expm1(N * Math.log1p(R)) : Math.pow(1 + R,N) - 1;
        const f = R > -1 ? Math.exp(N * Math.log1p(R)) : Math.pow(1 + R,N);
        const ann = R === 0 ? N : (1 + R*T) * (growth/R);
        if (name === 'PMT') return ann === 0 ? new Err('#DZIEL/0!') : -(B + A*f) / ann;   // A = wartość bieżąca, B = przyszła
        if (name === 'FV') return R === 0 ? -(B + A * N) : -(B * f + A * ann);                                // A = rata, B = wartość bieżąca
        return R === 0 ? -(B + A * N) : -(B + A * ann) / f;                                                   // A = rata, B = wartość przyszła
      }
      case 'NPV': { const r = n(0); if (isErr(r)) return r; const values = args.slice(1).flatMap((_, i) => rng(i + 1).flat()); const error = values.find(isErr); if (error) return error; const vs = values.filter((v): v is number => typeof v === 'number'); return vs.reduce((s, v, i) => s + v / Math.pow(1 + r, i + 1), 0); }
      default: return new Err('#NAZWA?');
    }
  }

  truthy(v: Val): boolean {
    if (typeof v === 'string') return /^(true|prawda)$/i.test(v) || (v !== '' && !/^(false|fałsz)$/i.test(v) && Number(v) !== 0 && !Number.isNaN(Number(v)));
    return !!v;
  }
}

function compare(a: Val, b: Val, op: string): boolean {
  const norm = (v: Val) => (v === null ? '' : v);
  let x = norm(a), y = norm(b);
  if (typeof x === 'string' && typeof y === 'string') { x = x.toLowerCase(); y = y.toLowerCase(); }
  else if (typeof x !== typeof y) { // liczby < tekst < logiczne
    const rank = (v: unknown) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2);
    if (x === '' && typeof y === 'number') x = 0; else if (y === '' && typeof x === 'number') y = 0;
    else { x = rank(x); y = rank(y); }
  }
  switch (op) {
    case '=': return x === y; case '<>': return x !== y;
    case '<': return x < y; case '>': return x > y; case '<=': return x <= y; default: return x >= y;
  }
}

// Tokenize escaped wildcards separately; avoid an exponentially backtracking regex.
function wildcardTokens(key: string) {
  const source = Array.from(key.toLowerCase());
  const pattern: { kind: 'literal' | 'star' | 'any'; value?: string }[] = [];
  for (let i=0; i<source.length; i++) {
    const ch = source[i];
    if (ch === '~' && ['~','*','?'].includes(source[i+1])) {
      pattern.push({kind:'literal',value:source[++i]});
    } else if (ch === '*') {
      if (pattern.at(-1)?.kind !== 'star') pattern.push({kind:'star'});
    } else if (ch === '?') pattern.push({kind:'any'});
    else pattern.push({kind:'literal',value:ch});
  }
  return pattern;
}

// SEARCH matches a wildcard pattern at any position, including literal escaped
// wildcards. The suffix DP uses bounded work and two rows, not a backtracking regex.
function searchWildcard(key:string,text:string,start:number):number|Err {
  if (!/[*?]|~~/.test(key)) return text.toLowerCase().indexOf(key.toLowerCase(),start);
  const pattern=wildcardTokens(key);
  const chars=Array.from(text.slice(start).toLowerCase());
  if ((chars.length+1)*pattern.length>16_000_000) return new Err('#ARG!');
  let next=new Uint8Array(chars.length+1).fill(1);
  let row=new Uint8Array(chars.length+1);
  for(let i=pattern.length-1;i>=0;i--){
    const t=pattern[i];
    row[chars.length]=t.kind==='star'?next[chars.length]:0;
    for(let j=chars.length-1;j>=0;j--){
      row[j]=t.kind==='star'?(next[j]||row[j+1]):
        (t.kind==='any'||t.value===chars[j])?next[j+1]:0;
    }
    [row,next]=[next,row];
  }
  const pos=next.indexOf(1);
  if(pos<0)return -1;
  // Convert the case-folded position back to an offset in the original string.
  let offset=start,folded=0;
  for(const ch of text.slice(start)){
    if(folded>=pos)break;
    folded+=Array.from(ch.toLowerCase()).length;
    offset+=ch.length;
  }
  return offset;
}

// Exact lookup text is not a SUMIF criterion: comparison prefixes are literal.
function exactLookup(key: Val): (v: Val) => boolean {
  if (typeof key !== 'string') return v => !isErr(v) && compare(v,key,'=');
  const pattern=wildcardTokens(key);
  return v => {
    if (typeof v !== 'string') return false;
    const chars=Array.from(v.toLowerCase());
    let i=0,j=0,star=-1,retry=0;
    while (i<chars.length) {
      const t=pattern[j];
      if (t?.kind==='any' || (t?.kind==='literal' && t.value===chars[i])) {i++;j++;}
      else if (t?.kind==='star') {star=j++;retry=i;}
      else if (star>=0) {j=star+1;i=++retry;}
      else return false;
    }
    while (pattern[j]?.kind==='star') j++;
    return j===pattern.length;
  };
}

function criterion(c: Val): (v: Val) => boolean {
  if (typeof c === 'string') {
    const m = /^(<>|<=|>=|=|<|>)(.*)$/.exec(c);
    if (m) {
      if ((m[1] === '=' || m[1] === '<>') && /[*?]|~~/.test(m[2])) {
        const match = exactLookup(m[2]);
        return v => !isErr(v) && (m[1] === '=' ? match(v) : !match(v));
      }
      const rhs = m[2] !== '' && !Number.isNaN(Number(m[2])) ? Number(m[2]) : m[2];
      return (v) => compare(v, rhs, m[1]);
    }
    if (/[*?]|~~/.test(c)) return exactLookup(c);
  }
  return (v) => compare(v, c, '=');
}

// ---------------- narzędzia: przepisywanie referencji ----------------
/** Zamienia referencje w formule funkcją f(sheet, r, c) -> tekst; reszta formuły bez zmian. */
export function mapRefs(src: string, f: (sheet: string | undefined, c1: string, r1: string, c2: string | undefined, r2: string | undefined, raw: string) => string): string {
  const re = /("([^"]|"")*")|((?:'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_]*)!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?::(\$?)([A-Za-z]{1,3})(\$?)(\d+))?(?![\p{L}\p{N}_(])/gu;
  return src.replace(re, (m, str, _a, sheetPart, d1, c1, d2, r1, d3, c2, d4, r2, offset) => {
    if (str || (offset && /[\p{L}\p{N}_.]/u.test(src[offset-1]))) return m;
    const sheet = sheetPart ? sheetPart.slice(0, -1).replace(/^'|'$/g, '').replace(/''/g, "'") : undefined;
    return f(sheet, d1 + c1.toUpperCase(), d2 + r1, c2 ? d3 + c2.toUpperCase() : undefined, c2 ? d4 + r2 : undefined, m);
  });
}

/** Przesuwa referencje względne (jak przy kopiowaniu komórki o dr, dc). */
export function shiftFormula(src: string, dr: number, dc: number): string {
  const sh = (c: string, r: string): string => {
    const ac = c.startsWith('$'), ar = r.startsWith('$');
    const ci = colIndex(c.replace('$', '')) + (ac ? 0 : dc);
    const ri = parseInt(r.replace('$', ''), 10) + (ar ? 0 : dr);
    if (ci < 0 || ci >= 16384 || ri < 1 || ri > 1048576) return '#REF!';
    return `${ac ? '$' : ''}${colName(ci)}${ar ? '$' : ''}${ri}`;
  };
  return mapRefs(src, (sheet, c1, r1, c2, r2) => {
    const pre = sheetPrefix(sheet);
    const a=sh(c1,r1), b=c2 ? sh(c2,r2!) : '';
    return a==='#REF!' || b==='#REF!' ? '#REF!' : pre+a+(b?':'+b:'');
  });
}

/** Poprawia referencje po wstawieniu (delta>0) lub usunięciu (delta<0) wierszy/kolumn w arkuszu targetSheet. */
export function adjustFormula(src: string, curSheet: string, targetSheet: string, axis: 'row' | 'col', index: number, delta: number): string {
  const part = (s: string) => { const m = /^(\$?)([A-Za-z]+|\d+)$/.exec(s)!; return { abs: m[1], v: m[2] }; };
  const adj = (i: number, isEnd: boolean, single: boolean): number | null => {
    if (delta > 0) return i >= index ? i + delta : i;
    const n = -delta;
    if (i < index) return i;
    if (i >= index + n) return i - n;
    return single ? null : isEnd ? index - 1 : index;
  };
  return mapRefs(src, (sheet, c1, r1, c2, r2) => {
    if ((sheet ?? curSheet).toLowerCase() !== targetSheet.toLowerCase()) {
      const pre = sheetPrefix(sheet);
      return pre + c1 + r1 + (c2 ? ':' + c2 + r2 : '');
    }
    const one = (c: string, r: string, isEnd: boolean, single: boolean): string | null => {
      const cc = part(c), rr = part(r);
      let ci = colIndex(cc.v), ri = parseInt(rr.v, 10) - 1;
      const na = axis === 'col' ? adj(ci, isEnd, single) : adj(ri, isEnd, single);
      if (na === null || na < 0 || na >= (axis==='col'?16384:1048576)) return null;
      if (axis === 'col') ci = na; else ri = na;
      return `${cc.abs}${colName(ci)}${rr.abs}${ri + 1}`;
    };
    const pre = sheetPrefix(sheet);
    if (!c2) { const a = one(c1, r1, false, true); return a ? pre + a : '#REF!'; }
    const value = (c:string,r:string) => axis==='col' ? colIndex(part(c).v) : Number(part(r).v)-1;
    const start=value(c1,r1), end=value(c2,r2!);
    if (delta<0 && Math.min(start,end)>=index && Math.max(start,end)<index-delta) return '#REF!';
    const a = one(c1,r1,start>end,false), b = one(c2,r2!,start<=end,false);
    if (!a || !b) return '#REF!';
    return pre + a + ':' + b;
  });
}

/** Formuła wpisana przez użytkownika -> postać zapisywana w plikach (angielskie nazwy, przecinki). */
export function normalizeFormula(src: string): string {
  return src.split(/("(?:[^"]|"")*"|'(?:[^']|'')*')/).map((part, i) => {
    if (i % 2) return part;
    return part
      .replace(/;/g, ',')
      .replace(/[\p{L}_][\p{L}\p{N}_.]*(?=\()/gu, (id) => PL[id.toUpperCase()] ?? id.toUpperCase())
      .replace(/\b(PRAWDA|FAŁSZ)\b/giu, (w) => (w.toUpperCase() === 'PRAWDA' ? 'TRUE' : 'FALSE'));
  }).join('');
}

/** Dla Excela: LET/LAMBDA -> _xlfn.* i parametry z prefiksem _xlpm. */
const XL_FN = /^(RRI|PDURATION|PHI|GAUSS|XLOOKUP|LET|LAMBDA|MAP|REDUCE|SCAN|BYROW|BYCOL|MAKEARRAY)$/i;
export function xlLet(f: string): string {
  if (!/\b(RRI|PDURATION|PHI|GAUSS|XLOOKUP|LET|LAMBDA|MAP|REDUCE|SCAN|BYROW|BYCOL|MAKEARRAY)\s*\(/i.test(f)) return f;
  let toks: Tok[];
  try { toks = tokenize(f); } catch { return f; }
  const names = new Set<string>();
  const stack: { kind: 'let' | 'lambda' | 'other'; arg: number }[] = [];
  toks.forEach((t, i) => {
    if (t.t === 'lp') { const p = toks[i - 1]; stack.push({ kind: p?.t === 'id' && /^LET$/i.test(p.v) ? 'let' : p?.t === 'id' && /^LAMBDA$/i.test(p.v) ? 'lambda' : 'other', arg: 0 }); }
    else if (t.t === 'rp') stack.pop();
    else if (t.t === 'sep' && stack.length) stack[stack.length - 1].arg++;
    else if (t.t === 'id' && stack.length) {
      const top = stack[stack.length - 1]; const prev = toks[i - 1], next = toks[i + 1];
      const whole = (prev?.t === 'lp' || prev?.t === 'sep') && (next?.t === 'sep' || next?.t === 'rp');
      if (top.kind === 'let' && top.arg % 2 === 0 && next?.t === 'sep') names.add(t.v.toLowerCase());
      else if (top.kind === 'lambda' && whole && next?.t === 'sep') names.add(t.v.toLowerCase());
    }
  });
  return toks.map((t, i) => {
    if (t.t === 'str') return '"' + t.v.replace(/"/g, '""') + '"';
    if (t.t === 'sep') return ',';
    if (t.t === 'id') {
      if (toks[i + 1]?.t === 'lp') return XL_FN.test(t.v) ? '_xlfn.' + t.v.toUpperCase() : names.has(t.v.toLowerCase()) ? '_xlpm.' + t.v : t.v;
      if (names.has(t.v.toLowerCase())) return '_xlpm.' + t.v;
    }
    return t.v;
  }).join('');
}
:'')+colName(c-1)+(absR?'
        if (args.length < 2) return new Err('#ARG!');
        const r = n(1); if (isErr(r)) return r;
        const radix = Math.trunc(r);
        if (radix < 2 || radix > 36) return new Err('#LICZBA!');
        if (name === 'DECIMAL') {
          const value = arg(0); if (isErr(value)) return value;
          const digits = this.str(value).trim();
          if (!digits || digits.length > 255 || !/^[a-z0-9]+$/i.test(digits)) return new Err('#LICZBA!');
          let result = 0;
          for (const c of digits) {
            const digit = parseInt(c,36);
            if (digit >= radix) return new Err('#LICZBA!');
            result = result * radix + digit;
          }
          return NUM(result);
        }
        const value = n(0), width = n(2,0);
        if (isErr(value)) return value;
        if (isErr(width)) return width;
        if (value < 0 || value > Number.MAX_SAFE_INTEGER || width < 0 || width > 255) return new Err('#LICZBA!');
        return Math.trunc(value).toString(radix).toUpperCase().padStart(Math.trunc(width),'0');
      }
      case 'UNICODE': case 'UNICHAR': {
        if (!args.length) return new Err('#ARG!');
        if (name === 'UNICODE') {
          const text = arg(0); if (isErr(text)) return text;
          return this.str(text).codePointAt(0) ?? new Err('#ARG!');
        }
        const code = n(0); if (isErr(code)) return code;
        const k = Math.trunc(code);
        return k < 1 || k > 0x10ffff || (k >= 0xd800 && k <= 0xdfff) ? new Err('#ARG!') : String.fromCodePoint(k);
      }
      case 'CHAR': {
        if (!args.length) return new Err('#ARG!');
        const value = n(0); if (isErr(value)) return value;
        const k = Math.trunc(value);
        return !Number.isFinite(k) || k < 1 || k > 255 ? new Err('#ARG!') : String.fromCodePoint(k);
      }
      case 'CODE': { const v = arg(0); return isErr(v) ? v : this.str(v).codePointAt(0) ?? new Err('#ARG!'); }
      case 'NUMBERVALUE': {
        if(args.length<1||args.length>3)return new Err('#ARG!');
        const value=arg(0);if(isErr(value))return value;
        const locale=new Intl.NumberFormat().formatToParts(1234.5);
        const defaultDecimal=locale.find(p=>p.type==='decimal')?.value??'.';
        const defaultGroup=locale.find(p=>p.type==='group')?.value??',';
        const sep=(i:number,d:string):string|Err=>{
          if(!args[i]||args[i].t==='omitted')return d;
          const v=arg(i);if(isErr(v))return v;
          return Array.from(this.str(v))[0]??new Err('#ARG!');
        };
        const decimal=sep(1,defaultDecimal),group=sep(2,defaultGroup);
        if(isErr(decimal))return decimal;if(isErr(group))return group;
        if(decimal===group||/[\d+%\-]/.test(decimal)||/[\d+%\-]/.test(group))return new Err('#ARG!');
        let raw=this.str(value).replace(/\s/g,'');
        if(!raw)return 0;
        let percents=0;while(raw.endsWith('%')){percents++;raw=raw.slice(0,-1);}
        const parts=raw.split(decimal);
        if(parts.length>2||(parts.length===2&&parts[1].includes(group)))return new Err('#ARG!');
        const left=parts[0].split(group).join('');
        const numeric=left+(parts.length===2?'.'+parts[1]:'');
        if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(numeric))return new Err('#ARG!');
        const number=Number(numeric);
        if(!Number.isFinite(number))return new Err('#LICZBA!');
        return number*100**(-percents);
      }
      case 'VALUE': {
        if (args.length !== 1) return new Err('#ARG!');
        const v = arg(0); if (isErr(v) || typeof v === 'number') return v;
        const raw = this.str(v).replace(/\s/g, '').replace(',', '.');
        const percent = raw.endsWith('%'), numeric = percent ? raw.slice(0,-1) : raw;
        if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(numeric)) return new Err('#ARG!');
        const value = Number(numeric);
        if (!Number.isFinite(value)) return new Err('#LICZBA!');
        return percent ? value / 100 : value;
      }
      case 'TEXTBEFORE': case 'TEXTAFTER': {
        if(args.length<2||args.length>6)return new Err('#ARG!');
        const value=arg(0),delimiter=arg(1);
        if(isErr(value))return value;if(isErr(delimiter))return delimiter;
        const optional=(i:number,d:number)=>args[i]?.t==='omitted'?d:n(i,d);
        const count=optional(2,1),mode=optional(3,0),end=optional(4,0);
        if(isErr(count))return count;if(isErr(mode))return mode;if(isErr(end))return end;
        const instance=Math.trunc(count),text=this.str(value),delim=this.str(delimiter);
        if(!instance||![0,1].includes(mode)||![0,1].includes(end))return new Err('#ARG!');
        if(!text)return '';
        if(!delim)return name==='TEXTBEFORE'?(instance>0?'':text):(instance>0?text:'');
        if(Math.abs(instance)>text.length)return new Err('#ARG!');
        if(text.length>32767||delim.length>32767)return new Err('#ARG!');
        const escaped=delim.replace(/[.*+?^$\{\}()|[\]\\]/g,'\\$&');
        // A lookahead enumerates overlapping candidates without losing original Unicode offsets.
        const positions=Array.from(text.matchAll(new RegExp('(?=('+escaped+'))',mode?'giu':'gu')),
          m=>({at:m.index!,len:m[1].length}));
        let remaining=Math.abs(instance),cursor=instance>0?0:text.length;
        const ordered=instance>0?positions:positions.reverse();
        for(const hit of ordered){
          if(instance>0?hit.at<cursor:hit.at+hit.len>cursor)continue;
          if(--remaining===0)return name==='TEXTBEFORE'?text.slice(0,hit.at):text.slice(hit.at+hit.len);
          cursor=instance>0?hit.at+hit.len:hit.at;
        }
        if(end&&remaining===1)return name==='TEXTBEFORE'?(instance>0?text:''):(instance>0?'':text);
        return args[5]&&args[5].t!=='omitted'?arg(5):new Err('#N/D!');
      }
      case 'TEXTSPLIT': {
        if(args.length<2||args.length>6)return new Err('#ARG!');
        const value=arg(0);if(isErr(value))return value;
        const delimit=(i:number):string|Err|undefined=>{
          if(!args[i]||args[i].t==='omitted')return undefined;
          const v=this.ev(args[i],si);if(isErr(v))return v;
          if(Array.isArray(v))return new Err('#ARG!');
          return this.str(v);
        };
        const col=delimit(1),row=delimit(2);
        if(isErr(col))return col;if(isErr(row))return row;
        if(!col&&!row)return new Err('#ARG!');
        const ignore=args[3]&&args[3].t!=='omitted'?arg(3):false;
        const mode=args[4]?.t==='omitted'?0:n(4,0);
        if(isErr(ignore))return ignore;if(isErr(mode))return mode;
        if(mode!==0&&mode!==1)return new Err('#ARG!');
        const skip=this.truthy(ignore),text=this.str(value);
        if(text.length>32767||(col?.length??0)>32767||(row?.length??0)>32767)return new Err('#ARG!');
        const split=(v:string,sep:string|undefined)=>sep?v.split(new RegExp(sep.replace(/[.*+?^$\{\}()|[\]\\]/g,'\\$&'),mode?'giu':'gu')):[v];
        const rows=split(text,row).filter(v=>!skip||v!=='').map(v=>split(v,col).filter(c=>!skip||c!=='')).filter(v=>v.length);
        const width=rows.reduce((m,r)=>Math.max(m,r.length),0);
        if(!width||!rows.length)return new Err('#N/D!');
        if(width>16384||rows.length>1048576||width*rows.length>2097152)return new Err('#LICZBA!');
        const pad=args[5]&&args[5].t!=='omitted'?arg(5):new Err('#N/D!');
        return rows.map(r=>Array.from({length:width},(_,i)=>i<r.length?r[i]:pad));
      }
      case 'TEXT': { const v = arg(0); if (isErr(v)) return v; const fmt = arg(1); return isErr(fmt) ? fmt : formatValue(v, this.str(fmt)); }
      // ---- wyszukiwanie
      case 'INDEX': {
        const t = rng(0); const r = n(1, 0), c = n(2, 0); if (bad(r, c)) return bad(r, c)!;
        const rr = (r as number) || (t.length === 1 ? 1 : 0), cc = (c as number) || (t[0]?.length === 1 ? 1 : 0);
        if (rr < 0 || cc < 0 || !Number.isInteger(rr) || !Number.isInteger(cc)) return new Err('#ADR!');
        const selected = t[Math.max(rr, 1) - 1]?.[Math.max(cc, 1) - 1];
        return selected === undefined ? new Err('#ADR!') : selected ?? 0;
      }
      case 'XMATCH': {
        if(args.length<2||args.length>4)return new Err('#ARG!');
        const key=arg(0),mode=args[2]?.t==='omitted'?0:n(2,0),search=args[3]?.t==='omitted'?1:n(3,1);
        if(isErr(key))return key;if(isErr(mode))return mode;if(isErr(search))return search;
        if(![0,-1,1,2].includes(mode)||![1,-1,2,-2].includes(search))return new Err('#ARG!');
        if(this.invalidConditionalRef(args[1],si))return new Err('#ADR!');
        const grid=rng(1);
        if(grid.length>1&&(grid[0]?.length??0)>1)return new Err('#N/D!');
        const values=grid.flat();
        const matches=mode===2?exactLookup(key):(v:Val)=>!isErr(v)&&compare(v,key,'=');
        // Binary wildcard matching is not ordered: use a bounded linear scan.
        // For binary modes validate ordering rather than return a wrong position.
        if(Math.abs(search)===2&&mode!==2){
          const error=values.find(isErr);if(error)return error;
          const order=(a:Val,b:Val)=>compare(a,b,'=')?0:compare(a,b,'<')?-1:1;
          const direction=Math.sign(search);
          for(let i=1;i<values.length;i++)if(order(values[i-1],values[i])*direction>0)return new Err('#N/D!');
          let lo=0,hi=values.length;
          while(lo<hi){const mid=lo+Math.floor((hi-lo)/2);if(order(values[mid],key)*direction<0)lo=mid+1;else hi=mid;}
          if(lo<values.length&&matches(values[lo]))return lo+1;
          if(mode===0)return new Err('#N/D!');
          const index=mode===direction?lo:lo-1;
          return index>=0&&index<values.length&&typeof values[index]===typeof key?index+1:new Err('#N/D!');
        }
        let best=-1;
        for(let j=0;j<values.length;j++){
          const i=search<0?values.length-1-j:j,v=values[i];
          if(isErr(v))return v;
          if(matches(v))return i+1;
          if(Math.abs(mode)!==1||typeof v!==typeof key)continue;
          if(compare(v,key,mode<0?'<':'>')&&(best<0||compare(v,values[best],mode<0?'>':'<')))best=i;
        }
        return best<0?new Err('#N/D!'):best+1;
      }
      case 'MATCH': {
        if (args.length < 2 || args.length > 3) return new Err('#ARG!'); const key = arg(0); if (isErr(key)) return key; const grid = rng(1); const type = args[2] ? n(2) : 1; if (isErr(type)) return type;
        if (![0,1,-1].includes(type)) return new Err('#ARG!');
        if (grid.length > 1 && (grid[0]?.length ?? 0) > 1) return new Err('#N/D!');
        const t = grid.flat();
        if (type === 0) { const matches = exactLookup(key); const i = t.findIndex(matches); return i < 0 ? new Err('#N/D!') : i + 1; }
        let at = -1; for (let i = 0; i < t.length; i++) { const v = t[i]; if (typeof v !== typeof key) continue; if (type > 0 ? (v as number) <= (key as number) : (v as number) >= (key as number)) at = i; else if (type > 0) break; }
        return at < 0 ? new Err('#N/D!') : at + 1;
      }
      case 'SEQUENCE': {
        const R = n(0, 1), C = n(1, 1), st = n(2, 1), sp = n(3, 1); const e = bad(R, C, st, sp); if (e) return e;
        if (typeof R !== 'number' || typeof C !== 'number' || typeof st !== 'number' || typeof sp !== 'number') return new Err('#WARTOŚĆ!');
        if (R < 1 || C < 1) return new Err('#WARTOŚĆ!');
        const rows = Math.trunc(R), cols = Math.trunc(C);
        if (!Number.isSafeInteger(rows) || !Number.isSafeInteger(cols) ||
          rows > 1048576 || cols > 16384 || rows * cols > 2097152) return new Err('#LICZBA!');
        return Array.from({ length: rows }, (_, i) => Array.from({ length: cols }, (_, j) => finiteResult(st + (i * cols + j) * sp)));
      }
      case 'MDETERM': case 'MINVERSE': {
        if(args.length!==1)return new Err('#ARG!');
        const raw=rng(0),size=raw.length;
        if(!size||raw.some(row=>row.length!==size))return new Err('#ARG!');
        // Partial-pivot elimination is cubic. Bound work before allocation.
        if(size>200)return new Err('#LICZBA!');
        for(const row of raw)for(const v of row){
          if(isErr(v))return v;
          if(typeof v!=='number'||!Number.isFinite(v))return new Err('#ARG!');
        }
        const inverse=name==='MINVERSE',width=inverse?size*2:size;
        const a=(raw as number[][]).map((row,r)=>inverse?[...row,...Array.from({length:size},(_,c)=>Number(r===c))]:[...row]);
        let determinant=1;
        for(let i=0;i<size;i++){
          let pivot=i;
          for(let r=i+1;r<size;r++)if(Math.abs(a[r][i])>Math.abs(a[pivot][i]))pivot=r;
          if(a[pivot][i]===0)return inverse?new Err('#LICZBA!'):0;
          if(pivot!==i){[a[i],a[pivot]]=[a[pivot],a[i]];determinant=-determinant;}
          const d=a[i][i];
          if(!inverse){determinant*=d;if(!Number.isFinite(determinant))return new Err('#LICZBA!');}
          else for(let c=0;c<width;c++){a[i][c]/=d;if(!Number.isFinite(a[i][c]))return new Err('#LICZBA!');}
          for(let r=inverse?0:i+1;r<size;r++){
            if(r===i)continue;
            const factor=inverse?a[r][i]:a[r][i]/d;
            if(factor===0)continue;
            for(let c=inverse?0:i+1;c<width;c++){
              a[r][c]-=factor*a[i][c];
              if(!Number.isFinite(a[r][c]))return new Err('#LICZBA!');
            }
            a[r][i]=0;
          }
        }
        return inverse?a.map(row=>row.slice(size)):determinant;
      }
      case 'MUNIT': {
        if(args.length!==1)return new Err('#ARG!');
        const dim=n(0);if(isErr(dim))return dim;
        const size=Math.trunc(dim);
        if(size<1)return new Err('#ARG!');
        if(!Number.isSafeInteger(size)||size*size>2097152)return new Err('#LICZBA!');
        return Array.from({length:size},(_,r)=>Array.from({length:size},(_,c)=>Number(r===c)));
      }
      case 'MMULT': {
        if(args.length!==2)return new Err('#ARG!');
        const a=rng(0),b=rng(1);
        const h=a.length,k=a[0]?.length??0,w=b[0]?.length??0;
        if(!h||!k||!w||k!==b.length||a.some(row=>row.length!==k)||b.some(row=>row.length!==w))return new Err('#ARG!');
        if(h*w>2097152||h*k*w>10000000)return new Err('#LICZBA!');
        for(const matrix of [a,b])for(const row of matrix)for(const v of row){
          if(isErr(v))return v;
          if(typeof v!=='number'||!Number.isFinite(v))return new Err('#ARG!');
        }
        const aa=a as number[][],bb=b as number[][];
        return Array.from({length:h},(_,r)=>Array.from({length:w},(_,c)=>{
          let sum=0;
          for(let i=0;i<k;i++){sum+=aa[r][i]*bb[i][c];if(!Number.isFinite(sum))return new Err('#LICZBA!');}
          return sum;
        }));
      }
      case 'TRANSPOSE': return args.length ? transpose(rng(0)) : new Err('#ARG!');
      case 'TOCOL': case 'TOROW': {
        if(args.length<1||args.length>3)return new Err('#ARG!');
        const raw=this.ev(args[0],si),matrix=Array.isArray(raw)?raw:[[raw]];
        if(!matrix.length||!matrix[0]?.length)return new Err('#ARG!');
        const optional=(i:number)=>args[i]&&args[i].t!=='omitted'?this.num(this.ev(args[i],si)):0;
        const ignore=optional(1),scan=optional(2);
        if(isErr(ignore))return ignore;if(isErr(scan))return scan;
        if(![0,1,2,3].includes(ignore))return new Err('#ARG!');
        const flat:Val[]=[];
        const h=matrix.length,w=matrix[0].length,limit=name==='TOCOL'?1048576:16384;
        for(let i=0;i<h*w;i++){
          const r=scan?i%h:Math.floor(i/w),c=scan?Math.floor(i/h):i%w;
          const v=matrix[r][c];
          if((ignore&1)&&v===null||(ignore&2)&&isErr(v))continue;
          if(flat.length>=limit)return new Err('#LICZBA!');
          flat.push(v??0);
        }
        if(!flat.length)return new Err('#ARG!');
        return name==='TOCOL'?flat.map(v=>[v]):[flat];
      }
      case 'WRAPROWS': case 'WRAPCOLS': {
        if(args.length<2||args.length>3)return new Err('#ARG!');
        const raw=this.ev(args[0],si);
        if(isErr(raw))return raw;
        const source=Array.isArray(raw)?raw:[[raw]];
        if(!source.length||!source[0]?.length||(source.length>1&&source[0].length>1))return new Err('#ARG!');
        const count=this.num(this.ev(args[1],si));if(isErr(count))return count;
        const vector=source.flat(),k=Math.min(Math.trunc(count),vector.length);
        if(k<1)return new Err('#LICZBA!');
        const byRows=name==='WRAPROWS', groups=Math.ceil(vector.length/k);
        const height=byRows?groups:k,width=byRows?k:groups;
        if(height>1048576||width>16384||height*width>2097152)return new Err('#LICZBA!');
        const pad=args[2]?this.scalar(this.ev(args[2],si)):new Err('#N/D!');
        return Array.from({length:height},(_,r)=>Array.from({length:width},(_,c)=>{
          const index=byRows?r*k+c:c*k+r;
          return index<vector.length?vector[index]:pad;
        }));
      }
      case 'EXPAND': {
        if(args.length<2||args.length>4)return new Err('#ARG!');
        const raw=this.ev(args[0],si);
        if(isErr(raw))return raw;
        const source=Array.isArray(raw)?raw:[[raw]];
        if(!source.length||!source[0]?.length)return new Err('#ARG!');
        const size=(n:Node|undefined,original:number):number|Err=>{
          if(!n||n.t==='omitted')return original;
          const raw=this.scalar(this.ev(n,si));if(raw===null||raw==='')return original;
          const v=this.num(raw);if(isErr(v))return v;
          const k=Math.trunc(v);return k<original?new Err('#ARG!'):k;
        };
        const height=size(args[1],source.length),width=size(args[2],source[0].length);
        if(isErr(height))return height;if(isErr(width))return width;
        if(height>1048576||width>16384||height*width>2097152)return new Err('#LICZBA!');
        const pad=args[3]&&args[3].t!=='omitted'?this.scalar(this.ev(args[3],si)):new Err('#N/D!');
        return Array.from({length:height},(_,r)=>Array.from({length:width},(_,c)=>
          r<source.length&&c<source[0].length?source[r][c]:pad));
      }
      case 'TAKE': case 'DROP': {
        if(args.length<2||args.length>3)return new Err('#ARG!');
        const raw=this.ev(args[0],si);
        if(isErr(raw))return raw;
        const source=Array.isArray(raw)?raw:[[raw]];
        if(!source.length||!source[0]?.length)return new Err('#ARG!');
        const slice=(size:number,axis:Node|undefined):[number,number]|Err=>{
          if(!axis||axis.t==='omitted')return [0,size];
          const n=this.num(this.ev(axis,si));if(isErr(n))return n;
          const k=Math.trunc(n);
          if(!k)return new Err('#ARG!'); // empty array is not representable in this evaluator
          const amount=Math.min(Math.abs(k),size);
          if(name==='TAKE')return k>0?[0,amount]:[size-amount,size];
          return k>0?[amount,size]:[0,size-amount];
        };
        if(args.slice(1).every(a=>a.t==='omitted'))return new Err('#ARG!');
        const rows=slice(source.length,args[1]),cols=slice(source[0].length,args[2]);
        if(isErr(rows))return rows;if(isErr(cols))return cols;
        if(rows[0]===rows[1]||cols[0]===cols[1])return new Err('#ARG!');
        return source.slice(...rows).map(row=>row.slice(...cols));
      }
      case 'CHOOSECOLS': case 'CHOOSEROWS': {
        if(args.length<2)return new Err('#ARG!');
        const raw=this.ev(args[0],si);
        if(isErr(raw))return raw;
        const source=Array.isArray(raw)?raw:[[raw]];
        if(!source.length||!source[0]?.length)return new Err('#ARG!');
        const rows=name==='CHOOSEROWS',limit=rows?source.length:source[0].length;
        const picks:number[]=[];
        for(const a of args.slice(1))for(const v of this.cells(a,si)){
          const n=this.num(v);
          if(isErr(n))return n;
          const i=Math.trunc(n);
          if(!i||Math.abs(i)>limit)return new Err('#ARG!');
          picks.push(i<0?limit+i:i-1);
          const height=rows?picks.length:source.length,width=rows?source[0].length:picks.length;
          if(height>1048576||width>16384||height*width>2097152)return new Err('#LICZBA!');
        }
        if(!picks.length)return new Err('#ARG!');
        return rows?picks.map(i=>source[i].slice()):source.map(row=>picks.map(i=>row[i]));
      }
      case 'HSTACK': case 'VSTACK': {
        if(!args.length)return new Err('#ARG!');
        const horizontal=name==='HSTACK';
        const inputs:Val[][][]=[];
        let height=0,width=0;
        for(const a of args){
          const value=this.ev(a,si),matrix=Array.isArray(value)?value:[[value]];
          if(!matrix.length||!matrix[0]?.length)return new Err('#ARG!');
          const h=matrix.length,w=matrix[0].length;
          height=horizontal?Math.max(height,h):height+h;
          width=horizontal?width+w:Math.max(width,w);
          if(height>1048576||width>16384||height*width>2097152)return new Err('#LICZBA!');
          inputs.push(matrix);
        }
        const pad=()=>new Err('#N/D!');
        if(horizontal)return Array.from({length:height},(_,i)=>
          inputs.flatMap(m=>i<m.length?m[i]:Array.from({length:m[0].length},pad)));
        return inputs.flatMap(m=>m.map(row=>[...row,...Array.from({length:width-row.length},pad)]));
      }
      case 'UNIQUE': {
        if (!args.length) return new Err('#ARG!');
        const horizontal = n(1), single = n(2);
        if (isErr(horizontal)) return horizontal;
        if (isErr(single)) return single;
        const rows = horizontal ? transpose(rng(0)) : rng(0);
        const distinct = new Map<string,{row:Val[];count:number}>();
        for (const row of rows) {
          const key = JSON.stringify(row);
          const found = distinct.get(key);
          if (found) found.count++;
          else distinct.set(key,{row,count:1});
        }
        const out = Array.from(distinct.values()).filter(v => !single || v.count === 1).map(v => v.row);
        if (!out.length) return new Err('#N/D!');
        return horizontal ? transpose(out) : out;
      }
      case 'FILTER': {
        if (args.length < 2 || args.length > 3) return new Err('#ARG!');
        const a = rng(0), inc = rng(1);
        const byRow = inc.length === a.length && inc[0]?.length === 1;
        if (!byRow && !(inc.length === 1 && inc[0]?.length === a[0]?.length)) return new Err('#ARG!');
        const error = inc.flat().find(isErr); if (error) return error;
        // Reject non-coercible text rather than treating every nonempty string as true.
        const flags:boolean[]=[];
        for(const v of inc.flat()){
          if(v===null || v===''){flags.push(false);continue;}
          if(typeof v==='boolean'){flags.push(v);continue;}
          if(typeof v==='string' && /^(true|false)$/i.test(v.trim())){flags.push(/^true$/i.test(v.trim()));continue;}
          if(typeof v==='string' && !/^[+-]?(?:\d+(?:[.,]\d*)?|[.,]\d+)(?:e[+-]?\d+)?$/i.test(v.trim()))return new Err('#ARG!');
          const number=this.num(v);if(isErr(number))return number;flags.push(number!==0);
        }
        let out: Val[][];
        if (byRow) { out = a.filter((_, i) => flags[i]); }
        else { const cols = flags.map((include, j) => include ? j : -1).filter(j => j >= 0); out = a.map(row => cols.map(j => row[j])); }
        if (!out.length || !out[0].length) return args[2] ? this.scalar(this.ev(args[2], si)) : new Err('#N/D!');
        return out;
      }
      case 'SORTBY': {
        if(args.length<2)return new Err('#ARG!');
        if(this.invalidConditionalRef(args[0],si))return new Err('#ADR!');
        const data=rng(0),height=data.length,width=data[0]?.length??0;
        if(!height||!width||height*width>2097152)return new Err('#ARG!');
        if(height===1&&width===1){const err=data[0][0];if(isErr(err))return err;}
        const keys:{values:Val[];order:number}[]=[];
        let horizontal:boolean|undefined;
        for(let i=1;i<args.length;i+=2){
          if(args[i].t==='omitted')return new Err('#ARG!');
          if(this.invalidConditionalRef(args[i],si))return new Err('#ADR!');
          const grid=rng(i),cols=grid[0]?.length??0;
          const vertical=grid.length===height&&cols===1;
          const horiz=grid.length===1&&cols===width;
          if(!vertical&&!horiz)return new Err('#ARG!');
          const axis=horizontal??(!vertical&&horiz);
          if(axis?!horiz:!vertical)return new Err('#ARG!');
          horizontal=axis;
          const values=grid.flat(),err=values.find(isErr);if(err)return err;
          const order=args[i+1]?.t==='omitted'?1:n(i+1,1);
          if(isErr(order))return order;if(order!==1&&order!==-1)return new Err('#ARG!');
          keys.push({values,order});
        }
        const indices=Array.from({length:horizontal?width:height},(_,i)=>i);
        if(indices.length*keys.length>2097152)return new Err('#LICZBA!');
        const cmp=(a:Val,b:Val)=>{
          if(a===null||b===null)return a===b?0:a===null?1:-1;
          return compare(a,b,'=')?0:compare(a,b,'<')?-1:1;
        };
        indices.sort((a,b)=>{for(const k of keys){const c=cmp(k.values[a],k.values[b]);if(c)return c*k.order;}return a-b;});
        return horizontal?data.map(row=>indices.map(i=>row[i])):indices.map(i=>data[i]);
      }
      case 'SORT': {
        if (!args.length) return new Err('#ARG!');
        const index = n(1,1), order = n(2,1), horizontal = n(3);
        if (isErr(index)) return index;
        if (isErr(order)) return order;
        if (isErr(horizontal)) return horizontal;
        const a = horizontal ? transpose(rng(0)) : rng(0);
        const col = index - 1, desc = order === -1;
        if (!Number.isInteger(col) || col < 0 || col >= (a[0]?.length ?? 0) || Math.abs(order) !== 1) return new Err('#ARG!');
        const cmp = (x: Val, y: Val) => (typeof x === 'number' && typeof y === 'number' ? x - y : String(x ?? '').localeCompare(String(y ?? ''), 'pl'));
        const result = [...a].sort((r1, r2) => (desc ? -1 : 1) * cmp(r1[col], r2[col]));
        return horizontal ? transpose(result) : result;
      }
      case 'XLOOKUP': {
        if (args.length < 3 || args.length > 6) return new Err('#ARG!');
        const key = arg(0), mode = n(4), search = n(5, 1);
        if (isErr(key)) return key;
        if (isErr(mode)) return mode;
        if (isErr(search)) return search;
        if (![0, -1, 1, 2].includes(mode) || ![1, -1, 2, -2].includes(search)) return new Err('#ARG!');
        const range = rng(1), ret = rng(2), horizontal = range.length === 1;
        if (!horizontal && range[0]?.length !== 1) return new Err('#ARG!');
        const look = range.flat();
        if (look.length !== (horizontal ? ret[0]?.length : ret.length)) return new Err('#ARG!');
        const exact = mode === 2 ? exactLookup(key) : (v: Val) => compare(v, key, '=');
        let best = -1;
        for (let j = 0; j < look.length; j++) {
          const i = search < 0 ? look.length - 1 - j : j;
          const v = look[i];
          if (isErr(v)) return v;
          if (exact(v)) { best = i; break; }
          if (Math.abs(mode) !== 1 || typeof v !== typeof key) continue;
          if (compare(v, key, mode < 0 ? '<' : '>') &&
              (best < 0 || compare(v, look[best], mode < 0 ? '>' : '<'))) best = i;
        }
        if (best < 0) return args[3] ? arg(3) : new Err('#N/D!');
        const result = horizontal ? ret.map(row => [row[best] ?? 0]) : [ret[best].map(v => v ?? 0)];
        return result.length === 1 && result[0].length === 1 ? result[0][0] : result;
      }
      case 'CHOOSE': {
        const k = n(0); if (isErr(k)) return k;
        const index = Math.trunc(k);
        return index >= 1 && index <= 254 && args[index] ? this.ev(args[index], si) : new Err('#ARG!');
      }
      case 'ROW': case 'COLUMN': {
        if (args.length !== 1) return new Err('#ARG!');
        const a = this.conditionalRef(args[0]);
        if (a.t === 'badref') return new Err('#ADR!');
        if (a.t !== 'ref' && a.t !== 'range') return new Err('#ARG!');
        if (this.sheetIdx(a.sheet, si) < 0) return new Err('#ADR!');
        // Scalar evaluation returns the first row/column of a reference.
        return name === 'ROW' ? (a.t === 'ref' ? a.r : a.r1) + 1 : (a.t === 'ref' ? a.c : a.c1) + 1;
      }
      case 'SHEET': case 'SHEETS': {
        if(args.length>1)return new Err('#ARG!');
        if(!args.length)return name==='SHEET'?si+1:this.wb.sheets.length;
        const a=this.conditionalRef(args[0]);
        if(a.t==='badref')return new Err('#ADR!');
        if(a.t==='ref'||a.t==='range'){
          const i=this.sheetIdx(a.sheet,si);
          return i<0?new Err('#ADR!'):name==='SHEET'?i+1:1;
        }
        if(name==='SHEETS')return new Err('#ADR!');
        const v=arg(0);
        if(isErr(v))return v;
        if(typeof v!=='string'||!v)return new Err('#N/D!');
        const i=this.sheetIdx(v,si);
        return i<0?new Err('#N/D!'):i+1;
      }
      case 'ROWS': case 'COLUMNS': {
        if (args.length !== 1) return new Err('#ARG!');
        // Dimensions depend on the reference, not on the values inside its cells.
        const a = this.conditionalRef(args[0]);
        if (a.t === 'badref') return new Err('#ADR!');
        if (a.t === 'ref' || a.t === 'range') {
          if (this.sheetIdx(a.sheet,si)<0) return new Err('#ADR!');
          if (a.t === 'ref') return 1;
          return name === 'ROWS' ? a.r2-a.r1+1 : a.c2-a.c1+1;
        }
        const v = this.ev(args[0],si);
        if (isErr(v)) return v;
        if (!Array.isArray(v)) return 1;
        return name === 'ROWS' ? v.length : v[0]?.length ?? 0;
      }
      // ---- daty
      case 'WORKDAY.INTL': case 'NETWORKDAYS.INTL': {
        if(args.length<2||args.length>4)return new Err('#ARG!');
        const av=n(0),bv=n(1);if(isErr(av))return av;if(isErr(bv))return bv;
        const a=Math.trunc(av),b=Math.trunc(bv),max=2958465;
        if(a<0||a>max||(name==='NETWORKDAYS.INTL'&&(b<0||b>max)))return new Err('#LICZBA!');
        const weekend=args[2]?arg(2):1;if(isErr(weekend))return weekend;
        let mask:string;
        if(typeof weekend==='string'){
          if(!/^[01]{7}$/.test(weekend))return new Err('#ARG!');
          mask=weekend;
        }else if(typeof weekend==='number'&&Number.isInteger(weekend)){
          const starts:Record<number,number>={1:5,2:6,3:0,4:1,5:2,6:3,7:4,11:6,12:0,13:1,14:2,15:3,16:4,17:5};
          const start=starts[weekend];if(start===undefined)return new Err('#LICZBA!');
          mask=Array.from({length:7},(_,i)=>i===start||(weekend<8&&i===(start+1)%7)?'1':'0').join('');
        }else return new Err('#ARG!');
        const perWeek=mask.split('0').length-1;
        const work=(day:number)=>mask[((day+5)%7+7)%7]==='0';
        const holidays=new Set<number>();
        if(args[3])for(const v of this.cells(args[3],si)){
          if(isErr(v))return v;
          if(v===null||v==='')continue;
          if(typeof v!=='number'||v<0||v>max)return new Err('#ARG!');
          const d=Math.floor(v);if(work(d))holidays.add(d);
        }
        const count=(lo:number,hi:number)=>{
          if(hi<lo)return 0;
          const weeks=Math.floor((hi-lo+1)/7);
          let total=weeks*perWeek;
          for(let d=lo+weeks*7;d<=hi;d++)if(work(d))total++;
          for(const d of holidays)if(d>=lo&&d<=hi)total--;
          return total;
        };
        if(name==='NETWORKDAYS.INTL')return a<=b?count(a,b):-count(b,a)||0;
        if(!perWeek)return new Err('#ARG!');
        if(!b)return a;
        const dir=Math.sign(b),need=Math.abs(b),limit=dir>0?max-a:a;
        const reached=(distance:number)=>dir>0?count(a+1,a+distance):count(a-distance,a-1);
        if(need>reached(limit))return new Err('#LICZBA!');
        let lo=1,hi=limit;
        while(lo<hi){const mid=Math.floor((lo+hi)/2);if(reached(mid)>=need)hi=mid;else lo=mid+1;}
        return a+dir*lo;
      }
      case 'DAYS360': {
        if(args.length<2||args.length>3)return new Err('#ARG!');
        const a=n(0),b=n(1),method=args[2]?arg(2):false;
        if(isErr(a))return a;if(isErr(b))return b;if(isErr(method))return method;
        if(a<0||b<0||a>=2958466||b>=2958466)return new Err('#LICZBA!');
        const d1=serialDate(Math.floor(a)),d2=serialDate(Math.floor(b));
        const last=(d:Date)=>d.getUTCDate()===new Date(Date.UTC(d.getUTCFullYear(),d.getUTCMonth()+1,0)).getUTCDate();
        let x=d1.getUTCDate(),y=d2.getUTCDate(),months=(d2.getUTCFullYear()-d1.getUTCFullYear())*12+d2.getUTCMonth()-d1.getUTCMonth();
        if(this.truthy(method)){x=Math.min(x,30);y=Math.min(y,30);}
        else {if(last(d1))x=30;if(last(d2)){if(x<30){months++;y=1;}else y=30;}}
        return 30*months+y-x;
      }
      case 'WORKDAY': case 'NETWORKDAYS': {
        if (args.length < 2) return new Err('#ARG!');
        const a = n(0), b = n(1);
        if (isErr(a)) return a;
        if (isErr(b)) return b;
        const start = Math.floor(a), end = Math.trunc(b);
        if (!Number.isFinite(start) || !Number.isFinite(end) || Math.abs(start) > 1e8 || Math.abs(end) > 1e8) return new Err('#LICZBA!');
        const holidays = new Set<number>();
        const weekday = (day: number) => ((day + 5) % 7 + 7) % 7 < 5;
        if (args[2]) for (const value of rng(2).flat()) {
          if (isErr(value)) return value;
          if (typeof value === 'number' && weekday(Math.floor(value))) holidays.add(Math.floor(value));
        }
        if (name === 'NETWORKDAYS') {
          const lo = Math.min(start,end), hi = Math.max(start,end);
          const weeks = Math.floor((hi-lo+1)/7);
          let total = weeks*5;
          for (let day = lo+weeks*7; day <= hi; day++) if (weekday(day)) total++;
          for (const day of holidays) if (day >= lo && day <= hi) total--;
          return start > end && total ? -total : total;
        }
        if (!end) return start;
        const direction = Math.sign(end);
        const weeks = Math.floor((Math.abs(end)-1)/5);
        let day = start + direction*weeks*7, left = Math.abs(end)-weeks*5;
        for (const h of holidays) if ((h-start)*direction > 0 && (day-h)*direction >= 0) left++;
        while (left) {
          day += direction;
          if (weekday(day) && !holidays.has(day)) left--;
        }
        return day;
      }
      case 'WEEKNUM': {
        if(args.length<1||args.length>2)return new Err('#ARG!');
        const value=n(0),mode=n(1,1);
        if(isErr(value))return value;if(isErr(mode))return mode;
        if(value<1||value>=2958466)return new Err('#LICZBA!');
        const d=serialDate(Math.floor(value));
        if(!Number.isFinite(d.getTime()))return new Err('#LICZBA!');
        if(mode===21){
          d.setUTCDate(d.getUTCDate()+4-(d.getUTCDay()||7));
          return NUM(Math.floor((d.getTime()-Date.UTC(d.getUTCFullYear(),0,1))/604800000)+1);
        }
        const start=mode===1?0:mode===2?1:Number.isInteger(mode)&&mode>=11&&mode<=17?(mode-10)%7:-1;
        if(start<0)return new Err('#LICZBA!');
        const jan=new Date(Date.UTC(d.getUTCFullYear(),0,1));
        const offset=(jan.getUTCDay()-start+7)%7;
        return Math.floor(((d.getTime()-jan.getTime())/86400000+offset)/7)+1;
      }
      case 'ISOWEEKNUM': {
        const value = n(0); if (isErr(value)) return value;
        const d = serialDate(Math.floor(value));
        d.setUTCDate(d.getUTCDate() + 4 - (d.getUTCDay() || 7));
        return NUM(Math.floor((d.getTime() - Date.UTC(d.getUTCFullYear(),0,1))/604800000)+1);
      }
      case 'DATE': {
        if (args.length !== 3) return new Err('#ARG!');
        const y = n(0), m = n(1), d = n(2); if (bad(y,m,d)) return bad(y,m,d)!;
        const year = Math.trunc(y as number);
        if (year < 0 || year >= 10000) return new Err('#LICZBA!');
        const serial = toSerial(year < 1900 ? year + 1900 : year, Math.trunc(m as number), Math.trunc(d as number));
        return NUM(serial);
      }
      case 'YEAR': case 'MONTH': case 'DAY': { const x = n(0); if (isErr(x)) return x; const d = serialDate(x); return name === 'YEAR' ? d.getUTCFullYear() : name === 'MONTH' ? d.getUTCMonth() + 1 : d.getUTCDate(); }
      case 'WEEKDAY': { const x = n(0), t = n(1, 1); if (bad(x, t)) return bad(x, t)!; const wd = serialDate(x as number).getUTCDay(); if (t === 3) return (wd + 6) % 7;
        if (t === 1) return wd + 1;
        if (t === 2) return (wd + 6) % 7 + 1;
        if (typeof t === 'number' && Number.isInteger(t) && t >= 11 && t <= 17) return (wd + 17 - t) % 7 + 1;
        return new Err('#LICZBA!'); }
      case 'EDATE': case 'EOMONTH': {
        const x = n(0), k = n(1); if (bad(x, k)) return bad(x, k)!; const d = serialDate(x as number);
        const base = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + Math.trunc(k as number), 1));
        if (name === 'EOMONTH') return toSerial(base.getUTCFullYear(), base.getUTCMonth() + 2, 0);
        const last = new Date(Date.UTC(base.getUTCFullYear(), base.getUTCMonth() + 1, 0)).getUTCDate();
        return toSerial(base.getUTCFullYear(), base.getUTCMonth() + 1, Math.min(d.getUTCDate(), last));
      }
      case 'DAYS': { const a = n(0), b = n(1); return bad(a, b) ?? Math.floor(a as number) - Math.floor(b as number); }
      case 'DATEDIF': {
        if (args.length !== 3) return new Err('#ARG!');
        const a = n(0), b = n(1); if (bad(a, b)) return bad(a, b)!;
        const unit = arg(2); if (isErr(unit)) return unit;
        const u = this.str(unit).toUpperCase();
        if ((a as number) > (b as number)) return new Err('#LICZBA!');
        const d1 = serialDate(a as number), d2 = serialDate(b as number);
        let months = (d2.getUTCFullYear() - d1.getUTCFullYear()) * 12 + d2.getUTCMonth() - d1.getUTCMonth(); if (d2.getUTCDate() < d1.getUTCDate()) months--;
        if (u === 'YM') return months % 12;
        if (u === 'YD') {
          const base = (year: number) => toSerial(year,d1.getUTCMonth()+1,d1.getUTCDate());
          const year = d2.getUTCFullYear();
          return Math.floor(b as number) - base(base(year) > (b as number) ? year-1 : year);
        }
        if (u === 'D') return Math.floor(b as number) - Math.floor(a as number); if (u === 'M') return months; if (u === 'Y') return Math.floor(months / 12);
        return new Err('#LICZBA!');
      }
      case 'HOUR': case 'MINUTE': case 'SECOND': { const x = n(0); if (isErr(x)) return x; const t = Math.round((x - Math.floor(x)) * 86400) % 86400; return name === 'HOUR' ? Math.floor(t / 3600) : name === 'MINUTE' ? Math.floor(t / 60) % 60 : t % 60; }
      case 'TIME': {
        if (args.length !== 3) return new Err('#ARG!');
        const h = n(0), m = n(1), s = n(2); if (bad(h,m,s)) return bad(h,m,s)!;
        const parts = [h,m,s].map(v=>Math.trunc(v as number));
        const total = parts[0]*3600 + parts[1]*60 + parts[2];
        if (parts.some(v=>Math.abs(v)>32767) || total < 0) return new Err('#LICZBA!');
        return (total % 86400) / 86400;
      }
      // ---- finanse
      case 'DOLLARDE': case 'DOLLARFR': {
        if(args.length!==2)return new Err('#ARG!');
        const amount=n(0),fraction=n(1);
        if(isErr(amount))return amount;
        if(isErr(fraction))return fraction;
        if(fraction<0)return new Err('#LICZBA!');
        const denom=Math.trunc(fraction);
        if(!denom)return new Err('#DZIEL/0!');
        if(!Number.isSafeInteger(denom))return new Err('#LICZBA!');
        const whole=Math.trunc(amount),part=amount-whole;
        const scale=10**Math.ceil(Math.log10(denom));
        return NUM(whole+part*(name==='DOLLARDE'?scale/denom:denom/scale));
      }
      case 'FVSCHEDULE': {
        if (args.length!==2) return new Err('#ARG!');
        const principal=n(0); if (isErr(principal)) return principal;
        let result=principal;
        for (const rate of this.cells(args[1],si)) {
          if (isErr(rate)) return rate;
          if (rate===null) continue;
          if (typeof rate!=='number') return new Err('#ARG!');
          result *= 1+rate;
        }
        return NUM(result);
      }
      case 'MIRR': {
        if (args.length!==3) return new Err('#ARG!');
        const finance=n(1), reinvest=n(2);
        if (isErr(finance)) return finance;
        if (isErr(reinvest)) return reinvest;
        const values=this.cells(args[0],si);
        const err=values.find(isErr); if (err) return err;
        let costs=0, proceeds=0, periods=0;
        for (const v of values) {
          if (typeof v!=='number') continue;
          proceeds=proceeds*(1+reinvest)+Math.max(0,v);
          if (v<0) costs-=v/(1+finance)**periods;
          periods++;
        }
        if (!costs || !proceeds || periods<2) return new Err('#DZIEL/0!');
        return NUM((proceeds/costs)**(1/(periods-1))-1);
      }
      case 'RRI': case 'PDURATION': case 'ISPMT': case 'DDB': case 'NPER':
      case 'IPMT': case 'PPMT': case 'CUMIPMT': case 'CUMPRINC': {
        const cumulative = name==='CUMIPMT' || name==='CUMPRINC';
        const minArgs = cumulative ? 6 : ['NPER','RRI','PDURATION'].includes(name) ? 3 : 4;
        const maxArgs = ['NPER','DDB'].includes(name) ? 5 : ['IPMT','PPMT'].includes(name) ? 6 : minArgs;
        if (args.length<minArgs || args.length>maxArgs) return new Err('#ARG!');
        const v:number[]=[];
        for (let i=0;i<6;i++) {
          const value=n(i,name==='DDB' && i===4 ? 2 : 0);
          if (isErr(value)) return value;
          v.push(value);
        }
        const [a,b,c,d,e,f]=v;
        const invalid = new Err('#LICZBA!');
        if (name==='RRI') return a<=0 || b===0 || c/b<0 ? invalid : NUM((c/b)**(1/a)-1);
        if (name==='PDURATION') return a<=0 || b<=0 || c<=0 ? invalid : NUM((Math.log(c)-Math.log(b))/Math.log1p(a));
        if (name==='ISPMT') return c===0 ? new Err('#DZIEL/0!') : NUM(-d*a*(1-b/c));
        if (name==='DDB') {
          if (a<0 || b<0 || c<=0 || d<1 || d>c || e<=0) return invalid;
          const rate=Math.min(1,e/c), opening=a*(1-rate)**(d-1);
          return NUM(Math.max(0,Math.min(opening*rate,opening-b)));
        }
        if (name==='NPER') {
          if (a===0) return b===0 ? new Err('#DZIEL/0!') : NUM(-(c+d)/b);
          if (a<=-1) return invalid;
          const payment=b*(1+(e ? a : 0));
          return NUM(Math.log((payment-a*d)/(payment+a*c))/Math.log1p(a));
        }
        const rate=a, periods=cumulative ? b : c, principal=cumulative ? c : d;
        const first=cumulative ? Math.trunc(d) : b, last=cumulative ? Math.trunc(e) : b;
        const future=cumulative ? 0 : e;
        if (periods<=0 || first<1 || last>periods || last<first || rate<=-1) return invalid;
        if (cumulative && (rate<=0 || principal<=0 || (f!==0 && f!==1))) return invalid;
        const due=f!==0, factor=due ? 1+rate : 1;
        const growth=(k:number)=>Math.expm1(k*Math.log1p(rate));
        const payment=rate===0 ? -(principal+future)/periods :
          -rate*(principal*(1+growth(periods))+future)/(factor*growth(periods));
        const interest=(period:number) => {
          if (rate===0 || (due && period===1)) return 0;
          const g=growth(period-1);
          return -(principal*rate*(1+g)+payment*factor*g)/factor;
        };
        if (!cumulative) return NUM(name==='IPMT' ? interest(first) : payment-interest(first));
        // Principal installments after the initial payment form a geometric series.
        const start = due && first===1 ? 2 : first;
        const paid = (start>first ? payment : 0) +
          (start>last ? 0 : (payment-interest(start))*growth(last-start+1)/rate);
        return NUM(name==='CUMPRINC' ? paid : payment*(last-first+1)-paid);
      }
      case 'PMT': case 'FV': case 'PV': {
        const r = n(0), np = n(1), a = n(2), b = n(3, 0), ty = n(4, 0); if (bad(r, np, a, b, ty)) return bad(r, np, a, b, ty)!;
        const R = r as number, N = np as number, A = a as number, B = b as number, T = ty as number;
        const growth = R > -1 ? Math.expm1(N * Math.log1p(R)) : Math.pow(1 + R,N) - 1;
        const f = R > -1 ? Math.exp(N * Math.log1p(R)) : Math.pow(1 + R,N);
        const ann = R === 0 ? N : (1 + R*T) * (growth/R);
        if (name === 'PMT') return ann === 0 ? new Err('#DZIEL/0!') : -(B + A*f) / ann;   // A = wartość bieżąca, B = przyszła
        if (name === 'FV') return R === 0 ? -(B + A * N) : -(B * f + A * ann);                                // A = rata, B = wartość bieżąca
        return R === 0 ? -(B + A * N) : -(B + A * ann) / f;                                                   // A = rata, B = wartość przyszła
      }
      case 'NPV': { const r = n(0); if (isErr(r)) return r; const values = args.slice(1).flatMap((_, i) => rng(i + 1).flat()); const error = values.find(isErr); if (error) return error; const vs = values.filter((v): v is number => typeof v === 'number'); return vs.reduce((s, v, i) => s + v / Math.pow(1 + r, i + 1), 0); }
      default: return new Err('#NAZWA?');
    }
  }

  truthy(v: Val): boolean {
    if (typeof v === 'string') return /^(true|prawda)$/i.test(v) || (v !== '' && !/^(false|fałsz)$/i.test(v) && Number(v) !== 0 && !Number.isNaN(Number(v)));
    return !!v;
  }
}

function compare(a: Val, b: Val, op: string): boolean {
  const norm = (v: Val) => (v === null ? '' : v);
  let x = norm(a), y = norm(b);
  if (typeof x === 'string' && typeof y === 'string') { x = x.toLowerCase(); y = y.toLowerCase(); }
  else if (typeof x !== typeof y) { // liczby < tekst < logiczne
    const rank = (v: unknown) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2);
    if (x === '' && typeof y === 'number') x = 0; else if (y === '' && typeof x === 'number') y = 0;
    else { x = rank(x); y = rank(y); }
  }
  switch (op) {
    case '=': return x === y; case '<>': return x !== y;
    case '<': return x < y; case '>': return x > y; case '<=': return x <= y; default: return x >= y;
  }
}

// Tokenize escaped wildcards separately; avoid an exponentially backtracking regex.
function wildcardTokens(key: string) {
  const source = Array.from(key.toLowerCase());
  const pattern: { kind: 'literal' | 'star' | 'any'; value?: string }[] = [];
  for (let i=0; i<source.length; i++) {
    const ch = source[i];
    if (ch === '~' && ['~','*','?'].includes(source[i+1])) {
      pattern.push({kind:'literal',value:source[++i]});
    } else if (ch === '*') {
      if (pattern.at(-1)?.kind !== 'star') pattern.push({kind:'star'});
    } else if (ch === '?') pattern.push({kind:'any'});
    else pattern.push({kind:'literal',value:ch});
  }
  return pattern;
}

// SEARCH matches a wildcard pattern at any position, including literal escaped
// wildcards. The suffix DP uses bounded work and two rows, not a backtracking regex.
function searchWildcard(key:string,text:string,start:number):number|Err {
  if (!/[*?]|~~/.test(key)) return text.toLowerCase().indexOf(key.toLowerCase(),start);
  const pattern=wildcardTokens(key);
  const chars=Array.from(text.slice(start).toLowerCase());
  if ((chars.length+1)*pattern.length>16_000_000) return new Err('#ARG!');
  let next=new Uint8Array(chars.length+1).fill(1);
  let row=new Uint8Array(chars.length+1);
  for(let i=pattern.length-1;i>=0;i--){
    const t=pattern[i];
    row[chars.length]=t.kind==='star'?next[chars.length]:0;
    for(let j=chars.length-1;j>=0;j--){
      row[j]=t.kind==='star'?(next[j]||row[j+1]):
        (t.kind==='any'||t.value===chars[j])?next[j+1]:0;
    }
    [row,next]=[next,row];
  }
  const pos=next.indexOf(1);
  if(pos<0)return -1;
  // Convert the case-folded position back to an offset in the original string.
  let offset=start,folded=0;
  for(const ch of text.slice(start)){
    if(folded>=pos)break;
    folded+=Array.from(ch.toLowerCase()).length;
    offset+=ch.length;
  }
  return offset;
}

// Exact lookup text is not a SUMIF criterion: comparison prefixes are literal.
function exactLookup(key: Val): (v: Val) => boolean {
  if (typeof key !== 'string') return v => !isErr(v) && compare(v,key,'=');
  const pattern=wildcardTokens(key);
  return v => {
    if (typeof v !== 'string') return false;
    const chars=Array.from(v.toLowerCase());
    let i=0,j=0,star=-1,retry=0;
    while (i<chars.length) {
      const t=pattern[j];
      if (t?.kind==='any' || (t?.kind==='literal' && t.value===chars[i])) {i++;j++;}
      else if (t?.kind==='star') {star=j++;retry=i;}
      else if (star>=0) {j=star+1;i=++retry;}
      else return false;
    }
    while (pattern[j]?.kind==='star') j++;
    return j===pattern.length;
  };
}

function criterion(c: Val): (v: Val) => boolean {
  if (typeof c === 'string') {
    const m = /^(<>|<=|>=|=|<|>)(.*)$/.exec(c);
    if (m) {
      if ((m[1] === '=' || m[1] === '<>') && /[*?]|~~/.test(m[2])) {
        const match = exactLookup(m[2]);
        return v => !isErr(v) && (m[1] === '=' ? match(v) : !match(v));
      }
      const rhs = m[2] !== '' && !Number.isNaN(Number(m[2])) ? Number(m[2]) : m[2];
      return (v) => compare(v, rhs, m[1]);
    }
    if (/[*?]|~~/.test(c)) return exactLookup(c);
  }
  return (v) => compare(v, c, '=');
}

// ---------------- narzędzia: przepisywanie referencji ----------------
/** Zamienia referencje w formule funkcją f(sheet, r, c) -> tekst; reszta formuły bez zmian. */
export function mapRefs(src: string, f: (sheet: string | undefined, c1: string, r1: string, c2: string | undefined, r2: string | undefined, raw: string) => string): string {
  const re = /("([^"]|"")*")|((?:'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_]*)!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?::(\$?)([A-Za-z]{1,3})(\$?)(\d+))?(?![\p{L}\p{N}_(])/gu;
  return src.replace(re, (m, str, _a, sheetPart, d1, c1, d2, r1, d3, c2, d4, r2, offset) => {
    if (str || (offset && /[\p{L}\p{N}_.]/u.test(src[offset-1]))) return m;
    const sheet = sheetPart ? sheetPart.slice(0, -1).replace(/^'|'$/g, '').replace(/''/g, "'") : undefined;
    return f(sheet, d1 + c1.toUpperCase(), d2 + r1, c2 ? d3 + c2.toUpperCase() : undefined, c2 ? d4 + r2 : undefined, m);
  });
}

/** Przesuwa referencje względne (jak przy kopiowaniu komórki o dr, dc). */
export function shiftFormula(src: string, dr: number, dc: number): string {
  const sh = (c: string, r: string): string => {
    const ac = c.startsWith('$'), ar = r.startsWith('$');
    const ci = colIndex(c.replace('$', '')) + (ac ? 0 : dc);
    const ri = parseInt(r.replace('$', ''), 10) + (ar ? 0 : dr);
    if (ci < 0 || ci >= 16384 || ri < 1 || ri > 1048576) return '#REF!';
    return `${ac ? '$' : ''}${colName(ci)}${ar ? '$' : ''}${ri}`;
  };
  return mapRefs(src, (sheet, c1, r1, c2, r2) => {
    const pre = sheetPrefix(sheet);
    const a=sh(c1,r1), b=c2 ? sh(c2,r2!) : '';
    return a==='#REF!' || b==='#REF!' ? '#REF!' : pre+a+(b?':'+b:'');
  });
}

/** Poprawia referencje po wstawieniu (delta>0) lub usunięciu (delta<0) wierszy/kolumn w arkuszu targetSheet. */
export function adjustFormula(src: string, curSheet: string, targetSheet: string, axis: 'row' | 'col', index: number, delta: number): string {
  const part = (s: string) => { const m = /^(\$?)([A-Za-z]+|\d+)$/.exec(s)!; return { abs: m[1], v: m[2] }; };
  const adj = (i: number, isEnd: boolean, single: boolean): number | null => {
    if (delta > 0) return i >= index ? i + delta : i;
    const n = -delta;
    if (i < index) return i;
    if (i >= index + n) return i - n;
    return single ? null : isEnd ? index - 1 : index;
  };
  return mapRefs(src, (sheet, c1, r1, c2, r2) => {
    if ((sheet ?? curSheet).toLowerCase() !== targetSheet.toLowerCase()) {
      const pre = sheetPrefix(sheet);
      return pre + c1 + r1 + (c2 ? ':' + c2 + r2 : '');
    }
    const one = (c: string, r: string, isEnd: boolean, single: boolean): string | null => {
      const cc = part(c), rr = part(r);
      let ci = colIndex(cc.v), ri = parseInt(rr.v, 10) - 1;
      const na = axis === 'col' ? adj(ci, isEnd, single) : adj(ri, isEnd, single);
      if (na === null || na < 0 || na >= (axis==='col'?16384:1048576)) return null;
      if (axis === 'col') ci = na; else ri = na;
      return `${cc.abs}${colName(ci)}${rr.abs}${ri + 1}`;
    };
    const pre = sheetPrefix(sheet);
    if (!c2) { const a = one(c1, r1, false, true); return a ? pre + a : '#REF!'; }
    const value = (c:string,r:string) => axis==='col' ? colIndex(part(c).v) : Number(part(r).v)-1;
    const start=value(c1,r1), end=value(c2,r2!);
    if (delta<0 && Math.min(start,end)>=index && Math.max(start,end)<index-delta) return '#REF!';
    const a = one(c1,r1,start>end,false), b = one(c2,r2!,start<=end,false);
    if (!a || !b) return '#REF!';
    return pre + a + ':' + b;
  });
}

/** Formuła wpisana przez użytkownika -> postać zapisywana w plikach (angielskie nazwy, przecinki). */
export function normalizeFormula(src: string): string {
  return src.split(/("(?:[^"]|"")*"|'(?:[^']|'')*')/).map((part, i) => {
    if (i % 2) return part;
    return part
      .replace(/;/g, ',')
      .replace(/[\p{L}_][\p{L}\p{N}_.]*(?=\()/gu, (id) => PL[id.toUpperCase()] ?? id.toUpperCase())
      .replace(/\b(PRAWDA|FAŁSZ)\b/giu, (w) => (w.toUpperCase() === 'PRAWDA' ? 'TRUE' : 'FALSE'));
  }).join('');
}

/** Dla Excela: LET/LAMBDA -> _xlfn.* i parametry z prefiksem _xlpm. */
const XL_FN = /^(RRI|PDURATION|PHI|GAUSS|XLOOKUP|LET|LAMBDA|MAP|REDUCE|SCAN|BYROW|BYCOL|MAKEARRAY)$/i;
export function xlLet(f: string): string {
  if (!/\b(RRI|PDURATION|PHI|GAUSS|XLOOKUP|LET|LAMBDA|MAP|REDUCE|SCAN|BYROW|BYCOL|MAKEARRAY)\s*\(/i.test(f)) return f;
  let toks: Tok[];
  try { toks = tokenize(f); } catch { return f; }
  const names = new Set<string>();
  const stack: { kind: 'let' | 'lambda' | 'other'; arg: number }[] = [];
  toks.forEach((t, i) => {
    if (t.t === 'lp') { const p = toks[i - 1]; stack.push({ kind: p?.t === 'id' && /^LET$/i.test(p.v) ? 'let' : p?.t === 'id' && /^LAMBDA$/i.test(p.v) ? 'lambda' : 'other', arg: 0 }); }
    else if (t.t === 'rp') stack.pop();
    else if (t.t === 'sep' && stack.length) stack[stack.length - 1].arg++;
    else if (t.t === 'id' && stack.length) {
      const top = stack[stack.length - 1]; const prev = toks[i - 1], next = toks[i + 1];
      const whole = (prev?.t === 'lp' || prev?.t === 'sep') && (next?.t === 'sep' || next?.t === 'rp');
      if (top.kind === 'let' && top.arg % 2 === 0 && next?.t === 'sep') names.add(t.v.toLowerCase());
      else if (top.kind === 'lambda' && whole && next?.t === 'sep') names.add(t.v.toLowerCase());
    }
  });
  return toks.map((t, i) => {
    if (t.t === 'str') return '"' + t.v.replace(/"/g, '""') + '"';
    if (t.t === 'sep') return ',';
    if (t.t === 'id') {
      if (toks[i + 1]?.t === 'lp') return XL_FN.test(t.v) ? '_xlfn.' + t.v.toUpperCase() : names.has(t.v.toLowerCase()) ? '_xlpm.' + t.v : t.v;
      if (names.has(t.v.toLowerCase())) return '_xlpm.' + t.v;
    }
    return t.v;
  }).join('');
}
:'')+r:
          'R'+(absR?r:'['+r+']')+'C'+(absC?c:'['+c+']');
        return sheetPrefix(this.str(sheet))+address;
      }
      case 'ROMAN': {
        if(args.length<1||args.length>2)return new Err('#ARG!');
        const value=n(0),style=args[1]?arg(1):0;
        if(isErr(value))return value;if(isErr(style))return style;
        const form=typeof style==='boolean'?(style?0:4):this.num(style);
        if(isErr(form))return form;
        let remaining=Math.trunc(value);
        if(value<0||value>3999||!Number.isInteger(form)||form<0||form>4)return new Err('#ARG!');
        const symbols=['I','V','X','L','C','D','M'], values=[1,5,10,50,100,500,1000];
        const tokens:{v:number;s:string}[]=[];
        for(let j=0;j<values.length;j++){
          tokens.push({v:values[j],s:symbols[j]});
          const low=j-(j%2?1:2);
          for(let i=low;i>=Math.max(0,low-form);i--)
            tokens.push({v:values[j]-values[i],s:symbols[i]+symbols[j]});
        }
        tokens.sort((a,b)=>b.v-a.v);
        let out='';
        for(const token of tokens)while(remaining>=token.v){out+=token.s;remaining-=token.v;}
        return out;
      }
      case 'ARABIC': {
        if(args.length!==1)return new Err('#ARG!');
        const input=arg(0);if(isErr(input))return input;
        if(typeof input!=='string'&&input!==null)return new Err('#ARG!');
        const raw=this.str(input);
        if(raw.length>255)return new Err('#ARG!');
        const trimmed=raw.trim().toUpperCase();
        if(!trimmed)return 0;
        if(!/^-?[IVXLCDM]+$/.test(trimmed))return new Err('#ARG!');
        const negative=trimmed.startsWith('-'),s=negative?trimmed.slice(1):trimmed;
        const values:Record<string,number>={I:1,V:5,X:10,L:50,C:100,D:500,M:1000};
        let total=0;
        for(let i=0;i<s.length;i++)total+=values[s[i]]<(values[s[i+1]]??0)?-values[s[i]]:values[s[i]];
        return negative?-total:total;
      }
      case 'FIXED': {
        if(args.length<1||args.length>3)return new Err('#ARG!');
        const value=n(0),places=n(1,2),noGroup=args[2]?arg(2):false;
        if(isErr(value))return value;if(isErr(places))return places;if(isErr(noGroup))return noGroup;
        const dec=Math.trunc(places);
        if(dec>100)return new Err('#ARG!');
        const rounded=roundDecimal(value,dec,'ROUND');
        if(isErr(rounded))return rounded;
        const precision=Math.max(0,dec);
        // Keep the editor's Polish decimal/grouping convention. Intl avoids
        // scientific notation for large numbers and permits up to 100 decimals.
        return new Intl.NumberFormat('pl-PL',{useGrouping:!this.truthy(noGroup),
          minimumFractionDigits:precision,maximumFractionDigits:precision}).format(rounded);
      }
      case 'BASE': case 'DECIMAL': {
        if (args.length < 2) return new Err('#ARG!');
        const r = n(1); if (isErr(r)) return r;
        const radix = Math.trunc(r);
        if (radix < 2 || radix > 36) return new Err('#LICZBA!');
        if (name === 'DECIMAL') {
          const value = arg(0); if (isErr(value)) return value;
          const digits = this.str(value).trim();
          if (!digits || digits.length > 255 || !/^[a-z0-9]+$/i.test(digits)) return new Err('#LICZBA!');
          let result = 0;
          for (const c of digits) {
            const digit = parseInt(c,36);
            if (digit >= radix) return new Err('#LICZBA!');
            result = result * radix + digit;
          }
          return NUM(result);
        }
        const value = n(0), width = n(2,0);
        if (isErr(value)) return value;
        if (isErr(width)) return width;
        if (value < 0 || value > Number.MAX_SAFE_INTEGER || width < 0 || width > 255) return new Err('#LICZBA!');
        return Math.trunc(value).toString(radix).toUpperCase().padStart(Math.trunc(width),'0');
      }
      case 'UNICODE': case 'UNICHAR': {
        if (!args.length) return new Err('#ARG!');
        if (name === 'UNICODE') {
          const text = arg(0); if (isErr(text)) return text;
          return this.str(text).codePointAt(0) ?? new Err('#ARG!');
        }
        const code = n(0); if (isErr(code)) return code;
        const k = Math.trunc(code);
        return k < 1 || k > 0x10ffff || (k >= 0xd800 && k <= 0xdfff) ? new Err('#ARG!') : String.fromCodePoint(k);
      }
      case 'CHAR': {
        if (!args.length) return new Err('#ARG!');
        const value = n(0); if (isErr(value)) return value;
        const k = Math.trunc(value);
        return !Number.isFinite(k) || k < 1 || k > 255 ? new Err('#ARG!') : String.fromCodePoint(k);
      }
      case 'CODE': { const v = arg(0); return isErr(v) ? v : this.str(v).codePointAt(0) ?? new Err('#ARG!'); }
      case 'NUMBERVALUE': {
        if(args.length<1||args.length>3)return new Err('#ARG!');
        const value=arg(0);if(isErr(value))return value;
        const locale=new Intl.NumberFormat().formatToParts(1234.5);
        const defaultDecimal=locale.find(p=>p.type==='decimal')?.value??'.';
        const defaultGroup=locale.find(p=>p.type==='group')?.value??',';
        const sep=(i:number,d:string):string|Err=>{
          if(!args[i]||args[i].t==='omitted')return d;
          const v=arg(i);if(isErr(v))return v;
          return Array.from(this.str(v))[0]??new Err('#ARG!');
        };
        const decimal=sep(1,defaultDecimal),group=sep(2,defaultGroup);
        if(isErr(decimal))return decimal;if(isErr(group))return group;
        if(decimal===group||/[\d+%\-]/.test(decimal)||/[\d+%\-]/.test(group))return new Err('#ARG!');
        let raw=this.str(value).replace(/\s/g,'');
        if(!raw)return 0;
        let percents=0;while(raw.endsWith('%')){percents++;raw=raw.slice(0,-1);}
        const parts=raw.split(decimal);
        if(parts.length>2||(parts.length===2&&parts[1].includes(group)))return new Err('#ARG!');
        const left=parts[0].split(group).join('');
        const numeric=left+(parts.length===2?'.'+parts[1]:'');
        if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(numeric))return new Err('#ARG!');
        const number=Number(numeric);
        if(!Number.isFinite(number))return new Err('#LICZBA!');
        return number*100**(-percents);
      }
      case 'VALUE': {
        if (args.length !== 1) return new Err('#ARG!');
        const v = arg(0); if (isErr(v) || typeof v === 'number') return v;
        const raw = this.str(v).replace(/\s/g, '').replace(',', '.');
        const percent = raw.endsWith('%'), numeric = percent ? raw.slice(0,-1) : raw;
        if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(numeric)) return new Err('#ARG!');
        const value = Number(numeric);
        if (!Number.isFinite(value)) return new Err('#LICZBA!');
        return percent ? value / 100 : value;
      }
      case 'TEXTBEFORE': case 'TEXTAFTER': {
        if(args.length<2||args.length>6)return new Err('#ARG!');
        const value=arg(0),delimiter=arg(1);
        if(isErr(value))return value;if(isErr(delimiter))return delimiter;
        const optional=(i:number,d:number)=>args[i]?.t==='omitted'?d:n(i,d);
        const count=optional(2,1),mode=optional(3,0),end=optional(4,0);
        if(isErr(count))return count;if(isErr(mode))return mode;if(isErr(end))return end;
        const instance=Math.trunc(count),text=this.str(value),delim=this.str(delimiter);
        if(!instance||![0,1].includes(mode)||![0,1].includes(end))return new Err('#ARG!');
        if(!text)return '';
        if(!delim)return name==='TEXTBEFORE'?(instance>0?'':text):(instance>0?text:'');
        if(Math.abs(instance)>text.length)return new Err('#ARG!');
        if(text.length>32767||delim.length>32767)return new Err('#ARG!');
        const escaped=delim.replace(/[.*+?^$\{\}()|[\]\\]/g,'\\$&');
        // A lookahead enumerates overlapping candidates without losing original Unicode offsets.
        const positions=Array.from(text.matchAll(new RegExp('(?=('+escaped+'))',mode?'giu':'gu')),
          m=>({at:m.index!,len:m[1].length}));
        let remaining=Math.abs(instance),cursor=instance>0?0:text.length;
        const ordered=instance>0?positions:positions.reverse();
        for(const hit of ordered){
          if(instance>0?hit.at<cursor:hit.at+hit.len>cursor)continue;
          if(--remaining===0)return name==='TEXTBEFORE'?text.slice(0,hit.at):text.slice(hit.at+hit.len);
          cursor=instance>0?hit.at+hit.len:hit.at;
        }
        if(end&&remaining===1)return name==='TEXTBEFORE'?(instance>0?text:''):(instance>0?'':text);
        return args[5]&&args[5].t!=='omitted'?arg(5):new Err('#N/D!');
      }
      case 'TEXTSPLIT': {
        if(args.length<2||args.length>6)return new Err('#ARG!');
        const value=arg(0);if(isErr(value))return value;
        const delimit=(i:number):string|Err|undefined=>{
          if(!args[i]||args[i].t==='omitted')return undefined;
          const v=this.ev(args[i],si);if(isErr(v))return v;
          if(Array.isArray(v))return new Err('#ARG!');
          return this.str(v);
        };
        const col=delimit(1),row=delimit(2);
        if(isErr(col))return col;if(isErr(row))return row;
        if(!col&&!row)return new Err('#ARG!');
        const ignore=args[3]&&args[3].t!=='omitted'?arg(3):false;
        const mode=args[4]?.t==='omitted'?0:n(4,0);
        if(isErr(ignore))return ignore;if(isErr(mode))return mode;
        if(mode!==0&&mode!==1)return new Err('#ARG!');
        const skip=this.truthy(ignore),text=this.str(value);
        if(text.length>32767||(col?.length??0)>32767||(row?.length??0)>32767)return new Err('#ARG!');
        const split=(v:string,sep:string|undefined)=>sep?v.split(new RegExp(sep.replace(/[.*+?^$\{\}()|[\]\\]/g,'\\$&'),mode?'giu':'gu')):[v];
        const rows=split(text,row).filter(v=>!skip||v!=='').map(v=>split(v,col).filter(c=>!skip||c!=='')).filter(v=>v.length);
        const width=rows.reduce((m,r)=>Math.max(m,r.length),0);
        if(!width||!rows.length)return new Err('#N/D!');
        if(width>16384||rows.length>1048576||width*rows.length>2097152)return new Err('#LICZBA!');
        const pad=args[5]&&args[5].t!=='omitted'?arg(5):new Err('#N/D!');
        return rows.map(r=>Array.from({length:width},(_,i)=>i<r.length?r[i]:pad));
      }
      case 'TEXT': { const v = arg(0); if (isErr(v)) return v; const fmt = arg(1); return isErr(fmt) ? fmt : formatValue(v, this.str(fmt)); }
      // ---- wyszukiwanie
      case 'INDEX': {
        const t = rng(0); const r = n(1, 0), c = n(2, 0); if (bad(r, c)) return bad(r, c)!;
        const rr = (r as number) || (t.length === 1 ? 1 : 0), cc = (c as number) || (t[0]?.length === 1 ? 1 : 0);
        if (rr < 0 || cc < 0 || !Number.isInteger(rr) || !Number.isInteger(cc)) return new Err('#ADR!');
        const selected = t[Math.max(rr, 1) - 1]?.[Math.max(cc, 1) - 1];
        return selected === undefined ? new Err('#ADR!') : selected ?? 0;
      }
      case 'XMATCH': {
        if(args.length<2||args.length>4)return new Err('#ARG!');
        const key=arg(0),mode=args[2]?.t==='omitted'?0:n(2,0),search=args[3]?.t==='omitted'?1:n(3,1);
        if(isErr(key))return key;if(isErr(mode))return mode;if(isErr(search))return search;
        if(![0,-1,1,2].includes(mode)||![1,-1,2,-2].includes(search))return new Err('#ARG!');
        if(this.invalidConditionalRef(args[1],si))return new Err('#ADR!');
        const grid=rng(1);
        if(grid.length>1&&(grid[0]?.length??0)>1)return new Err('#N/D!');
        const values=grid.flat();
        const matches=mode===2?exactLookup(key):(v:Val)=>!isErr(v)&&compare(v,key,'=');
        // Binary wildcard matching is not ordered: use a bounded linear scan.
        // For binary modes validate ordering rather than return a wrong position.
        if(Math.abs(search)===2&&mode!==2){
          const error=values.find(isErr);if(error)return error;
          const order=(a:Val,b:Val)=>compare(a,b,'=')?0:compare(a,b,'<')?-1:1;
          const direction=Math.sign(search);
          for(let i=1;i<values.length;i++)if(order(values[i-1],values[i])*direction>0)return new Err('#N/D!');
          let lo=0,hi=values.length;
          while(lo<hi){const mid=lo+Math.floor((hi-lo)/2);if(order(values[mid],key)*direction<0)lo=mid+1;else hi=mid;}
          if(lo<values.length&&matches(values[lo]))return lo+1;
          if(mode===0)return new Err('#N/D!');
          const index=mode===direction?lo:lo-1;
          return index>=0&&index<values.length&&typeof values[index]===typeof key?index+1:new Err('#N/D!');
        }
        let best=-1;
        for(let j=0;j<values.length;j++){
          const i=search<0?values.length-1-j:j,v=values[i];
          if(isErr(v))return v;
          if(matches(v))return i+1;
          if(Math.abs(mode)!==1||typeof v!==typeof key)continue;
          if(compare(v,key,mode<0?'<':'>')&&(best<0||compare(v,values[best],mode<0?'>':'<')))best=i;
        }
        return best<0?new Err('#N/D!'):best+1;
      }
      case 'MATCH': {
        if (args.length < 2 || args.length > 3) return new Err('#ARG!'); const key = arg(0); if (isErr(key)) return key; const grid = rng(1); const type = args[2] ? n(2) : 1; if (isErr(type)) return type;
        if (![0,1,-1].includes(type)) return new Err('#ARG!');
        if (grid.length > 1 && (grid[0]?.length ?? 0) > 1) return new Err('#N/D!');
        const t = grid.flat();
        if (type === 0) { const matches = exactLookup(key); const i = t.findIndex(matches); return i < 0 ? new Err('#N/D!') : i + 1; }
        let at = -1; for (let i = 0; i < t.length; i++) { const v = t[i]; if (typeof v !== typeof key) continue; if (type > 0 ? (v as number) <= (key as number) : (v as number) >= (key as number)) at = i; else if (type > 0) break; }
        return at < 0 ? new Err('#N/D!') : at + 1;
      }
      case 'SEQUENCE': {
        const R = n(0, 1), C = n(1, 1), st = n(2, 1), sp = n(3, 1); const e = bad(R, C, st, sp); if (e) return e;
        if (typeof R !== 'number' || typeof C !== 'number' || typeof st !== 'number' || typeof sp !== 'number') return new Err('#WARTOŚĆ!');
        if (R < 1 || C < 1) return new Err('#WARTOŚĆ!');
        const rows = Math.trunc(R), cols = Math.trunc(C);
        if (!Number.isSafeInteger(rows) || !Number.isSafeInteger(cols) ||
          rows > 1048576 || cols > 16384 || rows * cols > 2097152) return new Err('#LICZBA!');
        return Array.from({ length: rows }, (_, i) => Array.from({ length: cols }, (_, j) => finiteResult(st + (i * cols + j) * sp)));
      }
      case 'MDETERM': case 'MINVERSE': {
        if(args.length!==1)return new Err('#ARG!');
        const raw=rng(0),size=raw.length;
        if(!size||raw.some(row=>row.length!==size))return new Err('#ARG!');
        // Partial-pivot elimination is cubic. Bound work before allocation.
        if(size>200)return new Err('#LICZBA!');
        for(const row of raw)for(const v of row){
          if(isErr(v))return v;
          if(typeof v!=='number'||!Number.isFinite(v))return new Err('#ARG!');
        }
        const inverse=name==='MINVERSE',width=inverse?size*2:size;
        const a=(raw as number[][]).map((row,r)=>inverse?[...row,...Array.from({length:size},(_,c)=>Number(r===c))]:[...row]);
        let determinant=1;
        for(let i=0;i<size;i++){
          let pivot=i;
          for(let r=i+1;r<size;r++)if(Math.abs(a[r][i])>Math.abs(a[pivot][i]))pivot=r;
          if(a[pivot][i]===0)return inverse?new Err('#LICZBA!'):0;
          if(pivot!==i){[a[i],a[pivot]]=[a[pivot],a[i]];determinant=-determinant;}
          const d=a[i][i];
          if(!inverse){determinant*=d;if(!Number.isFinite(determinant))return new Err('#LICZBA!');}
          else for(let c=0;c<width;c++){a[i][c]/=d;if(!Number.isFinite(a[i][c]))return new Err('#LICZBA!');}
          for(let r=inverse?0:i+1;r<size;r++){
            if(r===i)continue;
            const factor=inverse?a[r][i]:a[r][i]/d;
            if(factor===0)continue;
            for(let c=inverse?0:i+1;c<width;c++){
              a[r][c]-=factor*a[i][c];
              if(!Number.isFinite(a[r][c]))return new Err('#LICZBA!');
            }
            a[r][i]=0;
          }
        }
        return inverse?a.map(row=>row.slice(size)):determinant;
      }
      case 'MUNIT': {
        if(args.length!==1)return new Err('#ARG!');
        const dim=n(0);if(isErr(dim))return dim;
        const size=Math.trunc(dim);
        if(size<1)return new Err('#ARG!');
        if(!Number.isSafeInteger(size)||size*size>2097152)return new Err('#LICZBA!');
        return Array.from({length:size},(_,r)=>Array.from({length:size},(_,c)=>Number(r===c)));
      }
      case 'MMULT': {
        if(args.length!==2)return new Err('#ARG!');
        const a=rng(0),b=rng(1);
        const h=a.length,k=a[0]?.length??0,w=b[0]?.length??0;
        if(!h||!k||!w||k!==b.length||a.some(row=>row.length!==k)||b.some(row=>row.length!==w))return new Err('#ARG!');
        if(h*w>2097152||h*k*w>10000000)return new Err('#LICZBA!');
        for(const matrix of [a,b])for(const row of matrix)for(const v of row){
          if(isErr(v))return v;
          if(typeof v!=='number'||!Number.isFinite(v))return new Err('#ARG!');
        }
        const aa=a as number[][],bb=b as number[][];
        return Array.from({length:h},(_,r)=>Array.from({length:w},(_,c)=>{
          let sum=0;
          for(let i=0;i<k;i++){sum+=aa[r][i]*bb[i][c];if(!Number.isFinite(sum))return new Err('#LICZBA!');}
          return sum;
        }));
      }
      case 'TRANSPOSE': return args.length ? transpose(rng(0)) : new Err('#ARG!');
      case 'TOCOL': case 'TOROW': {
        if(args.length<1||args.length>3)return new Err('#ARG!');
        const raw=this.ev(args[0],si),matrix=Array.isArray(raw)?raw:[[raw]];
        if(!matrix.length||!matrix[0]?.length)return new Err('#ARG!');
        const optional=(i:number)=>args[i]&&args[i].t!=='omitted'?this.num(this.ev(args[i],si)):0;
        const ignore=optional(1),scan=optional(2);
        if(isErr(ignore))return ignore;if(isErr(scan))return scan;
        if(![0,1,2,3].includes(ignore))return new Err('#ARG!');
        const flat:Val[]=[];
        const h=matrix.length,w=matrix[0].length,limit=name==='TOCOL'?1048576:16384;
        for(let i=0;i<h*w;i++){
          const r=scan?i%h:Math.floor(i/w),c=scan?Math.floor(i/h):i%w;
          const v=matrix[r][c];
          if((ignore&1)&&v===null||(ignore&2)&&isErr(v))continue;
          if(flat.length>=limit)return new Err('#LICZBA!');
          flat.push(v??0);
        }
        if(!flat.length)return new Err('#ARG!');
        return name==='TOCOL'?flat.map(v=>[v]):[flat];
      }
      case 'WRAPROWS': case 'WRAPCOLS': {
        if(args.length<2||args.length>3)return new Err('#ARG!');
        const raw=this.ev(args[0],si);
        if(isErr(raw))return raw;
        const source=Array.isArray(raw)?raw:[[raw]];
        if(!source.length||!source[0]?.length||(source.length>1&&source[0].length>1))return new Err('#ARG!');
        const count=this.num(this.ev(args[1],si));if(isErr(count))return count;
        const vector=source.flat(),k=Math.min(Math.trunc(count),vector.length);
        if(k<1)return new Err('#LICZBA!');
        const byRows=name==='WRAPROWS', groups=Math.ceil(vector.length/k);
        const height=byRows?groups:k,width=byRows?k:groups;
        if(height>1048576||width>16384||height*width>2097152)return new Err('#LICZBA!');
        const pad=args[2]?this.scalar(this.ev(args[2],si)):new Err('#N/D!');
        return Array.from({length:height},(_,r)=>Array.from({length:width},(_,c)=>{
          const index=byRows?r*k+c:c*k+r;
          return index<vector.length?vector[index]:pad;
        }));
      }
      case 'EXPAND': {
        if(args.length<2||args.length>4)return new Err('#ARG!');
        const raw=this.ev(args[0],si);
        if(isErr(raw))return raw;
        const source=Array.isArray(raw)?raw:[[raw]];
        if(!source.length||!source[0]?.length)return new Err('#ARG!');
        const size=(n:Node|undefined,original:number):number|Err=>{
          if(!n||n.t==='omitted')return original;
          const raw=this.scalar(this.ev(n,si));if(raw===null||raw==='')return original;
          const v=this.num(raw);if(isErr(v))return v;
          const k=Math.trunc(v);return k<original?new Err('#ARG!'):k;
        };
        const height=size(args[1],source.length),width=size(args[2],source[0].length);
        if(isErr(height))return height;if(isErr(width))return width;
        if(height>1048576||width>16384||height*width>2097152)return new Err('#LICZBA!');
        const pad=args[3]&&args[3].t!=='omitted'?this.scalar(this.ev(args[3],si)):new Err('#N/D!');
        return Array.from({length:height},(_,r)=>Array.from({length:width},(_,c)=>
          r<source.length&&c<source[0].length?source[r][c]:pad));
      }
      case 'TAKE': case 'DROP': {
        if(args.length<2||args.length>3)return new Err('#ARG!');
        const raw=this.ev(args[0],si);
        if(isErr(raw))return raw;
        const source=Array.isArray(raw)?raw:[[raw]];
        if(!source.length||!source[0]?.length)return new Err('#ARG!');
        const slice=(size:number,axis:Node|undefined):[number,number]|Err=>{
          if(!axis||axis.t==='omitted')return [0,size];
          const n=this.num(this.ev(axis,si));if(isErr(n))return n;
          const k=Math.trunc(n);
          if(!k)return new Err('#ARG!'); // empty array is not representable in this evaluator
          const amount=Math.min(Math.abs(k),size);
          if(name==='TAKE')return k>0?[0,amount]:[size-amount,size];
          return k>0?[amount,size]:[0,size-amount];
        };
        if(args.slice(1).every(a=>a.t==='omitted'))return new Err('#ARG!');
        const rows=slice(source.length,args[1]),cols=slice(source[0].length,args[2]);
        if(isErr(rows))return rows;if(isErr(cols))return cols;
        if(rows[0]===rows[1]||cols[0]===cols[1])return new Err('#ARG!');
        return source.slice(...rows).map(row=>row.slice(...cols));
      }
      case 'CHOOSECOLS': case 'CHOOSEROWS': {
        if(args.length<2)return new Err('#ARG!');
        const raw=this.ev(args[0],si);
        if(isErr(raw))return raw;
        const source=Array.isArray(raw)?raw:[[raw]];
        if(!source.length||!source[0]?.length)return new Err('#ARG!');
        const rows=name==='CHOOSEROWS',limit=rows?source.length:source[0].length;
        const picks:number[]=[];
        for(const a of args.slice(1))for(const v of this.cells(a,si)){
          const n=this.num(v);
          if(isErr(n))return n;
          const i=Math.trunc(n);
          if(!i||Math.abs(i)>limit)return new Err('#ARG!');
          picks.push(i<0?limit+i:i-1);
          const height=rows?picks.length:source.length,width=rows?source[0].length:picks.length;
          if(height>1048576||width>16384||height*width>2097152)return new Err('#LICZBA!');
        }
        if(!picks.length)return new Err('#ARG!');
        return rows?picks.map(i=>source[i].slice()):source.map(row=>picks.map(i=>row[i]));
      }
      case 'HSTACK': case 'VSTACK': {
        if(!args.length)return new Err('#ARG!');
        const horizontal=name==='HSTACK';
        const inputs:Val[][][]=[];
        let height=0,width=0;
        for(const a of args){
          const value=this.ev(a,si),matrix=Array.isArray(value)?value:[[value]];
          if(!matrix.length||!matrix[0]?.length)return new Err('#ARG!');
          const h=matrix.length,w=matrix[0].length;
          height=horizontal?Math.max(height,h):height+h;
          width=horizontal?width+w:Math.max(width,w);
          if(height>1048576||width>16384||height*width>2097152)return new Err('#LICZBA!');
          inputs.push(matrix);
        }
        const pad=()=>new Err('#N/D!');
        if(horizontal)return Array.from({length:height},(_,i)=>
          inputs.flatMap(m=>i<m.length?m[i]:Array.from({length:m[0].length},pad)));
        return inputs.flatMap(m=>m.map(row=>[...row,...Array.from({length:width-row.length},pad)]));
      }
      case 'UNIQUE': {
        if (!args.length) return new Err('#ARG!');
        const horizontal = n(1), single = n(2);
        if (isErr(horizontal)) return horizontal;
        if (isErr(single)) return single;
        const rows = horizontal ? transpose(rng(0)) : rng(0);
        const distinct = new Map<string,{row:Val[];count:number}>();
        for (const row of rows) {
          const key = JSON.stringify(row);
          const found = distinct.get(key);
          if (found) found.count++;
          else distinct.set(key,{row,count:1});
        }
        const out = Array.from(distinct.values()).filter(v => !single || v.count === 1).map(v => v.row);
        if (!out.length) return new Err('#N/D!');
        return horizontal ? transpose(out) : out;
      }
      case 'FILTER': {
        if (args.length < 2 || args.length > 3) return new Err('#ARG!');
        const a = rng(0), inc = rng(1);
        const byRow = inc.length === a.length && inc[0]?.length === 1;
        if (!byRow && !(inc.length === 1 && inc[0]?.length === a[0]?.length)) return new Err('#ARG!');
        const error = inc.flat().find(isErr); if (error) return error;
        // Reject non-coercible text rather than treating every nonempty string as true.
        const flags:boolean[]=[];
        for(const v of inc.flat()){
          if(v===null || v===''){flags.push(false);continue;}
          if(typeof v==='boolean'){flags.push(v);continue;}
          if(typeof v==='string' && /^(true|false)$/i.test(v.trim())){flags.push(/^true$/i.test(v.trim()));continue;}
          if(typeof v==='string' && !/^[+-]?(?:\d+(?:[.,]\d*)?|[.,]\d+)(?:e[+-]?\d+)?$/i.test(v.trim()))return new Err('#ARG!');
          const number=this.num(v);if(isErr(number))return number;flags.push(number!==0);
        }
        let out: Val[][];
        if (byRow) { out = a.filter((_, i) => flags[i]); }
        else { const cols = flags.map((include, j) => include ? j : -1).filter(j => j >= 0); out = a.map(row => cols.map(j => row[j])); }
        if (!out.length || !out[0].length) return args[2] ? this.scalar(this.ev(args[2], si)) : new Err('#N/D!');
        return out;
      }
      case 'SORTBY': {
        if(args.length<2)return new Err('#ARG!');
        if(this.invalidConditionalRef(args[0],si))return new Err('#ADR!');
        const data=rng(0),height=data.length,width=data[0]?.length??0;
        if(!height||!width||height*width>2097152)return new Err('#ARG!');
        if(height===1&&width===1){const err=data[0][0];if(isErr(err))return err;}
        const keys:{values:Val[];order:number}[]=[];
        let horizontal:boolean|undefined;
        for(let i=1;i<args.length;i+=2){
          if(args[i].t==='omitted')return new Err('#ARG!');
          if(this.invalidConditionalRef(args[i],si))return new Err('#ADR!');
          const grid=rng(i),cols=grid[0]?.length??0;
          const vertical=grid.length===height&&cols===1;
          const horiz=grid.length===1&&cols===width;
          if(!vertical&&!horiz)return new Err('#ARG!');
          const axis=horizontal??(!vertical&&horiz);
          if(axis?!horiz:!vertical)return new Err('#ARG!');
          horizontal=axis;
          const values=grid.flat(),err=values.find(isErr);if(err)return err;
          const order=args[i+1]?.t==='omitted'?1:n(i+1,1);
          if(isErr(order))return order;if(order!==1&&order!==-1)return new Err('#ARG!');
          keys.push({values,order});
        }
        const indices=Array.from({length:horizontal?width:height},(_,i)=>i);
        if(indices.length*keys.length>2097152)return new Err('#LICZBA!');
        const cmp=(a:Val,b:Val)=>{
          if(a===null||b===null)return a===b?0:a===null?1:-1;
          return compare(a,b,'=')?0:compare(a,b,'<')?-1:1;
        };
        indices.sort((a,b)=>{for(const k of keys){const c=cmp(k.values[a],k.values[b]);if(c)return c*k.order;}return a-b;});
        return horizontal?data.map(row=>indices.map(i=>row[i])):indices.map(i=>data[i]);
      }
      case 'SORT': {
        if (!args.length) return new Err('#ARG!');
        const index = n(1,1), order = n(2,1), horizontal = n(3);
        if (isErr(index)) return index;
        if (isErr(order)) return order;
        if (isErr(horizontal)) return horizontal;
        const a = horizontal ? transpose(rng(0)) : rng(0);
        const col = index - 1, desc = order === -1;
        if (!Number.isInteger(col) || col < 0 || col >= (a[0]?.length ?? 0) || Math.abs(order) !== 1) return new Err('#ARG!');
        const cmp = (x: Val, y: Val) => (typeof x === 'number' && typeof y === 'number' ? x - y : String(x ?? '').localeCompare(String(y ?? ''), 'pl'));
        const result = [...a].sort((r1, r2) => (desc ? -1 : 1) * cmp(r1[col], r2[col]));
        return horizontal ? transpose(result) : result;
      }
      case 'XLOOKUP': {
        if (args.length < 3 || args.length > 6) return new Err('#ARG!');
        const key = arg(0), mode = n(4), search = n(5, 1);
        if (isErr(key)) return key;
        if (isErr(mode)) return mode;
        if (isErr(search)) return search;
        if (![0, -1, 1, 2].includes(mode) || ![1, -1, 2, -2].includes(search)) return new Err('#ARG!');
        const range = rng(1), ret = rng(2), horizontal = range.length === 1;
        if (!horizontal && range[0]?.length !== 1) return new Err('#ARG!');
        const look = range.flat();
        if (look.length !== (horizontal ? ret[0]?.length : ret.length)) return new Err('#ARG!');
        const exact = mode === 2 ? exactLookup(key) : (v: Val) => compare(v, key, '=');
        let best = -1;
        for (let j = 0; j < look.length; j++) {
          const i = search < 0 ? look.length - 1 - j : j;
          const v = look[i];
          if (isErr(v)) return v;
          if (exact(v)) { best = i; break; }
          if (Math.abs(mode) !== 1 || typeof v !== typeof key) continue;
          if (compare(v, key, mode < 0 ? '<' : '>') &&
              (best < 0 || compare(v, look[best], mode < 0 ? '>' : '<'))) best = i;
        }
        if (best < 0) return args[3] ? arg(3) : new Err('#N/D!');
        const result = horizontal ? ret.map(row => [row[best] ?? 0]) : [ret[best].map(v => v ?? 0)];
        return result.length === 1 && result[0].length === 1 ? result[0][0] : result;
      }
      case 'CHOOSE': {
        const k = n(0); if (isErr(k)) return k;
        const index = Math.trunc(k);
        return index >= 1 && index <= 254 && args[index] ? this.ev(args[index], si) : new Err('#ARG!');
      }
      case 'ROW': case 'COLUMN': {
        if (args.length !== 1) return new Err('#ARG!');
        const a = this.conditionalRef(args[0]);
        if (a.t === 'badref') return new Err('#ADR!');
        if (a.t !== 'ref' && a.t !== 'range') return new Err('#ARG!');
        if (this.sheetIdx(a.sheet, si) < 0) return new Err('#ADR!');
        // Scalar evaluation returns the first row/column of a reference.
        return name === 'ROW' ? (a.t === 'ref' ? a.r : a.r1) + 1 : (a.t === 'ref' ? a.c : a.c1) + 1;
      }
      case 'SHEET': case 'SHEETS': {
        if(args.length>1)return new Err('#ARG!');
        if(!args.length)return name==='SHEET'?si+1:this.wb.sheets.length;
        const a=this.conditionalRef(args[0]);
        if(a.t==='badref')return new Err('#ADR!');
        if(a.t==='ref'||a.t==='range'){
          const i=this.sheetIdx(a.sheet,si);
          return i<0?new Err('#ADR!'):name==='SHEET'?i+1:1;
        }
        if(name==='SHEETS')return new Err('#ADR!');
        const v=arg(0);
        if(isErr(v))return v;
        if(typeof v!=='string'||!v)return new Err('#N/D!');
        const i=this.sheetIdx(v,si);
        return i<0?new Err('#N/D!'):i+1;
      }
      case 'ROWS': case 'COLUMNS': {
        if (args.length !== 1) return new Err('#ARG!');
        // Dimensions depend on the reference, not on the values inside its cells.
        const a = this.conditionalRef(args[0]);
        if (a.t === 'badref') return new Err('#ADR!');
        if (a.t === 'ref' || a.t === 'range') {
          if (this.sheetIdx(a.sheet,si)<0) return new Err('#ADR!');
          if (a.t === 'ref') return 1;
          return name === 'ROWS' ? a.r2-a.r1+1 : a.c2-a.c1+1;
        }
        const v = this.ev(args[0],si);
        if (isErr(v)) return v;
        if (!Array.isArray(v)) return 1;
        return name === 'ROWS' ? v.length : v[0]?.length ?? 0;
      }
      // ---- daty
      case 'WORKDAY.INTL': case 'NETWORKDAYS.INTL': {
        if(args.length<2||args.length>4)return new Err('#ARG!');
        const av=n(0),bv=n(1);if(isErr(av))return av;if(isErr(bv))return bv;
        const a=Math.trunc(av),b=Math.trunc(bv),max=2958465;
        if(a<0||a>max||(name==='NETWORKDAYS.INTL'&&(b<0||b>max)))return new Err('#LICZBA!');
        const weekend=args[2]?arg(2):1;if(isErr(weekend))return weekend;
        let mask:string;
        if(typeof weekend==='string'){
          if(!/^[01]{7}$/.test(weekend))return new Err('#ARG!');
          mask=weekend;
        }else if(typeof weekend==='number'&&Number.isInteger(weekend)){
          const starts:Record<number,number>={1:5,2:6,3:0,4:1,5:2,6:3,7:4,11:6,12:0,13:1,14:2,15:3,16:4,17:5};
          const start=starts[weekend];if(start===undefined)return new Err('#LICZBA!');
          mask=Array.from({length:7},(_,i)=>i===start||(weekend<8&&i===(start+1)%7)?'1':'0').join('');
        }else return new Err('#ARG!');
        const perWeek=mask.split('0').length-1;
        const work=(day:number)=>mask[((day+5)%7+7)%7]==='0';
        const holidays=new Set<number>();
        if(args[3])for(const v of this.cells(args[3],si)){
          if(isErr(v))return v;
          if(v===null||v==='')continue;
          if(typeof v!=='number'||v<0||v>max)return new Err('#ARG!');
          const d=Math.floor(v);if(work(d))holidays.add(d);
        }
        const count=(lo:number,hi:number)=>{
          if(hi<lo)return 0;
          const weeks=Math.floor((hi-lo+1)/7);
          let total=weeks*perWeek;
          for(let d=lo+weeks*7;d<=hi;d++)if(work(d))total++;
          for(const d of holidays)if(d>=lo&&d<=hi)total--;
          return total;
        };
        if(name==='NETWORKDAYS.INTL')return a<=b?count(a,b):-count(b,a)||0;
        if(!perWeek)return new Err('#ARG!');
        if(!b)return a;
        const dir=Math.sign(b),need=Math.abs(b),limit=dir>0?max-a:a;
        const reached=(distance:number)=>dir>0?count(a+1,a+distance):count(a-distance,a-1);
        if(need>reached(limit))return new Err('#LICZBA!');
        let lo=1,hi=limit;
        while(lo<hi){const mid=Math.floor((lo+hi)/2);if(reached(mid)>=need)hi=mid;else lo=mid+1;}
        return a+dir*lo;
      }
      case 'DAYS360': {
        if(args.length<2||args.length>3)return new Err('#ARG!');
        const a=n(0),b=n(1),method=args[2]?arg(2):false;
        if(isErr(a))return a;if(isErr(b))return b;if(isErr(method))return method;
        if(a<0||b<0||a>=2958466||b>=2958466)return new Err('#LICZBA!');
        const d1=serialDate(Math.floor(a)),d2=serialDate(Math.floor(b));
        const last=(d:Date)=>d.getUTCDate()===new Date(Date.UTC(d.getUTCFullYear(),d.getUTCMonth()+1,0)).getUTCDate();
        let x=d1.getUTCDate(),y=d2.getUTCDate(),months=(d2.getUTCFullYear()-d1.getUTCFullYear())*12+d2.getUTCMonth()-d1.getUTCMonth();
        if(this.truthy(method)){x=Math.min(x,30);y=Math.min(y,30);}
        else {if(last(d1))x=30;if(last(d2)){if(x<30){months++;y=1;}else y=30;}}
        return 30*months+y-x;
      }
      case 'WORKDAY': case 'NETWORKDAYS': {
        if (args.length < 2) return new Err('#ARG!');
        const a = n(0), b = n(1);
        if (isErr(a)) return a;
        if (isErr(b)) return b;
        const start = Math.floor(a), end = Math.trunc(b);
        if (!Number.isFinite(start) || !Number.isFinite(end) || Math.abs(start) > 1e8 || Math.abs(end) > 1e8) return new Err('#LICZBA!');
        const holidays = new Set<number>();
        const weekday = (day: number) => ((day + 5) % 7 + 7) % 7 < 5;
        if (args[2]) for (const value of rng(2).flat()) {
          if (isErr(value)) return value;
          if (typeof value === 'number' && weekday(Math.floor(value))) holidays.add(Math.floor(value));
        }
        if (name === 'NETWORKDAYS') {
          const lo = Math.min(start,end), hi = Math.max(start,end);
          const weeks = Math.floor((hi-lo+1)/7);
          let total = weeks*5;
          for (let day = lo+weeks*7; day <= hi; day++) if (weekday(day)) total++;
          for (const day of holidays) if (day >= lo && day <= hi) total--;
          return start > end && total ? -total : total;
        }
        if (!end) return start;
        const direction = Math.sign(end);
        const weeks = Math.floor((Math.abs(end)-1)/5);
        let day = start + direction*weeks*7, left = Math.abs(end)-weeks*5;
        for (const h of holidays) if ((h-start)*direction > 0 && (day-h)*direction >= 0) left++;
        while (left) {
          day += direction;
          if (weekday(day) && !holidays.has(day)) left--;
        }
        return day;
      }
      case 'WEEKNUM': {
        if(args.length<1||args.length>2)return new Err('#ARG!');
        const value=n(0),mode=n(1,1);
        if(isErr(value))return value;if(isErr(mode))return mode;
        if(value<1||value>=2958466)return new Err('#LICZBA!');
        const d=serialDate(Math.floor(value));
        if(!Number.isFinite(d.getTime()))return new Err('#LICZBA!');
        if(mode===21){
          d.setUTCDate(d.getUTCDate()+4-(d.getUTCDay()||7));
          return NUM(Math.floor((d.getTime()-Date.UTC(d.getUTCFullYear(),0,1))/604800000)+1);
        }
        const start=mode===1?0:mode===2?1:Number.isInteger(mode)&&mode>=11&&mode<=17?(mode-10)%7:-1;
        if(start<0)return new Err('#LICZBA!');
        const jan=new Date(Date.UTC(d.getUTCFullYear(),0,1));
        const offset=(jan.getUTCDay()-start+7)%7;
        return Math.floor(((d.getTime()-jan.getTime())/86400000+offset)/7)+1;
      }
      case 'ISOWEEKNUM': {
        const value = n(0); if (isErr(value)) return value;
        const d = serialDate(Math.floor(value));
        d.setUTCDate(d.getUTCDate() + 4 - (d.getUTCDay() || 7));
        return NUM(Math.floor((d.getTime() - Date.UTC(d.getUTCFullYear(),0,1))/604800000)+1);
      }
      case 'DATE': {
        if (args.length !== 3) return new Err('#ARG!');
        const y = n(0), m = n(1), d = n(2); if (bad(y,m,d)) return bad(y,m,d)!;
        const year = Math.trunc(y as number);
        if (year < 0 || year >= 10000) return new Err('#LICZBA!');
        const serial = toSerial(year < 1900 ? year + 1900 : year, Math.trunc(m as number), Math.trunc(d as number));
        return NUM(serial);
      }
      case 'YEAR': case 'MONTH': case 'DAY': { const x = n(0); if (isErr(x)) return x; const d = serialDate(x); return name === 'YEAR' ? d.getUTCFullYear() : name === 'MONTH' ? d.getUTCMonth() + 1 : d.getUTCDate(); }
      case 'WEEKDAY': { const x = n(0), t = n(1, 1); if (bad(x, t)) return bad(x, t)!; const wd = serialDate(x as number).getUTCDay(); if (t === 3) return (wd + 6) % 7;
        if (t === 1) return wd + 1;
        if (t === 2) return (wd + 6) % 7 + 1;
        if (typeof t === 'number' && Number.isInteger(t) && t >= 11 && t <= 17) return (wd + 17 - t) % 7 + 1;
        return new Err('#LICZBA!'); }
      case 'EDATE': case 'EOMONTH': {
        const x = n(0), k = n(1); if (bad(x, k)) return bad(x, k)!; const d = serialDate(x as number);
        const base = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + Math.trunc(k as number), 1));
        if (name === 'EOMONTH') return toSerial(base.getUTCFullYear(), base.getUTCMonth() + 2, 0);
        const last = new Date(Date.UTC(base.getUTCFullYear(), base.getUTCMonth() + 1, 0)).getUTCDate();
        return toSerial(base.getUTCFullYear(), base.getUTCMonth() + 1, Math.min(d.getUTCDate(), last));
      }
      case 'DAYS': { const a = n(0), b = n(1); return bad(a, b) ?? Math.floor(a as number) - Math.floor(b as number); }
      case 'DATEDIF': {
        if (args.length !== 3) return new Err('#ARG!');
        const a = n(0), b = n(1); if (bad(a, b)) return bad(a, b)!;
        const unit = arg(2); if (isErr(unit)) return unit;
        const u = this.str(unit).toUpperCase();
        if ((a as number) > (b as number)) return new Err('#LICZBA!');
        const d1 = serialDate(a as number), d2 = serialDate(b as number);
        let months = (d2.getUTCFullYear() - d1.getUTCFullYear()) * 12 + d2.getUTCMonth() - d1.getUTCMonth(); if (d2.getUTCDate() < d1.getUTCDate()) months--;
        if (u === 'YM') return months % 12;
        if (u === 'YD') {
          const base = (year: number) => toSerial(year,d1.getUTCMonth()+1,d1.getUTCDate());
          const year = d2.getUTCFullYear();
          return Math.floor(b as number) - base(base(year) > (b as number) ? year-1 : year);
        }
        if (u === 'D') return Math.floor(b as number) - Math.floor(a as number); if (u === 'M') return months; if (u === 'Y') return Math.floor(months / 12);
        return new Err('#LICZBA!');
      }
      case 'HOUR': case 'MINUTE': case 'SECOND': { const x = n(0); if (isErr(x)) return x; const t = Math.round((x - Math.floor(x)) * 86400) % 86400; return name === 'HOUR' ? Math.floor(t / 3600) : name === 'MINUTE' ? Math.floor(t / 60) % 60 : t % 60; }
      case 'TIME': {
        if (args.length !== 3) return new Err('#ARG!');
        const h = n(0), m = n(1), s = n(2); if (bad(h,m,s)) return bad(h,m,s)!;
        const parts = [h,m,s].map(v=>Math.trunc(v as number));
        const total = parts[0]*3600 + parts[1]*60 + parts[2];
        if (parts.some(v=>Math.abs(v)>32767) || total < 0) return new Err('#LICZBA!');
        return (total % 86400) / 86400;
      }
      // ---- finanse
      case 'DOLLARDE': case 'DOLLARFR': {
        if(args.length!==2)return new Err('#ARG!');
        const amount=n(0),fraction=n(1);
        if(isErr(amount))return amount;
        if(isErr(fraction))return fraction;
        if(fraction<0)return new Err('#LICZBA!');
        const denom=Math.trunc(fraction);
        if(!denom)return new Err('#DZIEL/0!');
        if(!Number.isSafeInteger(denom))return new Err('#LICZBA!');
        const whole=Math.trunc(amount),part=amount-whole;
        const scale=10**Math.ceil(Math.log10(denom));
        return NUM(whole+part*(name==='DOLLARDE'?scale/denom:denom/scale));
      }
      case 'FVSCHEDULE': {
        if (args.length!==2) return new Err('#ARG!');
        const principal=n(0); if (isErr(principal)) return principal;
        let result=principal;
        for (const rate of this.cells(args[1],si)) {
          if (isErr(rate)) return rate;
          if (rate===null) continue;
          if (typeof rate!=='number') return new Err('#ARG!');
          result *= 1+rate;
        }
        return NUM(result);
      }
      case 'MIRR': {
        if (args.length!==3) return new Err('#ARG!');
        const finance=n(1), reinvest=n(2);
        if (isErr(finance)) return finance;
        if (isErr(reinvest)) return reinvest;
        const values=this.cells(args[0],si);
        const err=values.find(isErr); if (err) return err;
        let costs=0, proceeds=0, periods=0;
        for (const v of values) {
          if (typeof v!=='number') continue;
          proceeds=proceeds*(1+reinvest)+Math.max(0,v);
          if (v<0) costs-=v/(1+finance)**periods;
          periods++;
        }
        if (!costs || !proceeds || periods<2) return new Err('#DZIEL/0!');
        return NUM((proceeds/costs)**(1/(periods-1))-1);
      }
      case 'RRI': case 'PDURATION': case 'ISPMT': case 'DDB': case 'NPER':
      case 'IPMT': case 'PPMT': case 'CUMIPMT': case 'CUMPRINC': {
        const cumulative = name==='CUMIPMT' || name==='CUMPRINC';
        const minArgs = cumulative ? 6 : ['NPER','RRI','PDURATION'].includes(name) ? 3 : 4;
        const maxArgs = ['NPER','DDB'].includes(name) ? 5 : ['IPMT','PPMT'].includes(name) ? 6 : minArgs;
        if (args.length<minArgs || args.length>maxArgs) return new Err('#ARG!');
        const v:number[]=[];
        for (let i=0;i<6;i++) {
          const value=n(i,name==='DDB' && i===4 ? 2 : 0);
          if (isErr(value)) return value;
          v.push(value);
        }
        const [a,b,c,d,e,f]=v;
        const invalid = new Err('#LICZBA!');
        if (name==='RRI') return a<=0 || b===0 || c/b<0 ? invalid : NUM((c/b)**(1/a)-1);
        if (name==='PDURATION') return a<=0 || b<=0 || c<=0 ? invalid : NUM((Math.log(c)-Math.log(b))/Math.log1p(a));
        if (name==='ISPMT') return c===0 ? new Err('#DZIEL/0!') : NUM(-d*a*(1-b/c));
        if (name==='DDB') {
          if (a<0 || b<0 || c<=0 || d<1 || d>c || e<=0) return invalid;
          const rate=Math.min(1,e/c), opening=a*(1-rate)**(d-1);
          return NUM(Math.max(0,Math.min(opening*rate,opening-b)));
        }
        if (name==='NPER') {
          if (a===0) return b===0 ? new Err('#DZIEL/0!') : NUM(-(c+d)/b);
          if (a<=-1) return invalid;
          const payment=b*(1+(e ? a : 0));
          return NUM(Math.log((payment-a*d)/(payment+a*c))/Math.log1p(a));
        }
        const rate=a, periods=cumulative ? b : c, principal=cumulative ? c : d;
        const first=cumulative ? Math.trunc(d) : b, last=cumulative ? Math.trunc(e) : b;
        const future=cumulative ? 0 : e;
        if (periods<=0 || first<1 || last>periods || last<first || rate<=-1) return invalid;
        if (cumulative && (rate<=0 || principal<=0 || (f!==0 && f!==1))) return invalid;
        const due=f!==0, factor=due ? 1+rate : 1;
        const growth=(k:number)=>Math.expm1(k*Math.log1p(rate));
        const payment=rate===0 ? -(principal+future)/periods :
          -rate*(principal*(1+growth(periods))+future)/(factor*growth(periods));
        const interest=(period:number) => {
          if (rate===0 || (due && period===1)) return 0;
          const g=growth(period-1);
          return -(principal*rate*(1+g)+payment*factor*g)/factor;
        };
        if (!cumulative) return NUM(name==='IPMT' ? interest(first) : payment-interest(first));
        // Principal installments after the initial payment form a geometric series.
        const start = due && first===1 ? 2 : first;
        const paid = (start>first ? payment : 0) +
          (start>last ? 0 : (payment-interest(start))*growth(last-start+1)/rate);
        return NUM(name==='CUMPRINC' ? paid : payment*(last-first+1)-paid);
      }
      case 'PMT': case 'FV': case 'PV': {
        const r = n(0), np = n(1), a = n(2), b = n(3, 0), ty = n(4, 0); if (bad(r, np, a, b, ty)) return bad(r, np, a, b, ty)!;
        const R = r as number, N = np as number, A = a as number, B = b as number, T = ty as number;
        const growth = R > -1 ? Math.expm1(N * Math.log1p(R)) : Math.pow(1 + R,N) - 1;
        const f = R > -1 ? Math.exp(N * Math.log1p(R)) : Math.pow(1 + R,N);
        const ann = R === 0 ? N : (1 + R*T) * (growth/R);
        if (name === 'PMT') return ann === 0 ? new Err('#DZIEL/0!') : -(B + A*f) / ann;   // A = wartość bieżąca, B = przyszła
        if (name === 'FV') return R === 0 ? -(B + A * N) : -(B * f + A * ann);                                // A = rata, B = wartość bieżąca
        return R === 0 ? -(B + A * N) : -(B + A * ann) / f;                                                   // A = rata, B = wartość przyszła
      }
      case 'NPV': { const r = n(0); if (isErr(r)) return r; const values = args.slice(1).flatMap((_, i) => rng(i + 1).flat()); const error = values.find(isErr); if (error) return error; const vs = values.filter((v): v is number => typeof v === 'number'); return vs.reduce((s, v, i) => s + v / Math.pow(1 + r, i + 1), 0); }
      default: return new Err('#NAZWA?');
    }
  }

  truthy(v: Val): boolean {
    if (typeof v === 'string') return /^(true|prawda)$/i.test(v) || (v !== '' && !/^(false|fałsz)$/i.test(v) && Number(v) !== 0 && !Number.isNaN(Number(v)));
    return !!v;
  }
}

function compare(a: Val, b: Val, op: string): boolean {
  const norm = (v: Val) => (v === null ? '' : v);
  let x = norm(a), y = norm(b);
  if (typeof x === 'string' && typeof y === 'string') { x = x.toLowerCase(); y = y.toLowerCase(); }
  else if (typeof x !== typeof y) { // liczby < tekst < logiczne
    const rank = (v: unknown) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2);
    if (x === '' && typeof y === 'number') x = 0; else if (y === '' && typeof x === 'number') y = 0;
    else { x = rank(x); y = rank(y); }
  }
  switch (op) {
    case '=': return x === y; case '<>': return x !== y;
    case '<': return x < y; case '>': return x > y; case '<=': return x <= y; default: return x >= y;
  }
}

// Tokenize escaped wildcards separately; avoid an exponentially backtracking regex.
function wildcardTokens(key: string) {
  const source = Array.from(key.toLowerCase());
  const pattern: { kind: 'literal' | 'star' | 'any'; value?: string }[] = [];
  for (let i=0; i<source.length; i++) {
    const ch = source[i];
    if (ch === '~' && ['~','*','?'].includes(source[i+1])) {
      pattern.push({kind:'literal',value:source[++i]});
    } else if (ch === '*') {
      if (pattern.at(-1)?.kind !== 'star') pattern.push({kind:'star'});
    } else if (ch === '?') pattern.push({kind:'any'});
    else pattern.push({kind:'literal',value:ch});
  }
  return pattern;
}

// SEARCH matches a wildcard pattern at any position, including literal escaped
// wildcards. The suffix DP uses bounded work and two rows, not a backtracking regex.
function searchWildcard(key:string,text:string,start:number):number|Err {
  if (!/[*?]|~~/.test(key)) return text.toLowerCase().indexOf(key.toLowerCase(),start);
  const pattern=wildcardTokens(key);
  const chars=Array.from(text.slice(start).toLowerCase());
  if ((chars.length+1)*pattern.length>16_000_000) return new Err('#ARG!');
  let next=new Uint8Array(chars.length+1).fill(1);
  let row=new Uint8Array(chars.length+1);
  for(let i=pattern.length-1;i>=0;i--){
    const t=pattern[i];
    row[chars.length]=t.kind==='star'?next[chars.length]:0;
    for(let j=chars.length-1;j>=0;j--){
      row[j]=t.kind==='star'?(next[j]||row[j+1]):
        (t.kind==='any'||t.value===chars[j])?next[j+1]:0;
    }
    [row,next]=[next,row];
  }
  const pos=next.indexOf(1);
  if(pos<0)return -1;
  // Convert the case-folded position back to an offset in the original string.
  let offset=start,folded=0;
  for(const ch of text.slice(start)){
    if(folded>=pos)break;
    folded+=Array.from(ch.toLowerCase()).length;
    offset+=ch.length;
  }
  return offset;
}

// Exact lookup text is not a SUMIF criterion: comparison prefixes are literal.
function exactLookup(key: Val): (v: Val) => boolean {
  if (typeof key !== 'string') return v => !isErr(v) && compare(v,key,'=');
  const pattern=wildcardTokens(key);
  return v => {
    if (typeof v !== 'string') return false;
    const chars=Array.from(v.toLowerCase());
    let i=0,j=0,star=-1,retry=0;
    while (i<chars.length) {
      const t=pattern[j];
      if (t?.kind==='any' || (t?.kind==='literal' && t.value===chars[i])) {i++;j++;}
      else if (t?.kind==='star') {star=j++;retry=i;}
      else if (star>=0) {j=star+1;i=++retry;}
      else return false;
    }
    while (pattern[j]?.kind==='star') j++;
    return j===pattern.length;
  };
}

function criterion(c: Val): (v: Val) => boolean {
  if (typeof c === 'string') {
    const m = /^(<>|<=|>=|=|<|>)(.*)$/.exec(c);
    if (m) {
      if ((m[1] === '=' || m[1] === '<>') && /[*?]|~~/.test(m[2])) {
        const match = exactLookup(m[2]);
        return v => !isErr(v) && (m[1] === '=' ? match(v) : !match(v));
      }
      const rhs = m[2] !== '' && !Number.isNaN(Number(m[2])) ? Number(m[2]) : m[2];
      return (v) => compare(v, rhs, m[1]);
    }
    if (/[*?]|~~/.test(c)) return exactLookup(c);
  }
  return (v) => compare(v, c, '=');
}

// ---------------- narzędzia: przepisywanie referencji ----------------
/** Zamienia referencje w formule funkcją f(sheet, r, c) -> tekst; reszta formuły bez zmian. */
export function mapRefs(src: string, f: (sheet: string | undefined, c1: string, r1: string, c2: string | undefined, r2: string | undefined, raw: string) => string): string {
  const re = /("([^"]|"")*")|((?:'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_]*)!)?(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?::(\$?)([A-Za-z]{1,3})(\$?)(\d+))?(?![\p{L}\p{N}_(])/gu;
  return src.replace(re, (m, str, _a, sheetPart, d1, c1, d2, r1, d3, c2, d4, r2, offset) => {
    if (str || (offset && /[\p{L}\p{N}_.]/u.test(src[offset-1]))) return m;
    const sheet = sheetPart ? sheetPart.slice(0, -1).replace(/^'|'$/g, '').replace(/''/g, "'") : undefined;
    return f(sheet, d1 + c1.toUpperCase(), d2 + r1, c2 ? d3 + c2.toUpperCase() : undefined, c2 ? d4 + r2 : undefined, m);
  });
}

/** Przesuwa referencje względne (jak przy kopiowaniu komórki o dr, dc). */
export function shiftFormula(src: string, dr: number, dc: number): string {
  const sh = (c: string, r: string): string => {
    const ac = c.startsWith('$'), ar = r.startsWith('$');
    const ci = colIndex(c.replace('$', '')) + (ac ? 0 : dc);
    const ri = parseInt(r.replace('$', ''), 10) + (ar ? 0 : dr);
    if (ci < 0 || ci >= 16384 || ri < 1 || ri > 1048576) return '#REF!';
    return `${ac ? '$' : ''}${colName(ci)}${ar ? '$' : ''}${ri}`;
  };
  return mapRefs(src, (sheet, c1, r1, c2, r2) => {
    const pre = sheetPrefix(sheet);
    const a=sh(c1,r1), b=c2 ? sh(c2,r2!) : '';
    return a==='#REF!' || b==='#REF!' ? '#REF!' : pre+a+(b?':'+b:'');
  });
}

/** Poprawia referencje po wstawieniu (delta>0) lub usunięciu (delta<0) wierszy/kolumn w arkuszu targetSheet. */
export function adjustFormula(src: string, curSheet: string, targetSheet: string, axis: 'row' | 'col', index: number, delta: number): string {
  const part = (s: string) => { const m = /^(\$?)([A-Za-z]+|\d+)$/.exec(s)!; return { abs: m[1], v: m[2] }; };
  const adj = (i: number, isEnd: boolean, single: boolean): number | null => {
    if (delta > 0) return i >= index ? i + delta : i;
    const n = -delta;
    if (i < index) return i;
    if (i >= index + n) return i - n;
    return single ? null : isEnd ? index - 1 : index;
  };
  return mapRefs(src, (sheet, c1, r1, c2, r2) => {
    if ((sheet ?? curSheet).toLowerCase() !== targetSheet.toLowerCase()) {
      const pre = sheetPrefix(sheet);
      return pre + c1 + r1 + (c2 ? ':' + c2 + r2 : '');
    }
    const one = (c: string, r: string, isEnd: boolean, single: boolean): string | null => {
      const cc = part(c), rr = part(r);
      let ci = colIndex(cc.v), ri = parseInt(rr.v, 10) - 1;
      const na = axis === 'col' ? adj(ci, isEnd, single) : adj(ri, isEnd, single);
      if (na === null || na < 0 || na >= (axis==='col'?16384:1048576)) return null;
      if (axis === 'col') ci = na; else ri = na;
      return `${cc.abs}${colName(ci)}${rr.abs}${ri + 1}`;
    };
    const pre = sheetPrefix(sheet);
    if (!c2) { const a = one(c1, r1, false, true); return a ? pre + a : '#REF!'; }
    const value = (c:string,r:string) => axis==='col' ? colIndex(part(c).v) : Number(part(r).v)-1;
    const start=value(c1,r1), end=value(c2,r2!);
    if (delta<0 && Math.min(start,end)>=index && Math.max(start,end)<index-delta) return '#REF!';
    const a = one(c1,r1,start>end,false), b = one(c2,r2!,start<=end,false);
    if (!a || !b) return '#REF!';
    return pre + a + ':' + b;
  });
}

/** Formuła wpisana przez użytkownika -> postać zapisywana w plikach (angielskie nazwy, przecinki). */
export function normalizeFormula(src: string): string {
  return src.split(/("(?:[^"]|"")*"|'(?:[^']|'')*')/).map((part, i) => {
    if (i % 2) return part;
    return part
      .replace(/;/g, ',')
      .replace(/[\p{L}_][\p{L}\p{N}_.]*(?=\()/gu, (id) => PL[id.toUpperCase()] ?? id.toUpperCase())
      .replace(/\b(PRAWDA|FAŁSZ)\b/giu, (w) => (w.toUpperCase() === 'PRAWDA' ? 'TRUE' : 'FALSE'));
  }).join('');
}

/** Dla Excela: LET/LAMBDA -> _xlfn.* i parametry z prefiksem _xlpm. */
const XL_FN = /^(RRI|PDURATION|PHI|GAUSS|XLOOKUP|LET|LAMBDA|MAP|REDUCE|SCAN|BYROW|BYCOL|MAKEARRAY)$/i;
export function xlLet(f: string): string {
  if (!/\b(RRI|PDURATION|PHI|GAUSS|XLOOKUP|LET|LAMBDA|MAP|REDUCE|SCAN|BYROW|BYCOL|MAKEARRAY)\s*\(/i.test(f)) return f;
  let toks: Tok[];
  try { toks = tokenize(f); } catch { return f; }
  const names = new Set<string>();
  const stack: { kind: 'let' | 'lambda' | 'other'; arg: number }[] = [];
  toks.forEach((t, i) => {
    if (t.t === 'lp') { const p = toks[i - 1]; stack.push({ kind: p?.t === 'id' && /^LET$/i.test(p.v) ? 'let' : p?.t === 'id' && /^LAMBDA$/i.test(p.v) ? 'lambda' : 'other', arg: 0 }); }
    else if (t.t === 'rp') stack.pop();
    else if (t.t === 'sep' && stack.length) stack[stack.length - 1].arg++;
    else if (t.t === 'id' && stack.length) {
      const top = stack[stack.length - 1]; const prev = toks[i - 1], next = toks[i + 1];
      const whole = (prev?.t === 'lp' || prev?.t === 'sep') && (next?.t === 'sep' || next?.t === 'rp');
      if (top.kind === 'let' && top.arg % 2 === 0 && next?.t === 'sep') names.add(t.v.toLowerCase());
      else if (top.kind === 'lambda' && whole && next?.t === 'sep') names.add(t.v.toLowerCase());
    }
  });
  return toks.map((t, i) => {
    if (t.t === 'str') return '"' + t.v.replace(/"/g, '""') + '"';
    if (t.t === 'sep') return ',';
    if (t.t === 'id') {
      if (toks[i + 1]?.t === 'lp') return XL_FN.test(t.v) ? '_xlfn.' + t.v.toUpperCase() : names.has(t.v.toLowerCase()) ? '_xlpm.' + t.v : t.v;
      if (names.has(t.v.toLowerCase())) return '_xlpm.' + t.v;
    }
    return t.v;
  }).join('');
}
