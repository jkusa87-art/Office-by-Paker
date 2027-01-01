import { columns as columnAxis, rows as rowAxis } from './axisGeometry';
import { readAreas, writeAreas } from './printAreas';
// Import i eksport ODS (OpenDocument Spreadsheet, ISO/IEC 26300).
import PakerZip from '../io/paker-zip.mjs';
import { Cell, Sheet, Style, Workbook, addr, key, newSheet, parseAddr, MAX_ROWS, MAX_COLS, validTabColor, rowHidden, rowHiddenMap } from './model';
import { ChartDef, ChartType, readChartData, lookOf, PALETTE, type SeriesLook } from './chart';
import { linked, linkFrom, masterName, pageStyles, readPage } from './ods-page';
import { CondRule, cellsToRects, condFromOds, condToOds, dvFromOds, dvToOds, parseOdsRange } from './rules';
import { Err, Evaluator, isErr, externalErrorCode, internalErrorCode, mapRefs, xlLet } from './formula';
import { parseFmt, dateToSerial, serialToDate, formatValue, fmtSections, textFormatParts, fractionFormat } from './format';
import { dataUriToBytes, esc, extFromMime, imageSize } from '../io/util';
import { packageImage } from '../io/package-image';
// XML normalizuje surowe znaki odstępu w atrybutach. Calc czyta też treść akapitów.
const stringAttr = (s: string) => esc(s).replace(/\n/g, '&#10;').replace(/\r/g, '&#13;').replace(/\t/g, '&#9;');
const paragraphs = (s: string) => s.split(/\r\n?|\n/).map(line => {
  const text = esc(line).replace(/\t/g, '<text:tab/>').replace(/^ +| +$| {2,}/g, spaces =>
    '<text:s text:c="' + spaces.length + '"/>');
  return '<text:p>' + text + '</text:p>';
}).join('');

let sparkN = 0;
const sparkGuid = (n: number) => `00000000-0000-4000-8000-${String(n).padStart(12, '0')}`;

const NS = {
  office: 'urn:oasis:names:tc:opendocument:xmlns:office:1.0',
  style: 'urn:oasis:names:tc:opendocument:xmlns:style:1.0',
  text: 'urn:oasis:names:tc:opendocument:xmlns:text:1.0',
  table: 'urn:oasis:names:tc:opendocument:xmlns:table:1.0',
  fo: 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0',
  number: 'urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0',
  draw: 'urn:oasis:names:tc:opendocument:xmlns:drawing:1.0',
  svg: 'urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0',
  xlink: 'http://www.w3.org/1999/xlink',
};
const NS_DECL = [
  `xmlns:office="${NS.office}"`, `xmlns:style="${NS.style}"`, `xmlns:text="${NS.text}"`, `xmlns:table="${NS.table}"`,
  `xmlns:fo="${NS.fo}"`, `xmlns:number="${NS.number}"`, 'xmlns:dc="http://purl.org/dc/elements/1.1/"',
  'xmlns:chart="urn:oasis:names:tc:opendocument:xmlns:chart:1.0"', 'xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0"', 'xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"', 'xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0"', `xmlns:draw="${NS.draw}"`, `xmlns:svg="${NS.svg}"`, `xmlns:xlink="${NS.xlink}"`, 'xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"',
].join(' ');

function mapOutsideStrings(s: string, fn: (part: string) => string): string {
  // A double quote in an apostrophe-quoted sheet name is not a string
  // literal. Keep that entire reference together for mapRefs/ODF conversion.
  let start=0, out='';
  for(const match of s.matchAll(/('(?:[^']|'')*')|("(?:[^"]|"")*")/g)){
    if(!match[2])continue;
    out+=fn(s.slice(start,match.index))+match[2];
    start=match.index!+match[2].length;
  }
  return out+fn(s.slice(start));
}

// ---------- konwersja formuł ----------
function odsBorders(s: Style): string {
  const line = `${s.bw === 'thick' ? '2.49pt' : s.bw === 'medium' ? '1.76pt' : '0.74pt'} solid ${s.bc ?? '#000000'}`;
  if (s.bd!.length === 4) return ` fo:border="${line}"`;
  return ([['t', 'top'], ['b', 'bottom'], ['l', 'left'], ['r', 'right']] as const).filter(([ch]) => s.bd!.includes(ch)).map(([, n]) => ` fo:border-${n}="${line}"`).join('');
}

export function odfToExcel(f: string, currentSheet?:string): string {
  let arrayDepth=0;
  f = f.replace(/^(of:|oooc:|ooow:)?=/, '');
  return mapOutsideStrings(f, (part) =>
    part
      .replace(/COM\.MICROSOFT\./gi, '').replace(/_xlpm\./g, '')
      .replace(/\[(\$?(?:'(?:[^']|'')+'|[^.\]:'\s]+)?)\.(\$?[A-Za-z]+\$?\d+)(?::(?:(\$?(?:'(?:[^']|'')+'|[^.\]:'\s]+)?)\.)?(\$?[A-Za-z]+\$?\d+))?\]/g,
        (_m, sheet: string, a: string, endSheet?: string, b?: string) => {
          const sn = sheet.replace(/^\$/, '');
          const name=(value:string)=>value.replace(/^\$/,'').replace(/^'|'$/g,'').replace(/''/g,"'").toLowerCase();
          // The model has no 3-D references. Do not silently reinterpret an
          // explicit second sheet as the first, which changes calculated data.
          if(endSheet && name(endSheet)!==(sn?name(sn):currentSheet?.toLowerCase()))
            throw new Error('Nieobsługiwany zakres formuły ODS obejmujący różne arkusze.');
          const pre = sn ? (/^'/.test(sn) ? sn : /[^\p{L}\p{N}_]/u.test(sn) ? `'${sn}'` : sn) + '!' : '';
          return pre + a + (b ? ':' + b : '');
        })
      .replace(/'(?:[^']|'')*'|[{};|]/g,m=>{
        if(m==='{')arrayDepth++;else if(m==='}')arrayDepth=Math.max(0,arrayDepth-1);
        return m===';'?',':m==='|'&&arrayDepth?';':m;
      }),
  );
}
// Funkcje nowsze niż ODF: LibreOffice rozpoznaje je w ODS tylko z prefiksem COM.MICROSOFT. (parametry LET/LAMBDA z _xlpm.)
const ODF_MS_FN = /(PERCENTOF|CHOOSECOLS|CHOOSEROWS|HSTACK|VSTACK|TAKE|DROP|EXPAND|WRAPROWS|WRAPCOLS|TOCOL|TOROW|ARRAYTOTEXT|VALUETOTEXT|ENCODEURL|TEXTBEFORE|TEXTAFTER|TEXTSPLIT|TEXTJOIN|CONCAT|XLOOKUP|XMATCH|FILTER|SORT|SORTBY|UNIQUE|SEQUENCE|RANDARRAY|CEILING\.MATH|FLOOR\.MATH|COVARIANCE\.S|COMBINA|BINOM\.DIST|BINOM\.DIST\.RANGE|BINOM\.INV|GAMMA|GAMMALN\.PRECISE|GAMMA\.DIST|GAMMA\.INV|CHISQ\.DIST|CHISQ\.DIST\.RT|CHISQ\.TEST|CHISQ\.INV|CHISQ\.INV\.RT|BETA\.DIST|BETA\.INV|T\.DIST|T\.DIST\.RT|T\.DIST\.2T|T\.INV|T\.INV\.2T|F\.DIST|F\.DIST\.RT|F\.INV|F\.INV\.RT|F\.TEST|T\.TEST|POISSON\.DIST|HYPGEOM\.DIST|NEGBINOM\.DIST|EXPON\.DIST|NORM\.DIST|NORM\.S\.DIST|NORM\.INV|NORM\.S\.INV|LOGNORM\.DIST|LOGNORM\.INV|WEIBULL\.DIST|CONFIDENCE\.NORM|CONFIDENCE\.T|SKEW\.P|Z\.TEST|ERF\.PRECISE|ERFC\.PRECISE|CEILING\.PRECISE|FLOOR\.PRECISE|ISO\.CEILING|RANK\.AVG|MODE\.MULT|RANK\.EQ|MODE\.SNGL|PERCENTILE\.INC|QUARTILE\.INC|COVARIANCE\.P|FORECAST\.LINEAR|PERCENTRANK\.INC|PERCENTRANK\.EXC|PERCENTILE\.EXC|QUARTILE\.EXC|IMSINH|IMCOSH|IMTAN|IMCOT|IMSEC|IMCSC|IMSECH|IMCSCH|WORKDAY\.INTL|NETWORKDAYS\.INTL)\(/gi;
export function excelToOdf(f: string): string {
  f = mapOutsideStrings(xlLet(f), (p) => p.replace(/_xlfn\.(?=(?:RRI|PDURATION|PHI|GAUSS)\()/gi,'').replace(/_xlfn\.(?:_xlws\.)?/g, 'COM.MICROSOFT.').replace(ODF_MS_FN, (match, n: string, at: number, text: string) =>
    at && /[.\w]/.test(text[at-1]) ? match : `COM.MICROSOFT.${n.toUpperCase()}(`));
  const mapped = mapRefs(f, (sheet, c1, r1, c2, r2) => {
    const sp = sheet ? (/[^\p{L}\p{N}_]/u.test(sheet) ? `$'${sheet.replace(/'/g,"''")}'` : `$${sheet}`) : '';
    return `[${sp}.${c1}${r1}${c2 ? `:.${c2}${r2}` : ''}]`;
  });
  let arrayDepth=0;
  return 'of:=' + mapOutsideStrings(mapped, (p) => p.replace(/'(?:[^']|'')*'|[{},;]/g,m=>{
    if(m==='{')arrayDepth++;else if(m==='}')arrayDepth=Math.max(0,arrayDepth-1);
    return m===','?';':m===';'&&arrayDepth?'|':m;
  }));
}

// ---------- pomocnicze ----------
const A = (el: Element, ns: string, n: string) => el.getAttributeNS(ns, n);
function kids(el: Element): Element[] {
  const out: Element[] = [];
  for (let c = el.firstElementChild; c; c = c.nextElementSibling) out.push(c);
  return out;
}
const cmToPx = (v: string | null): number | null => {
  const m = /^(\d+(?:\.\d*)?|\.\d+)(cm|mm|in|pt|px|pc)$/.exec(v?.trim() ?? '');
  if (!m) return null;
  const n = parseFloat(m[1]);
  if (m[2] === 'pc' || m[2] === 'px') return Math.round(n * (m[2] === 'pc' ? 16 : 1));
  return Math.round(m[2] === 'cm' ? (n * 96) / 2.54 : m[2] === 'mm' ? (n * 96) / 25.4 : m[2] === 'in' ? n * 96 : (n * 96) / 72);
};

function addressList(value: string) {
  const ranges: string[] = [];
  let quoted = false, token = '';
  for (const ch of value) {
    if (ch === "'") quoted = !quoted;
    if (!quoted && /\s/.test(ch)) {
      if (token) ranges.push(token);
      token = '';
    } else token += ch;
  }
  if (token) ranges.push(token);
  return ranges;
}

function framePx(el: Element, name: string) {
  const value = A(el, NS.svg, name)?.trim() ?? '';
  const negative = value.startsWith('-') && (name === 'x' || name === 'y');
  const px = cmToPx(negative ? value.slice(1) : value);
  return px && Number.isFinite(px) ? (negative ? -px : px) : 0;
}

const quoteFormatText=(text:string)=>text.split('"').map(part=>part?'"'+part+'"':'').join('\\\"');
function dataStyleToFmt(el: Element): string {
  if(el.localName==='text-style') {
    const content=kids(el).filter(c=>c.namespaceURI===NS.number);
    if(content.filter(c=>c.localName==='text-content').length!==1||content.some(c=>!['text','text-content'].includes(c.localName)))return 'General';
    return content.map(c=>c.localName==='text-content'?'@':quoteFormatText(c.textContent??'')).join('');
  }
  const parts: string[] = [];
  const intAttr=(e:Element,name:string,fallback:number,min:number,max:number)=>{
    const raw=A(e,NS.number,name);
    if(raw===null || raw===undefined || raw.trim()==='')return fallback;
    const n=Number(raw);
    return Number.isSafeInteger(n) ? Math.min(max,Math.max(min,n)) : fallback;
  };
  let elapsedUnit = el.localName === 'time-style' && ['false','0'].includes(A(el, NS.number, 'truncate-on-overflow') ?? '');
  const duration = (token: string) => {
    const result = elapsedUnit ? '[' + token + ']' : token;
    elapsedUnit = false;
    return result;
  };
  const lit = (t: string) => t.split('"').map(part => part ? '"' + part + '"' : '').join('\\\"');
  const percentStyle = el.localName === 'percentage-style';
  let percentSeen = false;
  const textFmt = (t: string) => {
    const pos = percentStyle && !percentSeen ? t.indexOf('%') : -1;
    if (pos < 0) return lit(t);
    percentSeen = true;
    return lit(t.slice(0, pos)) + '%' + lit(t.slice(pos + 1));
  };
  for (const c of kids(el)) {
    if (c.namespaceURI !== NS.number) continue;
    const long = A(c, NS.number, 'style') === 'long';
    switch (c.localName) {
      case 'number': {
        const dec=intAttr(c,'decimal-places',0,0,100);
        const minDec=intAttr(c,'min-decimal-places',A(c,NS.number,'decimal-replacement')===''?0:dec,0,dec);
        const minInt=intAttr(c,'min-integer-digits',1,0,100);
        const grp=['true','1'].includes(A(c,NS.number,'grouping') ?? '');
        const integer=grp ? (minInt===0 ? '#,###' : minInt<=3 ? '#,'+'#'.repeat(3-minInt)+'0'.repeat(minInt) : '#,'+'0'.repeat(minInt)) : ('0'.repeat(minInt)||'#');
        const factor=Number(A(c,NS.number,'display-factor') ?? '1');
        const scale=Number.isFinite(factor)&&factor>=1?Math.round(Math.log10(factor)/3):-1;
        // Only factors representable by native Excel scaling commas.
        if(scale<0||scale>102||factor!==Number('1e'+(scale*3)))return 'General';
        parts.push(integer+(dec?'.'+'0'.repeat(minDec)+'#'.repeat(dec-minDec):'')+','.repeat(scale));
        break;
      }
      case 'fraction': {
        const integer=A(c,NS.number,'min-integer-digits');
        const fixed=A(c,NS.number,'denominator-value');
        const minDen=A(c,NS.number,'min-denominator-digits');
        const maxDen=A(c,NS.number,'max-denominator-value');
        // Keep only the fraction patterns the editor can display faithfully.
        // Missing min-integer-digits means an improper fraction in ODF;
        // zero means a mixed fraction with an optional integer portion.
        if(integer!==null&&!/^[01]$/.test(integer)||['true','1'].includes(A(c,NS.number,'grouping')??''))return 'General';
        const minDigits=minDen===null?1:Number(minDen);
        const max=fixed===null?(maxDen===null?10**minDigits-1:Number(maxDen)):Number(fixed);
        const numer=intAttr(c,'min-numerator-digits',1,1,3);
        if(!Number.isSafeInteger(max)||max<1||max>999||!Number.isSafeInteger(minDigits)||minDigits<1||minDigits>3)return 'General';
        const digits=String(max).length;
        if(fixed===null&&max!==10**digits-1)return 'General';
        const prefix=integer===null?'':integer==='1'?'0 ':'# ';
        const denominator=fixed===null?'?'.repeat(digits):String(max);
        parts.push(prefix+'?'.repeat(fixed===null?Math.max(numer,digits):numer)+'/'+denominator);
        break;
      }
      case 'scientific-number': {
        const dec=intAttr(c,'decimal-places',0,0,15);
        const minDec=intAttr(c,'min-decimal-places',dec,0,dec);
        const exp=intAttr(c,'min-exponent-digits',1,1,8);
        const minInt=intAttr(c,'min-integer-digits',1,0,100);
        const interval=intAttr(c,'exponent-interval',1,1,100);
        if(minInt!==1 || interval>3 || minDec!==dec) return 'General';
        const sign=['false','0'].includes(A(c,NS.number,'forced-exponent-sign') ?? '')?'-':'+';
        parts.push('#'.repeat(interval-1)+'0'+(dec?'.'+'0'.repeat(dec):'')+'E'+sign+'0'.repeat(exp));
        break;
      }
      case 'text': parts.push(textFmt(c.textContent ?? '')); break;
      case 'currency-symbol': parts.push(lit(c.textContent ?? '')); break;
      case 'day': parts.push(long ? 'dd' : 'd'); break;
      case 'day-of-week': parts.push(long ? 'dddd' : 'ddd'); break;
      case 'month': parts.push(A(c, NS.number, 'textual') === 'true' ? (long ? 'mmmm' : 'mmm') : (long ? 'mm' : 'm')); break;
      case 'year': parts.push(long ? 'yyyy' : 'yy'); break;
      case 'hours': {
        const hour = long ? 'hh' : 'h';
        parts.push(duration(hour));
        break;
      }
      case 'minutes': parts.push(duration(long ? 'mm' : 'm')); break;
      case 'seconds': {
        const dec = Math.min(3, Math.max(0, Number(A(c, NS.number, 'decimal-places')) || 0));
        parts.push(duration(long ? 'ss' : 's') + (dec ? '.' + '0'.repeat(dec) : ''));
        break;
      }
      case 'am-pm': parts.push('AM/PM'); break;
      default: break;
    }
  }
  return parts.join('') + (percentStyle && !percentSeen ? '%' : '');
}

function odsDateMillis(input: string): number {
  const match = /^((?:\d{4}|[+-]\d{6})-\d\d-\d\d)(T\d\d:\d\d(?::\d\d(?:\.\d+)?)?)?(Z|[+-]\d\d:\d\d)?$/i.exec(input);
  if (!match) return NaN;
  const [, date, time, zone] = match;
  // Validate the calendar day before timezone conversion. Date.parse rolls Feb 30 into March.
  const day = new Date(date + 'T00:00:00Z');
  if (!Number.isFinite(day.getTime()) || !day.toISOString().startsWith(date + 'T')) return NaN;
  return Date.parse(date + (time || 'T00:00:00') + (zone || 'Z'));
}

// Both import and export use the same bounds; do not expand untrusted merged areas.
function checkedOdsMergeArea(r1:number,c1:number,r2:number,c2:number):number {
  if (![r1,c1,r2,c2].every(Number.isSafeInteger) || r1<0 || c1<0 ||
      r2<r1 || c2<c1 || r2>=1048576 || c2>=16384)
    throw new Error('Niepoprawny zakres scalonych komórek ODS.');
  return (r2-r1+1)*(c2-c1+1);
}
function parseOdsXml(xml:string):Document {
  const d=new DOMParser().parseFromString(xml,'application/xml');
  if (d.documentElement.localName==='parsererror' ||
      d.getElementsByTagNameNS('http://www.mozilla.org/newlayout/xml/parsererror.xml','parsererror').length)
    throw new Error('Niepoprawny XML w pliku ODS.');
  return d;
}
export async function importOds(data: ArrayBuffer | Uint8Array): Promise<Workbook> {
  const zip = await PakerZip.loadAsync(data);
  const xml = await zip.file('content.xml')?.async('string');
  if (!xml) throw new Error('To nie jest poprawny plik ODS (brak content.xml).');
  const doc = parseOdsXml(xml);
  const root = doc.documentElement;
  const bodies = kids(root).filter(e=>e.namespaceURI===NS.office && e.localName==='body');
  const spreadsheets = bodies.length === 1 ? kids(bodies[0]).filter(e=>e.namespaceURI===NS.office && e.localName==='spreadsheet') : [];
  if (root.namespaceURI !== NS.office || root.localName !== 'document-content' || spreadsheets.length !== 1)
    throw new Error('To nie jest arkusz ODS (brak lub powielony office:spreadsheet).');
  const spreadsheet = spreadsheets[0];

  const stylesStr = await zip.file('styles.xml')?.async('string');
  const stylesDoc = stylesStr !== undefined ? parseOdsXml(stylesStr) : null;
  const docs = stylesDoc ? [stylesDoc, doc] : [doc]; // LibreOffice trzyma style danych w styles.xml
  const dataFmts = new Map<string, string>(),dataNodes=new Map<string,Element>();
  for (const d of docs) {
    for (const tag of ['number-style', 'percentage-style', 'currency-style', 'date-style', 'time-style', 'text-style']) {
      for (const e of Array.from(d.getElementsByTagNameNS(NS.number, tag))) {
        const n = A(e, NS.style, 'name');
        if (n){dataFmts.set(n,dataStyleToFmt(e));dataNodes.set(n,e);}
      }
    }
  }
  const rawDataFmts=new Map(dataFmts);
  const numberTags=['number-style','percentage-style','currency-style'];
  for(const [name,node] of dataNodes){
    const base=rawDataFmts.get(name);
    if(base===undefined||!numberTags.includes(node.localName)||!(parseFmt(base).kind==='num'||textFormatParts(base,false)))continue;
    const maps=kids(node).filter(c=>c.namespaceURI===NS.style&&c.localName==='map');
    if(!maps.length||maps.length>2)continue;
    let negative:string|undefined,zero:string|undefined,valid=true,traditional=parseFmt(base).kind==='num';
    const conditioned:string[]=[];
    for(const map of maps){
      const condition=A(map,NS.style,'condition')?.replace(/\s/g,'')??'';
      const target=A(map,NS.style,'apply-style-name')??'',targetNode=dataNodes.get(target),fmt=rawDataFmts.get(target);
      if(!targetNode||fmt===undefined||!numberTags.includes(targetNode.localName)||
         kids(targetNode).some(c=>c.namespaceURI===NS.style&&c.localName==='map')||
         !(parseFmt(fmt).kind==='num'||textFormatParts(fmt,false))){valid=false;break;}
      const m=/^value\(\)(<=|>=|!=|<>|<|>|=)([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?)$/i.exec(condition);
      if(!m||!Number.isFinite(Number(m[2]))){valid=false;break;}
      conditioned.push('['+(m[1]==='!='?'<>':m[1])+m[2]+']'+fmt);
      if(condition==='value()<0'&&negative===undefined)negative=fmt;
      else if(condition==='value()=0'&&zero===undefined)zero=fmt;
      else traditional=false;
    }
    if(!valid)continue;
    // Preserve the established sign/zero convention for ordinary formats;
    // all other simple comparisons retain their ODF map order and fallback.
    dataFmts.set(name,traditional?[base,negative??'-'+base,...(zero===undefined?[]:[zero])].join(';')
      :[...conditioned,base].join(';'));

  }
  const cellStyles = new Map<string, Style>();
  const colWidth = new Map<string, number>();
  const rowHeight = new Map<string, number>();
  const tableHidden = new Map<string, boolean>();
  const tableColors = new Map<string,string>(), tablePages = new Map<string,string>();
  const breaks = new Set<string>(); // style wierszy i kolumn zaczynających nową stronę
  // Styles can refer to parents defined later or in styles.xml. Resolve independently
  // for each family, cutting cycles without recursively traversing the call stack.
  const definitions = new Map<string, Element>();
  for (const d of docs) for (const st of Array.from(d.getElementsByTagNameNS(NS.style, 'style'))) {
    const family = A(st, NS.style, 'family');
    if (family && ['table-cell', 'table-column', 'table-row', 'table'].includes(family))
      definitions.set(family + ':' + A(st, NS.style, 'name'), st);
  }
  const ordered: Element[] = [];
  const visited = new Set<Element>();
  for (const def of definitions.values()) {
    const chain: Element[] = [];
    let item: Element | undefined = def;
    while (item && !visited.has(item)) {
      visited.add(item);
      chain.push(item);
      const parentName: string | null = A(item, NS.style, 'parent-style-name');
      item = parentName ? definitions.get(A(item, NS.style, 'family') + ':' + parentName) : undefined;
    }
    while (chain.length) ordered.push(chain.pop()!);
  }
  for (const st of ordered) {
    const parent = A(st, NS.style, 'parent-style-name') ?? '';
    const name = A(st, NS.style, 'name');
    if (!name) continue;
    const fam = A(st, NS.style, 'family');
    if (fam === 'table-row' || fam === 'table-column') { const p = kids(st).find((k) => k.localName === fam + '-properties'), b = p && A(p, NS.fo, 'break-before'); if (b === 'page' || (!b && breaks.has(fam + parent))) breaks.add(fam + name); }
    if (fam === 'table') {
      const mp = A(st, NS.style, 'master-page-name') || tablePages.get(parent); if (mp) tablePages.set(name, mp);
      const p=kids(st).find(k=>k.namespaceURI===NS.style && k.localName==='table-properties');
      const display=p ? A(p,NS.table,'display') : null;
      tableHidden.set(name, display==='false'||display==='0' ? true : display==='true'||display==='1' ? false : tableHidden.get(parent) ?? false);
      const color = p ? A(p,NS.table,'tab-color') ?? A(p,'urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0','tab-color') : null;
      const resolved = color ?? tableColors.get(parent);
      if(validTabColor(resolved)) tableColors.set(name,resolved.toUpperCase());
    } else if (fam === 'table-row') {
      const p = kids(st).find((k) => k.namespaceURI === NS.style && k.localName === 'table-row-properties');
      const h = cmToPx(p ? A(p, NS.style, 'row-height') ?? A(p, NS.style, 'min-row-height') : null);
      const height = h ?? rowHeight.get(parent);
      if (height) rowHeight.set(name, height);
    } else if (fam === 'table-column') {
      const p = kids(st).find((k) => k.namespaceURI === NS.style && k.localName === 'table-column-properties');
      const w = cmToPx(p ? A(p, NS.style, 'column-width') : null);
      const width = w ?? colWidth.get(parent);
      if (width) colWidth.set(name, width);
    } else if (fam === 'table-cell') {
      const s: Style = { ...cellStyles.get(parent) };
      for (const p of kids(st)) {
        if (p.namespaceURI !== NS.style) continue;
        if (p.localName === 'text-properties') {
          const w = A(p, NS.fo, 'font-weight'); if (w) s.b = w === 'bold' || /^[6-9]00$/.test(w);
          const slant = A(p, NS.fo, 'font-style'); if (slant) s.i = slant === 'italic' || slant === 'oblique';
          const u = A(p, NS.style, 'text-underline-style'); if (u) s.u = u !== 'none';
          const c = A(p, NS.fo, 'color'); if (c && /^#[0-9a-f]{6}$/i.test(c)) s.color = c.toLowerCase();
          const fn = A(p, NS.style, 'font-name') ?? A(p, NS.fo, 'font-family'); if (fn) s.font = fn.replace(/^['"]|['"]$/g, '');
          const fs = /^([\d.]+)pt$/.exec(A(p, NS.fo, 'font-size') ?? ''); if (fs) s.size = parseFloat(fs[1]);
        } else if (p.localName === 'table-cell-properties') {
          const bg = A(p, NS.fo, 'background-color'); if (bg === 'transparent') delete s.bg; else if (bg && /^#[0-9a-f]{6}$/i.test(bg)) s.bg = bg.toLowerCase();
          const on = (n: string) => { const v = A(p, NS.fo, n); return !!v && v !== 'none' && !/^0(\.0+)?(pt|cm|mm|in)\b/.test(v); };
          const all = on('border');
          const reset = A(p, NS.fo, 'border') !== null;
          if (reset) { delete s.bw; delete s.bc; }
          let bd = '';
          for (const [ch, n] of [['t', 'border-top'], ['b', 'border-bottom'], ['l', 'border-left'], ['r', 'border-right']] as const) {
            const v = A(p, NS.fo, n); if (v !== null ? on(n) : reset ? all : s.bd?.includes(ch)) bd += ch;
          }
          if (bd) {
            s.bd = bd;
            for (const n of ['border', 'border-top', 'border-bottom', 'border-left', 'border-right']) {
              const v = on(n) ? A(p, NS.fo, n)! : '';
              const m = /([\d.]+)(pt|cm|mm|in)/.exec(v);
              if (m) {
                const pt = parseFloat(m[1]) * ({ pt: 1, cm: 28.35, mm: 2.835, in: 72 }[m[2] as 'pt']);
                if (pt >= 2.2) s.bw = 'thick'; else if (pt >= 1.2) s.bw ??= 'medium';
              }
              const col = /#[0-9a-f]{6}/i.exec(v)?.[0].toLowerCase(); if (col && col !== '#000000') s.bc = col;
            }
          }
          else { delete s.bd; delete s.bw; delete s.bc; }
          const va = A(p, NS.style, 'vertical-align'); if (va === 'middle' || va === 'top' || va === 'bottom') s.va = va;
          const wrap = A(p, NS.fo, 'wrap-option'); if (wrap) s.wrap = wrap === 'wrap';
        } else if (p.localName === 'paragraph-properties') {
          const al = A(p, NS.fo, 'text-align');
          if (al === 'center') s.align = 'center'; else if (al === 'end' || al === 'right') s.align = 'right'; else if (al === 'start' || al === 'left') s.align = 'left';
        }
      }
      const ds = A(st, NS.style, 'data-style-name');
      if (ds && dataFmts.get(ds)) s.fmt = dataFmts.get(ds);
      cellStyles.set(name, s);
    }
  }

  const textOf = (cell: Element): string => {
    const ps = Array.from(cell.children).filter((c) => c.namespaceURI === NS.text && c.localName === 'p');
    const flat = (n: Node): string => {
      let s = '';
      for (let x = n.firstChild; x; x = x.nextSibling) {
        if (x.nodeType === 3) s += x.nodeValue;
        else if (x.nodeType === 1) {
          const e = x as Element;
          if (e.namespaceURI !== NS.text) continue;
          if (e.localName === 's') {
            const count = Number(A(e,NS.text,'c') ?? 1);
            s += ' '.repeat(Number.isInteger(count) && count > 0 && count <= 65536 ? count : 1);
          }
          else if (e.localName === 'tab') s += '\t';
          else if (e.localName === 'line-break') s += '\n';
          else s += flat(e);
        }
      }
      return s;
    };
    return ps.map(flat).join('\n');
  };

  const dvCond = new Map<string, string>();
  for (const v of Array.from(doc.getElementsByTagNameNS(NS.table, 'content-validation'))) dvCond.set(A(v, NS.table, 'name') ?? '', A(v, NS.table, 'condition') ?? '');
  const wb: Workbook = { sheets: [] };
  // Only top-level spreadsheet tables are worksheets, not nested tables in cells or drawings.
  for (const t of kids(spreadsheet).filter(e=>e.namespaceURI===NS.table && e.localName==='table')) {
    const sh: Sheet = newSheet(A(t, NS.table, 'name') ?? `Arkusz${wb.sheets.length + 1}`);
    const tableStyle=A(t,NS.table,'style-name') ?? '';
    if (tableHidden.get(tableStyle)) sh.visibility='hidden';
    const color=tableColors.get(tableStyle);
    if(color) sh.tabColor=color;
    const masterPage = tablePages.get(tableStyle), pageOf = masterPage && readPage(docs, masterPage);
    if (pageOf) sh.page = pageOf;
    const areas = A(t,NS.table,'print-ranges');
    if (/^(false|0)$/.test(A(t,NS.table,'print') ?? '')) sh.printAreas = [];
    else if (areas?.trim()) sh.printAreas = readAreas(areas,sh.name);
    if (/^(true|1)$/.test(A(t, NS.table, 'protected') ?? '')) sh.protect = true;
    try {
      const CE0 = 'urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0';
      for (const g of Array.from(t.getElementsByTagNameNS(CE0, 'sparkline-group'))) {
        const type = g.getAttributeNS(CE0, 'type') === 'column' ? 'column' : 'line';
        const color = g.getAttributeNS(CE0, 'color-series') || '#2b6cb0';
        for (const sp of Array.from(g.getElementsByTagNameNS(CE0, 'sparkline'))) {
          const ref = (x: string) => /\$?([A-Z]+)\$?(\d+)$/.exec(x);
          const ca = ref(sp.getAttributeNS(CE0, 'cell-address') ?? '');
          const dr = (sp.getAttributeNS(CE0, 'data-range') ?? '').split(':').map(ref);
          if (!ca || !dr[0]) continue;
          const T = parseAddr(ca[1] + ca[2]), a = parseAddr(dr[0][1] + dr[0][2]), b2 = dr[1] ? parseAddr(dr[1][1] + dr[1][2]) : a;
          if (!T || !a || !b2) continue;
          (sh.spark ??= []).push({ r1: T.r, c1: T.c, r2: T.r, c2: T.c, type, color: color.toLowerCase(), src: { r1: Math.min(a.r, b2.r), c1: Math.min(a.c, b2.c), r2: Math.max(a.r, b2.r), c2: Math.max(a.c, b2.c) } });
        }
      }
    } catch { /* opcjonalne */ }
    wb.sheets.push(sh);
    const columnStyle: string[] = [];
    let remainingCells = 1000000;
    let remainingMergeCells=2097152;
    const repeat = (el:Element, axis:'rows'|'columns') => {
      const raw = A(el,NS.table,'number-'+axis+'-repeated');
      if (raw === null) return 1;
      const n = Number(raw);
      if (!/^\d+$/.test(raw) || !Number.isSafeInteger(n) || n < 1) {
        // Preserve the established recovery for malformed covered placeholders:
        // they represent no independent input and must consume exactly one cell,
        // never move the cursor backwards or hide following values.
        if (el.namespaceURI === NS.table && el.localName === 'covered-table-cell' && axis === 'columns') return 1;
        throw new Error('Niepoprawna liczba powtórzeń w arkuszu ODS.');
      }
      return n;
    };
    let col = 0;
    const walkCols = (parent: Element, collapsed = false) => {
      collapsed ||= /^(false|0)$/.test(A(parent, NS.table, 'display') ?? '');
      for (const c of kids(parent)) {
        if (c.namespaceURI !== NS.table) continue;
        if (c.localName === 'table-column') {
          const rep = Math.min(repeat(c,'columns'),16384-col);
          const w = colWidth.get(A(c, NS.table, 'style-name') ?? '');
          const vis = A(c, NS.table, 'visibility');
          if (col > 0 && breaks.has('table-column' + A(c, NS.table, 'style-name'))) for (let i = 0; i < Math.min(rep, 1024); i++) ((sh.page ??= {}).colBreaks ??= []).push(col + i);
          for (let i = 0; i < rep; i++) { columnStyle[col] = A(c,NS.table,'default-cell-style-name') ?? ''; if (w) sh.colW[col] = w; if (collapsed || vis === 'collapse' || vis === 'filter') (sh.hiddenCols ??= {})[col] = true; col++; }
        } else if (c.localName === 'table-column-group' || c.localName === 'table-header-columns' || c.localName === 'table-columns') { const from = col; walkCols(c, collapsed); if (c.localName === 'table-header-columns' && col > from) (sh.page ??= {}).titleCols = [from, col - 1]; }
      }
    };
    walkCols(t);

    const dvCells = new Map<string, [number, number][]>(), linkCells = new Map<string, [number, number][]>();
    let r = 0;
    const pendingImgs: { r: number; c: number; fr: Element }[] = [];
    const queueFrames = (parent: Element, r: number, c: number) => {
      for (const el of kids(parent)) {
        if (el.namespaceURI !== NS.draw) continue;
        if (el.localName === 'frame') pendingImgs.push({ r, c, fr: el });
        else if (el.localName === 'a' || el.localName === 'g') queueFrames(el, r, c);
      }
    };
    const walkRows = (parent: Element, collapsed = false) => {
      collapsed ||= /^(false|0)$/.test(A(parent, NS.table, 'display') ?? '');
      for (const row of kids(parent)) {
        if (row.namespaceURI !== NS.table) continue;
        if (row.localName === 'table-row-group' || row.localName === 'table-header-rows' || row.localName === 'table-rows') { const from = r; walkRows(row, collapsed); if (row.localName === 'table-header-rows' && r > from) (sh.page ??= {}).titleRows = [from, r - 1]; continue; }
        if (row.localName !== 'table-row') continue;
        const rowRep = repeat(row,'rows');
        if (rowRep > 1048576-r) throw new Error('Zbyt wiele wierszy w arkuszu ODS.');
        const rowStyle = A(row,NS.table,'default-cell-style-name');
        const rh = rowHeight.get(A(row, NS.table, 'style-name') ?? '');
        if (r > 0 && breaks.has('table-row' + A(row, NS.table, 'style-name'))) for (let k = 0; k < Math.min(rowRep, 1024); k++) ((sh.page ??= {}).rowBreaks ??= []).push(r + k);
        const visibility=A(row,NS.table,'visibility');
        if (collapsed || visibility==='collapse') { sh.hidden ??= {}; for (let k = 0; k < rowRep; k++) sh.hidden[r + k] = true; }
        if (visibility==='filter') { sh.filterHidden ??= {}; for (let k=0;k<rowRep;k++)sh.filterHidden[r+k]=true; }
        if (rh) { sh.rowH ??= {}; for (let k = 0; k < rowRep; k++) sh.rowH[r + k] = Math.round(rh); }
        const cells: { c: number; cell: Cell; rs: number; cs: number }[] = [];
        let c = 0;
        for (const ce of kids(row)) {
          if (ce.namespaceURI !== NS.table) continue;
          if (ce.localName === 'covered-table-cell') {
            const rep=repeat(ce,'columns');
            if (rep>16384-c) throw new Error('Zbyt wiele kolumn w arkuszu ODS.');
            const dvn=A(ce,NS.table,'content-validation-name');
            if(dvn && rowRep*rep>1) {
              const rule=dvFromOds(dvCond.get(dvn) ?? '');
              if(rule)(sh.dv ??= []).push({...rule,r1:r,c1:c,r2:r+rowRep-1,c2:c+rep-1});
            } else if(dvn) {
              const list=dvCells.get(dvn) ?? dvCells.set(dvn,[]).get(dvn)!;
              list.push([r,c]);
            }
            // Cached values are derived from the matrix anchor, not independent input.
            // Retain explicit cell formatting and annotations without making a spill collision.
            const styleName=A(ce,NS.table,'style-name')||rowStyle;
            const style=cellStyles.get(styleName ?? '');
            const ann=kids(ce).find(z=>z.namespaceURI===NS.office && z.localName==='annotation');
            const note=ann ? textOf(ann) : '';
            const columnDefault=!styleName&&rowRep===1&&rep===1?cellStyles.get(columnStyle[c]):undefined;
            if ((style && Object.keys(style).length) || note || (columnDefault&&Object.keys(columnDefault).length)) {
              remainingCells-=rowRep*rep;
              if (remainingCells<0) throw new Error('Zbyt duża liczba komórek w arkuszu ODS.');
              for(let i=0;i<rep;i++){
                const inherited=style??(!styleName?cellStyles.get(columnStyle[c+i]):undefined);
                cells.push({c:c+i,cell:{s:inherited ? {...inherited}:undefined,note:note||undefined},rs:1,cs:1});
              }
            }
            queueFrames(ce,r,c);
            c+=rep;
            continue;
          }
          if (ce.localName !== 'table-cell') continue;
          queueFrames(ce, r, c);
          const rep = repeat(ce,'columns');
          if (rep > 16384-c) throw new Error('Zbyt wiele kolumn w arkuszu ODS.');
          const dvn = A(ce, NS.table, 'content-validation-name');
          if (dvn && rowRep * rep > 1) {
            const rule = dvFromOds(dvCond.get(dvn) ?? '');
            if (rule) (sh.dv ??= []).push({ ...rule, r1:r, c1:c, r2:r+rowRep-1, c2:c+rep-1 });
          } else if (dvn) {
            const list = dvCells.get(dvn) ?? dvCells.set(dvn, []).get(dvn)!;
            list.push([r,c]);
          }
          const vt = A(ce, NS.office, 'value-type');
          const formula = A(ce, NS.table, 'formula');
          const styleName = A(ce, NS.table, 'style-name') || rowStyle;
          const style = cellStyles.get(styleName ?? '');
          const cell: Cell = {};
          if (style && Object.keys(style).length) cell.s = { ...style };
          const attr = vt === 'boolean' || vt === 'date' || vt === 'time' ? vt + '-value' : 'value';
          const raw = A(ce, NS.office, attr)?.trim() ?? '';
          if (vt === 'float' || vt === 'currency' || vt === 'percentage') {
            if (/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(raw) && Number.isFinite(Number(raw))) {
              cell.v = Number(raw);
              if (vt === 'percentage') cell.s = { ...cell.s, fmt: cell.s?.fmt ?? '0%' };
              if(vt==='currency'){
                const unit=A(ce,NS.office,'currency')??'';
                if(/^[A-Z]{3}$/.test(unit))cell.currency=unit;
              }
              if (vt === 'currency' && !cell.s?.fmt) {
                const unit=A(ce,NS.office,'currency')??'';
                if(/^[A-Z]{3}$/.test(unit))cell.s={...cell.s,fmt:'#,##0.00 "'+unit+'"'};
              }
            }
          } else if (vt === 'boolean') {
            if (/^(true|false|1|0)$/.test(raw)) cell.v = raw === 'true' || raw === '1';
          } else if (vt === 'time') {
            const match = /^(-)?P(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+(?:\.\d+)?)S)?)?$/.exec(raw);
            if (match && !raw.endsWith('T') && match.slice(2).some(Boolean)) {
              const [, sign, days, hours, minutes, seconds] = match;
              const total = Number(days || 0) * 86400 + Number(hours || 0) * 3600 + Number(minutes || 0) * 60 + Number(seconds || 0);
              if (Number.isFinite(total)) {
                cell.v = (sign ? -total : total) / 86400;
                cell.s = { ...cell.s, fmt: cell.s?.fmt ?? (sign || total >= 86400 ? '[hh]:mm:ss' : 'hh:mm:ss') };
              }
            }
          }
          else if (vt === 'date') {
            const ms = odsDateMillis(raw);
            if (!Number.isNaN(ms)) { cell.v = dateToSerial(new Date(ms)); cell.s = { ...cell.s, fmt: cell.s?.fmt ?? (/T/i.test(raw) ? 'dd.mm.yyyy hh:mm:ss' : 'dd.mm.yyyy') }; }
          } else if (vt === 'string') cell.v = A(ce, NS.office, 'string-value') ?? textOf(ce);
          if(!formula&&(vt==='error'||A(ce,'urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0','value-type')==='error')){
            const raw=textOf(ce)||A(ce,NS.office,'string-value')||'';
            const code=internalErrorCode(raw);
            cell.v=code??raw;if(code)cell.error=true;
          }
          if (cell.v === undefined && !formula) {
            const fallback = textOf(ce) || raw;
            if (fallback) cell.v = fallback;
          }
          if (formula) cell.f = odfToExcel(formula,sh.name);
          const lk = linkFrom(ce);
          if (lk) for (let j = 0; j < Math.min(rowRep, 1000); j++) for (let i = 0; i < Math.min(rep, 1000); i++) { const id = JSON.stringify(lk); (linkCells.get(id) ?? linkCells.set(id, []).get(id)!).push([r + j, c + i]); }
          const ann = kids(ce).find((z) => z.namespaceURI === NS.office && z.localName === 'annotation');
          if (ann) { const nt = textOf(ann); if (nt) cell.note = nt; }
          // A single explicitly serialized blank may still be a formatted
          // input cell via its column default. Do not materialize massive
          // repeated trailing empties just because the column is styled.
          if(!styleName && rowRep===1 && rep===1 && !cell.s){
            const inherited=cellStyles.get(columnStyle[c]);
            if(inherited&&Object.keys(inherited).length)cell.s={...inherited};
          }
          const has = cell.v !== undefined || cell.f !== undefined || cell.s || cell.note;
          const rawCs=A(ce,NS.table,'number-columns-spanned') ?? '1';
          const rawRs=A(ce,NS.table,'number-rows-spanned') ?? '1';
          const cs=Number(rawCs), rs=Number(rawRs);
          if (!/^\d+$/.test(rawCs)||!/^\d+$/.test(rawRs)||!Number.isSafeInteger(cs)||!Number.isSafeInteger(rs)||cs<1||rs<1)
            throw new Error('Niepoprawny zakres scalonych komórek ODS.');
          if (cs>1 || rs>1) {
            checkedOdsMergeArea(r,c+rep-1,r+(rs===1?rowRep-1:0)+rs-1,c+rep+cs-2);
            remainingMergeCells-=rs*cs*rep*(rs===1?rowRep:1);
            if(remainingMergeCells<0) throw new Error('Zbyt duży zakres scalonych komórek ODS.');
          }
          if (has || cs > 1 || rs > 1) {
            remainingCells -= rowRep * rep;
            if (remainingCells < 0) throw new Error('Zbyt duża liczba komórek w arkuszu ODS.');
            for (let i = 0; i < rep; i++) {
              const inherited = !styleName && cellStyles.get(columnStyle[c+i]);
              const s = inherited ? {...cell.s,...inherited} : cell.s;
              cells.push({ c:c+i, cell:{...cell,s}, rs, cs });
            }
          }
          c += rep;
        }
        const reps = cells.length ? rowRep : 1;
        for (let k = 0; k < reps; k++) {
          for (const x of cells) {
            sh.cells[key(r + k, x.c)] = { ...x.cell, s:x.cell.s ? {...x.cell.s} : undefined };
            if ((x.cs > 1 || x.rs > 1) && (x.rs === 1 || k === 0)) sh.merges.push({ r1: r+k, c1: x.c, r2: r+k + x.rs - 1, c2: x.c + x.cs - 1 });
          }
        }
        r += rowRep;
      }
    };
    walkRows(t);
    for (const [id, at] of linkCells) for (const g of cellsToRects(at)) (sh.links ??= []).push({ ...g, ...JSON.parse(id) });
    for (const [nm, cells2] of dvCells) {
      const d = dvFromOds(dvCond.get(nm) ?? ''); if (!d) continue;
      for (const rc of cellsToRects(cells2)) (sh.dv ??= []).push({ ...rc, ...d });
    }
    for (const cfs of Array.from(t.getElementsByTagNameNS('urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0', 'conditional-format'))) {
      const CE = 'urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0';
      for (const rg of addressList(cfs.getAttributeNS(CE, 'target-range-address') ?? '')) {
        const g = parseOdsRange(rg); if (!g) continue;
        const entries = Array.from(cfs.getElementsByTagNameNS(CE, 'color-scale-entry')).map((e) => e.getAttributeNS(CE, 'color') ?? '').filter((c) => /^#[0-9a-f]{6}$/i.test(c)).map((c) => c.toLowerCase());
        if (entries.length === 2 || entries.length === 3) (sh.scales ??= []).push({ ...g, colors: entries });
        for (const cd of Array.from(cfs.getElementsByTagNameNS(CE, 'condition'))) {
          const rule = condFromOds(cd.getAttributeNS(CE, 'value') ?? ''); if (!rule) continue;
          const st = cellStyles.get(cd.getAttributeNS(CE, 'apply-style-name') ?? '') ?? {};
          (sh.cf ??= []).push({ ...g, ...rule, color: st.color, bg: st.bg, b: st.b } as CondRule);
        }
      }
    }
    // obrazy: w komórce (przesunięcie względem komórki) lub w table:shapes (położenie bezwzględne)
    const shapes = kids(t).find((k) => k.localName === 'shapes');
    if (shapes) queueFrames(shapes, -1, -1);
    for (const p of pendingImgs) {
      const obj = kids(p.fr).find((k) => k.localName === 'object');
      if (obj) chartAttempt: {
        try {
          const href = (A(obj, NS.xlink, 'href') ?? '').replace(/^\.\//, '').replace(/\/$/, '');
          const cx = await zip.file(`${href}/content.xml`)?.async('string'); if (!cx) break chartAttempt;
          const cd = new DOMParser().parseFromString(cx, 'application/xml'); const CH = 'urn:oasis:names:tc:opendocument:xmlns:chart:1.0';
          const chart = cd.getElementsByTagNameNS(CH, 'chart')[0]; const plot = cd.getElementsByTagNameNS(CH, 'plot-area')[0]; if (!chart || !plot) break chartAttempt;
          const cls = chart.getAttributeNS(CH, 'class') ?? '';
          const vert = Array.from(cd.getElementsByTagNameNS(NS.style, 'chart-properties')).some((e) => e.getAttributeNS(CH, 'vertical') === 'true');
          const serEls = Array.from(cd.getElementsByTagNameNS(CH, 'series')), kindOf = (e: Element): SeriesLook['kind'] => { const k = e.getAttributeNS(CH, 'class') || cls; return /line/.test(k) ? 'line' : /area/.test(k) ? 'area' : 'column'; };
          const auxAxis = Array.from(cd.getElementsByTagNameNS(CH, 'axis')).filter((e) => e.getAttributeNS(CH, 'dimension') === 'y')[1]?.getAttributeNS(CH, 'name') || 'secondary-y';
          const secOf = (e: Element) => e.getAttributeNS(CH, 'attached-axis') === auxAxis;
          const combo = !vert && /bar|line|area/.test(cls) && serEls.length > 1 && (new Set(serEls.map(kindOf)).size > 1 || serEls.some(secOf));
          const type: ChartType = combo ? 'combo' : /circle|ring/.test(cls) ? 'pie' : /area/.test(cls) ? 'area' : /scatter/.test(cls) ? 'scatter' : /line/.test(cls) ? 'line' : vert ? 'bar' : 'column';
          const addrs = [plot.getAttributeNS(NS.table, 'cell-range-address'), ...Array.from(cd.getElementsByTagNameNS(CH, 'series')).map((s) => s.getAttributeNS(CH, 'values-cell-range-address'))].filter(Boolean) as string[];
          let r1 = 1e9, c1 = 1e9, r2 = -1, c2 = -1;
          for (const a of addrs) for (const part of addressList(a)) { const g = parseOdsRange(part); if (g) { r1 = Math.min(r1, g.r1); c1 = Math.min(c1, g.c1); r2 = Math.max(r2, g.r2); c2 = Math.max(c2, g.c2); } }
          if (r2 < 0) break chartAttempt;
          if (!plot.getAttributeNS(NS.table, 'cell-range-address')) { // zakres z serii: dołącz kolumnę kategorii i nagłówek
            const cat = cd.getElementsByTagNameNS(CH, 'categories')[0]?.getAttributeNS(NS.table, 'cell-range-address'); const g = cat ? parseOdsRange(cat) : null;
            if (g) { c1 = Math.min(c1, g.c1); r1 = Math.min(r1, g.r1 - 1); }
          }
          const title = Array.from(chart.children).find((k) => k.localName === 'title')?.textContent?.trim() ?? '';
          const px2 = (n: string) => framePx(p.fr, n);
          let x = px2('x') + 48, y = px2('y') + 24;
          if (p.r >= 0) {
            x += columnAxis(sh).offset(p.c);
            y += rowAxis(sh).offset(p.r);
          }
          const look: Record<number, SeriesLook> = {};
          if (combo) for (const e of serEls) { const g = parseOdsRange(addressList(e.getAttributeNS(CH, 'values-cell-range-address') ?? '')[0] ?? ''); if (g) look[g.c1 - c1] = { kind: kindOf(e), ...(secOf(e) ? { sec: true } : {}) }; }
          (sh.charts ??= []).push({ ...(combo ? { look } : {}), id: 'ch' + Math.random().toString(36).slice(2, 8), type, title, r1: Math.max(0, r1), c1, r2, c2, x, y, w: Math.max(200, px2('width')), h: Math.max(140, px2('height')) });
          continue;
        } catch { /* Try the preview when a chart is unreadable. */ }
      }
      let src: string | null = null;
      for (const img of kids(p.fr)) {
        if (img.localName !== 'image') continue;
        const href = A(img, NS.xlink, 'href');
        if (href) src = await packageImage(zip, href);
        if (src) break;
      }
      if (!src) continue;
      const px = (n: string) => framePx(p.fr, n);
      let { r: ar, c: ac } = p;
      let dx = px('x'), dy = px('y');
      if (ar < 0) {
        const row = rowAxis(sh).locate(dy), col = columnAxis(sh).locate(dx);
        ar = row.index; dy = row.delta;
        ac = col.index; dx = col.delta;
      }
      let w = px('width'), h = px('height');
      if (!w || !h) {
        const image = dataUriToBytes(src);
        const size = image && imageSize(image.bytes);
        if (!size || size.w <= 0 || size.h <= 0) continue;
        w ||= h ? Math.max(1, Math.round(h * size.w / size.h)) : size.w;
        h ||= Math.max(1, Math.round(w * size.h / size.w));
      }
      (sh.images ??= []).push({ src, r: ar, c: ac, dx, dy, w, h });
    }
  }
  try {
    const setXml = await zip.file('settings.xml')?.async('string');
    if (setXml) {
      const sd = new DOMParser().parseFromString(setXml, 'application/xml'); const CF = 'urn:oasis:names:tc:opendocument:xmlns:config:1.0';
      for (const e of Array.from(sd.getElementsByTagNameNS(CF, 'config-item-map-entry'))) {
        const nm = e.getAttributeNS(CF, 'name'); const sh = wb.sheets.find((s) => s.name === nm); if (!sh) continue;
        const setting = (n:string) => Array.from(e.children).find(k=>k.namespaceURI===CF&&k.localName==='config-item'&&k.getAttributeNS(CF,'name')===n)?.textContent?.trim()??'';
        const get = (n:string) => {const raw=setting(n);return /^\d+$/.test(raw)&&Number.isSafeInteger(Number(raw))?Number(raw):0;};
        if(e.parentElement?.namespaceURI===CF&&e.parentElement.localName==='config-item-map-named'&&e.parentElement.getAttributeNS(CF,'name')==='Tables'&&/^(false|0)$/.test(setting('ShowGrid'))) sh.showGridLines=false;
        if (get('HorizontalSplitMode') === 2 || get('VerticalSplitMode') === 2) {
          const cols0 = get('HorizontalSplitMode') === 2 ? get('HorizontalSplitPosition') : 0, rows0 = get('VerticalSplitMode') === 2 ? get('VerticalSplitPosition') : 0;
          const cols=cols0<MAX_COLS ? cols0 : 0, rows=rows0<MAX_ROWS ? rows0 : 0;
          if (cols || rows) sh.freeze = { rows, cols };
        }
      }
    }
  } catch { /* brak ustawień widoku */ }
  // Only workbook-wide names fit this model. Never promote sheet-scoped
  // names, since their same spelling may refer to different local cells.
  const globalNames = kids(spreadsheet).filter(e=>e.namespaceURI===NS.table && e.localName==='named-expressions').flatMap(kids);
  for (const nr of globalNames.filter(e=>e.namespaceURI===NS.table && e.localName==='named-expression')) {
    const name=A(nr,NS.table,'name');
    if (name && /^(?:of:)?=?#REF!$/i.test(A(nr,NS.table,'expression') ?? '')) (wb.names ??= []).push({name,ref:'#REF!'});
  }
  for (const nr of globalNames.filter(e=>e.namespaceURI===NS.table && e.localName==='named-range')) {
    const nm = A(nr, NS.table, 'name'); const ra = A(nr, NS.table, 'cell-range-address');
    if (!nm || !ra) continue;
    // Colons and apostrophes inside a quoted sheet name are not range separators.
    const re = /^(?:\$?('(?:[^']|'')*'|[^'!.,;:\s\[\]]+)?\.)?(\$?[A-Za-z]{1,3}\$?\d+)(?:\s*:\s*(?:\$?('(?:[^']|'')*'|[^'!.,;:\s\[\]]+)?\.)?(\$?[A-Za-z]{1,3}\$?\d+))?$/;
    const unquote=(v?:string)=>v?.replace(/^'|'$/g,'').replace(/''/g,"'");
    const m=re.exec(ra.trim());
    const base=re.exec(A(nr,NS.table,'base-cell-address')?.trim() ?? '');
    const sn=unquote(m?.[1]) ?? unquote(base?.[1]) ?? wb.sheets[0]?.name;
    const sheet=wb.sheets.find(sh=>sh.name===sn);
    const first=m && parseAddr(m[2]), last=m?.[4] ? parseAddr(m[4]) : null;
    const other=unquote(m?.[3]);
    const valid=!!(m && sheet && first && (!m[4]||last) && (!other||other===sn));
    const ref=valid && sheet && first ? "'"+sheet.name.replace(/'/g,"''")+"'!"+addr(first.r,first.c)+(last?':'+addr(last.r,last.c):'') : '#REF!';
    (wb.names ??= []).push({name:nm,ref});
  }
  if (!wb.sheets.length) wb.sheets.push(newSheet('Arkusz1'));
  return wb;
}

// ======================= eksport =======================
function timeOnly(code: string) {
  const tokens = code.replace(/"[^"]*"|\\./g, '');
  return (/[hs]/i.test(tokens) || /\[mm?\]/i.test(tokens)) && !/[dy]/i.test(tokens);
}

function durationXml(v: number) {
  const ms = Math.round(Math.abs(v) * 86400000);
  return (v < 0 ? '-' : '') + 'PT' + Math.floor(ms / 3600000) + 'H' + Math.floor(ms / 60000) % 60 + 'M' + (ms % 60000) / 1000 + 'S';
}

function dateFmtToOdf(code: string): string {
  const out: string[] = [];
  const re = /"[^"]*"|\\.|\[(?:hh?|mm?|ss?)\](?:[.,]0{1,3})?|yyyy|yy|m{1,4}|d{1,4}|am\/pm|a\/p|hh?|ss?(?:[.,]0{1,3})?|[\s\S]/gi;
  const tokens=code.match(re)??[];
  const significant=tokens.map((tok,index)=>({tok,index})).filter(({tok})=>/^(?:\[(?:hh?|mm?|ss?)\](?:[.,]0{1,3})?|yyyy|yy|m{1,4}|d{1,4}|am\/pm|a\/p|hh?|ss?(?:[.,]0{1,3})?)$/i.test(tok));
  const minutes=new Set<number>();
  significant.forEach(({tok,index},i)=>{
    if(/^mm?$/i.test(tok)&&(/^(?:hh?|\[hh?\])$/i.test(significant[i-1]?.tok??'')||/^(?:ss?|\[ss?\])(?:[.,]0{1,3})?$/i.test(significant[i+1]?.tok??'')))minutes.add(index);
  });
  for (const [index,tok] of tokens.entries()) {
    const t = tok.toLowerCase();
    if(tok.startsWith('\\')){out.push('<number:text>'+esc(tok.slice(1))+'</number:text>');continue;}
    if (t === 'yyyy') out.push('<number:year number:style="long"/>');
    else if (t === 'yy') out.push('<number:year/>');
    else if (t === 'dddd' || t === 'ddd') out.push('<number:day-of-week number:style="' + (t === 'dddd' ? 'long' : 'short') + '"/>');
    else if (t === 'mmmm' || t === 'mmm') out.push('<number:month number:textual="true" number:style="' + (t === 'mmmm' ? 'long' : 'short') + '"/>');
    else if (t === 'dd') out.push('<number:day number:style="long"/>');
    else if (t === 'd') out.push('<number:day/>');
    // ODF has a native AM/PM element, but no one-letter A/P variant.
    // Normalize the abbreviation rather than losing 12-hour clock behavior.
    else if (t === 'am/pm' || t === 'a/p') out.push('<number:am-pm/>');
    else if (/^\[?hh?\]?$/.test(t)) out.push(t.includes('hh') ? '<number:hours number:style="long"/>' : '<number:hours/>');
    else if (/^\[mm?\]$/.test(t)) out.push(t === '[mm]' ? '<number:minutes number:style="long"/>' : '<number:minutes/>');
    else if (/^(?:ss?|\[ss?\])(?:[.,]0{1,3})?$/.test(t)) {
      const digits = t.split(/[.,]/)[1]?.length;
      out.push('<number:seconds' + (/^(\[)?ss/.test(t) ? ' number:style="long"' : '') + (digits ? ' number:decimal-places="' + digits + '"' : '') + '/>');
    }
    else if (t === 'mm' || t === 'm') {
      out.push(minutes.has(index) ? (t === 'mm' ? '<number:minutes number:style="long"/>' : '<number:minutes/>') : `<number:month${t === 'mm' ? ' number:style="long"' : ''}/>`);
    } else out.push(`<number:text>${esc(tok.replace(/^"|"$/g, ''))}</number:text>`);
  }
  return out.join('');
}

export async function exportOds(wb: Workbook): Promise<Uint8Array> {
  const ev = new Evaluator(wb);
  const cellStyleXml: string[] = [], dataStyleXml: string[] = [], colStyleXml: string[] = [];
  const styleIds = new Map<string, string>();
  const dataIds = new Map<string, string>();
  const colIds = new Map<number, string>();

  const dataStyle = (fmt: string): string => {
    let id = dataIds.get(fmt);
    if (id) return id;
    id = `N${dataIds.size + 1}`;
    dataIds.set(fmt, id);
    let maps='';
    const sections=fmtSections(fmt);
    const comparisons=sections.map(part=>/^\[(<=|>=|<>|<|>|=)([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?)\]/i.exec(part));
    const supported=(part:string)=>parseFmt(part).kind==='num'||!!textFormatParts(part,false);
    if(sections.length<=3&&comparisons[0]&&comparisons.slice(2).every(m=>!m)&&
       !(sections.length>2&&!comparisons[1])&&sections.every((part,i)=>{
         const m=comparisons[i],body=m?part.slice(m[0].length):part;
         return (!m||Number.isFinite(Number(m[2])))&&supported(body);
       })){
      const conditionalCount=comparisons[1]?2:1;
      for(let i=0;i<conditionalCount;i++){
        const m=comparisons[i]!,op=m[1]==='<>'?'!=':m[1];
        maps+=`<style:map style:condition="${esc('value()'+op+m[2])}" style:apply-style-name="${dataStyle(sections[i].slice(m[0].length))}"/>`;
      }
      fmt=sections[conditionalCount]??'"########"';
    }else if(sections.length>=2&&sections.length<=3&&parseFmt(sections[0]).kind==='num'&&
       sections.every(part=>!/[\[\]]/.test(part.replace(/"[^"]*"|\\./g,''))&&
         (parseFmt(part).kind==='num'||!!textFormatParts(part,false)))){
      const [positive,negative,zero]=sections;
      maps=`<style:map style:condition="value()&lt;0" style:apply-style-name="${dataStyle(negative)}"/>`;
      if(zero!==undefined)maps+=`<style:map style:condition="value()=0" style:apply-style-name="${dataStyle(zero)}"/>`;
      fmt=positive;
    }
    const f = parseFmt(fmt);
    const fraction=fractionFormat(fmt);
    const sci=/^(#{0,2})0(?:\.(0{1,15}))?E([+-])(0{1,8})$/i.exec(fmt);
    const textParts=textFormatParts(fmt);
    const fixedText=!textParts&&f.kind==='general'?textFormatParts(fmt,false):undefined;
    if(textParts) {
      dataStyleXml.push(`<number:text-style style:name="${id}">${textParts.map(p=>'placeholder' in p?'<number:text-content/>':`<number:text>${esc(p.text)}</number:text>`).join('')}</number:text-style>`);
    }else if(fixedText){
      dataStyleXml.push(`<number:number-style style:name="${id}"><number:text>${esc(fixedText.map(p=>'text' in p?p.text:'').join(''))}</number:text>${maps}</number:number-style>`);
    } else if(fraction){
      const attrs=[
        fraction.mixed?`number:min-integer-digits="${fraction.requiredInteger?1:0}"`:'',
        'number:min-numerator-digits="1"','number:min-denominator-digits="1"',
        fraction.fixed===undefined?`number:max-denominator-value="${10**fraction.denominatorDigits-1}"`:`number:denominator-value="${fraction.fixed}"`
      ].filter(Boolean).join(' ');
      dataStyleXml.push(`<number:number-style style:name="${id}"><number:fraction ${attrs}/>${maps}</number:number-style>`);
    } else if (sci) {
      dataStyleXml.push(`<number:number-style style:name="${id}"><number:scientific-number number:decimal-places="${sci[2]?.length ?? 0}" number:min-integer-digits="1" number:min-exponent-digits="${sci[4].length}" number:forced-exponent-sign="${sci[3]==='+'}" number:exponent-interval="${sci[1].length+1}"/>${maps}</number:number-style>`);
    } else if (f.kind === 'date') {
      if (timeOnly(f.date)) dataStyleXml.push(`<number:time-style style:name="${id}" number:truncate-on-overflow="${!/\[(?:hh?|mm?|ss?)\]/i.test(f.date.replace(/"[^"]*"/g, ''))}">${dateFmtToOdf(f.date)}</number:time-style>`);
      else dataStyleXml.push(`<number:date-style style:name="${id}" number:language="pl" number:country="PL">${dateFmtToOdf(f.date)}</number:date-style>`);
    } else {
      const num = `<number:number number:decimal-places="${f.dec}" number:min-decimal-places="${f.minDec ?? f.dec}" number:min-integer-digits="${f.minInt ?? 1}"${f.thousands ? ' number:grouping="true"' : ''}${f.scaleCommas ? ` number:display-factor="1e${3*f.scaleCommas}"` : ''}/>`;
      const before = f.displayPrefix ?? f.prefix;
      const after = f.displaySuffix ?? ((f.pct ? '%' : '') + f.suffix);
      const pre = before ? `<number:text>${esc(before)}</number:text>` : '';
      const suf = after ? `<number:text>${esc(after)}</number:text>` : '';
      dataStyleXml.push(f.pct
        ? `<number:percentage-style style:name="${id}">${pre}${num}${suf}${maps}</number:percentage-style>`
        : `<number:number-style style:name="${id}">${pre}${num}${suf}${maps}</number:number-style>`);
    }
    return id;
  };
  const cellStyle = (s?: Style): string | null => {
    if (!s || !Object.keys(s).length) return null;
    const k = JSON.stringify(s);
    let id = styleIds.get(k);
    if (id) return id;
    id = `ce${styleIds.size + 1}`;
    styleIds.set(k, id);
    const ds = s.fmt && s.fmt !== 'General' ? ` style:data-style-name="${dataStyle(s.fmt)}"` : '';
    const tp = [s.font ? `style:font-name="${esc(s.font)}" fo:font-family="${esc(s.font)}"` : '', s.size ? `fo:font-size="${s.size}pt"` : '', s.b ? 'fo:font-weight="bold"' : '', s.i ? 'fo:font-style="italic"' : '', s.u ? 'style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"' : '', s.color ? `fo:color="${s.color}"` : ''].filter(Boolean).join(' ');
    cellStyleXml.push(
      `<style:style style:name="${id}" style:family="table-cell" style:parent-style-name="Default"${ds}>` +
      ((s.bg || s.bd || s.va || s.wrap) ? `<style:table-cell-properties${s.bg ? ` fo:background-color="${s.bg}"` : ''}${s.bd ? odsBorders(s) : ''}${s.va ? ` style:vertical-align="${s.va}"` : ''}${s.wrap ? ' fo:wrap-option="wrap"' : ''}/>` : '') +
      (s.align ? `<style:paragraph-properties fo:text-align="${s.align === 'right' ? 'end' : s.align === 'left' ? 'start' : 'center'}"/>` : '') +
      (tp ? `<style:text-properties ${tp}/>` : '') + `</style:style>`);
    return id;
  };
  const rowIds = new Map<number, string>(); const rowStyleXml: string[] = [];
  const rowStyle = (h: number, brk = false): string => {
    const rk = brk ? -h - 1 : h;
    let id = rowIds.get(rk);
    if (id) return id;
    id = `ro${rowIds.size + 1}`; rowIds.set(rk, id);
    rowStyleXml.push(`<style:style style:name="${id}" style:family="table-row"><style:table-row-properties${h ? ` style:row-height="${((h * 2.54) / 96).toFixed(3)}cm"` : ''} fo:break-before="${brk ? 'page' : 'auto'}" style:use-optimal-row-height="${h ? 'false' : 'true'}"/></style:style>`);
    return id;
  };
  const pictures: { name: string; bytes: Uint8Array; mime: string }[] = [];
  const cm2 = (px: number) => ((px * 2.54) / 96).toFixed(3) + 'cm';
  const colStyle = (w: number, brk = false): string => {
    const ck = brk ? -w - 1 : w;
    let id = colIds.get(ck);
    if (id) return id;
    id = `co${colIds.size + 1}`;
    colIds.set(ck, id);
    colStyleXml.push(`<style:style style:name="${id}" style:family="table-column"><style:table-column-properties${w ? ` style:column-width="${((w * 2.54) / 96).toFixed(3)}cm"` : ''} fo:break-before="${brk ? 'page' : 'auto'}"/></style:style>`);
    return id;
  };

  const dvDefs: string[] = []; const condStyleXml: string[] = [];
  const tableStyleXml = '<style:style style:name="pakerHiddenSheet" style:family="table"><style:table-properties table:display="false"/></style:style>' +
    wb.sheets.map((sh,si)=>validTabColor(sh.tabColor)||sh.page ? '<style:style style:name="pakerTab'+si+'" style:family="table"'+(sh.page?' style:master-page-name="'+masterName(si)+'"':'')+'><style:table-properties'+(validTabColor(sh.tabColor)?' table:tab-color="'+sh.tabColor.toUpperCase()+'"':'')+(sh.visibility?' table:display="false"':'')+'/></style:style>' : '').join('');
  const chartObjs: { name: string; xml: string }[] = [];
  const tables = wb.sheets.map((sh, si) => {
    let maxR = -1, maxC = -1;
    for (const g of [...(sh.dv ?? [])]) { maxR = Math.max(maxR, Math.min(g.r2, 5000)); maxC = Math.max(maxC, Math.min(g.c2, MAX_COLS - 1)); }
    const sq = esc(/^[A-Za-z0-9_]+$/.test(sh.name) ? sh.name : `'${sh.name.replace(/'/g, "''")}'`);
    const dvName = new Map<string, string>();
    for (const g of sh.dv ?? []) {
      const nm = `val${dvDefs.length + 1}`;
      dvDefs.push(`<table:content-validation table:name="${nm}" table:condition="${esc(dvToOds(g))}" table:allow-empty-cell="true"${g.kind === 'list' ? ' table:display-list="unsorted"' : ''} table:base-cell-address="${sq}.${addr(g.r1, g.c1)}"><table:error-message table:message-type="stop" table:display="true"/></table:content-validation>`);
      for (let r = g.r1; r <= Math.min(g.r2, maxR); r++) for (let c = g.c1; c <= Math.min(g.c2, maxC); c++) dvName.set(key(r, c), nm);
    }
    const widths = { ...sh.colW };
    for (const k of [...Object.keys(sh.cells), ...ev.spillOf(si).keys()]) {
      const [r, c] = k.split(',').map(Number);
      maxR = Math.max(maxR, r); maxC = Math.max(maxC, c);
      // Calc prints ### for timestamps in default-width columns. Respect manual widths.
      const code = sh.cells[k]?.s?.fmt;
      if (sh.colW[c] == null && code && parseFmt(code).kind === 'date') {
        const tokens = code.replace(/"[^"]*"/g, '');
        const clock = /[hs]/i.test(tokens);
        if (/mmm|ddd/i.test(tokens)) widths[c] = Math.max(widths[c] ?? 0, clock ? 360 : 272);
        else if (/[dy]/i.test(tokens) && clock) widths[c] = Math.max(widths[c] ?? 0, 184);
      }
    }
    for (const m of sh.merges) { maxR = Math.max(maxR, m.r2); maxC = Math.max(maxC, m.c2); }
    for (const c of Object.keys(sh.colW).concat(Object.keys(sh.hiddenCols ?? {}))) maxC = Math.max(maxC, Number(c));
    for (const r0 of Object.keys(sh.rowH ?? {})) maxR = Math.max(maxR, Number(r0));
    for (const im of sh.images ?? []) { maxR = Math.max(maxR, im.r); maxC = Math.max(maxC, im.c); }
    for (const r of Object.keys(rowHiddenMap(sh) ?? {})) maxR = Math.max(maxR, Number(r));
    const titleRows = sh.page?.titleRows, titleCols = sh.page?.titleCols, rowBrk = new Set(sh.page?.rowBreaks), colBrk = new Set(sh.page?.colBreaks);
    // Podziały za ostatnią zapisaną komórką też muszą mieć swój wiersz lub kolumnę.
    for (const v of [...rowBrk, titleRows?.[1] ?? -1]) maxR = Math.max(maxR, Math.min(v, MAX_ROWS - 1));
    for (const v of [...colBrk, titleCols?.[1] ?? -1]) maxC = Math.max(maxC, Math.min(v, MAX_COLS - 1));
    const linkAt = new Map<string, NonNullable<Sheet['links']>[number]>();
    for (const l of sh.links ?? []) {
      const big = (l.r2 - l.r1 + 1) * (l.c2 - l.c1 + 1) > 1000;
      for (let r = l.r1; r <= (big ? Math.min(l.r2, maxR) : l.r2); r++) for (let c = l.c1; c <= (big ? Math.min(l.c2, maxC) : l.c2); c++) if (!big || sh.cells[key(r, c)]) linkAt.set(key(r, c), l);
    }
    for (const k of linkAt.keys()) { const [r, c] = k.split(',').map(Number); maxR = Math.max(maxR, r); maxC = Math.max(maxC, c); }
    const frames = new Map<string, string[]>();
    for (const im of sh.images ?? []) {
      const d = dataUriToBytes(im.src); if (!d) continue;
      const ext = extFromMime(d.mime); if (!ext) continue;
      const name = `Pictures/img${pictures.length + 1}.${ext}`;
      pictures.push({ name, bytes: d.bytes, mime: d.mime });
      // Covered cells have no content in ODS. Move the frame to the merge origin.
      const merge = sh.merges.find(m=>im.r>=m.r1 && im.r<=m.r2 && im.c>=m.c1 && im.c<=m.c2);
      const k = merge ? key(merge.r1,merge.c1) : key(im.r,im.c);
      const dx = im.dx + (merge ? columnAxis(sh).offset(im.c)-columnAxis(sh).offset(merge.c1) : 0);
      const dy = im.dy + (merge ? rowAxis(sh).offset(im.r)-rowAxis(sh).offset(merge.r1) : 0);
      (frames.get(k) ?? frames.set(k, []).get(k)!).push(`<draw:frame draw:style-name="gr1" draw:name="obraz${pictures.length}" svg:x="${cm2(dx)}" svg:y="${cm2(dy)}" svg:width="${cm2(im.w)}" svg:height="${cm2(im.h)}"><draw:image xlink:href="${name}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>`);
    }
    const covered = new Set<string>();
    const master = new Map<string, { rs: number; cs: number }>();
    let remainingMergeCells=2097152;
    for (const m of sh.merges) {
      remainingMergeCells-=checkedOdsMergeArea(m.r1,m.c1,m.r2,m.c2);
      if(remainingMergeCells<0) throw new Error('Zbyt duży zakres scalonych komórek ODS.');
      master.set(key(m.r1, m.c1), { rs: m.r2 - m.r1 + 1, cs: m.c2 - m.c1 + 1 });
      for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) if (r !== m.r1 || c !== m.c1) covered.add(key(r, c));
    }
    const print = sh.printAreas === undefined ? '' : sh.printAreas.length
      ? ' table:print-ranges="' + esc(writeAreas(sh.name,sh.printAreas,true)) + '"' : ' table:print="false"';
    let x = `<table:table${print} table:name="${esc(sh.name)}"${validTabColor(sh.tabColor) || sh.page ? ' table:style-name="pakerTab'+si+'"' : sh.visibility ? ' table:style-name="pakerHiddenSheet"' : ''}${sh.protect ? ' table:protected="true"' : ''}>`;
    const shapes: string[] = [];
    for (const d of sh.charts ?? []) {
      const data = readChartData((r, c) => ev.value(si, r, c), d); if (!data.series.length) continue;
      const nm = `Object ${chartObjs.length + 1}`; const meta = data.meta!;
      const sref = (r: number, c: number) => `${sq}.${addr(r, c)}`;
      const look = data.series.map((s, i) => lookOf(s, i, data.series.length)), aux = d.type === 'combo' && look.some((l) => l.sec);
      const cls = d.type === 'pie' ? 'chart:circle' : d.type === 'line' ? 'chart:line' : d.type === 'area' ? 'chart:area' : d.type === 'scatter' ? 'chart:scatter' : 'chart:bar';
      const serKind = (i: number) => (d.type === 'combo' ? look[i].kind : d.type);
      const serStyles = d.type === 'pie' ? '' : data.series.map((_, i) => { const col = PALETTE[i % PALETTE.length], k = serKind(i); return `<style:style style:name="chs${i}" style:family="chart"><style:chart-properties${k === 'line' || k === 'scatter' ? ' chart:symbol-type="automatic"' : ''}/><style:graphic-properties draw:fill="solid" draw:fill-color="${col}" ${k === 'line' ? `draw:stroke="solid" svg:stroke-width="0.08cm" svg:stroke-color="${col}"` : 'draw:stroke="none"'}/></style:style>`; }).join('');
      const ser = data.series.map((s, i) => `<chart:series${d.type === 'pie' ? '' : ` chart:style-name="chs${i}"`} chart:values-cell-range-address="${sref(meta.firstData, s.col ?? d.c1 + i)}:${sref(d.r2, s.col ?? d.c1 + i)}"${meta.headerRow ? ` chart:label-cell-address="${sref(meta.firstData - 1, s.col ?? d.c1 + i)}"` : ''} chart:class="${d.type === 'combo' ? { column: 'chart:bar', line: 'chart:line', area: 'chart:area' }[look[i].kind] : cls}"${aux ? ` chart:attached-axis="${look[i].sec ? 'secondary-y' : 'primary-y'}"` : ''}/>`).join('');
      const cat = meta.catCol !== null ? `<chart:categories table:cell-range-address="${sref(meta.firstData, meta.catCol)}:${sref(d.r2, meta.catCol)}"/>` : '';
      const cells = (vals: string[]) => vals.map((v) => `<table:table-cell office:value-type="string"><text:p>${esc(v)}</text:p></table:table-cell>`).join('');
      const rowsX = data.cats.map((cv, i) => `<table:table-row><table:table-cell office:value-type="string"><text:p>${esc(cv)}</text:p></table:table-cell>${data.series.map((s) => (d.type==='line'||d.type==='area'||d.type==='scatter'||d.type==='combo')&&s.missing?.[i]?'<table:table-cell/>':`<table:table-cell office:value-type="float" office:value="${s.vals[i]}"><text:p>${s.vals[i]}</text:p></table:table-cell>`).join('')}</table:table-row>`).join('');
      const w = cm2(d.w), h = cm2(d.h);
      chartObjs.push({ name: nm, xml: `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS_DECL} office:version="1.3"><office:automatic-styles>${d.type === 'bar' ? '<style:style style:name="chv" style:family="chart"><style:chart-properties chart:vertical="true"/></style:style>' : ''}${serStyles}</office:automatic-styles><office:body><office:chart><chart:chart svg:width="${w}" svg:height="${h}" chart:class="${cls}">` +
        `${d.title ? `<chart:title><text:p>${esc(d.title)}</text:p></chart:title>` : ''}${d.type === 'pie' || data.series.length > 1 ? '<chart:legend chart:legend-position="bottom"/>' : ''}` +
        `<chart:plot-area${d.type === 'bar' ? ' chart:style-name="chv"' : ''} chart:data-source-has-labels="${meta.headerRow && meta.catCol !== null ? 'both' : meta.headerRow ? 'row' : meta.catCol !== null ? 'column' : 'none'}" table:cell-range-address="${sref(d.r1, d.c1)}:${sref(d.r2, d.c2)}">` +
        `<chart:axis chart:dimension="x" chart:name="primary-x">${cat}</chart:axis><chart:axis chart:dimension="y" chart:name="primary-y"/>${aux ? '<chart:axis chart:dimension="y" chart:name="secondary-y"/>' : ''}${ser}</chart:plot-area>` +
        `<table:table table:name="local-table"><table:table-header-rows><table:table-row><table:table-cell/>${cells(data.series.map((s) => s.name))}</table:table-row></table:table-header-rows><table:table-rows>${rowsX}</table:table-rows></table:table></chart:chart></office:chart></office:body></office:document-content>` });
      shapes.push(`<draw:frame draw:style-name="gr1" draw:name="wykres${chartObjs.length}" svg:x="${cm2(d.x - 48)}" svg:y="${cm2(d.y - 24)}" svg:width="${w}" svg:height="${h}"><draw:object xlink:href="./${nm}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>`);
    }
    if (shapes.length) x += `<table:shapes>${shapes.join('')}</table:shapes>`;
    for (let c = 0; c <= maxC; c++) {
      if (c === titleCols?.[0]) x += '<table:table-header-columns>';
      const attrs = `${widths[c] || colBrk.has(c) ? ` table:style-name="${colStyle(widths[c] ?? 0, colBrk.has(c))}"` : ''}${sh.hiddenCols?.[c] ? ' table:visibility="collapse"' : ''}`;
      let n = 1;
      // Długie ciągi jednakowych kolumn zapisujemy raz.
      if (c !== titleCols?.[1]) while (c < maxC && maxC > 256 && !colBrk.has(c) && !colBrk.has(c + 1) && widths[c + 1] === widths[c] && !sh.hiddenCols?.[c + 1] === !sh.hiddenCols?.[c] && c + 1 !== titleCols?.[0] && c + 1 !== titleCols?.[1]) { c++; n++; }
      x += `<table:table-column${attrs}${n > 1 ? ` table:number-columns-repeated="${n}"` : ''}/>`;
      if (c === titleCols?.[1]) x += '</table:table-header-columns>';
    }
    const spillV = ev.spillOf(si);
    const arrDims = new Map<string, [number, number]>();
    for (const [k, cell] of Object.entries(sh.cells)) { if (cell.f === undefined) continue; const [r0, c0] = k.split(',').map(Number); const d = ev.arrayDims(si, r0, c0); if (d) arrDims.set(k, d); }
    const lastCol = new Map<number,number>();
    for (const addresses of [Object.keys(sh.cells),master.keys(),covered.keys(),spillV.keys(),dvName.keys(),frames.keys(),linkAt.keys()]) {
      for (const address of addresses) {
        const [row,column] = address.split(',').map(Number);
        lastCol.set(row,Math.max(column,lastCol.get(row) ?? -1));
      }
    }
    const cut = new Set([...rowBrk, ...(titleRows ? [titleRows[0], titleRows[1] + 1] : [])]);
    for (let r = 0; r <= maxR; r++) {
      if (r === titleRows?.[0]) x += '<table:table-header-rows>';
      if (titleRows && r === titleRows[1] + 1) x += '</table:table-header-rows>';
      if (!lastCol.has(r) && !rowHidden(sh,r) && !sh.rowH?.[r] && !rowBrk.has(r)) {
        const first = r;
        while (r < maxR && !cut.has(r+1) && !lastCol.has(r+1) && !rowHidden(sh,r+1) && !sh.rowH?.[r+1]) r++;
        x += `<table:table-row table:number-rows-repeated="${r-first+1}"><table:table-cell/></table:table-row>`;
        continue;
      }
      const both=sh.hidden?.[r]&&sh.filterHidden?.[r];
      if(both)x+='<table:table-row-group table:display="false">';
      x += `<table:table-row${sh.filterHidden?.[r]?' table:visibility="filter"':sh.hidden?.[r] ? ' table:visibility="collapse"' : ''}${sh.rowH?.[r] || rowBrk.has(r) ? ` table:style-name="${rowStyle(sh.rowH?.[r] ?? 0, rowBrk.has(r))}"` : ''}>`;
      if (!lastCol.has(r)) {
        x += '<table:table-cell/></table:table-row>';if(both)x+='</table:table-row-group>';
        continue;
      }
      let gap = 0;
      const flushGap = () => { if (gap) { x += `<table:table-cell${gap > 1 ? ` table:number-columns-repeated="${gap}"` : ''}/>`; gap = 0; } };
      for (let c = 0; c <= lastCol.get(r)!; c++) {
        const k = key(r, c);
        if (covered.has(k)) {
          flushGap();
          const ce=sh.cells[k],st=cellStyle(ce?.s),dvn=dvName.get(k);
          const attrs=(st?` table:style-name="${st}"`:'')+(dvn?` table:content-validation-name="${dvn}"`:'');
          const ann=ce?.note?`<office:annotation><dc:creator>Paker</dc:creator>${paragraphs(ce.note)}</office:annotation>`:'';
          x+=ann?`<table:covered-table-cell${attrs}>${ann}</table:covered-table-cell>`:`<table:covered-table-cell${attrs}/>`;
          continue;
        }
        const cell = sh.cells[k] ?? (master.has(k) ? {} : undefined);
        const fr = frames.get(k)?.join('') ?? '';
        const dvn = dvName.get(k); const dva = dvn ? ` table:content-validation-name="${dvn}"` : '';
        if (spillV.has(k)) {
          flushGap(); const sv = spillV.get(k);
          const st=cellStyle(cell?.s);
          const attrs=dva+(st ? ` table:style-name="${st}"` : '');
          const ann=cell?.note ? `<office:annotation><dc:creator>Paker</dc:creator>${paragraphs(cell.note)}</office:annotation>` : '';
          let valueAttrs='', body='';
          if (typeof sv === 'number') { valueAttrs=` office:value-type="float" office:value="${sv}"`; body=`<text:p>${sv}</text:p>`; }
          else if (typeof sv === 'string') { valueAttrs=` office:value-type="string" office:string-value="${stringAttr(sv)}"`; body=paragraphs(sv); }
          else if (typeof sv === 'boolean') { valueAttrs=` office:value-type="boolean" office:boolean-value="${sv}"`; body=`<text:p>${sv?'TRUE':'FALSE'}</text:p>`; }
          else if (isErr(sv)) { valueAttrs=' office:value-type="string" office:string-value="" calcext:value-type="error"'; body=`<text:p>${esc(externalErrorCode(sv.code))}</text:p>`; }
          x += `<table:covered-table-cell${attrs}${valueAttrs}>${ann}${body}${fr}</table:covered-table-cell>`;
          continue;
        }
        const lnk = linkAt.get(k);
        if (!cell && !fr && !dvn && !lnk) { gap++; continue; }
        if (!cell) { flushGap(); const e = `<table:table-cell${dva}>${fr}</table:table-cell>`; x += lnk ? linked(e, lnk) : e; continue; }
        flushGap();
        const st = cellStyle(cell.s);
        const sp = master.get(k);
        const attrs = dva + (st ? ` table:style-name="${st}"` : '') + (sp ? `${sp.cs > 1 ? ` table:number-columns-spanned="${sp.cs}"` : ''}${sp.rs > 1 ? ` table:number-rows-spanned="${sp.rs}"` : ''}` : '');
        const startLen = x.length;
        const ad = arrDims.get(k);
        const f = cell.f !== undefined ? ` table:formula="${esc(excelToOdf(cell.f))}"${ad ? ` table:number-matrix-rows-spanned="${ad[0]}" table:number-matrix-columns-spanned="${ad[1]}"` : ''}` : '';
        const v = cell.f !== undefined || cell.error ? ev.value(si, r, c) : cell.v ?? null;
        const fmt = parseFmt(cell.s?.fmt);
        if (v === null) x += fr ? `<table:table-cell${attrs}${f}>${fr}</table:table-cell>` : `<table:table-cell${attrs}${f}/>`;
        else if (isErr(v)) x += `<table:table-cell${attrs}${f} office:value-type="string" office:string-value="" calcext:value-type="error"><text:p>${esc(externalErrorCode(v.code))}</text:p>${fr}</table:table-cell>`;
        else if (typeof v === 'number' && !cell.currency && fmt.kind === 'date' && Number.isFinite(serialToDate(v).getTime())) {
          const time = timeOnly(fmt.date);
          const iso = time ? durationXml(v) : serialToDate(v).toISOString().replace(/T00:00:00\.000Z$|(?:\.000)?Z$/, '');
          const type = time ? 'time' : 'date';
          x += `<table:table-cell${attrs}${f} office:value-type="${type}" office:${type}-value="${iso}"><text:p>${esc(formatValue(v, fmt.date))}</text:p>${fr}</table:table-cell>`;
        }
        else if (typeof v === 'number') {
          const currency=cell.currency&&/^[A-Z]{3}$/.test(cell.currency)?cell.currency:undefined;
          const type=currency?'currency':fmt.pct?'percentage':'float';
          x+=`<table:table-cell${attrs}${f} office:value-type="${type}"${currency?` office:currency="${currency}"`:''} office:value="${v}"><text:p>${v}</text:p>${fr}</table:table-cell>`;
        }
        else if (typeof v === 'boolean') x += `<table:table-cell${attrs}${f} office:value-type="boolean" office:boolean-value="${v}"><text:p>${v ? 'TRUE' : 'FALSE'}</text:p>${fr}</table:table-cell>`;
        else x += `<table:table-cell${attrs}${f} office:value-type="string" office:string-value="${stringAttr(v)}">${paragraphs(v)}${fr}</table:table-cell>`;
        if (lnk) x = x.slice(0, startLen) + linked(x.slice(startLen), lnk);
        if (cell.note) {
          const piece = x.slice(startLen); const ann = `<office:annotation><dc:creator>Paker</dc:creator>${paragraphs(cell.note)}</office:annotation>`;
          const i = piece.indexOf('>'); const head = piece.slice(0, i + 1);
          x = x.slice(0, startLen) + (head.endsWith('/>') ? head.slice(0, -2) + '>' + ann + '</table:table-cell>' + piece.slice(i + 1) : head + ann + piece.slice(i + 1));
        }
      }
      flushGap();
      x += '</table:table-row>';if(both)x+='</table:table-row-group>';
    }
    if (titleRows && titleRows[1] === maxR) x += '</table:table-header-rows>';
    if (sh.cf?.length || sh.scales?.length) {
      x += '<calcext:conditional-formats>';
      for (const g of sh.scales ?? []) {
        const types = g.colors.length === 3 ? ['minimum', 'percentile', 'maximum'] : ['minimum', 'maximum'];
        x += `<calcext:conditional-format calcext:target-range-address="${sq}.${addr(g.r1, g.c1)}:${sq}.${addr(g.r2, g.c2)}"><calcext:color-scale>${g.colors.map((c, i) => `<calcext:color-scale-entry calcext:value="${types[i] === 'percentile' ? 50 : 0}" calcext:type="${types[i]}" calcext:color="${c}"/>`).join('')}</calcext:color-scale></calcext:conditional-format>`;
      }
      for (const g of sh.cf ?? []) {
        const sn = `ConditionalStyle_${condStyleXml.length + 1}`;
        condStyleXml.push(`<style:style style:name="${sn}" style:family="table-cell" style:parent-style-name="Default"><style:text-properties${g.b ? ' fo:font-weight="bold"' : ''}${g.color ? ` fo:color="${g.color}"` : ''}/>${g.bg ? `<style:table-cell-properties fo:background-color="${g.bg}"/>` : ''}</style:style>`);
        x += `<calcext:conditional-format calcext:target-range-address="${sq}.${addr(g.r1, g.c1)}:${sq}.${addr(g.r2, g.c2)}"><calcext:condition calcext:apply-style-name="${sn}" calcext:value="${esc(condToOds(g))}" calcext:base-cell-address="${sq}.${addr(g.r1, g.c1)}"/></calcext:conditional-format>`;
      }
      x += '</calcext:conditional-formats>';
    }
    if (sh.spark?.length) {
      x += '<calcext:sparkline-groups>';
      const gs = new Map<string, typeof sh.spark>();
      for (const g of sh.spark) { const k = g.type + g.color; gs.set(k, [...(gs.get(k) ?? []), g]); }
      for (const l of gs.values()) {
        x += `<calcext:sparkline-group calcext:id="{${sparkGuid(++sparkN)}}" calcext:type="${l[0].type}" calcext:line-width="${l[0].type === 'line' ? '1.25pt' : '0.75pt'}" calcext:display-empty-cells-as="gap" calcext:min-axis-type="individual" calcext:max-axis-type="individual" calcext:color-series="${l[0].color}"><calcext:sparklines>` +
          l.map((g) => `<calcext:sparkline calcext:cell-address="${sq}.${addr(g.r1, g.c1)}" calcext:data-range="${sq}.${addr(g.src.r1, g.src.c1)}${g.src.r1 === g.src.r2 && g.src.c1 === g.src.c2 ? '' : ':' + sq + '.' + addr(g.src.r2, g.src.c2)}"/>`).join('') + '</calcext:sparklines></calcext:sparkline-group>';
      }
      x += '</calcext:sparkline-groups>';
    }
    return x + '</table:table>';
  });

  const content = `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS_DECL} office:version="1.3"><office:font-face-decls/>` +
    `<office:automatic-styles>${colStyleXml.join('')}${rowStyleXml.join('')}${dataStyleXml.join('')}${cellStyleXml.join('')}${condStyleXml.join('')}${tableStyleXml}<style:style style:name="gr1" style:family="graphic"><style:graphic-properties style:protect="size" fo:border="none" fo:padding="0cm"/></style:style></office:automatic-styles>` +
    `<office:body><office:spreadsheet>${dvDefs.length ? `<table:content-validations>${dvDefs.join('')}</table:content-validations>` : ''}${tables.join('')}${wb.names?.length ? `<table:named-expressions>${wb.names.map((d) => {
      if (d.ref==='#REF!') return '<table:named-expression table:name="'+esc(d.name)+'" table:base-cell-address="$'+esc("'"+wb.sheets[0].name.replace(/'/g,"''")+"'")+'.$A$1" table:expression="of:=#REF!"/>';
      const m = /^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(d.ref); const sn = m ? (m[1] ?? m[2]).replace(/''/g, "'") : wb.sheets[0].name; const rg = (m ? m[3] : d.ref).split(':').map((x) => "$'" + sn.replace(/'/g,"''") + "'." + x.replace(/\$/g, '').replace(/^([A-Za-z]+)(\d+)$/, '$$$1$$$2')); return `<table:named-range table:name="${esc(d.name)}" table:base-cell-address="${esc(rg[0])}" table:cell-range-address="${esc(rg.join(':'))}"/>`; }).join('')}</table:named-expressions>` : ''}</office:spreadsheet></office:body></office:document-content>`;
  const pages = pageStyles(wb.sheets);
  const styles = `<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${NS_DECL} office:version="1.3"><office:styles>` +
    `<style:default-style style:family="table-cell"><style:text-properties style:font-name="Calibri" fo:font-family="Calibri" fo:font-size="11pt"/></style:default-style>` +
    `<style:style style:name="Default" style:family="table-cell"/></office:styles>${pages.layouts}${pages.masters}</office:document-styles>`;
  const manifest = `<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">` +
    `<manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>` +
    `<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>${pictures.map((p) => `<manifest:file-entry manifest:full-path="${p.name}" manifest:media-type="${p.mime}"/>`).join('')}${chartObjs.map((o) => `<manifest:file-entry manifest:full-path="${o.name}/" manifest:media-type="application/vnd.oasis.opendocument.chart"/><manifest:file-entry manifest:full-path="${o.name}/content.xml" manifest:media-type="text/xml"/>`).join('')}<manifest:file-entry manifest:full-path="settings.xml" manifest:media-type="text/xml"/></manifest:manifest>`;
  const zip = new PakerZip();
  zip.file('mimetype', 'application/vnd.oasis.opendocument.spreadsheet', { compression: 'STORE' });
  zip.file('META-INF/manifest.xml', manifest);
  zip.file('content.xml', content);
  zip.file('styles.xml', styles);
  for (const o of chartObjs) zip.file(`${o.name}/content.xml`, o.xml);
  const item = (n: string, t: string, v: string | number) => `<config:config-item config:name="${n}" config:type="${t}">${v}</config:config-item>`;
  const tabs = wb.sheets.map((s) => {
    const fz = s.freeze && (s.freeze.rows || s.freeze.cols) ? s.freeze : null;
    return `<config:config-item-map-entry config:name="${esc(s.name)}">${item('ShowGrid','boolean',s.showGridLines===false?'false':'true')}${fz ? item('HorizontalSplitMode', 'short', fz.cols ? 2 : 0) + item('VerticalSplitMode', 'short', fz.rows ? 2 : 0) + item('HorizontalSplitPosition', 'int', fz.cols) + item('VerticalSplitPosition', 'int', fz.rows) + item('ActiveSplitRange', 'short', fz.rows && fz.cols ? 3 : fz.rows ? 2 : 1) + item('PositionLeft', 'int', 0) + item('PositionRight', 'int', fz.cols) + item('PositionTop', 'int', 0) + item('PositionBottom', 'int', fz.rows) : ''}</config:config-item-map-entry>`;
  }).join('');
  zip.file('settings.xml', `<?xml version="1.0" encoding="UTF-8"?><office:document-settings ${NS_DECL} office:version="1.3"><office:settings><config:config-item-set config:name="ooo:view-settings"><config:config-item-map-indexed config:name="Views"><config:config-item-map-entry>${item('ViewId', 'string', 'view1')}<config:config-item-map-named config:name="Tables">${tabs}</config:config-item-map-named></config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set></office:settings></office:document-settings>`);
  for (const p of pictures) zip.file(p.name, p.bytes);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', mimeType: 'application/vnd.oasis.opendocument.spreadsheet' });
}
