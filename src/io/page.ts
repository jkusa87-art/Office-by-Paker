import { safePageBorder, type PageBorder } from './tabs-lists';
import { normalizeNoteSettings, safeNoteStart, noteAffix, type NoteSettings } from './note-format';
// Ustawienia strony dokumentu (wspólne dla edytora, DOCX i ODT). Wymiary w centymetrach.
export type PageNum = 'none' | 'footer-left' | 'footer-center' | 'footer-right' | 'header-left' | 'header-center' | 'header-right';
export type PageNumFormat='decimal'|'upperRoman'|'lowerRoman'|'upperLetter'|'lowerLetter';
export const PAGE_NUMS:readonly PageNum[]=['none','footer-left','footer-center','footer-right','header-left','header-center','header-right'];
export const PAGE_FORMATS:readonly PageNumFormat[]=['decimal','upperRoman','lowerRoman','upperLetter','lowerLetter'];
export const safePageNum=(v:unknown):PageNum=>PAGE_NUMS.includes(v as PageNum)?v as PageNum:'none';
export const safePageFormat=(v:unknown):PageNumFormat=>PAGE_FORMATS.includes(v as PageNumFormat)?v as PageNumFormat:'decimal';
export function safePageStart(v:unknown):number{
  const n=typeof v==='number'||typeof v==='string'&&/^\d+$/.test(v)?Number(v):NaN;
  return Number.isInteger(n)&&n>=1&&n<=999999?n:1;
}
export function pageVariant(p:PageSetup,variant:'default'|'first'|'even'):PageNum{
  return variant==='first'&&p.diffFirst?safePageNum(p.numFirst):
    variant==='even'&&p.diffEven&&p.numEven!==undefined?safePageNum(p.numEven):safePageNum(p.num);
}
export function pageNumPosition(num:PageNum,kind:'header'|'footer'):'left'|'center'|'right'|null{
  return num.startsWith(kind+'-')?num.slice(kind.length+1) as 'left'|'center'|'right':null;
}
export function formatPageNumber(index:number,format:PageNumFormat='decimal'):string{
  const n=Math.max(1,Math.floor(index));if(!Number.isSafeInteger(n))return '';
  if(format==='upperRoman'||format==='lowerRoman'){
    if(n>3999)return String(n);
    let value=n,out='';
    for(const [amount,mark] of [[1000,'M'],[900,'CM'],[500,'D'],[400,'CD'],[100,'C'],[90,'XC'],[50,'L'],[40,'XL'],[10,'X'],[9,'IX'],[5,'V'],[4,'IV'],[1,'I']] as const)
      while(value>=amount){out+=mark;value-=amount;}
    return format==='lowerRoman'?out.toLowerCase():out;
  }
  if(format==='upperLetter'||format==='lowerLetter'){
    let value=n,out='';while(value>0){value--;out=String.fromCharCode(65+value%26)+out;value=Math.floor(value/26);}
    return format==='lowerLetter'?out.toLowerCase():out;
  }
  return String(n);
}
export const odfPageFormat=(format:unknown):string=>({decimal:'1',upperRoman:'I',lowerRoman:'i',upperLetter:'A',lowerLetter:'a'}[safePageFormat(format)]);
export function pageFormatFromOdf(v:unknown):PageNumFormat {
  switch(v){case 'I':return 'upperRoman';case 'i':return 'lowerRoman';case 'A':return 'upperLetter';case 'a':return 'lowerLetter';default:return 'decimal';}
}
export function customPaper(w:unknown,h:unknown):{w:number;h:number}|null{
  const value=(x:unknown)=>typeof x==='number'||typeof x==='string'&&/^\d+(?:[.,]\d+)?$/.test(x.trim())?Number(String(x).replace(',','.')):NaN;
  const a=value(w),b=value(h);
  return Number.isFinite(a)&&Number.isFinite(b)&&a>=1&&a<=200&&b>=1&&b<=200?{w:a,h:b}:null;
}

export interface PageSetup {
  w: number; h: number;            // wymiary w orientacji pionowej (cm)
  landscape: boolean;
  mt: number; mb: number; ml: number; mr: number; // marginesy (cm)
  header: string; footer: string;
  diffEven: boolean; headerEven: string; footerEven: string; // inny nagłówek/stopka na stronach parzystych
  diffFirst: boolean; headerFirst: string; footerFirst: string; // inny nagłówek/stopka na pierwszej stronie
  num: PageNum;
  numStart?:number; numFormat?:PageNumFormat; numFirst?:PageNum; numEven?:PageNum; numTotal?:boolean;
  headerDist?:number; footerDist?:number; // physical edge distance, cm
  footnoteSettings?:NoteSettings; endnoteSettings?:NoteSettings;
  cols: number; colGap: number;   // kolumny tekstu (1–3) i odstęp między nimi (cm)
  colLine?: boolean;               // linia między kolumnami
  watermark: string;               // napis znaku wodnego (pusty = brak)
  headerAlign?: 'left' | 'right'; footerAlign?: 'left' | 'right'; // położenie jednoczęściowego wiersza; brak = środek
  hfSize?: number; hfColor?: string; // czcionka nagłówka i stopki, gdy plik ma inną niż nasza (10 pt, szara)
  border?: PageBorder;             // ramka wokół strony
}

export const PAPERS: Record<string, { w: number; h: number; label: string }> = {
  A4: { w: 21, h: 29.7, label: 'A4 (21 × 29,7 cm)' },
  A5: { w: 14.8, h: 21, label: 'A5 (14,8 × 21 cm)' },
  A3: { w: 29.7, h: 42, label: 'A3 (29,7 × 42 cm)' },
  Letter: { w: 21.59, h: 27.94, label: 'Letter (21,6 × 27,9 cm)' },
  Legal: { w: 21.59, h: 35.56, label: 'Legal (21,6 × 35,6 cm)' },
};

export const defaultPage = (): PageSetup => ({
  w: 21, h: 29.7, landscape: false, mt: 2.54, mb: 2.54, ml: 2.54, mr: 2.54, header: '', footer: '', diffEven: false, headerEven: '', footerEven: '', diffFirst: false, headerFirst: '', footerFirst: '', num: 'none', cols: 1, colGap: 1.25, watermark: '',
});

export const pageW = (p: PageSetup) => (p.landscape ? p.h : p.w);
export const pageH = (p: PageSetup) => (p.landscape ? p.w : p.h);
// Match normalizePage's minimum content width on very small custom media.
// A 1 cm page cannot have a 2 cm content area.
export const contentCm = (p: PageSetup) => Math.max(Math.min(2,pageW(p)/2), pageW(p) - p.ml - p.mr);
export const cmToTwip = (c: number) => Math.round((c / 2.54) * 1440);
export const twipToCm = (t: number) => (t / 1440) * 2.54;
export const cmToPx = (c: number) => (c / 2.54) * 96;

export const paperName = (p: PageSetup): string => {
  for (const [k, v] of Object.entries(PAPERS)) if (Math.abs(v.w - p.w) < 0.1 && Math.abs(v.h - p.h) < 0.1) return k;
  return 'custom';
};

/** Normalizuje stronę odczytaną z pliku (wymiary zawsze w pionie, sensowne zakresy). */
export function normalizePage(p: Partial<PageSetup> & { w: number; h: number }): PageSetup {
  const d = defaultPage();
  const dimension = (v:number, fallback:number) => Number.isFinite(v) && v > 0 ? v : fallback;
  let w=dimension(p.w,d.w),h=dimension(p.h,d.h); let landscape = p.landscape === true;
  if (w > h) { [w, h] = [h, w]; landscape = true; }
  const m = (v: number | undefined, def: number) => (v == null || !Number.isFinite(v) || v < 0 || v > 15 ? def : v);
  const str = (v: unknown) => typeof v === 'string' ? v : '';
  const num=safePageNum(p.num);
  const cols = typeof p.cols === 'number' && Number.isFinite(p.cols) ? p.cols : d.cols;
  const out: PageSetup = {
    ...d, ...p, w, h, landscape,
    mt: m(p.mt, d.mt), mb: m(p.mb, d.mb), ml: m(p.ml, d.ml), mr: m(p.mr, d.mr),
    header: str(p.header), footer: str(p.footer), num,
    ...(p.numStart!==undefined?{numStart:safePageStart(p.numStart)}:{}),
    ...(p.numFormat!==undefined?{numFormat:safePageFormat(p.numFormat)}:{}),
    ...(p.numFirst!==undefined?{numFirst:safePageNum(p.numFirst)}:{}),
    ...(p.numEven!==undefined?{numEven:safePageNum(p.numEven)}:{}),
    ...(p.numTotal!==undefined?{numTotal:p.numTotal===true}:{}),
    ...(typeof p.headerDist==='number'&&Number.isFinite(p.headerDist)?{headerDist:Math.max(0,Math.min(15,p.headerDist))}:{}),
    ...(typeof p.footerDist==='number'&&Number.isFinite(p.footerDist)?{footerDist:Math.max(0,Math.min(15,p.footerDist))}:{}),
    diffEven: p.diffEven === true, headerEven: str(p.headerEven), footerEven: str(p.footerEven),
    diffFirst: p.diffFirst === true, headerFirst: str(p.headerFirst), footerFirst: str(p.footerFirst),
    cols: Math.min(3, Math.max(1, Math.round(cols))), colGap: m(p.colGap, d.colGap), watermark: str(p.watermark).trim().slice(0, 60).replace(/[\uD800-\uDBFF]$/,''),
  };
  for(const k of ['headerAlign','footerAlign'] as const)if(out[k]!=='left'&&out[k]!=='right')delete out[k];
  if(typeof out.hfSize!=='number'||!(out.hfSize>=4&&out.hfSize<=72))delete out.hfSize;
  if(typeof out.hfColor!=='string'||!/^#[0-9a-f]{6}$/i.test(out.hfColor))delete out.hfColor;
  if(p.colLine===true)out.colLine=true;else delete out.colLine;
  const border=safePageBorder(out.border);if(border)out.border=border;else delete out.border;
  const foot=normalizeNoteSettings(p.footnoteSettings,'foot'),end=normalizeNoteSettings(p.endnoteSettings,'end');
  if(foot)out.footnoteSettings=foot;else delete out.footnoteSettings;
  if(end)out.endnoteSettings=end;else delete out.endnoteSettings;
  const margins = (length:number,a:number,b:number):[number,number] => {
    const available=Math.max(0,length-Math.min(2,length/2));
    return a+b>available ? [a*available/(a+b),b*available/(a+b)] : [a,b];
  };
  [out.ml,out.mr]=margins(pageW(out),out.ml,out.mr);
  [out.mt,out.mb]=margins(pageH(out),out.mt,out.mb);
  if(typeof out.headerDist==='number'&&Number.isFinite(out.headerDist))out.headerDist=Math.min(out.headerDist,out.mt);else delete out.headerDist;
  if(typeof out.footerDist==='number'&&Number.isFinite(out.footerDist))out.footerDist=Math.min(out.footerDist,out.mb);else delete out.footerDist;
  if(out.cols>1)out.colGap=Math.min(out.colGap,Math.max(0,(pageW(out)-out.ml-out.mr)/(2*(out.cols-1))));
  return out;
}

/** Fragment dokumentu na stronach pionowych lub poziomych. `dims` (cm: szerokość i wysokość w pionie, marginesy góra, prawy, dół, lewy) tylko wtedy, gdy różni się od reszty. */
export interface SectionSetup { land: boolean; dims: string | null }
const readDims = (v: unknown): number[] | null => {
  const n = typeof v === 'string' && /^\d+(?:\.\d+)?(?: \d+(?:\.\d+)?){5}$/.test(v) ? v.split(' ').map(Number) : null;
  return n && n[0]! >= 1 && n[1]! >= 1 && n[0]! <= 200 && n[1]! <= 200 && n.slice(2).every((x) => x <= 15) ? n : null;
};
export const validDims = (v: unknown): string | null => (readDims(v) ? v as string : null);
export function sectionPage(page: PageSetup, s: { land?: unknown; dims?: unknown }): PageSetup {
  const d = readDims(s.dims);
  return normalizePage({ ...page, cols: 1, colLine: false, landscape: s.land !== false, ...(d ? { w: Math.min(d[0]!, d[1]!), h: Math.max(d[0]!, d[1]!), mt: d[2]!, mr: d[3]!, mb: d[4]!, ml: d[5]! } : {}) });
}
/** Ułożenie odczytane z pliku; wymiary i marginesy zapamiętujemy tylko wtedy, gdy są inne niż w reszcie dokumentu. */
export function sectionSetup(page: PageSetup, g: { w: number; h: number; landscape: boolean; mt: number; mr: number; mb: number; ml: number }): SectionSetup {
  const own = normalizePage({ ...defaultPage(), ...g }), usual = sectionPage(page, { land: own.landscape });
  const keys = ['w', 'h', 'mt', 'mr', 'mb', 'ml'] as const;
  return { land: own.landscape, dims: keys.some((k) => Math.abs(own[k] - usual[k]) > 0.03) ? keys.map((k) => String(Math.round(own[k] * 100) / 100)).join(' ') : null };
}
export const sectionTag = (s: SectionSetup) => `<div data-page-sect data-orient="${s.land ? 'landscape' : 'portrait'}"${s.dims ? ` data-dims="${s.dims}"` : ''}>`;
/** Ręczny podział tuż obok zmiany ułożenia nie tworzy dodatkowej pustej strony. */
export const dropEdgeBreaks = <T extends { type: string; attrs?: Record<string, any> }>(nodes: T[]): T[] =>
  nodes.filter((n, i) => n.type !== 'pageBreak' || n.attrs?.title || !(nodes[i - 1]?.type === 'pageSection' || nodes[i + 1]?.type === 'pageSection'));

export function printableArea(page: PageSetup, count = page.cols, gap = page.colGap) {
  const cols = Math.max(1, count);
  return {
    w: Math.max(1, Math.floor(cmToPx((contentCm(page) - (cols - 1) * gap) / cols))),
    h: Math.max(1, Math.floor(cmToPx(pageH(page) - page.mt - page.mb))),
  };
}

export function fitImage(natural: {w:number; h:number}, width: unknown, height: unknown, area: {w:number; h:number}) {
  const positive = (v: unknown): number | undefined => {
    const n = typeof v === 'number' || typeof v === 'string' ? Number(v) : NaN;
    return Number.isFinite(n) && n > 0 ? n : undefined;
  };
  const maxW = positive(area.w) ?? 1, maxH = positive(area.h) ?? 1;
  const nw = positive(natural.w), nh = positive(natural.h);
  const ratio = nw && nh ? positive(nw / nh) ?? 1 : 1;
  const requestedW = positive(width), requestedH = positive(height);
  const w = requestedW ?? (requestedH ? positive(requestedH * ratio) : nw) ?? Math.min(maxW, maxH);
  const h = requestedH ?? positive(w / ratio) ?? Math.min(maxW, maxH);
  const scale = Math.min(1, maxW / w, maxH / h);
  return { w: Math.max(1, Math.min(Math.floor(maxW), Math.round(w * scale))),
    h: Math.max(1, Math.min(Math.floor(maxH), Math.round(h * scale))) };
}

/** Continuous note label for the non-paginated editor and native ODT cache. */
export function noteLabel(settings:NoteSettings|undefined,index:number):string{
 const value=(safeNoteStart(settings?.start)??1)+Math.max(0,Math.floor(index));
 const number=value===0?'0':formatPageNumber(value,safePageFormat(settings?.format));
 return (noteAffix(settings?.prefix)??'')+number+(noteAffix(settings?.suffix)??'');
}
