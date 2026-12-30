// Ustawienia strony dokumentu (wspólne dla edytora, DOCX i ODT). Wymiary w centymetrach.
export type PageNum = 'none' | 'footer-center' | 'footer-right' | 'header-right';

export interface PageSetup {
  w: number; h: number;            // wymiary w orientacji pionowej (cm)
  landscape: boolean;
  mt: number; mb: number; ml: number; mr: number; // marginesy (cm)
  header: string; footer: string;
  diffEven: boolean; headerEven: string; footerEven: string; // inny nagłówek/stopka na stronach parzystych
  diffFirst: boolean; headerFirst: string; footerFirst: string; // inny nagłówek/stopka na pierwszej stronie
  num: PageNum;
  cols: number; colGap: number;   // kolumny tekstu (1–3) i odstęp między nimi (cm)
  watermark: string;               // napis znaku wodnego (pusty = brak)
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
  const num = p.num === 'footer-center' || p.num === 'footer-right' || p.num === 'header-right' ? p.num : 'none';
  const cols = typeof p.cols === 'number' && Number.isFinite(p.cols) ? p.cols : d.cols;
  const out: PageSetup = {
    ...d, ...p, w, h, landscape,
    mt: m(p.mt, d.mt), mb: m(p.mb, d.mb), ml: m(p.ml, d.ml), mr: m(p.mr, d.mr),
    header: str(p.header), footer: str(p.footer), num,
    diffEven: p.diffEven === true, headerEven: str(p.headerEven), footerEven: str(p.footerEven),
    diffFirst: p.diffFirst === true, headerFirst: str(p.headerFirst), footerFirst: str(p.footerFirst),
    cols: Math.min(3, Math.max(1, Math.round(cols))), colGap: m(p.colGap, d.colGap), watermark: str(p.watermark).trim().slice(0, 60).replace(/[\uD800-\uDBFF]$/,''),
  };
  const margins = (length:number,a:number,b:number):[number,number] => {
    const available=Math.max(0,length-Math.min(2,length/2));
    return a+b>available ? [a*available/(a+b),b*available/(a+b)] : [a,b];
  };
  [out.ml,out.mr]=margins(pageW(out),out.ml,out.mr);
  [out.mt,out.mb]=margins(pageH(out),out.mt,out.mb);
  if(out.cols>1)out.colGap=Math.min(out.colGap,Math.max(0,(pageW(out)-out.ml-out.mr)/(2*(out.cols-1))));
  return out;
}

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
