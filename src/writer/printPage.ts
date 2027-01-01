import { hfParts, hfRich } from '../io/tabs-lists';
import { pageH, pageNumPosition, pageVariant, pageW, safePageFormat, safePageStart, type PageSetup } from '../io/page';

/** Nagłówek i stopka na marginesie kartki z prawdziwym numerem strony: Chrome, Edge i Android od wersji 131. */
export const printsMarginBoxes = (agent = navigator.userAgent): boolean => Number(/Chrom(?:e|ium)\/(\d+)/.exec(agent)?.[1] ?? 0) >= 131;

const NUMBERS = { decimal: 'decimal', upperRoman: 'upper-roman', lowerRoman: 'lower-roman', upperLetter: 'upper-alpha', lowerLetter: 'lower-alpha' } as const;
const quote = (s: string) => '"' + s.replace(/["\\<]/g, (c) => '\\' + c.charCodeAt(0).toString(16) + ' ').replace(/\n/g, '\\A ') + '"';

/** Lewa, środkowa i prawa część nagłówka albo stopki jako wartości CSS `content`. */
export function hfCells(page: PageSetup, kind: 'header' | 'footer', variant: 'default' | 'first' | 'even'): [string, string, string] {
  const text = (kind === 'header' ? (variant === 'first' ? page.headerFirst : variant === 'even' ? page.headerEven : page.header)
    : variant === 'first' ? page.footerFirst : variant === 'even' ? page.footerEven : page.footer).replace(/\r\n?/g, '\n');
  const num = `counter(page, ${NUMBERS[safePageFormat(page.numFormat)]})`, total = 'counter(pages)', position = pageNumPosition(pageVariant(page, variant), kind);
  if (position) {
    const full = num + (page.numTotal ? ` " / " ${total}` : '');
    if (position === 'right') return [text ? quote(text) : '', '', full];
    const both = (text ? quote(text + '  ·  ') + ' ' : '') + full;
    return position === 'left' ? [both, '', ''] : ['', both, ''];
  }
  if (!text) return ['', '', ''];
  const css = (s: string) => hfParts(s).map((p) => (p.field === 'page' ? num : p.field === 'total' ? total : quote(p.text!))).join(' ');
  if (text.includes('\t')) {
    const cells: string[][] = [[], [], []];
    for (const line of text.split('\n')) { const c = line.split('\t'), three = c.length > 2 ? [c[0]!, c[1]!, c.slice(2).join(' ')] : [c[0]!, c[1] ?? '', '']; three.forEach((v, i) => cells[i]!.push(v)); }
    return cells.map((c) => (c.some(Boolean) ? css(c.join('\n')) : '')) as [string, string, string];
  }
  const align = kind === 'header' ? page.headerAlign : page.footerAlign, one = hfRich(text) ? css(text) : quote(text);
  return align === 'left' ? [one, '', ''] : align === 'right' ? ['', '', one] : ['', one, ''];
}

/** Marginesy (i ramka) nazwanej strony pionowej lub poziomej; nagłówek i stopkę daje zwykła reguła @page. */
export function marginCss(page: PageSetup, boxes: boolean): string {
  const b = page.border, sides = [page.mt, page.mr, page.mb, page.ml], gap = b ? b.space * 2.54 / 72 : 0;
  if (!boxes || !b) return `margin:${sides.map((v) => v + 'cm').join(' ')};`;
  return `margin:${sides.map((v) => Math.min(v, gap) + 'cm').join(' ')}; padding:${sides.map((v) => Math.max(0, v - gap).toFixed(3) + 'cm').join(' ')};`;
}

/** Reguły @page: rozmiar, marginesy, ramka, nagłówek i stopka. */
export function pageCss(page: PageSetup, boxes: boolean): string {
  const size = `size:${pageW(page)}cm ${pageH(page)}cm;`, b = page.border;
  if (!boxes) return `@page { ${size} margin:${page.mt}cm ${page.mr}cm ${page.mb}cm ${page.ml}cm; }`;
  const gap = b ? b.space * 2.54 / 72 : 0, edge = (v: number) => (b ? Math.min(v, gap) : v), sides = [page.mt, page.mr, page.mb, page.ml];
  const frame = b ? `border:${Math.max(0.5, b.size / 8)}pt ${b.style === 'single' ? 'solid' : b.style} #${b.color}; padding:${sides.map((v) => Math.max(0, v - edge(v)).toFixed(3) + 'cm').join(' ')};` : '';
  const font = `font:${page.hfSize ?? 10}pt Calibri, Carlito, Arial, sans-serif; color:${page.hfColor ?? '#555555'}; white-space:pre;`;
  const rule = (variant: 'default' | 'first' | 'even') => (['header', 'footer'] as const).flatMap((kind) => {
    const top = kind === 'header', margin = top ? page.mt : page.mb, distance = (top ? page.headerDist : page.footerDist) ?? Math.max(0.1, margin - 0.8);
    // Przy ramce strony nagłówek stoi między krawędzią kartki a ramką.
    const pad = b ? Math.min(distance, 0.15) : Math.min(distance, Math.max(0, margin - 0.4)), at = top ? 'top' : 'bottom';
    return hfCells(page, kind, variant).map((content, i) => (content || variant !== 'default'
      ? `@${at}-${['left', 'center', 'right'][i]} { content:${content || '""'}; ${font} vertical-align:${at}; padding-${at}:${pad.toFixed(3)}cm; text-align:${['left', 'center', 'right'][i]}; }` : ''));
  }).join(' ');
  const start = safePageStart(page.numStart);
  return `@page { ${size} margin:${sides.map((v) => edge(v) + 'cm').join(' ')}; ${frame} ${rule('default')} }` +
    (page.diffEven ? ` @page :left { ${rule('even')} }` : '') +
    (page.diffFirst || start !== 1 ? ` @page :first { ${start !== 1 ? `counter-increment:page ${start};` : ''} ${page.diffFirst ? rule('first') : ''} }` : '');
}
