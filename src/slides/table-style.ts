// Gotowe style tabel PowerPointa (pasy, nagłówek, ramki) zamieniamy na formaty komórek.
import type { TableCellStyle, TableCellEdge, TableSide } from './model';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const MEDIUM2: Record<string, string> = {
  '{073A0DAA-6AF3-43AB-8588-CEC1D06C72B9}': 'dk1', '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}': 'accent1', '{21E4AEA4-8DFA-4A89-87EB-49C32662AFE0}': 'accent2', '{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}': 'accent3',
  '{00A15C55-8517-42AA-B614-E9B94910E393}': 'accent4', '{7DF18680-E054-41AD-8BC1-D1AEF772440D}': 'accent5', '{93296810-A885-4BE3-A3E7-6D5BEEA58F35}': 'accent6',
};
const clr = (c: string, tint?: number) => `<a:schemeClr val="${c}">${tint ? `<a:tint val="${tint}"/>` : ''}</a:schemeClr>`;
const edges = (names: string[], w: number, c: string) => names.map((n) => `<a:${n}><a:ln w="${w}"><a:solidFill>${clr(c)}</a:solidFill></a:ln></a:${n}>`).join('');
const ALL = ['left', 'right', 'top', 'bottom', 'insideH', 'insideV'];
const wrap = (x: string) => `<a:tblStyle xmlns:a="${A}">${x}</a:tblStyle>`;

/** Styl wbudowany, którego PowerPoint nie zapisuje w pliku. */
export function builtInTableStyle(id: string): string | undefined {
  const key = id.toUpperCase(), c = MEDIUM2[key];
  if (c) {
    const strong = (tag: string, border = '') => `<a:${tag}><a:tcTxStyle b="on">${clr('lt1')}</a:tcTxStyle><a:tcStyle><a:tcBdr>${border}</a:tcBdr><a:fill><a:solidFill>${clr(c)}</a:solidFill></a:fill></a:tcStyle></a:${tag}>`;
    const band = (tag: string) => `<a:${tag}><a:tcStyle><a:tcBdr/><a:fill><a:solidFill>${clr(c, 40000)}</a:solidFill></a:fill></a:tcStyle></a:${tag}>`;
    return wrap(`<a:wholeTbl><a:tcTxStyle>${clr('dk1')}</a:tcTxStyle><a:tcStyle><a:tcBdr>${edges(ALL, 12700, 'lt1')}</a:tcBdr><a:fill><a:solidFill>${clr(c, 20000)}</a:solidFill></a:fill></a:tcStyle></a:wholeTbl>` +
      band('band1H') + band('band1V') + strong('lastCol') + strong('firstCol') + strong('lastRow', edges(['top'], 38100, 'lt1')) + strong('firstRow', edges(['bottom'], 38100, 'lt1')));
  }
  if (key === '{5940675A-B579-460E-94D1-54222C63F5DA}') return wrap(`<a:wholeTbl><a:tcTxStyle>${clr('tx1')}</a:tcTxStyle><a:tcStyle><a:tcBdr>${edges(ALL, 12700, 'tx1')}</a:tcBdr><a:fill><a:noFill/></a:fill></a:tcStyle></a:wholeTbl>`);
  if (key === '{2D5ABB26-0587-4C30-8999-92F81FD0307C}') return wrap(`<a:wholeTbl><a:tcTxStyle>${clr('tx1')}</a:tcTxStyle><a:tcStyle><a:tcBdr/><a:fill><a:noFill/></a:fill></a:tcStyle></a:wholeTbl>`);
  return undefined;
}

const kids = (e: Element | null | undefined, n?: string) => (e ? Array.from(e.children).filter((c) => c.namespaceURI === A && (!n || c.localName === n)) : []);
const kid = (e: Element | null | undefined, n: string) => kids(e, n)[0] ?? null;
export interface TablePaint { color(holder: Element | null): string | undefined; line(ref: Element): { width?: number; color?: string } }

/** Format komórki wynikający ze stylu tabeli. Brak wypełnienia w stylu oznacza przezroczystą komórkę. */
export function tableStyler(style: Element, tblPr: Element | null, rows: number, cols: number, paint: TablePaint): (r: number, c: number) => TableCellStyle {
  const on = (n: string) => /^(1|true)$/.test(tblPr?.getAttribute(n) ?? ''), fr = on('firstRow'), lr = on('lastRow'), fc = on('firstCol'), lc = on('lastCol'), bandR = on('bandRow'), bandC = on('bandCol');
  type Region = { part: string; r1: number; r2: number; c1: number; c2: number };
  const regions = (r: number, c: number): Region[] => {
    const all = { r1: 0, r2: rows - 1, c1: 0, c2: cols - 1 }, out: Region[] = [{ part: 'wholeTbl', ...all }];
    const body = !(fr && r === 0) && !(lr && r === rows - 1);
    if (bandC && !(fc && c === 0) && !(lc && c === cols - 1)) out.push({ part: (c - (fc ? 1 : 0)) % 2 ? 'band2V' : 'band1V', ...all, c1: c, c2: c });
    if (bandR && body) out.push({ part: (r - (fr ? 1 : 0)) % 2 ? 'band2H' : 'band1H', ...all, r1: r, r2: r });
    if (lc && c === cols - 1) out.push({ part: 'lastCol', ...all, c1: c });
    if (fc && c === 0) out.push({ part: 'firstCol', ...all, c2: 0 });
    if (lr && r === rows - 1) out.push({ part: 'lastRow', ...all, r1: r });
    if (fr && r === 0) out.push({ part: 'firstRow', ...all, r2: 0 });
    return out;
  };
  const own = (r: number, c: number): TableCellStyle => {
    const out: TableCellStyle = { fill: 'transparent' };
    for (const g of regions(r, c)) {
      const part = kid(style, g.part); if (!part) continue;
      const tx = kid(part, 'tcTxStyle'), cell = kid(part, 'tcStyle'), fill = kid(cell, 'fill'), bdr = kid(cell, 'tcBdr');
      const color = paint.color(tx); if (color) out.color = color;
      if (tx?.getAttribute('b') === 'on') out.b = true; else if (tx?.getAttribute('b') === 'off') out.b = false;
      if (tx?.getAttribute('i') === 'on') out.i = true;
      if (kid(fill, 'noFill')) out.fill = 'transparent'; else { const f = paint.color(kid(fill, 'solidFill')); if (f) out.fill = f; }
      for (const [side, outer, inner] of [['left', c === g.c1, 'insideV'], ['right', c === g.c2, 'insideV'], ['top', r === g.r1, 'insideH'], ['bottom', r === g.r2, 'insideH']] as [TableSide, boolean, string][]) {
        const box = kid(bdr, outer ? side : inner); if (!box) continue;
        const ln = kid(box, 'ln'), ref = kid(box, 'lnRef');
        const line = ln ? (kid(ln, 'noFill') || !kids(ln).length ? { width: 0 } : { width: ln.hasAttribute('w') ? Number(ln.getAttribute('w')) / 12700 : 1, color: paint.color(kid(ln, 'solidFill')) }) : ref ? paint.line(ref) : undefined;
        if (line && Number.isFinite(line.width ?? 1)) (out.borders ??= {})[side] = { width: line.width ?? 1, ...(line.color ? { color: line.color } : {}) };
      }
    }
    return out;
  };
  const wider = (a: TableCellEdge | undefined, b: TableCellEdge | undefined) => (!a ? b : !b || a.width >= b.width ? a : b);
  return (r, c) => {
    const out = own(r, c), none = { width: 0 };
    // Wspólna krawędź sąsiadów ma jedną grubość: wygrywa szersza (np. linia pod nagłówkiem).
    const edge = (side: TableSide, r2: number, c2: number, back: TableSide) => wider(out.borders?.[side], r2 >= 0 && c2 >= 0 && r2 < rows && c2 < cols ? own(r2, c2).borders?.[back] : undefined) ?? none;
    out.borders = { left: edge('left', r, c - 1, 'right'), right: edge('right', r, c + 1, 'left'), top: edge('top', r - 1, c, 'bottom'), bottom: edge('bottom', r + 1, c, 'top') };
    return out;
  };
}
