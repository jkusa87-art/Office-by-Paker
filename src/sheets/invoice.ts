// Gotowy wzór faktury: sprzedawca, nabywca, pozycje i podsumowanie VAT według stawek.
import { Cell, Sheet, Style, parseInput, setCell } from './model';
import { T } from '../i18n';

export interface Party { name: string; address: string; nip: string }
export interface InvoiceSpec { number: string; seller: Party & { account: string }; buyer: Party }
export const VAT_RATES: (number | string)[] = [.23, .08, .05, 0, 'zw.'];
const LINE = '#cbd5e0', SOFT = '#edf2f7', MONEY = '#,##0.00';

/** Wypełnia pusty arkusz wzorem faktury i zwraca wiersz pierwszej pozycji (od 0). */
export function buildInvoice(sh: Sheet, inv: InvoiceSpec, lines: number, header: string, today = new Date()): number {
  const box: Style = { bd: 'tblr', bc: LINE };
  const put = (r: number, c: number, cell: Cell, c2 = c, r2 = r) => {
    setCell(sh, r, c, cell);
    if (c2 === c && r2 === r) return;
    sh.merges.push({ r1: r, c1: c, r2, c2 });
    if (cell.s?.bd) for (let i = r; i <= r2; i++) for (let j = c; j <= c2; j++) if (i !== r || j !== c) setCell(sh, i, j, { s: { ...cell.s } });
  };
  [40, 230, 50, 60, 90, 100, 65, 90, 110].forEach((w, c) => { sh.colW[c] = w; });
  sh.rowH = { ...sh.rowH, 0: 34 };
  put(0, 0, { v: `${T('Faktura nr')} ${inv.number}`.trim(), s: { b: true, size: 16, va: 'middle' } }, 4);

  const date: Style = { ...box, fmt: 'dd.mm.yyyy', align: 'center' }, day = parseInput(`${today.getDate()}.${today.getMonth() + 1}.${today.getFullYear()}`)!.v;
  ([['Data wystawienia', { v: day, s: date }], ['Data sprzedaży', { f: 'I1', s: date }], ['Termin płatności', { f: 'I1+14', s: date }], ['Sposób płatności', { v: T('przelew'), s: { ...box, align: 'center' } }]] as [string, Cell][])
    .forEach(([name, cell], r) => { put(r, 5, { v: T(name), s: { align: 'right' } }, 7); put(r, 8, cell); });
  const dv = (sh.dv ??= []);
  dv.push({ r1: 3, c1: 8, r2: 3, c2: 8, kind: 'list', items: ['przelew', 'gotówka', 'karta'].map((x) => T(x)) });

  const party = (c: number, c2: number, head: string, p: Party) => {
    put(5, c, { v: T(head), s: { b: true, color: '#ffffff', bg: header, bd: 'tblr', bc: header } }, c2);
    [p.name || `[${T('Nazwa lub imię i nazwisko')}]`, p.address || `[${T('Adres')}]`, p.nip ? `NIP: ${p.nip}` : head === 'Sprzedawca' ? 'NIP: ' : '']
      .forEach((v, k) => put(6 + k, c, { ...(v ? { v } : {}), s: { ...box, ...(k ? {} : { b: true }) } }, c2));
  };
  party(0, 4, 'Sprzedawca', inv.seller); party(5, 8, 'Nabywca', inv.buyer);

  const head = 10, first = head + 1, a = first + 1, z = first + lines; // a i z: numery wierszy we wzorach
  ['Lp.', 'Nazwa', 'J.m.', 'Ilość', 'Cena netto', 'Wartość netto', 'VAT', 'Kwota VAT', 'Wartość brutto'].forEach((n, c) =>
    setCell(sh, head, c, { v: T(n), s: { b: true, color: '#ffffff', bg: header, align: 'center', va: 'middle', wrap: true, bd: 'tblr', bc: header } }));
  sh.rowH[head] = 38;
  const num = (f: string, extra: Style = {}): Cell => ({ f, s: { ...box, fmt: MONEY, align: 'right', ...extra } });
  for (let r = first, n = a; n <= z; r++, n++) {
    setCell(sh, r, 0, { f: `IF(B${n}="","",ROW()-ROW(A$${head + 1}))`, s: { ...box, align: 'center' } });
    setCell(sh, r, 1, { s: { ...box, wrap: true } });
    setCell(sh, r, 2, { s: { ...box, align: 'center' } });
    setCell(sh, r, 3, { s: { ...box, align: 'right' } });
    setCell(sh, r, 4, { s: { ...box, fmt: MONEY, align: 'right' } });
    setCell(sh, r, 5, num(`IF(OR(D${n}="",E${n}=""),"",ROUND(D${n}*E${n},2))`));
    setCell(sh, r, 6, { s: { ...box, fmt: '0%', align: 'center' } });
    setCell(sh, r, 7, num(`IF(OR(F${n}="",G${n}=""),"",ROUND(F${n}*N(G${n}),2))`));
    setCell(sh, r, 8, num(`IF(H${n}="","",ROUND(F${n}+H${n},2))`));
  }

  // Podsumowanie: razem, każda stawka osobno i „Inne”, żeby nic nie zginęło z sumy.
  const sumRow = first + lines, t = sumRow + 1, bold: Style = { b: true, bg: SOFT };
  setCell(sh, sumRow, 4, { v: T('Razem'), s: { ...box, ...bold, align: 'right' } });
  setCell(sh, sumRow, 6, { s: { ...box, ...bold } });
  for (const [c, l] of [[5, 'F'], [7, 'H'], [8, 'I']] as const) setCell(sh, sumRow, c, num(`ROUND(SUM(${l}${a}:${l}${z}),2)`, bold));
  const r0 = t + 1, r9 = t + VAT_RATES.length, other = r9 + 1, rates = `$G$${r0}:$G$${r9}`;
  setCell(sh, sumRow + 1, 4, { v: T('W tym'), s: { align: 'right' } });
  VAT_RATES.forEach((rate, k) => {
    const n = r0 + k, by = (l: string) => `ROUND(SUMIF($G$${a}:$G$${z},$G${n},${l}$${a}:${l}$${z}),2)`;
    setCell(sh, n - 1, 5, num(`IF(${by('F')}=0,"",${by('F')})`));
    setCell(sh, n - 1, 6, { v: rate, s: { ...box, fmt: '0%', align: 'center' } });
    setCell(sh, n - 1, 7, num(`IF(F${n}="","",${by('H')})`));
    setCell(sh, n - 1, 8, num(`IF(F${n}="","",ROUND(F${n}+H${n},2))`));
  });
  const rest = (l: string) => `ROUND(${l}${t}-SUM(${l}${r0}:${l}${r9}),2)`;
  setCell(sh, other - 1, 5, { f: `IF(${rest('F')}=0,"",${rest('F')})`, s: { fmt: MONEY, align: 'right' } });
  setCell(sh, other - 1, 6, { f: `IF(F${other}="","","${T('Inne').replace(/"/g, '""')}")`, s: { align: 'center' } });
  setCell(sh, other - 1, 7, { f: `IF(F${other}="","",${rest('H')})`, s: { fmt: MONEY, align: 'right' } });
  setCell(sh, other - 1, 8, { f: `IF(F${other}="","",ROUND(F${other}+H${other},2))`, s: { fmt: MONEY, align: 'right' } });
  dv.push({ r1: first, c1: 6, r2: first + lines - 1, c2: 6, kind: 'list', items: [], src: rates });

  const pay = other + 1; // wiersz „Do zapłaty” (od 0)
  const due: Style = { ...bold, size: 13, va: 'middle', bd: 'tb', bc: header };
  sh.rowH[pay] = 32;
  put(pay, 4, { v: T('Do zapłaty'), s: { ...due, align: 'right' } }, 5);
  // Pozycja bez stawki VAT nie może po cichu zaniżyć kwoty.
  put(pay, 6, { f: `IF(COUNT(F${a}:F${z})<>COUNT(H${a}:H${z}),"${T('Uzupełnij stawki VAT').replace(/"/g, '""')}",I${t})`, s: { ...due, fmt: '#,##0.00 "zł"', align: 'right' } }, 8);
  put(pay + 2, 0, { v: `${T('Numer konta')}: ${inv.seller.account}`, s: {} }, 8);
  put(pay + 3, 0, { v: `${T('Uwagi')}: `, s: { wrap: true, va: 'top' } }, 8, pay + 4);
  sh.showGridLines = false;
  sh.page = { landscape: false, paper: 9, fitW: 1, fitH: 0, centerH: true, margins: { left: .5, right: .5, top: .6, bottom: .6, header: .3, footer: .3 } };
  return first;
}
