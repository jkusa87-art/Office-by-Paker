// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { Evaluator, polishFormat } from '../src/sheets/formula';
import { Cell, Workbook, newSheet } from '../src/sheets/model';
import { buildInvoice } from '../src/sheets/invoice';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';
import { mountSheets } from '../src/sheets/sheetapp';
import { planSingleCellWrite } from '../src/sheets/fill';
import { settle } from '../src/sheets/sheettools';

afterEach(() => { window.dispatchEvent(new Event('paker:leave')); document.body.replaceChildren(); localStorage.clear(); vi.unstubAllGlobals(); });

function calc(formulas: string[]): unknown[] {
  const cells: Record<string, Cell> = {};
  const col = (c: number, xs: (Cell | undefined)[]) => xs.forEach((x, r) => { if (x) cells[`${r},${c}`] = x; });
  // A: liczby z zerem; B: teksty, pusty wynik wzoru i pusta komórka; C: mieszane; D: wartości
  col(0, [{ v: 5 }, { v: 0 }, { v: -3.5 }, { v: 12 }, { v: 7 }]);
  col(1, [{ v: 'abc' }, { v: 'ABC' }, { f: '""' }, undefined, { v: '10' }]);
  col(2, [{ v: 'abc' }, undefined, { f: '""' }, { v: 0 }, { v: 10 }]);
  col(3, [{ v: 1 }, { v: 2 }, { v: 3 }, { v: 4 }, { v: 5 }]);
  formulas.forEach((f, i) => { cells[`${i + 20},0`] = { f }; });
  const ev = new Evaluator({ sheets: [{ ...newSheet('A'), cells }] });
  return formulas.map((_, i) => { const v = ev.value(0, i + 20, 0); return v && typeof v === 'object' ? (v as { code: string }).code : v; });
}
const check = (table: [string, unknown][]) => expect(calc(table.map((x) => x[0])).map((v, i) => [table[i][0], v])).toEqual(table);

// Oczekiwane wyniki są takie jak w Excelu; zgodność sprawdzona także w LibreOffice.
it('zero nie jest pustym tekstem, a pusta komórka pasuje do obu', () => check([
  ['0=""', false], ['A2=""', false], ['IF(A2="","pusta","pełna")', 'pełna'], ['B4=""', true], ['B4=0', true], ['B3=""', true], ['B3=0', false], ['A2<>""', true],
]));
it('warunki LICZ.JEŻELI i SUMA.JEŻELI nie mieszają liczb, tekstów i pustych komórek', () => check([
  ['COUNTIF(B1:B5,">0")', 0], ['COUNTIF(C1:C5,">0")', 1], ['COUNTIF(C1:C5,"<=5")', 1], ['COUNTIF(C1:C5,0)', 1], ['COUNTIF(C1:C5,"<>0")', 4],
  ['COUNTIF(C1:C5,"")', 2], ['COUNTIF(C1:C5,"=")', 1], ['COUNTIF(C1:C5,"<>")', 4], ['COUNTIF(C1:C5,"10")', 1], ['COUNTIF(B1:B5,10)', 1],
  ['COUNTIF(B1:B5,"abc")', 2], ['COUNTIF(B1:B5,"a*")', 2], ['COUNTIF(A1:A5,">=0,5")', 3], ['SUMIF(C1:C5,">0",D1:D5)', 5], ['SUMIFS(D1:D5,C1:C5,"<>",D1:D5,">1")', 12], ['COUNTIF(B1:B5,">a")', 2],
]));
it('wyszukiwanie dokładne omija puste komórki, a znaleziona pustka zostaje pustką', () => check([
  ['MATCH(0,C1:C5,0)', 4], ['VLOOKUP("abc",C1:F5,4,FALSE)=""', true], ['VLOOKUP("abc",C1:F5,4,FALSE)', 0], ['INDEX(F1:F5,2)=""', true], ['F1', 0], ['XLOOKUP("abc",C1:C5,F1:F5)&"|"', '|'],
]));
it('działania na tablicach, teksty i porównania', () => check([
  ['SUMPRODUCT(--(B1:B5="abc"))', 2], ['SUMPRODUCT(--(F1:F5=""))', 5], ['0.1+0.2=0.3', true], ['1=1.0000001', false], ['"ą"<"b"', true], ['"5%"*2', .1], ['""+1', '#ARG!'],
  ['PRODUCT(F1:F5)', 0], ['IF(1=2,1,)', 0], ['IFERROR(1/0,)', 0],
]));
it('TEKST rozumie polskie wzorce', () => {
  const got = calc(['TEXT(46000,"rrrr-mm-dd")', 'TEXT(1234.5,"# ##0,00")', 'TEXT(1234.5,"0,00")', 'TEXT(0.255,"0,0%")', 'TEXT(0.5,"gg:mm")', 'TEXT(1234.5,"#,##0.00")']);
  expect(got.map((x) => String(x).replace(/\u00a0/g, ' '))).toEqual(['2025-12-09', '1 234,50', '1234,50', '25,5%', '12:00', '1 234,50']);
  for (const same of ['yyyy-mm-dd', '#,##0', '0,000', '0.00', 'General', '"rrrr" 0']) expect(polishFormat(same)).toBe(same);
});

function invoice(lines: [string, number, number, (number | string)?][]) {
  const sh = newSheet('F'), first = buildInvoice(sh, { number: '1/2027', seller: { name: 'S', address: 'A', nip: '', account: '' }, buyer: { name: '', address: '', nip: '' } }, 5, '#2b6cb0', new Date(2027, 0, 1));
  lines.forEach(([name, qty, price, vat], i) => [[1, name], [3, qty], [4, price], [6, vat]].forEach(([c, v]) => { if (v !== undefined) sh.cells[`${first + i},${c}`].v = v as string | number; }));
  return { wb: { sheets: [sh] } as Workbook, first };
}
it('faktura liczy VAT według stawek i kwotę do zapłaty, także po zapisie do XLSX', async () => {
  const { wb, first } = invoice([['Naprawa', 1, 199.99, .23], ['Dysk', 2, 33.33, .23], ['Szkolenie', 3, 50, 'zw.'], ['Książka', 1, 10, .05]]);
  for (const book of [wb, await importXlsx(await exportXlsx(wb))]) {
    const ev = new Evaluator(book), at = (r: number, ...cs: number[]) => cs.map((c) => ev.value(0, r, c)), sum = first + 5;
    expect(at(first + 2, 0, 5, 7, 8)).toEqual([3, 150, 0, 150]); expect(at(first + 4, 0, 5, 7, 8)).toEqual(['', '', '', '']);
    expect(at(sum, 5, 7, 8)).toEqual([426.65, 61.83, 488.48]);
    expect(at(sum + 1, 5, 7, 8)).toEqual([266.65, 61.33, 327.98]); expect(at(sum + 2, 5, 7, 8)).toEqual(['', '', '']);
    expect(at(sum + 3, 5, 7, 8)).toEqual([10, .5, 10.5]); expect(at(sum + 5, 5, 7, 8)).toEqual([150, 0, 150]); expect(at(sum + 6, 5, 6)).toEqual(['', '']);
    expect(at(sum + 8, 6)).toEqual([488.48]); expect(at(2, 8)).toEqual([46402]); expect(book.sheets[0].dv).toHaveLength(2);
  }
});
it('pozycja bez stawki VAT nie zaniża po cichu kwoty do zapłaty', () => {
  const { wb, first } = invoice([['Naprawa', 1, 100, .23], ['Dysk', 1, 50]]);
  expect(new Evaluator(wb).value(0, first + 13, 6)).toBe('Uzupełnij stawki VAT');
});
it('lista stawek przyjmuje tylko stawki z podsumowania i mówi o nich w procentach', () => {
  const { wb, first } = invoice([]), ev = new Evaluator(wb); settle(wb, ev);
  const write = (v: number | string) => planSingleCellWrite(wb, 0, first, 6, { v }, ev);
  expect(write(.23).ok).toBe(true); expect(write('zw.').ok).toBe(true);
  expect(JSON.stringify(write(.07))).toContain('23%, 8%, 5%, 0%, zw.');
  wb.sheets[0].dv = [{ r1: 0, c1: 0, r2: 0, c2: 0, kind: 'list', items: ['23%', '8%'] }];
  expect(planSingleCellWrite(wb, 0, 0, 0, { v: .23 }, ev).ok).toBe(true);
});
it('kreator wstawia fakturę, pamięta sprzedawcę, a listę w komórce otwiera strzałka', async () => {
  vi.stubGlobal('matchMedia', () => ({ matches: false, addEventListener() {}, removeEventListener() {} }));
  const root = document.body.appendChild(document.createElement('main')); await mountSheets(root, null);
  const open = () => { root.querySelector<HTMLButtonElement>('#tblwiz')!.click(); const p = root.querySelector<HTMLSelectElement>('#t-pre')!; p.value = 'invoice'; p.dispatchEvent(new Event('change')); };
  open(); expect(root.querySelector<HTMLElement>('#t-tab')!.hidden).toBe(true);
  root.querySelector<HTMLInputElement>('#i-sn')!.value = 'Mój serwis'; root.querySelector<HTMLButtonElement>('[data-x=go]')!.click();
  await vi.waitFor(() => expect(root.querySelector('#t-pre')).toBeNull());
  expect(root.querySelector('td[data-r="6"][data-c="0"]')!.textContent).toBe('Mój serwis');
  const cell = () => root.querySelector<HTMLElement>('td.c[data-r="3"][data-c="8"]')!;
  cell().dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0 }));
  cell().querySelector('.dl-b')!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0 }));
  const options = Array.from(root.querySelectorAll<HTMLButtonElement>('.dl-pop button')); expect(options.map((b) => b.textContent)).toEqual(['przelew', 'gotówka', 'karta']);
  options[1].click(); expect(cell().textContent).toContain('gotówka'); expect(root.querySelector('.dl-pop')).toBeNull();
  open(); expect(root.querySelector<HTMLInputElement>('#i-sn')!.value).toBe('Mój serwis');
});
