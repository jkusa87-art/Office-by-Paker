import { describe, it, expect } from 'vitest';
import { writeFileSync, mkdirSync } from 'node:fs';
import { Workbook, key, newSheet, parseInput } from '../src/sheets/model';
import { Evaluator, shiftFormula, normalizeFormula } from '../src/sheets/formula';
import { formatValue } from '../src/sheets/format';
import { exportXlsx, importXlsx } from '../src/sheets/xlsx';
import { exportOds, importOds, excelToOdf, odfToExcel } from '../src/sheets/ods';
import { exportCsv, importCsv } from '../src/sheets/csv';

function sample(): Workbook {
  const s = newSheet('Dane'); const s2 = newSheet('Suma całkowita');
  const set = (r: number, c: number, text: string, style?: any) => { const cell = parseInput(text); if (cell) { if (style) cell.s = { ...cell.s, ...style }; s.cells[key(r, c)] = cell; } };
  set(0, 0, 'Towar', { b: true, bg: '#eeeeee' }); set(0, 1, 'Ilość', { b: true }); set(0, 2, 'Cena', { b: true }); set(0, 3, 'Wartość', { b: true, align: 'right' });
  const rows: [string, number, number][] = [['Jabłka', 3, 2.5], ['Gruszki', 5, 3.2], ['Śliwki', 10, 1.99]];
  rows.forEach(([n, q, p], i) => {
    set(i + 1, 0, n); set(i + 1, 1, String(q)); set(i + 1, 2, String(p), { fmt: '#,##0.00 "zł"' }); set(i + 1, 3, `=B${i + 2}*C${i + 2}`, { fmt: '#,##0.00 "zł"' });
  });
  set(4, 0, 'Razem', { b: true, color: '#ff0000' }); set(4, 3, '=SUM(D2:D4)', { b: true, fmt: '#,##0.00 "zł"' });
  set(5, 0, 'Udział'); set(5, 3, '=D2/D5', { fmt: '0.0%' });
  set(6, 0, 'Tekst'); set(6, 1, '=IF(D5>50,"dużo","mało")&" ("&LEN(A2)&")"');
  set(7, 0, 'Odwołanie'); set(7, 1, "='Suma całkowita'!A1+1");
  s.merges.push({ r1: 9, c1: 0, r2: 9, c2: 2 }); set(9, 0, 'Scalona komórka', { align: 'center' });
  s.colW[0] = 120;
  s2.cells[key(0, 0)] = { v: 41 };
  return { sheets: [s, s2] };
}
const ev = (wb: Workbook, si: number, r: number, c: number) => new Evaluator(wb).value(si, r, c);

describe('formuły', () => {
  it('podstawowe obliczenia i funkcje', () => {
    const wb = sample();
    expect(ev(wb, 0, 1, 3)).toBe(7.5);
    expect(ev(wb, 0, 4, 3)).toBeCloseTo(7.5 + 16 + 19.9);
    expect(ev(wb, 0, 6, 1)).toBe('dużo (6)'.replace('dużo', ev(wb, 0, 4, 3) as number > 50 ? 'dużo' : 'mało'));
    expect(ev(wb, 0, 7, 1)).toBe(42);
  });
  it('polskie nazwy, priorytety i błędy', () => {
    const wb = { sheets: [newSheet('A')] } as Workbook;
    const put = (a: string, f: string) => { wb.sheets[0].cells[a] = { f }; };
    put('0,0', '2+3*4'); put('1,0', '-2^2'); put('2,0', 'SUMA(1;2;3)'); put('3,0', '1/0'); put('4,0', 'JEŻELI(A1>10;"tak";"nie")');
    put('5,0', 'ŚREDNIA(A1:A3)'); put('6,0', 'A8'); put('7,0', 'A7'); put('8,0', 'COUNTIF(A1:A3,">3")'); put('9,0', '50%*2');
    const e = new Evaluator(wb);
    expect(e.value(0, 0, 0)).toBe(14); expect(e.value(0, 1, 0)).toBe(4); expect(e.value(0, 2, 0)).toBe(6);
    expect(String(e.value(0, 3, 0))).toBe('#DZIEL/0!'); expect(e.value(0, 4, 0)).toBe('tak');
    expect(e.value(0, 5, 0)).toBeCloseTo(8); expect(String(e.value(0, 6, 0))).toBe('#CYKL!');
    expect(e.value(0, 8, 0)).toBe(3); expect(e.value(0, 9, 0)).toBe(1);
  });
  it('normalizacja polskich formuł', () => {
    expect(normalizeFormula('suma(A1;B2)+JEŻELI(A1>1;"a;b";PRAWDA)')).toBe('SUM(A1,B2)+IF(A1>1,"a;b",TRUE)');
  });
  it('przesuwanie referencji i format', () => {
    expect(shiftFormula('SUM(A1:B2)+$C$3+Arkusz2!D4', 1, 1)).toBe('SUM(B2:C3)+$C$3+Arkusz2!E5');
    expect(formatValue(1234.5, '#,##0.00 "zł"')).toBe('1 234,50 zł');
    expect(formatValue(0.256, '0.0%')).toBe('25,6%');
    expect(formatValue(45000, 'dd.mm.yyyy')).toBe('15.03.2023');
    expect(formatValue(1 / 3)).toBe('0,3333333333');
    expect(excelToOdf("SUM(A1:B2)+'Suma całkowita'!C3")).toBe("of:=SUM([.A1:.B2])+[$'Suma całkowita'.C3]");
    expect(odfToExcel("of:=SUM([.A1:.B2];[$Dane.C3])")).toBe('SUM(A1:B2,Dane!C3)');
  });
});

describe('round-trip plików', () => {
  const check = (wb: Workbook) => {
    const d = wb.sheets[0], e = new Evaluator(wb);
    expect(wb.sheets.map((s) => s.name)).toEqual(['Dane', 'Suma całkowita']);
    expect(d.cells[key(0, 0)].v).toBe('Towar'); expect(d.cells[key(0, 0)].s?.b).toBe(true); expect(d.cells[key(0, 0)].s?.bg).toBe('#eeeeee');
    expect(d.cells[key(4, 0)].s?.color).toBe('#ff0000');
    expect(d.cells[key(1, 3)].f).toBe('B2*C2'); expect(d.cells[key(1, 2)].s?.fmt).toContain('zł');
    expect(e.value(0, 4, 3)).toBeCloseTo(43.4); expect(d.cells[key(5, 3)].s?.fmt).toContain('%');
    expect(d.cells[key(7, 1)].f).toContain('Suma całkowita'); expect(e.value(0, 7, 1)).toBe(42);
    expect(d.merges).toEqual([{ r1: 9, c1: 0, r2: 9, c2: 2 }]);
    expect(d.cells[key(3, 0)].v).toBe('Śliwki');
  };
  it('XLSX', async () => { const b = await exportXlsx(sample()); mkdirSync('/tmp/obp', { recursive: true }); writeFileSync('/tmp/obp/test.xlsx', b); check(await importXlsx(b)); });
  it('ODS', async () => { const b = await exportOds(sample()); writeFileSync('/tmp/obp/test.ods', b); check(await importOds(b)); });
  it('CSV', () => { const csv = exportCsv(sample(), 0); const s = importCsv(csv); expect(s.cells[key(1, 0)].v).toBe('Jabłka'); expect(csv).toContain('Razem'); });
});
