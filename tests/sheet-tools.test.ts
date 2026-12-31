import { describe, expect, it } from 'vitest';
import { applyFilters } from '../src/sheets/autofilter';
import { Evaluator, mapRefs, shiftFormula } from '../src/sheets/formula';
import { newWorkbook, type Workbook } from '../src/sheets/model';
import { growTable, shiftExtras } from '../src/sheets/sheettools';
import { resolveStruct, structForFile, syncTables, tableToRange } from '../src/sheets/tables';
import { makeRule, extraLook } from '../src/sheets/extraRules';

function book(): Workbook {
  const wb = newWorkbook(), sh = wb.sheets[0];
  [['Q1', 'Cena [zł]'], ['a', 1], ['b', 2], ['c', 3]].forEach((row, r) => row.forEach((v, c) => { sh.cells[`${r},${c}`] = { v }; }));
  sh.tables = [{ r1: 0, c1: 0, r2: 3, c2: 1, name: 'Dane', cols: ['Q1', 'Cena [zł]'], filter: {} }];
  sh.cells['0,4'] = { f: "SUM(Dane[Cena '[zł']])*B2" }; return wb;
}
describe('Tabele Excela', () => {
  it('liczy kolumny, wiersz bieżący i nagłówki', () => {
    const wb = book(), sh = wb.sheets[0]; sh.cells['1,2'] = { f: "Dane[[#Ten wiersz];[Cena '[zł']]]" }; sh.cells['2,1'].f = undefined;
    expect(new Evaluator(wb).value(0, 0, 4)).toBe(6); expect(resolveStruct('Dane[#Nagłówki]', wb, 0, 9, 9)).toBe('A1:B1');
    expect(structForFile("[@[Cena '[zł']]]*2", sh, 1, 1)).toBe("Dane[[#This Row],[Cena '[zł']]]*2");
  });
  it('nazwa kolumny podobna do adresu nie jest przesuwana', () => {
    expect(shiftFormula('SUM(Dane[Q1])+A1', 1, 1)).toBe('SUM(Dane[Q1])+B2'); expect(mapRefs('[1]Ark!A1+[@Q1]', () => 'X')).toBe('[1]Ark!A1+[@Q1]');
  });
  it('zmiana nagłówka, wstawienie i usunięcie kolumny poprawiają formuły', () => {
    const wb = book(), sh = wb.sheets[0]; sh.cells['0,1'].v = 'Kwota'; syncTables(wb); expect(sh.cells['0,4'].f).toBe('SUM(Dane[Kwota])*B2');
    shiftExtras(wb, sh, 'col', 1, 1); expect(sh.tables![0]).toMatchObject({ c2: 2, cols: ['Q1', 'Kolumna', 'Kwota'] });
    shiftExtras(wb, sh, 'col', 2, -1); expect(sh.tables![0].cols).toEqual(['Q1', 'Kolumna']); expect(sh.cells['0,4'].f).toContain('#REF!');
  });
  it('rośnie po wpisie pod spodem i daje się zamienić na zakres', () => {
    const wb = book(), sh = wb.sheets[0]; sh.cells['4,1'] = { v: 4 }; growTable(sh, 4, 1); expect(sh.tables![0].r2).toBe(4);
    tableToRange(wb, sh, sh.tables![0]); expect(sh.tables).toBeUndefined(); expect(sh.cells['0,4'].f).toBe('SUM($B$2:$B$5)*B2');
  });
});
describe('Filtr i reguły', () => {
  it('łączy warunki kilku kolumn', () => {
    const sh = book().sheets[0], v = (r: number, c: number) => sh.cells[`${r},${c}`]?.v; sh.tables![0].filter = { 0: { vals: ['a', 'c'] }, 1: { cond: [{ op: 'gt', v: '1' }] } };
    expect(applyFilters(sh, v)).toBe(2); expect(Object.keys(sh.filterHidden!)).toEqual(['1', '2']);
  });
  it('koloruje według formuły i pokazuje pasek danych', () => {
    const wb = book(), sh = wb.sheets[0], g = { r1: 1, c1: 1, r2: 3, c2: 1 };
    sh.cfx = [makeRule(sh, g, { kind: 'expression', formula: '$B2>=2' }, { bg: '#ff0000' })]; sh.cfx.push(makeRule(sh, g, { kind: 'dataBar', color: '#638ec6' }, {}));
    const look = extraLook(sh, new Evaluator(wb), 0); expect(look(1, 1, 1).bg).toBeUndefined(); expect(look(2, 1, 2)).toMatchObject({ bg: '#ff0000', bar: { color: '#638ec6' } });
  });
});
