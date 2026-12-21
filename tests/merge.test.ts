import { describe, it, expect } from 'vitest';
import { importCsv } from '../src/sheets/csv';
import { mergeSheets } from '../src/sheets/merge';
import { getCell, usedRange } from '../src/sheets/model';
describe('scalanie plików', () => {
  it('skleja po nagłówkach i dodaje kolumnę Plik', () => {
    const a = importCsv('imie,wiek\nAla,30\nOla,25');
    const b = importCsv('wiek,miasto,imie\n40,Kraków,Jan\n,,\n');
    const m = mergeSheets([{ name: 'a', sheet: a }, { name: 'b', sheet: b }]);
    expect(usedRange(m)).toEqual({ rows: 4, cols: 4 });
    expect(getCell(m, 0, 3)?.v).toBe('miasto');
    expect(getCell(m, 3, 0)?.v).toBe('b');
    expect(getCell(m, 3, 1)?.v).toBe('Jan');
    expect(getCell(m, 3, 2)?.v).toBe(40);
    expect(getCell(m, 1, 2)?.v).toBe(30);
  });
});

it('matches duplicate headings by occurrence and reserves generated column names', () => {
  const a = importCsv('Plik;Cena;CENA;Kolumna 5;;Cena (2)\na;1;2;x;y;3');
  const b = importCsv('Cena;Plik;cena\n4;b;5');
  const result = mergeSheets([{name:'001',sheet:a},{name:'42',sheet:b}]);
  const values = (r:number) => Array.from({length:7},(_,c)=>getCell(result,r,c)?.v);
  expect(values(0)).toEqual(['Plik','Plik (2)','Cena','CENA (2)','Kolumna 5','Kolumna 5 (2)','Cena (2) (2)']);
  expect(values(1)).toEqual(['001','a',1,2,'x','y',3]);
  expect(values(2).slice(0,4)).toEqual(['42','b',4,5]);
});

it('preserves typed cells, formatting, notes and dimensions without activating formulas', () => {
  const sheet = importCsv('Kwota;Kod;Data;Tak;Wzór\n1;12345678901234567890;45000;0;0');
  sheet.cells['1,0'] = {v:' 1,20 ',note:'netto'};
  sheet.cells['1,2'].s = {fmt:'dd.mm.yyyy',bg:'#aabbcc'};
  sheet.cells['1,3'] = {v:false};
  sheet.cells['1,4'] = {f:'A2+1'};
  sheet.rowH = {1:55};
  sheet.colW[2] = 180;
  const m = mergeSheets([{name:'2026',sheet}]);
  expect(m.cells['1,0'].v).toBe('2026');
  expect(m.cells['1,1']).toMatchObject({v:' 1,20 ',note:'netto'});
  expect(m.cells['1,2'].v).toBe('12345678901234567890');
  expect(m.cells['1,3']).toMatchObject({v:45000,s:{fmt:'dd.mm.yyyy',bg:'#aabbcc'}});
  expect(m.cells['1,3'].s).not.toBe(sheet.cells['1,2'].s);
  expect(m.cells['1,4'].v).toBe(false);
  expect(m.cells['1,5']).toEqual({v:'=A2+1'});
  expect(m.rowH?.[1]).toBe(55);
  expect(m.colW[3]).toBe(180);
});

it('keeps note-only rows and sorts sparse rows while matching Unicode headings', () => {
  const a = importCsv('Ilość  sztuk\nA');
  const b = importCsv('Ilość\u00a0sztuk'.normalize('NFD'));
  b.cells['1048575,0'] = {v:'last'};
  b.cells['100,0'] = {note:'uwaga'};
  b.cells['2,0'] = {s:{b:true}};
  const m = mergeSheets([{name:'a',sheet:a},{name:'b',sheet:b}]);
  expect(usedRange(m)).toEqual({rows:4,cols:2});
  expect(m.cells['2,1'].note).toBe('uwaga');
  expect(m.cells['3,1'].v).toBe('last');
});

it('rejects a merge outside the spreadsheet grid', () => {
  const sheet = importCsv('A');
  sheet.cells['1,16383'] = {v:1};
  expect(() => mergeSheets([{name:'a',sheet}])).toThrow(/kolumn/);
});

it('matches a real heading independently of earlier anonymous columns', () => {
  const a = importCsv(';Kolumna 1\nx;y');
  const b = importCsv('Kolumna 1\nz');
  const merged = mergeSheets([{name:'a',sheet:a},{name:'b',sheet:b}]);
  expect(merged.cells['2,2'].v).toBe('z');
  expect(usedRange(merged).cols).toBe(3);
});
