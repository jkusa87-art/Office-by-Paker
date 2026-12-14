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
