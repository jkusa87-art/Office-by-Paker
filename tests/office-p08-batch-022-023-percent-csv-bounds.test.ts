import { expect, it } from 'vitest';
import { formatValue } from '../src/sheets/format';
import { parseCsv, parseSeparated } from '../src/io/delimited';
import { importCsv } from '../src/sheets/csv';
import { MAX_COLS, MAX_ROWS } from '../src/sheets/model';

it('keeps the percent symbol in its actual format position', () => {
  expect(formatValue(0.125, '%0.0')).toBe('%12,5');
  expect(formatValue(0.125, '0.0" udział "%')).toBe('12,5 udział %');
  expect(formatValue(0.125, '"%"0.0%')).toBe('%12,5%');
  expect(formatValue(0.125, '0.0%')).toBe('12,5%');
  expect(formatValue(0.125, '0.0"%"')).toBe('0,1%');
});

it('stops delimited import at the first out-of-bounds field rather than parsing the rest of the file', () => {
  expect(parseCsv('A;B\nC;D', Infinity, 2, 2)).toEqual([['A','B'],['C','D']]);
  expect(() => parseSeparated('a\tb\tc\t"unfinished', '\t', Infinity, 2, 2)).toThrow(/zakres edytora/);
  expect(() => parseCsv('sep=;\nA;B\nC;D\nE;F\n"unfinished', Infinity, 2, 2)).toThrow(/zakres edytora/);
  expect(() => importCsv('x;'.repeat(MAX_COLS)+'x;"unfinished')).toThrow(/zakres edytora/);
  expect(() => importCsv('x\n'.repeat(MAX_ROWS+1)+'"unfinished','sheet',true)).toThrow(/zakres edytora/);
});
