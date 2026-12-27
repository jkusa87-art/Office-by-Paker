import { it, expect } from 'vitest';
import { newSheet, key } from '../src/sheets/model';
import { Evaluator, isErr } from '../src/sheets/formula';

function run(f: string) {
  const sh = newSheet('Test');
  sh.cells[key(0,0)] = {f};
  const v = new Evaluator({sheets:[sh]}).value(0,0,0);
  return isErr(v) ? v.code : v;
}
it('P03-029 POWER propagates nonfinite results as errors inside expressions', () => {
  expect(run('IFERROR(POWER(-1,0.5),7)')).toBe(7);
  expect(run('IFERROR(POWER(10,400),8)')).toBe(8);
  expect(run('POWER(2,3)')).toBe(8);
  expect(run('POWER(2)')).toBe('#ARG!');
});
it('P03-030 DATE uses the documented year offset, validates year and arguments', () => {
  expect(run('DATE(108,1,2)')).toBe(run('DATE(2008,1,2)'));
  expect(run('DATE(2024,14,2)')).toBe(run('DATE(2025,2,2)'));
  expect(run('DATE(-1,1,1)')).toBe('#LICZBA!');
  expect(run('DATE(10000,1,1)')).toBe('#LICZBA!');
  expect(run('DATE(2024,1)')).toBe('#ARG!');
});
it('P03-031 EDATE and EOMONTH truncate the offset before month arithmetic', () => {
  expect(run('EDATE(DATE(2024,3,31),-0.5)')).toBe(run('DATE(2024,3,31)'));
  expect(run('EDATE(DATE(2024,3,31),-1.5)')).toBe(run('DATE(2024,2,29)'));
  expect(run('EOMONTH(DATE(2024,3,10),-0.5)')).toBe(run('DATE(2024,3,31)'));
});
it('P03-032 TIME does not produce negative time and respects input limits', () => {
  expect(run('TIME(-1,0,0)')).toBe('#LICZBA!');
  expect(run('TIME(32768,0,0)')).toBe('#LICZBA!');
  expect(run('TIME(27,0,0)')).toBe(0.125);
  expect(run('TIME(0,750,0)')).toBeCloseTo(0.5208333333333334);
  expect(run('TIME(1,2)')).toBe('#ARG!');
});
it('P03-033 VALUE rejects nonnumeric JavaScript literals and blank strings', () => {
  expect(run('VALUE("")')).toBe('#ARG!');
  expect(run('VALUE("0x10")')).toBe('#ARG!');
  expect(run('VALUE("%")')).toBe('#ARG!');
  expect(run('IFERROR(VALUE("1e400"),9)')).toBe(9);
  expect(run('VALUE("12,5%")')).toBe(0.125);
  expect(run('VALUE("1e2")')).toBe(100);
});
it('P03-034 REPLACE enforces the spreadsheet cell text limit', () => {
  expect(run('REPLACE("ab",2,0,REPT("x",32766))')).toBe('#ARG!');
  expect(run('LEN(REPLACE("ab",2,0,REPT("x",32765)))')).toBe(32767);
  expect(run('REPLACE("abcdef",3,2,"X")')).toBe('abXef');
});
