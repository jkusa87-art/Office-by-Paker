import { it, expect } from 'vitest';
import { newSheet, key } from '../src/sheets/model';
import { Evaluator, isErr } from '../src/sheets/formula';
function run(f: string) {
  const sh = newSheet('Test');
  sh.cells[key(0,0)] = {v:2}; sh.cells[key(0,1)] = {v:3};
  sh.cells[key(1,0)] = {v:4}; sh.cells[key(1,1)] = {f:'1/0'};
  sh.cells[key(9,0)] = {f};
  const v = new Evaluator({sheets:[sh]}).value(0,9,0);
  return isErr(v) ? v.code : v;
}
it('P03-002 CODE propagates errors rather than returning the code of #', () => {
  expect(run('CODE("A")')).toBe(65); expect(run('CODE(NA())')).toBe('#N/D!');
  expect(run('CODE(1/0)')).toBe('#DZIEL/0!');
});
it('P03-003 TEXT propagates format argument errors', () => {
  expect(run('TEXT(2,NA())')).toBe('#N/D!'); expect(run('TEXT(2,1/0)')).toBe('#DZIEL/0!');
  expect(run('TEXT(2,"0")')).toBe('2');
});
it('P03-004 XOR propagates range and scalar errors', () => {
  expect(run('XOR(TRUE,FALSE)')).toBe(true);
  expect(run('XOR(TRUE,NA())')).toBe('#N/D!'); expect(run('XOR(A1:B2)')).toBe('#DZIEL/0!');
});
it('P03-005 SUMPRODUCT checks actual shape even for equal cell counts', () => {
  expect(run('SUMPRODUCT(A1:A2,A1:B1)')).toBe('#ARG!');
  expect(run('SUMPRODUCT(A1:A2,A1:A2)')).toBe(20);
});
it('P03-006 SUMPRODUCT propagates errors rather than hiding them as zeros', () => {
  expect(run('SUMPRODUCT(A1:A2,B1:B2)')).toBe('#DZIEL/0!');
  expect(run('SUMPRODUCT(NA(),0)')).toBe('#N/D!');
});
it('P03-007 ATAN2 rejects the origin', () => {
  expect(run('ATAN2(0,0)')).toBe('#DZIEL/0!');
  expect(run('ATAN2(0,1)')).toBeCloseTo(Math.PI/2);
});
it('P03-008 RANDBETWEEN respects integer bounds and rejects empty intervals', () => {
  expect(run('RANDBETWEEN(4,4)')).toBe(4);
  expect(run('RANDBETWEEN(5,2)')).toBe('#LICZBA!');
  expect(run('RANDBETWEEN(1.1,2.1)')).toBe(2);
  expect(run('RANDBETWEEN(1.1,1.9)')).toBe('#LICZBA!');
});
it('P03-009 NPV propagates errors in cashflows instead of silently omitting periods', () => {
  expect(run('NPV(0.1,A1:B2)')).toBe('#DZIEL/0!');
  expect(run('NPV(0.1,NA(),100)')).toBe('#N/D!');
  expect(run('NPV(0.1,100,100)')).toBeCloseTo(173.553719,5);
});
