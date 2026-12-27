import { it, expect } from 'vitest';
import { newSheet, key } from '../src/sheets/model';
import { Evaluator, isErr } from '../src/sheets/formula';
function run(f: string) {
  const sh = newSheet('Test');
  sh.cells[key(0,0)] = {v:2}; sh.cells[key(1,0)] = {v:4};
  sh.cells[key(2,0)] = {f:'1/0'};
  sh.cells[key(0,1)] = {f:'""'};
  sh.cells[key(1,1)] = {f:'C2'};
  sh.cells[key(9,0)] = {f};
  const v = new Evaluator({sheets:[sh]}).value(0,9,0);
  return isErr(v) ? v.code : v;
}
it('P03-010 GCD and LCM propagate calculation errors', () => {
  expect(run('GCD(A1:A3)')).toBe('#DZIEL/0!');
  expect(run('LCM(2,NA())')).toBe('#N/D!');
  expect(run('GCD(12,18)')).toBe(6); expect(run('LCM(4,6)')).toBe(12);
});
it('P03-011 LARGE and SMALL do not omit errors in a data range', () => {
  expect(run('LARGE(A1:A3,1)')).toBe('#DZIEL/0!'); expect(run('SMALL(A1:A3,1)')).toBe('#DZIEL/0!');
  expect(run('LARGE(A1:A2,1)')).toBe(4); expect(run('SMALL(A1:A2,1)')).toBe(2);
});
it('P03-012 RANK propagates reference and order errors', () => {
  expect(run('RANK(2,A1:A3)')).toBe('#DZIEL/0!'); expect(run('RANK(2,A1:A2,NA())')).toBe('#N/D!');
  expect(run('RANK(2,A1:A2,1)')).toBe(1);
});
it('P03-013 MODE considers all numeric arguments and propagates errors', () => {
  expect(run('MODE(2,2,3)')).toBe(2); expect(run('MODE(A1:A3,2)')).toBe('#DZIEL/0!');
  expect(run('MODE(A1:A2,NA())')).toBe('#N/D!');
});
it('P03-014 PERCENTILE and QUARTILE preserve errors in the range', () => {
  expect(run('PERCENTILE(A1:A3,0.5)')).toBe('#DZIEL/0!'); expect(run('QUARTILE(A1:A3,2)')).toBe('#DZIEL/0!');
  expect(run('PERCENTILE(A1:A2,0.5)')).toBe(3); expect(run('QUARTILE(A1:A2,2)')).toBe(3);
});
it('P03-015 MATCH preserves an error in the lookup value', () => {
  expect(run('MATCH(1/0,A1:A2,0)')).toBe('#DZIEL/0!'); expect(run('MATCH(NA(),A1:A2,1)')).toBe('#N/D!');
  expect(run('MATCH(4,A1:A2,0)')).toBe(2);
});
it('P03-016 ISBLANK distinguishes empty cells from empty text and formulas', () => {
  expect(run('ISBLANK(C2)')).toBe(true); expect(run('ISBLANK(B1)')).toBe(false);
  expect(run('ISBLANK(B2)')).toBe(false); expect(run('ISBLANK("")')).toBe(false);
});
it('P03-017 IFS rejects incomplete condition/result pairs', () => {
  expect(run('IFS(TRUE,1,FALSE)')).toBe('#ARG!'); expect(run('IFS()')).toBe('#ARG!');
  expect(run('IFS(FALSE,1,TRUE,2)')).toBe(2);
});
