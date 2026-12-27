import { it, expect } from 'vitest';
import { newSheet, key } from '../src/sheets/model';
import { Evaluator, isErr } from '../src/sheets/formula';
function run(f: string) {
  const sh = newSheet('Test');
  sh.cells[key(0,0)] = {v:2}; sh.cells[key(1,0)] = {v:4};
  sh.cells[key(2,0)] = {v:'12'}; sh.cells[key(3,0)] = {v:true};
  sh.cells[key(4,0)] = {f:'""'};
  sh.cells[key(9,0)] = {f};
  const v = new Evaluator({sheets:[sh]}).value(0,9,0);
  return isErr(v) ? v.code : v;
}
it('P03-018 COUNTA counts empty text produced by a formula', () => {
  expect(run('COUNTA(A1:A6)')).toBe(5);
  expect(run('COUNTA("",NA())')).toBe(2);
  expect(run('COUNTBLANK(A5:A6)')).toBe(2);
});
it('P03-019 COUNT excludes text and logical references but counts direct arguments', () => {
  expect(run('COUNT(A3,A4,A1,A6)')).toBe(1);
  expect(run('COUNT(A1:A6)')).toBe(2);
  expect(run('COUNT("12",TRUE,2,NA())')).toBe(3);
});
it('P03-020 CHOOSE truncates fractional index and preserves selected ranges', () => {
  expect(run('CHOOSE(1.9,10,20)')).toBe(10);
  expect(run('SUM(CHOOSE(2,1,A1:A2))')).toBe(6);
  expect(run('CHOOSE(0,10,20)')).toBe('#ARG!');
  expect(run('CHOOSE(1,10,NA())')).toBe(10);
});
it('P03-021 SWITCH preserves comparison errors and requires a complete first pair', () => {
  expect(run('SWITCH(1,NA(),10,99)')).toBe('#N/D!');
  expect(run('SWITCH(1,2)')).toBe('#ARG!');
  expect(run('SWITCH(1,1,7,9)')).toBe(7);
  expect(run('SWITCH(2,1,7,9)')).toBe(9);
});
it('P03-022 DATEDIF propagates errors in unit and checks argument count', () => {
  expect(run('DATEDIF(45000,45010,NA())')).toBe('#N/D!');
  expect(run('DATEDIF(45000,45010,"D")')).toBe(10);
  expect(run('DATEDIF(45000,45010)')).toBe('#ARG!');
});
it('P03-023 MAKEARRAY validates dimensions, lambda arity and preserves dimension errors', () => {
  expect(run('MAKEARRAY(NA(),2,LAMBDA(rr,cc,rr+cc))')).toBe('#N/D!');
  expect(run('MAKEARRAY(1.5,2,LAMBDA(rr,cc,rr+cc))')).toBe('#ARG!');
  expect(run('MAKEARRAY(2,2,LAMBDA(rr,rr))')).toBe('#ARG!');
  expect(run('MAKEARRAY(2,2,LAMBDA(rr,cc,rr+cc))')).toBe(2);
});
