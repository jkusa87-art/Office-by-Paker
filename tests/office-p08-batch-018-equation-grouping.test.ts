import {it,expect} from 'vitest';
import {eqPlain} from '../src/writer/equation';

it('retains explicit grouping of compound operands in plain-text equations',()=>{
  expect(eqPlain('(a+b)/(c+d)')).toBe('(a+b)/(c+d)');
  expect(eqPlain('x^(n+1)')).toBe('x^(n+1)');
  expect(eqPlain('x_(i+1)')).toBe('x_(i+1)');
  expect(eqPlain('a/(b/c)')).toBe('a/(b/c)');
  expect(eqPlain('x^2/𝑦')).toBe('x^2/𝑦');
});
