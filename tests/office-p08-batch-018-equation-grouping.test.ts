import {it,expect} from 'vitest';
import {eqPlain} from '../src/writer/equation';

it('retains explicit grouping of compound operands in plain-text equations',()=>{
  expect(eqPlain('(a+b)/(c+d)')).toBe('(a+b)/(c+d)');
  expect(eqPlain('x^(n+1)')).toBe('x^(n+1)');
  expect(eqPlain('x_(i+1)')).toBe('x_(i+1)');
  expect(eqPlain('a/(b/c)')).toBe('a/(b/c)');
  expect(eqPlain('x^2/𝑦')).toBe('x^2/𝑦');
});

it('canonicalizes redundant OMML fraction script grouping but preserves nested scripts',()=>{
  expect(eqPlain('(𝑥^2)/𝑦')).toBe('𝑥^2/𝑦');
  expect(eqPlain('𝑥/(𝑦_i)')).toBe('𝑥/𝑦_i');
  expect(eqPlain('x^(a^b)')).toBe('x^(a^b)');
  expect(eqPlain('x_(a_b)')).toBe('x_(a_b)');
});

it('keeps literal unfinished operands and the legacy juxtaposed fraction spelling',()=>{
  expect(eqPlain('a/(bc')).toBe('a/(bc');
  expect(eqPlain('a/(b+c')).toBe('a/(b+c');
  expect(eqPlain('a/(bc)')).toBe('a/bc');
  expect(eqPlain('x^(ab)')).toBe('x^(ab)');
});
