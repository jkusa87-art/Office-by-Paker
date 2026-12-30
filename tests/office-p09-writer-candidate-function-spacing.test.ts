import {it,expect} from 'vitest';
import {parseEq,eqHtml} from '../src/writer/equation';
it('pasted whitespace before a square-root argument and around math operators stays structural',()=>{
  const compact='sqrt(a+b)/x^2';
  for(const spaced of ['sqrt (a+b)/x^2','sqrt\t(a+b)\u00a0/\t x^\n2','sqrt\u2009(a+b)/x^2']){
    expect(parseEq(spaced)).toEqual(parseEq(compact));
    expect(eqHtml(parseEq(spaced))).toContain('eq-r');
  }
  expect(eqHtml(parseEq('sqrt x'))).not.toContain('eq-r');
  expect(parseEq('s q r t (x)')).not.toEqual(parseEq('sqrt(x)'));
});
