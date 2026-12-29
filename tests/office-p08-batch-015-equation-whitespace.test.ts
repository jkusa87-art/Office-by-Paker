import {it,expect} from 'vitest';
import {parseEq,eqHtml,eqPlain} from '../src/writer/equation';
it('P08-015 accepts ordinary spaces surrounding fractions and script operators',()=>{
 for(const [spaced,compact] of [['a / b','a/b'],['x ^ 2','x^2'],['a _ i ^ 2','a_i^2'],['(a + b) / sqrt(c)','(a+b)/sqrt(c)']]){
  expect(parseEq(spaced)).toEqual(parseEq(compact));
  expect(eqHtml(parseEq(spaced))).toBe(eqHtml(parseEq(compact)));
  expect(eqPlain(spaced)).toBe(eqPlain(compact));
 }
 expect(eqHtml(parseEq('a / b'))).toContain('eq-f');
 expect(eqHtml(parseEq('x ^ 2'))).toContain('<sup>');
 expect(eqHtml(parseEq('a _ i'))).toContain('<sub>');
});
it('ordinary separated symbols are not silently joined into new function names',()=>{
 expect(eqPlain('s i n')).toBe('sin');
 expect(parseEq('s i n')).not.toEqual(parseEq('sin'));
 expect(eqPlain('a b c')).toBe('abc');
});
