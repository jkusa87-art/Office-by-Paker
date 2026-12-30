import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';

const calc=(f:string)=>{
  const wb=newWorkbook();setCell(wb.sheets[0],0,5,{f});
  return new Evaluator(wb).value(0,0,5);
};
const relative=(actual:unknown,expected:number,tolerance=1e-12)=>{
  expect(typeof actual).toBe('number');
  expect(Math.abs((actual as number)/expected-1)<=tolerance).toBe(true);
};
it('P17-069 WEIBULL.DIST resolves nearby large scale and input without losing the log ratio',()=>{
  expect(calc('WEIBULL.DIST(10000000000000002,1e16,1e16,TRUE)')).toBeCloseTo(-Math.expm1(-Math.exp(2)),12);
  expect(calc('WEIBULL.DIST(9999999999999998,1e16,1e16,FALSE)')).toBeCloseTo(Math.exp(-2-Math.exp(-2)),12);
  expect(calc('WEIBULL.DIST(2,3,4,TRUE)')).toBeCloseTo(-Math.expm1(-0.125),12);
});
it('P17-070 IMDIV retains representable real and imaginary values when the unscaled quotient overflows',()=>{
  relative(calc('IMREAL(IMDIV("1e308+1e308i","0.9+0.9i"))'),1e308/0.9);
  expect(calc('IMAGINARY(IMDIV("1e308+1e308i","0.9+0.9i"))')).toBe(0);
  relative(calc('IMAGINARY(IMDIV("1e308+1e308j","0.9-0.9j"))'),1e308/0.9);
  expect(calc('IMDIV("3+4i","1-i")')).toBe('-0.5+3.5i');
  expect(String(calc('IMDIV(1,0)'))).toBe('#LICZBA!');
});
it('P17-071 IMEXP evaluates the two components even when their shared magnitude is too large',()=>{
  const expected=Math.exp(710-Math.LN2/2);
  relative(calc('IMREAL(IMEXP("710+0.7853981633974483i"))'),expected);
  relative(calc('IMAGINARY(IMEXP("710-0.7853981633974483i"))'),-expected);
  expect(calc('IMEXP(0)')).toBe('1');
  expect(String(calc('IMEXP("711+i")'))).toBe('#LICZBA!');
});
it('P17-072 NORM.INV cancels the scale-proportional overflow before recombining with mean',()=>{
  relative(calc('NORM.INV(0.9772498680518208,-1e308,1e308)'),1e308);
  relative(calc('NORMINV(0.02275013194817921,1e308,1e308)'),-1e308);
  expect(calc('NORM.INV(0.5,20,2)')).toBe(20);
  expect(String(calc('NORM.INV(1,0,1)'))).toBe('#LICZBA!');
});
it('P17-073 SERIESSUM preserves finite coefficients times overflowing or underflowing powers and rejects invalid powers',()=>{
  relative(calc('SERIESSUM(1e200,2,1,{1e-300})'),1e100);
  relative(calc('SERIESSUM(1e-200,2,1,{1e300})'),1e-100);
  relative(calc('SERIESSUM(-1e100,5,1,{1e-300})'),-1e200);
  expect(calc('SERIESSUM(2,0,1,{1,2,3})')).toBe(17);
  expect(String(calc('SERIESSUM(-1,0.5,1,{1})'))).toBe('#LICZBA!');
});
