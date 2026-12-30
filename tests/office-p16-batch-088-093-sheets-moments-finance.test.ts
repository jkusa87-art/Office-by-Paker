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
it('P16-088 DEVSQ computes squared deviations without losing finite results at extreme offsets or underflow',()=>{
  expect(calc('DEVSQ({1e308,1e308})')).toBe(0);
  expect(calc('DEVSQ({10000000000000000,10000000000000002})')).toBe(2);
  expect(calc('DEVSQ({1e-160,2e-160})')).toBe(5e-321);
  expect(calc('DEVSQ({1,3,5})')).toBe(8);
  expect(String(calc('DEVSQ({1e308,-1e308})'))).toBe('#LICZBA!');
});
it('P16-089 SKEW is dimensionless across large/small scales and close large-offset observations',()=>{
  expect(calc('SKEW({1e200,2e200,4e200})')).toBeCloseTo(0.9352195295828235,12);
  expect(calc('SKEW({1e-200,2e-200,5e-200})')).toBeCloseTo(1.2933427807333968,12);
  expect(calc('SKEW({10000000000000000,10000000000000002,10000000000000008})')).toBeCloseTo(1.2933427807333968,12);
  expect(calc('SKEW({-1e308,0,1e308})')).toBe(0);
  expect(String(calc('SKEW({1,1,1})'))).toBe('#DZIEL/0!');
  expect(String(calc('SKEW({1,2})'))).toBe('#DZIEL/0!');
});
it('P16-090 KURT preserves excess kurtosis with sample correction and scale invariance',()=>{
  expect(calc('KURT({1e200,2e200,3e200,5e200})')).toBeCloseTo(0.3428571428571434,12);
  expect(calc('KURT({1e-200,2e-200,3e-200,5e-200})')).toBeCloseTo(0.3428571428571434,12);
  expect(calc('KURT({1,2,3,5})')).toBeCloseTo(0.3428571428571434,12);
  expect(String(calc('KURT({1,1,1,1})'))).toBe('#DZIEL/0!');
  expect(String(calc('KURT({1,2,3})'))).toBe('#DZIEL/0!');
});
it('P16-091 STANDARDIZE protects finite standardized scores when the raw subtraction overflows and rejects wrong arity',()=>{
  expect(calc('STANDARDIZE(1e308,-1e308,1e308)')).toBe(2);
  expect(calc('STANDARDIZE(-1e308,1e308,1e308)')).toBe(-2);
  expect(calc('STANDARDIZE(10000000000000002,10000000000000000,1)')).toBe(2);
  expect(calc('STANDARDIZE(12,10,2)')).toBe(1);
  expect(String(calc('STANDARDIZE(12,10,2,9)'))).toBe('#ARG!');
  expect(String(calc('STANDARDIZE(12,10)'))).toBe('#ARG!');
  expect(String(calc('STANDARDIZE(1,0,0)'))).toBe('#LICZBA!');
});
it('P16-092 NPV compensates cancellation, tiny rates and overflow/underflow of intermediate discount powers',()=>{
  expect(calc('NPV(0,{1e308,1e308,-1e308})')).toBe(1e308);
  expect(calc('NPV(0,{1e16,1,-1e16})')).toBe(1);
  expect(calc('NPV(1e-18,{1e18,-1e18})')).toBeCloseTo(1,12);
  relative(calc('NPV(1e200,{0,1e308})'),1e-92);
  relative(calc('NPV(1e108,{0,0,1e308})'),1e-16);
  relative(calc('NPV(-0.9999999999999999,{'+Array(19).fill('0').join(',')+',1e-308})'),1.2353653155963783e11,1e-10);
  expect(calc('NPV(0.1,110,121)')).toBeCloseTo(200,12);
  expect(calc('NPV(-2,{10,20,30})')).toBe(-20);
  expect(String(calc('NPV(-1,5)'))).toBe('#DZIEL/0!');
  expect(String(calc('NPV(0,{1e308,1e308})'))).toBe('#LICZBA!');
});
it('P16-093 RRI retains tiny equivalent rates and finite returns for extreme future/present ratios',()=>{
  relative(calc('RRI(1e16,1,2)'),6.931471805599453e-17);
  expect(calc('RRI(1000,1e-300,1e300)')).toBeCloseTo(2.9810717055349727,12);
  expect(calc('RRI(8,1000,2000)')).toBeCloseTo(0.09050773266525768,12);
  expect(calc('RRI(10,100,100)')).toBe(0);
  expect(calc('RRI(1,100,0)')).toBe(-1);
  expect(String(calc('RRI(1,1e308,-1e-308)'))).toBe('#LICZBA!');
});
