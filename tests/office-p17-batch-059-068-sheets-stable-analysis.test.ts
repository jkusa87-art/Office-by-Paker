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
it('P17-059 PDURATION preserves small positive or negative log ratios between large nearby balances',()=>{
  expect(calc('PDURATION(1e-16,1e16,10000000000000002)')).toBeCloseTo(2,12);
  expect(calc('PDURATION(1e-16,10000000000000002,1e16)')).toBeCloseTo(-2,12);
  expect(calc('PDURATION(0.1,100,121)')).toBeCloseTo(2,12);
  expect(String(calc('PDURATION(0,1,2)'))).toBe('#LICZBA!');
});
it('P17-060 NPER does not erase small rates or overflow the sum of balances before division',()=>{
  expect(calc('NPER(1e-16,-100,100,0)')).toBeCloseTo(1,12);
  expect(calc('NPER(0,-1e308,1e308,1e308)')).toBe(2);
  expect(calc('NPER(0.1,0,-100,121)')).toBeCloseTo(2,12);
  expect(calc('NPER(0.05,-500,2000,0,1)')).toBeCloseTo(Math.log(525/425)/Math.log1p(0.05),12);
  expect(String(calc('NPER(-1,10,20,30)'))).toBe('#LICZBA!');
});
it('P17-061 XNPV restores finite discounted cash flows after discount-factor underflow and preserves near-zero-rate cancellation',()=>{
  relative(calc('XNPV(1e200,{-1e-101,1e300},{1,731})'),9e-101);
  relative(calc('XNPV(1e-17,{-1e20,1e20},{1,366})'),-1000);
  expect(calc('XNPV(0.1,{-100,121},{1,731})')).toBeCloseTo(0,12);
  expect(String(calc('XNPV(-1,{-1,2},{1,366})'))).toBe('#LICZBA!');
});
it('P17-062 MIRR uses logarithmic accumulation of financed costs and reinvested returns to avoid overflow of sums and ratios',()=>{
  expect(calc('MIRR({-1e308,1e308,1e308},0,0)')).toBeCloseTo(Math.SQRT2-1,12);
  relative(calc('MIRR({-1e-308,0,1e308},0,0)'),1e308);
  expect(calc('MIRR({-100,30,50,40},0.1,0.12)')).toBeCloseTo(((30*1.12**2+50*1.12+40)/100)**(1/3)-1,12);
  expect(String(calc('MIRR({1,2,3},0.1,0.1)'))).toBe('#DZIEL/0!');
  expect(String(calc('MIRR({-1,2},-1,0.1)'))).toBe('#LICZBA!');
});
it('P17-063 SKEW.P centers large nearby observations before scaling and is invariant to offset or scale',()=>{
  expect(calc('SKEW.P({10000000000000000,10000000000000002,10000000000000008})')).toBeCloseTo(0.5280049792181872,12);
  expect(calc('SKEW.P({0,2,8})')).toBeCloseTo(0.5280049792181872,12);
  expect(calc('SKEW.P({-1e308,0,1e308})')).toBeCloseTo(0,12);
  expect(String(calc('SKEW.P({1,1,1})'))).toBe('#DZIEL/0!');
});
it('P17-064 AVERAGEA retains the finite small remainder after cancellation without changing text/boolean coercion',()=>{
  expect(calc('AVERAGEA({1e308,1,-1e308})')).toBeCloseTo(1/3,12);
  expect(calc('AVERAGEA({1e308,1e308})')).toBe(1e308);
  expect(calc('AVERAGEA({1,TRUE,"ignored",3})')).toBeCloseTo(1.25,12);
});
it('P17-065 text-aware A variance/deviation aggregates preserve close differences at large offsets and population/sample rules',()=>{
  expect(calc('STDEVA({10000000000000000,10000000000000002})')).toBeCloseTo(Math.SQRT2,12);
  expect(calc('STDEVPA({10000000000000000,10000000000000002})')).toBeCloseTo(1,12);
  expect(calc('VARA({10000000000000000,10000000000000002})')).toBeCloseTo(2,12);
  expect(calc('VARPA({10000000000000000,10000000000000002})')).toBeCloseTo(1,12);
  expect(calc('VARPA({1,TRUE,"ignored",3})')).toBeCloseTo(1.1875,12);
  expect(String(calc('STDEVA({1})'))).toBe('#DZIEL/0!');
});
it('P17-066 IMSUM accumulates real and imaginary components independently and tolerates finite cancellation after overflow',()=>{
  expect(calc('IMSUM("1e308+1e308i","1e308+1e308i","-1e308-1e308i")')).toBe('1e+308+1e+308i');
  expect(calc('IMSUM("1e308+1e308j","1+j","-1e308-1e308j")')).toBe('1+j');
  expect(String(calc('IMSUM("1+i","1+j")'))).toBe('#ARG!');
  expect(String(calc('IMSUM("1e308i","1e308i")'))).toBe('#LICZBA!');
});
it('P17-067 IMTAN retains precision close to a real tangent pole with small imaginary parts',()=>{
  relative(calc('IMAGINARY(IMTAN("1.5707963267948966+0.00000001i"))'),100000000);
  relative(calc('IMREAL(IMTAN("1.5707963267948966+0.00000001i"))'),0.6123233995736767);
  relative(calc('IMAGINARY(IMTAN("1.5707963267948966-0.00000001i"))'),-100000000);
  expect(calc('IMAGINARY(IMTAN("1+500i"))')).toBe(1);
});
it('P17-068 paired sums of squares avoid intermediate overflow/underflow and round exceptional totals once',()=>{
  expect(calc('SUMX2MY2({1e200},{1e200})')).toBe(0);
  expect(calc('SUMX2MY2({1e200,1,3},{1,1e200,2})')).toBe(5);
  expect(calc('SUMX2PY2({1e-162,1e-162},{1e-162,1e-162})')).toBe(Number.MIN_VALUE);
  expect(calc('SUMXMY2({1e-162,1e-162,1e-162,1e-162},{0,0,0,0})')).toBe(Number.MIN_VALUE);
  expect(calc('SUMX2MY2({1,3},{2,2})')).toBe(2);
  expect(calc('SUMX2PY2({1,3},{2,2})')).toBe(18);
  expect(calc('SUMXMY2({1,3},{2,2})')).toBe(2);
  expect(String(calc('SUMXMY2({1e308},{-1e308})'))).toBe('#LICZBA!');
});
