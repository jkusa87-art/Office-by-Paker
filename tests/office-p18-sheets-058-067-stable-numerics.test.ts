import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';

const calc=(f:string)=>{
  const wb=newWorkbook();setCell(wb.sheets[0],0,5,{f});
  return new Evaluator(wb).value(0,0,5);
};
const relative=(actual:unknown,expected:number,tolerance=1e-10)=>{
  expect(typeof actual).toBe('number');
  expect(Math.abs((actual as number)/expected-1)<=tolerance).toBe(true);
};
it('P18-058 Z.TEST centers observations before rescaling and retains an explicitly known standard deviation',()=>{
  relative(calc('Z.TEST({1e16,10000000000000002,10000000000000004},1e16)'),0.0416322583317752);
  relative(calc('Z.TEST({1e16,10000000000000002,10000000000000004},1e16,2)'),0.0416322583317752);
  expect(calc('ZTEST({1,2,3},2)')).toBe(0.5);
  relative(calc('Z.TEST({0;0},5e-324,5e-324)'),0.9213503964748574);
  relative(calc('Z.TEST({5e-324;5e-324},0,5e-324)'),0.0786496035251426);
  expect(String(calc('Z.TEST({2,2},1)'))).toBe('#DZIEL/0!');
});
it('P18-059 paired T.TEST scales actual pair differences independently of observations',()=>{
  relative(calc('T.TEST({1e308,1e-300,3e-300},{1e308,0,0},2,1)'),0.2697032566597785);
  relative(calc('T.TEST({4,6,6},{3,5,3},2,1)'),0.1296117202215108);
  expect(String(calc('T.TEST({1,2},{1,2},2,1)'))).toBe('#DZIEL/0!');
});
it('P18-060 unpaired T.TEST evaluates mean differences around a common offset without rounding them away',()=>{
  relative(calc('T.TEST({1e16,10000000000000002},{10000000000000002,10000000000000004},2,2)'),0.2928932188134525);
  relative(calc('T.TEST({1e16,10000000000000002},{10000000000000002,10000000000000004},2,3)'),0.2928932188134525);
  relative(calc('T.TEST({0,2},{2,4},2,2)'),0.2928932188134525);
});
it('P18-061 CONFIDENCE.NORM retains a nonzero subnormal margin without intermediate underflow',()=>{
  expect(calc('CONFIDENCE.NORM(0.01,5e-324,4)')).toBe(Number.MIN_VALUE);
  relative(calc('CONFIDENCE(0.05,2.5,50)'),0.6929519121748395);
  expect(String(calc('CONFIDENCE.NORM(0,1,1)'))).toBe('#LICZBA!');
});
it('P18-062 EXPON.DIST density remains representable when the unscaled exponential underflows',()=>{
  relative(calc('EXPON.DIST(7.5e-306,1e308,FALSE)'),Math.exp(Math.log(1e308)-750));
  relative(calc('EXPONDIST(0.2,2,FALSE)'),2*Math.exp(-0.4));
  relative(calc('EXPON.DIST(0.2,2,TRUE)'),-Math.expm1(-0.4));
});
it('P18-063 IMPOWER computes finite components of a complex magnitude beyond binary64',()=>{
  const power=1.00001,log=power*(Math.log(1.4e308)+Math.LN2/2),angle=power*Math.PI/4;
  relative(calc('IMREAL(IMPOWER("1.4e308+1.4e308i",1.00001))'),Math.exp(log+Math.log(Math.cos(angle))));
  relative(calc('IMAGINARY(IMPOWER("1.4e308-1.4e308j",1.00001))'),-Math.exp(log+Math.log(Math.sin(angle))));
  expect(calc('IMPOWER("3+4i",0)')).toBe('1');
  expect(String(calc('IMPOWER("1e308+1e308i",2)'))).toBe('#LICZBA!');
});
it('P18-064 complex sine cosine and hyperbolic functions avoid overflow of a shared hyperbolic factor',()=>{
  const expected=Math.exp(710.6-Math.LN2+Math.log(Math.SQRT1_2));
  relative(calc('IMREAL(IMSIN("0.7853981633974483+710.6i"))'),expected);
  relative(calc('IMAGINARY(IMCOS("0.7853981633974483+710.6i"))'),-expected);
  relative(calc('IMREAL(IMSINH("710.6+0.7853981633974483i"))'),expected);
  relative(calc('IMAGINARY(IMCOSH("710.6+0.7853981633974483j"))'),expected);
  expect(calc('IMSIN(0)')).toBe('0');
  expect(String(calc('IMCOS("710.6i")'))).toBe('#LICZBA!');
});
it('P18-065 IMCSC and IMCSCH retain separately finite reciprocal components near a pole',()=>{
  relative(calc('IMREAL(IMCSC("3e-309+3e-309i"))'),1e308/0.6);
  relative(calc('IMAGINARY(IMCSCH("3e-309+3e-309j"))'),-1e308/0.6);
  expect(calc('IMSEC(0)')).toBe('1');
  expect(String(calc('IMCSCH(0)'))).toBe('#LICZBA!');
});
it('P18-066 CHISQ.TEST returns the zero right tail at a legitimately huge chi-square statistic',()=>{
  expect(calc('CHISQ.TEST({1e308,1},{1,1})')).toBe(0);
  expect(calc('CHITEST({2,2},{2,2})')).toBe(1);
  expect(String(calc('CHISQ.TEST({2,2},{0,1})'))).toBe('#DZIEL/0!');
});
it('P18-067 GAMMA.INV solves on the output scale when the unit-scale quantile underflows',()=>{
  relative(calc('GAMMA.INV(1e-200,0.5,1e200)'),Math.PI/4*1e-200,1e-8);
  relative(calc('GAMMAINV(0.5,1,2)'),2*Math.LN2);
  expect(calc('GAMMA.INV(0,2,1e300)')).toBe(0);
  expect(String(calc('GAMMA.INV(1,2,1)'))).toBe('#LICZBA!');
});
