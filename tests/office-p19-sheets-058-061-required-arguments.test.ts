import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
const calc=(f:string)=>{const wb=newWorkbook();setCell(wb.sheets[0],0,0,{f});return new Evaluator(wb).value(0,0,0);};
it('P19-058 parity predicates reject absent and surplus inputs',()=>{
 for(const name of ['ISEVEN','ISODD']){
  expect(String(calc(name+'()'))).toBe('#ARG!');
  expect(String(calc(name+'(2,3)'))).toBe('#ARG!');
  expect(String(calc(name+'(1/0)'))).toBe('#DZIEL/0!');
 }
 expect(calc('ISEVEN(-2.8)')).toBe(true);
 expect(calc('ISODD(-3.8)')).toBe(true);
});
it('P19-059 distribution and Fisher functions require one input rather than silently computing at zero',()=>{
 for(const name of ['FISHER','FISHERINV','PHI','GAUSS']){
  expect(String(calc(name+'()'))).toBe('#ARG!');
  expect(String(calc(name+'(0,1)'))).toBe('#ARG!');
  expect(String(calc(name+'(1/0)'))).toBe('#DZIEL/0!');
 }
 expect(calc('FISHER(0.5)')).toBeCloseTo(Math.atanh(0.5));
 expect(calc('FISHERINV(0.5)')).toBeCloseTo(Math.tanh(0.5));
 expect(calc('PHI(0)')).toBeCloseTo(1/Math.sqrt(2*Math.PI));
 expect(calc('GAUSS(0)')).toBe(0);
});
it('P19-060 loan and annuity calculations reject omitted required positions',()=>{
 for(const name of ['PMT','FV','PV']){
  for(const a of ['(,10,100)','(0,,100)','(0,10,,0)'])expect(String(calc(name+a))).toBe('#ARG!');
 }
 expect(calc('PMT(0,10,100)')).toBe(-10);
 expect(calc('FV(0,10,100)')).toBe(-1000);
 expect(calc('PV(0,10,100)')).toBe(-1000);
});
it('P19-061 NPV requires both the rate and first value; valid zero rates remain valid',()=>{
 expect(String(calc('NPV(,100)'))).toBe('#ARG!');
 expect(String(calc('NPV(0,,100)'))).toBe('#ARG!');
 expect(calc('NPV(0,100,200)')).toBe(300);
 expect(calc('NPV(0.1,110,121)')).toBeCloseTo(200,10);
 expect(String(calc('NPV(1/0,100)'))).toBe('#DZIEL/0!');
});
