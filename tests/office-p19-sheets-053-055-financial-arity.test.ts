import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
const calc=(f:string)=>{const wb=newWorkbook();setCell(wb.sheets[0],0,0,{f});return new Evaluator(wb).value(0,0,0);};
it('P19-053 DELTA and GESTEP require a value, allow the optional zero threshold, and reject surplus arguments',()=>{
 for(const name of ['DELTA','GESTEP']){
  expect(String(calc(name+'()'))).toBe('#ARG!');
  expect(String(calc(name+'(1,2,3)'))).toBe('#ARG!');
  expect(String(calc(name+'(1/0)'))).toBe('#DZIEL/0!');
 }
 expect(calc('DELTA(0)')).toBe(1);expect(calc('DELTA(2,2)')).toBe(1);
 expect(calc('GESTEP(-1)')).toBe(0);expect(calc('GESTEP(3,2)')).toBe(1);
});
it('P19-054 EFFECT and NOMINAL do not silently ignore surplus financial inputs',()=>{
 for(const name of ['EFFECT','NOMINAL']){
  expect(String(calc(name+'(0.1)'))).toBe('#ARG!');
  expect(String(calc(name+'(0.1,4,99)'))).toBe('#ARG!');
  expect(String(calc(name+'(1/0,4)'))).toBe('#DZIEL/0!');
 }
 expect(calc('EFFECT(0.1,4)')).toBeCloseTo(1.025**4-1,12);
 expect(calc('NOMINAL(0.1,4)')).toBeCloseTo(4*(1.1**0.25-1),12);
});
it('P19-055 depreciation requires complete SLN and SYD arguments and rejects surplus inputs',()=>{
 for(const input of ['SLN(100,10)','SLN(100,10,5,8)','SYD(100,10,5)','SYD(100,10,5,1,8)'])expect(String(calc(input))).toBe('#ARG!');
 expect(calc('SLN(100,10,5)')).toBe(18);
 expect(calc('SYD(100,10,5,1)')).toBe(30);
 expect(String(calc('SLN(100,1/0,5)'))).toBe('#DZIEL/0!');
});
