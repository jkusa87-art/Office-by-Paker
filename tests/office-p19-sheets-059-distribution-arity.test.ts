import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
const calc=(f:string)=>{const wb=newWorkbook();setCell(wb.sheets[0],0,0,{f});return new Evaluator(wb).value(0,0,0);};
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
