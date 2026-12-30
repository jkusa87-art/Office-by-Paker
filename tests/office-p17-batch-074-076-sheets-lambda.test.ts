import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator,xlLet,externalErrorCode,internalErrorCode} from '../src/sheets/formula';

const evaluator=(f:string)=>{
  const wb=newWorkbook();setCell(wb.sheets[0],0,5,{f});
  return new Evaluator(wb);
};
const calc=(f:string)=>evaluator(f).value(0,0,5);
it('P17-074 ISOMITTED distinguishes a missing LAMBDA argument from 0, text, and a blank cell',()=>{
  const f='LAMBDA(x,y,IF(ISOMITTED(y),x,x+y))';
  expect(calc(f+'(10,)')).toBe(10);
  expect(calc(f+'(10,2)')).toBe(12);
  expect(calc(f+'(10,0)')).toBe(10);
  expect(calc('LAMBDA(x,ISOMITTED(x))(A1)')).toBe(false);
  expect(calc('LAMBDA(x,ISOMITTED(x))("")')).toBe(false);
  expect(calc('LAMBDA(x,ISOMITTED(x))()')).toBe(true);
  expect(calc('LET(calc,LAMBDA(x,y,IF(ISOMITTED(y),x,x+y)),calc(10,))')).toBe(10);
  expect(xlLet(f+'(10,)').includes('_xlfn.ISOMITTED(_xlpm.y)')).toBe(true);
  expect(String(calc(f+'(10)'))).toBe('#ARG!');
});
it('P17-075 REDUCE preserves multi-cell accumulator arrays instead of silently collapsing them',()=>{
  const f='REDUCE(0,{1,2,3},LAMBDA(acc,item,HSTACK(acc,item)))';
  const e=evaluator(f);
  expect(e.arrayDims(0,0,5)).toEqual([1,4]);
  expect([5,6,7,8].map(c=>e.value(0,0,c))).toEqual([0,1,2,3]);
  const letE=evaluator('LET(result,'+f+',result)');
  expect(letE.arrayDims(0,0,5)).toEqual([1,4]);
  expect(letE.value(0,0,8)).toBe(3);
  expect(calc('REDUCE(0,{1,2,3},LAMBDA(acc,item,acc+item))')).toBe(6);
});
it('P17-076 scalar-only LAMBDA mapping reports nested arrays explicitly instead of dropping cells',()=>{
  for(const f of [
    'MAP({1,2},LAMBDA(x,HSTACK(x,x+1)))','BYROW({1,2;3,4},LAMBDA(x,x))',
    'BYCOL({1,2;3,4},LAMBDA(x,x))','MAKEARRAY(2,2,LAMBDA(r,c,HSTACK(r,c)))',
    'SCAN(0,{1,2},LAMBDA(acc,x,HSTACK(acc,x)))'
  ])expect(String(calc(f))).toBe('#CALC!');
  expect(calc('MAP({1,2},LAMBDA(x,x*2))')).toBe(2);
  expect(calc('BYROW({1,2;3,4},LAMBDA(x,SUM(x)))')).toBe(3);
  expect(calc('ERROR.TYPE(#CALC!)')).toBe(14);
  expect(calc('ERROR.TYPE(#SPILL!)')).toBe(9);
  expect(internalErrorCode('#CALC!')).toBe('#CALC!');
  expect(externalErrorCode('#CALC!')).toBe('#CALC!');
});
