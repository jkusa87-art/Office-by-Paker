import {it,expect} from 'vitest';
import {buildPivot,PIVOT_LABEL,type PivotFn} from '../src/sheets/pivot';
import {Err} from '../src/sheets/formula';

const rows:unknown[][]=[['Group','Period','Value'],['A','X',2],['A','X',4],['A','Y',6],['B','X',8]];
const pivot=(fn:PivotFn, data=rows, columns=false)=>buildPivot(data,{rowField:0,colField:columns?1:null,valField:2,fn});
it('P15-055: count numbers excludes text, empty, boolean and errors without changing ordinary count',()=>{
  const mixed:unknown[][]=[['Group','Period','Value'],['A','X',0],['A','X',3],['A','X','3'],['A','X',true],['A','X',null],['A','X',new Err('#N/D!')]];
  expect(PIVOT_LABEL.countNums).toBeTruthy();
  expect(pivot('countNums',mixed)[1][1]).toBe(2);
  expect(pivot('countNums',mixed).at(-1)?.[1]).toBe(2);
  expect(pivot('count',mixed)[1][1]).toBe(5);
});
it('P15-056: sample variance uses n-1, excludes non-numeric text, and leaves singleton groups undefined',()=>{
  expect(pivot('var')[1][1]).toBeCloseTo(4,12);
  expect(pivot('var')[2][1]).toBeNull();
  expect(pivot('var').at(-1)?.[1]).toBeCloseTo(20/3,12);
  expect(pivot('var',[...rows,['A','Y','999']])[1][1]).toBeCloseTo(4,12);
});
it('P15-057: population variance uses n, including one observation; totals use original values',()=>{
  expect(pivot('varp')[1][1]).toBeCloseTo(8/3,12);
  expect(pivot('varp')[2][1]).toBe(0);
  expect(pivot('varp').at(-1)?.[1]).toBeCloseTo(5,12);
  const matrix=pivot('varp',rows,true);
  expect(matrix[1][1]).toBeCloseTo(1,12);
  expect(matrix[1][2]).toBe(0);
  expect(matrix.at(-1)?.[1]).toBeCloseTo(56/9,12);
});
it('P15-058: sample standard deviation is independently available and handles large finite values',()=>{
  expect(pivot('stdev')[1][1]).toBeCloseTo(2,12);
  expect(pivot('stdev')[2][1]).toBeNull();
  const big:unknown[][]=[['Group','Period','Value'],['A','X',-1e308],['A','X',1e308]];
  expect(Number(pivot('stdev',big)[1][1])/1e308).toBeCloseTo(Math.SQRT2,12);
});
it('P15-059: population standard deviation uses all observations and handles finite extremes',()=>{
  expect(pivot('stdevp')[1][1]).toBeCloseTo(Math.sqrt(8/3),12);
  expect(pivot('stdevp')[2][1]).toBe(0);
  const big:unknown[][]=[['Group','Period','Value'],['A','X',-1e308],['A','X',1e308]];
  expect(Number(pivot('stdevp',big)[1][1])/1e308).toBeCloseTo(1,12);
  expect(()=>pivot('varp',big)).toThrow();
  expect(()=>pivot('stdevp',[...rows,['A','X',new Err('#N/D!')]])).toThrow();
});
