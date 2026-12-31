import { expect, it } from 'vitest';
import { newWorkbook, setCell } from '../src/sheets/model';
import { Evaluator } from '../src/sheets/formula';

it('SEARCH maps expanded case-folded characters to their original position', () => {
  const wb = newWorkbook(), sh = wb.sheets[0];
  const cases: [string, number|string][] = [
    ['SEARCH("x","İx")',2],
    ['SEARCH("X","İx",2)',2],
    ['SEARCH("x","İxx",3)',3],
    ['SEARCH("x","İx",3)','#ARG!'],
    ['SEARCH("x","İİx")',3],
    // P19-002: Excel compatibility version 2 counts surrogate pairs as one character.
    ['SEARCH("x","😀İx")',3],
    ['SEARCH("x","😀İx",3)',3],
    ['SEARCH("x","😀İx",4)','#ARG!'],
    ['SEARCH("x*","İx")',2],
    ['FIND("x","İx")',2],
    ['SEARCH("","İx",3)',3],
  ];
  cases.forEach(([f],r)=>setCell(sh,r,0,{f}));
  const e=new Evaluator(wb);
  cases.forEach(([f,want],r)=>{
    const v=e.value(0,r,0);
    expect(typeof v==='number'?v:String(v),f).toBe(want);
  });
});
