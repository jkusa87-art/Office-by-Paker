import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
function run(f:string,values:(string|number)[][]){
  const wb=newWorkbook(),sh=wb.sheets[0];
  values.forEach((row,r)=>row.forEach((v,c)=>setCell(sh,r,c,{v})));
  setCell(sh,10,10,{f});
  return new Evaluator(wb).value(0,10,10);
}
it('P04-067 conditional aggregation expands from the target top-left to the criteria shape',()=>{
  const vals=[['yes','no',10,20],['yes','yes',30,40]];
  expect(run('SUMIF(A1:B2,"yes",C1)',vals)).toBe(80);
  expect(run('AVERAGEIF(A1:B2,"yes",C1:C2)',vals)).toBeCloseTo(80/3,10);
  expect(run('SUMIF(A1:A2,"yes",C1:D2)',vals)).toBe(40);
  expect(String(run('SUMIF(A1:B2,"yes",XFD1)',vals))).toBe('#ADR!');
});
it('P04-068 conditional criteria recognize escaped wildcards and explicit equality or inequality',()=>{
  const vals=[['A*',10],['AB',20],['a?',30],['A~',40],['Z',50]];
  expect(run('COUNTIF(A1:A5,"A~*")',vals)).toBe(1);
  expect(run('COUNTIF(A1:A5,"=a*")',vals)).toBe(4);
  expect(run('COUNTIF(A1:A5,"<>A~*")',vals)).toBe(4);
  expect(run('COUNTIF(A1:A5,"A~~")',vals)).toBe(1);
  expect(run('SUMIFS(B1:B5,A1:A5,"=a~?")',vals)).toBe(30);
  expect(run('COUNTIF(A1:A5,"=Z")',vals)).toBe(1);
});
it('P04-069 lookup wildcard patterns treat comparison prefixes as literal and support tilde escaping',()=>{
  const vals=[['Z',10],['>AB',20],['A*',30],['AX',40],['A~',50]];
  expect(run('VLOOKUP(">A*",A1:B5,2,FALSE)',vals)).toBe(20);
  expect(run('VLOOKUP("A~*",A1:B5,2,FALSE)',vals)).toBe(30);
  expect(run('VLOOKUP("A~~",A1:B5,2,FALSE)',vals)).toBe(50);
  expect(run('XLOOKUP(">A*",A1:A5,B1:B5,0,2)',vals)).toBe(20);
  expect(run('HLOOKUP("A~*",A1:C2,2,FALSE)',[['Z','A*','AX'],[1,2,3]])).toBe(2);
});
