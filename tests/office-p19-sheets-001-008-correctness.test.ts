import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
const calc=(f:string)=>{const wb=newWorkbook();setCell(wb.sheets[0],0,5,{f});return new Evaluator(wb).value(0,0,5);};
const relative=(actual:unknown,expected:number,tolerance=1e-10)=>{
  expect(typeof actual).toBe('number');
  expect(Math.abs((actual as number)/expected-1)<=tolerance).toBe(true);
};

it('P19-001 LEN, LEFT, RIGHT and MID keep supplementary Unicode characters intact',()=>{
  expect(calc('LEN("😀")')).toBe(1);
  expect(calc('LEFT("😀ABC",1)')).toBe('😀');
  expect(calc('RIGHT("ABC😀",1)')).toBe('😀');
  expect(calc('MID("A😀C",2,1)')).toBe('😀');
  expect(calc('MID("A😀C",3,1)')).toBe('C');
  expect(calc('LEN("é")')).toBe(2); // Combining marks are distinct scalar values.
  expect(calc('RIGHT("A😀",0)')).toBe('');
});

it('P19-002 FIND and SEARCH report Unicode character positions including a start offset and wildcards',()=>{
  expect(calc('FIND("B","😀B")')).toBe(2);
  expect(calc('SEARCH("b","😀B")')).toBe(2);
  expect(calc('FIND("C","😀C😀C",3)')).toBe(4);
  expect(calc('SEARCH("a?","😀a😀",2)')).toBe(2);
  expect(calc('SEARCH("x","İx")')).toBe(2);
  expect(String(calc('FIND("A","😀A",4)'))).toBe('#ARG!');
});

it('P19-003 REPLACE edits supplementary characters rather than splitting a surrogate pair',()=>{
  expect(calc('REPLACE("A😀C",2,1,"B")')).toBe('ABC');
  expect(calc('REPLACE("A😀C",3,1,"X")')).toBe('A😀X');
  expect(calc('REPLACE("A😀C",3,0,"-")')).toBe('A😀-C');
  expect(String(calc('REPLACE("ABC",0,1,"x")'))).toBe('#ARG!');
});

it('P19-004 BETA.INV applies a wide but finite bound before a tiny unit quantile underflows',()=>{
  relative(calc('BETA.INV(1e-200,0.5,1,0,1e200)'),1e-200,1e-8);
  relative(calc('BETAINV(1e-170,0.5,1,0,1e300)'),1e-40,1e-8);
  relative(calc('BETA.INV(0.75,1,1,-1e308,1e308)'),5e307,1e-8);
  relative(calc('BETA.INV(0.25,1,1,10,20)'),12.5,1e-8);
});

it('P19-005 SORTBY keeps genuinely blank keys last when sorting either direction',()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,0,0,{v:2});setCell(sh,2,0,{v:1});
  setCell(sh,0,5,{f:'SORTBY({"two";"blank";"one"},A1:A3,-1)'});
  let ev=new Evaluator(wb);
  expect(ev.value(0,0,5)).toBe('two');
  expect(ev.value(0,1,5)).toBe('one');
  expect(ev.value(0,2,5)).toBe('blank');
  setCell(sh,0,5,{f:'SORTBY({"two";"blank";"one"},A1:A3,1)'});
  ev=new Evaluator(wb);
  expect(ev.value(0,0,5)).toBe('one');
  expect(ev.value(0,2,5)).toBe('blank');
});

it('P19-006 zero-rate PMT, PV and FV preserve finite results when cash amounts overflow before combining',()=>{
  relative(calc('PMT(0,2,1e308,1e308)'),-1e308);
  relative(calc('PV(0,2,1e308,-1e308)'),-1e308);
  relative(calc('FV(0,2,1e308,-1e308)'),-1e308);
  expect(calc('PMT(0,10,100,0)')).toBe(-10);
  expect(String(calc('PMT(0,0,100)'))).toBe('#DZIEL/0!');
});

it('P19-007 SUM and AVERAGE retain a small residual after intermediate overflow and large cancellation',()=>{
  expect(calc('SUM(1e308,1e308,-1e308,-1e308,1e-300)')).toBe(1e-300);
  relative(calc('AVERAGE(1e308,1e308,-1e308,-1e308,1e-300)'),2e-301);
  expect(calc('SUM(1e308,1e308,-1e308,-1e308,5e-324)')).toBe(Number.MIN_VALUE);
  relative(calc('AVERAGE(1e308,1e308)'),1e308);
  expect(String(calc('SUM(1e308,1e308)'))).toBe('#LICZBA!');
});

it('P19-008 SUMPRODUCT recovers finite two-array sums despite exceptional individual products',()=>{
  expect(calc('SUMPRODUCT({1e308,1e308,1},{2,-2,3})')).toBe(3);
  expect(calc('SUMPRODUCT({1e-162,1e-162,1e-162},{1e-162,1e-162,1e-162})')).toBe(Number.MIN_VALUE);
  expect(calc('SUMPRODUCT({1,2},{3,4})')).toBe(11);
  expect(calc('SUMPRODUCT({2,3},{4,5},{6,7})')).toBe(153);
  expect(String(calc('SUMPRODUCT({1e308},{2})'))).toBe('#LICZBA!');
});
