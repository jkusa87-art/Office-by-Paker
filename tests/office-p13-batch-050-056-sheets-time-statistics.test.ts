import {expect,it} from 'vitest';
import {newWorkbook,setCell,parseInput} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {formatValue} from '../src/sheets/format';

function calc(f:string){
 const wb=newWorkbook();setCell(wb.sheets[0],0,5,{f});
 return new Evaluator(wb).value(0,0,5);
}

it('P13-050: the binary concatenation operator uses the same bounded cell-text limit as CONCAT and works in arrays',()=>{
 expect(calc('REPT("a",32766)&"b"')).toBe('a'.repeat(32766)+'b');
 expect(String(calc('REPT("a",32767)&"b"'))).toBe('#ARG!');
 expect(calc('IFERROR(REPT("a",32767)&"b","bounded")')).toBe('bounded');
 const wb=newWorkbook();
 setCell(wb.sheets[0],0,0,{f:'{"x";"y"}&"z"'});
 const ev=new Evaluator(wb);expect(ev.value(0,0,0)).toBe('xz');expect(ev.value(0,1,0)).toBe('yz');
});

it('P13-051: explicit bare-hour AM/PM values become clock serials while invalid hours and identifiers stay text',()=>{
 const pm=parseInput('3 PM')!;expect(pm.v).toBe(15/24);expect(formatValue(pm.v!,pm.s?.fmt)).toBe('3:00 PM');
 expect(parseInput('12AM')?.v).toBe(0);
 expect(parseInput('12 pm')?.v).toBe(0.5);
 expect(parseInput('13 PM')?.v).toBe('13 PM');
 expect(parseInput('0 AM')?.v).toBe('0 AM');
 expect(parseInput('3 PM',{s:{fmt:'@'}})?.v).toBe('3 PM');
});

it('P13-052: logarithmic, trigonometric and related mathematical functions reject missing or extra required arguments',()=>{
 for(const bad of ['EXP()','EXP(1,2)','LN()','LOG10(10,2)','SIN()','COS(0,1)','ATAN2(1)','ATAN2(,2)','RADIANS(1,2)','SINH()','ODD()','EVEN(2,3)','LOG()','LOG(8,2,4)']){
  expect(String(calc(bad)),bad).toBe('#ARG!');
 }
 expect(calc('EXP(0)')).toBe(1);expect(calc('LOG(100)')).toBe(2);expect(calc('LOG(100,)')).toBe(2);
 expect(calc('LOG(8,2)')).toBe(3);expect(calc('ATAN2(1,0)')).toBe(0);expect(calc('EVEN(3)')).toBe(4);
});

it('P13-053: AVEDEV remains finite for extreme data whose raw sum or deviations overflow',()=>{
 expect(calc('AVEDEV(1e308,1e308)')).toBe(0);
 expect((calc('AVEDEV(1e308,1e308,-1e308)') as number)/1e308).toBeCloseTo(8/9,12);
 expect(calc('AVEDEV(1,2,3)')).toBeCloseTo(2/3,12);
 expect(String(calc('AVEDEV(1/0,2)'))).toBe('#DZIEL/0!');
});

it('P13-054: correlation and its square retain their dimensionless results with huge or tiny paired observations',()=>{
 expect(calc('CORREL({1e308,0,-1e308},{1,0,-1})')).toBeCloseTo(1,12);
 expect(calc('PEARSON({1e-300,2e-300,3e-300},{3e300,2e300,1e300})')).toBeCloseTo(-1,12);
 expect(calc('RSQ({1e308,0,-1e308},{1,0,-1})')).toBeCloseTo(1,12);
 expect(String(calc('CORREL({1,1},{2,3})'))).toBe('#DZIEL/0!');
});

it('P13-055: TRIMMEAN validates two arguments and computes a finite compensated average after removing extremes',()=>{
 expect(calc('TRIMMEAN({1e308,1e308,1e308},0)')).toBe(1e308);
 expect(calc('TRIMMEAN({-1e308,1,2,3,1e308},0.4)')).toBe(2);
 expect(calc('TRIMMEAN({-1e308,1e308},0)')).toBe(0);
 for(const bad of ['TRIMMEAN({1,2})','TRIMMEAN({1,2},0,3)','TRIMMEAN({1,2},)'])expect(String(calc(bad))).toBe('#ARG!');
});

it('P13-056: RANK and RANK.AVG require numeric order and consistent argument count, preserving tie behavior',()=>{
 expect(calc('RANK.EQ(2,{1,2,2,4})')).toBe(2);
 expect(calc('RANK(2,{1,2,2,4},"1")')).toBe(2);
 expect(calc('RANK.AVG(2,{1,2,2,4},1)')).toBe(2.5);
 expect(calc('RANK(2,{1,2,2,4},)')).toBe(2);
 expect(String(calc('RANK(2,{1,2},"bad")'))).toBe('#ARG!');
 expect(String(calc('RANK.AVG(2,{1,2},0,1)'))).toBe('#ARG!');
 expect(String(calc('RANK(3,{1,2})'))).toBe('#N/D!');
});
