import {it,expect} from 'vitest';
import {newWorkbook,setCell,parseInput,literalEditText} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {formatValue} from '../src/sheets/format';
import {isEditableNumberFormat} from '../src/sheets/numberFormats';
import {dataRowSet} from '../src/sheets/selectionStats';

function calc(f:string){
  const wb=newWorkbook();setCell(wb.sheets[0],0,0,{f});
  return new Evaluator(wb).value(0,0,0);
}

it('P11-084: basic unary numeric functions reject missing or extra arguments',()=>{
  for(const name of ['ABS','INT','SQRT','SIGN']){
    expect(String(calc(name+'()'))).toBe('#ARG!');
    expect(String(calc(name+'(4,2)'))).toBe('#ARG!');
  }
  expect(calc('ABS(-5)')).toBe(5);
  expect(calc('INT(-2.1)')).toBe(-3);
  expect(calc('SQRT(9)')).toBe(3);
  expect(calc('SIGN(-3)')).toBe(-1);
  expect(String(calc('SQRT(-1)'))).toBe('#LICZBA!');
  // Retain documented Excel COMBINA bounds and the pre-existing P05 test.
  expect(calc('COMBINA(4,3)')).toBe(20);
  expect(String(calc('COMBINA(2,3)'))).toBe('#LICZBA!');
});

it('P11-085: FACT truncates positive fractional input before testing its finite bound',()=>{
  expect(calc('FACT(170.5)')).toBe(calc('FACT(170)'));
  expect(calc('FACT(5.9)')).toBe(120);
  expect(String(calc('FACT(171)'))).toBe('#LICZBA!');
  expect(String(calc('FACT(-0.2)'))).toBe('#LICZBA!');
  expect(String(calc('FACT(5,2)'))).toBe('#ARG!');
});

it('P11-086: CEILING and FLOOR retain tiny nonzero ratios and reject incompatible signs',()=>{
  expect(calc('CEILING(1e-14,1)')).toBe(1);
  expect(calc('FLOOR(-1e-14,1)')).toBe(-1);
  expect(calc('CEILING(-2.5,2)')).toBe(-2);
  expect(calc('FLOOR(-2.5,-2)')).toBe(-2);
  expect(calc('CEILING(0.3,0.1)')).toBeCloseTo(0.3,12);
  expect(calc('FLOOR(0.3,0.1)')).toBeCloseTo(0.3,12);
  expect(String(calc('CEILING(1,-2)'))).toBe('#LICZBA!');
  expect(String(calc('FLOOR(1,-2)'))).toBe('#LICZBA!');
});

it('P11-087: TIMEVALUE ignores a valid calendar date on an explicitly 12-hour clock',()=>{
  expect(calc('TIMEVALUE("2026-03-05 3:15 PM")')).toBeCloseTo(15.25/24,12);
  expect(calc('TIMEVALUE("05.03.2026 12:00 AM")')).toBe(0);
  expect(calc('TIMEVALUE("2026-03-05 15:15")')).toBeCloseTo(15.25/24,12);
  expect(String(calc('TIMEVALUE("2026-03-05")'))).toBe('#ARG!');
  expect(String(calc('TIMEVALUE("2026-03-05 13:15 PM")'))).toBe('#ARG!');
});

it('P11-088: custom single-letter and month-only displays can be entered and retained on date editing',()=>{
  expect(isEditableNumberFormat('mmmmm')).toBe(true);
  expect(isEditableNumberFormat('dd mmmmm yyyy')).toBe(true);
  expect(isEditableNumberFormat('mmmmmm')).toBe(false);
  const cell=parseInput('2026-02-10',{s:{fmt:'mmmmm'}})!;
  expect(cell.s?.fmt).toBe('mmmmm');expect(formatValue(cell.v as number,cell.s?.fmt)).toBe('l');
  expect(parseInput('2026-02-10',{s:{fmt:'mmmm'}})?.s?.fmt).toBe('mmmm');
});

it('P11-089: decimal-only custom formats suppress the leading zero rather than treating a dot as prefix',()=>{
  expect(isEditableNumberFormat('.00')).toBe(true);
  expect(formatValue(0.25,'.00')).toBe(',25');
  expect(formatValue(2.25,'.00')).toBe('2,25');
  expect(formatValue(-0.25,'$.00')).toBe('-$,25');
  expect(formatValue(0.25,'"."00')).toBe('.00');
  expect(formatValue(0.25,'.00%')).toBe('25,00%');
});

it('P11-090: typing Polish grouped numbers recognizes all three grouping spaces without swallowing identifiers',()=>{
  expect(parseInput('1 234,50')?.v).toBe(1234.5);
  expect(parseInput('-12\u00a0345,6')?.v).toBe(-12345.6);
  expect(parseInput('1\u202f234%')?.v).toBe(12.34);
  expect(parseInput('1 23')?.v).toBe('1 23');
  expect(parseInput('00 123')?.v).toBe('00 123');
  expect(parseInput('1 234 567 890 123 456')?.v).toBe('1 234 567 890 123 456');
  expect(parseInput("'1 234")?.v).toBe('1 234');
  expect(parseInput('1 234',{s:{fmt:'@'}})?.v).toBe('1 234');
  expect(literalEditText({v:'1 234'})).toBe("'1 234");
});

it('P11-091: NOT requires exactly one argument rather than silently ignoring missing/extra values',()=>{
  expect(calc('NOT(TRUE)')).toBe(false);
  expect(calc('NOT(0)')).toBe(true);
  expect(String(calc('NOT()'))).toBe('#ARG!');
  expect(String(calc('NOT(TRUE,FALSE)'))).toBe('#ARG!');
  expect(String(calc('NOT(1/0)'))).toBe('#DZIEL/0!');
});

it('P11-092: filter row discovery ignores invalid coordinates rather than joining unrelated data blocks',()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,1,0,{v:1});setCell(sh,5,0,{f:'""'});
  sh.cells['02,0']={v:99};sh.cells['3,00']={v:99};
  sh.cells['4,0,0']={v:99};sh.cells['4,-1']={v:99};
  sh.cells['6.5,0']={v:99};sh.cells['7,16384']={v:99};
  expect([...dataRowSet(sh,new Evaluator(wb),0)].sort((a,b)=>a-b)).toEqual([1,5]);
});
