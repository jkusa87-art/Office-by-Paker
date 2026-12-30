import {it,expect} from 'vitest';
import {newWorkbook} from '../src/sheets/model';
import {Evaluator,externalErrorCode,normalizeFormula} from '../src/sheets/formula';
function calc(f:string){
 const wb=newWorkbook();wb.sheets[0].cells['0,0']={f};
 return new Evaluator(wb).value(0,0,0);
}
it('recognizes spreadsheet errors in formula syntax and produces portable external error codes',()=>{
  expect(calc('IFNA(#N/A,12)')).toBe(12);
  expect(calc('ERROR.TYPE(#DIV/0!)')).toBe(2);
  expect(calc('ERROR.TYPE(#NULL!)')).toBe(1);
  expect(calc('IFERROR(#VALUE!,42)')).toBe(42);
  expect(String(calc('#NUM!'))).toBe('#LICZBA!');
  expect(calc('IFNA(INDEX({1,#N/A},1,2),9)')).toBe(9);
  expect(normalizeFormula('IFERROR(#DZIEL/0!;"#N/D!")')).toBe('IFERROR(#DIV/0!,"#N/D!")');
  expect(externalErrorCode('#N/D!')).toBe('#N/A');
  expect(externalErrorCode('#ARG!')).toBe('#VALUE!');
});
it('PRODUCT avoids intermediate overflow or underflow if the final product is representable',()=>{
  expect(Number(calc('PRODUCT(1E200,1E200,1E-200)'))/1e200).toBeCloseTo(1,12);
  expect(Number(calc('PRODUCT(1E-200,1E-200,1E200)'))/1e-200).toBeCloseTo(1,12);
  expect(calc('PRODUCT(-2,3,4)')).toBe(-24);
  expect(calc('PRODUCT(1E308,1E308,0)')).toBe(0);
  expect(String(calc('PRODUCT(1E200,1E200)'))).toBe('#LICZBA!');
});
it('VALUE converts explicitly formatted Polish and ISO dates and clock times',()=>{
  expect(calc('VALUE("2026-12-30")')).toBe(calc('DATE(2026,12,30)'));
  expect(calc('VALUE("30.12.2026 12:30")')).toBe(calc('DATE(2026,12,30)+TIME(12,30,0)'));
  expect(calc('VALUE("12:30")')).toBe(calc('TIME(12,30,0)'));
  expect(calc('VALUE("3 PM")')).toBe(0.625);
  expect(String(calc('VALUE("2026-02-30")'))).toBe('#ARG!');
  expect(calc('VALUE("1,25%")')).toBe(0.0125);
});
