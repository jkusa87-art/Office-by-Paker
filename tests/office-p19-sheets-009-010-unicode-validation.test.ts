import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {validateInput,validateCellValue,type Validation} from '../src/sheets/rules';
const calc=(f:string)=>{const wb=newWorkbook();setCell(wb.sheets[0],0,5,{f});return new Evaluator(wb).value(0,0,5);};

it('P19-009 text-length validation counts supplementary characters consistently for typed and evaluated values',()=>{
  const rule:Validation={kind:'textLength',r1:0,c1:0,r2:0,c2:0,max:1};
  expect(validateInput(rule,'😀')).toBeNull();
  expect(validateCellValue(rule,'😀')).toBeNull();
  expect(validateInput(rule,'😀A')).not.toBeNull();
  expect(validateInput(rule,'é')).not.toBeNull();
  expect(validateInput(rule,'')).toBeNull();
});

it('P19-010 PROPER preserves title case through decomposed letter accents',()=>{
  expect(calc('PROPER("éCOLE")')).toBe('École');
  expect(calc('PROPER("żÓŁĆ FOO")')).toBe('Żółć Foo');
  expect(calc('PROPER("ŁÓDŹ-ŻÓŁĆ")')).toBe('Łódź-Żółć');
});
