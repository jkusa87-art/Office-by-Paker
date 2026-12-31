import {it,expect,vi} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
const calc=(f:string)=>{const wb=newWorkbook();setCell(wb.sheets[0],0,0,{f});return new Evaluator(wb).value(0,0,0);};
it('P19-041 zero-argument functions reject stray input without evaluating it',()=>{
 for(const f of ['PI','TODAY','RAND','TRUE','FALSE','NA'])expect(String(calc(f+'(1)'))).toBe('#ARG!');
 expect(calc('PI()')).toBe(Math.PI);expect(Number.isInteger(calc('TODAY()'))).toBe(true);
 expect(calc('TRUE()')).toBe(true);expect(calc('FALSE()')).toBe(false);expect(String(calc('NA()'))).toBe('#N/D!');
 const rng=vi.spyOn(Math,'random').mockReturnValue(0.25);
 try{expect(calc('RAND()')).toBe(0.25);rng.mockClear();expect(String(calc('RAND(7)'))).toBe('#ARG!');expect(rng).not.toHaveBeenCalled();}finally{rng.mockRestore();}
});
it('P19-042 information predicates require exactly one value and still classify errors',()=>{
 for(const f of ['ISERR','ISNONTEXT','ISNUMBER','ISTEXT','ISERROR','ISNA','ISLOGICAL']){
  expect(String(calc(f+'()'))).toBe('#ARG!');expect(String(calc(f+'(1,2)'))).toBe('#ARG!');
 }
 expect(calc('ISERR(1/0)')).toBe(true);expect(calc('ISERR(NA())')).toBe(false);
 expect(calc('ISNA(NA())')).toBe(true);expect(calc('ISERROR(NA())')).toBe(true);
 expect(calc('ISNUMBER(2)')).toBe(true);expect(calc('ISTEXT("2")')).toBe(true);
 expect(calc('ISNONTEXT(2)')).toBe(true);expect(calc('ISLOGICAL(TRUE())')).toBe(true);
});
it('P19-043 NOT requires a single argument and still propagates formula errors',()=>{
 expect(String(calc('NOT()'))).toBe('#ARG!');expect(String(calc('NOT(TRUE(),FALSE())'))).toBe('#ARG!');
 expect(calc('NOT(TRUE())')).toBe(false);expect(calc('NOT(0)')).toBe(true);expect(String(calc('NOT(1/0)'))).toBe('#DZIEL/0!');
});