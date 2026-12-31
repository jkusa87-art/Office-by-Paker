import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
const calc=(f:string)=>{const wb=newWorkbook();setCell(wb.sheets[0],0,0,{f});return new Evaluator(wb).value(0,0,0);};
it('P19-069 XLOOKUP rejects omitted required lookup and result inputs',()=>{
 expect(String(calc('XLOOKUP(,1,7)'))).toBe('#ARG!');
 expect(String(calc('XLOOKUP(1,,7)'))).toBe('#ARG!');
 expect(String(calc('XLOOKUP(1,1,)'))).toBe('#ARG!');
 expect(calc('XLOOKUP(1,1,7)')).toBe(7);
});
it('P19-070 TEXTBEFORE and TEXTAFTER distinguish omitted delimiter from explicit empty text',()=>{
 for(const fn of ['TEXTBEFORE','TEXTAFTER']){
  expect(String(calc(fn+'("abc",,1)'))).toBe('#ARG!');
  expect(String(calc(fn+'(,":",1)'))).toBe('#ARG!');
 }
 expect(calc('TEXTBEFORE("abc","")')).toBe('');
 expect(calc('TEXTAFTER("abc","")')).toBe('abc');
});
it('P19-071 SUBSTITUTE treats an omitted optional occurrence as replace all',()=>{
 expect(calc('SUBSTITUTE("aba","a","x",)')).toBe('xbx');
 expect(calc('SUBSTITUTE("aba","a","x",2)')).toBe('abx');
 expect(String(calc('SUBSTITUTE("aba","a","x",0)'))).toBe('#ARG!');
});
