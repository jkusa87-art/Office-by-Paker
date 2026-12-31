import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
const calc=(f:string)=>{const wb=newWorkbook();setCell(wb.sheets[0],0,0,{f});return new Evaluator(wb).value(0,0,0);};
it('P19-065 TRANSPOSE rejects an extra argument rather than ignoring it',()=>{
 expect(String(calc('TRANSPOSE(1,2)'))).toBe('#ARG!');
 expect(String(calc('TRANSPOSE()'))).toBe('#ARG!');
 expect(calc('TRANSPOSE(7)')).toBe(7);
});
it('P19-066 TEXTJOIN enforces its 252 text item limit and required arguments',()=>{
 const texts=(n:number)=>Array(n).fill('"x"').join(',');
 expect(calc('TEXTJOIN("",TRUE,'+texts(252)+')')).toBe('x'.repeat(252));
 expect(String(calc('TEXTJOIN("",TRUE,'+texts(253)+')'))).toBe('#ARG!');
 expect(String(calc('TEXTJOIN(",",,"x")'))).toBe('#ARG!');
 expect(calc('TEXTJOIN(",",TRUE,"a","b")')).toBe('a,b');
});
it('P19-067 COMPLEX does not treat an omitted required coefficient as zero',()=>{
 expect(String(calc('COMPLEX(,2)'))).toBe('#ARG!');
 expect(String(calc('COMPLEX(1,, "j")'))).toBe('#ARG!');
 expect(calc('COMPLEX(0,2,"j")')).toBe('2j');
});
