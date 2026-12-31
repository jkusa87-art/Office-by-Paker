import {it,expect,vi} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
const calc=(f:string)=>{const wb=newWorkbook();setCell(wb.sheets[0],0,0,{f});return new Evaluator(wb).value(0,0,0);};
it('P19-045 TEXT requires both arguments and rejects extra ones',()=>{
 expect(String(calc('TEXT(7,"0",9)'))).toBe('#ARG!');
 expect(String(calc('TEXT(7)'))).toBe('#ARG!');
 expect(calc('TEXT(7,"0")')).toBe('7');
 expect(String(calc('TEXT(1/0,"0")'))).toBe('#DZIEL/0!');
});
it('P19-046 SUMPRODUCT accepts at most 255 arrays and rejects extra inputs before evaluation',()=>{
 const args=(n:number)=>Array(n).fill('1').join(',');
 expect(calc('SUMPRODUCT('+args(255)+')')).toBe(1);
 expect(String(calc('SUMPRODUCT('+args(256)+')'))).toBe('#ARG!');
 const rng=vi.spyOn(Math,'random').mockReturnValue(0.5);
 try{expect(String(calc('SUMPRODUCT(RAND(),'+args(255)+')'))).toBe('#ARG!');expect(rng).not.toHaveBeenCalled();}finally{rng.mockRestore();}
 expect(calc('SUMPRODUCT(2,3)')).toBe(6);
});
it('P19-047 LAMBDA rejects more than 253 parameters without changing ordinary invocation',()=>{
 const build=(n:number)=>'LAMBDA('+Array.from({length:n},(_,i)=>'parameter_'+i).join(',')+',1)('+Array(n).fill('1').join(',')+')';
 expect(calc(build(253))).toBe(1);
 expect(String(calc(build(254)))).toBe('#ARG!');
 expect(calc('LAMBDA(value,value+1)(2)')).toBe(3);
});
