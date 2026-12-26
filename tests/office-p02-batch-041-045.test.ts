import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
const calc=(f:string)=>{const wb=newWorkbook();setCell(wb.sheets[0],0,0,{f});return new Evaluator(wb).value(0,0,0);};
it('P02-041 unfinished string literals cannot silently become valid formulas',()=>{
 expect(String(calc('"abc'))).toBe('#BŁĄD!');
 expect(String(calc('"a""'))).toBe('#BŁĄD!');
 expect(calc('"a""b"')).toBe('a"b');
 expect(calc('""')).toBe('');
});
it('P02-042 reject out-of-grid references instead of treating them as empty cells',()=>{
 for(const f of ['A0','XFE1','A1048577','SUM(A0:B2)','SUM(XFC1:XFE1)'])expect(String(calc(f))).toBe('#ADR!');
 expect(calc('XFD1048576+1')).toBe(1);
 expect(calc('IFERROR(A0,9)')).toBe(9);
});
it('P02-043 numeric overflow is an error even in nested operations and functions',()=>{
 for(const f of ['1e309','1e308+1e308','1e308*10','1e308/1e-10','POWER(10,400)','SUM(1e308,1e308)'])expect(String(calc(f))).toBe('#LICZBA!');
 expect(calc('IFERROR(POWER(10,400),7)')).toBe(7);
 expect(calc('IFERROR(1e308*10,8)')).toBe(8);
 expect(calc('1e100*2')).toBe(2e100);
});
it('P02-044 named-range cycles produce a cycle error without poisoning subsequent evaluation',()=>{
 const wb=newWorkbook();wb.names=[{name:'FirstName',ref:'SecondName'},{name:'SecondName',ref:'FirstName'},{name:'NormalName',ref:'2'},{name:'SelfName',ref:'SelfName'}];
 const sh=wb.sheets[0];
 for(const [i,f] of ['FirstName','SelfName','NormalName+NormalName','IFERROR(FirstName,9)'].entries())setCell(sh,i,0,{f});
 const ev=new Evaluator(wb);
 expect(String(ev.value(0,0,0))).toBe('#CYKL!');
 expect(String(ev.value(0,1,0))).toBe('#CYKL!');
 expect(ev.value(0,2,0)).toBe(4);
 expect(ev.value(0,3,0)).toBe(9);
});
it('P02-045 sequence rejects excessive dimensions before allocating and uses integer strides',()=>{
 expect(String(calc('SEQUENCE(1048577,1)'))).toBe('#LICZBA!');
 expect(String(calc('SEQUENCE(1000000,4)'))).toBe('#LICZBA!');
 expect(String(calc('SEQUENCE(1,16385)'))).toBe('#LICZBA!');
 const wb=newWorkbook();setCell(wb.sheets[0],0,0,{f:'SEQUENCE(2.9,2.9,1,1)'});
 const ev=new Evaluator(wb);expect(ev.value(0,0,0)).toBe(1);expect(ev.value(0,1,1)).toBe(4);expect(ev.arrayDims(0,0,0)).toEqual([2,2]);
});