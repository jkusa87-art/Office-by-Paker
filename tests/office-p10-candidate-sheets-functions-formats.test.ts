import {it,expect} from 'vitest';
import {newWorkbook} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {formatValue,dateToSerial} from '../src/sheets/format';
function calc(f:string){
 const wb=newWorkbook();wb.sheets[0].cells['0,0']={f};return new Evaluator(wb).value(0,0,0);
}
function grid(f:string,source:(string|number|boolean|null)[][],height:number,width:number){
 const wb=newWorkbook(),sh=wb.sheets[0];
 source.forEach((row,r)=>row.forEach((v,c)=>{if(v!==null)sh.cells[r+','+c]={v};}));
 sh.cells['10,0']={f};const ev=new Evaluator(wb);
 return Array.from({length:height},(_,r)=>Array.from({length:width},(_,c)=>{
   const v=ev.value(0,r+10,c);return v===null||typeof v==='string'||typeof v==='number'||typeof v==='boolean'?v:String(v);
 }));
}
it('IF spills chosen arrays and broadcasts an array condition without evaluating an unused branch',()=>{
 expect(grid('IF(TRUE,SEQUENCE(2,2),1/0)',[],2,2)).toEqual([[1,2],[3,4]]);
 expect(grid('IF(A1:A3>0,A1:A3,0)',[[-2],[5],[0]],3,1)).toEqual([[0],[5],[0]]);
 expect(grid('IF(A1:A2>0,SEQUENCE(1,2),0)',[[1],[-1]],2,2)).toEqual([[1,2],[0,0]]);
});
it('IFERROR and IFNA recover each array element, respectively retaining other error types',()=>{
 const source=[[2],[0],[5]];
 expect(grid('IFERROR(10/A1:A3,0)',source,3,1)).toEqual([[5],[0],[2]]);
 expect(grid('IFNA(10/A1:A3,0)',source,3,1)).toEqual([[5],['#DZIEL/0!'],[2]]);
 expect(grid('IFERROR(10/A1:A3,SEQUENCE(3,1,7))',source,3,1)).toEqual([[5],[8],[2]]);
 expect(grid('IFNA(NA(),SEQUENCE(2))',[],2,1)).toEqual([[1],[2]]);
});
it('DATEDIF supports calendar strings, whole dates, residual days and month-end clamping',()=>{
 expect(calc('DATEDIF("2024-01-15","2024-03-10","MD")')).toBe(24);
 expect(calc('DATEDIF("31.01.2025","01.03.2025","MD")')).toBe(1);
 expect(calc('DATEDIF("2024-02-29","2025-02-28","YD")')).toBe(0);
 expect(calc('DATEDIF(46022.8,46022.1,"D")')).toBe(0);
 expect(String(calc('DATEDIF(0,2958466,"Y")'))).toBe('#LICZBA!');
});
it('standard and international workdays share bounded calendars and accept explicit dates',()=>{
 expect(calc('NETWORKDAYS("2026-01-05","2026-01-09","2026-01-06")')).toBe(4);
 expect(calc('NETWORKDAYS.INTL("2026-01-05","2026-01-09",,"2026-01-06")')).toBe(4);
 expect(calc('WORKDAY("2026-01-05",2,"2026-01-06")')).toBe(dateToSerial(new Date(Date.UTC(2026,0,8))));
 expect(String(calc('WORKDAY(2958465,1)'))).toBe('#LICZBA!');
 expect(String(calc('NETWORKDAYS(46022,46023,0,0)'))).toBe('#ARG!');
});
it('PMT and PV remain finite where the compounded future factor overflows',()=>{
 expect(calc('PMT(0.1,100000,1000)')).toBeCloseTo(-100,8);
 expect(calc('PV(0.1,100000,-100)')).toBeCloseTo(1000,8);
 expect(calc('PMT(0,10,1000)')).toBe(-100);
 expect(String(calc('FV(0.1,100000,-10)'))).toBe('#LICZBA!');
 expect(String(calc('PMT(0.1,10)'))).toBe('#ARG!');
});
it('NPV coerces direct numeric strings and logical values, not cells containing them',()=>{
 expect(calc('NPV(0.1,"110",TRUE)')).toBeCloseTo(100+1/1.21,8);
 expect(grid('NPV(0,A1:A3)',[['3'],[true],[7]],1,1)).toEqual([[7]]);
 expect(String(calc('NPV(0.1,1/0)'))).toBe('#DZIEL/0!');
});
it('DOLLAR produces localized currency text and supports negative decimal positions',()=>{
 expect(calc('DOLLAR(1234.565)')).toBe('1\u00a0234,57\u00a0zł');
 expect(calc('KWOTA(-1255,-1)')).toBe('-1\u00a0260\u00a0zł');
 expect(calc('DOLLAR(12.5,)')).toBe('12,50\u00a0zł');
 expect(String(calc('DOLLAR(1,1,1)'))).toBe('#ARG!');
});
it('ENCODEURL encodes Unicode and reserved characters as UTF-8 percent sequences',()=>{
 expect(calc('ENCODEURL("Łódź &/? !")')).toBe('%C5%81%C3%B3d%C5%BA%20%26%2F%3F%20%21');
 expect(calc('ENCODEURL("a-b_.~")')).toBe('a-b_.~');
 expect(String(calc('ENCODEURL(REPT(" ",11000))'))).toBe('#ARG!');
 expect(String(calc('ENCODEURL(NA())'))).toBe('#N/D!');
});
it('DECIMAL rounds a large exact radix conversion only once and validates overload arity',()=>{
 const input='12345678900098765432123456789';
 expect(calc('DECIMAL("'+input+'",10)')).toBe(Number(BigInt(input)));
 expect(calc('BASE(42,16,4)')).toBe('002A');
 expect(String(calc('DECIMAL("10",2,3)'))).toBe('#ARG!');
 expect(String(calc('BASE(42,16,4,0)'))).toBe('#ARG!');
});
it('custom format sections select positive, negative, zero and text without splitting quoted semicolons',()=>{
 const fmt='0.00;[Red](0.00);"-";"ID: "@';
 expect(formatValue(12.5,fmt)).toBe('12,50');
 expect(formatValue(-12.5,fmt)).toBe('(12,50)');
 expect(formatValue(0,fmt)).toBe('-');
 expect(formatValue('abc',fmt)).toBe('ID: abc');
 expect(formatValue(42,'0";kg";(0)')).toBe('42;kg');
 expect(formatValue(-42,'0;')).toBe('');
 expect(formatValue('abc','"[" @ "]"')).toBe('[ abc ]');
 expect(calc('TEXT(-12.5,"0.00;(0.00)")')).toBe('(12,50)');
});
it('numeric cell display uses decimal ties consistently with ROUND, including negatives and tiny values',()=>{
 expect(formatValue(1.005,'0.00')).toBe('1,01');
 expect(formatValue(-1.005,'0.00')).toBe('-1,01');
 expect(formatValue(2.675,'0.00')).toBe('2,68');
 expect(formatValue(-0.004,'0.00')).toBe('0,00');
 expect(formatValue(0.01005,'0.00%')).toBe('1,01%');
});
