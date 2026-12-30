import {it,expect,vi} from 'vitest';
import {newSheet,newWorkbook,MAX_COLS,parseInput} from '../src/sheets/model';
import {mergeSheets} from '../src/sheets/merge';
import {dateToSerial,formatValue} from '../src/sheets/format';
import {planDragFill} from '../src/sheets/fill';
import {Evaluator} from '../src/sheets/formula';
function value(f:string) {
 const wb=newWorkbook();wb.sheets[0].cells['0,0']={f};
 return new Evaluator(wb).value(0,0,0);
}
function reject(formulas:string[]) {for(const f of formulas)expect(String(value(f)),f).toBe('#ARG!');}
it('merges the real table width, not remote style-only cells',()=>{
 const sh=newSheet('Source');sh.cells={'0,0':{v:'Heading'},'1,0':{v:12},['0,'+(MAX_COLS-1)]:{s:{b:true}},['1,'+(MAX_COLS-1)]:{s:{bg:'#ff0000'}}};
 const before=JSON.stringify(sh);
 const out=mergeSheets([{name:'file',sheet:sh}]);
 expect(Object.keys(out.cells).sort()).toEqual(['0,0','0,1','1,0','1,1']);
 expect(out.cells['1,1'].v).toBe(12);
 expect(JSON.stringify(sh)).toBe(before);
 sh.cells['0,'+(MAX_COLS-1)]={note:'real note'};
 expect(()=>mergeSheets([{name:'file',sheet:sh}])).toThrow(/kolumn/);
});
it('extends a representable numeric series despite overflow of endpoint subtraction',()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 [-1e308,-6e307,-2e307,2e307,6e307,1e308].forEach((v,r)=>sh.cells[r+',0']={v});
 const before=JSON.stringify(wb);
 const result=planDragFill(wb,0,{r1:0,c1:0,r2:5,c2:0},6,0);
 expect(result.ok).toBe(true);
 if(result.ok)expect(Number(result.writes[0].cell?.v)/1e308).toBeCloseTo(1.4);
 expect(JSON.stringify(wb)).toBe(before);
 expect(planDragFill(wb,0,{r1:0,c1:0,r2:5,c2:0},8,0).ok).toBe(false);
});
it('renders the one-letter month token rather than full month plus number',()=>{
 const d=dateToSerial(new Date(Date.UTC(2026,1,10)));
 expect(formatValue(d,'mmmmm')).toBe('l');
 expect(formatValue(d,'dd mmmmm yyyy')).toBe('10 l 2026');
 expect(formatValue(d,'mmmm')).toBe('luty');
});
it('shows decimal precision of newly entered percentages without overriding explicit formats',()=>{
 const typed=parseInput('12,50%')!;
 expect(typed.v).toBe(0.125);expect(typed.s?.fmt).toBe('0.00%');
 expect(formatValue(typed.v as number,typed.s?.fmt)).toBe('12,50%');
 const general=parseInput('1e-2%',{s:{fmt:'General'}})!;
 expect(general.s?.fmt).toBe('0.00%');expect(formatValue(general.v as number,general.s?.fmt)).toBe('0,01%');
 expect(parseInput('12,50%',{s:{fmt:'0%'}})?.s?.fmt).toBe('0%');
});
it('validates conditional function arity without evaluating an unchosen branch',()=>{
 reject(['IF()','IF(TRUE,1,2,3)','IFERROR(5)','IFERROR(1,2,3)','IFNA(5)','IFNA(1,2,3)']);
 expect(value('IF(TRUE,7,1/0)')).toBe(7);
 expect(value('IFERROR(7,1/0)')).toBe(7);
 expect(value('IFNA(NA(),5)')).toBe(5);
});
it('validates predicate arity instead of ignoring extra arguments',()=>{
 reject(['ISNUMBER(1,2)','ISTEXT("a","b")','ISNONTEXT(1,2)','ISERROR(1,2)','ISERR(1,2)','ISNA(1,2)','ISLOGICAL(1,2)','ISEVEN(2,3)','ISODD(1,2)']);
 expect(value('ISNUMBER(1)')).toBe(true);expect(value('ISERROR(1/0)')).toBe(true);expect(value('ISNA(1/0)')).toBe(false);
});
it('rejects arguments to constants and invalid random integer arity',()=>{
 reject(['PI(1)','TODAY(1)','NOW(1)','RAND(1)','NA(1)','RANDBETWEEN(1)','RANDBETWEEN(1,3,4)']);
 expect(value('PI()')).toBe(Math.PI);
 const random=vi.spyOn(Math,'random').mockReturnValue(0.5);
 try{expect(value('RANDBETWEEN(1,3)')).toBe(2);expect(value('RAND()')).toBe(0.5);}finally{random.mockRestore();}
});
it('rejects missing and extra operands of fixed-arity arithmetic',()=>{
 reject(['ABS()','ABS(1,2)','INT()','SQRT()','QUOTIENT(3)','QUOTIENT(3,2,1)','MOD(3)','MOD(3,2,1)']);
 expect(value('ABS(-2)')).toBe(2);expect(value('QUOTIENT(7,2)')).toBe(3);expect(value('MOD(-7,2)')).toBe(1);
});
it('rejects missing or extra date function arguments, retaining optional weekday mode',()=>{
 reject(['YEAR()','YEAR(45000,1)','MONTH()','DAY(45000,1)','HOUR()','MINUTE(0.5,1)','SECOND(0.5,1)','EDATE(45000)','EOMONTH(45000,1,2)','WEEKDAY()','WEEKDAY(45000,1,2)']);
 expect(value('YEAR(DATE(2026,2,3))')).toBe(2026);
 expect(value('WEEKDAY(DATE(2026,2,3),2)')).toBe(2);
 expect(value('HOUR(0.5)')).toBe(12);
});
