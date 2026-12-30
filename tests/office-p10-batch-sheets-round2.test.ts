import {it,expect} from 'vitest';
import {newWorkbook,parseInput,literalEditText} from '../src/sheets/model';
import {Evaluator,normalizeFormula,xlLet} from '../src/sheets/formula';
import {formatValue} from '../src/sheets/format';
import {isEditableNumberFormat} from '../src/sheets/numberFormats';
import {importCsv} from '../src/sheets/csv';
import {selectionStats} from '../src/sheets/selectionStats';
import {validRangeName} from '../src/sheets/namedRanges';
import {planDragFill} from '../src/sheets/fill';
import {excelToOdf,odfToExcel} from '../src/sheets/ods';

function calc(f:string){
  const wb=newWorkbook();wb.sheets[0].cells['0,0']={f};
  return new Evaluator(wb).value(0,0,0);
}
function grid(f:string, h:number,w:number){
  const wb=newWorkbook();wb.sheets[0].cells['0,0']={f};
  const ev=new Evaluator(wb);
  return Array.from({length:h},(_,r)=>Array.from({length:w},(_,c)=>ev.value(0,r,c)));
}
it('apostrophe-entered text stays literal when reopened, with imported apostrophes preserved',()=>{
  for(const value of ['00123','=1+2','TRUE','2026-12-30',"'hello",'']){
    const cell=parseInput("'"+value)!;
    expect(cell.v).toBe(value); expect(cell.f).toBeUndefined();
    expect(parseInput(literalEditText(cell),cell)?.v).toBe(value);
  }
  expect(literalEditText({v:'ordinary'})).toBe('ordinary');
  expect(parseInput("'001",{s:{fmt:'@'}})?.v).toBe('001');
  const csv=importCsv("'A;=1+2");
  expect(csv.cells['0,0'].v).toBe("'A");
  expect(csv.cells['0,1'].v).toBe('=1+2');
});
it('editing an explicitly formatted calendar value preserves the customized date presentation',()=>{
  const cell=parseInput('2026-12-30',{v:46000,s:{fmt:'yyyy-mm-dd',b:true}})!;
  expect(cell.s).toEqual({fmt:'yyyy-mm-dd',b:true});
  expect(formatValue(cell.v!,cell.s?.fmt)).toBe('2026-12-30');
  expect(parseInput('2026-12-30',{s:{fmt:'hh:mm'}})?.s?.fmt).toBe('dd.mm.yyyy');
});
it('custom number-format editor accepts renderable semicolon sections and simple conditions, but rejects unsupported syntax',()=>{
  const code='0.00;(0.00);"zero";"text: "@';
  expect(isEditableNumberFormat(code)).toBe(true);
  expect(formatValue(-12.5,code)).toBe('(12,50)');
  expect(formatValue(0,code)).toBe('zero');
  expect(formatValue('value',code)).toBe('text: value');
  expect(isEditableNumberFormat('0";x";-0;;@')).toBe(true);
  expect(isEditableNumberFormat('[>10]0;0.00')).toBe(true);
  expect(formatValue(12.5,'[>10]0;0.00')).toBe('13');
  expect(formatValue(5,'[>10]0;0.00')).toBe('5,00');
  for(const bad of ['[>10][Unsupported]0;0','0;[Red]0','0;0;0;0;@','0;"unterminated','0;0;0;0.00']) expect(isEditableNumberFormat(bad)).toBe(false);
});
it('TEXTSPLIT uses multiple literal delimiters in a row or column array',()=>{
  expect(grid('TEXTSPLIT("a.b+c",{".","+"})',1,3)).toEqual([['a','b','c']]);
  expect(grid('TEXTSPLIT("a,b|c;d",HSTACK(",",";"),"|")',2,2)).toEqual([['a','b'],['c','d']]);
  expect(grid('TEXTSPLIT("aXbYc",,VSTACK("x","y"),FALSE,1)',3,1)).toEqual([['a'],['b'],['c']]);
});
it('calendar components and month shifts reject impossible serials as catchable spreadsheet errors',()=>{
  for(const f of ['YEAR(1E100)','MONTH(-1)','DAY(2958466)','WEEKDAY(1E100)','EDATE(2958465,1)','EOMONTH(1,1E100)','EDATE(1,-2)']){
    expect(String(calc(f))).toBe('#LICZBA!');
    expect(calc('IFERROR('+f+',42)')).toBe(42);
  }
  expect(calc('YEAR(DATE(2026,12,30))')).toBe(2026);
  expect(calc('EOMONTH(DATE(2024,1,1),1)')).toBe(calc('DATE(2024,2,29)'));
});
it('selection sum keeps small surviving terms and handles transient overflow before cancellation',()=>{
  const stats=(values:number[])=>{
    const wb=newWorkbook(),sh=wb.sheets[0];values.forEach((v,r)=>sh.cells[r+',0']={v});
    return selectionStats(sh,new Evaluator(wb),0,{r1:0,c1:0,r2:values.length-1,c2:0});
  };
  expect(stats([1e16,1,-1e16]).sum).toBeCloseTo(1,10);
  expect(stats([1e308,1e308,-1e308]).sum).toBe(1e308);
  expect(stats([1e308,1e308]).mean).toBe(1e308);
  expect(Number.isFinite(stats([1e308,1e308]).sum)).toBe(false);
});

it('literal Excel arrays preserve rows, signed values, booleans and quoted delimiters through normalization and ODF conversion',()=>{
  const f='{-1,+2;"a;b",TRUE}';
  expect(grid(f,2,2)).toEqual([[-1,2],['a;b',true]]);
  expect(calc('SUM({1,2;3,4})')).toBe(10);
  expect(String(calc('{1,2;3}'))).toBe('#BŁĄD!');
  expect(String(calc('{1,A2}'))).toBe('#BŁĄD!');
  expect(normalizeFormula('SUMA({1,2;3,4};5)')).toBe('SUM({1,2;3,4},5)');
  expect(excelToOdf(f)).toBe('of:={-1;+2|"a;b";TRUE}');
  expect(odfToExcel(excelToOdf(f))).toBe(f);
  expect(xlLet('LET(total,{1,2;3,4},SUM(total))')).toBe('_xlfn.LET(_xlpm.total,{1,2;3,4},SUM(_xlpm.total))');
});
it('named range editor refuses reserved R1C1 names and excessively long names',()=>{
  for(const name of ['R','c','R10C25','r1c1','a'.repeat(256)])expect(validRangeName(name)).toBe(false);
  for(const name of ['Revenue','_local','R10_C25','a'.repeat(255)])expect(validRangeName(name)).toBe(true);
});
it('drag fill extrapolates a finite series despite an overflowing intermediate step product',()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  sh.cells['0,0']={v:-1.7e308};sh.cells['1,0']={v:-1.6e308};
  const plan=planDragFill(wb,0,{r1:0,c1:0,r2:1,c2:0},21,0);
  expect(plan.ok).toBe(true);
  if(plan.ok)expect(Number(plan.writes.at(-1)?.cell?.v)/1e307).toBeCloseTo(4,10);
});
