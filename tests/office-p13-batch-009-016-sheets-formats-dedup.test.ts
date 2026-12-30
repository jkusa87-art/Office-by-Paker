import {expect,it} from 'vitest';
import {newWorkbook,setCell,parseInput} from '../src/sheets/model';
import {formatValue} from '../src/sheets/format';
import {isEditableNumberFormat} from '../src/sheets/numberFormats';
import {Evaluator} from '../src/sheets/formula';
import {planRemoveDuplicateRows} from '../src/sheets/fill';

it('P13-009: common denominator-bounded fraction formats display mixed and improper fractions without changing numbers',()=>{
  expect(formatValue(1.5,'# ?/?')).toBe('1 1/2');
  expect(formatValue(1/7,'# ??/??')).toBe('1/7');
  expect(formatValue(-2.75,'# ?/?')).toBe('-2 3/4');
  expect(formatValue(1.5,'?/?')).toBe('3/2');
  expect(formatValue(1.26,'# ?/16')).toBe('1 4/16');
  expect(formatValue(2.999,'# ?/?')).toBe('3');
  expect(isEditableNumberFormat('# ??/??')).toBe(true);
  expect(isEditableNumberFormat('# ?/0')).toBe(false);
  const c=parseInput('1,5',{s:{fmt:'# ?/?'}})!;expect(c.v).toBe(1.5);expect(c.s?.fmt).toBe('# ?/?');
});

it('P13-012: full day-first slash dates are recognized, invalid dates and identifiers stay text',()=>{
  const leap=parseInput('29/02/2024')!;
  expect(typeof leap.v).toBe('number');expect(formatValue(leap.v!,leap.s?.fmt)).toBe('29.02.2024');
  expect(parseInput('29/02/2025')?.v).toBe('29/02/2025');
  expect(parseInput('1/2')?.v).toBe('1/2');
  const time=parseInput('31/12/2024 13:15')!;
  expect(formatValue(time.v!,time.s?.fmt)).toBe('31.12.2024 13:15');
  expect(parseInput('01/02/2024',{s:{fmt:'@'}})?.v).toBe('01/02/2024');
});

it('P13-013: remove duplicate rows compares calculated values and literals, preserves blanks and error rows',()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,0,0,{v:8});setCell(sh,0,1,{v:'test'});setCell(sh,1,0,{f:'4+4'});setCell(sh,1,1,{v:' TEST '});
  setCell(sh,3,0,{f:'1/0'});setCell(sh,4,0,{f:'1/0'});
  const p=planRemoveDuplicateRows(wb,0,{r1:0,c1:0,r2:4,c2:1});
  expect(p.ok).toBe(true);expect(p.removed).toBe(1);if(!p.ok)throw Error(p.error);
  p.writes.forEach(w=>setCell(sh,w.r,w.c,w.cell));
  expect(sh.cells['0,0'].v).toBe(8);expect(sh.cells['1,0']).toBeUndefined();
  expect(sh.cells['2,0'].f).toBe('1/0');expect(sh.cells['3,0'].f).toBe('1/0');
  expect(sh.cells['4,0']).toBeUndefined();
});

it('P13-014: compacted rows move relative formulas coherently, remove stale caches, preserve absolute references and reject protected edits',()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,0,0,{v:5});setCell(sh,0,1,{f:'A1*2+$A$1'});setCell(sh,1,0,{v:5});setCell(sh,1,1,{f:'A2*2+$A$1'});
  setCell(sh,2,0,{v:7});setCell(sh,2,1,{f:'A3*2+$A$1',v:99,s:{b:true},note:'row note'});
  const box={r1:0,c1:0,r2:2,c2:1},p=planRemoveDuplicateRows(wb,0,box);
  expect(p.ok).toBe(true);if(!p.ok)throw Error(p.error);
  expect(p.removed).toBe(1);expect(p.writes.find(w=>w.r===1&&w.c===1)?.cell).toMatchObject({f:'A2*2+$A$1',s:{b:true},note:'row note'});
  expect(p.writes.find(w=>w.r===1&&w.c===1)?.cell?.v).toBeUndefined();
  p.writes.forEach(w=>setCell(sh,w.r,w.c,w.cell));
  expect(new Evaluator(wb).value(0,1,1)).toBe(19);
  sh.protect=true;expect(planRemoveDuplicateRows(wb,0,box).ok).toBe(false);
});

it('P13-016: engineering formats use grouped exponents and carry rounded boundary mantissas',()=>{
  expect(formatValue(123456,'##0.0E+0')).toBe('123,5E+3');
  expect(formatValue(0.000123,'##0.0E+0')).toBe('123,0E-6');
  expect(formatValue(-999999,'##0.0E+0')).toBe('-1,0E+6');
  expect(formatValue(0,'##0.0E+0')).toBe('0,0E+0');
  expect(formatValue(1e-310,'##0.0E+00')).toBe('100,0E-312');
  expect(isEditableNumberFormat('##0.0E+0')).toBe(true);
});
