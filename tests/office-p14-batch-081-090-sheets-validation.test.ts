import {expect,it} from 'vitest';
import {newSheet,newWorkbook,calendarInput,MAX_ROWS,MAX_COLS} from '../src/sheets/model';
import {planSingleCellWrite} from '../src/sheets/fill';
import {conditionalColor,dvFromOds,dvToOds,readRules,writeRules,validateInput,validationBounds,type Validation} from '../src/sheets/rules';
import {searchCellCoordinates} from '../src/sheets/selectionStats';

const rect={r1:0,c1:0,r2:0,c2:0};
const ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const parse=(xml:string)=>new DOMParser().parseFromString('<worksheet xmlns="'+ns+'">'+xml+'</worksheet>','application/xml');
function round(rule:Validation):Validation {
  const sh=newSheet('S');sh.dv=[rule];
  const out=newSheet('S');readRules(parse(writeRules([sh]).sheetXml[0]),null,out);
  return out.dv![0];
}
function edit(rule:Validation,v:unknown){
  const wb=newWorkbook();wb.sheets[0].dv=[rule];
  return planSingleCellWrite(wb,0,0,0,{v:v as string|number|boolean}).ok;
}

it('P14-081 enforces text lengths including spaces and preserves native XLSX/ODS rules',()=>{
  const rule:Validation={...rect,kind:'textLength',min:2,max:4};
  expect(edit(rule,'AB')).toBe(true);
  expect(edit(rule,'    ')).toBe(true);
  expect(edit(rule,'x')).toBe(false);
  expect(edit(rule,'12345')).toBe(false);
  expect(edit(rule,'')).toBe(true);
  expect(round(rule)).toEqual(rule);
  expect(dvFromOds(dvToOds(rule))).toEqual({kind:'textLength',min:2,max:4});
  expect(dvFromOds('of:cell-content-text-length()<=10')).toEqual({kind:'textLength',max:10});
});
it('P14-082 validates calendar serials, not malformed dates or text that looks like a date',()=>{
  const min=calendarInput('2026-12-01')!.v as number,max=calendarInput('2026-12-31')!.v as number;
  const rule:Validation={...rect,kind:'date',min,max};
  expect(edit(rule,min)).toBe(true);
  expect(edit(rule,max+1)).toBe(false);
  expect(edit(rule,'2026-12-02')).toBe(false);
  expect(validateInput(rule,'02.12.2026')).toBe(null);
  expect(validateInput(rule,'31.02.2026')).toBe('Wpisz poprawną datę.');
  expect(round(rule)).toEqual(rule);
  expect(dvFromOds(dvToOds(rule))).toEqual({kind:'date',min,max});
});
it('P14-083 accepts clock serials while excluding negative and multi-day durations',()=>{
  const rule:Validation={...rect,kind:'time',min:0.25,max:0.75};
  expect(validateInput(rule,'12:00')).toBe(null);
  expect(edit(rule,0.5)).toBe(true);
  expect(edit(rule,1.5)).toBe(false);
  expect(edit(rule,-0.5)).toBe(false);
  expect(edit(rule,'12:00')).toBe(false);
  expect(validateInput(rule,'25:00')).toBe('Wpisz poprawną godzinę.');
  expect(round(rule)).toEqual(rule);
  expect(dvFromOds(dvToOds(rule))).toEqual({kind:'time',min:0.25,max:0.75});
});
it('P14-084 forbids exactly one selected value and interoperates via notEqual',()=>{
  const rule:Validation={...rect,kind:'whole',min:3,exclude:'equal'};
  expect(edit(rule,3)).toBe(false);expect(edit(rule,2)).toBe(true);expect(edit(rule,4)).toBe(true);
  expect(round(rule)).toEqual(rule);
  expect(dvFromOds(dvToOds(rule))).toEqual({kind:'whole',min:3,exclude:'equal'});
});
it('P14-085 excludes an inclusive interval without reversing its bounds or weakening type checks',()=>{
  const rule:Validation={...rect,kind:'decimal',min:2.5,max:7.5,exclude:'between'};
  expect(edit(rule,2.5)).toBe(false);expect(edit(rule,7.5)).toBe(false);
  expect(edit(rule,2.49)).toBe(true);expect(edit(rule,7.51)).toBe(true);
  expect(edit(rule,'tekst')).toBe(false);
  expect(round(rule)).toEqual(rule);
  expect(dvFromOds(dvToOds(rule))).toEqual({kind:'decimal',min:2.5,max:7.5,exclude:'between'});
});
it('P14-086 retains exclusive limits through form normalization and mixed-bound round trips',()=>{
  const bounds=validationBounds('decimal','1','5',undefined,true,false)!;
  const rule:Validation={...rect,...bounds};
  expect(bounds.minExclusive).toBe(true);
  expect(edit(rule,1)).toBe(false);expect(edit(rule,5)).toBe(true);
  expect(round(rule)).toEqual(rule);
  expect(validationBounds('textLength','1','1',undefined,true,false)).toBe(null);
  const time:Validation={...rect,...validationBounds('time','06:00','18:00',undefined,false,true)!};
  expect(round(time)).toEqual(time);
  expect(edit(time,0.75)).toBe(false);
  expect(dvFromOds(dvToOds(time))).toEqual({kind:'time',min:0.25,max:0.75,maxExclusive:true});
});
it('P14-087 does not convert invalid or unsupported native bounds into loose validation',()=>{
  const records=['operator="greaterThan" sqref="A1"><formula1>\u0024B\u00241</formula1>',
    'operator="between" sqref="A2"><formula1>2</formula1>',
    'operator="mystery" sqref="A3"><formula1>3</formula1>',
    'operator="notBetween" sqref="A4"><formula1>9</formula1><formula2>1</formula2>',
    'operator="lessThan" sqref="A5"><formula1>10</formula1>'];
  const sh=newSheet('S');
  readRules(parse(records.map(x=>'<dataValidation type="decimal" '+x+'</dataValidation>').join('')),null,sh);
  expect(sh.dv).toEqual([{r1:4,c1:0,r2:4,c2:0,kind:'decimal',max:10,maxExclusive:true}]);
  expect(dvFromOds('of:cell-content-is-decimal-number() and cell-content()>[.B1]')).toBe(null);
  expect(validationBounds('whole','0x10','',undefined)).toBe(null);
  expect(validationBounds('decimal','5','', 'between')).toBe(null);
});
it('P14-089 normalizes only valid conditional display colors and rejects injected attributes',()=>{
  expect(conditionalColor('rgb(100%,0%,50%)')).toBe('#ff0080');
  expect(conditionalColor('#AbC')).toBe('#aabbcc');
  expect(conditionalColor('red" data-injected="1')).toBeUndefined();
  expect(conditionalColor('red;background:url(https://example.invalid/)')).toBeUndefined();
  expect(conditionalColor(42)).toBeUndefined();
});
it('P14-090 searches only canonical editable cells, excluding alias keys, notes and inaccessible coordinates',()=>{
  const sh=newSheet('S');
  sh.cells={'2,1':{f:'SUM(A1)'},'0,0':{v:0},'1,0':{v:false},'2,2':{v:''},
    '0,1':{s:{b:true}},'1,1':{note:'notatka'},'01,0':{v:'alias'},'0,0,1':{v:'alias'},
    '-1,1':{v:'bad'},[MAX_ROWS+',0']:{v:'outside'},['0,'+MAX_COLS]:{v:'outside'},'oops':{v:'bad'}};
  expect(searchCellCoordinates(sh)).toEqual([[0,0],[1,0],[2,1],[2,2]]);
});
