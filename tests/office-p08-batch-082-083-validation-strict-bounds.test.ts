import {expect,it} from 'vitest';
import {newSheet} from '../src/sheets/model';
import {readRules,writeRules,validateInput,dvFromOds,dvToOds,type Validation} from '../src/sheets/rules';
const ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const parse=(xml:string)=>new DOMParser().parseFromString('<worksheet xmlns="'+ns+'">'+xml+'</worksheet>','application/xml');
const rect={r1:0,c1:0,r2:0,c2:0};

it('preserves strict XLSX and ODS numeric limits rather than accepting the boundary',()=>{
  const xml='<dataValidations count="3">'+
    '<dataValidation type="decimal" operator="greaterThan" sqref="A1"><formula1>2.5</formula1></dataValidation>'+
    '<dataValidation type="whole" operator="lessThan" sqref="B1"><formula1>7</formula1></dataValidation>'+
    '<dataValidation type="whole" operator="equal" sqref="C1"><formula1>4</formula1></dataValidation></dataValidations>';
  const sh=newSheet('S');
  readRules(parse(xml),null,sh);
  const [lo,hi,eq]=sh.dv!;
  expect(validateInput(lo,'2.5')).not.toBeNull();
  expect(validateInput(lo,'2.500001')).toBeNull();
  expect(validateInput(hi,'7')).not.toBeNull();
  expect(validateInput(hi,'6')).toBeNull();
  expect(validateInput(eq,'4')).toBeNull();
  expect(validateInput(eq,'3')).not.toBeNull();
  expect(validateInput(eq,'5')).not.toBeNull();
  const out=writeRules([sh]).sheetXml[0];
  expect(out).toContain('operator="greaterThan"');
  expect(out).toContain('operator="lessThan"');
  const round=newSheet('Round');
  readRules(parse(out),null,round);
  expect(round.dv).toEqual(sh.dv);
  const odsLo=dvFromOds(dvToOds(lo))!;
  const odsHi=dvFromOds(dvToOds(hi))!;
  expect(odsLo).toEqual({kind:'decimal',min:2.5,minExclusive:true});
  expect(odsHi).toEqual({kind:'whole',max:7,maxExclusive:true});
  const mixed:Validation={...rect,kind:'decimal',min:1,max:4,minExclusive:true};
  const mixedOut=newSheet('Mixed'); mixedOut.dv=[mixed];
  const mixedAgain=newSheet('Mixed again');
  readRules(parse(writeRules([mixedOut]).sheetXml[0]),null,mixedAgain);
  expect(mixedAgain.dv).toEqual([mixed]);
  expect(dvFromOds(dvToOds(mixed))).toEqual({kind:'decimal',min:1,max:4,minExclusive:true});
});

it('round trips no-bound numeric validation without introducing a zero maximum',()=>{
  const sh=newSheet('S');
  sh.dv=[{...rect,kind:'whole'},{...rect,c1:1,c2:1,kind:'decimal'}];
  const xml=writeRules([sh]).sheetXml[0];
  expect(xml).toContain('AND(ISNUMBER(A1),A1=TRUNC(A1))');
  expect(xml).toContain('ISNUMBER(B1)');
  expect(xml).not.toContain('lessThanOrEqual');
  const out=newSheet('S');
  readRules(parse(xml),null,out);
  expect(out.dv).toEqual(sh.dv);
  const [whole,decimal]=out.dv!;
  expect(validateInput(whole,'100')).toBeNull();
  expect(validateInput(whole,'-30')).toBeNull();
  expect(validateInput(whole,'1.2')).not.toBeNull();
  expect(validateInput(decimal,'3.14')).toBeNull();
  expect(validateInput(decimal,'abc')).not.toBeNull();
});
