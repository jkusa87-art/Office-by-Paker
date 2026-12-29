import { expect, it } from 'vitest';
import { newWorkbook, setCell } from '../src/sheets/model';
import { Evaluator } from '../src/sheets/formula';

function check(cases:[string,number|string][], setup?:(wb:ReturnType<typeof newWorkbook>)=>void){
  const wb=newWorkbook(), sh=wb.sheets[0];
  setup?.(wb);
  cases.forEach(([f],r)=>setCell(sh,r,5,{f}));
  const e=new Evaluator(wb);
  cases.forEach(([f,want],r)=>{
    const v=e.value(0,r,5);
    expect(typeof v==='number'?v:String(v),f).toBe(want);
  });
}

it('XLOOKUP enforces binary ordering and uses binary matches with genuine not-found fallback',()=>{
  check([
    ['XLOOKUP(4,A1:A3,B1:B3,"missing",0,2)','four'],
    ['XLOOKUP(3,A1:A3,B1:B3,"missing",1,2)','four'],
    ['XLOOKUP(3,A1:A3,B1:B3,"missing",-1,2)','two'],
    ['XLOOKUP(8,A1:A3,B1:B3,"missing",0,2)','missing'],
    ['XLOOKUP(3,C1:C3,D1:D3,"missing",-1,-2)','two'],
    ['XLOOKUP(3,C1:C3,D1:D3,"missing",1,-2)','four'],
    ['XLOOKUP(4,C1:C3,D1:D3,"missing",0,2)','#N/D!'],
    ['XLOOKUP(4,A1:A3,B1:B3,"missing",0,-2)','#N/D!'],
    ['XMATCH(3,A1:A3,1,2)',2],
    ['XMATCH(3,C1:C3,-1,-2)',3],
  ],wb=>{
    const sh=wb.sheets[0];
    [2,4,6].forEach((v,r)=>setCell(sh,r,0,{v}));
    ['two','four','six'].forEach((v,r)=>setCell(sh,r,1,{v}));
    [6,4,2].forEach((v,r)=>setCell(sh,r,2,{v}));
    ['six','four','two'].forEach((v,r)=>setCell(sh,r,3,{v}));
  });
});

it('ISOWEEKNUM validates its single date just like WEEKNUM mode 21',()=>{
  check([
    ['ISOWEEKNUM(DATE(2021,1,1))',53],
    ['ISOWEEKNUM(DATE(2024,1,1))',1],
    ['ISOWEEKNUM()','#ARG!'],['ISOWEEKNUM(1,2)','#ARG!'],
    ['ISOWEEKNUM(-1)','#LICZBA!'],['ISOWEEKNUM(2958466)','#LICZBA!'],
    ['WEEKNUM(-1,21)','#LICZBA!'],
  ]);
});

it('time components round to the nearest second at millisecond precision and wrap at midnight',()=>{
  check([
    ['SECOND(59.5/86400)',0],
    ['MINUTE(TIMEVALUE("00:00:59.499"))',0],
    ['SECOND(TIMEVALUE("00:00:59.499"))',59],
    ['MINUTE(TIMEVALUE("00:00:59.500"))',1],
    ['SECOND(TIMEVALUE("00:00:59.500"))',0],
    ['HOUR(TIMEVALUE("23:59:59.499"))',23],
    ['HOUR(TIMEVALUE("23:59:59.500"))',0],
    ['HOUR(TIMEVALUE("23:59:59.999"))',0],
    ['MINUTE(TIMEVALUE("23:59:59.999"))',0],
    ['SECOND(TIMEVALUE("23:59:59.999"))',0],
    ['MINUTE(TIMEVALUE("12:34:59.500"))',35],
    ['SECOND(DATE(2024,1,1)+TIMEVALUE("00:00:59.500"))',0],
    ['SECOND(DATE(2024,1,1)+TIMEVALUE("12:34:59.001"))',59],
    ['HOUR(DATE(2024,1,1)+TIMEVALUE("23:59:59.500"))',0],
    ['ROUND(TIMEVALUE("23:59:59.999")*86400000,0)',86399999],
    ['HOUR(TIME(12,0,0))',12],
    ['SECOND(TIME(12,34,59))',59],
  ]);
});
