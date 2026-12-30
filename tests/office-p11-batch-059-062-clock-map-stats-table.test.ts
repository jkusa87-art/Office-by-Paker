import {it,expect,vi} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {selectionStats} from '../src/sheets/selectionStats';
import {distributeTable,type El} from '../src/slides/model';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';

it('P11-059: NOW returns local wall time, including a date rollover, not UTC',()=>{
  vi.useFakeTimers();
  vi.setSystemTime(new Date('2026-12-30T23:30:00Z'));
  const offset=vi.spyOn(Date.prototype,'getTimezoneOffset').mockReturnValue(-120);
  try{
    const wb=newWorkbook();setCell(wb.sheets[0],0,0,{f:'NOW()'});
    setCell(wb.sheets[0],0,1,{f:'NOW(1)'});
    const ev=new Evaluator(wb);
    expect(ev.value(0,0,0)).toBeCloseTo(Date.UTC(2026,11,31,1,30)/86400000+25569,9);
    expect(String(ev.value(0,0,1))).toBe('#ARG!');
  }finally{offset.mockRestore();vi.useRealTimers();}
});
it('P11-060: MAP rejects mismatched shapes instead of truncating or injecting blanks, while equal shapes round-trip',async()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,0,0,{v:3});setCell(sh,1,0,{v:4});setCell(sh,0,1,{v:5});setCell(sh,1,1,{v:6});
  setCell(sh,0,3,{f:'MAP(A1:A2,B1:B2,LAMBDA(x,y,x*y))'});
  setCell(sh,0,4,{f:'MAP(A1,B1:B2,LAMBDA(x,y,x*y))'});
  setCell(sh,0,5,{f:'MAP(A1:A2,B1,LAMBDA(x,y,x*y))'});
  setCell(sh,0,6,{f:'MAP(A1:A2,B1:B2,LAMBDA(x,x))'});
  const check=(copy:typeof wb)=>{
    const ev=new Evaluator(copy);expect(ev.value(0,0,3)).toBe(15);expect(ev.value(0,1,3)).toBe(24);
    for(const c of [4,5,6])expect(String(ev.value(0,0,c))).toBe('#ARG!');
  };
  check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
});
it('P11-061: sparse selection stats ignore noncanonical coordinate aliases just like dense selection',()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];setCell(sh,1,0,{v:7});setCell(sh,2,0,{v:3});
  sh.cells['01,0']={v:99};sh.cells['1,00']={v:99};sh.cells['1,0,0']={v:99};
  const ev=new Evaluator(wb),expected={n:2,sum:10,mean:5,count:2};
  expect(selectionStats(sh,ev,0,{r1:0,c1:0,r2:3,c2:0})).toEqual(expected);
  expect(selectionStats(sh,ev,0,{r1:0,c1:0,r2:2000,c2:0})).toEqual(expected);
});
it('P11-062: distribute table refuses unrepresentable absolute geometry atomically',()=>{
  const table:El={id:'t',type:'table',x:0,y:0,w:Number.MIN_VALUE,h:50,cells:[['a','b'],['c']],colW:[0.7,0.3]};
  const before=JSON.stringify(table);
  expect(distributeTable(table,'columns')).toBe(false);expect(JSON.stringify(table)).toBe(before);
  table.w=100;distributeTable(table,'columns');
  expect(table.colW).toEqual([0.5,0.5]);expect(table.cells).toEqual([['a','b'],['c','']]);
});
