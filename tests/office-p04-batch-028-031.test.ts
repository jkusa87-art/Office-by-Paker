import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {expandToc,type PMNode} from '../src/io/util';
import {makeTable,distributeTable} from '../src/slides/model';

it('P04-028 LARGE/SMALL use integer rank, never undefined for fractional k',()=>{
  const wb=newWorkbook(), sh=wb.sheets[0];
  [10,20,30].forEach((v,r)=>setCell(sh,r,0,{v}));
  ['LARGE(A1:A3,1.9)','SMALL(A1:A3,2.9)','LARGE(A1:A3,0.9)','SMALL(A1:A3,4)'].forEach((f,r)=>setCell(sh,r,1,{f}));
  const e=new Evaluator(wb);
  expect(e.value(0,0,1)).toBe(30);
  expect(e.value(0,1,1)).toBe(20);
  expect(String(e.value(0,2,1))).toBe('#LICZBA!');
  expect(String(e.value(0,3,1))).toBe('#LICZBA!');
});

it('P04-029 ROW and COLUMN accept ranges in scalar formulas and reject invalid sheet references',()=>{
  const wb=newWorkbook(), sh=wb.sheets[0];
  ['ROW(C4:D8)','COLUMN(C4:D8)','ROW(Missing!A1)','COLUMN(XFE1)'].forEach((f,r)=>setCell(sh,r,0,{f}));
  const e=new Evaluator(wb);
  expect(e.value(0,0,0)).toBe(4);
  expect(e.value(0,1,0)).toBe(3);
  expect(String(e.value(0,2,0))).toBe('#ADR!');
  expect(String(e.value(0,3,0))).toBe('#ADR!');
});

it('P04-030 exported contents and figure lists preserve word boundaries at manual line breaks',()=>{
  const text=(text:string):PMNode=>({type:'text',text});
  const doc:PMNode={type:'doc',content:[
    {type:'heading',attrs:{level:1},content:[text('Sales'),{type:'hardBreak'},text('2026')]},
    {type:'paragraph',content:[text('Rysunek 1'),{type:'hardBreak'},text('Plan')]},
    {type:'toc'},{type:'lof'}
  ]};
  const out=expandToc(doc);
  expect(out.content?.[3]?.content?.[0]?.text).toBe('Sales 2026');
  expect(out.content?.[5]?.content?.[0]?.text).toBe('Rysunek 1 Plan');
});

it('P04-031 distributes all columns and rows of uneven presentation tables without losing cells',()=>{
  const table=makeTable(2,2);
  table.cells=[[],['A','B','C']];
  distributeTable(table,'columns');
  expect(table.cells).toEqual([['','',''],['A','B','C']]);
  expect(table.colW).toEqual([1/3,1/3,1/3]);
  distributeTable(table,'rows');
  expect(table.rowH).toEqual([0.5,0.5]);
});
