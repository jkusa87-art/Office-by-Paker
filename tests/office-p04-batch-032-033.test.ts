import {it,expect} from 'vitest';
import {readChartData} from '../src/sheets/chart';
import {buildPivot} from '../src/sheets/pivot';

it('P04-032 a single-row chart retains numeric values and does not invent a header',()=>{
  const row=['Jan',5,'missing'];
  const d=readChartData((_,c)=>row[c],{r1:0,c1:0,r2:0,c2:2});
  expect(d.meta?.headerRow).toBe(false);
  expect(d.cats).toEqual(['Jan']);
  expect(d.series).toEqual([{col:1,name:'Seria 1',vals:[5]}]);
});

it('P04-033 literal empty-category captions never combine with blank pivot rows or columns',()=>{
  const src=[['Row','Col','Value'],['','',2],['(puste)','(puste)',7],['"(puste)"','"(puste)"',3]];
  const rows=buildPivot(src,{rowField:0,colField:null,valField:2,fn:'sum'});
  expect(rows).toContainEqual(['(puste)',2]);
  expect(rows).toContainEqual(['"(puste)"',3]);
  expect(rows).toContainEqual(['""(puste)""',7]);
  expect(rows.at(-1)).toEqual(['Razem',12]);
  const both=buildPivot(src,{rowField:0,colField:1,valField:2,fn:'sum'});
  const header=both[0], row=both.find(r=>r[0]==='(puste)')!;
  expect(row[header.indexOf('(puste)')]).toBe(2);
  expect(row[header.indexOf('""(puste)""')]).toBeNull();
  expect(both.at(-1)?.at(-1)).toBe(12);
});
