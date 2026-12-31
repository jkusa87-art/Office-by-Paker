import {it,expect} from 'vitest';
import {buildPivotTable,pivotCategories,pivotCategoryKey,buildPivot} from '../src/sheets/pivot';
import type {PivotTableSpec} from '../src/sheets/pivot';
import {writePivotTable} from '../src/sheets/pivotConfig';
import {newSheet} from '../src/sheets/model';
import {Err} from '../src/sheets/formula';

const data:unknown[][]=[
  ['Region','Miasto','Rok','Kwartał','Produkt','Sprzedaż','Sztuki'],
  ['N','A',2025,'Q1','Herbata',10,1],['N','A',2025,'Q2','Herbata',30,3],
  ['N','B',2025,'Q1','Kawa',20,2],['S','C',2026,'Q1','Herbata',40,4],
  ['S','C',2026,'Q2','Kawa',50,5],['N','A',2026,'Q1','Herbata',60,6]
];
const spec:PivotTableSpec={rows:[{field:0}],columns:[],measures:[{field:5,fn:'sum'}]};
it('P17-011 groups rows by an ordered hierarchy of multiple dimensions, not concatenated labels',()=>{
  const result=buildPivotTable(data,{...spec,rows:[{field:0},{field:1}]});
  expect(result.matrix).toEqual([
    ['Region','Miasto','Suma: Sprzedaż'],['N','A',100],['N','B',20],['S','C',90],['Razem',null,210]
  ]);
  const collisions=buildPivotTable([['A','B','V'],['a|b','c',1],['a','b|c',2]],{
    rows:[{field:0},{field:1}],columns:[],measures:[{field:2,fn:'sum'}]
  });
  expect(collisions.matrix.slice(1,-1)).toEqual([['a','b|c',2],['a|b','c',1]]);
});
it('P17-012 groups columns by multiple fields with separate header levels and cross-tabulation',()=>{
  const out=buildPivotTable(data,{...spec,columns:[{field:2},{field:3}]});
  expect(out.headerRows).toBe(3);
  expect(out.matrix).toEqual([
    ['Rok','2025','2025','2026','2026','Razem'],
    ['Kwartał','Q1','Q2','Q1','Q2',null],
    ['Region','Suma: Sprzedaż','Suma: Sprzedaż','Suma: Sprzedaż','Suma: Sprzedaż','Suma: Sprzedaż'],
    ['N',30,30,60,null,120],['S',null,null,40,50,90],['Razem',30,30,100,50,210]
  ]);
});
it('P17-013 supports independent multiple measures including differing aggregations of the same field',()=>{
  const out=buildPivotTable(data,{...spec,measures:[{field:5,fn:'sum'},{field:5,fn:'avg',caption:'Średnia sprzedaż'},{field:6,fn:'countNums'}]});
  expect(out.matrix).toEqual([
    ['Region','Suma: Sprzedaż','Średnia sprzedaż','Liczba wartości liczbowych: Sztuki'],
    ['N',120,30,4],['S',90,45,2],['Razem',210,35,6]
  ]);
  const duplicates=buildPivotTable(data,{...spec,measures:[{field:5,fn:'sum'},{field:5,fn:'sum'}]});
  expect(duplicates.matrix[0]).toEqual(['Region','Suma: Sprzedaż','Suma: Sprzedaż (2)']);
});
it('P17-014 applies multiple typed filters before aggregation and distinguishes blank, literal and numeric text',()=>{
  const values:unknown[][]=[['Group','Type','Mark','Value'],['A',1,'x',10],['A','1','x',20],['A',1,'y',30],['B',null,'x',40],['B','(puste)','x',50]];
  const keys=pivotCategories(values,1);
  expect(new Set(keys.map(k=>k.label)).size).toBe(4);
  expect(keys.map(k=>k.key)).toContain(pivotCategoryKey(1));
  const result=buildPivotTable(values,{
    rows:[{field:0}],columns:[],measures:[{field:3,fn:'sum'}],
    filters:[{field:1,include:[pivotCategoryKey(1),pivotCategoryKey(null)]},{field:2,include:[pivotCategoryKey('x')]}]
  });
  expect(result.includedRows).toBe(2);
  expect(result.matrix).toEqual([['Group','Suma: Value'],['A',10],['B',40],['Razem',50]]);
  expect(()=>buildPivotTable(values,{rows:[],columns:[],measures:[{field:3,fn:'sum'}],filters:[{field:1,include:[]}]})).toThrow();
});
it('P17-015 calculates row subtotals from raw observations, preserving weighted averages',()=>{
  const out=buildPivotTable(data,{...spec,rows:[{field:0,subtotal:true},{field:1}],measures:[{field:5,fn:'avg'}]});
  expect(out.matrix[1][2]).toBeCloseTo(100/3,12);
  expect(out.matrix[2]).toEqual(['N','B',20]);
  expect(out.matrix[3]).toEqual(['N','Razem',30]);
  expect(out.matrix[5]).toEqual(['S','Razem',45]);
  expect(out.matrix.at(-1)).toEqual(['Razem',null,35]);
  expect(out.rowKinds).toEqual(['detail','detail','detail','subtotal','detail','subtotal','grand']);
});
it('P17-016 calculates column subtotals from original records and keeps hierarchical headings',()=>{
  const out=buildPivotTable(data,{...spec,columns:[{field:2,subtotal:true},{field:3}],measures:[{field:5,fn:'avg'}]});
  expect(out.columnKinds).toEqual(['detail','detail','detail','subtotal','detail','detail','subtotal','grand']);
  expect(out.matrix[1]).toEqual(['Kwartał','Q1','Q2','Razem','Q1','Q2','Razem',null]);
  expect(out.matrix.at(-1)).toEqual(['Razem',15,30,20,50,50,50,35]);
});
it('P17-017 controls bottom and right grand totals independently, without duplicating an empty dimension',()=>{
  const noTotals=buildPivotTable(data,{...spec,columns:[{field:2}],bottomTotal:false,rightTotal:false});
  expect(noTotals.matrix).toEqual([['Rok','2025','2026'],['Region','Suma: Sprzedaż','Suma: Sprzedaż'],['N',60,60],['S',null,90]]);
  const bottomOnly=buildPivotTable(data,{...spec,columns:[{field:2}],rightTotal:false});
  expect(bottomOnly.matrix.at(-1)).toEqual(['Razem',60,150]);
  const rightOnly=buildPivotTable(data,{...spec,columns:[{field:2}],bottomTotal:false});
  expect(rightOnly.matrix.at(-1)).toEqual(['S',null,90,90]);
  expect(buildPivotTable(data,{...spec,rows:[],columns:[]}).matrix).toEqual([['Wszystkie dane','Suma: Sprzedaż'],['Wszystkie dane',210]]);
});
it('P17-018 sorts each level independently, including original source order',()=>{
  const input=[['Region','City','Value'],['S','D',1],['N','B',2],['N','A',3],['S','C',4]];
  const out=buildPivotTable(input,{rows:[{field:0,order:'source'},{field:1,order:'asc'}],columns:[],measures:[{field:2,fn:'sum'}]});
  expect(out.matrix.slice(1,-1)).toEqual([['S','C',4],['S','D',1],['N','A',3],['N','B',2]]);
  const descending=buildPivotTable(input,{rows:[{field:0,order:'desc'},{field:1,order:'desc'}],columns:[],measures:[{field:2,fn:'sum'}]});
  expect(descending.matrix.slice(1,-1)).toEqual([['S','D',1],['S','C',4],['N','B',2],['N','A',3]]);
});
it('P17-019 shows row, column and grand-total percentages independently of visible totals and formats numeric output',()=>{
  const out=buildPivotTable(data,{...spec,columns:[{field:2}],bottomTotal:false,rightTotal:false,measures:[
    {field:5,fn:'sum',display:'rowPercent'},{field:5,fn:'sum',display:'columnPercent'},{field:5,fn:'sum',display:'grandPercent'}
  ]});
  expect(out.matrix[2]).toEqual(['N',0.5,1,60/210,0.5,0.4,60/210]);
  expect(out.matrix[3]).toEqual(['S',null,null,null,1,0.6,90/210]);
  const sh=newSheet('Przestawna');writePivotTable(sh,out);
  expect(sh.cells['2,1'].v).toBe(0.5);
  expect(sh.cells['2,1'].s?.fmt).toBe('0.00%');
  expect(sh.cells['3,1']).toBeUndefined();
  expect(()=>writePivotTable(sh,out)).toThrow();
});
it('P17-020 optionally coerces decimal text for value aggregations without changing strict count-numbers and guards dimensions',()=>{
  const input:unknown[][]=[['Group','Value'],['A',2],['A','3,5'],['A','0x10'],['A',true],['A',null]];
  const base:PivotTableSpec={rows:[{field:0}],columns:[],measures:[{field:1,fn:'sum'},{field:1,fn:'countNums'}]};
  expect(buildPivotTable(input,base).matrix[1]).toEqual(['A',2,1]);
  expect(buildPivotTable(input,{...base,numericText:true}).matrix[1]).toEqual(['A',5.5,1]);
  expect(()=>buildPivotTable(input,{...base,columns:[{field:0}]})).toThrow();
  expect(()=>buildPivotTable([['G','V'],['A',new Err('#N/D!')]],base)).toThrow();
  const wide=[['R','C','V'],...Array.from({length:16385},(_,i)=>['A',i,1])];
  expect(()=>buildPivotTable(wide,{rows:[{field:0}],columns:[{field:1}],measures:[{field:2,fn:'sum'}]})).toThrow();
  expect(buildPivot(input,{rowField:0,colField:null,valField:1,fn:'sum'})[1]).toEqual(['A',5.5]);
});
