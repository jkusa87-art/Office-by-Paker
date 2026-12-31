import {describe,it,expect} from 'vitest';
import {transformTable} from '../src/writer/tableOperationsModel';
import type {PMNode} from '../src/io/util';
describe('P19-089: exact scientific numeric table sorting',()=>{
 it('sorts exponent values, trailing decimal points and tiny nonzero amounts with stable ties and blank rows last',()=>{
  const vals=['1e3','1.001e3','2.','0','1e-400','-2.','-1e3','1000',''];
  const make=(v:string):PMNode=>({type:'tableRow',content:[{type:'tableCell',content:[{type:'paragraph',content:v?[{type:'text',text:v}]:[]}]}]});
  const table:PMNode={type:'table',content:vals.map(make)};
  const original=JSON.stringify(table);
  const values=(t:PMNode)=>t.content!.map(r=>r.content![0].content![0].content?.[0]?.text??'');
  expect(values(transformTable(table,{row:0,column:0},'sort-asc')!.table)).toEqual(['-1e3','-2.','0','1e-400','2.','1e3','1000','1.001e3','']);
  expect(values(transformTable(table,{row:0,column:0},'sort-desc')!.table)).toEqual(['1.001e3','1e3','1000','2.','1e-400','0','-2.','-1e3','']);
  expect(JSON.stringify(table)).toBe(original);
 });
});
