import {expect,it} from 'vitest';
import {transformTable} from '../src/writer/tableOperationsModel';
import type {PMNode} from '../src/io/util';
const text=(text:string,deleted=false):PMNode=>({type:'text',text,...(deleted?{marks:[{type:'deletion',attrs:{id:'r1'}}]}:{})});
const row=(content:PMNode[]):PMNode=>({type:'tableRow',content:[{type:'tableCell',content:[{type:'paragraph',content}]}]});
it('P19-026: table sorting ignores deleted revision text but preserves it in the moved row',()=>{
 const a=row([text('Z',true),text('A')]),b=row([text('B')]);
 const table:PMNode={type:'table',content:[b,a]},before=structuredClone(table);
 const sorted=transformTable(table,{row:1,column:0},'sort-asc')!;
 expect(sorted.table.content).toEqual([a,b]);
 expect(sorted.row).toBe(0);
 expect(table).toEqual(before);
});
it('P19-027: table sort uses visible merge-field and equation text rather than treating those cells as blank',()=>{
 const merge=(name:string)=>row([{type:'mergeField',attrs:{name}}]);
 const equation=(src:string)=>row([{type:'equation',attrs:{src}}]);
 for(const [a,b] of [[merge('A'),merge('Z')],[equation('a'),equation('z')]]){
  const table:PMNode={type:'table',content:[b,a]};
  const sorted=transformTable(table,{row:1,column:0},'sort-asc')!;
  expect(sorted.table.content).toEqual([a,b]);
  expect(sorted.row).toBe(0);
 }
});
