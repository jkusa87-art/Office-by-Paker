import {it,expect} from 'vitest';
import {makeTable,tableRangeCsv,tableRangeTsv,pasteTableData} from '../src/slides/model';
it('P19-056 slide table clipboard preserves a literal initial BOM in CSV and TSV',()=>{
 const source=makeTable(2,2);source.cells=[['\uFEFFabc','second'],['third','fourth']];
 const range={r1:0,c1:0,r2:1,c2:1};
 for(const format of ['csv','tsv'] as const){
  const text=(format==='csv'?tableRangeCsv:tableRangeTsv)(source,range);
  expect(text?.startsWith('"\uFEFFabc"')).toBe(true);
  expect(pasteTableData(makeTable(2,2),0,0,text!,format)?.cells).toEqual(source.cells);
 }
 expect(source.cells[0][0]).toBe('\uFEFFabc');
});
