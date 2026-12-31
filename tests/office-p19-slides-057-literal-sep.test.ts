import {it,expect} from 'vitest';
import {makeTable,tableRangeCsv,pasteTableData} from '../src/slides/model';
it('P19-057 literal first sep directive cell remains data in a one-column CSV table',()=>{
 for(const literal of ['sep=,','sep=;','sep=|','SEP=\t']){
  const source=makeTable(2,1);source.cells=[[literal],['second']];
  const csv=tableRangeCsv(source,{r1:0,c1:0,r2:1,c2:0})!;
  expect(csv.startsWith('sep=,\r\n')).toBe(true);
  expect(pasteTableData(makeTable(2,1),0,0,csv,'csv')?.cells).toEqual(source.cells);
 }
});
