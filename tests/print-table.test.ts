import { it, expect } from 'vitest';
import { printTable } from '../src/sheets/printTable';
import { newSheet } from '../src/sheets/model';

it('prints visible cells only and adjusts merged ranges and dimensions', () => {
  const sh = newSheet('Test');
  sh.hidden = {1:true};
  sh.hiddenCols = {1:true};
  sh.merges = [{r1:0,c1:0,r2:2,c2:2}];
  sh.colW[2] = 170;
  sh.rowH = {2:41};
  sh.cells = {'0,0':{v:'A',s:{wrap:true}}, '1,3':{v:'hidden'}, '3,1':{v:'hidden'}};
  const html = printTable(sh, (r,c) => sh.cells[r+','+c].v!);
  expect(html).not.toContain('hidden');
  expect(html).toContain('colspan="2" rowspan="2"');
  expect(html).toContain('width:170px');
  expect(html).toContain('height:41px');
  expect(html).toContain('white-space:pre-wrap');
});
