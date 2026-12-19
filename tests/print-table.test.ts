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

it('fits wide sheets to printable landscape A4 while preserving column ratios', () => {
  const sh = newSheet('Wide');
  sh.cells['0,1'] = {v:1};
  sh.colW = {0:1200,1:600};
  const div = document.createElement('div');
  div.innerHTML = printTable(sh, () => 1);
  const widths = Array.from(div.querySelectorAll('col'), col => parseFloat(col.style.width));
  expect(widths[0] / widths[1]).toBeCloseTo(2);
  expect(widths[0] + widths[1]).toBeCloseTo(273 * 96 / 25.4);
});

it('includes spilled formula results beyond the last ordinary cell', () => {
  const sh = newSheet('Spill');
  sh.cells['0,0'] = {f:'SEQUENCE(2,2)'};
  const html = printTable(sh, () => 1, new Map([['0,1',2],['1,0',3],['1,1',4]]));
  expect(html).toContain('>4</td>');
  expect(html.match(/<td /g)).toHaveLength(4);
});
