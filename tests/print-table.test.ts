import { sparkSvg } from '../src/sheets/rules';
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

const range = {r1:0,c1:0,r2:0,c2:1};

it('prints the selected typeface without creating extra attributes', () => {
  const sh = newSheet('Font');
  sh.cells['0,0'] = {v:1,s:{font:'Times New Roman'}};
  expect(printTable(sh,()=>1)).toContain('Times New Roman');
  sh.cells['0,0'].s!.font = 'A" title="B';
  expect(printTable(sh,()=>1)).not.toContain(' title="B');
});

it('prints individual colored borders with their thickness', () => {
  const sh = newSheet('Borders');
  sh.cells['0,0'] = {v:1,s:{bd:'bl',bw:'thick',bc:'#123456'}};
  const html = printTable(sh,()=>1);
  expect(html).toContain('border-left:3px solid #123456');
  expect(html).toContain('border-bottom:3px solid #123456');
  expect(html).not.toContain('border-top');
});

it('applies conditional emphasis over manual formatting', () => {
  const sh = newSheet('Rule');
  sh.cells['0,0'] = {v:3,s:{bg:'red'}};
  sh.cf = [{...range,op:'gt',v1:'1',bg:'green',color:'white',b:true}];
  const html = printTable(sh,()=>3);
  for (const style of ['background:green','color:white','font-weight:700']) expect(html).toContain(style);
});

it('prints color scales including spilled values', () => {
  const sh = newSheet('Scale');
  sh.cells['0,0'] = {v:5};
  sh.scales = [{...range,colors:['#ffffff','#000000']}];
  const html = printTable(sh,()=>5,new Map([['0,1',10]]));
  expect(html).toContain('background:#ffffff');
  expect(html).toContain('background:#000000');
});

it('prints a sparkline beyond the data unless hidden', () => {
  const sh = newSheet('Spark');
  sh.cells = {'0,0':{v:1},'0,1':{v:2}};
  sh.spark = [{...range,c1:2,c2:2,src:range,type:'line',color:'#abcdef'}];
  expect(printTable(sh,(_,c)=>c+1)).toContain('data:image/svg+xml');
  sh.hiddenCols = {2:true};
  expect(printTable(sh,(_,c)=>c+1)).not.toContain('data:image/svg+xml');
});

it('keeps negative-only spark columns within the viewBox', () => {
  expect(sparkSvg([-3,-2],'column','red')).toContain('y="2"');
});
