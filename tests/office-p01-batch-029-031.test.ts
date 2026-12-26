import {expect,it} from 'vitest';
import {chartSvg} from '../src/sheets/chart';
import {buildPivot} from '../src/sheets/pivot';
it('P01-029: bounded chart axes for negative-dominant, tiny and extreme values',()=>{
 for(const type of ['column','bar','line','area'] as const) {
  for(const vals of [[-1e12,1],[1e-20,2e-20],[-1e308,1e308]]) {
   const svg=chartSvg({type,title:''},{cats:['A','B'],series:[{name:'S',vals}]},400,300);
   expect(svg).not.toMatch(/NaN|Infinity/);
   expect(svg.length).toBeLessThan(15000);
   expect(svg).toContain('A');
  }
 }
});
it('P01-030: pie chart keeps finite percentages for large values and does not erase small positive slices',()=>{
 const draw=(vals:number[])=>chartSvg({type:'pie',title:''},{cats:['A','B'],series:[{name:'S',vals}]},400,300);
 expect(draw([1e308,1e308])).toContain('A (50%)');
 expect(draw([1e308,1e308])).toContain('B (50%)');
 expect(draw([100000,1]).match(/<path /g)).toHaveLength(2);
 expect(draw([0,0])).toContain('Brak dodatnich danych');
});
it('P01-031: pivot reports overflowing sums, computes large averages without intermediate overflow',()=>{
 const rows=[['Group','Value'],['A',1e308],['A',1e308]];
 expect(()=>buildPivot(rows,{rowField:0,colField:null,valField:1,fn:'sum'})).toThrow(RangeError);
 expect(buildPivot(rows,{rowField:0,colField:null,valField:1,fn:'avg'})[1][1]).toBe(1e308);
 expect(buildPivot([['Group','Value'],['A',Infinity],['A',4]],{rowField:0,colField:null,valField:1,fn:'sum'})[1][1]).toBe(4);
});
