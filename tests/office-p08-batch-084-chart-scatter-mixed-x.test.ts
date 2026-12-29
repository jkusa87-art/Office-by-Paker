import {expect,it} from 'vitest';
import {chartSvg,readChartData} from '../src/sheets/chart';
it('plots valid scatter X coordinates while skipping empty or text coordinates',()=>{
  const cells=[[10,2],['',8],['bad',9],[30,4]];
  const data=readChartData((r,c)=>cells[r]?.[c],{r1:0,r2:3,c1:0,c2:1,type:'scatter'});
  const svg=chartSvg({type:'scatter',title:''},data,440,260);
  expect(svg.match(/<circle /g)).toHaveLength(2);
  expect(svg).toContain('10 ; 2');
  expect(svg).toContain('30 ; 4');
  expect(svg).not.toContain('0 ; 8');
  expect(svg).not.toContain('3 ; 9');
  expect(svg).not.toMatch(/NaN|Infinity/);
  const ordinal=chartSvg({type:'scatter',title:''},{cats:['A','B'],series:[{name:'S',vals:[2,4]}]},440,260);
  expect(ordinal).toContain('1 ; 2');
  expect(ordinal).toContain('2 ; 4');
});
