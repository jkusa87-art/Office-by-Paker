import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {readChartData,chartSvg} from '../src/sheets/chart';

it('P04-017 INDEX distinguishes an empty in-range cell from an invalid address',()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 setCell(sh,0,0,{v:3});
 setCell(sh,2,0,{f:'INDEX(A1:B2,2,2)'});
 setCell(sh,2,1,{f:'INDEX(A1:B2,3,2)'});
 setCell(sh,2,2,{f:'INDEX(A1:B2,-1,1)'});
 setCell(sh,2,3,{f:'INDEX(A1:B2,1,1)'});
 const e=new Evaluator(wb);
 expect(e.value(0,2,0)).toBe(0);
 expect(String(e.value(0,2,1))).toBe('#ADR!');
 expect(String(e.value(0,2,2))).toBe('#ADR!');
 expect(e.value(0,2,3)).toBe(3);
});
it('P04-018 HOUR cannot return 24 when existing nearest-second rounding crosses midnight',()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 setCell(sh,0,0,{f:'HOUR(0.9999999)'});
 setCell(sh,0,1,{f:'HOUR(0.75)'});
 setCell(sh,0,2,{f:'MINUTE(0.9999999)'});
 setCell(sh,0,3,{f:'SECOND(0.9999999)'});
 const e=new Evaluator(wb);
 expect([0,1,2,3].map(c=>e.value(0,0,c))).toEqual([0,18,0,0]);
});
it('P04-019 malformed chart ranges do not visit cells or allocate an unbounded grid',()=>{
 let calls=0; const get=()=>{calls++;return 1;};
 for(const d of [{r1:-1,c1:0,r2:1,c2:1},{r1:0,c1:0,r2:Infinity,c2:1},{r1:0,c1:0,r2:1048575,c2:16383},{r1:3,c1:0,r2:2,c2:1}]) expect(readChartData(get,d)).toEqual({cats:[],series:[]});
 expect(calls).toBe(0);
 expect(readChartData(get,{r1:0,c1:0,r2:1,c2:1}).series).toHaveLength(2);
});
it('P04-020 recovered chart series are aligned to categories without invalid SVG coordinates or extra points',()=>{
 const data={cats:['A','B'],series:[{name:'Short',vals:[2]},{name:'Long',vals:[3,NaN,99]}]};
 for(const type of ['column','bar','line','area','scatter','pie'] as const){
  const svg=chartSvg({type,title:''},data,500,300);
  expect(svg).not.toMatch(/NaN|Infinity|undefined/);
  expect(svg).not.toContain('= 99');
  expect(svg).toContain('</svg>');
 }
 expect(data.series[1].vals).toHaveLength(3);
});
