import {expect,it} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator,Err} from '../src/sheets/formula';
import {scaleBounds,scaleColor,sparseScaleBounds,cellsToRects,type ColorScale} from '../src/sheets/rules';
import {printTable} from '../src/sheets/printTable';
import {selectionStats,duplicateCellKeys} from '../src/sheets/selectionStats';
import {isEditableNumberFormat} from '../src/sheets/numberFormats';
import {formatValue} from '../src/sheets/format';

it('P12-090: skewed three-color scales use the median percentile like the exported rule, including on print',()=>{
  const vals=[0,5,10,20,100],colors=['#000000','#ff0000','#ffffff'];
  expect(scaleBounds(vals,true)).toEqual([0,100,10]);
  expect(scaleBounds([-Number.MAX_VALUE,Number.MAX_VALUE],true)).toEqual([-Number.MAX_VALUE,Number.MAX_VALUE,0]);
  expect(scaleColor(colors,10,...scaleBounds(vals,true))).toBe('#ff0000');
  expect(scaleColor(colors,5,...scaleBounds(vals,true))).toBe('#800000');
  expect(scaleColor(colors,55,...scaleBounds(vals,true))).toBe('#ff8080');
  const wb=newWorkbook(),sh=wb.sheets[0];
  vals.forEach((v,r)=>setCell(sh,r,0,{v}));
  sh.scales=[{r1:0,c1:0,r2:4,c2:0,colors}];
  const ev=new Evaluator(wb),html=printTable(sh,(r,c)=>ev.value(0,r,c));
  expect(html).toMatch(/background:#ff0000[^>]*>10<\/td>/);
});

it('P12-091: a full-sheet color range reads only canonical occupied cells and spill results, instead of scanning billions of coordinates',()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];setCell(sh,0,0,{v:3});setCell(sh,100,100,{v:7});sh.cells['01,00']={v:50};
  const g:ColorScale={r1:0,c1:0,r2:1048575,c2:16383,colors:['#000000','#ffffff']};
  const called:string[]=[];
  const result=sparseScaleBounds(sh,g,(r,c)=>{
    const k=r+','+c;called.push(k);return k==='104,100'?20:sh.cells[k]?.v??null;
  },['104,100','1048576,0','0,0']);
  expect(result).toEqual([3,20]);
  expect(called).toEqual(['0,0','100,100','104,100']);
});

it('P12-092: dense and sparse selection statistics retain a small residual after huge opposing values cancel',()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  [1e308,1e-100,-1e308].forEach((v,r)=>setCell(sh,r,0,{v}));
  const ev=new Evaluator(wb),expected={n:3,count:3,sum:1e-100,mean:1e-100/3};
  expect(selectionStats(sh,ev,0,{r1:0,c1:0,r2:2,c2:0})).toEqual(expected);
  expect(selectionStats(sh,ev,0,{r1:0,c1:0,r2:3000,c2:0})).toEqual(expected);
});

it('P12-093: custom format editor accepts supported conditional comparisons and literal-only number formats but rejects unsupported syntax',()=>{
  const fmt='[>=100]0" duże";[<10]0.00;0.0;"ID: "@';
  expect(isEditableNumberFormat(fmt)).toBe(true);
  expect(formatValue(100,fmt)).toBe('100 duże');
  expect(formatValue(9,fmt)).toBe('9,00');
  expect(formatValue(50,fmt)).toBe('50,0');
  expect(isEditableNumberFormat('""')).toBe(true);
  expect(isEditableNumberFormat('"brak"')).toBe(true);
  expect(isEditableNumberFormat('[>0][bad]0;0')).toBe(false);
  expect(isEditableNumberFormat('[>1e999]0;0')).toBe(false);
  expect(isEditableNumberFormat('[>0]@;0')).toBe(false);
});

it('P12-094: repeated disjoint validation cells compact to exact rectangular runs without filling uncovered holes',()=>{
  const cells:[number,number][]=[[1,4],[0,2],[0,1],[1,1],[1,2],[0,4],[3,4],[0,1],[3,5]];
  expect(cellsToRects(cells)).toEqual([
    {r1:0,c1:1,r2:1,c2:2},{r1:0,c1:4,r2:1,c2:4},{r1:3,c1:4,r2:3,c2:5}
  ]);
});

it('P12-095: duplicate highlighting matches evaluated values from unlike formulas and literal cells, ignoring errors and blanks',()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,0,0,{v:8});setCell(sh,1,0,{f:'4+4'});setCell(sh,2,0,{f:'2^3'});setCell(sh,3,0,{f:'7+2'});
  setCell(sh,0,1,{v:' TEST '});setCell(sh,1,1,{v:'test'});setCell(sh,2,1,{f:'1/0'});setCell(sh,3,1,{f:'1/0'});
  const ev=new Evaluator(wb);
  expect(duplicateCellKeys({r1:0,c1:0,r2:5,c2:1},(r,c)=>ev.value(0,r,c))).toEqual(['0,0','1,0','2,0','0,1','1,1']);
  expect(duplicateCellKeys({r1:0,c1:0,r2:1,c2:0},()=>new Err('#N/D!'))).toEqual([]);
});
