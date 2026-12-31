import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {chartSvg} from '../src/sheets/chart';
import {planDragFill} from '../src/sheets/fill';

const calc=(f:string)=>{const wb=newWorkbook();setCell(wb.sheets[0],0,5,{f});return new Evaluator(wb).value(0,0,5);};
const relative=(actual:unknown,expected:number,tolerance=1e-10)=>{
  expect(typeof actual).toBe('number');
  expect(Math.abs((actual as number)/expected-1)<=tolerance).toBe(true);
};

it('P18-068 beta distribution and quantile handle an interval wider than the largest finite number',()=>{
  relative(calc('BETA.DIST(0,1,1,TRUE,-1e308,1e308)'),0.5);
  relative(calc('BETA.DIST(0,1,1,FALSE,-1e308,1e308)'),5e-309);
  relative(calc('BETA.DIST(-1e308,1,2,FALSE,-1e308,1e308)'),1e-308);
  relative(calc('BETA.INV(0.75,1,1,-1e308,1e308)'),5e307,1e-8);
  expect(calc('BETA.INV(1,1,1,-1e308,1e308)')).toBe(1e308);
  expect(String(calc('BETADIST(1,1,1,2,-2)'))).toBe('#LICZBA!');
});

it('P18-069 AVEDEV retains deviations between close observations at a large offset',()=>{
  relative(calc('AVEDEV(1e16,10000000000000002,10000000000000002)'),8/9);
  relative(calc('AVEDEV(1e308,1e308,-1e308)'),8/9*1e308);
  expect(calc('AVEDEV(7,7,7)')).toBe(0);
});

it('P18-070 database variance and standard deviation retain close observations',()=>{
  const data='({"N";1e16;10000000000000002;10000000000000004},"N",{"N";">0"})';
  relative(calc('DVAR'+data),4);
  relative(calc('DVARP'+data),8/3);
  relative(calc('DSTDEV'+data),2);
  relative(calc('DSTDEVP'+data),Math.sqrt(8/3));
  expect(String(calc('DVAR({"N";1},"N",{"N";">0"})'))).toBe('#DZIEL/0!');
});

it('P18-071 DPRODUCT balances intermediate overflow or underflow',()=>{
  relative(calc('DPRODUCT({"N";1e200;1e200;1e-200},"N",{"N";">0"})'),1e200);
  relative(calc('DPRODUCT({"N";1e-200;1e-200;1e200},"N",{"N";">0"})'),1e-200);
  expect(calc('DPRODUCT({"N";1e200;0;1e200},"N",{"N";">=0"})')).toBe(0);
  expect(calc('DPRODUCT({"N";1;2},"N",{"N";">2"})')).toBe(0);
  // The exponent estimate can round to the next power of two.
  expect(calc('DPRODUCT({"N";1.0715086071862672e301;16777216},"N",{"N";">0"})')).toBe(Number.MAX_VALUE);
  expect(calc('PRODUCT(1.0715086071862672e301,16777216)')).toBe(Number.MAX_VALUE);
});

it('P18-072 determinant recovers from overflowing elimination intermediates',()=>{
  relative(calc('MDETERM({1e308,1e308,0;-1e308,1e308,0;0,0,5e-309})'),1e308);
  expect(calc('MDETERM({1e308,1e308,1e308;-1e308,1e308,1e308;1e308,1e308,1e308})')).toBe(0);
  expect(calc('MDETERM({0,2;3,0})')).toBe(-6);
  expect(String(calc('MDETERM({1e308,1e308;-1e308,1e308})'))).toBe('#LICZBA!');
});

it('P18-073 MMULT recovers finite dot products from individually unrepresentable products',()=>{
  expect(calc('MMULT({1e308,1e308,1},{2;-2;3})')).toBe(3);
  expect(calc('MMULT({1e-162,1e-162,1e-162},{1e-162;1e-162;1e-162})')).toBe(Number.MIN_VALUE);
  expect(calc('MMULT({1,2},{3;4})')).toBe(11);
  expect(String(calc('MMULT({1e308},{2})'))).toBe('#LICZBA!');
});

it('P18-074 scatter positions preserve a midpoint between close, large X values',()=>{
  const svg=chartSvg({type:'scatter',title:''},{cats:['10000000000000000','10000000000000004','10000000000000008'],series:[{name:'Y',vals:[1,2,3]}]},400,200);
  const x=[...svg.matchAll(/<circle cx="([^"]+)"/g)].map(m=>Number(m[1]));
  expect(x.length).toBe(3);
  expect(x[1]).toBeCloseTo((x[0]+x[2])/2,1);
});

it('P18-075 drag-fill extends long numerical suffixes without rounding identifiers',()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,0,0,{v:'INV9007199254740993'});
  const single=planDragFill(wb,0,{r1:0,c1:0,r2:0,c2:0},2,0);
  if(!single.ok)throw new Error(single.error);
  expect(single.writes.map(w=>w.cell?.v)).toEqual(['INV9007199254740994','INV9007199254740995']);
  setCell(sh,0,0,{v:'X0999999999999999998'});
  setCell(sh,1,0,{v:'X1000000000000000000'});
  const series=planDragFill(wb,0,{r1:0,c1:0,r2:1,c2:0},3,0);
  if(!series.ok)throw new Error(series.error);
  expect(series.writes.map(w=>w.cell?.v)).toEqual(['X1000000000000000002','X1000000000000000004']);
  setCell(sh,0,0,{v:'X0'});setCell(sh,1,0,{v:'X1'});
  const ordinary=planDragFill(wb,0,{r1:0,c1:0,r2:1,c2:0},2,0);
  if(!ordinary.ok)throw new Error(ordinary.error);
  expect(ordinary.writes[0].cell?.v).toBe('X2');
});

it('P18-076 ISPMT keeps finite interest when rates are big and remaining periods are small',()=>{
  relative(calc('ISPMT(1e308,9999999999999998,1e16,10)'),-2e293);
  relative(calc('ISPMT(0.1,2,10,100)'),-8);
  expect(String(calc('ISPMT(0.1,1,0,100)'))).toBe('#DZIEL/0!');
});

it('P18-077 DDB does not round away tiny depreciation rates over a long asset life',()=>{
  relative(calc('DDB(1e308,0,1e18,1e18,2)'),2e290*Math.exp(-2));
  relative(calc('DDB(1000,100,10,2,2)'),160);
  expect(calc('DDB(1000,0,1,1,2)')).toBe(1000);
  expect(calc('DDB(1000,0,2,2,2)')).toBe(0);
});
