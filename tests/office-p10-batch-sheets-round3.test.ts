import {it,expect} from 'vitest';
import {newWorkbook} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';

function grid(f:string,h=1,w=1){
  const wb=newWorkbook();wb.sheets[0].cells['0,0']={f};
  const ev=new Evaluator(wb);
  return Array.from({length:h},(_,r)=>Array.from({length:w},(_,c)=>ev.value(0,r,c)));
}
const calc=(f:string)=>grid(f)[0][0];
const db='{"Name","Amount","Region";"Alpha",10,"North";"Beta",20,"South";"Alpine",30,"North";"Gamma","pending","North"}';
const north='{"Region";"North"}';
const alpha='{"Name";"Al"}';
const call=(name:string,criteria=north,field='"Amount"')=>calc(name+'('+db+','+field+','+criteria+')');
it('SUM and AVERAGE retain a small remainder through cancellation and finite results after transient overflow',()=>{
  expect(calc('SUM(1E16,1,-1E16)')).toBe(1);
  expect(calc('SUM(1E308,1E308,-1E308)')).toBe(1e308);
  expect(calc('AVERAGE(1E308,1E308)')).toBe(1e308);
  expect(String(calc('SUM(1E308,1E308)'))).toBe('#LICZBA!');
});
it('DSUM filters by AND columns, OR rows and text-prefix criteria without counting duplicates',()=>{
  expect(call('DSUM')).toBe(40);
  expect(call('DSUM',alpha)).toBe(40);
  expect(call('DSUM','{"Region","Amount";"North",">15";"South",""}')).toBe(50);
  expect(call('DSUM','{"Name";"Al";"Alpha"}')).toBe(40);
  expect(String(call('DSUM','{"Missing";"x"}'))).toBe('#ARG!');
});
it('DAVERAGE computes the mean from matching numeric records only',()=>{
  expect(call('DAVERAGE')).toBe(20);
  expect(String(call('DAVERAGE','{"Name";"Gamma"}'))).toBe('#DZIEL/0!');
});
it('DCOUNT and DCOUNTA distinguish numeric records from nonblank records and allow omitted field',()=>{
  expect(call('DCOUNT')).toBe(2);
  expect(call('DCOUNTA')).toBe(3);
  expect(call('DCOUNT',north,'')).toBe(3);
  expect(call('DCOUNTA',north,'')).toBe(3);
});
it('DGET picks a specific record and rejects missing and nonunique matches',()=>{
  expect(call('DGET','{"Name";"=Alpha"}')).toBe(10);
  expect(String(call('DGET',alpha))).toBe('#LICZBA!');
  expect(String(call('DGET','{"Name";"Nobody"}'))).toBe('#ARG!');
});
it('DMIN and DMAX return bounds of matching numeric field, including field by index',()=>{
  expect(call('DMIN',north,'2')).toBe(10);
  expect(call('DMAX')).toBe(30);
  expect(String(call('DMAX',north,'6'))).toBe('#ARG!');
});
it('DPRODUCT multiplies numeric matching values without coercing text',()=>{
  expect(call('DPRODUCT')).toBe(300);
  expect(call('DPRODUCT','{"Name";"Beta"}')).toBe(20);
});
it('database variance and deviation distinguish sample from population',()=>{
  expect(call('DVAR')).toBeCloseTo(200,9);
  expect(call('DVARP')).toBeCloseTo(100,9);
  expect(call('DSTDEV')).toBeCloseTo(Math.sqrt(200),9);
  expect(call('DSTDEVP')).toBeCloseTo(10,9);
  expect(String(call('DVAR','{"Name";"Beta"}'))).toBe('#DZIEL/0!');
});
it('TREND fits one explanatory variable and spills predictions preserving row orientation',()=>{
  const vals=grid('TREND({3,5,7},{1,2,3},{4,5})',1,2)[0];
  expect(Number(vals[0])).toBeCloseTo(9,9);
  expect(Number(vals[1])).toBeCloseTo(11,9);
  grid('TREND({3,5,7})',1,3)[0].forEach((value,i)=>expect(Number(value)).toBeCloseTo(3+2*i,9));
  expect(Number(calc('TREND({2;4;6},,{5},FALSE)'))).toBeCloseTo(10,9);
});
it('GROWTH fits an exponential positive dataset with explicit and optional intercept',()=>{
  const vals=grid('GROWTH({2;4;8},{1;2;3},{4;5})',2,1);
  expect(Number(vals[0][0])).toBeCloseTo(16,8);
  expect(Number(vals[1][0])).toBeCloseTo(32,8);
  expect(String(calc('GROWTH({2;0;8},{1;2;3},{4})'))).toBe('#LICZBA!');
});
it('RANDARRAY spills bounded integers and reuses a computed range within calculation',()=>{
  expect(grid('RANDARRAY(2,3,7,7,TRUE)',2,3)).toEqual([[7,7,7],[7,7,7]]);
  const values=grid('RANDARRAY(2,3,-3,3,TRUE)',2,3).flat();
  expect(values.every(v=>typeof v==='number'&&Number.isInteger(v)&&v>=-3&&v<=3)).toBe(true);
  expect(String(calc('RANDARRAY(100000,100000)'))).toBe('#LICZBA!');
  expect(String(calc('RANDARRAY(2,2,3,1)'))).toBe('#LICZBA!');
});
