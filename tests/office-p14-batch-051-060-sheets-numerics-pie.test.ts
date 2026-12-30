import {expect,it} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {chartSvg} from '../src/sheets/chart';
function calc(f:string){const wb=newWorkbook();setCell(wb.sheets[0],0,5,{f});return new Evaluator(wb).value(0,0,5);}

it('P14-051: MDETERM avoids false overflow or underflow when finite diagonal pivots cancel in scale',()=>{
 expect(calc('MDETERM({1e200,0,0,0;0,1e200,0,0;0,0,1e-200,0;0,0,0,1e-200})')).toBeCloseTo(1,12);
 expect(calc('MDETERM({1e-200,0,0,0;0,1e-200,0,0;0,0,1e200,0;0,0,0,1e200})')).toBeCloseTo(1,12);
 expect(calc('MDETERM({0,2;3,0})')).toBe(-6);
 expect(calc('MDETERM({1,2;2,4})')).toBe(0);
 expect(String(calc('MDETERM({1e200,0;0,1e200})'))).toBe('#LICZBA!');
});
it('P14-052: MMULT dot products remain accurate despite intermediate cancellation',()=>{
 expect(calc('MMULT({1e308,1e308,-1e308},{1;1;1})')).toBe(1e308);
 expect(calc('MMULT({1e16,1,-1e16},{1;1;1})')).toBe(1);
 expect(calc('MMULT({1,2},{3;4})')).toBe(11);
 expect(String(calc('MMULT({1e308,1e308},{1;1})'))).toBe('#LICZBA!');
});
it('P14-053: XNPV accumulates finite discounted cash flows compensating for cancellation',()=>{
 expect(calc('XNPV(0,{1e308,1e308,-1e308},{45000,45001,45002})')).toBe(1e308);
 expect(calc('XNPV(0,{1e16,1,-1e16},{45000,45001,45002})')).toBe(1);
 expect(calc('XNPV(0.1,{-100,110},{45000,45365})')).toBeCloseTo(0,12);
 expect(String(calc('XNPV(0.1,{-100,110},{45001,45000})'))).toBe('#LICZBA!');
});
it('P14-054: SLOPE INTERCEPT FORECAST and FORECAST.LINEAR fit scaled axes without squaring huge raw values',()=>{
 expect(calc('SLOPE({-1e308,0,1e308},{-1e308,0,1e308})')).toBeCloseTo(1,12);
 expect(calc('SLOPE({1e-300,2e-300,3e-300},{1e-300,2e-300,3e-300})')).toBeCloseTo(1,12);
 expect(calc('INTERCEPT({2,4,6},{1,2,3})')).toBeCloseTo(0,12);
 expect((calc('FORECAST.LINEAR(5e307,{-1e308,0,1e308},{-1e308,0,1e308})') as number)/5e307).toBeCloseTo(1,12);
 expect(calc('FORECAST(3,{7,7,7},{1,2,3})')).toBeCloseTo(7,12);
 expect(calc('FORECAST(1e308,{7,7,7},{1e-300,2e-300,3e-300})')).toBe(7);
 expect(String(calc('SLOPE({1,2},{3,3})'))).toBe('#DZIEL/0!');
});
it('P14-055: STEYX computes standard regression error at very large and very small scales',()=>{
 const expected=calc('STEYX({1,3,2},{1,2,3})') as number;
 expect(expected).toBeCloseTo(Math.sqrt(1.5),12);
 expect((calc('STEYX({1e300,3e300,2e300},{1e300,2e300,3e300})') as number)/1e300).toBeCloseTo(expected,12);
 expect((calc('STEYX({1e-300,3e-300,2e-300},{1e-300,2e-300,3e-300})') as number)/1e-300).toBeCloseTo(expected,12);
 expect(String(calc('STEYX({1,2},{1,2})'))).toBe('#DZIEL/0!');
});
it('P14-056: FVSCHEDULE avoids intermediate overflow when later rates reduce the principal',()=>{
 expect((calc('FVSCHEDULE(1e308,{1,-0.5})') as number)/1e308).toBeCloseTo(1,12);
 expect(calc('FVSCHEDULE(100,{0.1,0.2})')).toBeCloseTo(132,12);
 expect(calc('FVSCHEDULE(1e308,{1,-1})')).toBe(0);
 expect(String(calc('FVSCHEDULE(1,{0.1,"invalid"})'))).toBe('#ARG!');
});
it('P14-057: VDB computes declining balance or switches to straight-line including partial periods',()=>{
 expect(calc('VDB(2400,300,10,0,1)')).toBeCloseTo(480,12);
 expect(calc('VDB(2400,300,120,6,18)')).toBeCloseTo(396.31,2);
 expect(calc('VDB(2400,300,120,6,18,1.5)')).toBeCloseTo(311.81,2);
 expect(calc('VDB(2400,300,10,0,0.875,1.5)')).toBeCloseTo(315,12);
 expect(calc('VDB(100,0,10,0,10)')).toBeCloseTo(100,12);
 expect(calc('VDB(100,0,10,0,10,,TRUE)')).toBeCloseTo(100*(1-0.8**10),12);
 expect(String(calc('VDB(100,0,10,0,11)'))).toBe('#LICZBA!');
});
it('P14-058: DB explicitly omitted month defaults to twelve without changing manual month',()=>{
 expect(calc('DB(1000,100,5,1,)')).toBe(calc('DB(1000,100,5,1,12)'));
 expect(calc('DB(1000,100,5,1,6)')).toBeCloseTo((calc('DB(1000,100,5,1,12)') as number)/2,12);
});
it('P14-059: RATE accepts optional empty future value payment type and guess with correct defaults',()=>{
 expect(calc('RATE(12,-100,1000,,0,)')).toBeCloseTo(calc('RATE(12,-100,1000,0,0,0.1)') as number,12);
 expect(calc('RATE(12,-100,1000,,,0.2)')).toBeCloseTo(calc('RATE(12,-100,1000,0,0,0.2)') as number,12);
 expect(String(calc('RATE(12,-100,1000,,2,)'))).toBe('#LICZBA!');
});
it('P14-060: pie legend constrains visible rows and retains complete categories in tooltips',()=>{
 const cats=Array.from({length:20},(_,i)=>'Długa kategoria '+i),series=[{name:'Dane',vals:cats.map(()=>1)}];
 const svg=chartSvg({type:'pie',title:'Podział'},{cats,series},240,160);
 const legend=[...svg.matchAll(/<text x="[\d.]+" y="([\d.]+)" font-size="11" fill="#[a-f0-9]+">/g)];
 expect(legend.length>1&&legend.length<20).toBe(true);
 expect(legend.every(m=>Number(m[1])<=152)).toBe(true);
 expect(/>\+\d+<\/text>/.test(svg)).toBe(true);
 expect(svg.includes('Długa kategoria 19')).toBe(true);
 expect((svg.match(/<path d="M/g)??[]).length).toBe(20);
});
