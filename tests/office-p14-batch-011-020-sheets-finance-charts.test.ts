import {expect,it} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {chartSvg} from '../src/sheets/chart';
function calc(f:string){const wb=newWorkbook();setCell(wb.sheets[0],0,5,{f});return new Evaluator(wb).value(0,0,5);}

it('P14-011: DISC calculates discount for all supported day-count bases and validates required inputs',()=>{
 expect(calc('DISC(DATE(2024,1,1),DATE(2024,4,1),90,100,2)')).toBeCloseTo(0.1*360/91,13);
 expect(calc('STOPA.DYSK(DATE(2024,1,1),DATE(2024,4,1),90,100,)')).toBeCloseTo(0.4,13);
 expect(calc('DISC(DATE(2024,1,1),DATE(2024,4,1),90,100,3)')).toBeCloseTo(0.1*365/91,13);
 expect(calc('DISC(DATE(2024,1,1),DATE(2024,4,1),90,100,1)')).toBeCloseTo(0.1*366/91,13);
 expect(calc('DISC(DATE(2024,1,1),DATE(2024,4,1),90,100,4)')).toBeCloseTo(0.4,13);
 expect(String(calc('DISC(45000,45010,0,100)'))).toBe('#LICZBA!');
 expect(String(calc('DISC(45000,45010,99,100,5)'))).toBe('#LICZBA!');
 expect(String(calc('DISC(45010,45000,99,100)'))).toBe('#LICZBA!');
});
it('P14-012: INTRATE annualizes the change on the original invested amount',()=>{
 expect(calc('INTRATE(DATE(2008,2,15),DATE(2008,5,15),1000000,1014420,2)')).toBeCloseTo(0.05768,12);
 expect(calc('INTRATE(45000,45090,100,90,2)')).toBeCloseTo(-0.4,13);
 expect(String(calc('INTRATE(45000,45090,0,100)'))).toBe('#LICZBA!');
 expect(String(calc('INTRATE(45000,45090,100)'))).toBe('#ARG!');
});
it('P14-013: RECEIVED returns the maturity amount from investment and discount with denominator guard',()=>{
 expect(calc('RECEIVED(DATE(2008,2,15),DATE(2008,5,15),1000000,0.0575,2)')).toBeCloseTo(1014584.6544071021,4);
 expect(String(calc('RECEIVED(45000,45360,100,1,2)'))).toBe('#LICZBA!');
 expect(String(calc('RECEIVED(45000,45090,-100,0.1,2)'))).toBe('#LICZBA!');
});
it('P14-014: PRICEDISC returns the discounted price per 100 face value',()=>{
 expect(calc('CENA.DYSK(DATE(2008,2,16),DATE(2008,3,1),0.0525,100,2)')).toBeCloseTo(99.79583333333333,12);
 expect(calc('PRICEDISC(45000,45090,0.1,100,2)')).toBeCloseTo(97.5,12);
 expect(String(calc('PRICEDISC(45000,45090,0,100,2)'))).toBe('#LICZBA!');
});
it('P14-015: YIELDDISC annualizes redemption profit relative to the price actually paid',()=>{
 expect(calc('RENT.DYSK(DATE(2008,2,16),DATE(2008,3,1),99.795,100,2)')).toBeCloseTo(0.0528225719875745,6);
 expect(calc('YIELDDISC(45000,45090,95,100,2)')).toBeCloseTo(20/95,12);
 expect(String(calc('YIELDDISC(45000,45000,95,100)'))).toBe('#LICZBA!');
});
it('P14-016: ACCRINTM accumulated coupon supports a default par value and selected basis',()=>{
 expect(calc('ACCRINTM(39539,39614,0.1,1000,3)')).toBeCloseTo(20.54794520547945,10);
 expect(calc('ACCRINTM(39539,39614,0.1,,3)')).toBeCloseTo(20.54794520547945,10);
 expect(String(calc('ACCRINTM(39614,39539,0.1,1000,3)'))).toBe('#LICZBA!');
 expect(String(calc('ACCRINTM(39539,39614,0,1000,3)'))).toBe('#LICZBA!');
});
it('P14-017: TBILLPRICE uses actual days and a calendar-year term limit, including leap years',()=>{
 expect(calc('TBILLPRICE(DATE(2008,3,31),DATE(2008,6,1),0.09)')).toBeCloseTo(98.45,12);
 expect(calc('TBILLPRICE(DATE(2023,3,1),DATE(2024,3,1),0.09)')).toBeCloseTo(90.85,12);
 expect(String(calc('TBILLPRICE(DATE(2023,3,1),DATE(2024,3,2),0.09)'))).toBe('#LICZBA!');
 expect(String(calc('TBILLPRICE(45000,45030,-0.01)'))).toBe('#LICZBA!');
});
it('P14-018: TBILLYIELD uses the actual purchase price as denominator and rejects zero-day maturity',()=>{
 expect(calc('TBILLYIELD(DATE(2008,3,31),DATE(2008,6,1),98.45)')).toBeCloseTo((1.55/98.45)*360/62,12);
 expect(String(calc('TBILLYIELD(45000,45000,98)'))).toBe('#LICZBA!');
 expect(String(calc('TBILLYIELD(45000,45030,0)'))).toBe('#LICZBA!');
 expect(String(calc('TBILLYIELD(DATE(2023,3,1),DATE(2024,3,2),98)'))).toBe('#LICZBA!');
});
it('P14-019: multi-series chart legend fits narrow viewports and preserves full omitted series names',()=>{
 const series=Array.from({length:12},(_,i)=>({name:'Długa seria numer '+i,vals:[i+1]}));
 for(const type of ['column','bar'] as const){
  const svg=chartSvg({type,title:''},{cats:['A'],series},240,160);
  expect(/>\+\d+<\/text>/.test(svg)).toBe(true);
  expect(svg.includes('Długa seria numer 11')).toBe(true);
  const labels=[...svg.matchAll(/<text x="([\d.]+)" y="148"[^>]*><title>[^<]+<\/title>([^<]+)<\/text>/g)];
  expect(labels.length>0).toBe(true);
  expect(labels.every(m=>Number(m[1])+Array.from(m[2]).length*6.2<=240)).toBe(true);
 }
});
it('P14-020: dense horizontal bar charts leave space between category labels without removing data bars',()=>{
 const cats=Array.from({length:40},(_,i)=>'Kategoria '+i),series=[{name:'Dane',vals:cats.map((_,i)=>i+1)}];
 const svg=chartSvg({type:'bar',title:''},{cats,series},300,160);
 const labels=[...svg.matchAll(/<text x="[\d.]+" y="([\d.]+)" text-anchor="end" font-size="10" fill="#4a5568">/g)].map(m=>Number(m[1]));
 expect(labels.length>1&&labels.length<40).toBe(true);
 expect(labels.every((y,i)=>i===0||y-labels[i-1]>=14-1e-8)).toBe(true);
 expect((svg.match(/<title>Dane: Kategoria /g)??[]).length).toBe(40);
});
