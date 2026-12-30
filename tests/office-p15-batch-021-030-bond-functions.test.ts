import {expect,it} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator,normalizeFormula} from '../src/sheets/formula';
const calc=(f:string)=>{const wb=newWorkbook();setCell(wb.sheets[0],0,5,{f});return new Evaluator(wb).value(0,0,5);};
const sample='DATE(2011,1,25),DATE(2011,11,15),2,1';
const invalid='#LICZBA!';

// Reference examples: Microsoft support pages for each COUP function,
// PRICE, YIELD, DURATION and MDURATION; also LibreOffice COUPDAYS basis 3.
it('P15-021 COUPDAYBS measures accrued days by basis and allows zero on a coupon date',()=>{
  expect(calc('COUPDAYBS('+sample+')')).toBe(71);
  expect(calc('WYPŁ.DNI.OD.POCZ('+sample+')')).toBe(71);
  expect(calc('COUPDAYBS(DATE(2011,5,15),DATE(2011,11,15),2,1)')).toBe(0);
  expect(calc('COUPDAYBS(DATE(2024,2,29),DATE(2024,8,31),2,2)')).toBe(0);
  expect(calc('COUPDAYBS(DATE(2024,3,15),DATE(2024,8,31),2,0)')).toBe(15);
  expect(String(calc('COUPDAYBS(45000,45010,3)'))).toBe(invalid);
});
it('P15-022 COUPDAYS distinguishes actual, fixed 360 and fractional 365 period lengths',()=>{
  expect(calc('COUPDAYS('+sample+')')).toBe(181);
  expect(calc('COUPDAYS(DATE(2001,1,25),DATE(2001,11,15),2,3)')).toBe(182.5);
  expect(calc('COUPDAYS(DATE(2024,1,1),DATE(2024,7,1),2,1)')).toBe(182);
  expect(calc('WYPŁ.DNI(DATE(2024,1,1),DATE(2024,7,1),2,)')).toBe(180);
  expect(String(calc('COUPDAYS(45000,45000,2)'))).toBe(invalid);
});
it('P15-023 COUPDAYSNC uses actual next-coupon day counts even on fixed year bases',()=>{
  expect(calc('COUPDAYSNC('+sample+')')).toBe(110);
  expect(calc('WYPŁ.DNI.NAST(DATE(2024,1,1),DATE(2024,7,1),2,2)')).toBe(182);
  // A 29th maturity date after February clipping must not become a month end.
  // Reference Excel measurement: 39, not declared period length minus 50.
  expect(calc('COUPDAYSNC(39923,50919,4,0)')).toBe(39);
  expect(String(calc('COUPDAYSNC(45000,45010,2,5)'))).toBe(invalid);
});
it('P15-024 COUPNCD chooses the next date, keeping the maturity month-end anchor',()=>{
  expect(calc('COUPNCD('+sample+')')).toBe(calc('DATE(2011,5,15)'));
  expect(calc('WYPŁ.DATA.NAST(DATE(2024,2,29),DATE(2024,8,31),2,1)')).toBe(calc('DATE(2024,8,31)'));
  expect(calc('COUPNCD(DATE(2023,10,1),DATE(2024,8,31),2,1)')).toBe(calc('DATE(2024,2,29)'));
  expect(calc('COUPNCD(DATE(2024,3,1),DATE(2024,11,29),4,1)')).toBe(calc('DATE(2024,5,29)'));
});
it('P15-025 COUPPCD finds previous date without accumulated February clipping',()=>{
  expect(calc('COUPPCD('+sample+')')).toBe(calc('DATE(2010,11,15)'));
  expect(calc('WYPŁ.DATA.POPRZ(DATE(2024,5,29),DATE(2024,11,29),4,1)')).toBe(calc('DATE(2024,5,29)'));
  expect(calc('COUPPCD(DATE(2024,4,2),DATE(2024,11,29),4,1)')).toBe(calc('DATE(2024,2,29)'));
  expect(calc('COUPPCD(DATE(2023,11,1),DATE(2024,11,29),4,1)')).toBe(calc('DATE(2023,8,29)'));
});
it('P15-026 COUPNUM counts the remaining scheduled payments including redemption only once',()=>{
  expect(calc('COUPNUM('+sample+')')).toBe(2);
  expect(calc('WYPŁ.LICZBA(DATE(2024,2,29),DATE(2025,2,28),2,0)')).toBe(2);
  expect(calc('COUPNUM(DATE(2024,2,28),DATE(2025,2,28),2,1)')).toBe(3);
  expect(calc('COUPNUM(DATE(2024,1,1),DATE(2025,1,1),4.9,1.9)')).toBe(4);
  expect(String(calc('COUPNUM("tekst",45000,2)'))).toBe('#ARG!');
});
it('P15-027 PRICE computes clean periodic and final-coupon prices and uses the accrued fraction',()=>{
  expect(calc('CENA(DATE(2008,2,15),DATE(2017,11,15),0.0575,0.065,100,2,0)')).toBeCloseTo(94.63436162132213,10);
  expect(calc('PRICE(DATE(2027,4,1),DATE(2027,7,1),0.06,0.08,100,2,0)')).toBeCloseTo(99.48039215686275,10);
  expect(calc('PRICE(43861,47118,0.04,0.0001,99.5,1,2)')).toBeCloseTo(135.04922273876548,9);
  expect(calc('PRICE(DATE(2027,1,1),DATE(2028,1,1),0.06,0,100,2,)')).toBe(106);
  expect(String(calc('PRICE(45000,45100,0.03,-0.01,100,2)'))).toBe(invalid);
});
it('P15-028 YIELD inverts clean price for multiple and single coupons, supports negative yield',()=>{
  expect(calc('RENTOWNOŚĆ(DATE(2008,2,15),DATE(2016,11,15),0.0575,95.04287,100,2,0)')).toBeCloseTo(0.065,7);
  expect(calc('YIELD(DATE(2027,4,1),DATE(2027,7,1),0.06,100,100,2,0)')).toBeCloseTo(0.05911330049261,11);
  expect(calc('YIELD(DATE(2027,1,1),DATE(2028,1,1),0,110,100,2,0)')).toBeCloseTo(2*(Math.sqrt(100/110)-1),10);
  expect(calc('YIELD(DATE(2027,4,1),DATE(2030,7,1),0.06,PRICE(DATE(2027,4,1),DATE(2030,7,1),0.06,0.08,100,2),100,2)')).toBeCloseTo(0.08,10);
  expect(String(calc('YIELD(45000,45100,0.03,0,100,2)'))).toBe(invalid);
});
it('P15-029 DURATION computes Macaulay cash-flow weighted duration with zero-coupon limit',()=>{
  expect(calc('ROCZ.PRZYCH(DATE(2018,7,1),DATE(2048,1,1),0.08,0.09,2,1)')).toBeCloseTo(10.9191453,7);
  expect(calc('DURATION(DATE(2024,1,1),DATE(2028,1,1),0,0.06,2)')).toBe(4);
  expect(calc('DURATION(DATE(2027,4,1),DATE(2027,7,1),0.06,0.08,2,0)')).toBeCloseTo(0.25,12);
  expect(calc('DURATION(DATE(2024,1,1),DATE(2026,1,1),0.1,0,1,0)')).toBeCloseTo(230/120,12);
  expect(normalizeFormula('=DURATION_ADD(45000;45300;0,03;0,04;2)')).toMatch(/DURATION\(/);
});
it('P15-030 MDURATION adjusts Macaulay duration by periodic yield and validates inputs',()=>{
  expect(calc('ROCZ.PRZYCH.M(DATE(2008,1,1),DATE(2016,1,1),0.08,0.09,2,1)')).toBeCloseTo(5.735669813918835,11);
  expect(calc('MDURATION(DATE(2024,1,1),DATE(2028,1,1),0,0.06,2)')).toBeCloseTo(4/1.03,12);
  expect(String(calc('MDURATION(45000,45100,-0.1,0.1,2)'))).toBe(invalid);
  expect(String(calc('MDURATION(45000,45100,0.1,0.1,2,6)'))).toBe(invalid);
  expect(String(calc('MDURATION(45000,45100,0.1,0.1)'))).toBe('#ARG!');
});
