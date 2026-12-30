import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator,normalizeFormula} from '../src/sheets/formula';
const calc=(f:string,prepare?:(wb:ReturnType<typeof newWorkbook>)=>void)=>{
  const wb=newWorkbook();prepare?.(wb);setCell(wb.sheets[0],0,5,{f});
  return new Evaluator(wb).value(0,0,5);
};
const odd='DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15),0.0375,';
it('P16-061 LOOKUP supports sorted vector and both array orientations, including duplicate matches',()=>{
  expect(calc('LOOKUP(4,{1,3,5},{"a","b","c"})')).toBe('b');
  expect(calc('WYSZUKAJ(3,{1;3;3;5},{"a";"b";"c";"d"})')).toBe('c');
  expect(calc('LOOKUP(4,{1,3,5;"a","b","c"})')).toBe('b');
  expect(calc('LOOKUP(4,{1,"a";3,"b";5,"c"})')).toBe('b');
  expect(calc('LOOKUP("b",{"A","B","C"},{1,2,3})')).toBe(2);
  expect(String(calc('LOOKUP(0,{1,2,3})'))).toBe('#N/D!');
  expect(String(calc('LOOKUP(2,{1,2,3},{1,2})'))).toBe('#N/D!');
});
it('P16-062 PERCENTOF divides subset sum by the complete data sum, validates arity and propagates errors',()=>{
  expect(calc('PERCENTOF({10,20},{10,20,30})')).toBe(0.5);
  expect(calc('PROCENT({1,1},{5,5})')).toBe(0.2);
  expect(calc('PERCENTOF(1,2)')).toBe(0.5);
  expect(String(calc('PERCENTOF(5,{1,-1})'))).toBe('#DZIEL/0!');
  expect(String(calc('PERCENTOF({1,#N/A},2)'))).toBe('#N/D!');
  expect(String(calc('PERCENTOF(1)'))).toBe('#ARG!');
  expect(String(calc('PERCENTOF(1,{1e308,1e308})'))).toBe('#LICZBA!');
});
it('P16-063 CELL exposes deterministic reference metadata, contents, type and selected cell formatting',()=>{
  const put=(wb:ReturnType<typeof newWorkbook>)=>{
    const sh=wb.sheets[0];setCell(sh,1,1,{v:'tekst',s:{align:'center'}});
    setCell(sh,1,2,{f:'1+2'});setCell(sh,1,3,{v:-4,s:{fmt:'0;[Red](0)'}});
  };
  expect(calc('CELL("address",B2:C3)',put)).toBe('$B$2');
  expect(calc('KOMÓRKA("row",B2:C3)',put)).toBe(2);
  expect(calc('CELL("col",C2)',put)).toBe(3);
  expect(calc('CELL("contents",C2)',put)).toBe(3);
  expect(calc('CELL("type",B2)',put)).toBe('l');
  expect(calc('CELL("type",C2)',put)).toBe('v');
  expect(calc('CELL("type",A8)',put)).toBe('b');
  expect(calc('CELL("prefix",B2)',put)).toBe('^');
  expect(calc('CELL("color",D2)',put)).toBe(1);
  expect(calc('CELL("parentheses",D2)',put)).toBe(1);
  expect(String(calc('CELL("filename",A1)',put))).toBe('#ARG!');
});
it('P16-064 ACCRINT uses quasi-coupon accrual and optional calculation method/par',()=>{
  expect(calc('ACCRINT(39508,39691,39569,0.1,1000,2,0)')).toBeCloseTo(16.6666666666667,10);
  expect(calc('ACCRINT(DATE(2008,3,5),39691,39569,0.1,1000,2,0,FALSE)')).toBeCloseTo(15.5555555555556,10);
  expect(calc('ACCRINT(DATE(2008,4,5),39691,39569,0.1,,2,0,TRUE)')).toBeCloseTo(7.22222222222222,10);
  expect(calc('ACCRINT(DATE(2024,1,1),DATE(2024,7,1),DATE(2025,1,1),0.06,1000,2,1,TRUE)')).toBe(60);
  expect(calc('ACCRINT(DATE(2024,1,1),DATE(2024,7,1),DATE(2025,1,1),0.06,1000,2,1,FALSE)')).toBe(30);
  expect(String(calc('ACCRINT(40000,40020,39999,0.1,1000,2)'))).toBe('#LICZBA!');
});
it('P16-065 ODDLPRICE prices short and long final coupons with accrued-interest subtraction',()=>{
  expect(calc('ODDLPRICE('+odd+'0.0405,100,2,0)')).toBeCloseTo(99.87828601472134,10);
  expect(calc('ODDLPRICE(DATE(2024,4,1),DATE(2024,7,1),DATE(2024,1,1),0.04,0,100,2,0)')).toBe(101);
  expect(calc('ODDLPRICE(DATE(2024,7,1),DATE(2025,1,1),DATE(2024,1,1),0.04,0,100,2,1)')).toBe(102);
  expect(String(calc('ODDLPRICE(40010,40020,40000,0.04,0.03,100,3)'))).toBe('#LICZBA!');
});
it('P16-066 ODDLYIELD inverts final irregular coupon price and supports valid negative implied yield',()=>{
  expect(calc('ODDLYIELD(DATE(2008,4,20),DATE(2008,6,15),DATE(2007,12,24),0.0375,99.875,100,2,0)')).toBeCloseTo(0.04519223562916898,10);
  expect(calc('ODDLYIELD('+odd+'ODDLPRICE('+odd+'0.0405,100,2,0),100,2,0)')).toBeCloseTo(0.0405,10);
  expect(calc('ODDLYIELD(DATE(2024,4,1),DATE(2024,7,1),DATE(2024,1,1),0,110,100,2,0)')).toBeCloseTo(-4/11,10);
  expect(String(calc('ODDLYIELD(40020,40010,40000,0.04,100,100,2)'))).toBe('#LICZBA!');
});
it('P16-067 BAHTTEXT spells Thai baht and satang, with proper special tens and rounding',()=>{
  expect(calc('BAT.TEKST(1234)')).toBe('หนึ่งพันสองร้อยสามสิบสี่บาทถ้วน');
  expect(calc('BAHTTEXT(21.25)')).toBe('ยี่สิบเอ็ดบาทยี่สิบห้าสตางค์');
  expect(calc('BAHTTEXT(1000000)')).toBe('หนึ่งล้านบาทถ้วน');
  expect(calc('BAHTTEXT(0)')).toBe('ศูนย์บาทถ้วน');
  expect(calc('BAHTTEXT(0.999)')).toBe('หนึ่งบาทถ้วน');
  expect(String(calc('BAHTTEXT(1e20)'))).toBe('#LICZBA!');
});
it('P16-068 SUMIF and AVERAGEIF keep representable large aggregate values and signal true overflow',()=>{
  expect(calc('SUMIF({1,1,1},1,{1e308,1e308,-1e308})')).toBe(1e308);
  expect(calc('AVERAGEIF({1,1},1,{1e308,1e308})')).toBe(1e308);
  expect(String(calc('SUMIF({1,1},1,{1e308,1e308})'))).toBe('#LICZBA!');
  expect(String(calc('AVERAGEIF({1,2},3,{4,5})'))).toBe('#DZIEL/0!');
});
it('P16-069 SUMIFS and AVERAGEIFS use compensated/scaled sums after applying multiple criteria',()=>{
  expect(calc('SUMIFS({1e308,1e308,-1e308},{1,1,1},1,{2,2,2},2)')).toBe(1e308);
  expect(calc('AVERAGEIFS({1e308,1e308},{1,1},1,{2,2},2)')).toBe(1e308);
  expect(String(calc('SUMIFS({1e308,1e308},{1,1},1)'))).toBe('#LICZBA!');
  expect(calc('SUMIFS({1e308,1e308},{1,2},1)')).toBe(1e308);
});
it('P16-070 COVAR and COVARIANCE.S keep independent axis scales and valid covariance across extremes',()=>{
  expect(calc('COVARIANCE.P({1e308,-1e308},{1e-308,-1e-308})')).toBeCloseTo(1,12);
  expect(calc('COVARIANCE.S({1e308,-1e308},{1e-308,-1e-308})')).toBeCloseTo(2,12);
  expect(calc('COVAR({1,2,3},{2,4,6})')).toBeCloseTo(4/3,12);
  expect(calc('COVARIANCE.S({1,2,3},{2,4,6})')).toBe(2);
  expect(calc('COVAR({1e308,1e308},{1,2})')).toBe(0);
  expect(String(calc('COVARIANCE.S({1},{1})'))).toBe('#DZIEL/0!');
  expect(normalizeFormula('=PROCENT(1;2)')).toBe('=PERCENTOF(1,2)');
});
