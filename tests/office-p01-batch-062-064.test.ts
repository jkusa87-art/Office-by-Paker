import {expect,it} from 'vitest';
import {fitImage} from '../src/io/page';
import {formatValue} from '../src/sheets/format';

it('062 imported image geometry remains finite even when dimensions are invalid',()=>{
  expect(fitImage({w:800,h:600},Infinity,undefined,{w:400,h:300})).toEqual({w:400,h:300});
  expect(fitImage({w:0,h:0},undefined,undefined,{w:400,h:300})).toEqual({w:300,h:300});
  expect(fitImage({w:800,h:600},200,undefined,{w:400,h:300})).toEqual({w:200,h:150});
  expect(fitImage({w:800,h:600},undefined,undefined,{w:NaN,h:0})).toEqual({w:1,h:1});
});
it('063 mandatory integer placeholders preserve leading zeros in spreadsheet displays',()=>{
  expect(formatValue(12,'00000')).toBe('00012');
  expect(formatValue(-12,'00000')).toBe('-00012');
  expect(formatValue(123456,'00000')).toBe('123456');
  expect(formatValue(12,'00000.00')).toBe('00012,00');
});
it('064 optional decimal placeholders trim insignificant zeros without dropping mandatory digits',()=>{
  expect(formatValue(1.2,'0.##')).toBe('1,2');
  expect(formatValue(1,'0.##')).toBe('1');
  expect(formatValue(1,'0.00##')).toBe('1,00');
  expect(formatValue(1.2340,'0.00##')).toBe('1,234');
  expect(formatValue(1234.5,'#,##0.0#')).toBe('1\u00a0234,5');
});
