import {expect,it} from 'vitest';
import {formatValue} from '../src/sheets/format';
import {normalizePage,pageW,pageH,printableArea} from '../src/io/page';
import {parseLine,paraData} from '../src/io/para';
import {slidePrintSize} from '../src/slides/printSize';

it('057 does not crash the grid on pathological precision or display non-finite numbers',()=>{
 expect(formatValue(12,'0.'+'0'.repeat(101))).toBe('12');
 expect(formatValue(Infinity,'0.00')).toBe('#LICZBA!');
 expect(formatValue(1e307,'0%')).toBe('1,00000E+309%');
 expect(formatValue(0.125,'0.0%')).toBe('12,5%');
});
it('058 dates outside the supported calendar return an explicit error',()=>{
 expect(formatValue(1e100,'dd.mm.yyyy')).toBe('#LICZBA!');
 expect(formatValue(45000,'dd.mm.yyyy')).toBe('15.03.2023');
});
it('059 malformed page geometry leaves valid printable space',()=>{
 const invalid=normalizePage({w:NaN,h:-1});
 expect(invalid).toMatchObject({w:21,h:29.7});
 const tiny=normalizePage({w:4,h:6,mt:4,mb:4,ml:5,mr:5,cols:3,colGap:15});
 expect(pageW(tiny)-tiny.ml-tiny.mr).toBeGreaterThanOrEqual(2);
 expect(pageH(tiny)-tiny.mt-tiny.mb).toBeGreaterThanOrEqual(2);
 expect(printableArea(tiny).w).toBeGreaterThan(1);
 expect(printableArea(tiny).h).toBeGreaterThan(1);
});
it('060 invalid line spacing is rejected rather than partly parsed or injected into attributes',()=>{
 expect(parseLine('1.2.3')).toBeNull();
 expect(parseLine('9'.repeat(400)+'pt')).toBeNull();
 expect(parseLine('min14,5pt')).toEqual({mode:'atLeast',n:14.5});
 expect(paraData({lineHeight:'1" invalid="x',spaceBefore:Infinity})).toBe('');
 expect(paraData({lineHeight:'1.5',spaceBefore:0})).toBe(' data-sb="0" data-lh="1.5"');
});
it('061 invalid slide dimensions cannot produce invalid CSS or PDF geometry',()=>{
 for(const [w,h] of [[0,540],[960,-1],[Infinity,540],[960,NaN]])expect(()=>slidePrintSize(w,h,true)).toThrow(RangeError);
 expect(()=>slidePrintSize(Number.MAX_VALUE,540,true)).toThrow(RangeError);
 expect(slidePrintSize(960,540,true)).toMatchObject({width:1280,height:720});
});
