import {expect,it} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportCsv,importCsv} from '../src/sheets/csv';

function calc(f:string){
 const wb=newWorkbook();setCell(wb.sheets[0],0,5,{f});return new Evaluator(wb).value(0,0,5);
}
it('P13-071: SERIESSUM sums finite terms without intermediate overflow or avoidable cancellation',()=>{
 expect(calc('SERIESSUM(1,0,1,{1e308,1e308,-1e308})')).toBe(1e308);
 expect(calc('SERIESSUM(1,0,1,{1e16,1,-1e16})')).toBe(1);
 expect(calc('SERIESSUM(2,0,1,{1,2,3})')).toBe(17);
 const wb=newWorkbook();setCell(wb.sheets[0],0,0,{f:'1/0'});setCell(wb.sheets[0],0,1,{v:1});setCell(wb.sheets[0],0,5,{f:'SERIESSUM(1,0,1,A1:B1)'});
 expect(String(new Evaluator(wb).value(0,0,5))).toBe('#DZIEL/0!');
 expect(String(calc('SERIESSUM(1e308,3,1,{1})'))).toBe('#LICZBA!');
});
it('P13-072: inclusive percentiles and quartiles require both positional arguments',()=>{
 for(const f of ['PERCENTILE({1,2,3})','QUARTILE({1,2,3})','PERCENTILE.INC({1,2,3},0.5,9)','QUARTILE.INC({1,2,3},2,9)'])expect(String(calc(f))).toBe('#ARG!');
 expect(calc('PERCENTILE.INC({1,2,3},0.5)')).toBe(2);expect(calc('QUARTILE({1,2,3},2)')).toBe(2);
});
it('P13-073: GCD and LCM no longer silently ignore invalid scalar arguments',()=>{
 expect(String(calc('GCD(24,"invalid")'))).toBe('#ARG!');expect(String(calc('LCM(24,"invalid")'))).toBe('#ARG!');
 expect(String(calc('GCD()'))).toBe('#ARG!');expect(String(calc('LCM(-0.2,2)'))).toBe('#LICZBA!');
 expect(calc('GCD(24.9,36.1)')).toBe(12);expect(calc('LCM(24,36)')).toBe(72);
});
it('P13-074: UNICODE rejects isolated high and low surrogates while valid supplementary characters work',()=>{
 expect(calc('UNICODE("😀")')).toBe(0x1f600);expect(calc('UNICODE("ą")')).toBe(261);
 expect(String(calc('UNICODE("\ud800")'))).toBe('#ARG!');expect(String(calc('UNICODE("\udc00")'))).toBe('#ARG!');
 expect(String(calc('UNICODE("A\ud800")'))).toBe('#ARG!');
});
it('P13-075: NUMBERVALUE permits omitted optional separators with current locale defaults',()=>{
 const Native=Intl.NumberFormat;
 // Exercise the real evaluation with both decimal-comma and decimal-point
 // defaults independently of the operating system used by CI.
 try{
  for(const locale of ['pl-PL','en-US']){
   Intl.NumberFormat=new Proxy(Native,{
    construct(target,args){return Reflect.construct(target,[args[0]??locale,args[1]]);},
    apply(target,_self,args){return Reflect.apply(target,Intl,[args[0]??locale,args[1]]);}
   });
   const parts=new Native(locale).formatToParts(1234567.5),decimal=parts.find(p=>p.type==='decimal')!.value,group=parts.find(p=>p.type==='group')!.value;
   expect(calc(`NUMBERVALUE("12${decimal}5",,"_")`)).toBe(12.5);
   const alternate=group==='.'?',':'.';expect(calc(`NUMBERVALUE("12${alternate}5","${alternate}",)`)).toBe(12.5);
   expect(calc('NUMBERVALUE("123",,)')).toBe(123);
   expect(calc(`NUMBERVALUE("${new Native(locale).format(1234567.5)}",,)`)).toBe(1234567.5);
  }
 }finally{Intl.NumberFormat=Native;}
});
it('P13-076: ADDRESS omitted style and reference mode retain documented defaults',()=>{
 expect(calc('ADDRESS(2,3,,FALSE)')).toBe('R2C3');
 expect(calc('ADDRESS(2,3,2,,"Dane 2026")')).toBe("'Dane 2026'!C$2");
 expect(calc('ADDRESS(2,3,,,)')).toBe('$C$2');
});
it('P13-077: PERCENTRANK accepts explicitly omitted significance for all variants',()=>{
 expect(calc('PERCENTRANK({1,2,3,4},2,)')).toBe(0.333);
 expect(calc('PERCENTRANK.INC({1,2,3,4},2,)')).toBe(0.333);
 expect(calc('PERCENTRANK.EXC({1,2,3,4},2,)')).toBe(0.4);
});
it('P13-078: FIXED handles a skipped decimal precision before no-grouping flag',()=>{
 expect(calc('FIXED(1234.5,,TRUE)')).toBe('1234,50');
 expect(calc('FIXED(1234.5,1,)')).toBe('1\u00a0234,5');
 expect(calc('FIXED(1234.5,,)')).toBe('1\u00a0234,50');
});
it('P13-079: UNIQUE allows the optional by-column argument to be skipped before exactly-once',()=>{
 const wb=newWorkbook();setCell(wb.sheets[0],0,0,{f:'UNIQUE({1;1;2;3},,TRUE)'});
 const ev=new Evaluator(wb);expect(ev.value(0,0,0)).toBe(2);expect(ev.value(0,1,0)).toBe(3);
 expect(ev.value(0,2,0)).toBe(null);
});
it('P13-080: CSV and TSV export reject malformed occupied addresses instead of silently dropping data',()=>{
 for(const bad of ['01,0','1,x','-1,0','1048576,0','0,16384','0,1,2']){
  const wb=newWorkbook();wb.sheets[0].cells[bad]={v:'nie zgub'};
  expect(()=>exportCsv(wb)).toThrow();expect(()=>exportCsv(wb,0,'\t')).toThrow();
 }
 const wb=newWorkbook();setCell(wb.sheets[0],0,0,{v:'tekst'});setCell(wb.sheets[0],1,1,{v:3});
 wb.sheets[0].cells['01,0']={s:{b:true}};
 const out=importCsv(exportCsv(wb));expect(out.cells['0,0'].v).toBe('tekst');expect(out.cells['1,1'].v).toBe(3);
});
