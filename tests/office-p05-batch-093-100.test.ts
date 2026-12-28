import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
async function verify(cases:[string,number|string][]){
 const wb=newWorkbook();cases.forEach(([f],i)=>setCell(wb.sheets[0],i,0,{f}));
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);for(const [i,[f,want]] of cases.entries()){expect(copy.sheets[0].cells[i+',0']?.f,f).toBe(f);const v=e.value(0,i,0);if(typeof want==='number')expect(v,f).toBeCloseTo(want,12);else if(want.startsWith('#'))expect(String(v),f).toBe(want);else expect(v,f).toBe(want);}};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P05-093 IMCOT reciprocal tangent',async()=>verify([['IMREAL(IMCOT(1))',1/Math.tan(1)],['IMAGINARY(IMCOT("i"))',-1/Math.tanh(1)],['IMCOT("1000j")','-j'],['IMCOT(0)','#LICZBA!']]));
it('P05-094 IMSEC reciprocal cosine',async()=>verify([['IMSEC(0)','1'],['IMREAL(IMSEC("2i"))',1/Math.cosh(2)],['IMAGINARY(IMSEC("1+i"))',0.591083841721045],['IMSEC("1000i")','0']]));
it('P05-095 IMCSC reciprocal sine',async()=>verify([['IMREAL(IMCSC(1))',1/Math.sin(1)],['IMAGINARY(IMCSC("2j"))',-1/Math.sinh(2)],['IMCSC(0)','#LICZBA!']]));
it('P05-096 IMSECH reciprocal hyperbolic cosine',async()=>verify([['IMSECH(0)','1'],['IMREAL(IMSECH(2))',1/Math.cosh(2)],['IMREAL(IMSECH("i"))',1/Math.cos(1)],['IMSECH(1000)','0']]));
it('P05-097 IMCSCH reciprocal hyperbolic sine',async()=>verify([['IMREAL(IMCSCH(2))',1/Math.sinh(2)],['IMAGINARY(IMCSCH("i"))',-1/Math.sin(1)],['IMCSCH(0)','#LICZBA!']]));
it('P05-098 NETWORKDAYS.INTL weekend masks, custom weekend, holiday, signed interval',async()=>verify([['NETWORKDAYS.INTL(DATE(2026,1,5),DATE(2026,1,11))',5],['NETWORKDAYS.INTL(DATE(2026,1,5),DATE(2026,1,11),11,DATE(2026,1,5))',5],['NETWORKDAYS.INTL(DATE(2026,1,11),DATE(2026,1,5),"0000011")',-5],['NETWORKDAYS.INTL(46000,46007,"1111111")',0],['NETWORKDAYS.INTL(1,2,"bad")','#ARG!']]));
it('P05-099 WORKDAY.INTL custom weekends, holidays, negative day counts',async()=>verify([['WORKDAY.INTL(DATE(2026,1,9),1)-DATE(2026,1,12)',0],['WORKDAY.INTL(DATE(2026,1,9),1,11)-DATE(2026,1,10)',0],['WORKDAY.INTL(DATE(2026,1,9),1,1,DATE(2026,1,12))-DATE(2026,1,13)',0],['WORKDAY.INTL(DATE(2026,1,12),-1)-DATE(2026,1,9)',0],['WORKDAY.INTL(46000,1,"1111111")','#ARG!']]));
it('P05-100 DAYS360 European and US month-end conventions',async()=>verify([['DAYS360(DATE(2026,1,31),DATE(2026,2,28),TRUE)',28],['DAYS360(DATE(2026,1,31),DATE(2026,2,28),FALSE)',30],['DAYS360(DATE(2026,1,1),DATE(2026,12,31))',360],['DAYS360(DATE(2026,3,1),DATE(2026,2,1))',-30]]));
