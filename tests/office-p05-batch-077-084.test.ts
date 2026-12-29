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
it('P05-077 IMSUM: variadic sum, suffix, errors',async()=>verify([['IMSUM("3+4i","1-2i",2)','6+2i'],['IMSUM(2,"j")','2+j'],['IMSUM("i","j")','#ARG!'],['IMSUM()','#ARG!']]));
it('P05-078 IMSUB: subtract complex values',async()=>verify([['IMSUB("3+4j","1-2j")','2+6j'],['IMSUB(2,"i")','2-i'],['IMSUB("i")','#ARG!']]));
it('P05-079 IMPRODUCT: product of complex values',async()=>verify([['IMPRODUCT("1+i","1-i",3)','6'],['IMPRODUCT("j","j")','-1'],['IMPRODUCT("i","j")','#ARG!']]));
it('P05-080 IMDIV: complex division and zero guard',async()=>verify([['IMDIV("3+4i","1+2i")','2.2-0.4i'],['IMDIV("1e300+1e300i","1e300+1e300i")','1'],['IMDIV(1,0)','#LICZBA!']]));
it('P05-081 IMLN: principal logarithm',async()=>verify([['IMREAL(IMLN("3+4i"))',Math.log(5)],['IMAGINARY(IMLN(-1))',Math.PI],['IMLN(0)','#LICZBA!']]));
it('P05-082 IMLOG10: base ten complex logarithm',async()=>verify([['IMREAL(IMLOG10(100))',2],['IMAGINARY(IMLOG10("j"))',Math.PI/(2*Math.LN10)],['IMLOG10(0)','#LICZBA!']]));
it('P05-083 IMLOG2: base two complex logarithm',async()=>verify([['IMREAL(IMLOG2(8))',3],['IMAGINARY(IMLOG2(-1))',Math.PI/Math.LN2],['IMLOG2(0)','#LICZBA!']]));
it('P05-084 IMEXP: complex exponential',async()=>verify([['IMEXP(0)','1'],['IMREAL(IMEXP("i"))',Math.cos(1)],['IMAGINARY(IMEXP("j"))',Math.sin(1)],['IMEXP(1000)','#LICZBA!']]));
