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
it('P05-071 COMPLEX produces standard signed text with lowercase i or j',async()=>{await verify([['COMPLEX(3,4)','3+4i'],['COMPLEX(0,-1,"j")','-j'],['COMPLEX(5,1)','5+i'],['COMPLEX(0,0)','0'],['COMPLEX(3,0)','3'],['COMPLEX(3,4,"I")','#ARG!'],['COMPLEX(1/0,2)','#DZIEL/0!']]);});
it('P05-072 IMREAL reads signed, exponential and purely imaginary coefficients',async()=>{await verify([['IMREAL("6-9i")',6],['IMREAL("1E-3+2E+2j")',0.001],['IMREAL("-i")',0],['IMREAL(-4)',-4],['IMREAL("1+2+3i")','#LICZBA!'],['IMREAL(1/0)','#DZIEL/0!']]);});
it('P05-073 IMAGINARY reads signed unit coefficients and pure real values',async()=>{await verify([['IMAGINARY("3+4i")',4],['IMAGINARY("0-j")',-1],['IMAGINARY(4)',0],['IMAGINARY("1E-3-2E-3j")',-0.002],['IMAGINARY("2I")','#ARG!']]);});
it('P05-074 IMABS computes stable complex magnitude',async()=>{await verify([['IMABS("5+12i")',13],['IMABS("-3-4j")',5],['IMABS("0")',0],['IMABS("1E200+1E200i")/1E200',Math.SQRT2],['IMABS("1E309i")','#LICZBA!']]);});
it('P05-075 IMARGUMENT uses quadrant and rejects the zero vector',async()=>{await verify([['IMARGUMENT("3+4i")',Math.atan2(4,3)],['IMARGUMENT("-1+i")',3*Math.PI/4],['IMARGUMENT("-i")',-Math.PI/2],['IMARGUMENT(-1)',Math.PI],['IMARGUMENT(0)','#DZIEL/0!']]);});
it('P05-076 IMCONJUGATE retains suffix and reverses the imaginary sign',async()=>{await verify([['IMCONJUGATE("3+4i")','3-4i'],['IMCONJUGATE("-j")','j'],['IMCONJUGATE("2-3j")','2+3j'],['IMCONJUGATE(4)','4'],['IMCONJUGATE("bad")','#LICZBA!']]);});
