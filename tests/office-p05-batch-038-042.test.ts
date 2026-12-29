import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';

async function verify(cases:[string,number|string][]){
 const wb=newWorkbook();cases.forEach(([f],i)=>setCell(wb.sheets[0],i,0,{f}));
 const check=(copy:typeof wb)=>{
  const ev=new Evaluator(copy);
  for (const [i,[f,want]] of cases.entries()){
   const got=ev.value(0,i,0);
   if(typeof want==='string')expect(String(got),f).toBe(want);
   else {
    expect(typeof got,f).toBe('number');expect(Number.isFinite(got),f).toBe(true);
    if(want===0)expect(got,f).toBe(0);
    else expect((got as number)/want,f).toBeCloseTo(1,12);
   }
  }
 };
 check(wb); check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P05-038 DEGREES avoids premature overflow but rejects unrepresentable result',async()=>{
 await verify([['DEGREES(1E306)',1e306*(180/Math.PI)],['DEGREES(-1E306)',-1e306*(180/Math.PI)],['DEGREES(PI())',180],['DEGREES(1E308)','#LICZBA!']]);
});
it('P05-039 RADIANS retains large finite angles',async()=>{
 await verify([['RADIANS(1E308)',1e308*(Math.PI/180)],['RADIANS(-1E308)',-1e308*(Math.PI/180)],['RADIANS(180)',Math.PI],['RADIANS(1/0)','#DZIEL/0!']]);
});
it('P05-040 SQRTPI does not overflow a finite positive square root',async()=>{
 await verify([['SQRTPI(1E308)',Math.sqrt(1e308)*Math.sqrt(Math.PI)],['SQRTPI(0)',0],['SQRTPI(4)',2*Math.sqrt(Math.PI)],['SQRTPI(-1)','#LICZBA!']]);
});
it('P05-041 QUOTIENT reports numeric overflow instead of infinity',async()=>{
 await verify([['QUOTIENT(1E308,1E-308)','#LICZBA!'],['QUOTIENT(-9,2)',-4],['QUOTIENT(0,2)',0],['QUOTIENT(2,0)','#DZIEL/0!']]);
});
it('P05-042 MOD avoids intermediate overflow and retains divisor sign',async()=>{
 const a=1e308,b=1e-308;
 await verify([['MOD(1E308,1E-308)',a%b],['MOD(-5,3)',1],['MOD(5,-3)',-1],['MOD(-6,3)',0],['MOD(1,0)','#DZIEL/0!']]);
});
