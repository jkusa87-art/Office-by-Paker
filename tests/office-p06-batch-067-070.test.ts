import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
async function verify(cases:[string,number|string,number?][]){
 const wb=newWorkbook(),sh=wb.sheets[0];
 [1,2,3,6,true,'text',0].forEach((v,r)=>setCell(sh,r,1,{v}));
 cases.forEach(([f],r)=>setCell(sh,r,0,{f}));
 for(const copy of [wb,await importXlsx(await exportXlsx(wb)),await importOds(await exportOds(wb))]){
  const e=new Evaluator(copy);
  cases.forEach(([f,want,tolerance],r)=>{
   expect(copy.sheets[0].cells[r+',0'].f).toBe(f);
   const v=e.value(0,r,0);
   if(typeof want==='string')expect(String(v)).toBe(want);
   else {expect(typeof v).toBe('number');expect(Math.abs((v as number)-want)).toBeLessThanOrEqual(tolerance??1e-10);}
  });
 }
}
it('P06-067 ERF integrates from zero or between bounds, including small tails',async()=>{
 await verify([['ERF(1)',0.8427007929497149],['ERF(-1)',-0.8427007929497149],['ERF(1,0)',-0.8427007929497149],['ERF(5,6)',1.5374382746913227e-12,1e-23],['ERF.PRECISE(1E-12)',1.1283791670955126e-12,1e-24],['ERF(1/0)','#DZIEL/0!']]);
});
it('P06-068 ERFC preserves complementary probability in the far tail',async()=>{
 await verify([['ERFC(1)',0.1572992070502851],['ERFC(-1)',1.8427007929497149],['ERFC(0)',1],['ERFC.PRECISE(6)',2.1519736712498916e-17,1e-27],['ERFC(1,2)','#ARG!']]);
});
it('P06-069 population skewness ignores text and logical cells but includes numeric zero',async()=>{
 await verify([['SKEW.P(1,2,3)',0],['SKEW.P(1,1,4)',Math.SQRT1_2],['SKEW.P(B1:B4)',0.6872431934890912,1e-8],['SKEW.P(B5,B6,1,1,4)',Math.SQRT1_2],['SKEW.P(2,2,2)','#DZIEL/0!'],['SKEW.P(1,2)','#DZIEL/0!']]);
});
it('P06-070 one-tailed Z test with known and sample deviation, invalid and empty data',async()=>{
 await verify([['Z.TEST(B1:B3,2)',0.5],['ZTEST(B1:B3,1,1)',0.0416322583317752],['Z.TEST(B1:B3,3,1)',0.9583677416682248],['Z.TEST(B1:B3,2,0)','#DZIEL/0!'],['Z.TEST(B20:B22,2)','#N/D!']]);
});
