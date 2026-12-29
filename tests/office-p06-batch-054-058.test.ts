import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {alignSlideElements, type El} from '../src/slides/model';
async function verify(cases:[string,number|string,number?][]){
 const wb=newWorkbook(),sh=wb.sheets[0];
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
it('P06-054 lognormal density and CDF, legacy compatibility and invalid domain',async()=>{
 await verify([['LOGNORM.DIST(1,0,1,TRUE)',0.5],['LOGNORM.DIST(1,0,1,FALSE)',0.3989422804014327],['LOGNORMDIST(4,3.5,1.2)',0.0390836,1e-7],['LOGNORM.DIST(0,0,1,TRUE)','#LICZBA!'],['LOGNORM.DIST(1,0,1,1/0)','#DZIEL/0!']]);
});
it('P06-055 lognormal quantile with valid and invalid probabilities',async()=>{
 await verify([['LOGNORM.INV(0.5,1,2)',Math.E],['LOGINV(0.039084,3.5,1.2)',4.0000252,1e-6],['LOGNORM.INV(1,0,1)','#LICZBA!'],['LOGNORM.INV(0.5,0,0)','#LICZBA!']]);
});
it('P06-056 Weibull distribution, density and boundary',async()=>{
 await verify([['WEIBULL.DIST(2,2,2,TRUE)',1-Math.exp(-1)],['WEIBULL(2,2,2,FALSE)',Math.exp(-1)],['WEIBULL.DIST(0,1,2,FALSE)',0.5],['WEIBULL.DIST(0,2,2,FALSE)',0],['WEIBULL.DIST(-1,2,2,TRUE)','#LICZBA!'],['WEIBULL.DIST(1,0,2,TRUE)','#LICZBA!']]);
});
it('P06-057 confidence margin uses lower-tail quantile and truncated sample size',async()=>{
 await verify([['CONFIDENCE.NORM(0.05,2.5,50)',0.692951912174839,1e-8],['CONFIDENCE(0.05,2.5,50.9)',0.692951912174839,1e-8],['CONFIDENCE.NORM(1E-20,1,1)',9.33604484923406,1e-8],['CONFIDENCE.NORM(1,1,10)','#LICZBA!'],['CONFIDENCE.NORM(0.05,1,0.5)','#LICZBA!']]);
});
it('P06-058 exact fractional center alignment preserves group geometry on both axes',()=>{
 const a:El={id:'a',type:'rect',x:10.25,y:20.125,w:30.5,h:40.25,grp:'g'};
 const b:El={id:'b',type:'rect',x:50.125,y:65.75,w:10.5,h:10.25,grp:'g'};
 alignSlideElements([a,b],'c',960.5,540.25);
 expect((a.x+b.x+b.w)/2).toBeCloseTo(480.25,10);
 expect(b.x-a.x).toBeCloseTo(39.875,10);
 alignSlideElements([a,b],'m',960.5,540.25);
 expect((a.y+b.y+b.h)/2).toBeCloseTo(270.125,10);
 expect(b.y-a.y).toBeCloseTo(45.625,10);
});
