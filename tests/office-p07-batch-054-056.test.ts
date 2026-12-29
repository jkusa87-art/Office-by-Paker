import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
async function verify(cases:[string,number|string][],setup?:(wb:ReturnType<typeof newWorkbook>)=>void){
 const wb=newWorkbook();setup?.(wb);cases.forEach(([f],r)=>setCell(wb.sheets[0],r,4,{f}));
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);cases.forEach(([f,want],r)=>{
  expect(copy.sheets[0].cells[r+',4']?.f).toBe(f);
  const v=e.value(0,r,4);if(typeof want==='number'){
   if(want===0)expect(v,f).toBe(0);
   else {expect(typeof v,f).toBe('number');expect((v as number)/want,f).toBeCloseTo(1,8);}
  }else expect(String(v),f).toBe(want);
 });};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
import {alignSlideElements, type El} from '../src/slides/model';
it('P07-054 Student t quantiles: left, two tails, tiny tail, legacy and both formats',async()=>{
 await verify([['T.INV(0.75,1)',1],['T.INV(0.25,1)',-1],['T.INV(0.5,1)',0],
 ['T.INV(0.75,2)',Math.sqrt(2/3)],['T.INV.2T(0.5,1)',1],['TINV(0.5,1)',1],
 ['T.INV.2T(1E-100,1)',2e100/Math.PI],['T.INV.2T(1,10)',0],
 ['T.INV(0,1)','#LICZBA!'],['T.INV.2T(0,1)','#LICZBA!'],['T.INV(0.5,0)','#LICZBA!']]);
});
it('P07-055 inverse F quantiles preserve small right tails and round trip',async()=>{
 await verify([['F.INV(0.75,2,2)',3],['F.INV.RT(0.25,2,2)',3],['FINV(0.25,2,2)',3],
 ['F.INV.RT(1E-100,2,2)',1e100],['F.INV(1E-100,2,2)',1e-100],
 ['F.INV(0,2,2)',0],['F.INV.RT(1,2,2)',0],['F.INV.RT(0,2,2)','#LICZBA!'],
 ['F.INV(0.5,0,2)','#LICZBA!']]);
});
it('P07-056 alignment rejects negative imported dimensions atomically, including grouped elements',()=>{
 const a:El={id:'a',type:'rect',x:10,y:15,w:100,h:50,grp:'g'};
 const b:El={id:'b',type:'rect',x:40,y:25,w:-10,h:20,grp:'g'};
 const c:El={id:'c',type:'rect',x:200,y:40,w:50,h:30};
 const els=[a,b,c],before=structuredClone(els);
 alignSlideElements(els,'l',960,540);expect(els).toEqual(before);
 b.w=10;alignSlideElements(els,'l',960,540);
 expect(c.x).toBe(10);expect(b.x-a.x).toBe(30);
});
