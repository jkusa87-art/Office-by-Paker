import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import JSZip from 'jszip';
async function verify(fn:string,cases:[string,number|string][],modern=true){
 const wb=newWorkbook(),sh=wb.sheets[0];
 [10,20,20,40,'ignore'].forEach((v,i)=>setCell(sh,i,0,{v}));
 setCell(sh,5,0,{f:'1/0'});
 cases.forEach(([f],i)=>setCell(sh,i,4,{f}));
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);cases.forEach(([f,want],i)=>{const v=e.value(0,i,4);if(typeof want==='string')expect(String(v),f).toBe(want);else expect(v,f).toBeCloseTo(want,10);});};
 check(wb);const x=await exportXlsx(wb),o=await exportOds(wb);
 if(modern){expect(await (await JSZip.loadAsync(x)).file('xl/worksheets/sheet1.xml')!.async('string')).toContain('_xlfn.'+fn+'(');expect(await (await JSZip.loadAsync(o)).file('content.xml')!.async('string')).toContain('COM.MICROSOFT.'+fn+'(');}
 check(await importXlsx(x));check(await importOds(o));
}
it('P05-067 RANK.AVG averages ties in either order and propagates errors',async()=>{await verify('RANK.AVG',[['RANK.AVG(20,A1:A5)',2.5],['RANK.AVG(20,A1:A5,1)',2.5],['RANK.AVG(40,A1:A4)',1],['RANK.AVG(40,A1:A4,-1)',4],['RANK.AVG(30,A1:A4)','#N/D!'],['RANK.AVG(20,A1:A6)','#DZIEL/0!']]);});
it('P05-068 PERCENTILE.EXC interpolates only within exclusive sample positions',async()=>{await verify('PERCENTILE.EXC',[['PERCENTILE.EXC(A1:A5,0.2)',10],['PERCENTILE.EXC(A1:A4,0.3)',15],['PERCENTILE.EXC(A1:A4,0.8)',40],['PERCENTILE.EXC(A1:A4,0.1)','#LICZBA!'],['PERCENTILE.EXC(A1:A4,1)','#LICZBA!'],['PERCENTILE.EXC(A1:A6,0.5)','#DZIEL/0!']]);});
it('P05-069 QUARTILE.EXC uses exclusive interpolation and truncates quartile selector',async()=>{await verify('QUARTILE.EXC',[['QUARTILE.EXC(A1:A4,1)',12.5],['QUARTILE.EXC(A1:A4,2)',20],['QUARTILE.EXC(A1:A4,3.8)',35],['QUARTILE.EXC(A1:A4,0)','#LICZBA!'],['QUARTILE.EXC(A1:A4,4)','#LICZBA!'],['QUARTILE.EXC(A1,1)','#LICZBA!']]);});
it('P05-070 WEEKNUM supports Sunday Monday alternate start and ISO year boundaries',async()=>{await verify('WEEKNUM',[['WEEKNUM(DATE(2021,1,1))',1],['WEEKNUM(DATE(2021,1,3),1)',2],['WEEKNUM(DATE(2021,1,3),2)',1],['WEEKNUM(DATE(2021,1,4),11)',2],['WEEKNUM(DATE(2021,1,2),16)',2],['WEEKNUM(DATE(2021,1,1),21)',53],['WEEKNUM(DATE(2021,1,4),21)',1],['WEEKNUM(DATE(2021,1,4),3)','#LICZBA!']],false);});
