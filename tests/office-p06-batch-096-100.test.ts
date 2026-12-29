import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';

async function copies(wb:ReturnType<typeof newWorkbook>){
 return [wb,await importXlsx(await exportXlsx(wb)),await importOds(await exportOds(wb))];
}
it('P06-096 FORMULATEXT reads source formula rather than its value',async()=>{
 const wb=newWorkbook(),s=wb.sheets[0];
 setCell(s,0,1,{f:'1+2'});setCell(s,1,1,{v:3});
 setCell(s,0,0,{f:'FORMULATEXT(B1)'});setCell(s,1,0,{f:'FORMULATEXT(B2)'});setCell(s,2,0,{f:'FORMULATEXT(B1:B2)'});
 for(const copy of await copies(wb)){const e=new Evaluator(copy);expect(e.value(0,0,0)).toBe('=1+2');expect(String(e.value(0,1,0))).toBe('#N/D!');expect(e.value(0,2,0)).toBe('=1+2');}
});
it('P06-097 NUMBERVALUE handles explicit separators and percent suffixes without accepting malformed values',async()=>{
 const wb=newWorkbook(),s=wb.sheets[0];
 const cases:[string,number|string][]=[['NUMBERVALUE("2.500,27",",",".")',2500.27],['NUMBERVALUE("9%%",".",",")',0.0009],['NUMBERVALUE(" 3 000 ",","," ")',3000],['NUMBERVALUE("",".",",")',0],['NUMBERVALUE("1,2.3",",",".")','#ARG!'],['NUMBERVALUE("1.2.3",".",",")','#ARG!']];
 cases.forEach(([f],r)=>setCell(s,r,0,{f}));
 for(const copy of await copies(wb)){const e=new Evaluator(copy);cases.forEach(([,v],r)=>{if(typeof v==='number')expect(e.value(0,r,0)).toBeCloseTo(v,12);else expect(String(e.value(0,r,0))).toBe(v);});}
});
it('P06-098 FREQUENCY spills bin counts and an overflow bucket and ignores nonnumeric cells',async()=>{
 const wb=newWorkbook(),s=wb.sheets[0];
 [1,2,2,4,10,'text',true].forEach((v,r)=>setCell(s,r,1,{v}));
 [2,5].forEach((v,r)=>setCell(s,r,2,{v}));
 setCell(s,0,0,{f:'FREQUENCY(B1:B8,C1:C2)'});
 for(const copy of await copies(wb)){const e=new Evaluator(copy);expect([0,1,2].map(r=>e.value(0,r,0))).toEqual([3,1,1]);}
});
it('P06-099 ISBLANK preserves named-reference identity for a formula referencing an empty cell',async()=>{
 const wb=newWorkbook(),s=wb.sheets[0];
 setCell(s,0,1,{f:'B3'});wb.names=[{name:'Filled',ref:'$B$1'},{name:'EmptyCell',ref:'$B$2'}];
 setCell(s,0,0,{f:'ISBLANK(Filled)'});setCell(s,1,0,{f:'ISBLANK(EmptyCell)'});
 const e=new Evaluator(wb);expect(e.value(0,0,0)).toBe(false);expect(e.value(0,1,0)).toBe(true);
});
it('P06-100 ROW/COLUMN resolve workbook named references as coordinates',()=>{
 const wb=newWorkbook(),s=wb.sheets[0];wb.names=[{name:'Area',ref:'$D$7:$F$10'}];
 setCell(s,0,0,{f:'ROW(Area)'});setCell(s,1,0,{f:'COLUMN(Area)'});
 const e=new Evaluator(wb);expect(e.value(0,0,0)).toBe(7);expect(e.value(0,1,0)).toBe(4);
});
