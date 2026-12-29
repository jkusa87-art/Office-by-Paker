import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {newDeck} from '../src/slides/model';
import {exportOdp,importOdp} from '../src/slides/odp';
import JSZip from 'jszip';
async function formulas(cases:[string,number|string][]) {
 const wb=newWorkbook();const sh=wb.sheets[0];
 cases.forEach(([f],i)=>setCell(sh,i,2,{f}));
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);cases.forEach(([,want],i)=>{const v=e.value(0,i,2);expect(typeof want==='string'?String(v):v).toBe(want);});};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P05-013 PERMUT counts ordered selections without repetition',async()=>{
 await formulas([['PERMUT(100,3)',970200],['PERMUT(6.8,3.2)',120],['PERMUT(3,0)',1],['PERMUT(3,4)','#LICZBA!'],['PERMUT(0,0)','#LICZBA!'],['PERMUT(1000000000,1000000000)','#LICZBA!'],['PERMUT(1/0,2)','#DZIEL/0!']]);
});
it('P05-014 PERMUTATIONA counts ordered selections with repetition',async()=>{
 await formulas([['PERMUTATIONA(3,2)',9],['PERMUTATIONA(2,3)',8],['PERMUTATIONA(6.8,3.2)',216],['PERMUTATIONA(3,0)',1],['PERMUTATIONA(0,1)','#LICZBA!'],['PERMUTATIONA(2,-1)','#LICZBA!'],['PERMUTATIONA(100,1000)','#LICZBA!']]);
});
it('P05-015 MULTINOMIAL calculates partitions without intermediate factorial overflow',async()=>{
 await formulas([['MULTINOMIAL(2,3,4)',1260],['MULTINOMIAL(1000,1)',1001],['MULTINOMIAL(5,0)',1],['MULTINOMIAL(2.8,3.1)',10],['MULTINOMIAL(-1,2)','#LICZBA!'],['MULTINOMIAL(1/0,2)','#DZIEL/0!'],['MULTINOMIAL(1000000000,1000000000)','#LICZBA!']]);
});
it('P05-016 malformed ODP line geometry must not silently erase the line',async()=>{
 const deck=newDeck();deck.slides[0].els=[{id:'line',type:'line',x:10,y:20,w:200,h:100}];
 const zip=await JSZip.loadAsync(await exportOdp(deck));
 const xml=await zip.file('content.xml')!.async('string');
 const re=/(<draw:line\b[^>]*svg:x1=")[^"]+(")/;
 expect(re.test(xml)).toBe(true);
 zip.file('content.xml',xml.replace(re,'$1invalid$2'));
 await expect(importOdp(await zip.generateAsync({type:'uint8array'}))).rejects.toThrow(/geometria linii ODP/);
 zip.file('content.xml',xml.replace(re,(_,a,b)=>a+'0'+b));
 expect((await importOdp(await zip.generateAsync({type:'uint8array'}))).slides[0].els[0].x).toBe(0);
});
