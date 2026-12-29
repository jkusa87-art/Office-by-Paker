import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator,ARRAY_FN,normalizeFormula} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
async function verify(f:string,want:(number|string)[][],data?:(number|string)[][]){
 const wb=newWorkbook(),sh=wb.sheets[0];
 data?.forEach((row,r)=>row.forEach((v,c)=>setCell(sh,r,c,{v})));
 setCell(sh,8,0,{f});
 const check=(copy:typeof wb)=>{
  const e=new Evaluator(copy);expect(copy.sheets[0].cells['8,0'].f).toBe(f);
  want.forEach((row,r)=>row.forEach((v,c)=>{
   const actual=e.value(0,8+r,c);expect(typeof actual==='number'?actual:String(actual)).toBe(v);
  }));
 };
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P06-037 TEXTBEFORE supports literal delimiters, negative occurrence and fallback',async()=>{
 expect(normalizeFormula('TEKST.PRZED("a:b";":")')).toBe('TEXTBEFORE("a:b",":")');
 await verify('TEXTBEFORE("a:b:c",":",-1)',[['a:b']]);
 await verify('TEXTBEFORE("OneXTwo","x",,1)',[['One']]);
 await verify('TEXTBEFORE("abc",":",,,,"missing")',[['missing']]);
 await verify('TEXTBEFORE("abc",":",1,0,1)',[['abc']]);
 await verify('TEXTBEFORE("a*b","*")',[['a']]);
});
it('P06-038 TEXTAFTER supports reverse delimiters, overlap, case insensitive offsets and empty delimiter',async()=>{
 await verify('TEXTAFTER("a:b:c",":",-1)',[['c']]);
 await verify('TEXTAFTER("aAA","aa",-1,1)',[['']]);
 await verify('TEXTAFTER("aİZ","Z",1,1)',[['']]);
 await verify('TEXTAFTER("abc","")',[['abc']]);
 await verify('TEXTAFTER("abc",":",1,0,1)',[['']]);
});
it('P06-039 TEXTSPLIT spills a padded rectangular table and accepts omitted column delimiter',async()=>{
 expect(ARRAY_FN.test('TEXTSPLIT("a,b",",")')).toBe(true);
 await verify('TEXTSPLIT("a,b;c",",",";",0,0,"-")',[['a','b'],['c','-']]);
 await verify('TEXTSPLIT("a;;b",,";",TRUE)',[['a'],['b']]);
 await verify('TEXTSPLIT("aXbxc","x",,FALSE,1)',[['a','b','c']]);
 await verify('TEXTSPLIT("a","","")',[['#ARG!']]);
});
it('P06-040 SORTBY sorts full rows by external keys, then columns, with stable ties and invalid shape checks',async()=>{
 expect(ARRAY_FN.test('SORTBY(A1:B3,C1:C3)')).toBe(true);
 await verify('SORTBY(A1:B3,C1:C3,1,B1:B3,-1)',[['C',7],['B',3],['A',9]],[['A',9,2],['B',3,1],['C',7,1]]);
 await verify('SORTBY(A1:C2,A2:C2,-1)',[['C','A','B'],[3,2,1]],[['A','B','C'],[2,1,3]]);
 await verify('SORTBY(A1:B3,C1:C2)',[['#ARG!']],[['A',9,2],['B',3,1],['C',7,1]]);
});
it('P06-033 follow-up accepts omitted match mode without changing the reverse search',async()=>{
 await verify('XMATCH(4,A1:A3,,-1)',[[3]],[[4],[2],[4]]);
});
