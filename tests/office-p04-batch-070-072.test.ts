import {it,expect} from 'vitest';
import {newWorkbook,newSheet,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
function calc(f:string){
 const wb=newWorkbook(), sh=wb.sheets[0], other=newSheet('Dane');
 wb.sheets.push(other);
 [['yes','no'],['yes','yes']].forEach((row,r)=>row.forEach((v,c)=>setCell(sh,r,c,{v})));
 [[10,20],[30,40]].forEach((row,r)=>row.forEach((v,c)=>setCell(other,r,c,{v})));
 wb.names=[{name:'Criteria',ref:'Arkusz1!A1:B2'},{name:'Amounts',ref:'Dane!A1'},{name:'Alias',ref:'Amounts'}];
 setCell(sh,10,10,{f});
 return new Evaluator(wb).value(0,10,10);
}
it('P04-070 SEARCH supports wildcard substring matches and tilde escaping, FIND remains literal',()=>{
 expect(calc('SEARCH("b?d","xxBcdyy")')).toBe(3);
 expect(calc('SEARCH("a*z","xxa123z")')).toBe(3);
 expect(calc('SEARCH("a~*","xxa*")')).toBe(3);
 expect(calc('SEARCH("~~","ab~cd")')).toBe(3);
 expect(calc('SEARCH("a?","abac",2)')).toBe(3);
 expect(String(calc('FIND("b?d","xxbcdyy")'))).toBe('#ARG!');
 expect(String(calc('SEARCH("z*","abc")'))).toBe('#ARG!');
});
it('P04-071 named rectangular criteria and named target anchors preserve SUMIF/AVERAGEIF dimensions',()=>{
 expect(calc('SUMIF(Criteria,"yes",Alias)')).toBe(80);
 expect(calc('AVERAGEIF(Criteria,"yes",Amounts)')).toBeCloseTo(80/3,10);
 expect(calc('SUMIF(A1:B2,"yes",Amounts)')).toBe(80);
 expect(calc('LET(Amounts,5,SUMIF(A1,"yes",Amounts))')).toBe(5);
});
it('P04-072 missing or invalid range references in conditional aggregations do not silently produce zero',()=>{
 for(const f of ['COUNTIF(Missing!A1,"yes")','SUMIF(A1,"no",Missing!A1)','COUNTIF(XFE1,"yes")','COUNTIFS(Missing!A1,"yes")','SUMIFS(Missing!A1,A1,"no")','AVERAGEIF(A1,"no",XFE1)'])
   expect(String(calc(f)),f).toBe('#ADR!');
 expect(calc('COUNTIF(A1:B2,"yes")')).toBe(3);
 expect(calc('SUMIFS(Dane!A1:B2,A1:B2,"yes")')).toBe(80);
});
