import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator,Err} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {buildPivot,PIVOT_LABEL} from '../src/sheets/pivot';

const value=(f:string)=>{const wb=newWorkbook();setCell(wb.sheets[0],0,0,{f});return new Evaluator(wb).value(0,0,0);};
it('P15-065 ASC narrows ASCII and Japanese katakana without altering unrelated text',()=>{
 expect(value('ASC("ＡＢＣ１２　ガパライト①ﬁą")')).toBe('ABC12 ｶﾞﾊﾟﾗｲﾄ①ﬁą');
 expect(value('ASC("already ｶﾞ")')).toBe('already ｶﾞ');
 expect(String(value('ASC(1/0)'))).toBe('#DZIEL/0!');
 expect(String(value('ASC()'))).toBe('#ARG!');
});
it('P15-066 JIS and DBCS widen targeted ASCII and katakana, including voiced pairs',()=>{
 expect(value('JIS("ABC12 ｶﾞﾊﾟﾗｲﾄ①ﬁą")')).toBe('ＡＢＣ１２　ガパライト①ﬁą');
 expect(value('DBCS("ﾗｲﾄ")')).toBe('ライト');
 expect(value('JIS("ライト")')).toBe('ライト');
 expect(String(value('JIS("a","b")'))).toBe('#ARG!');
});
it('P15-067 ARRAYTOTEXT serializes rectangular arrays as readable or escaped formula text',async()=>{
 expect(value('ARRAYTOTEXT({1,"A";TRUE,"B"})')).toBe('1, A, PRAWDA, B');
 expect(value('ARRAYTOTEXT({1,"A";TRUE,"B"},1)')).toBe('{1,"A";TRUE,"B"}');
 expect(value('ARRAYTOTEXT({"A""B",#DIV/0!},1)')).toBe('{"A""B",#DIV/0!}');
 expect(String(value('ARRAYTOTEXT({1,2},2)'))).toBe('#ARG!');
 const long=newWorkbook();setCell(long.sheets[0],0,0,{v:'a'.repeat(32767)});setCell(long.sheets[0],0,1,{v:'b'});setCell(long.sheets[0],1,0,{f:'ARRAYTOTEXT(A1:B1,1)'});
 expect(String(new Evaluator(long).value(0,1,0))).toBe('#ARG!');
 const wb=newWorkbook(),fns=['ASC("Ａガ")','JIS("Aｶﾞ")','ARRAYTOTEXT({1,"A";TRUE,"B"},1)'];
 fns.forEach((f,i)=>setCell(wb.sheets[0],i,0,{f}));
 const ev=new Evaluator(wb);
 for(const restored of [await importXlsx(await exportXlsx(wb)),await importOds(await exportOds(wb))]){
  const other=new Evaluator(restored);
  fns.forEach((_,i)=>expect(other.value(0,i,0)).toEqual(ev.value(0,i,0)));
 }
});
it('P15-068 pivot product aggregates numeric source observations with robust totals',()=>{
 const spec={rowField:0,colField:1,valField:2,fn:'product' as const};
 expect(PIVOT_LABEL.product).toBeTruthy();
 const rows=[['Group','Period','Value'],['A','X',2],['A','X',-3],['A','Y',4],['B','X',5],['B','X','8']];
 const out=buildPivot(rows,spec);
 expect(out[1]).toEqual(['A',-6,4,-24]);
 expect(out[2]).toEqual(['B',5,null,5]);
 expect(out.at(-1)).toEqual(['Razem',-30,4,-120]);
 const range=(values:unknown[])=>buildPivot([['G','P','V'],...values.map(v=>['A','X',v])],spec)[1][1];
 expect(Number(range([1e300,1e300,1e-300,1e-300]))).toBeCloseTo(1,12);
 expect(range([1e300,1e300,0])).toBe(0);
 expect(()=>range([1e300,1e300])).toThrow();
 expect(()=>range([2,new Err('#N/D!')])).toThrow();
});
