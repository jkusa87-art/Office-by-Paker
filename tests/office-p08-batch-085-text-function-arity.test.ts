import {expect,it} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
it('rejects invalid text-function argument counts rather than silently ignoring them',()=>{
  const cases:[string,number|string][]=[
    ['LEN("abc",1)','#ARG!'],['UPPER("abc",1)','#ARG!'],['LOWER("ABC",1)','#ARG!'],['TRIM(" a ",1)','#ARG!'],
    ['LEFT("abc",1,2)','#ARG!'],['RIGHT("abc",1,2)','#ARG!'],['MID("abc",1,2,3)','#ARG!'],
    ['FIND("b","abc",1,3)','#ARG!'],['SEARCH("b","abc",1,3)','#ARG!'],
    ['REPLACE("abc",1,1,"d",3)','#ARG!'],['SUBSTITUTE("abc","a","b",1,3)','#ARG!'],
    ['CLEAN()','#ARG!'],['CLEAN("a",2)','#ARG!'],['REPT("a")','#ARG!'],['REPT("a",2,3)','#ARG!'],
    ['PROPER("abc",2)','#ARG!'],['EXACT("a","a",2)','#ARG!'],
    ['CHAR(65,2)','#ARG!'],['CODE("A",2)','#ARG!'],['UNICHAR(65,2)','#ARG!'],['UNICODE("A",2)','#ARG!'],
    ['LEN("abc")',3],['LEFT("abc")','a'],['MID("abc",2,2)','bc'],['SEARCH("b","ABC")',2],['REPT("x",3)','xxx'],['CHAR(65)','A'],
  ];
  const wb=newWorkbook();cases.forEach(([f],r)=>setCell(wb.sheets[0],r,0,{f}));
  const ev=new Evaluator(wb);
  cases.forEach(([f,want],r)=>{const v=ev.value(0,r,0);expect(typeof v==='number'?v:String(v),f).toBe(want);});
});
