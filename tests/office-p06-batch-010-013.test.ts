import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator,ARRAY_FN} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {writerFindAdapter} from '../src/writer/find';
import {alignSlideElements, type El} from '../src/slides/model';

async function verify(f:string,want:(number|string)[][]){
 const wb=newWorkbook(),sh=wb.sheets[0];
 [[1,2,3],[4,5,6],[7,8,9]].forEach((row,r)=>row.forEach((v,c)=>setCell(sh,r,c,{v})));
 setCell(sh,5,0,{f});
 expect(ARRAY_FN.test(f)).toBe(true);
 const check=(copy:typeof wb)=>{
  const e=new Evaluator(copy);
  expect(copy.sheets[0].cells['5,0']?.f).toBe(f);
  expect(want.map((row,r)=>row.map((_,c)=>{
    const v=e.value(0,5+r,c);
    return typeof v==='number'?v:String(v);
  }))).toEqual(want);
 };
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
}
it('P06-010 TAKE selects contiguous rows and columns from either end, including an omitted axis',async()=>{
 await verify('TAKE(A1:C3,-2,2)',[[4,5],[7,8]]);
 await verify('TAKE(A1:C3,,2)',[[1,2],[4,5],[7,8]]);
 await verify('TAKE(A1:C3,0)',[['#ARG!']]);
});
it('P06-011 DROP excludes contiguous rows and columns from either end, including an omitted axis',async()=>{
 await verify('DROP(A1:C3,1,-1)',[[4,5],[7,8]]);
 await verify('DROP(A1:C3,,-2)',[[1],[4],[7]]);
 await verify('DROP(A1:C3,3)',[['#ARG!']]);
});
it('P06-012 regex replacement supports the preceding and following text of the matched block',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p>A12B</p><p>C34D</p>'});
 try{
  const ad=writerFindAdapter(ed);
  expect(ad.search('\\d+',{regex:true,whole:false,matchCase:true})).toBe(2);
  expect(ad.replaceAll("[$\x60/$']")).toBe(2);
  expect(ed.state.doc.textContent).toBe('A[A/B]BC[C/D]D');
 }finally{ed.destroy();}
});
it('P06-013 alignment treats grouped slide elements as a single unit',()=>{
 const a:El={id:'a',type:'rect',x:10,y:15,w:20,h:30,grp:'g'};
 const b:El={id:'b',type:'rect',x:50,y:55,w:20,h:30,grp:'g'};
 alignSlideElements([a,b],'r',200,100);
 expect([a.x,b.x,a.y,b.y]).toEqual([140,180,15,55]);
 const c:El={id:'c',type:'rect',x:0,y:0,w:10,h:10};
 alignSlideElements([a,b,c],'l',200,100);
 expect([a.x,b.x,c.x]).toEqual([0,40,0]);
});
