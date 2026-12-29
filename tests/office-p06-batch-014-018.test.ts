import {it,expect} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator,ARRAY_FN} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {writerFindAdapter} from '../src/writer/find';
import {currentPara} from '../src/writer/paragraph';
import {slideLayoutUnits,distributeSlideElements,type El} from '../src/slides/model';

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
it('P06-014 WRAPROWS reshapes a vector, pads only missing elements and rejects a matrix',async()=>{
 await verify('WRAPROWS(A1:C1,2)',[[1,2],[3,'#N/D!']]);
 await verify('WRAPROWS(A1:A3,2,0)',[[1,4],[7,0]]);
 await verify('WRAPROWS(A1:B2,2)',[['#ARG!']]);
});
it('P06-015 WRAPCOLS reshapes a vector by columns with padding and dimension validation',async()=>{
 await verify('WRAPCOLS(A1:C1,2,"x")',[[1,3],[2,'x']]);
 await verify('WRAPCOLS(A1:A3,9)',[[1],[4],[7]]);
 await verify('WRAPCOLS(A1:C1,0)',[['#LICZBA!']]);
});
it('P06-016 EXPAND pads an array without overwriting existing values and checks dimension limits',async()=>{
 await verify('EXPAND(A1:B2,3,3,0)',[[1,2,0],[4,5,0],[0,0,0]]);
 await verify('EXPAND(A1:B2,,3)',[[1,2,'#N/D!'],[4,5,'#N/D!']]);
 await verify('EXPAND(A1:B2,1,2)',[['#ARG!']]);
 await verify('EXPAND(A1:B2,10000000,3)',[['#LICZBA!']]);
});
it('P06-017 distribute selected groups without changing their internal offsets',()=>{
 const a:El={id:'a',type:'rect',x:0,y:0,w:10,h:10,grp:'g'};
 const b:El={id:'b',type:'rect',x:20,y:10,w:10,h:10,grp:'g'};
 const c:El={id:'c',type:'rect',x:40,y:20,w:10,h:10};
 const d:El={id:'d',type:'rect',x:100,y:40,w:10,h:10};
 const units=slideLayoutUnits([a,b,c,d]);
 expect(units.length).toBe(3);
 distributeSlideElements(units,'h');
 expect([a.x,b.x,c.x,d.x]).toEqual([0,20,60,100]);
 distributeSlideElements(units,'v');
 expect([a.y,b.y,c.y,d.y]).toEqual([0,10,25,40]);
});
it('P06-018 whole-document selection reports the first actual paragraph formatting',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p data-il="2.5" data-sb="12">First</p><p>Second</p>'});
 try{
  ed.commands.selectAll();
  expect(currentPara(ed)).toMatchObject({indentLeft:2.5,spaceBefore:12});
 }finally{ed.destroy();}
});
it('P06-012 follow-up: text context does not insert internal markers for inline images',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p>A<img src="data:image/png;base64,AA==" />12B</p>'});
 try{
  const ad=writerFindAdapter(ed);
  expect(ad.search('12',{regex:true,whole:false,matchCase:true})).toBe(1);
  expect(ad.replaceAll("[$\x60/$']")).toBe(1);
  expect(ed.state.doc.textContent).toBe('A[A/B]B');
  expect(ed.getHTML()).toContain('<img');
  expect(ed.state.doc.textContent).not.toContain('\u0001');
 }finally{ed.destroy();}
});
