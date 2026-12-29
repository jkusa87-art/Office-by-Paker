import {it,expect,vi} from 'vitest';
import {newWorkbook,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {mountImageResize} from '../src/writer/imgresize';
it('P07-083: INDEX zero selects rows/columns, including dynamic results and round trip',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 [[1,2],[3,4],[5,6]].forEach((row,r)=>row.forEach((v,c)=>setCell(sh,r,c,{v})));
 setCell(sh,0,3,{f:'INDEX(A1:B3,0,2)'});setCell(sh,0,5,{f:'INDEX(A1:B3,2,0)'});
 setCell(sh,4,0,{f:'SUM(INDEX(A1:B3,0,2))'});setCell(sh,4,1,{f:'INDEX(A1:B1,2)'});
 setCell(sh,4,2,{f:'INDEX(A1:B3,4,0)'});setCell(sh,5,0,{f:'INDEX(A1:B3,,1)'});
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);
 expect([0,1,2].map(r=>e.value(0,r,3))).toEqual([2,4,6]);
 expect([5,6].map(c=>e.value(0,0,c))).toEqual([3,4]);
 expect(e.arrayDims(0,0,3)).toEqual([3,1]);expect(e.arrayDims(0,0,5)).toEqual([1,2]);
 expect(e.value(0,4,0)).toBe(12);expect(e.value(0,4,1)).toBe(2);expect(String(e.value(0,4,2))).toBe('#ADR!');
 expect([5,6,7].map(r=>e.value(0,r,0))).toEqual([1,3,5]);
 };
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
});
it('P07-084: image resize does not shrink an oversized imported image when enlarging it',()=>{
 for(const delta of [40,-10]){
 const root=document.body.appendChild(document.createElement('div'));
 const ed=new Editor({element:root,extensions:createExtensions(),content:{type:'doc',content:[{type:'paragraph',content:[
 {type:'image',attrs:{src:'data:image/png;base64,AA==',width:100,height:70}},
 {type:'image',attrs:{src:'data:image/png;base64,AQ==',width:150,height:90}}
 ]}]}});
 try{
 const rect={x:0,y:0,left:0,top:0,right:100,bottom:70,width:100,height:70,toJSON:()=>({})} as DOMRect;
 root.querySelectorAll('img').forEach(im=>vi.spyOn(im,'getBoundingClientRect').mockReturnValue(rect));
 mountImageResize(ed,()=>40);ed.commands.setNodeSelection(1);
 const box=Array.from(document.querySelectorAll<HTMLElement>('.imgbox')).at(-1)!;
 expect(box.hidden).toBe(false);
 const handle=box.querySelector<HTMLElement>('.imgh[data-d="se"]')!;
 const fire=(target:EventTarget,type:string,x=100)=>target.dispatchEvent(Object.assign(new MouseEvent(type,{bubbles:true,cancelable:true,button:0,clientX:x}),{pointerId:1}));
 const widths=()=>{const out:unknown[]=[];ed.state.doc.firstChild!.forEach(n=>out.push(n.attrs.width));return out;};
 expect(fire(handle,'pointerdown')).toBe(false);
 fire(document,'pointermove',100+delta);
 expect(box.querySelector('.imgtip')!.textContent).toBe(delta>0?'250%':'225%');
 fire(document,'pointerup',100+delta);
 expect(widths()).toEqual([delta>0?100:90,150]);
 if(delta<0){ed.commands.undo();expect(widths()).toEqual([100,150]);}
 }finally{ed.destroy();root.remove();vi.restoreAllMocks();}
 }
});
it('P07-085: approximate MATCH compares text without case sensitivity in both sorted directions',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 ['alpha','Beta','gamma'].forEach((v,r)=>setCell(sh,r,0,{v}));
 ['gamma','Beta','alpha'].forEach((v,r)=>setCell(sh,r,1,{v}));
 setCell(sh,0,3,{f:'MATCH("BETA",A1:A3,1)'});setCell(sh,1,3,{f:'MATCH("BETA",B1:B3,-1)'});
 setCell(sh,2,3,{f:'MATCH("DELTA",A1:A3,1)'});setCell(sh,3,3,{f:'MATCH("DELTA",B1:B3,-1)'});
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);expect([0,1,2,3].map(r=>e.value(0,r,3))).toEqual([2,2,2,1]);};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
});
