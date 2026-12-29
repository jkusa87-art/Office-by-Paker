import {it,expect,vi} from 'vitest';
import {newWorkbook,newSheet,setCell} from '../src/sheets/model';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {columns,rows} from '../src/sheets/axisGeometry';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {stepFontSize} from '../src/writer/everyday';
import {mountSlides} from '../src/slides/slideapp';

it('P07-063: finite averages and medians survive intermediate overflow and XLSX/ODS',async()=>{
 const wb=newWorkbook(),sh=wb.sheets[0];
 setCell(sh,0,0,{v:1e308});setCell(sh,1,0,{v:1e308});
 setCell(sh,2,0,{v:-1e308});
 setCell(sh,0,1,{f:'AVERAGE(A1:A3)'});setCell(sh,1,1,{f:'MEDIAN(A1:A2)'});
 const check=(copy:typeof wb)=>{const e=new Evaluator(copy);expect((e.value(0,0,1) as number)/1e308).toBeCloseTo(1/3,12);expect(e.value(0,1,1)).toBe(1e308);};
 check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
});
it('P07-064: font step never reverses direction at imported extreme font sizes',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p>Text</p>'});
 try{
 ed.commands.selectAll();ed.commands.setFontSize('450pt');
 const before=JSON.stringify(ed.getJSON());stepFontSize(ed,1,450);
 expect(JSON.stringify(ed.getJSON())).toBe(before);
 stepFontSize(ed,-1,450);expect(ed.getAttributes('textStyle').fontSize).toBe('449pt');
 ed.commands.setFontSize('0.5pt');const tiny=JSON.stringify(ed.getJSON());
 stepFontSize(ed,-1,0.5);expect(JSON.stringify(ed.getJSON())).toBe(tiny);
 }finally{ed.destroy();}
});
it('P07-065: detached section controls cannot remove sections from master mode or change selection',async()=>{
 vi.stubGlobal('matchMedia',()=>({matches:false,addEventListener(){},removeEventListener(){}}));
 const root=document.body.appendChild(document.createElement('main'));
 try{
 await mountSlides(root,null);const state=(window as any).__slides;
 state.deck.slides[0].section={id:'sec-test',name:'Test'};
 root.querySelector<HTMLButtonElement>('#master')!.click();
 root.querySelector<HTMLButtonElement>('#master-close')!.click();
 const del=root.querySelector<HTMLButtonElement>('.sec-head [data-a="del"]')!;
 root.querySelector<HTMLButtonElement>('#master')!.click();
 const before=JSON.stringify(state.deck);
 del.dispatchEvent(new MouseEvent('click',{bubbles:true}));
 expect(JSON.stringify(state.deck)).toBe(before);
 root.querySelector<HTMLButtonElement>('#master-close')!.click();
 root.querySelector<HTMLButtonElement>('.sec-head [data-a="del"]')!.click();
 expect(state.deck.slides[0].section).toBeUndefined();
 }finally{window.dispatchEvent(new Event('paker:leave'));root.remove();localStorage.clear();vi.unstubAllGlobals();}
});
it('P07-066: sparse chart anchor geometry ignores noncanonical aliases and agrees across fast/slow paths',()=>{
 const sh=newSheet('Data');sh.colW={256:140,'0256':140} as any;
 sh.hidden={255:true,'0255':true} as any;sh.rowH={256:80,'0256':80} as any;
 const x=columns(sh),y=rows(sh);
 expect(x.offset(256)).toBe(256*96);expect(x.offset(257)).toBe(256*96+140);
 expect(x.locate(x.offset(256)+10)).toEqual({index:256,delta:10});
 expect(y.offset(256)).toBe(255*24);expect(y.offset(257)).toBe(255*24+80);
 expect(y.locate(y.offset(256)+5)).toEqual({index:256,delta:5});
});
