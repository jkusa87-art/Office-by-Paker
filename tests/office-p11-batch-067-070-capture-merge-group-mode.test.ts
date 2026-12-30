// @vitest-environment jsdom
import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {writerFindAdapter} from '../src/writer/find';
import {newWorkbook,setCell,getCell} from '../src/sheets/model';
import {mergeSheets} from '../src/sheets/merge';
import {Evaluator} from '../src/sheets/formula';
import {exportXlsx,importXlsx} from '../src/sheets/xlsx';
import {exportOds,importOds} from '../src/sheets/ods';
import {groupSlideElements,type El,type Slide} from '../src/slides/model';

it('P11-067: rejected greedy matches across an inline image do not hide later editable matches',()=>{
  const ed=new Editor({extensions:createExtensions(),content:'<p>A<img src="data:image/png;base64,AA==" />AB</p>'});
  try {
    expect(ed.getHTML()).toContain('<img');
    const ad=writerFindAdapter(ed);
    expect(ad.search('A.*B',{matchCase:true,whole:false,regex:true})).toBe(1);
    expect(ad.replaceAll('X')).toBe(1);
    expect(ed.getText()).toContain('X');
    expect(ed.state.doc.textContent).toBe('AX');
    expect(ed.getHTML()).toContain('<img');
  } finally {ed.destroy();}
});
it('P11-068: merge rejects ambiguous or invalid source addresses rather than silently losing or duplicating data',()=>{
  for(const key of ['01,0','1,0,9','-1,0','1,-1','1,Infinity']){
    const source=newWorkbook().sheets[0];setCell(source,0,0,{v:'Header'});
    source.cells[key]={v:'do not lose'};
    expect(()=>mergeSheets([{name:'file',sheet:source}])).toThrow();
    expect(source.cells[key].v).toBe('do not lose');
  }
  const source=newWorkbook().sheets[0];setCell(source,0,0,{v:'Header'});setCell(source,1,0,{v:'value'});
  expect(getCell(mergeSheets([{name:'file',sheet:source}]),1,1)?.v).toBe('value');
});
it('P11-069: combining a partial selection of an existing group with another shape preserves the entire group and stacking order',()=>{
  const el=(id:string,grp?:string):El=>({id,type:'rect',x:0,y:0,w:10,h:10,grp});
  const a=el('a','old'),b=el('b','old'),c=el('c'),d=el('d');
  const sl:Slide={els:[a,b,c,d]};
  expect(groupSlideElements(sl,[a])).toBeUndefined();
  expect(a.grp).toBe('old');expect(b.grp).toBe('old');
  const group=groupSlideElements(sl,[a,d]);
  expect(group).toBeTruthy();expect(a.grp).toBe(group);expect(b.grp).toBe(group);expect(d.grp).toBe(group);
  expect(sl.els.map(e=>e.id)).toEqual(['c','a','b','d']);
  expect(c.grp).toBeUndefined();
});
it('P11-070: MODE coerces direct numeric text and booleans but ignores referenced text and propagates invalid direct values',async()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,0,0,{v:'7'});setCell(sh,1,0,{v:3});setCell(sh,2,0,{v:3});
  const fs=['MODE("7",7,8)','MODE(TRUE,1,2)','MODE(A1:A3,7)','MODE("bad",2,2)'];
  fs.forEach((f,i)=>setCell(sh,i,1,{f}));
  const check=(copy:typeof wb)=>{
    const ev=new Evaluator(copy);expect(ev.value(0,0,1)).toBe(7);expect(ev.value(0,1,1)).toBe(1);
    expect(ev.value(0,2,1)).toBe(3);expect(String(ev.value(0,3,1))).toBe('#ARG!');
  };
  check(wb);check(await importXlsx(await exportXlsx(wb)));check(await importOds(await exportOds(wb)));
});
