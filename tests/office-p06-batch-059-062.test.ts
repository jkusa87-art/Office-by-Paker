import {it,expect,vi} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {moveBlock,changeCase,stepFontSize,mountFormatPainter} from '../src/writer/everyday';
const mk=(content:string)=>new Editor({extensions:createExtensions(),content});
it('P06-059 moving paragraphs cannot reorder a read-only document',()=>{
 const ed=mk('<p>First</p><p>Second</p>');
 try{
  ed.commands.setTextSelection(9);ed.setEditable(false);
  const before=JSON.stringify(ed.getJSON());
  expect(moveBlock(ed,-1)).toBe(false);expect(JSON.stringify(ed.getJSON())).toBe(before);
  ed.setEditable(true);expect(moveBlock(ed,-1)).toBe(true);
  expect(ed.getText({blockSeparator:'|'})).toBe('Second|First');
  ed.commands.undo();expect(JSON.stringify(ed.getJSON())).toBe(before);
 }finally{ed.destroy();}
});
it('P06-060 case conversion respects read-only and remains undoable after unlocking',()=>{
 const ed=mk('<p>żółw <strong>mały</strong></p>');
 try{
  ed.commands.selectAll();ed.setEditable(false);const before=JSON.stringify(ed.getJSON());
  expect(changeCase(ed,'upper')).toBe(false);expect(JSON.stringify(ed.getJSON())).toBe(before);
  ed.setEditable(true);expect(changeCase(ed,'upper')).toBe(true);expect(ed.getText()).toBe('ŻÓŁW MAŁY');
  ed.commands.undo();expect(JSON.stringify(ed.getJSON())).toBe(before);
 }finally{ed.destroy();}
});
it('P06-061 font size step refuses read-only documents and invalid starting sizes',()=>{
 const ed=mk('<p>Tekst</p>');
 try{
  ed.commands.setTextSelection({from:1,to:6});ed.setEditable(false);const before=JSON.stringify(ed.getJSON());
  stepFontSize(ed,1,12);expect(JSON.stringify(ed.getJSON())).toBe(before);
  ed.setEditable(true);stepFontSize(ed,1,NaN);expect(JSON.stringify(ed.getJSON())).toBe(before);
  stepFontSize(ed,1,12);expect(ed.getAttributes('textStyle').fontSize).toBe('14pt');
  ed.commands.undo();expect(JSON.stringify(ed.getJSON())).toBe(before);
 }finally{ed.destroy();}
});
it('P06-062 armed format painter cannot apply after read-only transition',async()=>{
 const ed=mk('<p><strong>A</strong> B</p>'),btn=document.createElement('button');
 const focus=vi.spyOn(ed.view,'focus').mockImplementation(()=>{});
 try{
  ed.commands.setTextSelection(1);
  const painter=mountFormatPainter(ed,btn,()=>{});
  painter.toggle();expect(painter.active()).toBe(true);
  ed.setEditable(false);ed.commands.setTextSelection({from:3,to:4});const before=JSON.stringify(ed.getJSON());
  ed.view.dom.dispatchEvent(new MouseEvent('mouseup',{bubbles:true}));
  await vi.waitFor(()=>expect(painter.active()).toBe(false));
  expect(JSON.stringify(ed.getJSON())).toBe(before);
  painter.toggle();expect(painter.active()).toBe(false);
  ed.setEditable(true);ed.commands.setTextSelection(1);painter.toggle();
  ed.commands.setTextSelection({from:3,to:4});
  ed.view.dom.dispatchEvent(new MouseEvent('mouseup',{bubbles:true}));
  await vi.waitFor(()=>expect(painter.active()).toBe(false));
  expect(ed.state.doc.firstChild?.lastChild?.marks.some(m=>m.type.name==='bold')).toBe(true);
  ed.commands.undo();expect(JSON.stringify(ed.getJSON())).toBe(before);
 }finally{focus.mockRestore();ed.destroy();}
});
