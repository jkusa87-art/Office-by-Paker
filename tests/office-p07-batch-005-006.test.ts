import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {CellSelection} from '@tiptap/pm/tables';
import {createExtensions} from '../src/writer/extensions';
import {setPara} from '../src/writer/paragraph';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
import {newDeck,blankSlide,makeTable,tableHeaderText} from '../src/slides/model';
import {tableDom} from '../src/slides/slideapp';
import {exportPptx,importPptx} from '../src/slides/pptx';
import {exportOdp,importOdp} from '../src/slides/odp';
import JSZip from 'jszip';

it('P07-005 paragraph format targets every cell of a rectangular selection, not adjacent cells',async()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<table><tr><td>A</td><td>B</td><td>C</td></tr><tr><td>D</td><td>E</td><td>F</td></tr><tr><td>G</td><td>H</td><td>I</td></tr></table>'});
 const positions:Record<string,number>={};
 ed.state.doc.descendants((node,pos)=>{if(node.type.name==='tableCell')positions[node.textContent]=pos;});
 const check=(e:Editor,want:string[])=>{
  const got:string[]=[];
  e.state.doc.descendants(node=>{if(node.isTextblock&&node.attrs.spaceAfter===17)got.push(node.textContent);});
  expect(got).toEqual(want);
 };
 try{
  ed.view.dispatch(ed.state.tr.setSelection(CellSelection.create(ed.state.doc,positions.A,positions.E)));
  expect(ed.state.selection.ranges).toHaveLength(4);
  setPara(ed,()=>({spaceAfter:17}));
  check(ed,['A','B','D','E']);
  expect(ed.commands.undo()).toBe(true);check(ed,[]);
  expect(ed.commands.redo()).toBe(true);check(ed,['A','B','D','E']);
  for(const [save,open] of [[exportDocx,importDocx],[exportOdt,importOdt]] as const){
   const back=new Editor({extensions:createExtensions(),content:(await open(await save(ed.getJSON(),'Test'))).html});
   try{check(back,['A','B','D','E']);}finally{back.destroy();}
  }
 }finally{ed.destroy();}
});
it('P07-006 light table headers use contrasting black text in editor and both file formats',async()=>{
 const deck=newDeck();deck.slides=[blankSlide()];
 const t=makeTable(2,2);t.fill='#eeeeee';t.cells=[['A','B'],['C','D']];
 deck.slides[0].els=[t];
 expect(tableHeaderText('#eeeeee')).toBe('#000000');
 expect(tableHeaderText('#17365d')).toBe('#ffffff');
 expect(tableDom(t,true).querySelector('td')?.style.color).toBe('rgb(0, 0, 0)');
 for(const [save,open,file] of [[exportPptx,importPptx,'ppt/slides/slide1.xml'],[exportOdp,importOdp,'content.xml']] as const){
  const bytes=await save(deck),zip=await JSZip.loadAsync(bytes);
  const xml=await zip.file(file)!.async('string');
  if(file.endsWith('slide1.xml'))expect(xml).toContain('<a:srgbClr val="000000"/>');
  else expect(xml).toContain('fo:color="#000000"');
  const copy=await open(bytes),table=copy.slides[0].els[0];
  expect(table.hdr).toBe(true);
  expect(table.cells).toEqual(t.cells);
  expect(tableHeaderText(table.fill)).toBe('#000000');
 }
});
