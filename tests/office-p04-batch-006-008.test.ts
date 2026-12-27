import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {writerFindAdapter} from '../src/writer/find';
import {makeTable,tableEdit} from '../src/slides/model';
import {newSheet} from '../src/sheets/model';
import {columns,rows} from '../src/sheets/axisGeometry';

it('P04-006 does not grow slide tables beyond the dimensions accepted by PPTX and ODP readers',()=>{
  const tall=makeTable(4096,1);
  expect(tableEdit(tall,'addRow')).toBe(false);
  expect(tall.cells!.length).toBe(4096);
  const wide=makeTable(1,4096);
  expect(tableEdit(wide,'addCol')).toBe(false);
  expect(wide.cells![0].length).toBe(4096);
  const t=makeTable(2,2);
  tableEdit(t,'addRow');
  expect(t.cells!.length).toBe(3);
});

it('P04-007 keeps sheet drawing anchors within the last visible row or column at the grid edge',()=>{
  const sh=newSheet('Data');
  sh.hiddenCols={16383:true,16382:true};
  sh.hidden={1048575:true};
  sh.colW={16381:150};
  const c=columns(sh), r=rows(sh);
  expect(c.locate(c.offset(16384)+100)).toEqual({index:16381,delta:150});
  expect(r.locate(r.offset(1048576))).toEqual({index:1048574,delta:24});
  expect(c.locate(c.offset(16381)+5)).toEqual({index:16381,delta:5});
});

it('P04-008 replaces across manual breaks without collapsing their structure and can undo the edit',()=>{
  const ed=new Editor({extensions:createExtensions(),content:'<p>A<br>B</p><p>C<br>D</p>'});
  const ad=writerFindAdapter(ed), o={regex:true,whole:false,matchCase:true};
  try {
    expect(ad.search('(A)(\\n)(B)',o)).toBe(1);
    expect(ad.replaceAll('X$2Y')).toBe(1);
    expect(ed.getHTML()).toContain('X<br>Y');
    ed.commands.undo();
    expect(ed.getHTML()).toContain('A<br>B');
    expect(ad.search('C\\nD',o)).toBe(1);
    ad.replaceCurrent('Z\nW');
    expect(ed.getHTML()).toContain('Z<br>W');
  } finally {ed.destroy();}
});
