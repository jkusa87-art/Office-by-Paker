import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {changeIndent} from '../src/writer/paragraph';
import {titleBlocks,insertTitlePage} from '../src/writer/titlepage';
import {readAreas} from '../src/sheets/printAreas';
import {newWorkbook,setCell} from '../src/sheets/model';
import {planCellWrites,planSparseWrites} from '../src/sheets/fill';

it('P04-001 reports a failed indentation at the first list item and a successful indentation of the next item',()=>{
  const ed=new Editor({extensions:createExtensions(),content:'<ul><li><p>First</p></li><li><p>Second</p></li></ul>'});
  try {
    ed.commands.setTextSelection(3);
    const before=ed.getJSON();
    expect(changeIndent(ed,1)).toBe(false);
    expect(ed.getJSON()).toEqual(before);
    let pos=0;
    ed.state.doc.descendants((node,at)=>{if(node.isText&&node.text==='Second')pos=at;});
    ed.commands.setTextSelection(pos);
    expect(changeIndent(ed,1)).toBe(true);
    expect(ed.getJSON()).not.toEqual(before);
  } finally {ed.destroy();}
});

it('P04-002 does not insert a blank cover page or a lone page break',()=>{
  const ed=new Editor({extensions:createExtensions(),content:'<p>Existing text</p>'});
  const empty={title:'  ',subtitle:'',author:'',org:'',date:''};
  try {
    const before=ed.getJSON();
    expect(titleBlocks('center',empty)).toEqual([]);
    expect(titleBlocks('thesis',empty)).toEqual([]);
    expect(insertTitlePage(ed,'center',empty)).toBe(false);
    expect(ed.getJSON()).toEqual(before);
    expect(titleBlocks('center',{...empty,title:'Report'})).toHaveLength(2);
  } finally {ed.destroy();}
});

it('P04-003 rejects invalid numeric paragraph metadata without losing legitimate decimal and hanging indentation',()=>{
  const ed=new Editor({extensions:createExtensions(),content:'<p data-sb="0x20" data-sa=" " data-il="2.5" data-fi="-0.75">Text</p>'});
  try {
    const attrs=ed.state.doc.firstChild!.attrs;
    expect(attrs.spaceBefore).toBeNull();
    expect(attrs.spaceAfter).toBeNull();
    expect(attrs.indentLeft).toBe(2.5);
    expect(attrs.indentFirst).toBe(-0.75);
  } finally {ed.destroy();}
});

it('P04-004 refuses missing sheet names in print areas but preserves local ODF references',()=>{
  const area=[{r1:0,c1:0,r2:1,c2:1}];
  for(const bad of ['!A1:B2','$!A1:B2',"''!A1:B2","''.$A$1", 'A1:!B2'])
    expect(readAreas(bad,'Sheet1')).toEqual([]);
  expect(readAreas('.$A$1:.$B$2','Sheet1')).toEqual(area);
  expect(readAreas("'Sheet1'!$A$1:$B$2",'Sheet1')).toEqual(area);
});

it('P04-005 rejects conflicting duplicate cell targets atomically in range and sparse plans',()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,0,0,{v:'Original'});
  const writes=[{r:0,c:0,cell:{v:1}},{r:0,c:0,cell:{v:2}}];
  const box={r1:0,c1:0,r2:0,c2:1};
  expect(planCellWrites(wb,0,box,writes).ok).toBe(false);
  expect(planSparseWrites(wb,0,writes).ok).toBe(false);
  expect(sh.cells['0,0'].v).toBe('Original');
  expect(planCellWrites(wb,0,box,[writes[0],{r:0,c:1,cell:{v:3}}]).ok).toBe(true);
});
