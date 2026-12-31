import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {defaultPage,normalizePage} from '../src/io/page';
import {makeTable,tableEdit} from '../src/slides/model';
import {newWorkbook,setCell} from '../src/sheets/model';
import {exportOds} from '../src/sheets/ods';
import {readData} from '../src/writer/mailmerge';

it('P04-009 follow-up: mail merge keeps a sep-like real ODS heading',async()=>{
  const wb=newWorkbook(),sh=wb.sheets[0];
  setCell(sh,0,0,{v:'sep=,'});setCell(sh,1,0,{v:'Alice'});
  const bytes=await exportOds(wb);
  const buffer=bytes.buffer.slice(bytes.byteOffset,bytes.byteOffset+bytes.byteLength);
  const data=await readData({name:'list.ods',size:buffer.byteLength,arrayBuffer:async()=>buffer} as File);
  expect(data.fields).toEqual(['sep=,']);
  expect(data.rows).toEqual([{'sep=,':'Alice'}]);
});

it('P04-013 rejects malformed line spacing pasted as paragraph metadata',()=>{
  const ed=new Editor({extensions:createExtensions(),content:'<p data-lh="12px">A</p><p data-lh="0">B</p><p data-lh="2.5">C</p><p data-lh="min14pt">D</p>'});
  try {
    expect(ed.getJSON().content?.map(n=>n.attrs?.lineHeight)).toEqual([null,null,'2.5','min14pt']);
    expect(ed.getHTML()).not.toContain('data-lh="12px"');
  } finally {ed.destroy();}
});

it('P04-014 invalid paragraph pagination flags cannot silently disable existing defaults',()=>{
  const ed=new Editor({extensions:createExtensions(),content:'<p data-keep-next="unexpected" data-keep-lines="">A</p><p data-keep-next="1" data-keep-lines="0">B</p>'});
  try {
    const attrs=ed.getJSON().content?.map(n=>[n.attrs?.keepNext,n.attrs?.keepLines]);
    expect(attrs).toEqual([[null,null],[true,false]]);
  } finally {ed.destroy();}
});

it('P04-015 edits ragged slide tables without hiding or losing existing cells',()=>{
  const t=makeTable(2,2);
  t.cells=[['A'],['B','C','D']];
  // Insert before the third logical column, even though row 1 was shorter.
  tableEdit(t,'addCol',2);
  expect(t.cells).toEqual([['A','','',''],['B','C','','D']]);
  tableEdit(t,'delCol',2);
  expect(t.cells).toEqual([['A','',''],['B','C','D']]);
  expect(t.colW?.length).toBe(3);
  const before=JSON.stringify(t);
  tableEdit(t,'delCol',9);
  expect(JSON.stringify(t)).toBe(before);
});

it('P04-016 normalizes damaged page setup metadata rather than crashing or changing orientation',()=>{
  const d=defaultPage();
  const bad={...d,ml:'2',mr:2,mt:'',mb:3,landscape:'false',diffEven:'false',header:23,footer:null,watermark:7,cols:Infinity,num:'invalid'} as unknown as typeof d;
  const p=normalizePage(bad);
  expect(p.ml).toBe(d.ml);expect(p.mr).toBe(2);expect(p.mt).toBe(d.mt);expect(p.mb).toBe(3);
  expect(p.landscape).toBe(false);expect(p.diffEven).toBe(false);
  expect(p.header).toBe('');expect(p.footer).toBe('');expect(p.watermark).toBe('');
  expect(p.cols).toBe(1);expect(p.num).toBe('none');
  expect(normalizePage({...d,landscape:true,cols:2,header:'Header',watermark:' Draft '}).watermark).toBe('Draft');
});
