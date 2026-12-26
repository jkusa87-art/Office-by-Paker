import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {setPara,changeIndent} from '../src/writer/paragraph';
import {formatValue,dateToSerial} from '../src/sheets/format';

it('P02-005 unchanged paragraph formatting creates no document-changing transaction',()=>{
  const ed=new Editor({extensions:createExtensions(),content:'<p data-il="2">A</p>'});
  try {
    let count=0;
    ed.on('transaction',({transaction})=>{if(transaction.docChanged)count++;});
    ed.commands.selectAll();
    setPara(ed,()=>({indentLeft:2}));
    expect(count).toBe(0);
    setPara(ed,()=>({indentLeft:3}));
    expect(count).toBe(1);
    expect(ed.state.doc.firstChild?.attrs.indentLeft).toBe(3);
  } finally {ed.destroy();}
});

it('P02-006 indent and outdent checklist items structurally, preserving checked state',()=>{
  const ed=new Editor({extensions:createExtensions(),content:{type:'doc',content:[{type:'taskList',content:[
    {type:'taskItem',attrs:{checked:false},content:[{type:'paragraph',content:[{type:'text',text:'A'}]}]},
    {type:'taskItem',attrs:{checked:true},content:[{type:'paragraph',content:[{type:'text',text:'B'}]}]}
  ]}]}});
  try {
    let pos=0;
    ed.state.doc.descendants((node,at)=>{if(node.isText&&node.text==='B')pos=at;});
    ed.commands.setTextSelection(pos);
    changeIndent(ed,1);
    const list=ed.state.doc.firstChild!;
    expect(list.childCount).toBe(1);
    expect(list.firstChild?.lastChild?.type.name).toBe('taskList');
    expect(list.firstChild?.lastChild?.firstChild?.attrs.checked).toBe(true);
    changeIndent(ed,-1);
    expect(ed.state.doc.firstChild?.childCount).toBe(2);
    expect(ed.state.doc.firstChild?.lastChild?.attrs.checked).toBe(true);
  } finally {ed.destroy();}
});

it('P02-007 escaped date-format letters are rendered as literals',()=>{
  const v=dateToSerial(new Date(Date.UTC(2026,0,2,15,4,5)));
  expect(formatValue(v,'dd\\d mm yyyy')).toBe('02d 01 2026');
  expect(formatValue(v,'hh:mm:ss\\h')).toBe('15:04:05h');
});

it('P02-008 scientific number formats honor decimals and exponent sign and padding',()=>{
  expect(formatValue(12345,'0.00E+00')).toBe('1,23E+04');
  expect(formatValue(-0.00125,'0.00E+00')).toBe('-1,25E-03');
  expect(formatValue(0,'0.00E+00')).toBe('0,00E+00');
  expect(formatValue(999.99,'0.0E-00')).toBe('1,0E03');
});
