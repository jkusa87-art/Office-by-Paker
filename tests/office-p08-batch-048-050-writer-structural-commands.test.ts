import { expect, it } from 'vitest';
import { Editor } from '@tiptap/core';
import { createExtensions } from '../src/writer/extensions';
import { insertPageBreak, setColumns } from '../src/writer/nodes';

const mk=(content:string)=>new Editor({extensions:createExtensions(),content});

it('refuses structural edits in a read-only document, including direct page-break and column commands',()=>{
  const ed=mk('<p>Keep this</p>');
  try {
    ed.commands.setTextSelection(5);
    ed.setEditable(false);
    const before=ed.getJSON();
    expect(insertPageBreak(ed)).toBe(false);
    setColumns(ed,2);
    expect(ed.getJSON()).toEqual(before);
    ed.setEditable(true);
    setColumns(ed,NaN);
    setColumns(ed,2,Infinity);
    expect(ed.getJSON()).toEqual(before);
  } finally {ed.destroy();}
});

it('wraps all selected document blocks into a column section using Ctrl+A and excludes a terminal unselected paragraph',()=>{
  const ed=mk('<p>First</p><p>Second</p><p>Third</p>');
  try {
    ed.commands.selectAll();
    setColumns(ed,2,1.25);
    expect(ed.state.doc.childCount).toBe(1);
    expect(ed.state.doc.firstChild?.type.name).toBe('columns');
    expect(ed.state.doc.firstChild?.childCount).toBe(3);
    ed.commands.setContent('<p>First</p><p>Second</p><p>Third</p>');
    ed.commands.setTextSelection({from:1,to:8});
    setColumns(ed,2,1.25);
    expect(ed.state.doc.child(0).type.name).toBe('columns');
    expect(ed.state.doc.child(0).childCount).toBe(1);
    expect(ed.state.doc.child(1).textContent).toBe('Second');
  } finally {ed.destroy();}
});

it('inserts a page break after a list or quote without splitting the inner paragraph',()=>{
  for(const [html,type] of [
    ['<ul><li><p>ABCD</p></li></ul>','bulletList'],
    ['<blockquote><p>ABCD</p></blockquote>','blockquote'],
  ] as const){
    const ed=mk(html);
    try {
      let pos=0;
      ed.state.doc.descendants((node,p)=>{if(node.type.name==='paragraph')pos=p+3;});
      ed.commands.setTextSelection(pos);
      const original=ed.state.doc.firstChild!.toJSON();
      expect(insertPageBreak(ed)).toBe(true);
      expect(ed.state.doc.childCount).toBe(3);
      expect(ed.state.doc.child(0).type.name).toBe(type);
      expect(ed.state.doc.child(0).toJSON()).toEqual(original);
      expect(ed.state.doc.child(1).type.name).toBe('pageBreak');
      expect(ed.state.selection.$from.parent.type.name).toBe('paragraph');
    } finally {ed.destroy();}
  }
});

