import { it, expect } from 'vitest';
import { Editor } from '@tiptap/core';
import { AllSelection, TextSelection } from '@tiptap/pm/state';
import { createExtensions } from '../src/writer/extensions';
import { changeCase } from '../src/writer/everyday';

it('P06-004 preserves valid select-all across case conversion and length changes',()=>{
  const ed=new Editor({extensions:createExtensions(),content:'<p>ßeta</p><p>kot</p>'});
  try {
    ed.commands.selectAll();
    expect(ed.state.selection).toBeInstanceOf(AllSelection);
    expect(changeCase(ed,'upper')).toBe(true);
    expect(ed.state.doc.textContent).toBe('SSETAKOT');
    expect(ed.state.selection).toBeInstanceOf(AllSelection);
    expect(ed.state.selection.from).toBe(0);
    expect(ed.state.selection.to).toBe(ed.state.doc.content.size);
  } finally { ed.destroy(); }
});
it('P06-005 preserves backward selection after length-expanding text transformation',()=>{
  const ed=new Editor({extensions:createExtensions(),content:'<p>aßz</p>'});
  try {
    ed.view.dispatch(ed.state.tr.setSelection(TextSelection.create(ed.state.doc,3,2)));
    expect(changeCase(ed,'upper')).toBe(true);
    expect(ed.state.doc.textContent).toBe('aSSz');
    expect(ed.state.selection.anchor).toBe(4);
    expect(ed.state.selection.head).toBe(2);
    expect(ed.state.doc.textBetween(ed.state.selection.from,ed.state.selection.to)).toBe('SS');
  } finally { ed.destroy(); }
});
