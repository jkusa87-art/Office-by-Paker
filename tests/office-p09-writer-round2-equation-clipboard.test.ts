import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {Fragment,Slice} from '@tiptap/pm/model';
import {createExtensions} from '../src/writer/extensions';
import {tableClipboardText} from '../src/writer/clipboard';
it('plain text extraction and copying a Writer table preserves equation text',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p>Wzór: <span data-eq="x^2"></span></p><table><tbody><tr><td><p><span data-eq="(a+b)/c"></span></p></td><td><p>ok</p></td></tr></tbody></table>'});
 try{
  expect(ed.getText()).toContain('Wzór: x^2');
  const table=ed.state.doc.child(1);
  expect(tableClipboardText(new Slice(Fragment.from(table),0,0))).toBe('(a+b)/c\tok');
  expect(ed.getHTML()).toContain('data-eq');
 }finally{ed.destroy();}
});
