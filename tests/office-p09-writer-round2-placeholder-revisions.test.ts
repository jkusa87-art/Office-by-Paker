import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {findFields,nextField} from '../src/writer/formfields';
it('removed or partly removed placeholders are not offered as live fields',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p><span data-del data-id="d">[wpisz: usunięte]</span> [wpisz: <span data-del data-id="e">stare</span>nowe] [wpisz: aktualne]</p>'});
 try{
  expect(findFields(ed.state.doc).map(h=>ed.state.doc.textBetween(h.from,h.to))).toEqual(['[wpisz: aktualne]']);
  ed.commands.setTextSelection(1);
  expect(nextField(ed)).toBe(1);
  expect(ed.state.doc.textBetween(ed.state.selection.from,ed.state.selection.to)).toBe('[wpisz: aktualne]');
  expect(ed.getHTML()).toContain('data-del');
 }finally{ed.destroy();}
});
