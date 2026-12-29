import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {TextSelection} from '@tiptap/pm/state';
import {createExtensions} from '../src/writer/extensions';
import {moveBlock} from '../src/writer/everyday';
for(const reverse of [false,true])it('P08-011 does not move the untouched next paragraph when selection ends at its start (reverse='+reverse+')',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p>Alpha</p><p>Beta</p><p>Gamma</p>'});
 try{
  const next=ed.state.doc.child(0).nodeSize+1;
  ed.view.dispatch(ed.state.tr.setSelection(TextSelection.create(ed.state.doc,reverse?next:1,reverse?1:next)));
  expect(moveBlock(ed,1)).toBe(true);
  expect(ed.getText({blockSeparator:'|'})).toBe('Beta|Alpha|Gamma');
  const sel=ed.state.selection;expect(ed.state.doc.textBetween(sel.from,sel.to)).toBe('Alpha');
  expect(sel.anchor>sel.head).toBe(reverse);
  expect(ed.commands.undo()).toBe(true);expect(ed.getText({blockSeparator:'|'})).toBe('Alpha|Beta|Gamma');
 }finally{ed.destroy();}
});
it('selection entering the next paragraph still moves both selected blocks',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p>Alpha</p><p>Beta</p><p>Gamma</p>'});
 try{
  const next=ed.state.doc.child(0).nodeSize+1;
  ed.commands.setTextSelection({from:1,to:next+1});expect(moveBlock(ed,1)).toBe(true);
  expect(ed.getText({blockSeparator:'|'})).toBe('Gamma|Alpha|Beta');
 }finally{ed.destroy();}
});
