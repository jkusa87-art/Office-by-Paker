import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {listChanges,resolveChanges} from '../src/writer/track';
it('undo/redo restores revision history without treating a restored deletion as a new insertion',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p>A<span data-del data-id="del1" data-author="Ewa">B</span>C</p>'});
 try{
  (ed.storage as any).trackChanges.enabled=true;
  const before=ed.getJSON();
  resolveChanges(ed,null,true);
  expect(ed.getText()).toBe('AC');
  expect(ed.commands.undo()).toBe(true);
  expect(ed.getJSON()).toEqual(before);
  expect(listChanges(ed.state.doc).map(c=>[c.kind,c.author,c.text])).toEqual([['del','Ewa','B']]);
  expect(ed.commands.redo()).toBe(true);
  expect(ed.getText()).toBe('AC');
  expect(listChanges(ed.state.doc)).toHaveLength(0);
 }finally{ed.destroy();}
});
