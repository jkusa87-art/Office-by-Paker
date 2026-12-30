import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {keepSelectionAsDeleted,listChanges} from '../src/writer/track';
it('the helper for retiring selection before external insertion refuses a locked document',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p>ABC</p>'});
 try{
  (ed.storage as any).trackChanges.enabled=true;
  ed.commands.setTextSelection({from:1,to:3});
  const before=ed.getJSON();
  ed.setEditable(false);
  keepSelectionAsDeleted(ed);
  expect(ed.getJSON()).toEqual(before);
  expect(listChanges(ed.state.doc)).toHaveLength(0);
  ed.setEditable(true);
  keepSelectionAsDeleted(ed);
  expect(listChanges(ed.state.doc).map(c=>[c.kind,c.text])).toEqual([['del','AB']]);
 }finally{ed.destroy();}
 expect(()=>keepSelectionAsDeleted(ed)).not.toThrow();
});
