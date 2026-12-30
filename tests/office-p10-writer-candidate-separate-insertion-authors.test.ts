import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {listChanges} from '../src/writer/track';
it('starts a new insertion revision when the reviewer changes at the same caret',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p><strong><span data-ins data-id="old" data-author="Ewa">a</span></strong></p>'});
 try{
  Object.assign((ed.storage as any).trackChanges,{enabled:true,author:'Jan'});
  ed.commands.setTextSelection(2);
  const handled=ed.view.someProp('handleTextInput',f=>(f as any)(ed.view,2,2,'b',()=>ed.state.tr.insertText('b',2,2)));
  expect(handled).toBe(true);
  const ch=listChanges(ed.state.doc);
  expect(ch.map(c=>[c.author,c.text])).toEqual([['Ewa','a'],['Jan','b']]);
  expect(ch[0].id).not.toBe(ch[1].id);
  expect(ed.state.doc.firstChild?.lastChild?.marks.some(m=>m.type.name==='bold')).toBe(true);
 }finally{ed.destroy();}
});