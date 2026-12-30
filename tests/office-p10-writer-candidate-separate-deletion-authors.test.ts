import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {listChanges,resolveChanges} from '../src/writer/track';
it('does not merge a new deletion into another reviewer’s existing revision',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p><span data-del data-id="old" data-author="Ewa">a</span>b</p>'});
 try{
  Object.assign((ed.storage as any).trackChanges,{enabled:true,author:'Jan'});
  ed.commands.setTextSelection(3);
  ed.view.someProp('handleKeyDown',f=>f(ed.view,new KeyboardEvent('keydown',{key:'Backspace'})));
  const ch=listChanges(ed.state.doc);
  expect(ch.map(c=>[c.author,c.text])).toEqual([['Ewa','a'],['Jan','b']]);
  expect(ch[0].id).not.toBe(ch[1].id);
  resolveChanges(ed,['del'+ch[1].id],true);
  expect(listChanges(ed.state.doc).map(c=>c.text)).toEqual(['a']);
 }finally{ed.destroy();}
});