import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {listChanges,resolveChanges} from '../src/writer/track';
it('tracks complete grapheme clusters in either direction and across formatting runs',()=>{
 const examples=[['<p>A<strong>e</strong>\u0301B</p>','e\u0301'],['<p>A👩‍💻B</p>','👩‍💻'],['<p>A🇵🇱B</p>','🇵🇱']];
 for(const [html,g] of examples)for(const key of ['Backspace','Delete']){
  const ed=new Editor({extensions:createExtensions(),content:html});
  try{
   Object.assign((ed.storage as any).trackChanges,{enabled:true,author:'Jan'});
   ed.commands.setTextSelection(key==='Backspace'?2+g.length:2);
   ed.view.someProp('handleKeyDown',f=>f(ed.view,new KeyboardEvent('keydown',{key})));
   expect(listChanges(ed.state.doc).map(c=>c.text)).toEqual([g]);
   resolveChanges(ed,null,true);expect(ed.getText()).toBe('AB');
  }finally{ed.destroy();}
 }
});