import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {listChanges,resolveChanges} from '../src/writer/track';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
it('tracked backspace at a manual line break creates a reversible revision and preserves DOCX/ODT round trips',async()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p>A<br>B</p>'});
 try{
  (ed.storage as any).trackChanges.enabled=true;
  ed.commands.setTextSelection(3);
  const event=new KeyboardEvent('keydown',{key:'Backspace',bubbles:true,cancelable:true});
  ed.view.someProp('handleKeyDown',f=>f(ed.view,event));
  const ch=listChanges(ed.state.doc);
  expect(ch.map(c=>[c.kind,c.text])).toEqual([['del','\n']]);
  const json=ed.getJSON() as any;
  const [a,b]=await Promise.all([exportDocx(json,'X').then(x=>importDocx(x)),exportOdt(json,'X').then(x=>importOdt(x))]);
  for(const html of [a.html,b.html]){
   const back=new Editor({extensions:createExtensions(),content:html});
   try{
    expect(listChanges(back.state.doc).map(c=>[c.kind,c.text])).toEqual([['del','\n']]);
    resolveChanges(back,null,true);
    expect(back.getHTML()).not.toContain('<br');
    expect(back.getText()).toBe('AB');
   }finally{back.destroy();}
  }
  resolveChanges(ed,null,false);
  expect(ed.getHTML()).toContain('<br');
  expect(listChanges(ed.state.doc)).toHaveLength(0);
 }finally{ed.destroy();}
});
