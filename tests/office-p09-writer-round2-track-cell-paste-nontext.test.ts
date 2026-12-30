import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
(globalThis as any).ClipboardEvent ??= class extends Event {};
it('tracked table paste retains an image in a later paragraph of the source cell',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<table><tbody><tr><td><p>old</p></td><td><p>untouched</p></td></tr></tbody></table>'});
 try{
  (ed.storage as any).trackChanges.enabled=true;
  let pos=0;ed.state.doc.descendants((n,at)=>{if(n.type.name==='text'&&n.text==='old')pos=at;});
  ed.commands.setTextSelection(pos);
  ed.view.pasteHTML('<table><tbody><tr><td><p></p><p><img src="pic.png"></p></td></tr></tbody></table>');
  const images:string[]=[];ed.state.doc.descendants(n=>{if(n.type.name==='image')images.push(n.attrs.src)});
  expect(images).toEqual(['pic.png']);
  expect(ed.getText()).toContain('untouched');
 }finally{ed.destroy();}
});
