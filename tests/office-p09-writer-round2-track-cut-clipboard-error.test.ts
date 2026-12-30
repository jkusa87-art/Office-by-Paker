import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {listChanges} from '../src/writer/track';
it('cut with active revision tracking never deletes or retires text on a clipboard failure',()=>{
 const root=document.createElement('div');document.body.appendChild(root);
 const ed=new Editor({element:root,extensions:createExtensions(),content:'<p>ABC DEF</p>'});
 try{
  (ed.storage as any).trackChanges.enabled=true;ed.commands.setTextSelection({from:1,to:4});
  const before=ed.getJSON();
  const ev=new Event('cut',{bubbles:true,cancelable:true});
  Object.defineProperty(ev,'clipboardData',{value:{clearData(){},setData(){throw Error('clipboard denied');}}});
  ed.view.dom.dispatchEvent(ev);
  expect(ev.defaultPrevented).toBe(true);
  expect(ed.getJSON()).toEqual(before);
  expect(listChanges(ed.state.doc)).toHaveLength(0);
 }finally{ed.destroy();root.remove();}
});
