import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
it('pasted HTML images preserve valid CSS float or legacy alignment, explicit metadata wins',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p><img src="a.png" style="float:left"><img src="b.png" align="RIGHT"><img src="c.png" style="float:none" align="left"><img src="d.png" style="float:right" data-wrap="left"><img src="e.png" data-wrap="invalid"></p>'});
 try{
  const wrap:unknown[]=[];
  ed.state.doc.descendants(n=>{if(n.type.name==='image')wrap.push(n.attrs.wrap);});
  expect(wrap).toEqual(['left','right',null,'left',null]);
  expect(ed.getHTML()).toContain('data-wrap="left"');
  expect(ed.getHTML()).toContain('data-wrap="right"');
 }finally{ed.destroy();}
});
