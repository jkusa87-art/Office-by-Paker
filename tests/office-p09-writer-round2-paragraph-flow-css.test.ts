import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
it('HTML pagination flow respects keep-next and keep-lines CSS, including an explicit false override',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p style="page-break-after:avoid;page-break-inside:avoid">A</p><p style="break-after:avoid-page;break-inside:avoid">B</p><h1 data-keep-next="0" style="break-after:avoid">C</h1><p style="page-break-after:auto;page-break-inside:auto">D</p>'});
 try{
  const attrs:unknown[][]=[];
  ed.state.doc.descendants(n=>{if(n.isTextblock)attrs.push([n.attrs.keepNext,n.attrs.keepLines]);});
  expect(attrs.slice(0,4)).toEqual([[true,true],[true,true],[false,null],[false,false]]);
 }finally{ed.destroy();}
});
