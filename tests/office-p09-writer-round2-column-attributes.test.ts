import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
it('imported section attributes reject fractional counts, non-finite gaps and non-decimal strings',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<div data-columns data-count="2.5" data-gap="oops"><p>A</p></div><div data-columns data-count="3" data-gap="0"><p>B</p></div><div data-columns data-count="0x3" data-gap="Infinity"><p>C</p></div><div data-columns data-count="9" data-gap="19"><p>D</p></div>'});
 try{
  const attrs:number[][]=[];ed.state.doc.descendants(n=>{if(n.type.name==='columns')attrs.push([n.attrs.count,n.attrs.gap]);});
  expect(attrs).toEqual([[2,1.25],[3,0],[2,1.25],[3,15]]);
  expect(ed.getHTML()).not.toContain('NaN');
  expect(ed.getText()).toContain('D');
 }finally{ed.destroy();}
});
