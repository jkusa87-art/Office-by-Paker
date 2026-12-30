import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {listChanges,resolveChanges} from '../src/writer/track';
it('does not clear another same-kind overlapping revision when resolving one mark',()=>{
 for(const kind of ['ins','del']){
  const ed=new Editor({extensions:createExtensions(),content:'<p>ABC</p>'});
  try{
   const type=ed.schema.marks[kind==='ins'?'insertion':'deletion'];
   ed.view.dispatch(ed.state.tr.addMark(1,4,type.create({id:'a',author:'Ewa'})).addMark(2,3,type.create({id:'b',author:'Jan'})));
   expect(listChanges(ed.state.doc).map(c=>c.id)).toEqual(['a','b']);
   resolveChanges(ed,[kind+'a'],kind==='ins');
   expect(ed.getText()).toBe('ABC');
   expect(listChanges(ed.state.doc).map(c=>[c.id,c.text])).toEqual([['b','B']]);
  }finally{ed.destroy();}
 }
});