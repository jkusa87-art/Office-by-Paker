import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {writerFindAdapter} from '../src/writer/find';
import {listChanges, resolveChanges} from '../src/writer/track';
it('find and replace does not rewrite a retained deletion or join through a revision',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p>ab<span data-del data-id="r" data-author="Ewa">old</span>cd old</p>'});
 try{
  const ad=writerFindAdapter(ed);const opts={matchCase:true,whole:false};
  expect(ad.search('abcd',opts)).toBe(0);expect(ad.search('ab.*cd',{...opts,regex:true})).toBe(0);
  expect(ad.search('old',opts)).toBe(1);expect(ad.replaceAll('new')).toBe(1);
  expect(listChanges(ed.state.doc).map(c=>c.text)).toEqual(['old']);
  resolveChanges(ed,null,false);expect(ed.getText()).toBe('aboldcd new');
 }finally{ed.destroy();}
});
