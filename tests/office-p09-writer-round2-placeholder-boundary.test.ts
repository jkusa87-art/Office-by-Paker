import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {findFields} from '../src/writer/formfields';
it('form field scanner recognizes the marker word and does not swallow ordinary bracketed text or nested fields',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p>[wpiszemy] [wpisz123] [wpisz] [WPISZ: imię] [wpisz: niepełne [wpisz: osobne]</p>'});
 try{
  expect(findFields(ed.state.doc).map(h=>ed.state.doc.textBetween(h.from,h.to))).toEqual(['[wpisz]','[WPISZ: imię]','[wpisz: osobne]']);
 }finally{ed.destroy();}
});
