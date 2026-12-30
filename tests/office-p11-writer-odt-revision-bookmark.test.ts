import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {listBookmarks} from '../src/writer/fields';
import {resolveChanges} from '../src/writer/track';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
it('ODT records bookmark edges inside a contiguous deleted run, so rejecting deletion restores the exact range',async()=>{
 const d={type:'deletion',attrs:{id:'d',author:'Ewa'}},b={type:'bookmark',attrs:{name:'saved'}};
 const doc={type:'doc',content:[{type:'paragraph',content:[{type:'text',text:'Prefix '},{type:'text',text:'book',marks:[d,b]},{type:'text',text:'other',marks:[d]},{type:'text',text:' suffix'}]}]};
 const ed=new Editor({extensions:createExtensions(),content:(await importOdt(await exportOdt(doc))).html});
 try{
  resolveChanges(ed,null,false);
  expect(ed.getText()).toBe('Prefix bookother suffix');
  const marks=listBookmarks(ed.state.doc);expect(marks).toHaveLength(1);expect(marks[0]).toMatchObject({name:'saved',text:'book'});
 }finally{ed.destroy();}
});
