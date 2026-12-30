import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
import {resolveChanges} from '../src/writer/track';
const PNG='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
it('ODT preserves inserted and deleted inline atoms in reviewable native revisions',async()=>{
 const del={type:'deletion',attrs:{id:'d',author:'Ewa'}},ins={type:'insertion',attrs:{id:'i',author:'Jan'}};
 const doc={type:'doc',content:[{type:'paragraph',content:[
  {type:'text',text:'Keep'},
  {type:'image',attrs:{src:PNG,alt:'Old picture',width:20,height:20},marks:[del]},
  {type:'footnote',attrs:{text:'New footnote'},marks:[ins]},
  {type:'mergeField',attrs:{name:'New field'},marks:[ins]},
 ]}]};
 const {html}=await importOdt(await exportOdt(doc));
 for(const accept of [true,false]){
  const ed=new Editor({extensions:createExtensions(),content:html});
  try{
   const types=new Map<string,string[]>();ed.state.doc.descendants(n=>{if(n.isInline&&!n.isText)types.set(n.type.name,n.marks.map(m=>m.type.name));});
   expect(types.get('image')).toContain('deletion');expect(types.get('footnote')).toContain('insertion');expect(types.get('mergeField')).toContain('insertion');
   resolveChanges(ed,null,accept);const remaining:string[]=[];ed.state.doc.descendants(n=>{if(n.isInline&&!n.isText)remaining.push(n.type.name);});
   expect(remaining).toEqual(accept?['footnote','mergeField']:['image']);
  }finally{ed.destroy();}
 }
});
