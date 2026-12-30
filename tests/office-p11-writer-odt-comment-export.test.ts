import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
import JSZip from 'jszip';
const PNG='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
it('ODT exports native independent comment ranges through paragraphs and inline atoms, with unique disjoint annotation names',async()=>{
 const a={type:'comment',attrs:{id:'a',text:'First',author:'Ewa'}},b={type:'comment',attrs:{id:'b',text:'Second',author:'Jan'}};
 const doc={type:'doc',content:[{type:'paragraph',content:[{type:'text',text:'A',marks:[a]},{type:'text',text:'B',marks:[a,b]}]},{type:'paragraph',content:[{type:'image',attrs:{src:PNG,alt:'Picture',width:20,height:20},marks:[a,b]},{type:'text',text:'C',marks:[b]},{type:'text',text:'D'},{type:'text',text:'E',marks:[a]}]}]};
 const bytes=await exportOdt(doc),xml=await (await JSZip.loadAsync(bytes)).file('content.xml')!.async('string');
 const starts=Array.from(xml.matchAll(/<office:annotation office:name="([^"]+)"/g),m=>m[1]);const ends=Array.from(xml.matchAll(/<office:annotation-end office:name="([^"]+)"/g),m=>m[1]);
 expect(starts).toHaveLength(3);expect(new Set(starts).size).toBe(3);expect(ends.sort()).toEqual(starts.sort());
 const ed=new Editor({extensions:createExtensions(),content:(await importOdt(bytes)).html});
 try{
  const scopes=new Map<string,string[]>();ed.state.doc.descendants(n=>{if(n.isText||n.type.name==='image')scopes.set(n.isText?n.text!:n.attrs.alt,n.marks.filter(m=>m.type.name==='comment').map(m=>m.attrs.text).sort());});
  expect(Object.fromEntries(scopes)).toEqual({A:['First'],B:['First','Second'],Picture:['First','Second'],C:['Second'],D:[],E:['First']});
 }finally{ed.destroy();}
});
