import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {importOdt} from '../src/io/odt-import';
it('ODT preserves crossing comment ranges into later paragraphs without spilling a point comment',async()=>{
 const ns='xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/"';
 const zip=new JSZip();zip.file('content.xml',`<office:document-content ${ns}><office:body><office:text><text:p><office:annotation office:name="a"><dc:creator>Ewa</dc:creator><text:p>First</text:p></office:annotation>A<office:annotation office:name="b"><dc:creator>Jan</dc:creator><text:p>Second</text:p></office:annotation>B</text:p><text:p>C<office:annotation-end office:name="a"/>D<office:annotation-end office:name="b"/>E<office:annotation office:name="point"><text:p>Point</text:p></office:annotation>F</text:p><text:p>G</text:p></office:text></office:body></office:document-content>`);
 const ed=new Editor({extensions:createExtensions(),content:(await importOdt(await zip.generateAsync({type:'uint8array'}))).html});
 try{
  const scopes=new Map<string,string[]>();ed.state.doc.descendants(n=>{if(n.isText)scopes.set(n.text!,n.marks.filter(m=>m.type.name==='comment').map(m=>m.attrs.id).sort());});
  expect(Object.fromEntries(scopes)).toEqual({A:['ca'],B:['ca','cb'],C:['ca','cb'],D:['cb'],E:[],F:['cpoint'],G:[]});
 }finally{ed.destroy();}
});
