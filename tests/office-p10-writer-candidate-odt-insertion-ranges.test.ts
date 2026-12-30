import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {importOdt} from '../src/io/odt-import';
import {resolveChanges} from '../src/writer/track';
it('ODT retains insertion ranges across paragraphs and crossing starts and ends',async()=>{
 const zip=new JSZip();zip.file('content.xml',`<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/"><office:body><office:text><text:tracked-changes><text:changed-region text:id="1"><text:insertion><office:change-info><dc:creator>A</dc:creator></office:change-info></text:insertion></text:changed-region><text:changed-region text:id="2"><text:insertion><office:change-info><dc:creator>B</dc:creator></office:change-info></text:insertion></text:changed-region></text:tracked-changes><text:p><text:change-start text:change-id="1"/>A<text:change-start text:change-id="2"/>B</text:p><text:p>C<text:change-end text:change-id="1"/>D<text:change-end text:change-id="2"/>E</text:p></office:text></office:body></office:document-content>`);
 const {html}=await importOdt(await zip.generateAsync({type:'uint8array'}));
 const ed=new Editor({extensions:createExtensions(),content:html});
 try{
  const scopes=new Map<string,string[]>();ed.state.doc.descendants(n=>{if(n.isText)scopes.set(n.text!,n.marks.filter(m=>m.type.name==='insertion').map(m=>m.attrs.id).sort());});
  expect(Object.fromEntries(scopes)).toEqual({A:['o1'],B:['o1','o2'],C:['o1','o2'],D:['o2'],E:[]});
  resolveChanges(ed,null,false);expect(ed.getText().trim()).toBe('E');
 }finally{ed.destroy();}
});
