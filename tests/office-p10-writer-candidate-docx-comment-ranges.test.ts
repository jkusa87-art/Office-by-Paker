import {it,expect} from 'vitest';
import JSZip from 'jszip';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {importDocx} from '../src/io/docx-import';
it('DOCX preserves overlapping comment IDs and comment continuations through paragraph boundaries',async()=>{
 const zip=new JSZip(),ns='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
 zip.file('word/comments.xml',`<w:comments xmlns:w="${ns}"><w:comment w:id="1" w:author="A"><w:p><w:r><w:t>First</w:t></w:r></w:p></w:comment><w:comment w:id="2" w:author="B"><w:p><w:r><w:t>Second</w:t></w:r></w:p></w:comment></w:comments>`);
 zip.file('word/document.xml',`<w:document xmlns:w="${ns}"><w:body><w:p><w:commentRangeStart w:id="1"/><w:r><w:t>A</w:t></w:r><w:commentRangeStart w:id="2"/><w:r><w:t>B</w:t></w:r></w:p><w:p><w:r><w:t>C</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:t>D</w:t></w:r><w:commentRangeEnd w:id="2"/><w:r><w:t>E</w:t></w:r></w:p></w:body></w:document>`);
 const ed=new Editor({extensions:createExtensions(),content:(await importDocx(await zip.generateAsync({type:'uint8array'}))).html});
 try{
  const scopes=new Map<string,string[]>();ed.state.doc.descendants(n=>{if(n.isText)scopes.set(n.text!,n.marks.filter(m=>m.type.name==='comment').map(m=>m.attrs.id).sort());});
  expect(Object.fromEntries(scopes)).toEqual({A:['c1'],B:['c1','c2'],C:['c1','c2'],D:['c2'],E:[]});
 }finally{ed.destroy();}
});
