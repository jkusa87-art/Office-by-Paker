import {it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {fullText} from '../src/writer/fields';
import {expandToc} from '../src/io/util';
it('includes visible equations and mail merge fields in live and exported indexes',()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<h1><span data-eq="x^2"></span> <span data-merge="Klient">«Klient»</span></h1><div data-toc></div>'});
 try{
  expect(fullText(ed.state.doc.firstChild!)).toBe('x^2 «Klient»');
  expect(ed.view.dom.querySelector('[data-toc]')?.textContent).toContain('x^2 «Klient»');
  const staticDoc=expandToc(ed.getJSON() as any);
  const rows=staticDoc.content!.filter(n=>n.type==='paragraph');
  expect(rows.flatMap(r=>r.content??[]).map(n=>n.text)).toContain('x^2 «Klient»');
 }finally{ed.destroy();}
});