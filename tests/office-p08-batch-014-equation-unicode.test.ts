import {it,expect} from 'vitest';
import {parseEq,eqHtml,eqPlain,ommlToLinear} from '../src/writer/equation';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {defaultPage} from '../src/io/page';
import JSZip from 'jszip';
it('P08-014 keeps supplementary Unicode mathematical letters as individual atoms',()=>{
 const symbol='𝑥',src=symbol+'^2/𝑦';
 const html=eqHtml(parseEq(src));
 expect(html).toContain(symbol+'<sup>2</sup>');expect(html).toContain('𝑦');expect(eqPlain(src)).toBe(src);
 const omml='<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:sSup><m:e><m:r><m:t>𝑥</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:oMath>';
 expect(ommlToLinear(new DOMParser().parseFromString(omml,'application/xml').documentElement)).toBe('𝑥^2');
});
it('DOCX round-trip retains non-BMP mathematical characters and superscripts',async()=>{
 const ed=new Editor({extensions:createExtensions(),content:'<p><span data-eq="𝑥^2/𝑦"></span></p>'});
 let back:Editor|undefined;
 try{
  const bytes=await exportDocx(ed.getJSON() as any,'T',defaultPage());
  const xml=await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
  expect(xml).toContain('𝑥');expect(xml).toContain('𝑦');expect(xml).not.toContain('�');
  const opened=await importDocx(bytes as any);
  back=new Editor({extensions:createExtensions(),content:typeof opened==='string'?opened:opened.html});
  const found:string[]=[];back.state.doc.descendants(n=>{if(n.type.name==='equation')found.push(n.attrs.src);});
  expect(found.length).toBe(1);expect(eqPlain(found[0])).toBe('𝑥^2/𝑦');
 }finally{ed.destroy();back?.destroy();}
});
