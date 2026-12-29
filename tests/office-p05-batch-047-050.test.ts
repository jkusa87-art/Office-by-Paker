import {afterEach,it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {calcHtml} from '../src/writer/clipboard';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
import {newDeck,makeTable} from '../src/slides/model';
import {exportOdp,importOdp} from '../src/slides/odp';
import {exportPptx,importPptx} from '../src/slides/pptx';
import JSZip from 'jszip';

const editors:Editor[]=[];
afterEach(()=>{editors.splice(0).forEach(ed=>ed.destroy());document.body.replaceChildren();});
function editor(content:string){const ed=new Editor({extensions:createExtensions(),content});editors.push(ed);return ed;}
const bytes=(zip:JSZip)=>zip.generateAsync({type:'uint8array'});
it('P05-047 PPTX missing embedded picture is reported rather than silently dropped',async()=>{
 const deck=newDeck();
 deck.media['p']='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jf5sAAAAASUVORK5CYII=';
 deck.slides[0].els=[{id:'p',type:'image',x:10,y:20,w:100,h:50,img:'p'}];
 const zip=await JSZip.loadAsync(await exportPptx(deck));
 expect((await importPptx(await bytes(zip))).slides[0].els[0].type).toBe('image');
 const media=Object.keys(zip.files).find(x=>x.startsWith('ppt/media/')&&!zip.files[x].dir);
 expect(media).toBeTruthy();zip.remove(media!);
 await expect(importPptx(await bytes(zip))).rejects.toThrow(/obrazu PPTX/);
});
it('P05-048 PPTX declared chart without its part is rejected instead of placeholder',async()=>{
 const deck=newDeck(),t=makeTable(1,1);t.cells=[['X']];deck.slides[0].els=[t];
 const zip=await JSZip.loadAsync(await exportPptx(deck));
 const path='ppt/slides/slide1.xml';
 const xml=await zip.file(path)!.async('string');
 expect(xml).toContain('<a:tbl>');
 const changed=xml.replace(/<a:tbl>[\s\S]*?<\/a:tbl>/,'<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdMissingChart"/>');
 expect(changed).not.toBe(xml);zip.file(path,changed);
 await expect(importPptx(await bytes(zip))).rejects.toThrow(/brak osadzonego pliku wykresu/);
});
it('P05-049 imported tables with missing rows fail explicitly in both presentation formats',async()=>{
 const deck=newDeck(),t=makeTable(1,1);t.cells=[['X']];deck.slides[0].els=[t];
 const p=await JSZip.loadAsync(await exportPptx(deck));
 const pp='ppt/slides/slide1.xml',px=await p.file(pp)!.async('string');
 const pn=px.replace(/<a:tr\b[\s\S]*?<\/a:tr>/g,'');expect(pn).not.toBe(px);p.file(pp,pn);
 await expect(importPptx(await bytes(p))).rejects.toThrow(/brak wierszy/);
 const o=await JSZip.loadAsync(await exportOdp(deck));
 const ox=await o.file('content.xml')!.async('string');
 const on=ox.replace(/<table:table-row\b[\s\S]*?<\/table:table-row>/g,'');expect(on).not.toBe(ox);o.file('content.xml',on);
 await expect(importOdp(await bytes(o))).rejects.toThrow(/brak wierszy/);
});
it('P05-050 clipboard DIV paragraphs retain inherited and explicit alignment after DOCX/ODT',async()=>{
 const ed=editor(calcHtml('<table><tr><td align="right"><div>First</div><div style="text-align:center"><strong>Second</strong></div></td></tr></table>'));
 const check=(e:Editor)=>{
  const vals:unknown[]=[];
  e.state.doc.descendants(n=>{if(n.type.name==='paragraph'&&n.textContent) vals.push([n.textContent,n.attrs.textAlign]);});
  expect(vals).toEqual([['First','right'],['Second','center']]);
 };
 check(ed);
 check(editor((await importDocx(await exportDocx(ed.getJSON() as any))).html));
 check(editor((await importOdt(await exportOdt(ed.getJSON() as any))).html));
});
