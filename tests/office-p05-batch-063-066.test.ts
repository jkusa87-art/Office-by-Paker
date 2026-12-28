import {afterEach,it,expect} from 'vitest';
import {Editor} from '@tiptap/core';
import {createExtensions} from '../src/writer/extensions';
import {calcHtml} from '../src/writer/clipboard';
import {exportDocx} from '../src/io/docx-export';
import {importDocx} from '../src/io/docx-import';
import {exportOdt} from '../src/io/odt-export';
import {importOdt} from '../src/io/odt-import';
import {newDeck} from '../src/slides/model';
import {exportPptx,importPptx} from '../src/slides/pptx';
import {exportOdp,importOdp} from '../src/slides/odp';
import JSZip from 'jszip';
const editors:Editor[]=[];
afterEach(()=>{editors.splice(0).forEach(ed=>ed.destroy());document.body.replaceChildren();});
function editor(content:string){const ed=new Editor({extensions:createExtensions(),content});editors.push(ed);return ed;}
it('P05-063 explicit legacy paragraph alignment overrides the containing cell and survives DOCX/ODT',async()=>{
 const ed=editor(calcHtml('<table><tr><td align="right"><p align="center">One</p><div align="left">Two</div><p style="text-align:justify" align="center">Three</p></td><td><p align="right">Four</p></td></tr></table>'));
 const check=(e:Editor)=>{const vals:unknown[]=[];e.state.doc.descendants(n=>{if(n.type.name==='paragraph'&&n.textContent)vals.push([n.textContent,n.attrs.textAlign]);});expect(vals).toEqual([['One','center'],['Two','left'],['Three','justify'],['Four','right']]);};
 check(ed);check(editor((await importDocx(await exportDocx(ed.getJSON() as any))).html));check(editor((await importOdt(await exportOdt(ed.getJSON() as any))).html));
});
it('P05-064 rejects invalid slide sizes on export rather than emitting unreadable packages',async()=>{
 for(const size of [0,-5,NaN,Infinity]){const d=newDeck();d.w=size;await expect(exportPptx(d)).rejects.toThrow(/wymiary slajdu/);await expect(exportOdp(d)).rejects.toThrow(/wymiary slajdu/);}
 const d=newDeck();d.w=400;d.h=720;expect((await importPptx(await exportPptx(d))).w).toBe(400);expect((await importOdp(await exportOdp(d))).h).toBe(720);
});
it('P05-065 chart without source data or preview cannot silently become a rectangle in PPTX',async()=>{
 const d=newDeck();d.slides[0].els=[{id:'c',type:'chart',x:10,y:10,w:100,h:100}];await expect(exportPptx(d)).rejects.toThrow(/wykresu w PPTX/);
 d.slides[0].els[0].ch={type:'column',title:'T',cats:['A'],series:[{name:'S',vals:[2]}]};
 expect((await importPptx(await exportPptx(d))).slides[0].els[0].type).toBe('chart');
});
it('P05-066 styled soft breaks in slide text are represented by DrawingML br elements',async()=>{
 const d=newDeck();d.slides[0].els=[{id:'t',type:'text',x:10,y:10,w:100,h:100,paras:[{runs:[{t:'One\r\nTwo\rThree\nFour',b:true}]}]}];
 const b=await exportPptx(d),z=await JSZip.loadAsync(b);const xml=await z.file('ppt/slides/slide1.xml')!.async('string');
 expect((xml.match(/<a:br>/g)??[]).length).toBe(3);
 const runs=(await importPptx(b)).slides[0].els[0].paras![0].runs;expect(runs.map(r=>r.t).join('')).toBe('One\nTwo\nThree\nFour');expect(runs.every(r=>r.b)).toBe(true);
});
